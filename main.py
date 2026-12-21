from concurrent.futures import ThreadPoolExecutor
import csv
import io
import re
import time
from typing import Optional

from bs4 import BeautifulSoup
from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import HTMLResponse, StreamingResponse
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from pydantic import BaseModel
import requests

app = FastAPI(title="Äriregistri andmete eksportija")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/158.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "et-EE,et;q=0.9,en-US;q=0.8,en;q=0.7",
}

VEERUD = [
    "nimi",
    "registrikood",
    "käibemaksukohustuslase number",
    "õiguslik vorm",
    "kapital",
    "asutatud",
    "registreeritud",
    "põhikiri muudetud",
    "e-arvete vastuvõtmine",
    "aadress",
    "elektronposti aadress",
    "mobiiltelefon",
    "interneti www aadress",
    "töötajate arv",
    "esindusõigus",
    "nõukogu liikmed",
    "osanikud / omanikud või aktsionärid",
    "tegevusala",
    "Maksustatav käive (4 kvartalit)",
    "Maksustatav käive (eelmine kvartal)",
    "Tasutud maksud (4 kvartalit)",
    "Tasutud maksud (eelmine kvartal)",
    "Tasutud tööjõumaksud (4 kvartalit)",
    "Tasutud tööjõumaksud (eelmine kvartal)",
    "Maksuvõlad",
]

ARVULISED_VEERUD = {
    "töötajate arv",
    "Maksustatav käive (4 kvartalit)",
    "Maksustatav käive (eelmine kvartal)",
    "Tasutud maksud (4 kvartalit)",
    "Tasutud maksud (eelmine kvartal)",
    "Tasutud tööjõumaksud (4 kvartalit)",
    "Tasutud tööjõumaksud (eelmine kvartal)",
    "Maksuvõlad",
}

MTA_COMPANIES_API_URL = (
    "https://maasikas.emta.ee/mirror-public-api/public/api/v1/companies"
)
_mta_cache: dict[str, tuple[float, dict[str, str]]] = {}
MTA_CACHE_TTL = 6 * 3600


class KoondParing(BaseModel):
  urls: list[str]


def dekodeeri_cf_email(cf_hex: str) -> str:
  """Dekodeerib Cloudflare'i data-cfemail atribuudi kuueteistkümnendväärtuse e-posti aadressiks."""
  puhas = (cf_hex or "").strip()
  if len(puhas) < 4 or len(puhas) % 2 != 0:
    return ""
  try:
    votme_bait = int(puhas[:2], 16)
    margid = [
        chr(int(puhas[i : i + 2], 16) ^ votme_bait)
        for i in range(2, len(puhas), 2)
    ]
    return "".join(margid)
  except ValueError:
    return ""


def otsi_ettevotteid(q: str) -> list[dict]:
  """Küsib Äriregistri autocomplete API-st sobivad ettevõtted."""
  resp = requests.get(
      "https://ariregister.rik.ee/est/api/autocomplete",
      params={"q": q.strip()},
      headers=HEADERS,
      timeout=15,
  )
  resp.raise_for_status()
  raw_data = resp.json().get("data", [])
  tulemused = []
  for item in raw_data:
    rel_url = item.get("url", "")
    full_url = (
        rel_url
        if rel_url.startswith("http")
        else f"https://ariregister.rik.ee{rel_url}"
    )
    tulemused.append({
        "name": item.get("name", ""),
        "reg_code": str(item.get("reg_code", "")),
        "url": full_url,
    })
  return tulemused


def puhasta_tekst(tekst: str) -> str:
  return re.sub(r"\s+", " ", tekst).strip()


def on_peidetud(el) -> bool:
  """Kontrollib, kas elemendil või selle esivanematel on Bootstrap 'd-none' klass."""
  curr = el
  while curr is not None and getattr(curr, "name", None):
    classes = curr.get("class") or []
    if "d-none" in classes:
      return True
    curr = curr.parent
  return False


def leia_ridade_vaartus(
    soup: BeautifulSoup, sildi_otsing: list[str], juur=None
) -> str:
  """
    Otsib .row plokke, kus esimene veerg/alam-element vastab sildile,
    ja tagastab teise veeru puhta teksti.
    """
  scope = juur if juur is not None else soup
  for row in scope.select(".row"):
    if on_peidetud(row):
      continue
    lapsed = [
        el
        for el in row.find_all(["div"], recursive=False)
        if not on_peidetud(el) and puhasta_tekst(el.get_text(" "))
    ]
    if len(lapsed) < 2:
      continue

    silt = puhasta_tekst(lapsed[0].get_text(" ")).lower().rstrip(":")
    if any(silt == s or silt.startswith(s) for s in sildi_otsing):
      vaartus_el = BeautifulSoup(str(lapsed[1]), "html.parser")
      for link in vaartus_el.find_all("a"):
        link.decompose()
      for btn in vaartus_el.find_all("button"):
        btn.decompose()
      return puhasta_tekst(vaartus_el.get_text(" "))
  return ""


def vorminda_mta_vaartus(val) -> str:
  if val is None:
    return "-"
  s = puhasta_tekst(str(val))
  return s if s != "" else "-"


def loe_mta_andmed(reg_code: str, company_name: str = "") -> dict[str, str]:
  """
    1. Otsib POST /companies kaudu ettevõtte registrikoodi järgi ja leiab sisemise 'id'.
    2. Teeb GET /companies/{id} päringu ning eraldab töötajate arvu ja finantsnäitajad.
    """
  tyhi = {
      "töötajate arv": "-",
      "Maksustatav käive (4 kvartalit)": "-",
      "Maksustatav käive (eelmine kvartal)": "-",
      "Tasutud maksud (4 kvartalit)": "-",
      "Tasutud maksud (eelmine kvartal)": "-",
      "Tasutud tööjõumaksud (4 kvartalit)": "-",
      "Tasutud tööjõumaksud (eelmine kvartal)": "-",
      "Maksuvõlad": "-",
  }

  kood = re.sub(r"\D", "", reg_code or "")
  if not kood:
    return tyhi

  now = time.time()
  cached = _mta_cache.get(kood)
  if cached and (now - cached[0]) < MTA_CACHE_TTL:
    return cached[1]

  mta_headers = {
      "User-Agent": (
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
          "AppleWebKit/537.36 (KHTML, like Gecko) "
          "Chrome/158.0.0.0 Safari/537.36"
      ),
      "Accept": "application/json, text/plain, */*",
      "Accept-Language": "et-EE,et;q=0.9,en-US;q=0.8,en;q=0.7",
      "Content-Type": "application/json",
      "Origin": "https://maasikas.emta.ee",
      "Referer": "https://maasikas.emta.ee/",
  }

  otsingud = [kood]
  if company_name and company_name.strip():
    otsingud.append(company_name.strip())

  for tekst_otsing in otsingud:
    try:
      resp = requests.post(
          MTA_COMPANIES_API_URL,
          json={
              "text": tekst_otsing,
              "language": "et",
              "limit": 10,
              "offset": 0,
          },
          headers=mta_headers,
          timeout=15,
      )
      if resp.status_code != 200:
        continue

      data = resp.json()
      for comp in data.get("companies") or []:
        if not isinstance(comp, dict):
          continue
        comp_reg = re.sub(r"\D", "", str(comp.get("companyRegcode") or ""))
        if comp_reg != kood:
          continue

        obj = dict(comp)
        comp_id = str(comp.get("id") or "").strip()
        if comp_id:
          try:
            detail_resp = requests.get(
                f"{MTA_COMPANIES_API_URL}/{comp_id}",
                headers={
                    k: v
                    for k, v in mta_headers.items()
                    if k.lower() != "content-type"
                },
                timeout=15,
            )
            if detail_resp.status_code == 200:
              detail_json = detail_resp.json()
              if isinstance(detail_json, dict):
                if isinstance(detail_json.get("company"), dict):
                  obj.update(detail_json["company"])
                elif isinstance(detail_json.get("data"), dict):
                  obj.update(detail_json["data"])
                else:
                  obj.update(detail_json)
          except Exception:
            pass

        tulemus = {
            "töötajate arv": vorminda_mta_vaartus(
                obj.get("employeesCountLastQuarter")
            ),
            "Maksustatav käive (4 kvartalit)": vorminda_mta_vaartus(
                obj.get("turnover4QuarterSum")
            ),
            "Maksustatav käive (eelmine kvartal)": vorminda_mta_vaartus(
                obj.get("turnoverLastQuarter")
            ),
            "Tasutud maksud (4 kvartalit)": vorminda_mta_vaartus(
                obj.get("nationalTaxes4QuarterSum")
            ),
            "Tasutud maksud (eelmine kvartal)": vorminda_mta_vaartus(
                obj.get("nationalTaxesLastQuarter")
            ),
            "Tasutud tööjõumaksud (4 kvartalit)": vorminda_mta_vaartus(
                obj.get("labourTax4QuarterSum")
            ),
            "Tasutud tööjõumaksud (eelmine kvartal)": vorminda_mta_vaartus(
                obj.get("labourTaxLastQuarter")
            ),
            "Maksuvõlad": vorminda_mta_vaartus(obj.get("taxDebtSum")),
        }
        _mta_cache[kood] = (now, tulemus)
        return tulemus
    except Exception:
      continue

  return tyhi


def loe_pohikiri_muudetud(soup: BeautifulSoup) -> str:
  """
    Loeb 'Põhikiri muudetud' kuupäeva Üldinfo ploki reast (sh lingi või div-i seest).
    """
  for row in soup.select(".card-body .row, .row"):
    if on_peidetud(row):
      continue
    lapsed = [
        el
        for el in row.find_all(["div"], recursive=False)
        if not on_peidetud(el) and puhasta_tekst(el.get_text(" "))
    ]
    if len(lapsed) < 2:
      continue

    silt = puhasta_tekst(lapsed[0].get_text(" ")).lower().rstrip(":")
    if silt == "põhikiri muudetud" or silt.startswith("põhikiri muudetud"):
      vaartus = puhasta_tekst(lapsed[1].get_text(" "))
      if vaartus:
        return vaartus

  return leia_ridade_vaartus(soup, ["põhikiri muudetud", "põhikiri"]) or "-"


def loe_esindusoigus(soup: BeautifulSoup) -> str:
  """
    Loeb esindusõiguse tabelist aktiivsed read ja vormindab kujule:
    [nimi] ([isikukood], [roll]), iga kirje uuel real ('\n').
    Kui andmeid pole, tagastab '-'.
    """
  tabel = soup.find("table", id="representativesTable")
  if not tabel:
    konteiner = soup.find(id="representatives_container")
    if konteiner:
      tabel = konteiner.find("table")
  if not tabel:
    for el in soup.find_all(["h2", "h3", "h4", "h5", "div"]):
      if on_peidetud(el):
        continue
      tekst = puhasta_tekst(el.get_text(" ")).lower()
      if "esindusõigus" in tekst and len(tekst) < 80:
        parent = el.find_parent(["section", "article", "div"])
        while parent:
          t = parent.find("table")
          if t:
            tabel = t
            break
          parent = parent.find_parent(["section", "article", "div"])
      if tabel:
        break

  if not tabel:
    return "-"

  päised = [
      puhasta_tekst(th.get_text(" ")).lower()
      for th in tabel.select("thead th")
      if not on_peidetud(th)
  ]

  nimi_idx = 0
  kood_idx: Optional[int] = None
  roll_idx: Optional[int] = None

  for idx, p in enumerate(päised):
    if "nimi" in p and nimi_idx == 0:
      nimi_idx = idx
    if any(m in p for m in ("kood", "sünniaeg", "isikukood")):
      kood_idx = idx
    if any(m in p for m in ("roll", "õigus", "esindus", "staatus", "amet")):
      if idx != nimi_idx:
        roll_idx = idx

  kirjed = []
  for tr in tabel.select("tbody tr"):
    if on_peidetud(tr):
      continue
    lahtrid = [
        td for td in tr.find_all("td", recursive=False) if not on_peidetud(td)
    ]
    if not lahtrid or nimi_idx >= len(lahtrid):
      continue

    nimi = puhasta_tekst(lahtrid[nimi_idx].get_text(" "))
    if not nimi:
      continue

    kood = ""
    if kood_idx is not None and kood_idx < len(lahtrid):
      kood = puhasta_tekst(lahtrid[kood_idx].get_text(" "))

    roll = ""
    if roll_idx is not None and roll_idx < len(lahtrid):
      roll = puhasta_tekst(lahtrid[roll_idx].get_text(" "))

    for idx, td in enumerate(lahtrid):
      if idx == nimi_idx:
        continue
      tekst = puhasta_tekst(td.get_text(" "))
      if not tekst or tekst == kood or tekst == roll:
        continue
      if not kood and re.search(
          r"\b(\d{11}|\d{8}|\d{2}\.\d{2}\.\d{4}|\d{4}-\d{2}-\d{2})\b", tekst
      ):
        kood = tekst
      elif not roll and not re.fullmatch(r"[\d\.\-\s]+", tekst):
        roll = tekst

    kood = puhasta_tekst(kood)
    roll = puhasta_tekst(roll)

    if kood and roll:
      kirje = f"{nimi} ({kood}, {roll})"
    elif kood:
      kirje = f"{nimi} ({kood})"
    elif roll:
      kirje = f"{nimi} ({roll})"
    else:
      kirje = nimi

    if kirje not in kirjed:
      kirjed.append(kirje)

  return "\n".join(kirjed) if kirjed else "-"


def loe_nimed_tabelist(
    konteiner_id: Optional[str],
    tabel_id: Optional[str],
    soup: BeautifulSoup,
    pealkiri_märksõna: Optional[str] = None,
    lisa_kood: bool = False,
) -> str:
  """
    Loeb tabelist aktiivsed read (jättes välja peidetud/ajaloolised read).
    Kui lisa_kood=True (nt nõukogu liikmed), lisab nime järele sulgudesse isikukoodi/sünniaja.
    Kirjed eraldatakse reavahetusega ('\n'). Kui kehtivaid kirjeid pole, tagastab '-'.
    """
  tabel = None
  if tabel_id:
    tabel = soup.find("table", id=tabel_id)
  if not tabel and konteiner_id:
    konteiner = soup.find(id=konteiner_id)
    if konteiner:
      tabel = konteiner.find("table")
  if not tabel and pealkiri_märksõna:
    for el in soup.find_all(["h2", "h3", "h4", "h5", "div"]):
      if on_peidetud(el):
        continue
      tekst = puhasta_tekst(el.get_text(" ")).lower()
      if pealkiri_märksõna in tekst and len(tekst) < 80:
        parent = el.find_parent(["section", "article", "div"])
        while parent:
          t = parent.find("table")
          if t:
            tabel = t
            break
          parent = parent.find_parent(["section", "article", "div"])
      if tabel:
        break

  if not tabel:
    return "-"

  päised = [
      puhasta_tekst(th.get_text(" ")).lower()
      for th in tabel.select("thead th")
      if not on_peidetud(th)
  ]
  nimi_idx = 0
  kood_idx: Optional[int] = None
  for idx, p in enumerate(päised):
    if "nimi" in p:
      nimi_idx = idx
    if "kood" in p or "sünniaeg" in p:
      kood_idx = idx

  kirjed = []
  for tr in tabel.select("tbody tr"):
    if on_peidetud(tr):
      continue
    lahtrid = [
        td for td in tr.find_all("td", recursive=False) if not on_peidetud(td)
    ]
    if not lahtrid or nimi_idx >= len(lahtrid):
      continue

    nimi = puhasta_tekst(lahtrid[nimi_idx].get_text(" "))
    if not nimi:
      continue

    if lisa_kood:
      kood = ""
      if kood_idx is not None and kood_idx < len(lahtrid):
        kood = puhasta_tekst(lahtrid[kood_idx].get_text(" "))
      else:
        for idx, td in enumerate(lahtrid):
          if idx == nimi_idx:
            continue
          kandidaat = puhasta_tekst(td.get_text(" "))
          if re.search(
              r"\b(\d{11}|\d{2}\.\d{2}\.\d{4}|\d{4}-\d{2}-\d{2})\b", kandidaat
          ):
            kood = kandidaat
            break

      kirje = f"{nimi} ({kood})" if kood else nimi
    else:
      kirje = nimi

    if kirje not in kirjed:
      kirjed.append(kirje)

  return "\n".join(kirjed) if kirjed else "-"


def loe_osanikud_voi_aktsionarid(soup: BeautifulSoup) -> str:
  """
    Loeb osanike/omanike või aktsionäride (#stakeholders-table) tabelist aktiivsed read
    ja vormindab kujule: [nimi] ([kood / sünniaeg], [osalus/osamaks]), iga kirje uuel real ('\n').
    Kui andmeid pole, tagastab '-'.
    """
  # 1. Proovi esmalt aktsionäride tabelit (#stakeholders-table või #stakeholders_container)
  aktsia_tabel = soup.find("table", id="stakeholders-table")
  if not aktsia_tabel:
    konteiner = soup.find(id="stakeholders_container")
    if konteiner:
      aktsia_tabel = konteiner.find("table")

  if aktsia_tabel and not on_peidetud(aktsia_tabel):
    päised = [
        puhasta_tekst(th.get_text(" ")).lower()
        for th in aktsia_tabel.select("thead th")
        if not on_peidetud(th)
    ]
    nimi_idx = 1
    kood_idx = 2
    osalus_idx: Optional[int] = None
    osamaks_idx = 0

    for idx, p in enumerate(päised):
      if "nimi" in p:
        nimi_idx = idx
      elif any(m in p for m in ("isikukood", "kood", "sünniaeg", "registrikood")):
        kood_idx = idx
      elif "osalus" in p:
        osalus_idx = idx
      elif "osamaks" in p:
        osamaks_idx = idx

    kirjed = []
    for tr in aktsia_tabel.select("tbody tr"):
      if on_peidetud(tr):
        continue
      veerud = [
          td
          for td in tr.find_all("td", recursive=False)
          if not on_peidetud(td)
      ]
      if len(veerud) <= max(nimi_idx, kood_idx):
        continue

      nimi = puhasta_tekst(veerud[nimi_idx].get_text(" "))
      kood = puhasta_tekst(veerud[kood_idx].get_text(" "))
      if not nimi:
        continue

      osa_tekst = ""
      if osalus_idx is not None and osalus_idx < len(veerud):
        osa_raw = puhasta_tekst(veerud[osalus_idx].get_text(" "))
        osa_num = re.sub(r"\s*%\s*$", "", osa_raw).strip()
        if osa_num:
          osa_tekst = f"{osa_num} %"
      elif osamaks_idx < len(veerud):
        osamaks_raw = puhasta_tekst(veerud[osamaks_idx].get_text(" "))
        # Võta osamaksu osa enne võimalikku 'Ainuomand' vms märkust, kui sobib
        m_eur = re.search(r"([0-9\s.,]+\s*(?:EUR|€))", osamaks_raw, re.I)
        osa_tekst = puhasta_tekst(m_eur.group(1)) if m_eur else osamaks_raw

      if kood and osa_tekst:
        kirje = f"{nimi} ({kood}, {osa_tekst})"
      elif kood:
        kirje = f"{nimi} ({kood})"
      elif osa_tekst:
        kirje = f"{nimi} ({osa_tekst})"
      else:
        kirje = nimi

      if kirje not in kirjed:
        kirjed.append(kirje)

    if kirjed:
      return "\n".join(kirjed)

  # 2. Varuvõimalus: osanike/omanike tabel (osalus, osamaks, nimi, kood / sünniaeg)
  tabel = None
  for kandidaat in soup.find_all("table"):
    if on_peidetud(kandidaat):
      continue
    päised = [
        puhasta_tekst(th.get_text(" ")).lower()
        for th in kandidaat.select("thead th")
        if not on_peidetud(th)
    ]
    if (
        any("osalus" in p for p in päised)
        and any("nimi" in p for p in päised)
        and any("kood" in p or "sünniaeg" in p for p in päised)
    ):
      tabel = kandidaat
      break

  if not tabel:
    return "-"

  kirjed = []
  for tr in tabel.select("tbody tr"):
    if on_peidetud(tr):
      continue
    veerud = tr.find_all("td", recursive=False)
    if len(veerud) < 4:
      continue

    osalus_raw = puhasta_tekst(veerud[0].get_text(" "))
    osalus_num = re.sub(r"\s*%\s*$", "", osalus_raw).strip()
    osalus_tekst = f"{osalus_num} %" if osalus_num else ""

    nimi = puhasta_tekst(veerud[2].get_text(" "))
    kood = puhasta_tekst(veerud[3].get_text(" "))

    if not nimi:
      continue

    if kood and osalus_tekst:
      kirje = f"{nimi} ({kood}, {osalus_tekst})"
    elif kood:
      kirje = f"{nimi} ({kood})"
    elif osalus_tekst:
      kirje = f"{nimi} ({osalus_tekst})"
    else:
      kirje = nimi

    if kirje not in kirjed:
      kirjed.append(kirje)

  return "\n".join(kirjed) if kirjed else "-"


def loe_tegevusalad(soup: BeautifulSoup) -> str:
  """
    Loeb tegevusalad tabelist 'areas-of-activity-table' <a data-action="showAreasActivityChildren">
    elemendi 'title' atribuudist (varuvariandina sisemisest <span> elemendist).
    """
  tabel = soup.find("table", id="areas-of-activity-table")
  tegevusalad = []

  if tabel:
    for a_el in tabel.select(
        'tbody tr a[data-action="showAreasActivityChildren"]'
    ):
      if on_peidetud(a_el):
        continue
      ala = a_el.get("title")
      if not ala:
        span = a_el.find("span")
        if span:
          ala = span.get_text(" ")
      ala = puhasta_tekst(ala or "")
      if ala and ala not in tegevusalad:
        tegevusalad.append(ala)

  return ", ".join(tegevusalad) if tegevusalad else "-"


VALISTATUD_MEILIDOMEENID = {
    "gmail.com",
    "googlemail.com",
    "hotmail.com",
    "hotmail.ee",
    "hotmail.co.uk",
    "live.com",
    "live.ee",
    "outlook.com",
    "outlook.ee",
    "msn.com",
    "yahoo.com",
    "yahoo.co.uk",
    "icloud.com",
    "me.com",
    "mac.com",
    "aol.com",
    "neti.ee",
    "mail.ee",
    "email.ee",
    "hot.ee",
    "online.ee",
    "tv3.ee",
    "delfi.ee",
    "proton.me",
    "protonmail.com",
    "protonmail.ch",
    "pm.me",
    "gmx.com",
    "gmx.de",
    "gmx.net",
    "web.de",
    "mail.ru",
    "yandex.ru",
    "yandex.com",
    "yandex.ee",
    "inbox.lv",
    "inbox.ee",
    "apollo.lv",
    "zoho.com",
    "fastmail.com",
}


def tuleta_www_epostist(email: str, praegune_www: str) -> str:
  """
    Kui www-aadress puudub ('-' või tühi) ja e-posti aadressis on sobiv ettevõtte domeen,
    tagastab 'www.<domeen>'. Levinud meiliserverite puhul tagastab '-'.
    """
  olemas = puhasta_tekst(praegune_www or "")
  if olemas and olemas != "-":
    return olemas

  epost = puhasta_tekst(email or "").lower()
  if "@" not in epost:
    return "-"

  domeen = epost.split("@", 1)[1].strip().strip(".")
  if domeen.startswith("www."):
    domeen = domeen[4:]

  if not domeen or "." not in domeen or " " in domeen:
    return "-"

  for keelatud in VALISTATUD_MEILIDOMEENID:
    if domeen == keelatud or domeen.endswith("." + keelatud):
      return "-"

  return f"www.{domeen}"


def parsi_ettevotte_leht(url: str) -> dict:
  """Laeb ettevõtte kaardi HTML-i ja eraldab täpselt soovitud väljad."""
  session = requests.Session()
  session.headers.update(HEADERS)

  resp = session.get(url, timeout=20)
  resp.raise_for_status()
  soup = BeautifulSoup(resp.text, "html.parser")

  andmed = {veerg: "" for veerg in VEERUD}

  comp_btn = soup.find(attrs={"data-company_name": True})
  if comp_btn:
    andmed["nimi"] = puhasta_tekst(comp_btn.get("data-company_name", ""))
    andmed["registrikood"] = puhasta_tekst(
        str(comp_btn.get("data-company_reg_code", ""))
    )

  if not andmed["registrikood"]:
    andmed["registrikood"] = leia_ridade_vaartus(soup, ["registrikood"])

  andmed["õiguslik vorm"] = leia_ridade_vaartus(soup, ["õiguslik vorm"])
  andmed["kapital"] = leia_ridade_vaartus(soup, ["kapital"])
  andmed["asutatud"] = leia_ridade_vaartus(soup, ["asutatud"]) or "-"
  andmed["registreeritud"] = leia_ridade_vaartus(soup, ["registreeritud"])
  andmed["põhikiri muudetud"] = loe_pohikiri_muudetud(soup)
  andmed["e-arvete vastuvõtmine"] = leia_ridade_vaartus(
      soup, ["e-arvete vastuvõtmine", "e-arved"]
  )

  andmed["aadress"] = leia_ridade_vaartus(soup, ["aadress"])
  andmed["mobiiltelefon"] = leia_ridade_vaartus(
      soup, ["mobiiltelefon", "telefon"]
  )

  cf_email = soup.find(attrs={"data-cfemail": True})
  if cf_email:
    andmed["elektronposti aadress"] = dekodeeri_cf_email(
        cf_email.get("data-cfemail", "")
    )
  else:
    andmed["elektronposti aadress"] = leia_ridade_vaartus(
        soup, ["elektronposti aadress", "e-post"]
    )

  raw_www = leia_ridade_vaartus(
      soup, ["interneti www aadress", "interneti aadress", "www"]
  )
  andmed["interneti www aadress"] = tuleta_www_epostist(
      email=andmed["elektronposti aadress"],
      praegune_www=raw_www,
  )

  kmkr_plokk = soup.find("div", class_=re.compile(r"\bkmkr-history\b"))
  if kmkr_plokk:
    andmed["käibemaksukohustuslase number"] = leia_ridade_vaartus(
        soup, ["käibemaksukohustuslase number", "kmkr"], juur=kmkr_plokk
    )
  if not andmed["käibemaksukohustuslase number"]:
    andmed["käibemaksukohustuslase number"] = leia_ridade_vaartus(
        soup, ["käibemaksukohustuslase number"]
    )

  mta_andmed = loe_mta_andmed(
      reg_code=andmed["registrikood"],
      company_name=andmed["nimi"],
  )
  for võti, väärtus in mta_andmed.items():
    andmed[võti] = väärtus

  andmed["esindusõigus"] = loe_esindusoigus(soup)
  andmed["nõukogu liikmed"] = loe_nimed_tabelist(
      konteiner_id="council_persons_container",
      tabel_id=None,
      soup=soup,
      pealkiri_märksõna="nõukogu",
      lisa_kood=True,
  )
  andmed["osanikud / omanikud või aktsionärid"] = (
        loe_osanikud_voi_aktsionarid(soup)
    )

  andmed["tegevusala"] = loe_tegevusalad(soup)

  return andmed


def teisenda_exceli_arvuks(vaartus):
  """
    Teisendab arvulise teksti (nt '10', '9013028.21', '1 234,56 EUR') int-iks või float-iks.
    Kui teisendamine pole võimalik (nt '-' või tühi), tagastab algse väärtuse.
    """
  if vaartus is None or isinstance(vaartus, (int, float)):
    return vaartus

  tekst = str(vaartus).strip()
  if not tekst or tekst == "-":
    return vaartus

  puhas = re.sub(r"[\s\xa0\u202f]+", "", tekst)
  puhas = re.sub(r"(?i)(eur|€)", "", puhas).strip()

  if not puhas:
    return vaartus

  if "," in puhas and "." not in puhas:
    puhas = puhas.replace(",", ".")
  elif "," in puhas and "." in puhas:
    if puhas.rfind(",") > puhas.rfind("."):
      puhas = puhas.replace(".", "").replace(",", ".")
    else:
      puhas = puhas.replace(",", "")

  try:
    num = float(puhas)
    if num.is_integer():
      return int(num)
    return num
  except ValueError:
    return vaartus


def loo_xlsx_baitidena(kirjed: list[dict]) -> io.BytesIO:
  """Genereerib ühe või mitme ettevõtte rea põhjal .xlsx faili."""
  wb = Workbook()
  ws = wb.active
  ws.title = "Äriregister"

  ws.append(VEERUD)
  for cell in ws[1]:
    cell.font = Font(bold=True)
    cell.alignment = Alignment(vertical="center")

  for rida_andmed in kirjed:
    rida = []
    for v in VEERUD:
      val = rida_andmed.get(v, "")
      if v in ARVULISED_VEERUD:
        val = teisenda_exceli_arvuks(val)
      rida.append(val)
    ws.append(rida)

  for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    for idx, cell in enumerate(row):
      veerg_nimi = VEERUD[idx]
      if veerg_nimi in ARVULISED_VEERUD and isinstance(cell.value, (int, float)):
        cell.alignment = Alignment(
            wrap_text=True, vertical="top", horizontal="right"
        )
        if isinstance(cell.value, float):
          cell.number_format = "#,##0.00"
        else:
          cell.number_format = "#,##0"
      else:
        cell.alignment = Alignment(wrap_text=True, vertical="top")

  for col in ws.columns:
    read_loigud = []
    for cell in col:
      read_loigud.extend(str(cell.value or "").split("\n"))
    max_pikkus = max((len(rida) for rida in read_loigud), default=10)
    ws.column_dimensions[col[0].column_letter].width = min(max_pikkus + 4, 65)

  puhver = io.BytesIO()
  wb.save(puhver)
  puhver.seek(0)
  return puhver


def loo_csv_baitidena(kirjed: list[dict]) -> io.BytesIO:
  """Genereerib ühe või mitme ettevõtte rea põhjal .csv faili."""
  tekstipuhver = io.StringIO()
  kirjutaja = csv.writer(tekstipuhver, delimiter=";", quoting=csv.QUOTE_MINIMAL)
  kirjutaja.writerow(VEERUD)
  for rida_andmed in kirjed:
    kirjutaja.writerow([rida_andmed.get(v, "") for v in VEERUD])

  baitipuhver = io.BytesIO(tekstipuhver.getvalue().encode("utf-8-sig"))
  baitipuhver.seek(0)
  return baitipuhver


def valideeri_ariregistri_url(url: str) -> None:
  if not url.startswith("https://ariregister.rik.ee/"):
    raise HTTPException(status_code=400, detail="Vigane Äriregistri URL.")


def _hangi_yks_ettevote(url: str) -> dict:
  try:
    return parsi_ettevotte_leht(url)
  except Exception as e:
    raise RuntimeError(
        f"Ettevõtte andmete lugemine ebaõnnestus ({url}): {e}"
    ) from e


def hangi_kirjed_paralleelselt(urls: list[str]) -> list[dict]:
  if not urls:
    raise HTTPException(
        status_code=400, detail="Koondtabelis pole ühtegi ettevõtet."
    )

  for url in urls:
    valideeri_ariregistri_url(url)

  try:
    max_workers = min(8, len(urls))
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
      return list(executor.map(_hangi_yks_ettevote, urls))
  except RuntimeError as e:
    raise HTTPException(status_code=502, detail=str(e))


@app.get("/api/search")
def api_search(q: str = Query(..., min_length=2)):
  try:
    return {"results": otsi_ettevotteid(q)}
  except Exception as e:
    raise HTTPException(status_code=502, detail=f"Otsing ebaõnnestus: {e}")


@app.get("/api/fetch")
def api_fetch(url: str = Query(...)):
  valideeri_ariregistri_url(url)
  try:
    return parsi_ettevotte_leht(url)
  except Exception as e:
    raise HTTPException(
        status_code=502, detail=f"Andmete lugemine ebaõnnestus: {e}"
    )


@app.get("/api/download")
def api_download(
    url: str = Query(...),
    fmt: str = Query("xlsx", pattern="^(xlsx|csv)$"),
):
  valideeri_ariregistri_url(url)
  try:
    andmed = parsi_ettevotte_leht(url)
  except Exception as e:
    raise HTTPException(
        status_code=502, detail=f"Andmete lugemine ebaõnnestus: {e}"
    )

  reg = andmed.get("registrikood") or "ettevote"
  if fmt == "xlsx":
    puhver = loo_xlsx_baitidena([andmed])
    return StreamingResponse(
        puhver,
        media_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        headers={
            "Content-Disposition": f'attachment; filename="ariregister_{reg}.xlsx"'
        },
    )
  else:
    puhver = loo_csv_baitidena([andmed])
    return StreamingResponse(
        puhver,
        media_type="text/csv; charset=utf-8",
        headers={
            "Content-Disposition": f'attachment; filename="ariregister_{reg}.csv"'
        },
    )


@app.post("/api/batch/xlsx")
def api_batch_xlsx(paring: KoondParing):
  kirjed = hangi_kirjed_paralleelselt(paring.urls)
  puhver = loo_xlsx_baitidena(kirjed)
  return StreamingResponse(
      puhver,
      media_type=(
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      ),
      headers={
          "Content-Disposition": 'attachment; filename="ariregister_koond.xlsx"'
      },
  )


@app.post("/api/batch/csv")
def api_batch_csv(paring: KoondParing):
  kirjed = hangi_kirjed_paralleelselt(paring.urls)
  puhver = loo_csv_baitidena(kirjed)
  return StreamingResponse(
      puhver,
      media_type="text/csv; charset=utf-8",
      headers={
          "Content-Disposition": 'attachment; filename="ariregister_koond.csv"'
      },
  )


@app.get("/", response_class=HTMLResponse)
def avaleht():
  return r"""<!DOCTYPE html>
<html lang="et">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Äriregistri andmete eksport</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; max-width: 960px; margin: 40px auto; padding: 0 20px; color: #1f2937; background: #f9fafb; }
    h1 { font-size: 1.5rem; margin-bottom: 0.5rem; }
    h2 { font-size: 1.15rem; margin: 0 0 10px 0; }
    .card { background: #fff; border: 1px solid #e5e7eb; border-radius: 8px; padding: 20px; margin-bottom: 20px; box-shadow: 0 1px 2px rgba(0,0,0,0.04); }
    .search-row { display: flex; gap: 10px; }
    input[type="text"] { flex: 1; padding: 10px 12px; font-size: 1rem; border: 1px solid #d1d5db; border-radius: 6px; }
    button { padding: 10px 16px; font-size: 0.95rem; font-weight: 600; border: none; border-radius: 6px; cursor: pointer; background: #2563eb; color: #fff; }
    button:hover { background: #1d4ed8; }
    button.secondary { background: #059669; }
    button.secondary:hover { background: #047857; }
    button.accent { background: #4f46e5; }
    button.accent:hover { background: #4338ca; }
    button.outline { background: #fff; color: #374151; border: 1px solid #d1d5db; }
    button.outline:hover { background: #f3f4f6; }
    button.small { padding: 6px 10px; font-size: 0.85rem; }
    .match-list, .batch-list { list-style: none; padding: 0; margin: 12px 0 0 0; }
    .match-list li, .batch-list li { padding: 10px; border-bottom: 1px solid #f3f4f6; display: flex; justify-content: space-between; align-items: center; gap: 12px; }
    .match-list li:last-child, .batch-list li:last-child { border-bottom: none; }
    table { width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 0.92rem; }
    th, td { text-align: left; padding: 8px 10px; border-bottom: 1px solid #e5e7eb; vertical-align: top; }
    th { width: 310px; background: #f9fafb; font-weight: 600; color: #374151; }
    .actions { display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 12px; align-items: center; }
    .status { color: #6b7280; font-size: 0.9rem; margin-top: 8px; }
    .error { color: #dc2626; font-weight: 500; margin-top: 8px; }
    .badge { display: inline-block; background: #eef2ff; color: #3730a3; font-weight: 600; padding: 2px 8px; border-radius: 999px; font-size: 0.85rem; }
  </style>
</head>
<body>
  <h1>Äriregistri päring ja tabelarvutuse eksport</h1>

  <div class="card">
    <div class="search-row">
      <input type="text" id="query" placeholder="Sisesta registrikood (nt 11061453) või ettevõtte nimi..." onkeydown="if(event.key==='Enter') otsi()">
      <button onclick="otsi()">Otsi</button>
    </div>
    <div id="status" class="status"></div>
    <div id="error" class="error"></div>
    <ul id="matches" class="match-list"></ul>
  </div>

  <div id="batchCard" class="card" style="display:none;">
    <div class="actions" style="justify-content: space-between; margin-bottom: 6px;">
      <h2>Koondtabeli nimekiri <span id="batchCount" class="badge">0</span></h2>
      <div class="actions" style="margin-bottom: 0;">
        <button class="secondary" onclick="laadiKoondAlla('xlsx')">Laadi koondtabel alla (.xlsx)</button>
        <button class="outline small" onclick="laadiKoondAlla('csv')">Laadi koondtabel alla (.csv)</button>
        <button class="outline small" onclick="tyhjendaKoond()">Tühjenda</button>
      </div>
    </div>
    <ul id="batchList" class="batch-list"></ul>
  </div>

  <div id="resultCard" class="card" style="display:none;">
    <div class="actions">
      <button class="accent" onclick="lisaAktiivneKoondtabelisse()">+ Lisa koondtabelisse</button>
      <button class="secondary" onclick="laadiAlla('xlsx')">Laadi alla Excel (.xlsx)</button>
      <button class="outline" onclick="laadiAlla('csv')">Laadi alla CSV (.csv)</button>
    </div>
    <table>
      <tbody id="resultBody"></tbody>
    </table>
  </div>

  <script>
    let aktiivneUrl = "";
    let aktiivneAndmed = null;
    let koondEttevotted = [];

    function uuendaKoondVaade() {
      const card = document.getElementById("batchCard");
      const listEl = document.getElementById("batchList");
      const countEl = document.getElementById("batchCount");

      countEl.textContent = String(koondEttevotted.length);
      listEl.innerHTML = "";

      if (koondEttevotted.length === 0) {
        card.style.display = "none";
        return;
      }

      card.style.display = "block";
      koondEttevotted.forEach((item, idx) => {
        const li = document.createElement("li");
        const span = document.createElement("span");
        span.textContent = `${idx + 1}. ${item.nimi} (${item.registrikood})`;

        const btn = document.createElement("button");
        btn.className = "outline small";
        btn.textContent = "Eemalda";
        btn.onclick = () => eemaldaKoondist(idx);

        li.appendChild(span);
        li.appendChild(btn);
        listEl.appendChild(li);
      });
    }

    function lisaAktiivneKoondtabelisse() {
      const err = document.getElementById("error");
      err.textContent = "";
      if (!aktiivneUrl || !aktiivneAndmed) return;

      const kood = String(aktiivneAndmed["registrikood"] || "").trim();
      const nimi = String(aktiivneAndmed["nimi"] || "").trim() || "Ettevõte";

      const olemas = koondEttevotted.some(
        x => x.url === aktiivneUrl || (kood && x.registrikood === kood)
      );
      if (!olemas) {
        koondEttevotted.push({
          url: aktiivneUrl,
          nimi: nimi,
          registrikood: kood || "-",
        });
        uuendaKoondVaade();
      }
    }

    function eemaldaKoondist(idx) {
      koondEttevotted.splice(idx, 1);
      uuendaKoondVaade();
    }

    function tyhjendaKoond() {
      koondEttevotted = [];
      uuendaKoondVaade();
    }

    async function laadiKoondAlla(fmt = "xlsx") {
      const err = document.getElementById("error");
      const status = document.getElementById("status");
      err.textContent = "";

      if (koondEttevotted.length === 0) {
        err.textContent = "Koondtabelis pole veel ühtegi ettevõtet.";
        return;
      }

      const onCsv = fmt === "csv";
      const endpoint = onCsv ? "/api/batch/csv" : "/api/batch/xlsx";
      const failinimi = onCsv ? "ariregister_koond.csv" : "ariregister_koond.xlsx";

      status.textContent = `Koostan koondtabelit (${koondEttevotted.length} ettevõtet, ${fmt.toUpperCase()})...`;
      try {
        const res = await fetch(endpoint, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ urls: koondEttevotted.map(x => x.url) }),
        });
        if (!res.ok) {
          const data = await res.json().catch(() => ({}));
          throw new Error(data.detail || "Koondtabeli loomine ebaõnnestus");
        }

        const blob = await res.blob();
        const dlUrl = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = dlUrl;
        a.download = failinimi;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(dlUrl);
        status.textContent = "";
      } catch (e) {
        status.textContent = "";
        err.textContent = e.message;
      }
    }

    async function otsi() {
      const q = document.getElementById("query").value.trim();
      const status = document.getElementById("status");
      const err = document.getElementById("error");
      const matches = document.getElementById("matches");
      const resultCard = document.getElementById("resultCard");

      err.textContent = "";
      matches.innerHTML = "";
      resultCard.style.display = "none";

      if (!q) return;
      status.textContent = "Otsin Äriregistrist...";

      try {
        const res = await fetch(`/api/search?q=${encodeURIComponent(q)}`);
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Otsingu viga");

        const list = data.results || [];
        if (list.length === 0) {
          status.textContent = "Vasteid ei leitud.";
          return;
        }
        if (list.length === 1) {
          status.textContent = "";
          await laeEttevote(list[0].url);
          return;
        }

        status.textContent = `Leiti ${list.length} vastet. Vali sobiv:`;
        list.forEach(item => {
          const li = document.createElement("li");
          li.innerHTML = `<span><strong>${item.name}</strong> (${item.reg_code})</span>`;
          const btn = document.createElement("button");
          btn.textContent = "Vali";
          btn.onclick = () => laeEttevote(item.url);
          li.appendChild(btn);
          matches.appendChild(li);
        });
      } catch (e) {
        status.textContent = "";
        err.textContent = e.message;
      }
    }

    async function laeEttevote(url) {
      const status = document.getElementById("status");
      const err = document.getElementById("error");
      const resultCard = document.getElementById("resultCard");
      const tbody = document.getElementById("resultBody");

      aktiivneUrl = url;
      aktiivneAndmed = null;
      err.textContent = "";
      status.textContent = "Loen ettevõtte kaardi andmeid...";

      try {
        const res = await fetch(`/api/fetch?url=${encodeURIComponent(url)}`);
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Lugemise viga");

        aktiivneAndmed = data;
        tbody.innerHTML = "";
        for (const [k, v] of Object.entries(data)) {
          const tr = document.createElement("tr");
          const th = document.createElement("th");
          th.textContent = k;

          const td = document.createElement("td");
          if (v && String(v).trim() !== "") {
            const read = String(v).replace(/\r/g, "").split("\n");
            read.forEach((rida, idx) => {
              if (idx > 0) {
                td.appendChild(document.createElement("br"));
              }
              td.appendChild(document.createTextNode(rida));
            });
          } else {
            const span = document.createElement("span");
            span.style.color = "#9ca3af";
            span.textContent = "—";
            td.appendChild(span);
          }

          tr.appendChild(th);
          tr.appendChild(td);
          tbody.appendChild(tr);
        }

        status.textContent = "";
        resultCard.style.display = "block";
      } catch (e) {
        status.textContent = "";
        err.textContent = e.message;
      }
    }

    function laadiAlla(fmt) {
      if (!aktiivneUrl) return;
      window.location.href = `/api/download?url=${encodeURIComponent(aktiivneUrl)}&fmt=${fmt}`;
    }
  </script>
</body>
</html>"""
