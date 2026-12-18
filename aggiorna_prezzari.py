"""Prezzari regionali delle opere pubbliche: trova sulle pagine ufficiali delle regioni i file delle
edizioni (Excel, CSV, XML, ZIP, PDF), scarica solo quelli nuovi o cambiati, li legge e salva per ogni
regione ed edizione un CSV uniforme delle voci, più un estratto delle voci utili alla casa.

Uso: python aggiorna_prezzari.py [regione ...]   (vuoto = tutte quelle di fonti.json)
I file originali non restano nella repo: restano solo i CSV e stato.json."""

from __future__ import annotations

import csv
import gzip
import hashlib
import io
import json
import re
import subprocess
import sys
import tempfile
import time
import zipfile
from datetime import date, datetime, timezone
from pathlib import Path
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup

BASE = Path(__file__).resolve().parent
DATI = BASE / "dati"
STATO = DATI / "stato.json"
FONTI = BASE / "fonti.json"
OGGI = date.today()
MAX_BYTES = 400 * 1024 * 1024
ESTENSIONI = (".xlsx", ".xls", ".xlsm", ".csv", ".xml", ".zip", ".pdf", ".ods")
PAROLE_PAGINE = ("prezzar", "prezziar", "elenco prezzi", "elenco regionale", "tariffa", "edizione", "anno ")
PAROLE_FILE_SCARTATE = ("relazione", "delibera", "dgr", "avvertenze", "nota metod", "manuale", "istruzioni",
                        "analisi", "copertina", "errata", "guida", "presentazione", "slide", "verbale")

HEADERS = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) "
                         "Chrome/126.0 Safari/537.36", "Accept-Language": "it-IT,it;q=0.9"}
S = requests.Session()
S.headers.update(HEADERS)

PROXY_ELENCHI = (
    "https://cdn.jsdelivr.net/gh/proxifly/free-proxy-list@main/proxies/countries/IT/data.txt",
    "https://api.proxyscrape.com/v4/free-proxy-list/get?request=display_proxies&proxy_format=protocolipport"
    "&format=text&country=it&timeout=10000",
)
_proxy_per_host: dict[str, dict | None] = {}
_proxy_elenco: list[str] = []


def _elenco_proxy() -> list[str]:
    if not _proxy_elenco:
        for u in PROXY_ELENCHI:
            try:
                for riga in requests.get(u, timeout=60).text.split():
                    if "://" in riga:
                        _proxy_elenco.append(riga.strip().replace("socks5://", "socks5h://"))
            except requests.RequestException:
                pass
    return _proxy_elenco[:60]


def get(url: str, stream: bool = False, timeout: int = 120) -> requests.Response | None:
    """GET diretto; se il sito rifiuta i server di GitHub (403, timeout) prova i proxy pubblici italiani.
    Il traffico resta HTTPS con verifica del certificato: il proxy fa solo da tunnel."""
    host = urlparse(url).netloc
    tentativi = [_proxy_per_host.get(host)] if host in _proxy_per_host else [None]
    for n in range(2):
        for prox in tentativi:
            try:
                r = S.get(url, timeout=timeout, stream=stream, proxies=prox or {}, allow_redirects=True)
                if r.status_code == 200:
                    _proxy_per_host[host] = prox
                    return r
                if r.status_code == 404:
                    return None
            except requests.RequestException:
                pass
        time.sleep(3)
    for p in _elenco_proxy():
        prox = {"http": p, "https": p}
        try:
            r = S.get(url, timeout=(8, 60), stream=stream, proxies=prox)
            if r.status_code == 200:
                print(f"  {host}: uso il proxy {p}")
                _proxy_per_host[host] = prox
                return r
        except requests.RequestException:
            continue
    print(f"  non raggiungibile: {url}")
    return None


# ------------------------------------------------------------------ ricerca dei file
def anno_in(testo: str) -> int | None:
    anni = [int(a) for a in re.findall(r"(?<!\d)(20[12]\d)(?!\d)", testo)]
    anni = [a for a in anni if 2015 <= a <= OGGI.year + 1]
    return max(anni) if anni else None


def pagine_da_provare(pagine: list[str]) -> list[str]:
    """Le pagine con l'anno nell'indirizzo (…/Anno-2026, …-2026) vengono provate anche con l'anno dopo,
    così l'edizione nuova si trova da sola quando la regione la pubblica con lo stesso schema."""
    fuori = []
    for p in pagine:
        fuori.append(p)
        a = anno_in(p)
        if a:
            for nuovo in range(a + 1, OGGI.year + 2):
                fuori.append(p.replace(str(a), str(nuovo)))
    return list(dict.fromkeys(fuori))


def e_file(href: str) -> bool:
    h = href.lower().split("?")[0]
    return h.endswith(ESTENSIONI) or "download" in href.lower() or "allegato.aspx" in href.lower() \
        or "servebinary" in href.lower() or "serveblob" in href.lower() or "/documents/" in href.lower()


def trova_file(cfg: dict) -> list[dict]:
    """Restituisce i file candidati con il testo del link e l'anno dell'edizione."""
    trovati: dict[str, dict] = {}
    for u in cfg.get("file", []):
        trovati[u] = {"url": u, "testo": Path(urlparse(u).path).name, "anno": anno_in(u)}
    da_visitare = [(p, 0) for p in pagine_da_provare(cfg.get("pagine", []))]
    visti = set()
    while da_visitare:
        pagina, livello = da_visitare.pop(0)
        if pagina in visti or len(visti) > 40:
            continue
        visti.add(pagina)
        r = get(pagina)
        if r is None or "html" not in r.headers.get("Content-Type", "html"):
            continue
        soup = BeautifulSoup(r.text, "html.parser")
        anno_pagina = anno_in(soup.title.get_text() if soup.title else "") or anno_in(pagina)
        dominio = urlparse(pagina).netloc
        for a in soup.find_all("a", href=True):
            href = urljoin(r.url, a["href"].strip())
            if not href.startswith("http"):
                continue
            testo = " ".join(a.get_text(" ").split())
            tl = (testo + " " + href).lower()
            if e_file(href):
                if any(s in tl for s in PAROLE_FILE_SCARTATE):
                    continue
                anno = anno_in(testo) or anno_in(href) or anno_pagina
                trovati.setdefault(href, {"url": href, "testo": testo or Path(urlparse(href).path).name,
                                          "anno": anno})
            elif livello < 2 and urlparse(href).netloc.endswith(dominio.split(".", 1)[-1]) \
                    and any(k in tl for k in PAROLE_PAGINE):
                a_link = anno_in(tl)
                if a_link is None or a_link >= OGGI.year - 1:  # solo le edizioni recenti
                    da_visitare.append((href, livello + 1))
    # tiene solo le edizioni più recenti trovate (l'anno in vigore e l'eventuale successivo)
    anni = sorted({f["anno"] for f in trovati.values() if f["anno"]})
    if anni:
        recenti = {a for a in anni if a >= anni[-1] - 1}
        return [f for f in trovati.values() if f["anno"] in recenti or f["anno"] is None]
    return list(trovati.values())


# ------------------------------------------------------------------ lettura dei file
RE_PREZZO = re.compile(r"^-?\d{1,3}(?:[.\s]\d{3})*(?:,\d{1,4})?$|^-?\d+(?:[.,]\d{1,4})?$")
UNITA = r"(?:m[²2³3]?|mq|mc|ml|m\.?l\.?|cad\.?|cadauno|n\.?|nr\.?|kg|t|q\.?l?e?|h|ora|ore|giorno|gg|l|lt|a\s*corpo|%|cm|mm|km|kw|kwp|m2xcm|m3xkm|corpo|mese|anno|ha|pz|coppia|set|kit)"
RE_RIGA_PDF = re.compile(rf"^(?P<desc>.*?)\s+(?P<um>{UNITA})\s+(?:(?:[\d.,]+\s*%?\s+){{0,3}})(?P<prezzo>\d{{1,3}}(?:\.\d{{3}})*,\d{{2,4}}|\d+,\d{{2,4}})\s*$", re.I)
RE_CODICE = re.compile(r"^(?P<cod>[A-Z]{1,6}[0-9]{0,4}[A-Z]?[._\-/]?[A-Z0-9]{1,6}(?:[._\-/][A-Za-z0-9]{1,6}){1,8})\s+(?P<resto>.*)$")


def numero(v) -> float | None:
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace("€", "").replace("\u00a0", " ").strip()
    if not t or not RE_PREZZO.match(t.replace(" ", "")) and not re.match(r"^-?[\d.,]+$", t):
        return None
    t = t.replace(" ", "")
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return None


CHIAVI = {
    "codice": ("codice", "cod.", "cod ", "articolo", "voce", "tariffa", "n. prezzo", "codice voce", "id"),
    "descrizione": ("descrizione", "declaratoria", "denominazione", "descr", "testo"),
    "unita": ("u.m", "um", "unità", "unita", "misura", "u. m."),
    "prezzo": ("prezzo", "importo", "euro", "€", "valore", "costo"),
}


def _colonne(intest: list[str]) -> dict[str, int] | None:
    pos: dict[str, int] = {}
    low = [str(c or "").strip().lower() for c in intest]
    for campo, chiavi in CHIAVI.items():
        for i, c in enumerate(low):
            if i in pos.values() or not c:
                continue
            if campo == "prezzo" and any(x in c for x in ("sicurezza", "manodopera", "mano d", "incidenza", "%")):
                continue
            if any(c == k.strip() or c.startswith(k) or k in c for k in chiavi):
                pos[campo] = i
                break
    if "descrizione" in pos and "prezzo" in pos:
        return pos
    return None


def da_tabella(righe, origine: str) -> list[dict]:
    """Righe di un foglio o CSV: cerca la riga di intestazione nelle prime 40 righe."""
    righe = [list(r) for r in righe]
    pos, inizio = None, 0
    for i, r in enumerate(righe[:40]):
        pos = _colonne([str(c) if c is not None else "" for c in r])
        if pos:
            inizio = i + 1
            break
    if not pos:
        return []
    voci, capitolo = [], ""
    for r in righe[inizio:]:
        def cella(campo):
            j = pos.get(campo)
            return r[j] if j is not None and j < len(r) else None
        desc = " ".join(str(cella("descrizione") or "").split())
        prezzo = numero(cella("prezzo"))
        cod = str(cella("codice") or "").strip()
        if not desc:
            continue
        if prezzo is None:
            if len(desc) < 160:
                capitolo = desc
            continue
        voci.append({"codice": cod, "descrizione": desc, "unita": str(cella("unita") or "").strip(),
                     "prezzo": round(prezzo, 4), "capitolo": capitolo, "file": origine})
    return voci


def leggi_excel(b: bytes, nome: str) -> list[dict]:
    voci = []
    try:
        if nome.lower().endswith((".xlsx", ".xlsm")) or b[:2] == b"PK":
            import openpyxl
            wb = openpyxl.load_workbook(io.BytesIO(b), read_only=True, data_only=True)
            for ws in wb.worksheets:
                voci += da_tabella(ws.iter_rows(values_only=True), f"{nome}#{ws.title}")
        elif nome.lower().endswith(".ods"):
            import pandas as pd
            for foglio, df in pd.read_excel(io.BytesIO(b), sheet_name=None, header=None, engine="odf").items():
                voci += da_tabella(df.where(df.notna(), None).values.tolist(), f"{nome}#{foglio}")
        else:
            import xlrd
            wb = xlrd.open_workbook(file_contents=b)
            for ws in wb.sheets():
                voci += da_tabella((ws.row_values(i) for i in range(ws.nrows)), f"{nome}#{ws.name}")
    except Exception as e:  # file danneggiato o formato diverso dall'estensione
        print(f"    {nome}: Excel non leggibile ({str(e)[:80]})")
    return voci


def leggi_csv(b: bytes, nome: str) -> list[dict]:
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            t = b.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    sep = max((";", ",", "\t", "|"), key=lambda s: t[:5000].count(s))
    return da_tabella(csv.reader(io.StringIO(t), delimiter=sep), nome)


def leggi_xml(b: bytes, nome: str) -> list[dict]:
    """XML dei prezzari (formati diversi da regione a regione): per ogni elemento che ha tra i figli
    o gli attributi una descrizione e un prezzo, prende codice, descrizione, unità e prezzo."""
    from lxml import etree
    try:
        root = etree.fromstring(b, etree.XMLParser(recover=True, huge_tree=True))
    except Exception as e:
        print(f"    {nome}: XML non leggibile ({str(e)[:80]})")
        return []
    if root is None:
        return []

    def nome_tag(el):
        return etree.QName(el).localname.lower() if isinstance(el.tag, str) else ""

    def campo(el, chiavi):
        for k, v in el.attrib.items():
            if any(c in k.lower() for c in chiavi):
                return v
        for f in el:
            n = nome_tag(f)
            if any(c in n for c in chiavi):
                t = " ".join("".join(f.itertext()).split())
                if t:
                    return t
        return None

    voci = []
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        prezzo = numero(campo(el, ("prezzo", "price", "importo", "valore")))
        desc = campo(el, ("descr", "declar", "testo", "desc"))
        if prezzo is None or not desc:
            continue
        voci.append({"codice": campo(el, ("codice", "code", "cod", "id")) or "", "descrizione": desc,
                     "unita": campo(el, ("um", "unita", "misura", "unit")) or "", "prezzo": round(prezzo, 4),
                     "capitolo": "", "file": nome})
    return voci


def leggi_pdf(b: bytes, nome: str) -> list[dict]:
    """PDF con testo: pdftotext -layout, poi ogni voce è un codice seguito dalla descrizione (anche su più
    righe) che termina con unità di misura e prezzo. I PDF senza testo (scansioni) vengono saltati."""
    with tempfile.NamedTemporaryFile(suffix=".pdf") as f:
        f.write(b)
        f.flush()
        try:
            testo = subprocess.run(["pdftotext", "-layout", f.name, "-"], capture_output=True,
                                   timeout=900).stdout.decode("utf-8", "replace")
        except Exception as e:
            print(f"    {nome}: pdftotext non riuscito ({e})")
            return []
    voci = voci_da_testo(testo, nome)
    if not voci and len(testo.strip()) < 200:
        print(f"    {nome}: PDF senza testo (scansione), saltato")
    return voci


def voci_da_testo(testo: str, nome: str) -> list[dict]:
    voci, cod, buf, capitolo = [], "", [], ""
    for riga in testo.splitlines():
        r = " ".join(riga.split())
        if not r or re.match(r"^(pag\.?|pagina)?\s*-?\s*\d+\s*-?$", r, re.I) or r.upper().startswith(("CODICE DESCRIZIONE", "PREZZARIO")):
            continue
        m = RE_CODICE.match(r)
        if m:
            cod, buf = m.group("cod"), [m.group("resto")]
        elif cod:
            buf.append(r)
        else:
            continue
        mm = RE_RIGA_PDF.match(" ".join(buf))
        if mm and cod:
            p = numero(mm.group("prezzo"))
            if p is not None:
                voci.append({"codice": cod, "descrizione": " ".join(mm.group("desc").split())[:2000],
                             "unita": mm.group("um"), "prezzo": round(p, 4), "capitolo": capitolo, "file": nome})
            cod, buf = "", []
        elif m and len(" ".join(buf)) < 120 and r.isupper():
            capitolo = " ".join(buf)
    return voci


def leggi(b: bytes, nome: str) -> list[dict]:
    n = nome.lower().split("?")[0]
    if b[:4] == b"%PDF" or n.endswith(".pdf"):
        return leggi_pdf(b, nome)
    if b[:2] == b"PK" and not n.endswith((".xlsx", ".xlsm", ".ods")):
        voci = []
        try:
            with zipfile.ZipFile(io.BytesIO(b)) as z:
                if "xl/workbook.xml" in z.namelist():
                    return leggi_excel(b, nome + ".xlsx")
                for info in z.infolist():
                    if info.is_dir() or info.file_size > MAX_BYTES:
                        continue
                    sub = info.filename
                    if sub.lower().endswith(ESTENSIONI) and not any(s in sub.lower() for s in PAROLE_FILE_SCARTATE):
                        voci += leggi(z.read(info), f"{nome}/{sub}")
        except zipfile.BadZipFile:
            pass
        return voci
    if n.endswith((".xlsx", ".xlsm", ".xls", ".ods")) or b[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return leggi_excel(b, nome)
    if n.endswith(".xml") or b.lstrip()[:5] == b"<?xml":
        return leggi_xml(b, nome)
    if n.endswith(".csv"):
        return leggi_csv(b, nome)
    return []


# ------------------------------------------------------------------ voci utili alla casa
CATEGORIE_CASA = {  # in ordine: vince la prima categoria che corrisponde
    "demolizioni_smaltimenti": ("demolizione", "rimozione", "smontaggio", "trasporto a discarica", "conferimento"),
    "bagno": ("sanitari", "vaso igienico", "wc", "lavabo", "bidet", "piatto doccia", "box doccia", "vasca da bagno",
              "rubinetteria", "miscelatore"),
    "pavimenti_rivestimenti": ("pavimento", "pavimentazione interna", "piastrell", "gres", "parquet", "rivestimento in ceram",
                               "battiscopa", "massetto"),
    "tinteggiature_intonaci": ("tinteggiatura", "pittura", "idropittura", "intonaco", "rasatura", "stuccatura"),
    "cappotto_isolamento": ("cappotto", "isolamento termico", "pannelli isolanti", "lana di roccia", "polistirene", "xps",
                            "fibra di legno", "coibentazione"),
    "infissi": ("serrament", "finestra", "infisso", "portafinestra", "persian", "tapparell", "avvolgibil", "vetrocamera",
                "porta interna", "portoncino", "porta blindata", "zanzarier"),
    "impianto_elettrico": ("punto luce", "punto presa", "presa di corrente", "quadro elettrico", "interruttore",
                           "differenziale", "impianto elettrico"),
    "impianto_idraulico": ("impianto idrico", "tubazione in multistrato", "punto acqua", "scarico", "collettore",
                           "scaldacqua", "boiler"),
    "riscaldamento_raffrescamento": ("caldaia", "pompa di calore", "radiatore", "termosifone", "ventilconvettore",
                                     "climatizzatore", "split", "pannelli radianti", "riscaldamento a pavimento",
                                     "termostato", "valvola termostatica"),
    "fotovoltaico_solare": ("fotovoltaic", "solare termico", "collettore solare", "inverter", "accumulo"),
    "tetto": ("copertura", "tegol", "coppi", "guaina", "impermeabilizzazione", "lattoneria", "grondaia", "pluviale",
              "lucernario"),
    "cartongesso_tramezzi": ("cartongesso", "tramezz", "controsoffitt", "parete divisoria"),
    "giardino_esterni": ("prato", "tappeto erboso", "siepe", "potatura", "irrigazione", "recinzione", "cancello",
                         "pavimentazione esterna", "autobloccanti", "messa a dimora"),
    "manodopera": ("operaio specializzato", "operaio qualificato", "operaio comune"),
}


def categoria(desc: str) -> str:
    d = desc.lower()
    for cat, parole in CATEGORIE_CASA.items():
        if any(p in d for p in parole):
            return cat
    return ""


# ------------------------------------------------------------------ salvataggio
CAMPI = ["regione", "edizione", "codice", "descrizione", "unita", "prezzo", "capitolo", "categoria_casa", "file"]


def scrivi(path: Path, righe: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    apri = (lambda p: io.TextIOWrapper(gzip.GzipFile(p, "wb", mtime=0), encoding="utf-8", newline="")) \
        if path.suffix == ".gz" else (lambda p: p.open("w", encoding="utf-8", newline=""))
    with apri(path) as f:
        w = csv.DictWriter(f, fieldnames=CAMPI, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(righe)


def salva_edizione(regione: str, anno: int, voci: list[dict]) -> int:
    viste, uniche = set(), []
    for v in voci:
        k = (v["codice"], v["descrizione"][:200], v["unita"], v["prezzo"])
        if k in viste:
            continue
        viste.add(k)
        v.update(regione=regione, edizione=anno, categoria_casa=categoria(v["descrizione"]))
        uniche.append(v)
    uniche.sort(key=lambda v: (v["codice"], v["descrizione"]))
    cartella = DATI / "regioni" / regione
    for vecchio in cartella.glob(f"{anno}_voci.csv*"):
        vecchio.unlink()
    tutto = cartella / f"{anno}_voci.csv"
    scrivi(tutto, uniche)
    if tutto.stat().st_size > 50 * 1024 * 1024:  # limite consigliato da GitHub per file
        tutto.unlink()
        scrivi(cartella / f"{anno}_voci.csv.gz", uniche)
    scrivi(cartella / f"{anno}_casa.csv", [v for v in uniche if v["categoria_casa"]])
    return len(uniche)


def riepilogo_casa(stato: dict) -> None:
    """Un solo file con le voci utili alla casa dell'edizione più recente di ogni regione."""
    righe = []
    for regione, info in sorted(stato.get("regioni", {}).items()):
        ed = info.get("edizione_corrente")
        p = DATI / "regioni" / regione / f"{ed}_casa.csv"
        if ed and p.exists():
            with p.open(encoding="utf-8") as f:
                righe += list(csv.DictReader(f, delimiter=";"))
    if righe:
        scrivi(DATI / "casa_tutte_le_regioni.csv", righe)


def scarica(c: dict, firma_prec: str = "") -> tuple[bytes | None, str, str]:
    """Scarica un file. Se ETag, Last-Modified e dimensione sono uguali all'ultima volta non lo scarica
    (restituisce None e la firma): così i controlli settimanali leggono solo le intestazioni."""
    r = get(c["url"], stream=True, timeout=300)
    if r is None:
        return None, "", ""
    n_dich = int(r.headers.get("Content-Length") or 0)
    firma = f"{r.headers.get('ETag', '')}|{r.headers.get('Last-Modified', '')}|{n_dich}"
    if firma_prec and firma == firma_prec and firma != "||0":
        r.close()
        return None, "", firma
    if n_dich > MAX_BYTES:
        print(f"  troppo grande, saltato: {c['url']}")
        r.close()
        return None, "", firma
    nome = c["testo"][:80] or Path(urlparse(c["url"]).path).name
    if not re.search(r"\.\w{2,4}$", nome):
        m = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)', r.headers.get("Content-Disposition", ""))
        nome = m.group(1) if m else nome + Path(urlparse(c["url"]).path).suffix
    return r.content, nome, firma


def main() -> int:
    fonti = {k: v for k, v in json.loads(FONTI.read_text(encoding="utf-8")).items() if not k.startswith("_")}
    scelte = sys.argv[1:] or list(fonti)
    stato = json.loads(STATO.read_text(encoding="utf-8")) if STATO.exists() else {}
    stato.setdefault("file", {})
    stato.setdefault("regioni", {})
    for regione in scelte:
        cfg = fonti[regione]
        print(f"== {cfg['nome']}", flush=True)
        try:
            candidati = trova_file(cfg)
        except Exception as e:
            print(f"  errore nella ricerca: {e}")
            continue
        print(f"  {len(candidati)} file trovati")
        # 1) quali edizioni hanno file nuovi o cambiati (confronto dell'impronta del contenuto)
        letti: dict[str, tuple[bytes, str]] = {}
        cambiate: set[int] = set()
        for c in candidati:
            c["anno"] = c["anno"] or OGGI.year
            prec = stato["file"].get(c["url"], {})
            b, nome, firma = scarica(c, prec.get("firma", ""))
            if b is None:
                continue
            impronta = hashlib.sha256(b).hexdigest()
            if prec.get("sha256") == impronta:
                prec["firma"] = firma
                continue
            letti[c["url"]] = (b, nome)
            stato["file"][c["url"]] = {"regione": regione, "anno": c["anno"], "sha256": impronta, "firma": firma,
                                       "letto": str(OGGI)}
            cambiate.add(c["anno"])
        # 2) ogni edizione cambiata si rilegge intera, così il CSV contiene tutti i suoi file
        for anno in sorted(cambiate):
            voci = []
            for c in candidati:
                if c["anno"] != anno:
                    continue
                b, nome = letti.get(c["url"]) or scarica(c)[:2]
                if b is None:
                    continue
                v = leggi(b, nome)
                stato["file"].setdefault(c["url"], {"regione": regione, "anno": anno,
                                                    "sha256": hashlib.sha256(b).hexdigest()})["voci"] = len(v)
                print(f"  {nome}: {len(v)} voci (edizione {anno})")
                voci += v
            letti.clear()
            if not voci:
                print(f"  edizione {anno}: nessuna voce leggibile (vedi i file in stato.json con voci = 0)")
                continue
            n = salva_edizione(regione, anno, voci)
            stato["regioni"].setdefault(regione, {})[str(anno)] = {"voci": n, "aggiornato": str(OGGI)}
            print(f"  edizione {anno}: {n} voci salvate")
        if not cambiate:
            print("  nessuna novità")
        anni = sorted(int(a) for a in stato["regioni"].get(regione, {}) if a.isdigit())
        if anni:
            stato["regioni"][regione]["edizione_corrente"] = anni[-1]
        stato["ultimo_controllo"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
        STATO.parent.mkdir(parents=True, exist_ok=True)
        STATO.write_text(json.dumps(stato, indent=1, ensure_ascii=False, sort_keys=True), encoding="utf-8")
    riepilogo_casa(stato)
    return 0


if __name__ == "__main__":
    sys.exit(main())
