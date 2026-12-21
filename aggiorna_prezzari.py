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
from urllib.parse import unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup

import proxy_it

BASE = Path(__file__).resolve().parent
DATI = BASE / "dati"
STATO = DATI / "stato.json"
FONTI = BASE / "fonti.json"
OGGI = date.today()
MAX_BYTES = 400 * 1024 * 1024
VERSIONE_LETTORE = 4  # si alza quando cambiano i lettori: le edizioni lette con una versione vecchia si rileggono
ESTENSIONI = (".xlsx", ".xls", ".xlsm", ".csv", ".xml", ".zip", ".pdf", ".ods")
PAROLE_PAGINE = ("prezzar", "prezziar", "elenco prezzi", "elenco regionale", "tariffa", "edizione", "anno ")
PAROLE_FILE_SCARTATE = ("relazione", "delibera", "avvertenze", "nota metod", "notametod", "manuale", "istruzioni",
                        "analisi", "copertina", "errata", "guida", "presentazione", "slide", "verbale", "indice",
                        "norme misurazione", "costi parametrici", "chiariment", "comunicat", "covid",
                        "bollettino", "sicurezza anti")

# User-Agent breve: alcuni siti (per esempio la Regione Marche) servono una pagina diversa a quello completo di Chrome
HEADERS = {"User-Agent": "Mozilla/5.0"}
S = requests.Session()
S.headers.update(HEADERS)

_host_irraggiungibili: set[str] = set()
MINUTI_PER_REGIONE = 30
_scadenza_regione: list = [float("inf"), False]


def get(url: str, stream: bool = False, timeout: int = 120) -> requests.Response | None:
    """GET tramite i proxy pubblici italiani (proxy_it.py, come in notizie-portale); direttamente solo se nessun
    proxy risponde. Il traffico resta HTTPS con verifica del certificato: il proxy fa solo da tunnel."""
    host = urlparse(url).netloc
    if time.time() > _scadenza_regione[0]:
        if not _scadenza_regione[1]:
            print("  tempo per questa regione finito: il resto si riprova al prossimo giro", flush=True)
            _scadenza_regione[1] = True
        return None
    if host in _host_irraggiungibili:
        return None
    for n in range(2):
        try:
            r = proxy_it.get_o_diretto(S, url, timeout_proxy=(8, 60), timeout=timeout, stream=stream,
                                       allow_redirects=True)
        except requests.RequestException as e:
            print(f"  {host}: {str(e)[:120]}")
            r = None
        if r is not None:
            if r.status_code == 200:
                return r
            if r.status_code in (404, 410):
                return None
            # rifiuto esplicito del sito (403, 429...): non si aggira cambiando proxy
            print(f"  risposta {r.status_code} da {url}")
            return None
        time.sleep(3)
    print(f"  non raggiungibile: {url}")
    _host_irraggiungibili.add(host)  # né con i proxy né diretto: inutile riprovare in questo giro
    return None


# ------------------------------------------------------------------ ricerca dei file
def formato(f: dict) -> int:
    """Ordine di lettura dei formati: Excel, XML, CSV o sconosciuto, PDF."""
    t = (f["url"] + " " + f["testo"]).lower()
    for n, chiavi in enumerate((("xlsx", "xls", ".ods", "excel"), ("xml",), ("csv",), ("pdf",))):
        if any(k in t for k in chiavi):
            return n
    return 2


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


RE_CONDIVISIONE = re.compile(r"/(?:index\.php/)?s/[A-Za-z0-9]{10,}/?$")  # cartelle condivise Nextcloud/ownCloud


def e_file(href: str) -> bool:
    h = href.lower().split("?")[0]
    if RE_CONDIVISIONE.search(href.split("?")[0]):
        return True
    return h.endswith(ESTENSIONI) or "download" in href.lower() or "allegato.aspx" in href.lower() \
        or "servebinary" in href.lower() or "serveblob" in href.lower() or "/documents/" in href.lower() \
        or "fecore02.sto" in href.lower()  # albo online urbi (Molise): allegati delle delibere


def file_da_ckan(c: dict) -> list[dict]:
    """Portali open data CKAN (Toscana: dati.toscana.it, un dataset per anno «prezzario-lavori-AAAA», un file per
    provincia). Prende la risorsa indicata (es. Firenze, CSV) di ogni anno."""
    out = []
    r = get(f"{c['base']}/api/3/action/package_search?q=name:{c['pacchetti']}*&rows=50")
    if r is None:
        return out
    for pk in r.json().get("result", {}).get("results", []):
        m = re.fullmatch(re.escape(c["pacchetti"]) + r"(20\d\d)", pk.get("name", ""))
        if not m:
            continue
        for ris in pk.get("resources", []):
            if c["risorsa"].lower() in (ris.get("name") or "").lower() \
                    and (ris.get("format") or "").upper() == c["formato"].upper():
                out.append({"url": ris["url"], "testo": ris.get("name") or "", "anno": int(m.group(1))})
    return out


def file_cartella_drive(url: str, profondita: int = 1) -> list[dict]:
    """File di una cartella pubblica di Google Drive (e delle sue sottocartelle), con il link di download diretto.
    La pagina della cartella elenca ogni elemento con data-id e un'etichetta «nome Tipo Shared»."""
    r = get(url)
    if r is None:
        return []
    out = []
    for m in re.finditer(r'data-id="([A-Za-z0-9_-]{20,})"', r.text):
        pezzo = r.text[m.end():m.end() + 6000]
        e = re.search(r'aria-label="([^"]+?) (Shared folder|PDF|Microsoft Excel|Compressed Archive|XML|Unknown File|'
                      r'Text|Binary File|Google Sheets)[^"]*"', pezzo)
        if not e:
            continue
        nome, tipo = html_unescape(e.group(1)), e.group(2)
        if tipo == "Shared folder":
            if profondita > 0:
                out += file_cartella_drive(f"https://drive.google.com/drive/folders/{m.group(1)}", profondita - 1)
            continue
        u = f"https://drive.usercontent.google.com/download?id={m.group(1)}&export=download&confirm=t"
        if all(x["url"] != u for x in out):
            out.append({"url": u, "testo": nome})
    return out


def html_unescape(t: str) -> str:
    import html
    return html.unescape(t)


def trova_file(cfg: dict) -> list[dict]:
    """Restituisce i file candidati con il testo del link e l'anno dell'edizione."""
    trovati: dict[str, dict] = {}
    for u in cfg.get("file", []):
        trovati[u] = {"url": u, "testo": Path(urlparse(u).path).name, "anno": anno_in(u)}
    for modello in cfg.get("file_modello", []):  # indirizzi con l'anno dentro (Liguria): anno prossimo, in corso, scorso
        for anno in (OGGI.year + 1, OGGI.year, OGGI.year - 1):
            u = modello.format(anno=anno)
            trovati[u] = {"url": u, "testo": Path(urlparse(u).path).name, "anno": anno}
    if cfg.get("ckan"):
        for f in file_da_ckan(cfg["ckan"]):
            trovati.setdefault(f["url"], f)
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
        for _ in range(4):  # alcuni siti a volte rispondono con una pagina ridotta: si riprova con una sessione nuova
            if livello > 0 or any(e_file(urljoin(r.url, h)) for h in re.findall(r'href="([^"]+)"', r.text)):
                break
            time.sleep(5)
            S.cookies.clear()
            r = get(pagina) or r
        soup = BeautifulSoup(r.text, "html.parser")
        intestazioni = " ".join(h.get_text(" ") for h in soup.find_all(["h1", "h2"])[:3])
        anno_pagina = anno_in(soup.title.get_text() if soup.title else "") or anno_in(pagina) \
            or anno_in(intestazioni) or (OGGI.year if livello == 0 else None)
        dominio = urlparse(pagina).netloc
        for a in soup.find_all("a", href=True):
            href = urljoin(r.url, a["href"].strip())
            if not href.startswith("http"):
                continue
            testo = " ".join(a.get_text(" ").split())
            if len(testo) < 12 and a.get("title"):  # link «FILE» / «P7M» con il nome vero nel title (urbi)
                testo = " ".join(a["title"].split())
            tl = (testo + " " + href).lower()
            if "drive.google.com/drive/folders/" in href:  # Puglia: il prezzario è in una cartella Google Drive
                for f in file_cartella_drive(href):
                    if any(w in f["testo"].lower() for w in PAROLE_FILE_SCARTATE):
                        continue
                    f["anno"] = anno_in(f["testo"]) or anno_in(testo) or anno_pagina
                    trovati.setdefault(f["url"], f)
                continue
            if e_file(href):
                scarta = [w for w in PAROLE_FILE_SCARTATE if w in tl]
                if scarta and not (scarta == ["analisi"] and re.search(r"elenco (articoli|prezzi)", testo.lower())):
                    continue  # "Elenco articoli ed analisi" (Sardegna) contiene l'elenco prezzi: si tiene
                if RE_CONDIVISIONE.search(href.split("?")[0]):
                    href = href.split("?")[0].rstrip("/") + "/download"
                anno = anno_in(testo) or anno_in(href) or anno_pagina
                trovati.setdefault(href, {"url": href, "testo": testo or Path(urlparse(href).path).name,
                                          "anno": anno})
            elif livello < 2 and urlparse(href).netloc.endswith(dominio.split(".", 1)[-1]) \
                    and any(k in tl for k in PAROLE_PAGINE):
                a_link = anno_in(tl)
                if a_link is None or a_link >= OGGI.year - 2:  # solo le edizioni recenti
                    da_visitare.append((href, livello + 1))
    for k in [k for k in trovati if any(e.lower() in (k + " " + trovati[k]["testo"]).lower()
                                        for e in cfg.get("escludi", []))]:
        del trovati[k]
    # tiene solo le edizioni più recenti trovate (l'anno in vigore e l'eventuale successivo)
    anni = sorted({f["anno"] for f in trovati.values() if f["anno"]})
    if anni:
        recenti = {a for a in anni if a >= anni[-1] - 1}
        scelti = [f for f in trovati.values() if f["anno"] in recenti]
        return scelti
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
    t = re.sub(r"(?i)\s*(euro|eur)\.?$", "", str(v).strip().replace("€", "").replace("\u00a0", " ")).strip()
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
    "codice": ("codice completo", "codice voce", "codice", "cod.", "cod ", "tariffa", "n. prezzo", "numero d'ordine",
               "n. d'ordine", "n. ordine", "n.ord", "articolo", "id"),
    "descrizione": ("descrizione", "declaratoria", "denominazione", "descr", "testo"),
    "unita": ("u.m", "um", "unità", "unita", "misura", "u. m."),
    "prezzo": ("prezzo", "importo", "euro", "€", "valore", "costo"),
}


def _colonne(intest: list[str]) -> dict[str, int] | None:
    def pulisci(c) -> str:
        t = str(c or "").replace("_x000D_", " ").replace("_x000A_", " ")  # a capo salvati come testo (Marche)
        t = " ".join(t.split())
        # «D E S C R I Z I O N E   D E L L A …»: lettere spaziate
        if re.fullmatch(r"(?:\S ){3,}\S.*", t) and sum(len(w) == 1 for w in t.split()) > len(t.split()) * 0.7:
            t = re.sub(r"(?<=\S) (?=\S(?: |$))", "", t)
        return t.lower()

    low = [pulisci(c) for c in intest]
    pos: dict[str, int] = {}

    def cerca(campo, chiavi, esclusi=()):
        for k in chiavi:  # in ordine di preferenza
            for n, c in enumerate(low):
                if n in pos.values() or not c or any(e in c for e in esclusi):
                    continue
                if c == k.strip() or c.startswith(k) or k in c:
                    pos[campo] = n
                    return

    cerca("codice", CHIAVI["codice"], ("descrizione", "declaratoria"))
    cerca("prezzo", ("prezzo", "importo", "euro", "€", "valore", "costo"),
          ("sicurezza", "manodopera", "mano d", "incidenza", "%", "senza", "lettere", "s.g.", "netto"))
    cerca("unita", CHIAVI["unita"])
    cerca("descrizione", CHIAVI["descrizione"] + ("articolo", "voce"))
    cerca("capitolo", ("sottocapitolo", "capitolo", "categoria"))
    if "descrizione" in pos and low[pos["descrizione"]] == "descrizione breve":  # Liguria: breve + estesa
        altra = [n for n, c in enumerate(low) if c == "descrizione" and n not in pos.values()]
        if altra:
            pos["descrizione2"] = altra[0]
    if low[pos.get("descrizione", -1)] in ("articolo", "sottovoce") if "descrizione" in pos else False:
        cerca("voce", ("voce",))  # Toscana: «Voce» (testo principale) + «Articolo» (variante)
    if "descrizione" in pos and "prezzo" in pos:
        return pos
    return None


def da_tabella(righe, origine: str) -> list[dict]:
    """Righe di un foglio o CSV: cerca la riga di intestazione nelle prime 40 righe."""
    righe = [list(r) for r in righe]
    pos, inizio = None, 0
    for i, r in enumerate(righe[:3000]):  # alcuni file hanno pagine di indice e avvertenze prima della tabella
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
        if "descrizione2" in pos and cella("descrizione2"):
            d2 = " ".join(str(cella("descrizione2")).split())
            desc = f"{desc} - {d2}" if desc and d2 not in desc else (desc or d2)
        if "voce" in pos and cella("voce"):
            voce = " ".join(str(cella("voce")).split())
            desc = f"{voce} - {desc}" if desc and desc not in voce else voce
        prezzo = numero(cella("prezzo"))
        if "capitolo" in pos and cella("capitolo"):
            capitolo = " ".join(str(cella("capitolo")).split())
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
        if nome.lower().endswith(".ods") or b[:80].find(b"opendocument.spreadsheet") >= 0:
            import pandas as pd
            for foglio, df in pd.read_excel(io.BytesIO(b), sheet_name=None, header=None, engine="odf").items():
                voci += da_tabella(df.where(df.notna(), None).values.tolist(), f"{nome}#{foglio}")
        elif nome.lower().endswith((".xlsx", ".xlsm")) or b[:2] == b"PK":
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
    csv.field_size_limit(10_000_000)
    return da_tabella(csv.reader(io.StringIO(t, newline=""), delimiter=sep), nome)


def leggi_xml(b: bytes, nome: str) -> list[dict]:
    """XML dei prezzari (formati diversi da regione a regione): ogni elemento con un prezzo (attributo o figlio
    val/prezzo/importo) e una descrizione (attributo, figlio o testo dell'elemento) è una voce; la descrizione
    estesa e il titolo si prendono dagli elementi sopra (sint/estesa/desc), come nel formato del Veneto."""
    from lxml import etree
    try:
        root = etree.fromstring(b, etree.XMLParser(recover=True, huge_tree=True))
    except Exception as e:
        print(f"    {nome}: XML non leggibile ({str(e)[:80]})")
        return []
    if root is None:
        return []
    if any(isinstance(e.tag, str) and etree.QName(e).localname == "prodotto" for e in root.iter()):
        return leggi_six(root, nome)

    def loc(el):
        return etree.QName(el).localname.lower() if isinstance(el.tag, str) else ""

    def attr(el, chiavi, esatte=()):
        for k, v in el.attrib.items():
            kl = k.lower()
            if kl in esatte or any(c in kl for c in chiavi):
                return v
        return None

    def figlio(el, chiavi):
        for f in el:
            if any(c in loc(f) for c in chiavi):
                t = " ".join("".join(f.itertext()).split())
                if t:
                    return t
        return None

    cache: dict = {}

    def sopra(a, chiavi):
        k = (id(a), chiavi)
        if k not in cache:
            cache[k] = figlio(a, chiavi) or ""
        return cache[k]

    voci = []
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        p = numero(attr(el, ("prezzo", "price", "importo", "valore"), ("val",)) or figlio(el, ("prezzo", "price", "importo")))
        if p is None:
            continue
        desc = attr(el, ("descr", "declar"), ("desc",)) or figlio(el, ("descr", "declar", "testo", "sint")) \
            or (" ".join((el.text or "").split()) if len(el) == 0 else "")
        titolo, estesa = "", ""
        for n_su, a in enumerate(el.iterancestors()):
            if n_su > 3:  # titolo e descrizione estesa stanno negli elementi appena sopra la voce
                break
            titolo = titolo or sopra(a, ("sint", "titolo"))
            estesa = estesa or sopra(a, ("estesa", "descrizione_estesa"))
            if titolo and estesa:
                break
        if not desc:
            desc = titolo
        elif titolo and not desc.lower().startswith(titolo.lower()[:25]):
            desc = f"{titolo} - {desc}"
        if not desc:
            continue
        voci.append({"codice": attr(el, ("codice", "code"), ("cod", "id")) or figlio(el, ("codice",)) or "",
                     "descrizione": desc[:500], "dettaglio": estesa[:1500],
                     "unita": attr(el, ("unita", "misura", "unit"), ("um", "umi")) or figlio(el, ("um", "unita")) or "",
                     "prezzo": round(p, 4), "capitolo": "", "file": nome})
    return voci


def leggi_six(root, nome: str) -> list[dict]:
    """Formato SIX (six.xsd), usato da molte regioni: elementi <prodotto> con prdId, descrizione breve/estesa,
    unità di misura per id e <prdQuotazione valore=...>; le voci madri (voce="true") danno il titolo."""
    from lxml import etree

    def loc(e):
        return etree.QName(e).localname if isinstance(e.tag, str) else ""

    unita = {}
    for u in root.iter():
        if loc(u) == "unitaDiMisura":
            d = next((x for x in u if loc(x) == "udmDescrizione"), None)
            unita[u.get("unitaDiMisuraId")] = (d.get("breve") if d is not None else "") or u.get("simbolo", "")
    voci, madri = [], {}
    for pr in root.iter():
        if loc(pr) != "prodotto":
            continue
        cod = pr.get("prdId") or ""
        d = next((x for x in pr if loc(x) == "prdDescrizione"), None)
        breve = (d.get("breve") if d is not None else "") or ""
        estesa = (d.get("estesa") if d is not None else "") or ""
        q = next((x for x in pr if loc(x) == "prdQuotazione"), None)
        if q is None or q.get("valore") in (None, ""):
            if cod:
                madri[cod] = (estesa or breve)
            continue
        p = numero(q.get("valore"))
        if p is None:
            continue
        titolo, dettaglio = "", ""
        for k in range(cod.count("."), 0, -1):
            m = madri.get(cod.rsplit(".", cod.count(".") - k + 1)[0])
            if m:
                dettaglio = m
                break
        desc = estesa or breve
        if dettaglio and len(desc) < 200 and not desc.lower().startswith(dettaglio.lower()[:25]):
            titolo = dettaglio.split(":")[0][:200]
            desc = f"{titolo} - {desc}"
        voci.append({"codice": cod, "descrizione": " ".join(desc.split())[:500], "dettaglio": " ".join(dettaglio.split())[:1500],
                     "unita": unita.get(pr.get("unitaDiMisuraId"), ""), "prezzo": round(p, 4), "capitolo": "",
                     "file": nome})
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


RE_COD_TOKEN = re.compile(r"^(?P<cod>[A-Z]{2,8}\d{0,4}[A-Z]?(?:[._\-/][A-Za-z0-9]{1,8}){1,9})(?=\s|$)")
RE_COD_SOLO_INIZIO = re.compile(r"^[A-Z]{2,8}\d{0,4}(?:[._\-][A-Z]{1,4})*[._\-]$")  # "VEN26-" a capo, il resto del codice sotto
RE_COD_CONTINUA = re.compile(r"^((?:[A-Z]{1,3}[.\-]){0,2}\d{1,3}(?:[._][A-Za-z0-9]{1,6}){1,8})(?=\s|$)")
RE_PREZZO_FINE = re.compile(
    rf"(?:^|\s{{2,}})(?P<um>{UNITA})\s++(?:(?:€\s*+)?-?[\d.,]++(?:\s*+%)?\s++){{0,3}}(?:€\s*+)?(?P<prezzo>\d{{1,3}}(?:\.\d{{3}})*,\d{{2,4}}|\d+,\d{{2,4}})\s*$",
    re.I)
RE_PEZZO_COD = re.compile(r"[A-Z0-9][A-Za-z0-9._\-]{0,15}")
RE_LETTERE = re.compile(r"^[a-zàèéìòù]+/\d{2}$", re.I)  # prezzo in lettere ("trentadue/22")


# prezzo seguito da altre colonne (incidenza manodopera, sicurezza): "m   10,94 €   0,00   0,00 €"
RE_PREZZO_MEZZO = re.compile(
    rf"(?:^|\s{{2,}})(?P<um>{UNITA})\s{{2,}}(?:€\s*+)?(?P<prezzo>\d{{1,3}}(?:\.\d{{3}})*,\d{{2,4}}|\d+,\d{{2,4}})\s*+€"
    rf"(?:\s++(?:€\s*+)?[\d.,]++(?:\s*+%)?(?:\s*+€)?){{1,4}}\s*$", re.I)
# Puglia e simili: «m²   € 12,24   0.00   0.00  100.00» (prezzo e poi le percentuali di attrezzature, prodotti, manodopera)
RE_PREZZO_PERC = re.compile(
    rf"(?:^|\s{{2,}})(?P<um>{UNITA})\s{{2,}}€\s*+(?P<prezzo>\d{{1,3}}(?:\.\d{{3}})*,\d{{2,4}}|\d+,\d{{2,4}})"
    rf"(?:\s++\d{{1,3}}\.\d{{2}}){{1,4}}\s*$", re.I)
RE_COD_NUMERICO = re.compile(r"^(?P<cod>\d{1,3}(?:\.[A-Z0-9]{1,6}){2,7})(?=\s|$)")
RE_SCHEDA = re.compile(r"^(codice regionale|codice|voce|articolo|unit[àa] di misura|prezzo)\s*:?\s+(.*)$", re.I)


def voci_da_schede(testo: str, nome: str) -> list[dict]:
    """Prezzari a schede (per esempio la Calabria): ogni voce ha righe "Codice regionale:", "Voce:",
    "Articolo:", "Unità di misura" e "Prezzo" (si prende il prezzo finale, non quello senza spese generali)."""
    voci, cur, campo = [], {}, ""
    for riga in testo.splitlines():
        r = " ".join(riga.split())
        m = RE_SCHEDA.match(r)
        if m:
            k = m.group(1).lower()
            v = m.group(2).strip()
            if k.startswith("codice"):
                cur, campo = {"codice": v.split(" ")[0]}, ""
            elif k == "voce":
                cur["voce"], campo = re.sub(r"^\d+\s+", "", v), "voce"
            elif k == "articolo":
                cur["articolo"], campo = re.sub(r"^\d+\s+", "", v), "articolo"
            elif k.startswith("unit"):
                cur["unita"], campo = v, ""
            elif k == "prezzo" and "codice" in cur and "prezzo" not in cur:
                p = numero(v.replace("€", "").strip())
                if p is not None:
                    cur["prezzo"] = p
                    desc = cur.get("voce", "")
                    if cur.get("articolo"):
                        desc = f"{desc} - {cur['articolo']}" if desc else cur["articolo"]
                    voci.append({"codice": cur["codice"], "descrizione": desc[:500], "dettaglio": "",
                                 "unita": cur.get("unita", ""), "prezzo": round(p, 4), "capitolo": "", "file": nome})
            continue
        if campo and r and cur and not r.lower().startswith(("prezzo", "spese", "utili", "incidenza", "di cui", "pagina")):
            cur[campo] = cur.get(campo, "") + " " + r
        elif not r:
            campo = ""
    return voci


def voci_da_testo(testo: str, nome: str) -> list[dict]:
    if len(re.findall(r"(?im)^\s*codice regionale\s*:", testo[:2_000_000])) > 20:
        return voci_da_schede(testo, nome)
    """Legge le voci dal testo di un PDF (pdftotext -layout). Ogni voce finisce con unità di misura e prezzo
    a fine riga; il codice sta all'inizio della stessa riga, o della riga prima (voce con descrizione lunga),
    o è spezzato su due righe ("VEN26-" e sotto "01.09.03.00"). Le sotto-voci (a, b, c) prendono il titolo
    della voce madre."""
    # Molise: il prefisso dell'edizione sta in una colonna a parte («MOL26_   A02117a»): si riunisce al codice
    testo = re.sub(r"(?m)^(\s*[A-Z]{2,5}\d{2}_)\s+(?=[A-Z]\d{3,6}[a-z]?\b)", r"\1", testo)
    # Valle d'Aosta: unità scritte «€/cad», «€/mq» e prezzo sulla riga sotto alla voce: si riportano sulla riga
    # della voce, così la voce finisce con unità e prezzo come negli altri prezzari
    testo = re.sub(r"€/\s*(?=[a-zA-Z])", "", testo)
    linee = testo.splitlines()
    unite: list[str] = []
    for ln in linee:
        solo_prezzo = re.fullmatch(rf"\s*(?:{UNITA})\s+\d{{1,3}}(?:\.\d{{3}})*,\d{{2,4}}(?:\s+[\d.,]+\s*%?)*\s*", ln, re.I)
        if solo_prezzo:
            j = len(unite) - 1
            while j >= 0 and not unite[j].strip():
                j -= 1
            if j >= 0 and not RE_PREZZO_FINE.search(unite[j]) and len(unite) - j <= 3:
                unite[j] = unite[j].rstrip() + "     " + ln.strip()
                continue
        unite.append(ln)
    testo = "\n".join(unite)
    grezze = [r.strip() for r in testo.splitlines()]  # gli spazi lunghi separano le colonne
    righe = [" ".join(r.split()) for r in grezze]
    voci = []
    madre_cod, madre_tit, testo_madre = "", "", []
    cod_attesa = ""
    usate: set[int] = set()
    prima: list[str] = []
    capitolo = ""
    ultima_voce = -10
    for i, r in enumerate(righe):
        if i in usate:
            continue
        mcap = re.match(r"^\d+(?:\.\d+)+\.?\s+(?:[A-Z0-9]{1,6}\s+-\s+)?(.{5,150})$", r)
        if mcap and not RE_PREZZO_FINE.search(grezze[i]) and not RE_PREZZO_MEZZO.search(grezze[i]) \
                and not RE_PREZZO_PERC.search(grezze[i]):
            capitolo, prima = mcap.group(1).strip(), []  # titolo di sezione ("1.2.15. A90 - Armatura ...")
            continue
        if r in ("FINALE", "PREZZO FINALE") or re.fullmatch(r"\d+\s+\[.*\]", r) \
                or re.fullmatch(r"(?i)pagina\s+\d+\s+di\s+[\d.]+", r) \
                or (len(r) < 140 and re.search(r"(?i)^\d*\s*(prezzario|elenco prezzi|tariffa)\b.*\b(20\d\d)\b", r)):
            continue
        if not r or RE_LETTERE.match(r) or r.upper().startswith(("CODICE ", "ALLEGATO ")) \
                or re.match(r"^(pag\.?|pagina)?\s*-?\s*\d+\s*-?(\s*/\s*\d+)?$", r, re.I):
            continue
        codice, resto = "", grezze[i]
        m = RE_COD_TOKEN.match(resto) or RE_COD_NUMERICO.match(resto)
        primo = r.split(" ")[0]
        if m and any(c.isdigit() for c in m.group("cod")) and any(c.isalpha() for c in m.group("cod")):
            codice, resto = m.group("cod"), resto[m.end():].strip(" -–")
        elif RE_COD_SOLO_INIZIO.match(primo):
            # codice spezzato su più righe ("VEN26-" / "01CAM.01.0" / "1.a"): le righe sotto iniziano con
            # un pezzo di codice, e dopo il pezzo può continuare la descrizione
            codice, resto, aggiunte = primo, resto[len(primo):].strip(), []
            for k in (1, 2):
                if i + k >= len(righe) or not righe[i + k]:
                    break
                pezzo = righe[i + k].split(" ")[0]
                if not (RE_PEZZO_COD.fullmatch(pezzo) and any(c.isdigit() for c in pezzo)) \
                        or RE_COD_SOLO_INIZIO.match(pezzo) or RE_COD_TOKEN.match(pezzo) and pezzo[:3] == primo[:3]:
                    break
                codice += pezzo
                usate.add(i + k)
                dopo = " ".join(righe[i + k].split(" ")[1:])
                dopo = " ".join(w for w in dopo.split() if not RE_LETTERE.match(w))
                if dopo:
                    aggiunte.append(dopo)
            if aggiunte:
                resto = re.sub(r"(\s{2,}\S+\s+(?:€\s*)?[\d.,]+)\s*$", lambda m: " " + " ".join(aggiunte) + m.group(1),
                               resto) if RE_PREZZO_FINE.search(resto) else resto + " " + " ".join(aggiunte)
        mp = RE_PREZZO_FINE.search(resto) or RE_PREZZO_MEZZO.search(resto) or RE_PREZZO_PERC.search(resto)
        if mp:
            prezzo = numero(mp.group("prezzo"))
            desc = " ".join(resto[:mp.start()].split()).strip(" -–:")
            if not codice:
                codice = cod_attesa
            if prima and (not madre_tit or not codice.startswith(madre_cod)):
                desc = " ".join(prima + [desc]).strip()
            prima = []
            if not desc:
                desc = madre_tit
            elif madre_tit and codice.startswith(madre_cod) and codice != madre_cod \
                    and not desc.lower().startswith(madre_tit.lower()[:25]):
                desc = f"{madre_tit} - {desc}"
            if capitolo and len(desc) < 70 and not (madre_tit and codice.startswith(madre_cod)):
                desc = f"{capitolo} - {desc}"
            if prezzo is not None and desc:
                dettaglio = " ".join(testo_madre)[:1500]
                voci.append({"codice": codice, "descrizione": desc[:500], "dettaglio": dettaglio,
                             "unita": mp.group("um"), "prezzo": round(prezzo, 4), "capitolo": capitolo,
                             "file": nome})
                ultima_voce = i
            cod_attesa = ""
            continue
        if codice:
            madre_cod, madre_tit, testo_madre = codice, " ".join(resto.split()), []
            cod_attesa, prima = codice, []
        elif madre_tit and cod_attesa:
            testo_madre.append(r)
        elif voci and i - ultima_voce <= 2 and r[:1].islower() \
                and not voci[-1]["descrizione"].endswith((".", ":", ";")) and not prima:
            voci[-1]["descrizione"] = (voci[-1]["descrizione"] + " " + r)[:500]  # la descrizione continua sotto
            ultima_voce = i
        else:
            prima.append(r)
            del prima[:-6]  # solo le righe subito prima della voce
    for v in voci:  # codice rimasto all'inizio della descrizione (es. «P21.A24.020 serie smaltata»)
        if not v["codice"]:
            m = re.match(r"(?:.*?\s)?([A-Z]{1,3}\d{1,3}\.[A-Z]\d{1,3}\.\d{3})\s+(.*)$", v["descrizione"])
            if m:
                v["codice"], v["descrizione"] = m.group(1), m.group(2)
    return voci


def togli_firma(b: bytes) -> bytes | None:
    """File firmati digitalmente (.p7m, CAdES): estrae il documento contenuto. La firma non viene verificata:
    serve solo il contenuto, che è comunque scaricato dal sito ufficiale."""
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "f.p7m", Path(d) / "f.out"
        src.write_bytes(b)
        for forma in ("DER", "PEM"):
            r = subprocess.run(["openssl", "cms", "-verify", "-noverify", "-inform", forma, "-in", str(src),
                                "-out", str(out)], capture_output=True)
            if r.returncode == 0 and out.exists() and out.stat().st_size:
                return out.read_bytes()
    return None


def leggi(b: bytes, nome: str) -> list[dict]:
    n = nome.lower().split("?")[0]
    if (n.endswith(".p7m") or b[:2] in (b"\x30\x80", b"\x30\x82", b"\x30\x83")) and b[:4] != b"%PDF":
        interno = togli_firma(b)
        if interno:
            return leggi(interno, re.sub(r"\.p7m$", "", nome, flags=re.I))
    if b[:4] == b"%PDF" or n.endswith(".pdf"):
        return leggi_pdf(b, nome)
    if b[:2] == b"PK" and b[:80].find(b"opendocument") >= 0:
        return leggi_excel(b, nome if n.endswith(".ods") else nome + ".ods")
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
CAMPI = ["regione", "edizione", "codice", "descrizione", "unita", "prezzo", "capitolo", "categoria_casa", "dettaglio", "file"]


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
        # stessa voce in più formati (XML, Excel, PDF): vale la prima letta, cioè quella del formato più ricco
        k = (v["codice"], v["prezzo"]) if v["codice"] else (v["descrizione"][:200], v["unita"], v["prezzo"])
        if k in viste:
            continue
        viste.add(k)
        v.update(regione=regione, edizione=anno,
                 categoria_casa=categoria(v["descrizione"] + " " + v.get("dettaglio", "")[:300]))
        uniche.append(v)
    uniche.sort(key=lambda v: (v["codice"], v["descrizione"]))
    cartella = DATI / "regioni" / regione
    for vecchio in cartella.glob(f"{anno}_voci.csv*"):
        vecchio.unlink()
    scrivi(cartella / f"{anno}_voci.csv.gz", uniche)  # compresso: tutte le voci occupano molto
    for vecchio in cartella.glob(f"{anno}_casa.csv*"):
        vecchio.unlink()
    scrivi(cartella / f"{anno}_casa.csv.gz", [v for v in uniche if v["categoria_casa"]])
    return len(uniche)


def riepilogo_casa(stato: dict) -> None:
    """Un solo file con le voci utili alla casa dell'edizione più recente di ogni regione."""
    righe = []
    for regione, info in sorted(stato.get("regioni", {}).items()):
        ed = info.get("edizione_corrente")
        p = DATI / "regioni" / regione / f"{ed}_casa.csv.gz"
        if ed and p.exists():
            with gzip.open(p, "rt", encoding="utf-8") as f:
                righe += list(csv.DictReader(f, delimiter=";"))
    if righe:
        (DATI / "casa_tutte_le_regioni.csv").unlink(missing_ok=True)
        scrivi(DATI / "casa_tutte_le_regioni.csv.gz", righe)


def scarica(c: dict, firma_prec: str = "") -> tuple[bytes | None, str, str]:
    """Come _scarica, ma un download interrotto (tipico dei proxy pubblici lenti) si riprova due volte
    e poi si salta il file, invece di fermare tutto il giro."""
    for tentativo in range(3):
        try:
            return _scarica(c, firma_prec)
        except (requests.RequestException, OSError) as e:
            print(f"  download interrotto ({tentativo + 1}/3): {c['url']} ({type(e).__name__})", flush=True)
    print(f"  saltato, si riprova al prossimo giro: {c['url']}")
    return None, "", ""


def _scarica(c: dict, firma_prec: str = "") -> tuple[bytes | None, str, str]:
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
    return r.content, unquote(nome), firma


def main() -> int:
    fonti = {k: v for k, v in json.loads(FONTI.read_text(encoding="utf-8")).items() if not k.startswith("_")}
    scelte = sys.argv[1:] or list(fonti)
    stato = json.loads(STATO.read_text(encoding="utf-8")) if STATO.exists() else {}
    stato.setdefault("file", {})
    stato.setdefault("regioni", {})
    for regione in scelte:
        try:
            aggiorna_regione(regione, fonti[regione], stato)
        except Exception as e:  # un errore in una regione non deve fermare le altre
            print(f"  errore, regione saltata: {type(e).__name__}: {e}", flush=True)
    riepilogo_casa(stato)
    return 0


def aggiorna_regione(regione: str, cfg: dict, stato: dict) -> None:
    _scadenza_regione[:] = [time.time() + MINUTI_PER_REGIONE * 60, False]  # un sito lento non blocca le altre regioni
    if True:
        print(f"== {cfg['nome']}", flush=True)
        try:
            candidati = trova_file(cfg)
        except Exception as e:
            print(f"  errore nella ricerca: {e}")
            return
        print(f"  {len(candidati)} file trovati")
        # 1) quali edizioni hanno file nuovi o cambiati (confronto dell'impronta del contenuto)
        letti: dict[str, tuple[bytes, str]] = {}
        cambiate: set[int] = set()
        for c in candidati:
            c["anno"] = c["anno"] or OGGI.year
            prec = stato["file"].get(c["url"], {})
            ed = stato["regioni"].get(regione, {}).get(str(c["anno"]), {})
            gia_salvata = bool(ed) and ed.get("lettore") == VERSIONE_LETTORE
            b, nome, firma = scarica(c, prec.get("firma", "") if gia_salvata else "")
            if b is None:
                continue
            impronta = hashlib.sha256(b).hexdigest()
            if prec.get("sha256") == impronta and gia_salvata:
                prec["firma"] = firma
                continue
            letti[c["url"]] = (b, nome)
            stato["file"][c["url"]] = {"regione": regione, "anno": c["anno"], "sha256": impronta, "firma": firma,
                                       "letto": str(OGGI)}
            cambiate.add(c["anno"])
        # 2) ogni edizione cambiata si rilegge intera, così il CSV contiene tutti i suoi file
        for anno in sorted(cambiate):
            voci = []
            gruppo_letto = None
            for c in sorted((c for c in candidati if c["anno"] == anno), key=formato):
                # un'edizione pubblicata in più formati si legge nel formato migliore (Excel, XML, CSV, PDF);
                # si passa al formato successivo solo se quello letto ha dato poche voci
                if gruppo_letto is not None and formato(c) != gruppo_letto and len(voci) >= 5000:
                    break
                gruppo_letto = formato(c)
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
            stato["regioni"].setdefault(regione, {})[str(anno)] = {"voci": n, "aggiornato": str(OGGI),
                                                                   "lettore": VERSIONE_LETTORE}
            print(f"  edizione {anno}: {n} voci salvate")
        if not cambiate:
            print("  nessuna novità")
        anni = sorted(int(a) for a in stato["regioni"].get(regione, {}) if a.isdigit())
        for vecchio in anni[:-2]:  # si tengono solo l'edizione in vigore e la precedente
            stato["regioni"][regione].pop(str(vecchio), None)
            for f in (DATI / "regioni" / regione).glob(f"{vecchio}_*"):
                f.unlink()
        anni = anni[-2:]
        if anni:
            stato["regioni"][regione]["edizione_corrente"] = anni[-1]
        stato["ultimo_controllo"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
        STATO.parent.mkdir(parents=True, exist_ok=True)
        STATO.write_text(json.dumps(stato, indent=1, ensure_ascii=False, sort_keys=True), encoding="utf-8")


if __name__ == "__main__":
    sys.exit(main())
