"""Proxy di base, come in notizie-portale: proxy pubblici italiani (proxifly, proxyscrape, solproxy, ProxyGenerator,
xyzs996). Ogni pagina https si legge prima tramite proxy; la lettura diretta si usa solo se nessun proxy risponde.
Si tiene il proxy che ha funzionato e si passa al successivo solo se smette di rispondere.
Solo indirizzi https, con verifica del certificato: il proxy fa da tunnel cifrato e non può leggere né cambiare
i file. Un rifiuto esplicito del sito ricevuto tramite proxy (403, 429...) non si aggira cambiando proxy."""

from __future__ import annotations

import re

import requests

PROXY_ELENCHI = [
    "https://cdn.jsdelivr.net/gh/proxifly/free-proxy-list@main/proxies/countries/IT/data.txt",
    "https://api.proxyscrape.com/v4/free-proxy-list/get?request=display_proxies&proxy_format=protocolipport"
    "&format=text&country=it&timeout=10000",
]
# Righe ip:porta (proxy http): solproxy e ProxyGenerator (Stable/Italy)
PROXY_IT_RIGHE = [
    "https://raw.githubusercontent.com/solproxy/sol-free-proxy-list/main/countries/IT.txt",
    "https://raw.githubusercontent.com/proxygenerator1/ProxyGenerator/main/Stable/country/Italy/ALL.txt",
]
# JSON con il protocollo: xyzs996; copia di proxyscrape su GitHub con affidabilità e latenza
PROXY_IT_XYZS = "https://cdn.jsdelivr.net/gh/xyzs996/free-proxy-health-list@main/proxies/countries/it/data.json"
PROXY_IT_PROXYSCRAPE_GH = "https://raw.githubusercontent.com/proxyscrape/free-proxy-list/main/proxies/countries/it/data.json"
MAX_PROXY_PER_PAGINA = 15   # proxy nuovi da provare per ogni pagina, prima di passare alla lettura diretta
MAX_PROXY_PER_GIRO = 150    # tetto complessivo di tentativi in un giro
SCHEMA = {"http": "http", "https": "http", "socks4": "socks4", "socks5": "socks5h"}

_stato: dict = {"elenco": None, "buono": None, "provati": 0, "guasti": set()}


def elenco_proxy() -> list[str]:
    """Indirizzi dei proxy italiani (senza doppioni), caricati una volta per giro."""
    if _stato["elenco"] is not None:
        return _stato["elenco"]
    elenco: list[str] = []
    for fonte in PROXY_ELENCHI:
        try:
            elenco += [r.strip() for r in requests.get(fonte, timeout=30).text.split()
                       if "://" in r and not r.startswith("https://")]
        except requests.RequestException as e:
            print(f"  elenco proxy non disponibile: {str(e)[:80]}", flush=True)
    for fonte in PROXY_IT_RIGHE:
        try:
            elenco += [f"http://{r.strip()}" for r in requests.get(fonte, timeout=30).text.split()
                       if re.fullmatch(r"[\d.]+:\d+", r.strip())]
        except requests.RequestException as e:
            print(f"  elenco proxy non disponibile: {str(e)[:80]}", flush=True)
    try:
        elenco += [f"{SCHEMA[p['protocol']]}://{p['host']}:{p['port']}"
                   for p in requests.get(PROXY_IT_XYZS, timeout=30).json()
                   if str(p.get("country", "")).upper() == "IT" and p.get("protocol") in SCHEMA]
    except (requests.RequestException, ValueError, KeyError, TypeError) as e:
        print(f"  elenco proxy non disponibile: {str(e)[:80]}", flush=True)
    try:
        statico = [p for p in requests.get(PROXY_IT_PROXYSCRAPE_GH, timeout=30).json()
                   if str(p.get("country_code", "")).upper() == "IT" and p.get("protocol") in SCHEMA]
        statico.sort(key=lambda p: (-(p.get("uptime_percent") or 0), p.get("latency_ms") or 9999))
        elenco += [f"{SCHEMA[p['protocol']]}://{p['ip']}:{p['port']}" for p in statico]
    except (requests.RequestException, ValueError, KeyError, TypeError) as e:
        print(f"  elenco proxy non disponibile: {str(e)[:80]}", flush=True)
    visti: set[str] = set()
    _stato["elenco"] = [u.replace("socks5://", "socks5h://") for u in elenco if not (u in visti or visti.add(u))]
    print(f"  {len(_stato['elenco'])} proxy italiani nell'elenco", flush=True)
    return _stato["elenco"]


def scarta(p: str | None) -> None:
    """Segna un proxy come guasto (per esempio si è interrotto a metà di un file): non si riprova in questo giro."""
    if p:
        _stato["guasti"].add(p)
        if _stato["buono"] == p:
            _stato["buono"] = None


def buono() -> str | None:
    return _stato["buono"]


def candidati(max_nuovi: int = MAX_PROXY_PER_PAGINA):
    """Il proxy che ha già funzionato, poi i successivi non guasti (al massimo max_nuovi nuovi, e nel tetto del giro)."""
    if _stato["buono"]:
        yield _stato["buono"]
    nuovi = 0
    for p in elenco_proxy():
        if p == _stato["buono"] or p in _stato["guasti"]:
            continue
        if nuovi >= max_nuovi or _stato["provati"] >= MAX_PROXY_PER_GIRO:
            return
        nuovi += 1
        _stato["provati"] += 1
        yield p


def get(sessione: requests.Session, url: str, max_nuovi: int = MAX_PROXY_PER_PAGINA,
        timeout=(8, 60), **kw) -> requests.Response | None:
    """Richiesta tramite proxy. Restituisce la risposta del sito (qualunque codice sotto 500), oppure None se nessun
    proxy arriva al sito o il sito dà un errore 5xx: allora il chiamante legge direttamente.
    Un certificato https non valido è del sito: si solleva SSLError senza provare altri proxy."""
    if not url.startswith("https://"):
        return None
    for p in candidati(max_nuovi):
        try:
            r = sessione.get(url, timeout=timeout, proxies={"http": p, "https": p}, **kw)
        except requests.exceptions.SSLError as e:
            if "CERTIFICATE_VERIFY_FAILED" in str(e) or "certificate verify failed" in str(e):
                raise
            scarta(p)
            continue
        except requests.RequestException:
            scarta(p)  # proxy spento o lento
            continue
        if r.status_code == 522:
            continue  # il proxy non arriva al sito: si prova il successivo
        _stato["buono"] = p
        if r.status_code >= 500:
            print(f"  risposta {r.status_code} da {url} (tramite proxy)", flush=True)
            return None
        if r.status_code == 200 and p != getattr(get, "_ultimo", None):
            print(f"  uso il proxy {p}", flush=True)
            get._ultimo = p
        return r  # il sito ha risposto: un rifiuto non si aggira cambiando proxy
    return None


def get_o_diretto(sessione: requests.Session, url: str, timeout_proxy=(8, 60), timeout=120,
                  max_nuovi: int = MAX_PROXY_PER_PAGINA, **kw) -> requests.Response:
    """Prima tramite proxy, poi (se nessun proxy risponde) direttamente. Solleva RequestException se anche la
    lettura diretta non va."""
    r = get(sessione, url, max_nuovi=max_nuovi, timeout=timeout_proxy, **kw)
    if r is not None:
        return r
    if url.startswith("https://"):
        print(f"  nessun proxy ha risposto: lettura diretta di {url}", flush=True)
    return sessione.get(url, timeout=timeout, proxies={}, **kw)


def collega(sessione: requests.Session, url: str, controllo=lambda r: True, max_proxy: int = 120,
            timeout=(6, 25), **kw) -> bool:
    """Per gli script che usano un proxy fisso nella sessione: mette in sessione.proxies il primo proxy da cui url
    risponde 200 (e controllo(risposta) è vero); se nessun proxy arriva al sito prova la lettura diretta.
    Un rifiuto del sito ricevuto tramite proxy (403, 429...) non si aggira: niente altri proxy né lettura diretta."""
    for p in candidati(max_proxy):
        try:
            with sessione.get(url, timeout=timeout, proxies={"http": p, "https": p}, **kw) as r:
                ok = r.status_code == 200 and controllo(r)
                codice = r.status_code
        except requests.exceptions.SSLError as e:
            if "CERTIFICATE_VERIFY_FAILED" in str(e) or "certificate verify failed" in str(e):
                print(f"  certificato https non valido per {url}", flush=True)
                return False
            scarta(p)
            continue
        except (requests.RequestException, ValueError):
            scarta(p)
            continue
        if ok:
            _stato["buono"] = p
            sessione.proxies = {"http": p, "https": p}
            print(f"  uso il proxy {p}", flush=True)
            return True
        if codice == 522 or codice == 200:
            scarta(p)  # il proxy non arriva al sito o non restituisce la pagina attesa
            continue
        if codice < 500:
            sessione.proxies = {}
            print(f"  risposta {codice} da {url} (tramite proxy): il sito rifiuta, si riprova al prossimo giro",
                  flush=True)
            return False
        break  # errore del sito: si prova direttamente
    sessione.proxies = {}
    print("  nessun proxy italiano ha risposto: lettura diretta", flush=True)
    try:
        with sessione.get(url, timeout=timeout, **kw) as r:
            return r.status_code == 200 and bool(controllo(r))
    except (requests.RequestException, ValueError):
        return False
