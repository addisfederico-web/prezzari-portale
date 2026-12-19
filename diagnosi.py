"""Diagnosi: scarica gli indirizzi dati (dalla rete di GitHub, con gli stessi proxy dello script) e stampa
cosa contengono: prime righe dei fogli Excel, inizio del testo dei PDF, link delle pagine HTML.
Uso: python diagnosi.py URL [URL ...]   (oppure da Actions > Diagnosi prezzari)."""
import io
import re
import subprocess
import sys
import tempfile
import zipfile

import aggiorna_prezzari as a


def mostra(url: str) -> None:
    print(f"\n######## {url}", flush=True)
    r = a.get(url)
    if r is None:
        print("non scaricato")
        return
    b = r.content
    ct = r.headers.get("content-type", "")
    print(f"{len(b)} byte, {ct}, url finale {r.url}")
    if b[:4] == b"PK\x03\x04" and ("xl/" in str(zipfile.ZipFile(io.BytesIO(b)).namelist()[:50])):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(b), read_only=True, data_only=True)
        for ws in wb.worksheets[:4]:
            print(f"--- foglio {ws.title}")
            for i, riga in enumerate(ws.iter_rows(values_only=True)):
                if i >= 25:
                    break
                print(" | ".join("" if v is None else str(v)[:40] for v in riga[:12]))
    elif b[:4] == b"PK\x03\x04":
        print("zip:", zipfile.ZipFile(io.BytesIO(b)).namelist()[:40])
    elif b[:5] == b"%PDF-":
        with tempfile.NamedTemporaryFile(suffix=".pdf") as f:
            f.write(b); f.flush()
            info = subprocess.run(["pdfinfo", f.name], capture_output=True, text=True).stdout
            print(re.search(r"Pages:.*", info).group(0) if "Pages" in info else info[:200])
            t = subprocess.run(["pdftotext", "-layout", "-f", "1", "-l", "6", f.name, "-"],
                               capture_output=True, text=True).stdout
            righe = [x for x in t.splitlines() if x.strip()]
            print("\n".join(x[:160] for x in righe[:40]))
            print("...")
            print("\n".join(x[:160] for x in righe[-60:]))
    else:
        t = b.decode("utf-8", "replace")
        print("titolo:", (re.search(r"<title>(.*?)</title>", t, re.S) or [None, ""])[1].strip()[:150])
        for h, x in re.findall(r'<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>', t, re.S):
            x = re.sub(r"<[^>]+>|\s+", " ", x).strip()
            if re.search(r"(?i)prezz|elenco|\.pdf|\.xls|\.zip|\.xml|document", h + x):
                print(f"  {x[:70]} -> {h[:160]}")


if __name__ == "__main__":
    for u in sys.argv[1:]:
        mostra(u)
