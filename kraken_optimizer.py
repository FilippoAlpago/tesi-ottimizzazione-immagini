"""
Esecuzione batch di Kraken.io sul dataset campionario_foto.

Per ogni immagine vengono richieste 10 varianti di ottimizzazione
(documentate nel dizionario VARIANTS). I file ottimizzati restituiti
dall'API vengono scaricati in output_kraken/<variante>/, e i pesi
in byte raccolti in report_kraken.xlsx, con salvataggio incrementale
dopo ogni immagine.

Lo script supporta una lista di credenziali (config.KRAKEN_KEYS): quando
una chiave restituisce un errore riconducibile a quota o autenticazione,
si passa automaticamente alla successiva e si ritenta la stessa chiamata.

Riferimento API: https://kraken.io/docs/getting-started
"""
from __future__ import annotations

import json
import sys
import time
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from config import (
        KRAKEN_KEYS,
        INPUT_DIR,
        OUTPUT_DIR_KRAKEN,
        RESIZE_W,
        RESIZE_H,
    )
except ImportError:
    sys.exit("config.py mancante: copia config.example.py e inserisci le chiavi.")

API_URL = "https://api.kraken.io/v1/upload"

# Parametri Kraken per ciascuna variante (auth e wait vengono aggiunti dopo).
RESIZE_PARAMS = {"strategy": "auto", "width": RESIZE_W, "height": RESIZE_H}
VARIANTS = {
    "Compressione Standard":               {},
    "Compressione Lossy":                  {"lossy": True},
    "Compressione Lossless":               {"lossy": False},
    "Compressione Webp":                   {"webp": True, "lossy": False},
    "Compressione Webp+Lossy":             {"webp": True, "lossy": True},
    "Compressione Webp+Lossless":          {"webp": True, "lossy": False},
    "Resize Auto 2000x2000":               {"lossy": False, "resize": RESIZE_PARAMS},
    "Resize Auto 2000x2000+Lossy":         {"lossy": True,  "resize": RESIZE_PARAMS},
    "Resize Auto 2000x2000+webp":          {"webp": True, "lossy": False, "resize": RESIZE_PARAMS},
    "Resize Auto 2000x2000+Lossy + webp":  {"webp": True, "lossy": True,  "resize": RESIZE_PARAMS},
}

COLUMNS = ["Immagine", "VALORE ORIGINALE (byte)"] + [f"{k} (byte)" for k in VARIANTS]

# Frammenti che, comparendo nel messaggio d'errore, indicano una chiave
# satura, scaduta o non valida e quindi suggeriscono di ruotare.
QUOTA_HINTS = ("quota", "credit", "limit", "exceed", "invalid", "auth", "free plan")


class KeyRotator:
    """Mantiene l'indice della chiave corrente e segna come 'spese' le altre."""

    def __init__(self, keys):
        self.keys = list(keys)
        self.idx = 0
        self._spent = set()

    def current(self):
        return self.keys[self.idx]

    def rotate(self) -> bool:
        self._spent.add(self.idx)
        for i in range(len(self.keys)):
            if i not in self._spent:
                self.idx = i
                return True
        return False


def kraken_optimize(image_path: Path, params: dict, rot: KeyRotator):
    """Richiede a Kraken la versione ottimizzata di image_path con i params dati.

    Ritorna (peso_byte, url_risultato). In caso di errore non recuperabile
    ritorna (None, messaggio_di_errore). Ruota la chiave quando il messaggio
    di Kraken indica quota/auth.
    """
    while True:
        body = {"auth": rot.current(), "wait": True, **params}
        try:
            with open(image_path, "rb") as fp:
                files = {
                    "file": (image_path.name, fp),
                    "data": (None, json.dumps(body), "application/json"),
                }
                resp = requests.post(API_URL, files=files, timeout=180)
        except requests.RequestException as exc:
            return None, f"errore di rete: {exc}"

        try:
            payload = resp.json()
        except ValueError:
            return None, f"HTTP {resp.status_code}: risposta non JSON"

        if payload.get("success"):
            return int(payload["kraked_size"]), payload.get("kraked_url")

        message = (payload.get("message") or "").lower()
        if any(hint in message for hint in QUOTA_HINTS):
            print(f"\n   [key #{rot.idx} esaurita: {message!r}] ruoto...", flush=True)
            if not rot.rotate():
                return None, f"tutte le chiavi esaurite (ultimo: {message})"
            continue
        return None, payload.get("message", "errore sconosciuto")


def download(url: str, dest: Path) -> None:
    resp = requests.get(url, stream=True, timeout=180)
    resp.raise_for_status()
    dest.parent.mkdir(parents=True, exist_ok=True)
    with open(dest, "wb") as fp:
        for chunk in resp.iter_content(8192):
            fp.write(chunk)


def style_header(ws) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "B2"
    for col_idx in range(1, len(COLUMNS) + 1):
        letter = ws.cell(row=1, column=col_idx).column_letter
        ws.column_dimensions[letter].width = max(18, len(COLUMNS[col_idx - 1]) + 2)


def main() -> None:
    in_dir = Path(INPUT_DIR)
    out_dir = Path(OUTPUT_DIR_KRAKEN)
    out_dir.mkdir(parents=True, exist_ok=True)

    images = sorted(p for p in in_dir.iterdir()
                    if p.suffix.lower() in {".jpg", ".jpeg", ".png"})
    if not images:
        sys.exit(f"Nessuna immagine in {in_dir.resolve()}")

    rotator = KeyRotator(KRAKEN_KEYS)
    print(f"Caricate {len(rotator.keys)} chiavi Kraken (parto dalla #0)")

    wb = Workbook()
    ws = wb.active
    ws.title = "Kraken"
    ws.append(COLUMNS)
    style_header(ws)

    for image in images:
        print(f"\n=== {image.name} ===")
        row = [image.name, image.stat().st_size]
        for variant_name, params in VARIANTS.items():
            print(f"  -> {variant_name} ... ", end="", flush=True)
            try:
                size, url = kraken_optimize(image, params, rotator)
            except Exception as exc:
                print(f"ERRORE: {exc}")
                row.append(None)
                continue
            if size is None:
                print(f"FAIL ({url})")
                row.append(None)
                continue

            variant_dir = out_dir / variant_name
            variant_dir.mkdir(parents=True, exist_ok=True)
            # Quando la variante e' webp, Kraken restituisce un file WebP
            dest_name = image.stem + ".webp" if params.get("webp") else image.name
            download(url, variant_dir / dest_name)

            print(f"{size} B (key #{rotator.idx})")
            row.append(size)
            time.sleep(0.2)
        ws.append(row)
        wb.save("report_kraken.xlsx")

    print("\nReport scritto in report_kraken.xlsx")


if __name__ == "__main__":
    main()
