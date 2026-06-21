"""
Esecuzione batch di TinyPNG sul dataset campionario_foto.

TinyPNG offre un solo livello di compressione (smart lossy): non distingue
tra lossy e lossless. Le 10 varianti del report vengono comunque tutte
processate, con la conseguenza che i risultati di "Lossy" e "Lossless"
risultano numericamente identici. La differenziazione vera passa dalle
operazioni di resize (method="fit") e dalla conversione WebP.

Lo script supporta una lista di chiavi (config.TINYPNG_KEYS): al primo
errore di tipo AccountError (quota esaurita o chiave non valida) si ruota
sulla successiva.

Riferimento API: https://tinypng.com/developers/reference/python
"""
from __future__ import annotations

import sys
import time
from pathlib import Path

import tinify
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from config import (
        TINYPNG_KEYS,
        INPUT_DIR,
        OUTPUT_DIR_TINYPNG,
        RESIZE_W,
        RESIZE_H,
    )
except ImportError:
    sys.exit("config.py mancante: copia config.example.py e inserisci le chiavi.")

# Opzioni "tinify" per ciascuna variante: dict di resize (o None) + flag webp.
RESIZE_OPTS = {"method": "fit", "width": RESIZE_W, "height": RESIZE_H}
VARIANTS = {
    "Compressione Standard":               {"resize": None,        "webp": False},
    "Compressione Lossy":                  {"resize": None,        "webp": False},
    "Compressione Lossless":               {"resize": None,        "webp": False},
    "Compressione Webp":                   {"resize": None,        "webp": True},
    "Compressione Webp+Lossy":             {"resize": None,        "webp": True},
    "Compressione Webp+Lossless":          {"resize": None,        "webp": True},
    "Resize Auto 2000x2000":               {"resize": RESIZE_OPTS, "webp": False},
    "Resize Auto 2000x2000+Lossy":         {"resize": RESIZE_OPTS, "webp": False},
    "Resize Auto 2000x2000+webp":          {"resize": RESIZE_OPTS, "webp": True},
    "Resize Auto 2000x2000+Lossy + webp":  {"resize": RESIZE_OPTS, "webp": True},
}

COLUMNS = ["Immagine", "VALORE ORIGINALE (byte)"] + [f"{k} (byte)" for k in VARIANTS]


class KeyRotator:
    """Configura `tinify.key` e ruota sulla successiva al primo errore di quota."""

    def __init__(self, keys):
        self.keys = list(keys)
        self.idx = 0
        self._spent = set()
        tinify.key = self.keys[0]

    def rotate(self) -> bool:
        self._spent.add(self.idx)
        for i in range(len(self.keys)):
            if i not in self._spent:
                self.idx = i
                tinify.key = self.keys[i]
                return True
        return False


def tinify_optimize(image_path: Path, opts: dict, dest: Path,
                    rot: KeyRotator) -> int:
    """Costruisce la pipeline tinify (resize, webp) e scarica su dest.

    Su `tinify.AccountError` ruota la chiave e ritenta. Ritorna la
    dimensione del file salvato in byte.
    """
    while True:
        try:
            source = tinify.from_file(str(image_path))
            if opts["resize"]:
                source = source.resize(**opts["resize"])
            if opts["webp"]:
                source = source.convert(type=["image/webp"])
            dest.parent.mkdir(parents=True, exist_ok=True)
            source.to_file(str(dest))
            return dest.stat().st_size
        except tinify.AccountError as exc:
            print(f"\n   [AccountError key #{rot.idx}: {exc}] ruoto...", flush=True)
            if not rot.rotate():
                raise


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
    out_dir = Path(OUTPUT_DIR_TINYPNG)
    out_dir.mkdir(parents=True, exist_ok=True)

    images = sorted(p for p in in_dir.iterdir()
                    if p.suffix.lower() in {".jpg", ".jpeg", ".png"})
    if not images:
        sys.exit(f"Nessuna immagine in {in_dir.resolve()}")

    rotator = KeyRotator(TINYPNG_KEYS)
    print(f"Caricate {len(rotator.keys)} chiavi TinyPNG")
    try:
        tinify.validate()
        print(f"Compressioni gia' usate questo mese (key #0): {tinify.compression_count}")
    except tinify.Error as exc:
        sys.exit(f"API TinyPNG non valida: {exc}")

    wb = Workbook()
    ws = wb.active
    ws.title = "TinyPNG"
    ws.append(COLUMNS)
    style_header(ws)

    for image in images:
        print(f"\n=== {image.name} ===")
        row = [image.name, image.stat().st_size]
        for variant_name, opts in VARIANTS.items():
            print(f"  -> {variant_name} ... ", end="", flush=True)
            variant_dir = out_dir / variant_name
            variant_dir.mkdir(parents=True, exist_ok=True)
            dest = variant_dir / image.name
            try:
                size = tinify_optimize(image, opts, dest, rotator)
                print(f"{size} B (key #{rotator.idx})")
                row.append(size)
            except tinify.Error as exc:
                print(f"ERRORE: {exc}")
                row.append(None)
            time.sleep(0.2)
        ws.append(row)
        wb.save("report_tinypng.xlsx")

    print("\nReport scritto in report_tinypng.xlsx")


if __name__ == "__main__":
    main()
