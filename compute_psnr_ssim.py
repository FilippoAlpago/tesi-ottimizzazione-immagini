"""
Calcolo PSNR e SSIM per le immagini ottimizzate dai tre tool.

Per ciascun tool (Kraken, TinyPNG, ShortPixel) e per ciascuna delle 10
varianti viene confrontata l'immagine ottimizzata con la propria versione
originale in campionario_foto/. I valori vengono scritti in
report_quality.xlsx con 6 fogli (un foglio per (tool, metrica)).

Note metodologiche:
  - Il confronto e' effettuato sul canale Y (luminanza) dello spazio YCbCr,
    che e' la prassi standard nella letteratura sulla qualita' delle immagini.
  - Per le varianti con resize l'immagine originale viene ridimensionata
    alle stesse dimensioni della versione ottimizzata (filtro Lanczos)
    PRIMA del calcolo, in modo da misurare la perdita di qualita' del
    solo passaggio di re-encoding.
  - L'SSIM usa la finestra Gaussiana 11x11 (sigma=1.5) come da Wang 2004.
  - Se il file ottimizzato non e' presente la cella viene lasciata vuota.
"""
from __future__ import annotations

import sys
from pathlib import Path
from typing import Optional

import cv2
import numpy as np
from PIL import Image
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    from config import (
        INPUT_DIR,
        OUTPUT_DIR_KRAKEN,
        OUTPUT_DIR_TINYPNG,
        OUTPUT_DIR_SHORTPIXEL,
    )
except ImportError:
    sys.exit("config.py mancante.")


# Ordine delle varianti (= colonne del report di qualita').
VARIANTS = [
    "Compressione Standard",
    "Compressione Lossy",
    "Compressione Lossless",
    "Compressione Webp",
    "Compressione Webp+Lossy",
    "Compressione Webp+Lossless",
    "Resize Auto 2000x2000",
    "Resize Auto 2000x2000+Lossy",
    "Resize Auto 2000x2000+webp",
    "Resize Auto 2000x2000+Lossy + webp",
]

COLUMNS = ["Immagine"] + VARIANTS

TOOLS = [
    ("Kraken",     OUTPUT_DIR_KRAKEN),
    ("TinyPNG",    OUTPUT_DIR_TINYPNG),
    ("ShortPixel", OUTPUT_DIR_SHORTPIXEL),
]


# ---------------------------------------------------------------------------
# Caricamento immagini
# ---------------------------------------------------------------------------

def find_optimized(variant_dir: Path, stem: str) -> Optional[Path]:
    """Trova nella cartella della variante il file il cui stem coincide con
    quello dell'originale. Restituisce None se non c'e'."""
    if not variant_dir.is_dir():
        return None
    for cand in variant_dir.iterdir():
        if cand.is_file() and cand.stem == stem:
            return cand
    return None


def load_rgb(path: Path) -> np.ndarray:
    """Carica un'immagine (JPG, PNG, WebP) come array RGB uint8."""
    with Image.open(path) as im:
        return np.array(im.convert("RGB"))


def to_y(rgb: np.ndarray) -> np.ndarray:
    """Estrae la luminanza Y (uint8) dallo spazio YCrCb."""
    return cv2.cvtColor(rgb, cv2.COLOR_RGB2YCrCb)[:, :, 0]


def resize_to(arr: np.ndarray, target_hw: tuple[int, int]) -> np.ndarray:
    """Ridimensiona l'array RGB alle dimensioni target (height, width) con
    filtro Lanczos via Pillow per qualita' migliore di cv2.INTER_AREA."""
    h, w = target_hw
    pil = Image.fromarray(arr)
    pil = pil.resize((w, h), Image.LANCZOS)
    return np.array(pil)


# ---------------------------------------------------------------------------
# Metriche
# ---------------------------------------------------------------------------

def psnr(a: np.ndarray, b: np.ndarray) -> float:
    """PSNR su due array di uguali dimensioni (uint8). +inf se identici."""
    a_f = a.astype(np.float64)
    b_f = b.astype(np.float64)
    mse = np.mean((a_f - b_f) ** 2)
    if mse == 0:
        return float("inf")
    return float(20 * np.log10(255.0 / np.sqrt(mse)))


def ssim(a: np.ndarray, b: np.ndarray) -> float:
    """SSIM con finestra Gaussiana 11x11 (sigma=1.5) - Wang 2004."""
    a_f = a.astype(np.float64)
    b_f = b.astype(np.float64)
    C1 = (0.01 * 255) ** 2
    C2 = (0.03 * 255) ** 2
    kernel = cv2.getGaussianKernel(11, 1.5)
    window = kernel @ kernel.T
    mu1 = cv2.filter2D(a_f, -1, window)
    mu2 = cv2.filter2D(b_f, -1, window)
    sigma1_sq = cv2.filter2D(a_f * a_f, -1, window) - mu1 * mu1
    sigma2_sq = cv2.filter2D(b_f * b_f, -1, window) - mu2 * mu2
    sigma12   = cv2.filter2D(a_f * b_f, -1, window) - mu1 * mu2
    num = (2 * mu1 * mu2 + C1) * (2 * sigma12 + C2)
    den = (mu1 * mu1 + mu2 * mu2 + C1) * (sigma1_sq + sigma2_sq + C2)
    return float((num / den).mean())


def compute_pair(original_rgb: np.ndarray,
                 optimized_rgb: np.ndarray) -> tuple[float, float]:
    """Allinea le dimensioni (se necessario) e calcola PSNR/SSIM su Y."""
    if original_rgb.shape[:2] != optimized_rgb.shape[:2]:
        original_rgb = resize_to(original_rgb, optimized_rgb.shape[:2])
    y_orig = to_y(original_rgb)
    y_opt  = to_y(optimized_rgb)
    return psnr(y_orig, y_opt), ssim(y_orig, y_opt)


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

def style_header(ws) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
    ws.freeze_panes = "B2"
    for col_idx in range(1, len(COLUMNS) + 1):
        letter = get_column_letter(col_idx)
        ws.column_dimensions[letter].width = max(18, len(COLUMNS[col_idx - 1]) + 2)


def fill_sheet(ws, rows: list[list], number_format: str) -> None:
    ws.append(COLUMNS)
    style_header(ws)
    for row in rows:
        ws.append(row)
    for r in range(2, ws.max_row + 1):
        for c in range(2, len(COLUMNS) + 1):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, (int, float)):
                cell.number_format = number_format
                cell.alignment = Alignment(horizontal="right")
            elif cell.value == "INF":
                # Le celle "INF" sono allineate a destra come i numeri
                # ma in grassetto per renderle subito visibili.
                cell.alignment = Alignment(horizontal="right")
                cell.font = Font(bold=True, italic=True, color="888888")
    # Riga media in coda
    n = ws.max_row
    media_row = n + 2
    ws.cell(row=media_row, column=1, value="MEDIA").font = Font(bold=True)
    for c in range(2, len(COLUMNS) + 1):
        L = get_column_letter(c)
        ws.cell(row=media_row, column=c,
                value=f"=AVERAGE({L}2:{L}{n})").number_format = number_format


def round_or_blank(value: Optional[float], digits: int):
    """Arrotonda il valore; ritorna None se assente, "INF" se +inf.

    "INF" appare nelle celle PSNR quando il file ottimizzato e' identico
    bit-per-bit all'originale (MSE=0): tipico delle varianti in cui un
    ottimizzatore "rinuncia" e restituisce l'input invariato.
    Per SSIM in tal caso il valore e' esattamente 1.0 (nessuna gestione
    speciale necessaria)."""
    if value is None:
        return None
    if value == float("inf"):
        return "INF"
    return round(value, digits)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    in_dir = Path(INPUT_DIR)
    images = sorted(p for p in in_dir.iterdir()
                    if p.suffix.lower() in {".jpg", ".jpeg", ".png"})
    if not images:
        sys.exit(f"Nessuna immagine in {in_dir.resolve()}")

    print(f"Trovate {len(images)} immagini in {in_dir.resolve()}")

    wb = Workbook()
    wb.remove(wb.active)  # rimuove il foglio di default

    for tool_name, out_dir_str in TOOLS:
        out_dir = Path(out_dir_str)
        if not out_dir.is_dir():
            print(f"\n[SKIP] {tool_name}: {out_dir.resolve()} non esiste")
            continue

        print(f"\n=== {tool_name} ===", flush=True)
        psnr_rows: list[list] = []
        ssim_rows: list[list] = []

        for img in images:
            print(f"  {img.name}", flush=True)
            orig = load_rgb(img)
            psnr_row: list = [img.name]
            ssim_row: list = [img.name]

            for variant in VARIANTS:
                f = find_optimized(out_dir / variant, img.stem)
                if f is None:
                    psnr_row.append(None)
                    ssim_row.append(None)
                    continue
                try:
                    opt = load_rgb(f)
                    p, s = compute_pair(orig, opt)
                except Exception as exc:
                    print(f"    [errore] {variant}: {exc}", flush=True)
                    psnr_row.append(None)
                    ssim_row.append(None)
                    continue
                psnr_row.append(round_or_blank(p, 2))
                ssim_row.append(round_or_blank(s, 4))

            psnr_rows.append(psnr_row)
            ssim_rows.append(ssim_row)

        ws_psnr = wb.create_sheet(title=f"{tool_name}_PSNR")
        fill_sheet(ws_psnr, psnr_rows, "0.00")
        ws_ssim = wb.create_sheet(title=f"{tool_name}_SSIM")
        fill_sheet(ws_ssim, ssim_rows, "0.0000")

    out_path = Path("report_quality.xlsx")
    wb.save(out_path)
    print(f"\nReport scritto in: {out_path.resolve()}")


if __name__ == "__main__":
    main()
