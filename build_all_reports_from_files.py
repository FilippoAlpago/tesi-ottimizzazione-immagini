"""
Rigenera report_kraken.xlsx, report_tinypng.xlsx e report_shortpixel.xlsx
leggendo i pesi REALI dei file gia' salvati su disco rispettivamente in:
    output_kraken/<variante>/<nome immagine>
    output_tinypng/<variante>/<nome immagine>
    output_shortpixel/<variante>/<nome immagine>

Per ciascuna immagine di campionario_foto/ e per ciascuna delle 10 varianti
viene letto il file corrispondente (se esiste) e ne viene registrato il peso
in byte nel report Excel; se manca, la cella viene lasciata vuota.

Se il file con il nome originale (es. "Foto.JPG") non e' presente, la
funzione cerca un file con lo *stesso stem* ma estensione diversa
(es. "Foto.webp"): utile per le varianti WebP rinominate.

I 3 file di report vengono SOVRASCRITTI.
"""
from __future__ import annotations

import sys
from pathlib import Path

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
    sys.exit("ERRORE: config.py non trovato.")

# Ordine delle varianti (= ordine delle colonne del report)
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

COLUMNS = (["Immagine", "VALORE ORIGINALE (byte)"]
           + [f"{name} (byte)" for name in VARIANTS])

# Tools da processare: (sheet_title, output_dir, report_path)
TOOLS = [
    ("Kraken",     OUTPUT_DIR_KRAKEN,     "report_kraken.xlsx"),
    ("TinyPNG",    OUTPUT_DIR_TINYPNG,    "report_tinypng.xlsx"),
    ("ShortPixel", OUTPUT_DIR_SHORTPIXEL, "report_shortpixel.xlsx"),
]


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


def size_of(p: Path) -> int | None:
    """Ritorna la dimensione del file. Se p (nome esatto) non esiste, cerca
    altri file con lo stesso *stem* nella stessa cartella (es. <nome>.webp
    invece di <nome>.JPG)."""
    if p.exists():
        return p.stat().st_size
    parent = p.parent
    if not parent.is_dir():
        return None
    stem = p.stem
    for cand in parent.iterdir():
        if cand.is_file() and cand.stem == stem:
            return cand.stat().st_size
    return None


def build_report(tool_name: str, out_dir: Path, images: list[Path],
                 report_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = tool_name
    ws.append(COLUMNS)
    style_header(ws)

    summary = {v: 0 for v in VARIANTS}

    for img in images:
        row: list = [img.name, img.stat().st_size]
        for variant in VARIANTS:
            f = out_dir / variant / img.name
            sz = size_of(f)
            row.append(sz)
            if sz is not None:
                summary[variant] += 1
        ws.append(row)

    # formato numerico
    for r in range(2, ws.max_row + 1):
        for c in range(2, len(COLUMNS) + 1):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, int):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")

    # riga TOTALE e MEDIA con formule
    n = ws.max_row
    total_row = n + 2
    avg_row = n + 3
    ws.cell(row=total_row, column=1, value="TOTALE (byte)").font = Font(bold=True)
    ws.cell(row=avg_row,   column=1, value="MEDIA (byte)").font = Font(bold=True)
    for c in range(2, len(COLUMNS) + 1):
        L = get_column_letter(c)
        ws.cell(row=total_row, column=c,
                value=f"=SUM({L}2:{L}{n})").number_format = "#,##0"
        ws.cell(row=avg_row, column=c,
                value=f"=AVERAGE({L}2:{L}{n})").number_format = "#,##0"

    wb.save(report_path)
    print(f"\n=== {tool_name} ===")
    print(f"Report scritto in: {report_path.resolve()}")
    print(f"Immagini elaborate: {len(images)}")
    print("Conteggio file trovati per variante:")
    for v, count in summary.items():
        marker = "OK" if count == len(images) else f"({len(images) - count} mancanti)"
        print(f"  - {v:42s} {count}/{len(images)} {marker}")


def main() -> None:
    in_dir = Path(INPUT_DIR)
    images = sorted(p for p in in_dir.iterdir()
                    if p.suffix.lower() in {".jpg", ".jpeg", ".png"})
    if not images:
        sys.exit(f"Nessuna immagine in {in_dir.resolve()}")

    print(f"Trovate {len(images)} immagini in {in_dir.resolve()}")

    for sheet_title, out_dir_str, report_path_str in TOOLS:
        out_dir = Path(out_dir_str)
        if not out_dir.is_dir():
            print(f"\n[SKIP] {sheet_title}: cartella {out_dir.resolve()} mancante")
            continue
        build_report(sheet_title, out_dir, images, Path(report_path_str))


if __name__ == "__main__":
    main()
