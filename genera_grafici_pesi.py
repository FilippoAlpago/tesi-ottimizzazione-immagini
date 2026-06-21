"""
Genera tutti i grafici dei report di peso (uno per tool):
  - report_kraken.xlsx
  - report_tinypng.xlsx
  - report_shortpixel.xlsx

Riproduce in Python i grafici descritti in prompt_grafici_excel.txt e
prompt_grafici_excel_kraken_percentuale.txt, salvandoli in PNG ad alta
risoluzione (300 dpi) dentro grafici_tesi/pesi/<tool>/.

Per ciascun tool produce:
  PESI (byte):
    pesi_media_per_variante.png      = bar chart medio (originale + 10 varianti)
    pesi_cumulato_totale.png         = bar chart somma del dataset
    pesi_linee_per_immagine.png      = line chart 16 serie x 11 punti
    pesi_ranking_varianti.png        = barre orizzontali ordinate
    pesi_singola_<immagine>.png      = 1 per ciascuna delle 4 immagini di interesse
  RISPARMIO %:
    pct_media_per_variante.png       = bar chart medio % (verde positivo / rosso negativo)
    pct_heatmap.png                  = matrice 16x10 verde-giallo-rosso
    pct_linee_per_immagine.png       = line chart 16 serie x 10 punti
    pct_ranking_varianti.png         = barre orizzontali ordinate (decrescente)
    pct_singola_<immagine>.png       = 1 per ciascuna delle 4 immagini di interesse

Dipendenze: pip install matplotlib openpyxl numpy
"""
from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import matplotlib.pyplot as plt
from matplotlib.colors import TwoSlopeNorm
from openpyxl import load_workbook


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

VARIANT_LABELS = [
    "Std", "Lossy", "Lossless", "WebP", "WebP+Lossy",
    "WebP+Lossless", "Resize", "Resize+Lossy",
    "Resize+WebP", "Resize+Lossy+WebP",
]

# Le 4 immagini "di interesse" gia' commentate nei prompt
IMG_PER_TOOL = [
    "Miniclub (61).JPG",
    "Miniclub (62).JPG",
    "Minnie (4).JPG",
    "Minnie (5).JPG",
]

REPORTS = [
    ("Kraken",        Path("report_kraken.xlsx"),        "kraken"),
    ("TinyPNG",       Path("report_tinypng.xlsx"),       "tinypng"),
    ("ShortPixel",    Path("report_shortpixel.xlsx"),    "shortpixel"),
    # Ibrido: Free per le 7 varianti valide + Premium per le 3 WebP-lossless.
    # Generato da build_report_kraken_hybrid.py.
    ("Kraken Hybrid", Path("report_kraken_hybrid.xlsx"), "kraken_hybrid"),
]

OUTDIR_ROOT = Path("grafici_tesi/pesi")

COLOR_BAR     = "#1F4E78"
COLOR_ORIG    = "#888888"
COLOR_POS     = "#2E933C"  # verde - risparmio
COLOR_NEG     = "#C0392B"  # rosso - peggioramento


# ---------------------------------------------------------------------------
# Lettura dati
# ---------------------------------------------------------------------------

def _pick_pesi_sheet(wb):
    """Sceglie il foglio dei pesi:
      - se esiste 'Pesi (byte)' (struttura nuova) lo usa;
      - altrimenti usa il primo foglio (struttura vecchia: nome = tool).
    Cosi' lo script funziona sia con i report rigenerati da
    build_all_reports_from_files.py sia con quelli vecchi."""
    if "Pesi (byte)" in wb.sheetnames:
        return wb["Pesi (byte)"]
    return wb[wb.sheetnames[0]]


def read_pesi(wb_path: Path) -> tuple[list[str], np.ndarray, np.ndarray]:
    """Restituisce (immagini, dimensioni originali, matrice 16x10 di byte)."""
    wb = load_workbook(wb_path, data_only=True)
    ws = _pick_pesi_sheet(wb)
    images: list[str] = []
    orig: list[float] = []
    rows: list[list[float]] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        if str(row[0]).startswith(("TOTALE", "MEDIA")):
            continue
        images.append(str(row[0]))
        orig.append(float(row[1]) if row[1] is not None else np.nan)
        vals = []
        for v in row[2:12]:
            vals.append(float(v) if v is not None else np.nan)
        rows.append(vals)
    return images, np.array(orig, dtype=float), np.array(rows, dtype=float)


def compute_pct(orig_sizes: np.ndarray, matrix: np.ndarray) -> np.ndarray:
    """Calcola la matrice di risparmio % al volo (frazioni, non %):
       (originale - ottimizzata) / originale.
    Non dipende dal foglio 'Risparmio %' del report - cosi' lo script
    funziona anche sui report che non lo contengono."""
    with np.errstate(divide="ignore", invalid="ignore"):
        return (orig_sizes[:, None] - matrix) / orig_sizes[:, None]


def fmt_bytes(x: float, _pos=None) -> str:
    if np.isnan(x):
        return ""
    if x >= 1e6:
        return f"{x/1e6:.1f}M"
    if x >= 1e3:
        return f"{x/1e3:.0f}k"
    return f"{int(x)}"


# ---------------------------------------------------------------------------
# Grafici - PESI (byte)
# ---------------------------------------------------------------------------

def plot_bar_media_pesi(tool: str, orig_mean: float, var_means: np.ndarray,
                        outpath: Path) -> None:
    labels = ["Originale"] + VARIANT_LABELS
    values = [orig_mean] + list(var_means)
    colors = [COLOR_ORIG] + [COLOR_BAR] * len(VARIANT_LABELS)
    fig, ax = plt.subplots(figsize=(12, 6.5))
    bars = ax.bar(labels, values, color=colors)
    ax.set_ylabel("Peso medio (byte)")
    ax.set_title(f"{tool} - peso medio per variante (16 immagini)")
    ax.yaxis.set_major_formatter(plt.FuncFormatter(fmt_bytes))
    plt.xticks(rotation=35, ha="right")
    for b, v in zip(bars, values):
        if not np.isnan(v):
            ax.text(b.get_x() + b.get_width() / 2, v,
                    fmt_bytes(v), ha="center", va="bottom", fontsize=7.5)
    ax.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_bar_singola(tool: str, img_name: str, orig_size: float,
                     values: np.ndarray, outpath: Path) -> None:
    labels = ["Originale"] + VARIANT_LABELS
    vals = [orig_size] + list(values)
    colors = [COLOR_ORIG] + [COLOR_BAR] * len(VARIANT_LABELS)
    fig, ax = plt.subplots(figsize=(12, 6.5))
    bars = ax.bar(labels, vals, color=colors)
    ax.set_ylabel("Peso (byte)")
    ax.set_title(f"{tool} - {img_name} - confronto pesi")
    ax.yaxis.set_major_formatter(plt.FuncFormatter(fmt_bytes))
    plt.xticks(rotation=35, ha="right")
    for b, v in zip(bars, vals):
        if not np.isnan(v):
            ax.text(b.get_x() + b.get_width() / 2, v,
                    fmt_bytes(v), ha="center", va="bottom", fontsize=7.5)
    ax.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_cumulato(tool: str, orig_total: float, var_totals: np.ndarray,
                  outpath: Path) -> None:
    labels = ["Originale"] + VARIANT_LABELS
    values = [orig_total] + list(var_totals)
    colors = [COLOR_ORIG] + [COLOR_BAR] * len(VARIANT_LABELS)
    fig, ax = plt.subplots(figsize=(12, 6.5))
    bars = ax.bar(labels, values, color=colors)
    ax.set_ylabel("Peso totale (byte)")
    ax.set_title(f"{tool} - peso totale del dataset (16 immagini) per variante")
    ax.yaxis.set_major_formatter(plt.FuncFormatter(fmt_bytes))
    plt.xticks(rotation=35, ha="right")
    for b, v in zip(bars, values):
        if not np.isnan(v):
            ax.text(b.get_x() + b.get_width() / 2, v,
                    fmt_bytes(v), ha="center", va="bottom", fontsize=7.5)
    ax.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_linee_pesi(tool: str, images: list[str], orig_sizes: np.ndarray,
                    matrix: np.ndarray, outpath: Path) -> None:
    labels = ["Originale"] + VARIANT_LABELS
    x = np.arange(len(labels))
    fig, ax = plt.subplots(figsize=(14, 7))
    cmap = plt.get_cmap("tab20")
    for i, img in enumerate(images):
        y = [orig_sizes[i]] + list(matrix[i])
        ax.plot(x, y, marker="o", linewidth=1.2, markersize=4,
                label=img, color=cmap(i % 20))
    ax.set_xticks(x)
    ax.set_xticklabels(labels, rotation=35, ha="right")
    ax.set_ylabel("Peso (byte)")
    ax.set_title(f"{tool} - andamento del peso per ogni immagine al variare della modalita'")
    ax.yaxis.set_major_formatter(plt.FuncFormatter(fmt_bytes))
    ax.legend(bbox_to_anchor=(1.02, 1), loc="upper left",
              fontsize=8, frameon=False)
    ax.grid(alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_ranking_pesi(tool: str, var_means: np.ndarray, outpath: Path) -> None:
    order = np.argsort(var_means)  # crescente
    labels_sorted = [VARIANT_LABELS[i] for i in order]
    values_sorted = [var_means[i] for i in order]
    fig, ax = plt.subplots(figsize=(10.5, 6.5))
    bars = ax.barh(labels_sorted, values_sorted, color=COLOR_BAR)
    ax.set_xlabel("Peso medio (byte)")
    ax.set_title(f"{tool} - varianti ordinate per peso medio crescente")
    ax.xaxis.set_major_formatter(plt.FuncFormatter(fmt_bytes))
    for b, v in zip(bars, values_sorted):
        if not np.isnan(v):
            ax.text(v, b.get_y() + b.get_height() / 2,
                    " " + fmt_bytes(v), va="center", fontsize=8)
    ax.grid(axis="x", alpha=0.3)
    ax.invert_yaxis()  # piu' basso in cima
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


# ---------------------------------------------------------------------------
# Grafici - RISPARMIO %
# ---------------------------------------------------------------------------

def plot_bar_media_pct(tool: str, var_means_pct: np.ndarray,
                       outpath: Path) -> None:
    fig, ax = plt.subplots(figsize=(12, 6.5))
    vals = np.array(var_means_pct) * 100.0
    colors = [COLOR_POS if v >= 0 else COLOR_NEG for v in vals]
    bars = ax.bar(VARIANT_LABELS, vals, color=colors)
    ax.set_ylabel("Risparmio medio (%)")
    ax.set_title(f"{tool} - risparmio % medio per variante")
    ax.axhline(0, color="black", linewidth=0.7)
    plt.xticks(rotation=35, ha="right")
    for b, v in zip(bars, vals):
        if not np.isnan(v):
            ax.text(b.get_x() + b.get_width() / 2, v,
                    f"{v:.1f}%", ha="center",
                    va="bottom" if v >= 0 else "top", fontsize=8)
    ax.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_bar_singola_pct(tool: str, img_name: str, values_pct: np.ndarray,
                         outpath: Path) -> None:
    fig, ax = plt.subplots(figsize=(12, 6.5))
    vals = np.array(values_pct) * 100.0
    colors = [COLOR_POS if v >= 0 else COLOR_NEG for v in vals]
    bars = ax.bar(VARIANT_LABELS, vals, color=colors)
    ax.set_ylabel("Risparmio (%)")
    ax.set_title(f"{tool} - {img_name} - risparmio % per variante")
    ax.axhline(0, color="black", linewidth=0.7)
    plt.xticks(rotation=35, ha="right")
    for b, v in zip(bars, vals):
        if not np.isnan(v):
            ax.text(b.get_x() + b.get_width() / 2, v,
                    f"{v:.1f}%", ha="center",
                    va="bottom" if v >= 0 else "top", fontsize=8)
    ax.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_heatmap_pct(tool: str, images: list[str], matrix_pct: np.ndarray,
                     outpath: Path) -> None:
    fig, ax = plt.subplots(figsize=(13, 9))
    data = matrix_pct * 100.0
    vmin = float(np.nanmin(data))
    vmax = float(np.nanmax(data))
    bound = max(abs(vmin), abs(vmax)) if not np.isnan(vmin) else 1.0
    norm = TwoSlopeNorm(vmin=-bound, vcenter=0.0, vmax=bound)
    im = ax.imshow(data, cmap="RdYlGn", norm=norm, aspect="auto")
    ax.set_xticks(range(len(VARIANT_LABELS)))
    ax.set_xticklabels(VARIANT_LABELS, rotation=35, ha="right")
    ax.set_yticks(range(len(images)))
    ax.set_yticklabels(images)
    for i in range(data.shape[0]):
        for j in range(data.shape[1]):
            v = data[i, j]
            if not np.isnan(v):
                txt_color = "white" if abs(v) > bound * 0.65 else "black"
                ax.text(j, i, f"{v:.0f}", ha="center", va="center",
                        color=txt_color, fontsize=7)
    cbar = fig.colorbar(im, ax=ax)
    cbar.set_label("Risparmio (%) - positivo = risparmio, negativo = piu' grande")
    ax.set_title(f"{tool} - heatmap risparmio % per immagine e variante")
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_linee_pct(tool: str, images: list[str], matrix_pct: np.ndarray,
                   outpath: Path) -> None:
    x = np.arange(len(VARIANT_LABELS))
    fig, ax = plt.subplots(figsize=(14, 7))
    cmap = plt.get_cmap("tab20")
    for i, img in enumerate(images):
        ax.plot(x, matrix_pct[i] * 100.0, marker="o", linewidth=1.2,
                markersize=4, label=img, color=cmap(i % 20))
    ax.set_xticks(x)
    ax.set_xticklabels(VARIANT_LABELS, rotation=35, ha="right")
    ax.set_ylabel("Risparmio (%)")
    ax.axhline(0, color="black", linewidth=0.7)
    ax.set_title(f"{tool} - andamento del risparmio % per ogni immagine al variare della modalita'")
    ax.legend(bbox_to_anchor=(1.02, 1), loc="upper left",
              fontsize=8, frameon=False)
    ax.grid(alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_ranking_pct(tool: str, var_means_pct: np.ndarray,
                     outpath: Path) -> None:
    order = np.argsort(var_means_pct)[::-1]  # decrescente
    labels_sorted = [VARIANT_LABELS[i] for i in order]
    values_sorted = [var_means_pct[i] * 100.0 for i in order]
    fig, ax = plt.subplots(figsize=(10.5, 6.5))
    colors = [COLOR_POS if v >= 0 else COLOR_NEG for v in values_sorted]
    bars = ax.barh(labels_sorted, values_sorted, color=colors)
    ax.set_xlabel("Risparmio medio (%)")
    ax.set_title(f"{tool} - varianti ordinate per risparmio % medio decrescente")
    ax.axvline(0, color="black", linewidth=0.7)
    for b, v in zip(bars, values_sorted):
        if not np.isnan(v):
            ax.text(v, b.get_y() + b.get_height() / 2,
                    f" {v:.1f}%", va="center", fontsize=8)
    ax.grid(axis="x", alpha=0.3)
    ax.invert_yaxis()  # piu' alto in cima
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def safe_name(img: str) -> str:
    return (img.replace("(", "").replace(")", "")
               .replace(" ", "_").replace(".", "_"))


def process_tool(tool: str, report_path: Path, subdir: str) -> None:
    if not report_path.exists():
        print(f"[SKIP] {tool}: {report_path} mancante")
        return
    outdir = OUTDIR_ROOT / subdir
    outdir.mkdir(parents=True, exist_ok=True)
    print(f"\n=== {tool} -> {outdir} ===")

    images, orig_sizes, matrix = read_pesi(report_path)
    matrix_pct = compute_pct(orig_sizes, matrix)

    var_means     = np.nanmean(matrix, axis=0)
    var_totals    = np.nansum(matrix, axis=0)
    var_means_pct = np.nanmean(matrix_pct, axis=0)
    orig_mean     = np.nanmean(orig_sizes)
    orig_total    = np.nansum(orig_sizes)

    # PESI
    plot_bar_media_pesi(tool, orig_mean, var_means,
                        outdir / "pesi_media_per_variante.png")
    plot_cumulato(tool, orig_total, var_totals,
                  outdir / "pesi_cumulato_totale.png")
    plot_linee_pesi(tool, images, orig_sizes, matrix,
                    outdir / "pesi_linee_per_immagine.png")
    plot_ranking_pesi(tool, var_means,
                      outdir / "pesi_ranking_varianti.png")
    for img_name in IMG_PER_TOOL:
        if img_name in images:
            idx = images.index(img_name)
            plot_bar_singola(tool, img_name, orig_sizes[idx], matrix[idx],
                             outdir / f"pesi_singola_{safe_name(img_name)}.png")
        else:
            print(f"  (immagine '{img_name}' non trovata nel report)")

    # RISPARMIO %
    plot_bar_media_pct(tool, var_means_pct,
                       outdir / "pct_media_per_variante.png")
    plot_heatmap_pct(tool, images, matrix_pct,
                     outdir / "pct_heatmap.png")
    plot_linee_pct(tool, images, matrix_pct,
                   outdir / "pct_linee_per_immagine.png")
    plot_ranking_pct(tool, var_means_pct,
                     outdir / "pct_ranking_varianti.png")
    for img_name in IMG_PER_TOOL:
        if img_name in images:
            idx = images.index(img_name)
            plot_bar_singola_pct(tool, img_name, matrix_pct[idx],
                                 outdir / f"pct_singola_{safe_name(img_name)}.png")

    n = len(list(outdir.glob("*.png")))
    print(f"  {n} PNG generati in {outdir}.")


def main() -> None:
    OUTDIR_ROOT.mkdir(parents=True, exist_ok=True)
    for tool, path, subdir in REPORTS:
        process_tool(tool, path, subdir)
    print(f"\nFatto. Output in {OUTDIR_ROOT.resolve()}")


if __name__ == "__main__":
    main()
