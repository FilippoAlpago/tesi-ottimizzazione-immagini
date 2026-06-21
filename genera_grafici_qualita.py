"""
Genera i grafici di qualita' (PSNR/SSIM) per la tesi a partire da
report_quality.xlsx e dai 3 report di peso (per la frontiera di Pareto).

Output:
  grafici_tesi/qualita/
    qualita_psnr_media_per_variante.png
    qualita_ssim_media_per_variante.png
    qualita_psnr_boxplot.png
    qualita_ssim_boxplot.png
    qualita_tradeoff_peso_ssim.png
    qualita_tradeoff_peso_psnr.png

Inoltre aggiunge a report_quality.xlsx un foglio "Riepilogo cross-tool"
con la matrice MEDIE per (variante, tool, metrica).

Note metodologiche:
  - Per Kraken, le 3 varianti WebP-lossless (Compressione Webp,
    Compressione Webp+Lossless, Resize Auto 2000x2000+webp) sono
    escluse dal calcolo perche' Kraken Free non converte realmente
    in WebP-lossless (vedi PROMEMORIA_TESI sezione 16).
  - Le celle "INF" e quelle vuote vengono ignorate negli aggregati.

Dipendenze: pip install matplotlib openpyxl numpy
"""
from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
from matplotlib.colors import LinearSegmentedColormap
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# PSNR=INF significa MSE=0: i pixel decodificati sono identici all'originale
# (tipico di Kraken Free per Standard/Lossless, che fa solo strip dei metadati
# JPEG senza re-encoding dei pixel). Per poter visualizzare la barra/cella,
# trattiamo INF come un valore finito "perceptually lossless" di 60 dB
# (convenzione standard nei benchmark di qualita' immagine).
PSNR_INF_CAP = 60.0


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

# Etichette piu' corte per gli assi X
VARIANT_LABELS = [
    "Std", "Lossy", "Lossless", "WebP", "WebP+Lossy",
    "WebP+Lossless", "Resize", "Resize+Lossy",
    "Resize+WebP", "Resize+Lossy+WebP",
]

TOOLS = ["Kraken", "TinyPNG", "ShortPixel"]

TOOL_COLORS = {
    "Kraken":     "#1F4E78",
    "TinyPNG":    "#A23B72",
    "ShortPixel": "#2E933C",
}

# Varianti non calcolabili per Kraken Free (vedi PROMEMORIA_TESI sezione 16)
KRAKEN_INVALID = {
    "Compressione Webp",
    "Compressione Webp+Lossless",
    "Resize Auto 2000x2000+webp",
}

OUTDIR = Path("grafici_tesi/qualita")
QUALITY_REPORT = Path("report_quality.xlsx")
BYTE_REPORTS = {
    "Kraken":     Path("report_kraken.xlsx"),
    "TinyPNG":    Path("report_tinypng.xlsx"),
    "ShortPixel": Path("report_shortpixel.xlsx"),
}


# ---------------------------------------------------------------------------
# Lettura dati
# ---------------------------------------------------------------------------

def read_quality_sheet(wb, sheet_name: str,
                       inf_cap: float | None = None) -> dict[str, list[float]]:
    """Legge un foglio {tool}_{metrica} di report_quality.xlsx.
    Ritorna dict {nome_immagine: [v0..v9]}.

    - Celle vuote -> NaN
    - Celle 'INF' -> inf_cap se fornito (es. 60 dB per PSNR), altrimenti NaN.
      Per SSIM non passare inf_cap: la metrica non e' mai infinita."""
    ws = wb[sheet_name]
    data: dict[str, list[float]] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        name = row[0]
        if str(name).startswith("MEDIA"):
            continue
        vals: list[float] = []
        for v in row[1:11]:
            if v is None:
                vals.append(np.nan)
            elif v == "INF":
                vals.append(inf_cap if inf_cap is not None else np.nan)
            else:
                try:
                    vals.append(float(v))
                except (ValueError, TypeError):
                    vals.append(np.nan)
        data[name] = vals
    return data


def read_pct_savings(wb_path: Path) -> dict[str, list[float]]:
    """Legge il foglio 'Risparmio %' di un report di peso.
    Ritorna {nome_immagine: [v0..v9]} con NaN per celle vuote."""
    wb = load_workbook(wb_path, data_only=True)
    ws = wb["Risparmio %"]
    data: dict[str, list[float]] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        if str(row[0]).startswith("MEDIA"):
            continue
        vals: list[float] = []
        for v in row[1:11]:
            if v is None:
                vals.append(np.nan)
            else:
                try:
                    vals.append(float(v))
                except (ValueError, TypeError):
                    vals.append(np.nan)
        data[row[0]] = vals
    return data


def mean_per_variant(data: dict[str, list[float]]) -> np.ndarray:
    arr = np.array(list(data.values()), dtype=float)
    return np.nanmean(arr, axis=0)


# ---------------------------------------------------------------------------
# Grafici
# ---------------------------------------------------------------------------

def plot_bar_media(metric_name: str, ylabel: str,
                   means_per_tool: dict[str, np.ndarray],
                   outpath: Path) -> None:
    """10 varianti sull'asse X, 3 barre per gruppo (una per tool)."""
    x = np.arange(len(VARIANTS))
    width = 0.27
    fig, ax = plt.subplots(figsize=(13, 6.5))
    for i, tool in enumerate(TOOLS):
        vals = means_per_tool[tool]
        offset = (i - 1) * width
        heights = np.where(np.isnan(vals), 0, vals)
        ax.bar(x + offset, heights, width, label=tool,
               color=TOOL_COLORS[tool], edgecolor="white", linewidth=0.5)
        for j, v in enumerate(vals):
            if np.isnan(v):
                ymax = ax.get_ylim()[1] if ax.get_ylim()[1] > 0 else 1
                ax.text(x[j] + offset, ymax * 0.02, "n/d",
                        ha="center", va="bottom", rotation=90,
                        fontsize=7, color="#888888", fontstyle="italic")
            else:
                ax.text(x[j] + offset, v, f"{v:.2f}" if metric_name == "PSNR" else f"{v:.3f}",
                        ha="center", va="bottom", fontsize=6.5, rotation=0)
    ax.set_xticks(x)
    ax.set_xticklabels(VARIANT_LABELS, rotation=35, ha="right")
    ax.set_ylabel(ylabel)
    ax.set_title(f"{metric_name} medio per variante - confronto tra i 3 tool")
    ax.legend(loc="best")
    ax.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_boxplot(metric_name: str, ylabel: str,
                 raw_per_tool: dict[str, dict[str, list[float]]],
                 outpath: Path) -> None:
    """Box plot per variante x tool."""
    fig, ax = plt.subplots(figsize=(15, 6.5))
    positions_base = np.arange(len(VARIANTS)) * 4.0
    offsets = {-1: -1.1, 0: 0.0, 1: 1.1}
    for i, tool in enumerate(TOOLS):
        arr = np.array(list(raw_per_tool[tool].values()), dtype=float)
        offset = offsets[i - 1]
        box_data = []
        for j in range(len(VARIANTS)):
            col = arr[:, j]
            col = col[~np.isnan(col)]
            box_data.append(col if len(col) else np.array([np.nan]))
        ax.boxplot(box_data, positions=positions_base + offset, widths=0.9,
                   patch_artist=True,
                   boxprops=dict(facecolor=TOOL_COLORS[tool], alpha=0.55,
                                 edgecolor=TOOL_COLORS[tool]),
                   medianprops=dict(color="black", linewidth=1.2),
                   whiskerprops=dict(color=TOOL_COLORS[tool]),
                   capprops=dict(color=TOOL_COLORS[tool]),
                   flierprops=dict(marker="o", markersize=3,
                                   markerfacecolor=TOOL_COLORS[tool],
                                   markeredgecolor="none"))
    ax.set_xticks(positions_base)
    ax.set_xticklabels(VARIANT_LABELS, rotation=35, ha="right")
    ax.set_ylabel(ylabel)
    ax.set_title(f"Distribuzione {metric_name} per variante - 16 immagini, 3 tool")
    handles = [Patch(facecolor=TOOL_COLORS[t], alpha=0.55, label=t) for t in TOOLS]
    ax.legend(handles=handles, loc="best")
    ax.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_pareto(metric_name: str, ylabel: str,
                quality_per_tool: dict[str, dict[str, list[float]]],
                savings_per_tool: dict[str, dict[str, list[float]]],
                outpath: Path, draw_pareto: bool = True) -> None:
    """Scatter X = risparmio %, Y = metrica qualita'. Punti = (img,variante,tool).
    Se draw_pareto=True disegna anche la frontiera di Pareto (qualita' alta +
    risparmio alto, punti non dominati)."""
    fig, ax = plt.subplots(figsize=(11.5, 7))
    all_points: list[tuple[float, float, str, str, str]] = []
    for tool in TOOLS:
        q_dict = quality_per_tool[tool]
        s_dict = savings_per_tool.get(tool, {})
        xs, ys = [], []
        for img, qvals in q_dict.items():
            if img not in s_dict:
                continue
            svals = s_dict[img]
            for j, variant in enumerate(VARIANTS):
                q = qvals[j]
                s = svals[j]
                if np.isnan(q) or np.isnan(s):
                    continue
                xs.append(s * 100.0)
                ys.append(q)
                all_points.append((s * 100.0, q, tool, variant, img))
        ax.scatter(xs, ys, alpha=0.5, s=32, color=TOOL_COLORS[tool],
                   label=tool, edgecolors="white", linewidths=0.5)

    # Frontiera di Pareto: punti non dominati su (risparmio alto, qualita' alta).
    if draw_pareto and all_points:
        pts = sorted(all_points, key=lambda t: (-t[0], -t[1]))
        pareto: list[tuple[float, float]] = []
        best_y = -np.inf
        for x, y, *_ in pts:
            if y > best_y:
                pareto.append((x, y))
                best_y = y
        pareto.sort()
        if pareto:
            px, py = zip(*pareto)
            ax.plot(px, py, color="#C0392B", linewidth=2, linestyle="--",
                    label="Frontiera di Pareto", zorder=5)
            ax.scatter(px, py, color="#C0392B", s=70, zorder=6,
                       edgecolors="black", linewidths=0.7)

    ax.axhline(0, color="gray", linewidth=0.5)
    ax.axvline(0, color="gray", linewidth=0.5)
    ax.set_xlabel("Risparmio di spazio (%)")
    ax.set_ylabel(ylabel)
    ax.set_title(f"Trade-off peso vs {metric_name} - tutti i tool, tutte le varianti")
    ax.legend(loc="best")
    ax.grid(alpha=0.3)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


def plot_heatmap_quality(tool: str, metric_name: str, ylabel: str,
                         data: dict[str, list[float]],
                         outpath: Path,
                         is_psnr: bool = False) -> None:
    """Heatmap 16 immagini x 10 varianti per (tool, metrica).
    Verde = qualita' alta, rosso = qualita' bassa.
    Le celle NaN (variante mancante / Kraken WebP-lossless) sono grigie
    con etichetta 'n/d'."""
    images = list(data.keys())
    matrix = np.array(list(data.values()), dtype=float)  # (n_imgs, 10)

    fig, ax = plt.subplots(figsize=(13, 9))

    # Scala colori: vmin/vmax sui dati reali, con limiti sensati per metrica
    valid = matrix[~np.isnan(matrix)]
    if is_psnr:
        vmin = max(20.0, float(np.nanmin(valid)) - 2 if valid.size else 20.0)
        vmax = PSNR_INF_CAP
    else:  # SSIM
        vmin = max(0.5, float(np.nanmin(valid)) - 0.02 if valid.size else 0.5)
        vmax = 1.0

    cmap = plt.get_cmap("RdYlGn").copy()
    cmap.set_bad(color="#BBBBBB")  # NaN = grigio

    masked = np.ma.masked_invalid(matrix)
    im = ax.imshow(masked, cmap=cmap, vmin=vmin, vmax=vmax, aspect="auto")

    ax.set_xticks(range(len(VARIANT_LABELS)))
    ax.set_xticklabels(VARIANT_LABELS, rotation=35, ha="right")
    ax.set_yticks(range(len(images)))
    ax.set_yticklabels(images)

    # Valori dentro le celle
    span = vmax - vmin if vmax > vmin else 1.0
    for i in range(matrix.shape[0]):
        for j in range(matrix.shape[1]):
            v = matrix[i, j]
            if np.isnan(v):
                ax.text(j, i, "n/d", ha="center", va="center",
                        color="#444444", fontsize=7, fontstyle="italic")
            else:
                # Marca con * i valori che sono stati cappati a PSNR_INF_CAP
                # (decodifica bit-identica all'originale).
                suffix = "*" if (is_psnr and v >= PSNR_INF_CAP - 1e-6) else ""
                # Testo bianco sulle celle scure (estremi della scala)
                rel = (v - vmin) / span
                txt_color = "white" if (rel < 0.18 or rel > 0.85) else "black"
                fmt = f"{v:.1f}{suffix}" if is_psnr else f"{v:.3f}"
                ax.text(j, i, fmt, ha="center", va="center",
                        color=txt_color, fontsize=7)

    cbar = fig.colorbar(im, ax=ax)
    cbar.set_label(ylabel + (" (cappato a 60 dB se INF)" if is_psnr else ""))
    title = f"{tool} - heatmap {metric_name} per immagine e variante"
    if is_psnr:
        title += "  (* = bit-identical all'originale, PSNR=inf)"
    ax.set_title(title)
    plt.tight_layout()
    plt.savefig(outpath, dpi=300, bbox_inches="tight")
    plt.close()


# ---------------------------------------------------------------------------
# Foglio Riepilogo cross-tool
# ---------------------------------------------------------------------------

def add_cross_tool_sheet(wb, psnr_means: dict[str, np.ndarray],
                         ssim_means: dict[str, np.ndarray]) -> None:
    if "Riepilogo cross-tool" in wb.sheetnames:
        del wb["Riepilogo cross-tool"]
    ws = wb.create_sheet("Riepilogo cross-tool", 0)
    headers = ["Variante"]
    for tool in TOOLS:
        headers += [f"{tool} PSNR (dB)", f"{tool} SSIM"]
    ws.append(headers)

    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
    for col_idx in range(1, len(headers) + 1):
        L = get_column_letter(col_idx)
        ws.column_dimensions[L].width = 36 if col_idx == 1 else 18
    ws.freeze_panes = "B2"

    for j, variant in enumerate(VARIANTS):
        row: list = [variant]
        for tool in TOOLS:
            p = psnr_means[tool][j]
            s = ssim_means[tool][j]
            row.append("n/d" if np.isnan(p) else round(float(p), 2))
            row.append("n/d" if np.isnan(s) else round(float(s), 4))
        ws.append(row)
        for c in range(2, len(headers) + 1):
            cell = ws.cell(row=ws.max_row, column=c)
            if isinstance(cell.value, (int, float)):
                cell.alignment = Alignment(horizontal="right")
                cell.number_format = "0.00" if (c % 2 == 0) else "0.0000"
            elif cell.value == "n/d":
                cell.alignment = Alignment(horizontal="right")
                cell.font = Font(italic=True, color="888888")

    note_row = ws.max_row + 2
    ws.cell(row=note_row, column=1,
            value=("Nota: 'n/d' = variante non calcolabile (Kraken Free non "
                   "converte realmente in WebP-lossless e restituisce il file "
                   "originale ricodificato - vedi PROMEMORIA_TESI sezione 16)."))
    ws.cell(row=note_row, column=1).font = Font(italic=True, color="666666")
    ws.cell(row=note_row, column=1).alignment = Alignment(wrap_text=True)
    ws.merge_cells(start_row=note_row, start_column=1,
                   end_row=note_row, end_column=len(headers))
    ws.row_dimensions[note_row].height = 32


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    OUTDIR.mkdir(parents=True, exist_ok=True)

    if not QUALITY_REPORT.exists():
        sys.exit(f"Manca {QUALITY_REPORT}. Lancia prima compute_psnr_ssim.py")

    wb = load_workbook(QUALITY_REPORT)

    # Dati qualita' grezzi (dict per tool).
    # Per PSNR cappiamo le INF a 60 dB cosi' che le varianti dove i tool
    # restituiscono pixel identici (Kraken Standard/Lossless) siano visibili.
    psnr_raw = {t: read_quality_sheet(wb, f"{t}_PSNR", inf_cap=PSNR_INF_CAP)
                for t in TOOLS}
    ssim_raw = {t: read_quality_sheet(wb, f"{t}_SSIM") for t in TOOLS}

    # Maschera Kraken: NaN sulle 3 varianti WebP-lossless
    for img in list(psnr_raw["Kraken"].keys()):
        for i, name in enumerate(VARIANTS):
            if name in KRAKEN_INVALID:
                psnr_raw["Kraken"][img][i] = np.nan
                ssim_raw["Kraken"][img][i] = np.nan

    psnr_means = {t: mean_per_variant(psnr_raw[t]) for t in TOOLS}
    ssim_means = {t: mean_per_variant(ssim_raw[t]) for t in TOOLS}

    print("Generazione bar chart medie...")
    plot_bar_media("PSNR", "PSNR (dB)", psnr_means,
                   OUTDIR / "qualita_psnr_media_per_variante.png")
    plot_bar_media("SSIM", "SSIM", ssim_means,
                   OUTDIR / "qualita_ssim_media_per_variante.png")

    print("Generazione box plot...")
    plot_boxplot("PSNR", "PSNR (dB)", psnr_raw,
                 OUTDIR / "qualita_psnr_boxplot.png")
    plot_boxplot("SSIM", "SSIM", ssim_raw,
                 OUTDIR / "qualita_ssim_boxplot.png")

    print("Lettura risparmio % per scatter Pareto...")
    savings: dict[str, dict[str, list[float]]] = {}
    for tool, path in BYTE_REPORTS.items():
        if path.exists():
            savings[tool] = read_pct_savings(path)
        else:
            print(f"  ATTENZIONE: {path} mancante, Pareto incompleto per {tool}")

    if savings:
        print("Generazione scatter trade-off (con e senza Pareto)...")
        plot_pareto("SSIM", "SSIM", ssim_raw, savings,
                    OUTDIR / "qualita_tradeoff_peso_ssim.png",
                    draw_pareto=True)
        plot_pareto("PSNR", "PSNR (dB)", psnr_raw, savings,
                    OUTDIR / "qualita_tradeoff_peso_psnr.png",
                    draw_pareto=True)
        plot_pareto("SSIM", "SSIM", ssim_raw, savings,
                    OUTDIR / "qualita_tradeoff_peso_ssim_nopareto.png",
                    draw_pareto=False)
        plot_pareto("PSNR", "PSNR (dB)", psnr_raw, savings,
                    OUTDIR / "qualita_tradeoff_peso_psnr_nopareto.png",
                    draw_pareto=False)

    print("Generazione heatmap qualita' (3 tool x 2 metriche)...")
    for tool in TOOLS:
        plot_heatmap_quality(tool, "PSNR", "PSNR (dB)",
                             psnr_raw[tool],
                             OUTDIR / f"qualita_heatmap_psnr_{tool.lower()}.png",
                             is_psnr=True)
        plot_heatmap_quality(tool, "SSIM", "SSIM",
                             ssim_raw[tool],
                             OUTDIR / f"qualita_heatmap_ssim_{tool.lower()}.png",
                             is_psnr=False)

    print("Aggiunta foglio 'Riepilogo cross-tool'...")
    add_cross_tool_sheet(wb, psnr_means, ssim_means)
    wb.save(QUALITY_REPORT)

    n = len(list(OUTDIR.glob("*.png")))
    print(f"\nOK: {n} grafici in {OUTDIR.resolve()}")
    print(f"OK: foglio 'Riepilogo cross-tool' aggiunto a {QUALITY_REPORT.resolve()}")


if __name__ == "__main__":
    main()
