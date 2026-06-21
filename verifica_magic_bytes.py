"""
Verifica programmatica del formato fisico dei file restituiti dal piano
gratuito di Kraken per le 3 varianti WebP-lossless.

Domanda di ricerca: il piano gratuito di Kraken converte realmente le
immagini in formato WebP per le varianti "Compressione Webp",
"Compressione Webp+Lossless" e "Resize Auto 2000x2000+webp", oppure
restituisce file ancora in formato JPEG (= la richiesta WebP viene
ignorata)?

Metodo: per ciascun file salvato nelle 3 cartelle viene letto l'header
binario (primi 12 byte) e confrontato con le firme standard:
  - JPEG :  FF D8 FF
  - WEBP :  RIFF........WEBP  (i 4 byte centrali sono la lunghezza)

L'analisi viene fatta sui dati gia' presenti su disco, senza chiamare
nuovamente le API: e' un controllo a posteriori sui file scaricati
durante l'esperimento principale.

Output: stampa il numero di file per formato e l'elenco di eventuali
difformita'. Il valore di ritorno e' una tupla (n_jpeg, n_webp, n_altri).

Citato in tesi nella sezione 3.2.3.
"""
from __future__ import annotations

import sys
from pathlib import Path

try:
    from config import OUTPUT_DIR_KRAKEN
except ImportError:
    sys.exit("config.py mancante.")


# Le 3 varianti su cui Kraken Free ignora la richiesta WebP
WEBP_VARIANTS = [
    "Compressione Webp",
    "Compressione Webp+Lossless",
    "Resize Auto 2000x2000+webp",
]


def detect_format(path: Path) -> str:
    """Identifica il formato del file leggendo i primi 12 byte (magic bytes).
    Ritorna 'JPEG', 'WEBP' oppure 'altro:<bytes>' per anomalie."""
    with open(path, "rb") as fh:
        head = fh.read(12)
    # JPEG: SOI marker FF D8 FF
    if head[:3] == b"\xff\xd8\xff":
        return "JPEG"
    # WebP: container RIFF...WEBP (byte 0-3 = "RIFF", byte 8-11 = "WEBP")
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return "WEBP"
    return f"altro:{head[:4]!r}"


def main() -> tuple[int, int, int]:
    base = Path(OUTPUT_DIR_KRAKEN)
    if not base.is_dir():
        sys.exit(f"Cartella mancante: {base.resolve()}")

    n_jpeg = n_webp = n_altri = 0
    elenco: list[tuple[str, str, str]] = []  # (variante, file, formato)

    for variant in WEBP_VARIANTS:
        d = base / variant
        if not d.is_dir():
            print(f"  [SKIP] {d} non trovata.")
            continue
        for f in sorted(d.iterdir()):
            if not f.is_file():
                continue
            fmt = detect_format(f)
            elenco.append((variant, f.name, fmt))
            if fmt == "JPEG":
                n_jpeg += 1
            elif fmt == "WEBP":
                n_webp += 1
            else:
                n_altri += 1

    n_total = n_jpeg + n_webp + n_altri
    print(f"\nFile analizzati: {n_total} (= 3 varianti x 16 immagini = 48 attesi)")
    print(f"  formato JPEG: {n_jpeg}")
    print(f"  formato WEBP: {n_webp}")
    print(f"  altro:        {n_altri}")

    # Elenco completo
    print("\nDettaglio per variante:")
    for v in WEBP_VARIANTS:
        files_v = [e for e in elenco if e[0] == v]
        fmts = {f for _, _, f in files_v}
        marker = "OK (tutti JPEG)" if fmts == {"JPEG"} else f"FORMATI MISTI: {fmts}"
        print(f"  {v:42s}  {len(files_v)} file  -> {marker}")

    # Conclusione operativa
    print()
    if n_webp == 0 and n_altri == 0:
        print("CONCLUSIONE: il piano gratuito di Kraken NON esegue la conversione WebP")
        print("per nessuna delle 3 varianti richieste. Tutti i 48 file restituiti")
        print("sono fisicamente JPEG.")
    else:
        print("ATTENZIONE: rilevati file in formato diverso da JPEG.")
        for v, name, fmt in elenco:
            if fmt != "JPEG":
                print(f"  {v} / {name}: {fmt}")

    return n_jpeg, n_webp, n_altri


if __name__ == "__main__":
    main()
