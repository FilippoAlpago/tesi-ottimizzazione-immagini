"""
Esecuzione batch di ShortPixel sul dataset campionario_foto.

Per ogni immagine vengono richieste 10 varianti (vedi dizionario VARIANTS).
L'API di ShortPixel (post-reducer.php) e' asincrona: la prima POST puo'
restituire codice 1 (in coda) e richiedere un polling sulla stessa
risorsa. La gestione qui implementata copre i tre esiti rilevanti:

    Code 1 -> pending: si attende e si tenta un polling, eventualmente
              ri-uploadando il file se ShortPixel risponde -115
              ("Uploaded files are missing", per noi indica che la
              richiesta originale e' stata espulsa dalla coda interna).
    Code 2 -> success: si scarica l'URL e si registra il peso.
    Code 3 -> already optimized: ShortPixel non ottimizza ulteriormente,
              quindi si copia l'originale come "output".

La lista delle chiavi (config.SHORTPIXEL_KEYS) consente la rotazione
automatica quando una chiave esaurisce la quota: ogni piano gratuito
copre 100 ottimizzazioni/mese, mentre il batch completo ne usa ~160.

Riferimento API: https://shortpixel.com/api-docs
"""
from __future__ import annotations

import json
import shutil
import sys
import time
import uuid
from pathlib import Path
from typing import Any, Optional

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from config import (
        SHORTPIXEL_KEYS,
        INPUT_DIR,
        OUTPUT_DIR_SHORTPIXEL,
        RESIZE_W,
        RESIZE_H,
    )
except ImportError:
    sys.exit("config.py mancante: copia config.example.py e inserisci le chiavi.")


API_URL = "https://api.shortpixel.com/v2/post-reducer.php"

# Header di un browser reale: l'API risponde meglio rispetto al default di
# python-requests, ed evita banner di rate-limit silenziosi.
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/123.0 Safari/537.36"
)

CODE_PENDING = 1
CODE_SUCCESS = 2
CODE_ALREADY_OPTIMIZED = 3
QUOTA_CODES = {-403, -202, -201, -204}
QUOTA_HINTS = ("quota", "credit", "limit", "exceed", "invalid",
               "no longer", "expired", "missing api key")

MAX_POLL_RETRIES = 8
POLL_BASE_SLEEP = 25  # s
POLL_MAX_SLEEP = 60   # s
DELAY_BETWEEN_VARIANTS = 5.0  # s

# Parametri ShortPixel per ciascuna variante.
RESIZE_PARAMS = {"resize": 1, "resize_width": RESIZE_W, "resize_height": RESIZE_H}
VARIANTS: dict[str, dict[str, Any]] = {
    "Compressione Standard":               {},
    "Compressione Lossy":                  {"lossy": 1},
    "Compressione Lossless":               {"lossy": 0},
    "Compressione Webp":                   {"lossy": 0, "convertto": "+webp"},
    "Compressione Webp+Lossy":             {"lossy": 1, "convertto": "+webp"},
    "Compressione Webp+Lossless":          {"lossy": 0, "convertto": "+webp"},
    "Resize Auto 2000x2000":               {"lossy": 0, **RESIZE_PARAMS},
    "Resize Auto 2000x2000+Lossy":         {"lossy": 1, **RESIZE_PARAMS},
    "Resize Auto 2000x2000+webp":          {"lossy": 0, **RESIZE_PARAMS, "convertto": "+webp"},
    "Resize Auto 2000x2000+Lossy + webp":  {"lossy": 1, **RESIZE_PARAMS, "convertto": "+webp"},
}

COLUMNS = (["Immagine", "VALORE ORIGINALE (byte)"]
           + [f"{name} (byte)" for name in VARIANTS])


# ----------------------------------------------------------------------
# Utilita'
# ----------------------------------------------------------------------

def to_int(value: Any) -> Optional[int]:
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def unique_id(orig_name: str) -> str:
    """Identificatore univoco da passare a ShortPixel come `file_paths`.

    Includere timestamp e parte di un UUID evita che richieste
    successive sullo stesso file collidano lato server."""
    return f"{int(time.time() * 1000)}_{uuid.uuid4().hex[:8]}_{orig_name}"


def stringify(params: dict[str, Any]) -> dict[str, str]:
    return {k: str(v) for k, v in params.items()}


def new_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": USER_AGENT,
        "Accept": "application/json",
        "Connection": "close",
    })
    return s


# ----------------------------------------------------------------------
# Rotazione chiavi
# ----------------------------------------------------------------------

class KeyRotator:
    def __init__(self, keys: list[str]) -> None:
        if not keys:
            raise ValueError("Nessuna chiave fornita")
        self.keys = list(keys)
        self.idx = 0
        self._spent: set[int] = set()

    def current(self) -> str:
        return self.keys[self.idx]

    def rotate(self) -> bool:
        self._spent.add(self.idx)
        for i in range(len(self.keys)):
            if i not in self._spent:
                self.idx = i
                return True
        return False


def looks_like_quota(status: dict) -> bool:
    code = to_int(status.get("Code"))
    if code in QUOTA_CODES:
        return True
    message = (status.get("Message") or "").lower()
    return any(hint in message for hint in QUOTA_HINTS)


# ----------------------------------------------------------------------
# Chiamate all'API
# ----------------------------------------------------------------------

def api_upload(api_key: str, image_path: Path, sp_id: str,
               params: dict[str, Any]) -> dict[str, Any]:
    body = {
        "key": api_key,
        "plugin_version": "TesiPY-1.0",
        "wait": "30",
        "file_paths": json.dumps({"file1": sp_id}),
        **stringify(params),
    }
    with open(image_path, "rb") as fp, new_session() as s:
        files = {"file1": (sp_id, fp, "application/octet-stream")}
        resp = s.post(API_URL, data=body, files=files, timeout=180)
    resp.raise_for_status()
    return resp.json()


def api_poll(api_key: str, sp_id: str, params: dict[str, Any]) -> dict[str, Any]:
    body = {
        "key": api_key,
        "plugin_version": "TesiPY-1.0",
        "wait": "30",
        "file_paths": json.dumps({"file1": sp_id}),
        **stringify(params),
    }
    with new_session() as s:
        resp = s.post(API_URL, data=body, timeout=180)
    resp.raise_for_status()
    return resp.json()


def extract_item(payload: Any) -> dict[str, Any]:
    if isinstance(payload, list):
        if not payload:
            raise RuntimeError("risposta vuota")
        return payload[0]
    if isinstance(payload, dict):
        return payload
    raise RuntimeError(f"risposta inattesa: {payload!r}")


def download(url: str, dest: Path) -> int:
    dest.parent.mkdir(parents=True, exist_ok=True)
    with new_session() as s:
        resp = s.get(url, stream=True, timeout=180)
        resp.raise_for_status()
        with open(dest, "wb") as fp:
            for chunk in resp.iter_content(8192):
                fp.write(chunk)
    return dest.stat().st_size


# ----------------------------------------------------------------------
# Ottimizzazione di una singola variante
# ----------------------------------------------------------------------

def optimize_variant(
    image_path: Path,
    params: dict[str, Any],
    variant_dir: Path,
    is_webp: bool,
    rot: KeyRotator,
) -> tuple[Optional[int], Optional[int]]:
    """Processa UNA variante per UNA immagine.

    Ritorna (peso_principale, peso_webp). Per le varianti che generano un
    file WebP, il peso "principale" e' None e il dato e' nel secondo
    elemento; per tutte le altre varianti vale l'inverso.
    Lascia sempre un file in `variant_dir / image_path.name`: nei casi
    Code 3 (already optimized) e fallback la copia coincide con l'originale.
    """
    variant_dir.mkdir(parents=True, exist_ok=True)
    dest = variant_dir / image_path.name
    sp_id = unique_id(image_path.name)

    # 1) Upload iniziale (con il file)
    while True:
        try:
            payload = api_upload(rot.current(), image_path, sp_id, params)
        except requests.RequestException as exc:
            raise RuntimeError(f"errore di rete in upload: {exc}")
        item = extract_item(payload)
        status = item.get("Status", {}) if isinstance(item.get("Status"), dict) else {}
        code = to_int(status.get("Code"))
        message = status.get("Message", "")

        if code in (CODE_SUCCESS, CODE_ALREADY_OPTIMIZED, CODE_PENDING):
            break
        if looks_like_quota(status):
            print(f"\n   [key #{rot.idx} satura: {message!r}] ruoto...", flush=True)
            if not rot.rotate():
                raise RuntimeError(f"tutte le chiavi esaurite ({message})")
            sp_id = unique_id(image_path.name)
            continue
        raise RuntimeError(f"upload code={code} msg={message!r} resp={item}")

    # 2) Polling (solo se siamo in Code 1): pausa, richiesta senza file,
    #    re-upload se ShortPixel ha perso la richiesta originale.
    if code == CODE_PENDING:
        reupload_remaining = 3
        for retry in range(1, MAX_POLL_RETRIES + 1):
            time.sleep(min(POLL_BASE_SLEEP + retry, POLL_MAX_SLEEP))
            try:
                payload = api_poll(rot.current(), sp_id, params)
            except requests.RequestException as exc:
                raise RuntimeError(f"errore di rete in polling: {exc}")
            item = extract_item(payload)
            status = item.get("Status", {}) if isinstance(item.get("Status"), dict) else {}
            code = to_int(status.get("Code"))
            message = status.get("Message", "")

            if code in (CODE_SUCCESS, CODE_ALREADY_OPTIMIZED):
                break
            if code == CODE_PENDING:
                continue
            if code == -115 and reupload_remaining > 0:
                reupload_remaining -= 1
                print(f"[re-upload, restano {reupload_remaining}]",
                      end=" ", flush=True)
                sp_id = unique_id(image_path.name)
                try:
                    payload = api_upload(rot.current(), image_path, sp_id, params)
                except requests.RequestException as exc:
                    raise RuntimeError(f"errore di rete in re-upload: {exc}")
                item = extract_item(payload)
                status = item.get("Status", {}) if isinstance(item.get("Status"), dict) else {}
                code = to_int(status.get("Code"))
                if code in (CODE_SUCCESS, CODE_ALREADY_OPTIMIZED):
                    break
                continue
            if looks_like_quota(status):
                print(f"\n   [key #{rot.idx} satura in polling] ruoto...", flush=True)
                if not rot.rotate():
                    raise RuntimeError("tutte le chiavi esaurite (polling)")
                return optimize_variant(image_path, params, variant_dir, is_webp, rot)
            raise RuntimeError(f"polling code={code} msg={message!r}")
        else:
            raise RuntimeError(
                f"ancora pending dopo {MAX_POLL_RETRIES} tentativi di polling"
            )

    # 3) Esito finale
    if code == CODE_ALREADY_OPTIMIZED:
        # Nessun URL: ShortPixel non riduce ulteriormente -> uso l'originale.
        shutil.copy(image_path, dest)
        size = dest.stat().st_size
        return (None, size) if is_webp else (size, None)

    lossy_url = item.get("LossyURL") or item.get("LosslessURL")
    webp_url = item.get("WebPLossyURL") or item.get("WebPLosslessURL")

    non_webp_size: Optional[int] = None
    webp_size: Optional[int] = None

    if is_webp and webp_url and webp_url != "NA":
        webp_size = download(webp_url, dest)
        if lossy_url:
            non_webp_size = to_int(item.get("LossySize") or item.get("LosslessSize")) or None
    elif lossy_url:
        non_webp_size = download(lossy_url, dest)
    else:
        # Risposta senza URL utilizzabile: tengo l'originale per garantire la
        # presenza del file (utile a confronti successivi).
        shutil.copy(image_path, dest)
        size = dest.stat().st_size
        return (None, size) if is_webp else (size, None)

    return non_webp_size, webp_size


# ----------------------------------------------------------------------
# Controllo preliminare
# ----------------------------------------------------------------------

def diagnostic_check(test_image: Path, rot: KeyRotator) -> None:
    """Tenta una singola call sulla prima immagine per verificare che le
    credenziali e il formato della richiesta siano accettati."""
    print(f"--- Test diagnostico con {test_image.name} ---", flush=True)
    sp_id = unique_id(test_image.name)
    try:
        payload = api_upload(rot.current(), test_image, sp_id, {})
    except requests.RequestException as exc:
        sys.exit(f"Diagnostico fallito (rete): {exc}")

    item = extract_item(payload)
    status = item.get("Status", {}) if isinstance(item.get("Status"), dict) else {}
    code = to_int(status.get("Code"))
    message = status.get("Message", "")
    print(f"    risposta: Code={code} Message={message!r}", flush=True)

    if code not in (CODE_PENDING, CODE_SUCCESS, CODE_ALREADY_OPTIMIZED):
        if looks_like_quota(status):
            print(f"    quota su key #{rot.idx}, ruoto...")
            if not rot.rotate():
                sys.exit("Tutte le chiavi sono esaurite.")
            return diagnostic_check(test_image, rot)
        sys.exit(f"Diagnostico fallito: l'API risponde {item}.\n"
                 "Controlla la chiave e i parametri.")
    print(f"    OK (code={code})", flush=True)


# ----------------------------------------------------------------------
# Report Excel
# ----------------------------------------------------------------------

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


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main() -> None:
    in_dir = Path(INPUT_DIR)
    out_dir = Path(OUTPUT_DIR_SHORTPIXEL)
    out_dir.mkdir(parents=True, exist_ok=True)

    images = sorted(p for p in in_dir.iterdir()
                    if p.suffix.lower() in {".jpg", ".jpeg", ".png"})
    if not images:
        sys.exit(f"Nessuna immagine in {in_dir.resolve()}")

    rotator = KeyRotator(SHORTPIXEL_KEYS)
    print(f"Caricate {len(rotator.keys)} chiavi ShortPixel (parto dalla #0)",
          flush=True)

    diagnostic_check(images[0], rotator)

    wb = Workbook()
    ws = wb.active
    ws.title = "ShortPixel"
    ws.append(COLUMNS)
    style_header(ws)

    for image in images:
        print(f"\n=== {image.name} ===", flush=True)
        row: list[Any] = [image.name, image.stat().st_size]
        for variant_name, params in VARIANTS.items():
            print(f"  -> {variant_name} ... ", end="", flush=True)
            is_webp = "webp" in variant_name.lower()
            variant_dir = out_dir / variant_name
            try:
                non_webp_size, webp_size = optimize_variant(
                    image, params, variant_dir, is_webp, rotator
                )
            except Exception as exc:
                print(f"ERRORE: {exc}", flush=True)
                row.append(None)
                continue
            value = webp_size if is_webp else non_webp_size
            print(f"{value} B (key #{rotator.idx})", flush=True)
            row.append(value)
            time.sleep(DELAY_BETWEEN_VARIANTS)
        ws.append(row)
  