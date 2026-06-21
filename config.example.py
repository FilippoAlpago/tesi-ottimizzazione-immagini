# -----------------------------------------------------------------------------
# Copia questo file in `config.py` e inserisci le tue API key.
# `config.py` NON va condiviso (aggiungilo a .gitignore).
# -----------------------------------------------------------------------------

# Kraken.io  (lista di coppie key/secret)
KRAKEN_KEYS = [
]

# TinyPNG
TINYPNG_KEYS = [
]

# ShortPixel (2 chiavi: 160 chiamate > 100/chiave)
SHORTPIXEL_KEYS = [
]

# Compat
KRAKEN_API_KEY     = KRAKEN_KEYS[0]["api_key"]
KRAKEN_API_SECRET  = KRAKEN_KEYS[0]["api_secret"]
TINYPNG_API_KEY    = TINYPNG_KEYS[0]
SHORTPIXEL_API_KEY = SHORTPIXEL_KEYS[0]

# Cartelle di lavoro (relative allo script o assolute)
INPUT_DIR  = "../campionario_foto"
OUTPUT_DIR_KRAKEN     = "./output_kraken"
OUTPUT_DIR_TINYPNG    = "./output_tinypng"
OUTPUT_DIR_SHORTPIXEL = "./output_shortpixel"

# Dimensioni resize
RESIZE_W = 2000
RESIZE_H = 2000
