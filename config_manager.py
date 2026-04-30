"""
Gestione configurazione variabili periodiche.
Legge e scrive config.json nella directory dell'app.
"""
import json
import os

CONFIG_PATH = os.path.join(os.path.dirname(__file__), 'config.json')


def leggi_config():
    """Restituisce il dizionario di configurazione."""
    with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
        return json.load(f)


def scrivi_config(data):
    """Sovrascrive il file di configurazione."""
    with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def get(sezione, chiave, default='___'):
    """Legge un singolo valore dalla config."""
    try:
        return leggi_config()[sezione][chiave]
    except (KeyError, FileNotFoundError):
        return default
