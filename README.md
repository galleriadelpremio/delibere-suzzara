# Compilatore Delibere – Museo Galleria del Premio Suzzara

App Flask per la generazione automatica di deliberazioni di Giunta Comunale in formato `.docx`.

## Deploy su Render

1. Crea una repo GitHub e carica tutti i file di questa cartella
2. Su [render.com](https://render.com) → **New Web Service** → collega la repo
3. Render rileva `render.yaml` automaticamente
4. Imposta le variabili d'ambiente nel pannello Render:
   - `APP_PASSWORD` → la password di accesso (es. `suzzara2024`)
   - `SECRET_KEY` → una stringa casuale lunga (es. genera con `python3 -c "import secrets; print(secrets.token_hex(32))"`)
5. Deploy → l'app è disponibile sull'URL fornito da Render

## Aggiornamento catalogo opere

Sostituisci `data/opere.xlsx` con la versione aggiornata e fai push su GitHub.
Render effettua il redeploy automatico.

## Struttura

```
delibere-suzzara/
├── app.py                  # Flask app (routing, auth, API)
├── requirements.txt
├── render.yaml
├── data/
│   └── opere.xlsx          # Inventario opere (foglio: OrdineN.INV)
├── templates/
│   ├── base.html
│   ├── login.html
│   ├── index.html
│   └── prestito.html
└── docx_gen/
    ├── __init__.py
    ├── inventario.py       # Lettura e normalizzazione Excel
    └── prestito.py         # Generatore .docx delibera prestito
```

## Uso locale

```bash
pip install -r requirements.txt
APP_PASSWORD=test python3 app.py
# apri http://localhost:5000
```
