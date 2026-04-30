"""
Flask app – Compilatore Delibere Suzzara
"""
import os, json
from flask import Flask, render_template, request, jsonify, send_file, session, redirect, url_for
import io

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'dev-secret-key-cambiare-in-prod')
APP_PASSWORD  = os.environ.get('APP_PASSWORD', 'suzzara2024')

# ── auth ──────────────────────────────────────────────────────────────────────

@app.route('/login', methods=['GET', 'POST'])
def login():
    errore = None
    if request.method == 'POST':
        if request.form.get('password') == APP_PASSWORD:
            session['autenticato'] = True
            return redirect(url_for('index'))
        errore = 'Password errata.'
    return render_template('login.html', errore=errore)

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

def richiede_auth(f):
    from functools import wraps
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('autenticato'):
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated

# ── pagine ────────────────────────────────────────────────────────────────────

@app.route('/')
@richiede_auth
def index():
    return render_template('index.html')

@app.route('/prestito')
@richiede_auth
def prestito():
    return render_template('prestito.html')

@app.route('/soprintendenza/prestito')
@richiede_auth
def soprintendenza_prestito():
    return render_template('soprintendenza_prestito.html')

# ── API inventario ─────────────────────────────────────────────────────────────

@app.route('/api/cerca-opera')
@richiede_auth
def cerca_opera():
    from catalogo import cerca_opere
    q = request.args.get('q', '')
    risultati = cerca_opere(q)
    return jsonify(risultati)

@app.route('/api/opera/<inv>')
@richiede_auth
def get_opera(inv):
    from catalogo import opera_per_inv
    opera = opera_per_inv(inv)
    if opera:
        return jsonify(opera)
    return jsonify({}), 404

# ── generazione documenti ──────────────────────────────────────────────────────

@app.route('/genera/prestito', methods=['POST'])
@richiede_auth
def genera_prestito():
    from docx_gen.prestito import genera_delibera_prestito
    dati = request.get_json()
    buf = genera_delibera_prestito(dati)
    ente_slug = (dati.get('ente') or 'ente').replace(' ', '_')[:30]
    return send_file(
        buf if hasattr(buf, 'read') else io.BytesIO(buf),
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True,
        download_name=f"delibera_prestito_{ente_slug}.docx"
    )

@app.route('/genera/soprintendenza-prestito', methods=['POST'])
@richiede_auth
def genera_soprintendenza_prestito():
    from docx_gen.lettera_soprintendenza_prestito import genera_lettera_soprintendenza_prestito
    dati = request.get_json()
    buf = genera_lettera_soprintendenza_prestito(dati)
    artista_slug = ''
    if dati.get('opere'):
        artista_slug = '_' + dati['opere'][0].get('artista','').split()[0].lower()
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True,
        download_name=f"lettera_soprintendenza_prestito{artista_slug}.docx"
    )

if __name__ == '__main__':
    app.run(debug=True)

@app.route('/determina/prestito')
@richiede_auth
def determina_prestito():
    return render_template('determina_prestito.html')

@app.route('/genera/determina-prestito', methods=['POST'])
@richiede_auth
def genera_determina_prestito():
    from docx_gen.determina_prestito import genera_determina_prestito
    dati = request.get_json()
    buf = genera_determina_prestito(dati)
    artista_slug = ''
    if dati.get('opere'):
        artista_slug = '_' + dati['opere'][0].get('artista','').split()[0].lower()
    return send_file(
        io.BytesIO(buf),
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True,
        download_name=f"determina_prestito{artista_slug}.docx"
    )

@app.route('/impostazioni')
@richiede_auth
def impostazioni():
    from config_manager import leggi_config
    cfg = leggi_config()
    return render_template('impostazioni.html', cfg=cfg)

@app.route('/impostazioni/salva', methods=['POST'])
@richiede_auth
def salva_impostazioni():
    from config_manager import scrivi_config
    data = request.get_json()
    scrivi_config(data)
    return jsonify({'ok': True})
