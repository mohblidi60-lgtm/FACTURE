#!/usr/bin/env python3
"""
MEPAM - Générateur de Factures
=================================
Prérequis : pip install flask
Lancer    : python3 facture_app.py
Ouvrir    : http://localhost:7860

Fichiers dans le même dossier :
  facture_app.py
  app.html
  Facture_2026-029_SARL_AMIGO_ACS.docx   ← modèle
"""
import io, json, os, re, sys, tempfile, threading, time, webbrowser, zipfile
from flask import Flask, request, send_file, jsonify, Response

BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
PORT          = 7860
TEMPLATE_PATH = os.path.join(BASE_DIR, 'Facture_2026-029_SARL_AMIGO_ACS.docx')

app = Flask(__name__)

@app.after_request
def cors(r):
    r.headers["Access-Control-Allow-Origin"]  = "*"
    r.headers["Access-Control-Allow-Headers"] = "Content-Type"
    r.headers["Access-Control-Allow-Methods"] = "GET,POST,OPTIONS"
    return r

@app.route("/")
def index():
    return Response(open(os.path.join(BASE_DIR, "app.html"), encoding="utf-8").read(),
                    mimetype="text/html")

@app.route("/generate", methods=["POST", "OPTIONS"])
def generate_route():
    if request.method == "OPTIONS":
        return "", 204
    data = request.get_json(force=True)
    try:
        result = generate(data)
    except Exception:
        import traceback
        return jsonify({"error": traceback.format_exc()}), 500
    num_clean    = data.get("num", "MEPAM").replace("-", "")
    client_clean = data.get("clientNom", "").replace("/", "-").strip()
    fname = f"Facture {num_clean} {client_clean}.docx"
    return send_file(io.BytesIO(result), as_attachment=True, download_name=fname,
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

@app.route("/ping")
def ping():
    return "pong"

# ═══════════════════════════════════════════════════════════════════
#  HELPERS
# ═══════════════════════════════════════════════════════════════════

def _esc(s):
    return str(s).replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')

def _fmt_money(n):
    """Format: 4 203 495,00"""
    try:
        v = float(n)
        if v == 0: return '-'
        s = f"{abs(v):,.2f}"
        ip, dp = s.split('.')
        return ('-' if v < 0 else '') + ip.replace(',', '\u202f') + ',' + dp
    except:
        return str(n)

def _fmt_qty(n):
    try: return str(int(float(n)))
    except: return str(n)

def _fmt_price(n):
    try: return f"{float(n):.2f}".replace('.', ',')
    except: return str(n)

def _find_run_start(doc, before_idx):
    matches = list(re.finditer(r'<w:r[ >]', doc[:before_idx]))
    return matches[-1].start() if matches else before_idx

def _find_run_end(doc, from_idx):
    idx = doc.find('</w:r>', from_idx)
    return (idx + len('</w:r>')) if idx >= 0 else from_idx

def _run(rpr_src, text, space=False):
    attr = ' xml:space="preserve"' if space else ''
    m = re.search(r'<w:rPr>.*?</w:rPr>', rpr_src, re.DOTALL)
    rpr = m.group(0) if m else ''
    return f'<w:r>{rpr}<w:t{attr}>{_esc(text)}</w:t></w:r>'

# ═══════════════════════════════════════════════════════════════════
#  TABLE BUILDER  (clones template rows — no external deps)
# ═══════════════════════════════════════════════════════════════════

def _make_table(rows_data, tpl_doc):
    """Clone original table rows and substitute values."""
    tables = list(re.finditer(r'<w:tbl>.*?</w:tbl>', tpl_doc, re.DOTALL))
    prod_tbl = tables[1].group(0)
    tpl_rows = re.findall(r'<w:tr[ >].*?</w:tr>', prod_tbl, re.DOTALL)

    def sv(xml, old, new):
        return xml.replace(f'<w:t>{_esc(old)}</w:t>',
                           f'<w:t xml:space="preserve">{_esc(new)}</w:t>', 1)
    def svp(xml, old, new):  # for xml:space="preserve" variants
        return xml.replace(f'<w:t xml:space="preserve">{_esc(old)}</w:t>',
                           f'<w:t xml:space="preserve">{_esc(new)}</w:t>', 1)

    new_rows = tpl_rows[0]  # header row (unchanged)
    total_ht = 0.0
    rn = 1

    for rd in rows_data:
        desig = rd.get('desig', '')
        qty   = float(rd.get('qty', 0))
        unite = rd.get('unite', 'Ml')
        pu    = float(rd.get('pu', 0))
        mt    = round(qty * pu, 2)
        total_ht += mt
        ref, detail = (desig.split('\n', 1) if '\n' in desig else ('', desig))

        if ref:
            # Group header row: N°=rn, Désignation=ref (split across 3 runs in tpl)
            g = sv(tpl_rows[1], '1', str(rn))
            # Replace the 3-part Désignation "Chant PVC " + "Réf:" + " S0006"
            g = g.replace('<w:t>Chant PVC </w:t>', f'<w:t xml:space="preserve">{_esc(ref)}</w:t>', 1)
            g = g.replace('<w:t>Réf:</w:t>', '<w:t></w:t>', 1)
            g = g.replace('<w:t xml:space="preserve"> S0006</w:t>', '<w:t></w:t>', 1)
            new_rows += g
            # Detail row
            d = sv(tpl_rows[2], '1,2',      f'{rn},2')
            d = sv(d, '0,4x22mm',  detail)
            d = sv(d, '180000',    _fmt_qty(qty))
            d = sv(d, 'Ml',        unite)
            d = sv(d, '5,04',      _fmt_price(pu))
            d = sv(d, '907 200,00', _fmt_money(mt))
            new_rows += d
        else:
            d = sv(tpl_rows[2], '1,2',      str(rn))
            d = sv(d, '0,4x22mm',  detail)
            d = sv(d, '180000',    _fmt_qty(qty))
            d = sv(d, 'Ml',        unite)
            d = sv(d, '5,04',      _fmt_price(pu))
            d = sv(d, '907 200,00', _fmt_money(mt))
            new_rows += d
        rn += 1

    # Remise and Timbre
    remise_val = float(rows_data[0].get('_remise', 0)) if rows_data else 0
    mode_pmt   = rows_data[0].get('_mode', '') if rows_data else ''

    ht_net = round(total_ht - remise_val, 2)
    tva    = round(ht_net * 0.19, 2)
    ttc    = round(ht_net + tva, 2)

    # Timbre fiscal algérien (Code des Timbres)
    timbre = 0.0
    if mode_pmt.strip().lower() in ['espèces', 'especes', 'espèce', 'espece']:
        if ttc > 100000:
            timbre = round(ttc * 0.02, 2)
        elif ttc > 30000:
            timbre = round(ttc * 0.015, 2)
        elif ttc > 300:
            timbre = round(ttc * 0.01, 2)

    net_a_payer = round(ttc + timbre, 2)

    def tot_row(label, value):
        r = sv(tpl_rows[7], 'Montant HT',   label)
        r = sv(r, '4 203 495,00', _fmt_money(value))
        return r

    new_rows += sv(tpl_rows[7], '4 203 495,00', _fmt_money(total_ht))  # Montant HT brut

    if remise_val:
        new_rows += tot_row('Remise',  -remise_val)
        new_rows += tot_row('Net HT',   ht_net)

    new_rows += sv(tpl_rows[8], '798 664,05',   _fmt_money(tva))
    new_rows += sv(tpl_rows[9], '5 002 159,05', _fmt_money(ttc))

    if timbre:
        new_rows += tot_row('Timbre Fiscal', timbre)
        new_rows += tot_row('Net à Payer',   net_a_payer)

    tbl_open = prod_tbl[:prod_tbl.find('<w:tr')]
    return tbl_open + new_rows + '</w:tbl>', total_ht, tva, ttc, timbre, net_a_payer

# ═══════════════════════════════════════════════════════════════════
#  GENERATE  (pure zipfile — no external scripts, no extra packages)
# ═══════════════════════════════════════════════════════════════════

def generate(data):
    if not os.path.exists(TEMPLATE_PATH):
        raise FileNotFoundError(f"Modèle introuvable: {TEMPLATE_PATH}")

    with open(TEMPLATE_PATH, 'rb') as f:
        tpl_bytes = f.read()

    num     = data.get('num', '—')
    date    = data.get('date', '')
    client  = data.get('clientNom', '—')
    rc      = data.get('clientRC', '')
    nif     = data.get('clientNIF', '')
    art     = data.get('clientArticle', '')
    nis     = data.get('clientNIS', '')
    adr     = data.get('clientAdresse', '')
    mode    = data.get('mode', '')
    lettres = data.get('lettres', '')
    rows    = data.get('rows', [])

    if rows:
        rows[0]['_remise'] = float(data.get('remise', 0))
        rows[0]['_mode']   = mode

    zi  = zipfile.ZipFile(io.BytesIO(tpl_bytes))
    out = io.BytesIO()
    zo  = zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED)

    for name in zi.namelist():
        raw = zi.read(name)

        if name == 'word/document.xml':
            doc = raw.decode('utf-8')

            # ── Facture number (split runs: .20 + 2 + 6 + - + 02 + 9) ──
            i20 = doc.find('<w:t>.20</w:t>')
            i9  = doc.find('<w:t>9</w:t>')
            if i20 >= 0 and i9 >= 0:
                s = _find_run_start(doc, i20)
                e = _find_run_end(doc, i9)
                doc = doc[:s] + _run(doc[s:s+500], f'.{num}') + doc[e:]

            # ── Date (split runs: 10 + / + 03 + /202 + 6) ──────────────
            i10 = doc.find('<w:t>10</w:t>')
            # find the '6' that ends the date (second occurrence)
            i6a = doc.find('<w:t>6</w:t>', i10) if i10 >= 0 else -1
            if i10 >= 0 and i6a >= 0:
                s = _find_run_start(doc, i10)
                e = _find_run_end(doc, i6a)
                doc = doc[:s] + _run(doc[s:s+500], date) + doc[e:]

            # ── DOIT + client (2 runs: 'DOIT : ' + 'EURL AMIGO ACS') ───
            idx_doit = doc.find('DOIT\xa0: </w:t>')
            idx_cli  = doc.find('EURL AMIGO ACS</w:t>')
            if idx_doit >= 0 and idx_cli >= 0:
                s = _find_run_start(doc, idx_doit)
                e = _find_run_end(doc, idx_cli)
                doc = doc[:s] + _run(doc[s:s+500], f'DOIT\xa0: {client}', space=True) + doc[e:]

            # ── Simple single-run replacements ───────────────────────────
            doc = doc.replace('<w:t>25 B 0812886-00/09</w:t>',  f'<w:t>{_esc(rc)}</w:t>')
            doc = doc.replace('<w:t>2000268292</w:t>',           f'<w:t>{_esc(nif)}</w:t>')
            doc = doc.replace('<w:t>002509081288627</w:t>',      f'<w:t>{_esc(art)}</w:t>')
            doc = doc.replace('<w:t>002509230009163</w:t>',      f'<w:t>{_esc(nis)}</w:t>')
            doc = doc.replace(
                '<w:t>RUE MENDAH MOHAMED N\u00b0 113 ZAOUIA BENI TAMOU BLIDA</w:t>',
                f'<w:t>{_esc(adr)}</w:t>')

            # ── Montant en lettres ────────────────────────────────────────
            doc = doc.replace(
                '<w:t>Cinq Millions Deux Mille Cent Cinquante-Neuf Dinars Alg\u00e9riens Et Cinq Centimes.</w:t>',
                f'<w:t xml:space="preserve">{_esc(lettres)}</w:t>')

            # ── Mode paiement (2 runs: 'Mode de paiement : Par ' + 'Versement') ─
            idx_mode = doc.find('Mode de paiement : Par </w:t>')
            idx_vers = doc.find('Versement</w:t>')
            if idx_mode >= 0 and idx_vers >= 0:
                s = _find_run_start(doc, idx_mode)
                e = _find_run_end(doc, idx_vers)
                doc = doc[:s] + _run(doc[s:s+500], f'Mode de paiement : {mode}') + doc[e:]

            # ── Products table ────────────────────────────────────────────
            tables = list(re.finditer(r'<w:tbl>.*?</w:tbl>', doc, re.DOTALL))
            if len(tables) >= 2:
                new_tbl, *_ = _make_table(rows, doc)
                doc = doc[:tables[1].start()] + new_tbl + doc[tables[1].end():]

            zo.writestr(name, doc.encode('utf-8'))
        else:
            zo.writestr(name, raw)

    zi.close()
    zo.close()
    return out.getvalue()

# ═══════════════════════════════════════════════════════════════════
#  LAUNCH
# ═══════════════════════════════════════════════════════════════════

def _open_browser():
    time.sleep(1.5)
    webbrowser.open(f"http://localhost:{PORT}")

if __name__ == "__main__":
    try:
        import flask
    except ImportError:
        print("\nERREUR: pip install flask"); sys.exit(1)

    for f in ["app.html", "Facture_2026-029_SARL_AMIGO_ACS.docx"]:
        if not os.path.exists(os.path.join(BASE_DIR, f)):
            print(f"ERREUR: Fichier manquant: {f}"); sys.exit(1)

    print(f"\n{'='*52}\n  MEPAM - Générateur de Factures\n{'='*52}")
    print(f"  URL    : http://localhost:{PORT}\n  Fermer : Ctrl+C\n{'='*52}\n")
    threading.Thread(target=_open_browser, daemon=True).start()
    app.run(host="0.0.0.0", port=PORT, debug=False, use_reloader=False)
