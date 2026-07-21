import os
import sys
import io
import sqlite3
import unicodedata
import uuid
from datetime import datetime, timezone

from flask import Flask, request, jsonify, send_from_directory, send_file
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment


def app_dir():
    """Directory the app is running from (handles PyInstaller onefile too)."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def data_dir():
    """Writable per-user folder for the database (works even when the app
    is installed in a read-only location like Program Files)."""
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    path = os.path.join(base, 'SPL-Suivi-Fournisseurs')
    os.makedirs(path, exist_ok=True)
    return path


DB_PATH = os.path.join(data_dir(), 'spl.db')

if getattr(sys, 'frozen', False):
    STATIC_DIR = os.path.join(sys._MEIPASS, 'static')
else:
    STATIC_DIR = os.path.join(app_dir(), 'static')

app = Flask(__name__, static_folder=None)


# ---------------------------------------------------------------------------
# Database
# ---------------------------------------------------------------------------

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db()
    conn.execute("""
        CREATE TABLE IF NOT EXISTS entries (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT NOT NULL,
            fournisseur TEXT NOT NULL,
            devise TEXT NOT NULL,
            tarif REAL NOT NULL,
            qte REAL NOT NULL,
            total REAL NOT NULL,
            date TEXT NOT NULL,
            batch_id TEXT NOT NULL
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS batches (
            id TEXT PRIMARY KEY,
            date TEXT NOT NULL,
            count INTEGER NOT NULL
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS rates (
            devise TEXT PRIMARY KEY,
            rate_per_eur REAL NOT NULL
        )
    """)
    conn.commit()

    # Seed default exchange rates the first time (indicative values — the
    # user should adjust them to the current rate in the "Taux de change"
    # settings, since they drift over time).
    existing = conn.execute("SELECT COUNT(*) AS n FROM rates").fetchone()['n']
    if existing == 0:
        defaults = [('EUR', 1.0), ('USD', 1.08), ('GBP', 0.84), ('TND', 3.40), ('CNY', 7.80)]
        conn.executemany("INSERT INTO rates (devise, rate_per_eur) VALUES (?, ?)", defaults)
        conn.commit()
    conn.close()


# ---------------------------------------------------------------------------
# Exchange rates (base currency: EUR)
# ---------------------------------------------------------------------------

SUPPORTED_DEVISES = ['EUR', 'USD', 'TND', 'GBP', 'CNY']


def get_rates(conn):
    """Returns {devise: rate_per_eur}, where rate_per_eur is how many units
    of that currency equal 1 EUR (e.g. USD=1.08 means 1 EUR = 1.08 USD)."""
    rows = conn.execute("SELECT devise, rate_per_eur FROM rates").fetchall()
    return {r['devise']: r['rate_per_eur'] for r in rows}


def to_eur(amount, devise, rates):
    """Converts an amount from `devise` into EUR using `rates`.
    Returns None if the currency's rate is unknown (can't compare)."""
    if amount is None:
        return None
    rate = rates.get(norm_devise(devise))
    if not rate:
        return None
    return amount / rate


# ---------------------------------------------------------------------------
# Parsing helpers
# ---------------------------------------------------------------------------

def strip_accents(s):
    if s is None:
        return ''
    s = str(s)
    return ''.join(
        c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn'
    ).lower()


def parse_number(val):
    if val is None or val == '':
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace('\xa0', '').replace(' ', '')
    if s == '':
        return None
    if ',' in s and '.' in s:
        if s.rfind(',') > s.rfind('.'):
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif ',' in s:
        s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None


def norm_devise(d):
    return str(d).strip().upper() if d else '\u2014'


FIELD_KEYWORDS = {
    'code': ['code article', 'codearticle', 'code'],
    'tarif': ['tarif du jour', 'tarif', 'prix nego', 'prix'],
    'devise': ['devise', 'currency'],
    'fournisseur': ['fournisseur', 'nom tri', 'supplier'],
    'qte': ['qte', 'qte offre', 'quantite', 'qty'],
}


def guess_mapping(headers):
    guess = {}
    for field, keywords in FIELD_KEYWORDS.items():
        found = None
        for h in headers:
            norm = strip_accents(h)
            if any(kw in norm for kw in keywords):
                found = h
                break
        guess[field] = found
    return guess


def read_sheet(file_storage):
    wb = load_workbook(file_storage, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return [], []
    headers = ['' if h is None else str(h) for h in rows[0]]
    data_rows = [list(r) for r in rows[1:] if any(c is not None and c != '' for c in r)]
    return headers, data_rows


def compute_comparison(conn, code, fournisseur, devise, tarif, qte, current_id=None):
    """Compare against the previous entry for the same code+fournisseur,
    based on the UNIT PRICE (not the total). This matters because the total
    also moves when the quantity changes: buying more units at a lower price
    would otherwise look like a "perte" even though the price itself dropped.

    Currencies are converted to EUR (via the rates table) so that a supplier
    quoting in a different currency this time can still be compared instead
    of being marked "not comparable".

    The returned delta/deltaPct describe the price-driven gain or loss (in
    EUR), i.e. (new unit price - old unit price) * current quantity — the
    monetary impact of the price change alone, at today's order quantity."""
    if current_id is not None:
        last = conn.execute(
            "SELECT * FROM entries WHERE code=? AND fournisseur=? AND id<? ORDER BY id DESC LIMIT 1",
            (code, fournisseur, current_id),
        ).fetchone()
    else:
        last = conn.execute(
            "SELECT * FROM entries WHERE code=? AND fournisseur=? ORDER BY id DESC LIMIT 1",
            (code, fournisseur),
        ).fetchone()

    if last is None:
        return {'status': 'new', 'delta': None, 'deltaPct': None, 'prevTotal': None,
                'prevTarif': None, 'prevDevise': None, 'currencyConverted': False}

    rates = get_rates(conn)
    cur_eur = to_eur(tarif, devise, rates)
    prev_eur = to_eur(last['tarif'], last['devise'], rates)
    currency_converted = norm_devise(last['devise']) != norm_devise(devise)

    if cur_eur is None or prev_eur is None:
        # One of the two currencies has no known exchange rate: we genuinely
        # can't compare. Ask the user to fill it in under "Taux de change".
        return {'status': 'nc', 'delta': None, 'deltaPct': None, 'prevTotal': last['total'],
                'prevTarif': last['tarif'], 'prevDevise': last['devise'], 'currencyConverted': currency_converted}

    unit_delta_eur = cur_eur - prev_eur
    delta = unit_delta_eur * qte
    delta_pct = (unit_delta_eur / prev_eur * 100) if prev_eur else None

    if unit_delta_eur < -0.0005:
        status = 'gain'
    elif unit_delta_eur > 0.0005:
        status = 'perte'
    else:
        status = 'stable'

    return {'status': status, 'delta': delta, 'deltaPct': delta_pct, 'prevTotal': last['total'],
            'prevTarif': last['tarif'], 'prevDevise': last['devise'], 'currencyConverted': currency_converted}


def batch_results_with_comparison(conn, batch_id):
    rows = conn.execute(
        "SELECT * FROM entries WHERE batch_id=? ORDER BY id ASC", (batch_id,)
    ).fetchall()
    results = []
    for r in rows:
        comparison = compute_comparison(conn, r['code'], r['fournisseur'], r['devise'], r['tarif'], r['qte'], current_id=r['id'])
        results.append({
            'id': r['id'], 'code': r['code'], 'fournisseur': r['fournisseur'], 'devise': r['devise'],
            'tarif': r['tarif'], 'qte': r['qte'], 'total': r['total'], 'comparison': comparison,
        })
    return results


def summarize_results(results):
    gain_count = sum(1 for r in results if r['comparison']['status'] == 'gain')
    perte_count = sum(1 for r in results if r['comparison']['status'] == 'perte')
    new_count = sum(1 for r in results if r['comparison']['status'] == 'new')
    nc_count = sum(1 for r in results if r['comparison']['status'] == 'nc')
    gain_sum = sum(abs(r['comparison']['delta']) for r in results if r['comparison']['status'] == 'gain')
    perte_sum = sum(abs(r['comparison']['delta']) for r in results if r['comparison']['status'] == 'perte')
    return {
        'total': len(results), 'gain': gain_count, 'perte': perte_count,
        'nouveau': new_count, 'nc': nc_count,
        'gainSum': gain_sum, 'perteSum': perte_sum,
    }


def get_current_state(conn):
    """Latest entry for every tracked (code, fournisseur) pair, with its
    comparison against the entry before it. Used by the export routes to
    give a full snapshot regardless of which batch was imported last."""
    pairs = conn.execute("SELECT DISTINCT code, fournisseur FROM entries ORDER BY code").fetchall()
    items = []
    for p in pairs:
        latest = conn.execute(
            "SELECT * FROM entries WHERE code=? AND fournisseur=? ORDER BY id DESC LIMIT 1",
            (p['code'], p['fournisseur']),
        ).fetchone()
        comparison = compute_comparison(conn, p['code'], p['fournisseur'], latest['devise'], latest['tarif'], latest['qte'], current_id=latest['id'])
        items.append({
            'code': latest['code'], 'fournisseur': latest['fournisseur'], 'devise': latest['devise'],
            'tarif': latest['tarif'], 'qte': latest['qte'], 'total': latest['total'],
            'date': latest['date'], 'comparison': comparison,
        })
    return items


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route('/')
def index():
    return send_from_directory(STATIC_DIR, 'index.html')


@app.route('/api/preview', methods=['POST'])
def api_preview():
    f = request.files.get('file')
    if not f:
        return jsonify({'error': 'Aucun fichier recu.'}), 400
    try:
        headers, rows = read_sheet(f)
    except Exception as e:
        return jsonify({'error': f"Impossible de lire ce fichier : {e}"}), 400
    if not headers:
        return jsonify({'error': 'Le fichier semble vide.'}), 400
    guess = guess_mapping(headers)
    preview_rows = rows[:25]
    return jsonify({
        'headers': headers,
        'guess': guess,
        'rowCount': len(rows),
        'preview': preview_rows,
    })


@app.route('/api/import', methods=['POST'])
def api_import():
    f = request.files.get('file')
    if not f:
        return jsonify({'error': 'Aucun fichier recu.'}), 400

    def idx(name):
        v = request.form.get(name, '')
        return int(v) if v != '' else None

    idx_code = idx('idx_code')
    idx_tarif = idx('idx_tarif')
    idx_devise = idx('idx_devise')
    idx_fournisseur = idx('idx_fournisseur')
    idx_qte = idx('idx_qte')

    if idx_code is None or idx_tarif is None:
        return jsonify({'error': 'Le code article et le tarif du jour sont obligatoires.'}), 400

    try:
        headers, rows = read_sheet(f)
    except Exception as e:
        return jsonify({'error': f"Impossible de lire ce fichier : {e}"}), 400

    today = datetime.now(timezone.utc).isoformat()
    batch_id = uuid.uuid4().hex[:12]

    conn = get_db()
    results = []
    warnings = []
    gain_count = perte_count = new_count = nc_count = 0
    gain_sum = perte_sum = 0.0

    for i, r in enumerate(rows):
        def cell(j):
            return r[j] if j is not None and j < len(r) else None

        code_raw = cell(idx_code)
        tarif_raw = cell(idx_tarif)
        if code_raw in (None, '') or tarif_raw in (None, ''):
            continue
        code = str(code_raw).strip()
        tarif = parse_number(tarif_raw)
        if tarif is None:
            warnings.append(f"Ligne {i + 2} : tarif non numerique (\"{tarif_raw}\"), ignoree.")
            continue
        devise = norm_devise(cell(idx_devise)) if idx_devise is not None and cell(idx_devise) else '\u2014'
        fournisseur = str(cell(idx_fournisseur)).strip() if idx_fournisseur is not None and cell(idx_fournisseur) else '\u2014'
        qte = parse_number(cell(idx_qte)) if idx_qte is not None else None
        if qte is None:
            qte = 1.0
        total = tarif * qte

        comparison = compute_comparison(conn, code, fournisseur, devise, tarif, qte)
        if comparison['status'] == 'new':
            new_count += 1
        elif comparison['status'] == 'nc':
            nc_count += 1
        elif comparison['status'] == 'gain':
            gain_count += 1
            gain_sum += abs(comparison['delta'])
        elif comparison['status'] == 'perte':
            perte_count += 1
            perte_sum += abs(comparison['delta'])

        conn.execute(
            "INSERT INTO entries (code, fournisseur, devise, tarif, qte, total, date, batch_id) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (code, fournisseur, devise, tarif, qte, total, today, batch_id),
        )
        new_id = conn.execute("SELECT last_insert_rowid() AS id").fetchone()['id']

        results.append({
            'id': new_id, 'code': code, 'fournisseur': fournisseur, 'devise': devise,
            'tarif': tarif, 'qte': qte, 'total': total, 'comparison': comparison,
        })

    conn.execute(
        "INSERT INTO batches (id, date, count) VALUES (?, ?, ?)",
        (batch_id, today, len(results)),
    )
    conn.commit()
    conn.close()

    return jsonify({
        'batchId': batch_id,
        'results': results,
        'warnings': warnings[:20],
        'summary': {
            'total': len(results), 'gain': gain_count, 'perte': perte_count,
            'nouveau': new_count, 'nc': nc_count,
            'gainSum': gain_sum, 'perteSum': perte_sum,
        },
    })


@app.route('/api/articles')
def api_articles():
    conn = get_db()
    pairs = conn.execute(
        "SELECT DISTINCT code, fournisseur FROM entries ORDER BY code"
    ).fetchall()
    out = []
    for p in pairs:
        latest = conn.execute(
            "SELECT * FROM entries WHERE code=? AND fournisseur=? ORDER BY id DESC LIMIT 1",
            (p['code'], p['fournisseur']),
        ).fetchone()
        comparison = compute_comparison(conn, p['code'], p['fournisseur'], latest['devise'], latest['tarif'], latest['qte'], current_id=latest['id'])
        out.append({'code': p['code'], 'fournisseur': p['fournisseur'], 'status': comparison['status']})
    conn.close()
    return jsonify(out)


@app.route('/api/supplier-analysis')
def api_supplier_analysis():
    """For each article ordered from more than one supplier, compares the
    latest price at each supplier and flags the cheapest / most expensive,
    with a plain-language recommendation."""
    conn = get_db()
    pairs = conn.execute(
        "SELECT DISTINCT code, fournisseur FROM entries"
    ).fetchall()

    by_code = {}
    for p in pairs:
        latest = conn.execute(
            "SELECT * FROM entries WHERE code=? AND fournisseur=? ORDER BY id DESC LIMIT 1",
            (p['code'], p['fournisseur']),
        ).fetchone()
        by_code.setdefault(p['code'], []).append({
            'fournisseur': latest['fournisseur'], 'devise': latest['devise'],
            'tarif': latest['tarif'], 'qte': latest['qte'], 'total': latest['total'],
            'date': latest['date'],
        })
    conn.close()

    results = []
    for code, suppliers in by_code.items():
        if len(suppliers) < 2:
            continue
        devises = {s['devise'] for s in suppliers}
        comparable = len(devises) == 1
        suppliers_sorted = sorted(suppliers, key=lambda s: s['tarif'])
        cheapest = suppliers_sorted[0]
        priciest = suppliers_sorted[-1]

        # The buyer's "current choice" is whichever supplier they quoted
        # most recently for this article.
        current_choice = max(suppliers, key=lambda s: s['date'])

        if comparable and cheapest['tarif'] > 0:
            saving_pct = (priciest['tarif'] - cheapest['tarif']) / cheapest['tarif'] * 100
        else:
            saving_pct = None
        saving_abs = (priciest['tarif'] - cheapest['tarif']) if comparable else None

        is_good_choice = comparable and current_choice['fournisseur'] == cheapest['fournisseur']

        if not comparable:
            avis = (f"Devises differentes entre fournisseurs ({', '.join(sorted(devises))}) : "
                    f"conversion necessaire avant de pouvoir comparer serieusement.")
        elif saving_pct is None or saving_pct <= 1:
            avis = (f"Prix equivalents d'un fournisseur a l'autre : ton choix actuel, "
                    f"{current_choice['fournisseur']}, convient tout a fait, aucune action prioritaire.")
        elif is_good_choice:
            avis = (f"Bon choix : tu commandes deja chez {current_choice['fournisseur']}, le fournisseur "
                    f"le moins cher a {fmt2(cheapest['tarif'])} {cheapest['devise']} (jusqu'a {saving_pct:.0f}% "
                    f"moins cher que {priciest['fournisseur']}). Continue ainsi.")
        else:
            saving_vs_current = current_choice['tarif'] - cheapest['tarif']
            saving_vs_current_pct = (saving_vs_current / current_choice['tarif'] * 100) if current_choice['tarif'] else None
            avis = (f"A revoir : tu commandes actuellement chez {current_choice['fournisseur']} a "
                    f"{fmt2(current_choice['tarif'])} {current_choice['devise']}, alors que "
                    f"{cheapest['fournisseur']} propose {fmt2(cheapest['tarif'])} {cheapest['devise']}"
                    + (f" (economie potentielle de {saving_vs_current_pct:.0f}%)" if saving_vs_current_pct else "")
                    + f". Renegocier avec {current_choice['fournisseur']} ou basculer vers {cheapest['fournisseur']} est recommande.")

        results.append({
            'code': code,
            'suppliers': suppliers_sorted,
            'cheapest': cheapest,
            'priciest': priciest,
            'currentChoice': current_choice,
            'isGoodChoice': is_good_choice,
            'comparable': comparable,
            'savingAbs': saving_abs,
            'savingPct': saving_pct,
            'avis': avis,
        })

    results.sort(key=lambda r: (r['savingPct'] is None, -(r['savingPct'] or 0)))
    return jsonify(results)


def fmt2(v):
    return f"{v:,.2f}".replace(',', ' ').replace('.', ',')


@app.route('/api/latest')
def api_latest():
    conn = get_db()
    batch = conn.execute("SELECT * FROM batches ORDER BY date DESC LIMIT 1").fetchone()
    if batch is None:
        conn.close()
        return jsonify({'batchId': None, 'results': [], 'summary': summarize_results([])})
    results = batch_results_with_comparison(conn, batch['id'])
    conn.close()
    return jsonify({
        'batchId': batch['id'],
        'date': batch['date'],
        'results': results,
        'summary': summarize_results(results),
    })


@app.route('/api/trend')
def api_trend():
    conn = get_db()
    rows = conn.execute(
        "SELECT batch_id, date, SUM(total) as sum_total, COUNT(*) as cnt "
        "FROM entries GROUP BY batch_id ORDER BY date ASC"
    ).fetchall()
    conn.close()
    return jsonify([
        {'batchId': r['batch_id'], 'date': r['date'], 'total': r['sum_total'], 'count': r['cnt']}
        for r in rows
    ])


@app.route('/api/history')
def api_history():
    code = request.args.get('code', '')
    fournisseur = request.args.get('fournisseur', '')
    conn = get_db()
    rows = conn.execute(
        "SELECT * FROM entries WHERE code=? AND fournisseur=? ORDER BY id ASC",
        (code, fournisseur),
    ).fetchall()
    out = []
    for r in rows:
        comparison = compute_comparison(conn, code, fournisseur, r['devise'], r['tarif'], r['qte'], current_id=r['id'])
        out.append({
            'id': r['id'], 'date': r['date'], 'tarif': r['tarif'], 'qte': r['qte'],
            'total': r['total'], 'devise': r['devise'], 'batchId': r['batch_id'],
            'comparison': comparison,
        })
    conn.close()
    return jsonify(out)


@app.route('/api/rates', methods=['GET'])
def api_get_rates():
    conn = get_db()
    rates = get_rates(conn)
    conn.close()
    # Always expose all supported currencies, even if one is missing in DB.
    return jsonify({d: rates.get(d) for d in SUPPORTED_DEVISES})


@app.route('/api/rates', methods=['POST'])
def api_set_rates():
    data = request.get_json(silent=True) or {}
    conn = get_db()
    for devise in SUPPORTED_DEVISES:
        if devise in data and data[devise] not in (None, ''):
            val = parse_number(data[devise])
            if val is None or val <= 0:
                conn.close()
                return jsonify({'error': f"Taux invalide pour {devise}."}), 400
            conn.execute(
                "INSERT INTO rates (devise, rate_per_eur) VALUES (?, ?) "
                "ON CONFLICT(devise) DO UPDATE SET rate_per_eur=excluded.rate_per_eur",
                (devise, val),
            )
    conn.commit()
    rates = get_rates(conn)
    conn.close()
    return jsonify({d: rates.get(d) for d in SUPPORTED_DEVISES})


@app.route('/api/simulate', methods=['POST'])
def api_simulate():
    """Calcul individuel : compare un article (sans l'enregistrer) au
    dernier article enregistre avec le meme code + fournisseur."""
    data = request.get_json(silent=True) or {}
    code = str(data.get('code', '')).strip()
    fournisseur = str(data.get('fournisseur', '') or '\u2014').strip() or '\u2014'
    devise = norm_devise(data.get('devise'))
    tarif = parse_number(data.get('tarif'))
    qte = parse_number(data.get('qte'))
    if qte is None:
        qte = 1.0

    if not code:
        return jsonify({'error': 'Le code article est obligatoire.'}), 400
    if tarif is None or tarif < 0:
        return jsonify({'error': 'Tarif invalide.'}), 400
    if qte < 0:
        return jsonify({'error': 'Quantite invalide.'}), 400

    total = tarif * qte
    conn = get_db()
    comparison = compute_comparison(conn, code, fournisseur, devise, tarif, qte)
    conn.close()
    return jsonify({
        'code': code, 'fournisseur': fournisseur, 'devise': devise,
        'tarif': tarif, 'qte': qte, 'total': total, 'comparison': comparison,
    })


@app.route('/api/entries', methods=['POST'])
def api_create_entry():
    """Enregistre un article calcule individuellement (hors import Excel)."""
    data = request.get_json(silent=True) or {}
    code = str(data.get('code', '')).strip()
    fournisseur = str(data.get('fournisseur', '') or '\u2014').strip() or '\u2014'
    devise = norm_devise(data.get('devise'))
    tarif = parse_number(data.get('tarif'))
    qte = parse_number(data.get('qte'))
    if qte is None:
        qte = 1.0

    if not code:
        return jsonify({'error': 'Le code article est obligatoire.'}), 400
    if tarif is None or tarif < 0:
        return jsonify({'error': 'Tarif invalide.'}), 400
    if qte < 0:
        return jsonify({'error': 'Quantite invalide.'}), 400

    total = tarif * qte
    today = datetime.now(timezone.utc).isoformat()
    batch_id = uuid.uuid4().hex[:12]

    conn = get_db()
    comparison = compute_comparison(conn, code, fournisseur, devise, tarif, qte)
    conn.execute(
        "INSERT INTO entries (code, fournisseur, devise, tarif, qte, total, date, batch_id) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        (code, fournisseur, devise, tarif, qte, total, today, batch_id),
    )
    new_id = conn.execute("SELECT last_insert_rowid() AS id").fetchone()['id']
    conn.execute("INSERT INTO batches (id, date, count) VALUES (?, ?, ?)", (batch_id, today, 1))
    conn.commit()
    conn.close()

    return jsonify({
        'id': new_id, 'batchId': batch_id, 'code': code, 'fournisseur': fournisseur,
        'devise': devise, 'tarif': tarif, 'qte': qte, 'total': total, 'comparison': comparison,
    })


@app.route('/api/entries/<int:entry_id>', methods=['PATCH'])
def api_update_entry(entry_id):
    data = request.get_json(silent=True) or {}

    conn = get_db()
    row = conn.execute("SELECT * FROM entries WHERE id=?", (entry_id,)).fetchone()
    if row is None:
        conn.close()
        return jsonify({'error': 'Article introuvable.'}), 404

    def field(name, default):
        return data[name] if name in data and data[name] not in (None, '') else default

    code = str(field('code', row['code'])).strip()
    fournisseur = str(field('fournisseur', row['fournisseur'])).strip()
    devise = norm_devise(field('devise', row['devise']))

    qte_raw = field('qte', row['qte'])
    qte = parse_number(qte_raw)
    tarif_raw = field('tarif', row['tarif'])
    tarif = parse_number(tarif_raw)

    if not code:
        conn.close()
        return jsonify({'error': 'Le code article est obligatoire.'}), 400
    if qte is None or qte < 0:
        conn.close()
        return jsonify({'error': 'Quantite invalide.'}), 400
    if tarif is None or tarif < 0:
        conn.close()
        return jsonify({'error': 'Tarif invalide.'}), 400
    if not fournisseur:
        fournisseur = '\u2014'

    total = tarif * qte
    conn.execute(
        "UPDATE entries SET code=?, fournisseur=?, devise=?, tarif=?, qte=?, total=? WHERE id=?",
        (code, fournisseur, devise, tarif, qte, total, entry_id),
    )
    conn.commit()
    comparison = compute_comparison(conn, code, fournisseur, devise, tarif, qte, current_id=entry_id)
    conn.close()

    return jsonify({
        'id': entry_id, 'code': code, 'fournisseur': fournisseur, 'devise': devise,
        'tarif': tarif, 'qte': qte, 'total': total, 'comparison': comparison,
    })


@app.route('/api/reset', methods=['POST'])
def api_reset():
    conn = get_db()
    conn.execute("DELETE FROM entries")
    conn.execute("DELETE FROM batches")
    conn.commit()
    conn.close()
    return jsonify({'ok': True})


@app.route('/api/export/excel')
def api_export_excel():
    conn = get_db()
    items = get_current_state(conn)
    history = conn.execute("SELECT * FROM entries ORDER BY code, fournisseur, id").fetchall()
    conn.close()

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Etat actuel"
    headers1 = ["Code article", "Fournisseur", "Devise", "Quantite", "Tarif du jour", "Total", "Statut", "Ecart", "Ecart %", "Date"]
    ws1.append(headers1)
    for c in ws1[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="5B4FE9")
        c.alignment = Alignment(horizontal="center")
    status_labels = {'gain': 'Gain', 'perte': 'Perte', 'stable': 'Stable', 'new': 'Nouveau', 'nc': 'Devise differente'}
    for it in items:
        c = it['comparison']
        ws1.append([
            it['code'], it['fournisseur'], it['devise'], it['qte'], it['tarif'], it['total'],
            status_labels.get(c['status'], c['status']),
            round(c['delta'], 4) if c['delta'] is not None else None,
            round(c['deltaPct'], 2) if c['deltaPct'] is not None else None,
            it['date'][:10],
        ])
    widths1 = [16, 28, 8, 10, 13, 12, 16, 10, 9, 12]
    for i, w in enumerate(widths1, start=1):
        ws1.column_dimensions[chr(64 + i)].width = w

    ws2 = wb.create_sheet("Historique complet")
    headers2 = ["Code article", "Fournisseur", "Devise", "Quantite", "Tarif du jour", "Total", "Date", "Lot RFQ"]
    ws2.append(headers2)
    for c in ws2[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="5B4FE9")
        c.alignment = Alignment(horizontal="center")
    for r in history:
        ws2.append([r['code'], r['fournisseur'], r['devise'], r['qte'], r['tarif'], r['total'], r['date'][:10], r['batch_id']])
    widths2 = [16, 28, 8, 10, 13, 12, 12, 14]
    for i, w in enumerate(widths2, start=1):
        ws2.column_dimensions[chr(64 + i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"SPL_export_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=filename,
                      mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route('/api/export/pdf')
def api_export_pdf():
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_LEFT

    conn = get_db()
    items = get_current_state(conn)
    analysis_resp = api_supplier_analysis()
    analysis = analysis_resp.get_json() if hasattr(analysis_resp, 'get_json') else []
    conn.close()

    gains = [i for i in items if i['comparison']['status'] == 'gain']
    pertes = [i for i in items if i['comparison']['status'] == 'perte']
    gain_sum = sum(abs(i['comparison']['delta']) for i in gains)
    perte_sum = sum(abs(i['comparison']['delta']) for i in pertes)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=18*mm, bottomMargin=15*mm, leftMargin=15*mm, rightMargin=15*mm)
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('TitleX', parent=styles['Title'], textColor=colors.HexColor("#1B2033"), fontSize=20)
    h2 = ParagraphStyle('H2X', parent=styles['Heading2'], textColor=colors.HexColor("#5B4FE9"), spaceBefore=14, spaceAfter=6)
    body = ParagraphStyle('BodyX', parent=styles['Normal'], fontSize=9.5, leading=13, alignment=TA_LEFT)
    small = ParagraphStyle('SmallX', parent=styles['Normal'], fontSize=8, textColor=colors.grey)

    story = []
    story.append(Paragraph("Rapport d'analyse — Suivi Fournisseurs", title_style))
    story.append(Paragraph(f"Genere le {datetime.now().strftime('%d/%m/%Y a %H:%M')}", small))
    story.append(Spacer(1, 10))

    kpi_data = [
        ["Articles suivis", str(len(items))],
        ["Gains actuels", f"{len(gains)}  ({fmt2(gain_sum)})"],
        ["Pertes actuelles", f"{len(pertes)}  ({fmt2(perte_sum)})"],
        ["Solde net", fmt2(gain_sum - perte_sum)],
    ]
    kpi_table = Table(kpi_data, colWidths=[70*mm, 90*mm])
    kpi_table.setStyle(TableStyle([
        ('FONTSIZE', (0, 0), (-1, -1), 9.5),
        ('TEXTCOLOR', (0, 0), (0, -1), colors.HexColor("#767C94")),
        ('FONTNAME', (1, 0), (1, -1), 'Helvetica-Bold'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('LINEBELOW', (0, 0), (-1, -1), 0.4, colors.HexColor("#E6E9F5")),
    ]))
    story.append(kpi_table)

    story.append(Paragraph("Etat de tous les articles suivis", h2))
    table_data = [["Code", "Fournisseur", "Devise", "Qte", "Tarif", "Total", "Statut", "Ecart %"]]
    status_labels = {'gain': 'Gain', 'perte': 'Perte', 'stable': 'Stable', 'new': 'Nouveau', 'nc': 'Devise diff.'}
    for it in items:
        c = it['comparison']
        table_data.append([
            it['code'], it['fournisseur'][:22], it['devise'], fmt2(it['qte']), fmt2(it['tarif']), fmt2(it['total']),
            status_labels.get(c['status'], c['status']),
            f"{c['deltaPct']:.1f}%" if c['deltaPct'] is not None else "—",
        ])
    t = Table(table_data, repeatRows=1, colWidths=[24*mm, 38*mm, 13*mm, 16*mm, 18*mm, 20*mm, 20*mm, 16*mm])
    style_cmds = [
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#5B4FE9")),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 7.5),
        ('GRID', (0, 0), (-1, -1), 0.3, colors.HexColor("#E6E9F5")),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F6FC")]),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
    ]
    for i, it in enumerate(items, start=1):
        st = it['comparison']['status']
        color = colors.HexColor("#16B27A") if st == 'gain' else colors.HexColor("#F0483E") if st == 'perte' else colors.HexColor("#767C94")
        style_cmds.append(('TEXTCOLOR', (6, i), (6, i), color))
    t.setStyle(TableStyle(style_cmds))
    story.append(t)

    if analysis:
        story.append(Paragraph("Analyse fournisseurs et recommandations", h2))
        for a in analysis:
            verdict = "Bon choix" if a.get('isGoodChoice') else ("A revoir" if a['comparable'] else "Non comparable")
            vcolor = "#16B27A" if a.get('isGoodChoice') else ("#F0483E" if a['comparable'] else "#767C94")
            story.append(Paragraph(
                f"<b>{a['code']}</b> &nbsp;&nbsp; <font color='{vcolor}'><b>{verdict}</b></font>", body))
            story.append(Paragraph(a['avis'], body))
            story.append(Spacer(1, 6))

    doc.build(story)
    buf.seek(0)
    filename = f"SPL_rapport_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/pdf")


init_db()

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5678, debug=False)
