#!/usr/bin/env python3
import html
import os
import sqlite3
import zipfile
from datetime import date, datetime
from email.parser import BytesParser
from email.policy import default as email_policy
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from urllib.parse import parse_qs, quote, unquote, urlparse

import openpyxl
from docx import Document

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, 'dossier.db')
PORT = 8765

SCHEMA = """
CREATE TABLE IF NOT EXISTS personen (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    naam TEXT, rol TEXT, geboortedatum TEXT, parketnummer TEXT,
    start_voorarrest TEXT, einde_voorarrest TEXT, antecedenten TEXT, toelichting TEXT
);
CREATE TABLE IF NOT EXISTS feiten (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    feit_nr TEXT, omschrijving TEXT, artikel TEXT, periode_van TEXT, periode_tot TEXT, plaats TEXT
);
CREATE TABLE IF NOT EXISTS koppelingen (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    persoon TEXT, feit_nr TEXT, hoedanigheid TEXT, rol TEXT
);
CREATE TABLE IF NOT EXISTS bewijs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    bewijs_nr TEXT, soort TEXT, pv_nummer TEXT, pagina TEXT, samenvatting TEXT, verklaring_van TEXT
);
CREATE TABLE IF NOT EXISTS bewijs_koppeling (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    bewijs_nr TEXT, feit_nr TEXT, persoon TEXT, strekking TEXT
);
CREATE TABLE IF NOT EXISTS beoordelingen (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    verdachte TEXT, feit_nr TEXT, oordeel TEXT, toelichting TEXT
);
"""

ENTITIES = {
    'personen': {
        'label': 'Personen',
        'fields': [
            ('naam', 'Naam', 'text'),
            ('rol', 'Rol (bijv. verdachte, aangever)', 'text'),
            ('geboortedatum', 'Geboortedatum (jjjj-mm-dd)', 'text'),
            ('parketnummer', 'Parketnummer', 'text'),
            ('start_voorarrest', 'Start voorarrest (jjjj-mm-dd)', 'text'),
            ('einde_voorarrest', 'Einde voorarrest (jjjj-mm-dd, leeg als lopend)', 'text'),
            ('antecedenten', 'Antecedenten', 'text'),
            ('toelichting', 'Toelichting', 'text'),
        ],
    },
    'feiten': {
        'label': 'Feiten',
        'fields': [
            ('feit_nr', 'FeitNr', 'text'),
            ('omschrijving', 'Omschrijving', 'text'),
            ('artikel', 'Artikel', 'text'),
            ('periode_van', 'Periode van (jjjj-mm-dd)', 'text'),
            ('periode_tot', 'Periode tot (jjjj-mm-dd)', 'text'),
            ('plaats', 'Plaats', 'text'),
        ],
    },
    'koppelingen': {
        'label': 'Koppelingen (persoon - feit)',
        'fields': [
            ('persoon', 'Persoon', 'select:personen'),
            ('feit_nr', 'FeitNr', 'select:feiten'),
            ('hoedanigheid', 'Hoedanigheid (bijv. verdachte, aangever)', 'text'),
            ('rol', 'Rol (bijv. pleger, medepleger)', 'text'),
        ],
    },
    'bewijs': {
        'label': 'Bewijsmiddelen',
        'fields': [
            ('bewijs_nr', 'BewijsNr', 'text'),
            ('soort', 'Soort', 'text'),
            ('pv_nummer', 'PV-nummer', 'text'),
            ('pagina', 'Pagina', 'text'),
            ('samenvatting', 'Samenvatting', 'text'),
            ('verklaring_van', 'Verklaring van', 'text'),
        ],
    },
    'bewijs_koppeling': {
        'label': 'Bewijs koppelen (bewijs - feit - verdachte)',
        'fields': [
            ('bewijs_nr', 'BewijsNr', 'select:bewijs'),
            ('feit_nr', 'FeitNr', 'select:feiten'),
            ('persoon', 'Verdachte', 'select:personen'),
            ('strekking', 'Strekking (belastend/ontlastend)', 'text'),
        ],
    },
    'beoordelingen': {
        'label': 'Mijn beoordeling',
        'fields': [
            ('verdachte', 'Verdachte', 'select:personen'),
            ('feit_nr', 'FeitNr', 'select:feiten'),
            ('oordeel', 'Oordeel (bijv. sterk, zwak)', 'text'),
            ('toelichting', 'Toelichting', 'text'),
        ],
    },
}


def connect(db_path=DB_PATH):
    con = sqlite3.connect(db_path)
    con.row_factory = sqlite3.Row
    return con


def init_db(db_path=DB_PATH):
    con = connect(db_path)
    con.executescript(SCHEMA)
    con.commit()
    con.close()


def cell_str(value):
    if value is None:
        return ''
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def rows_from(ws, start_row=5):
    for row in ws.iter_rows(min_row=start_row, values_only=True):
        if row and any(cell_str(v) for v in row):
            yield [cell_str(v) for v in row]


def import_excel(db_path, excel_path):
    init_db(db_path)
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    con = connect(db_path)
    for table in SCHEMA.split('CREATE TABLE IF NOT EXISTS')[1:]:
        name = table.split('(')[0].strip()
        con.execute(f'DELETE FROM {name}')
    counts = {}

    cur = con.cursor()
    n = 0
    for r in rows_from(wb['Personen']):
        cur.execute(
            'INSERT INTO personen (naam, rol, geboortedatum, parketnummer, start_voorarrest, '
            'einde_voorarrest, antecedenten, toelichting) VALUES (?,?,?,?,?,?,?,?)',
            (r[0], r[1], r[2], r[3], r[4], r[5], r[7] if len(r) > 7 else '', r[8] if len(r) > 8 else ''),
        )
        n += 1
    counts['personen'] = n

    n = 0
    for r in rows_from(wb['Feiten']):
        cur.execute(
            'INSERT INTO feiten (feit_nr, omschrijving, artikel, periode_van, periode_tot, plaats) '
            'VALUES (?,?,?,?,?,?)',
            (r[0], r[1], r[2], r[3], r[4], r[5]),
        )
        n += 1
    counts['feiten'] = n

    n = 0
    for r in rows_from(wb['Koppelingen']):
        cur.execute(
            'INSERT INTO koppelingen (persoon, feit_nr, hoedanigheid, rol) VALUES (?,?,?,?)',
            (r[0], r[1], r[2], r[3] if len(r) > 3 else ''),
        )
        n += 1
    counts['koppelingen'] = n

    n = 0
    for r in rows_from(wb['Bewijs']):
        cur.execute(
            'INSERT INTO bewijs (bewijs_nr, soort, pv_nummer, pagina, samenvatting, verklaring_van) '
            'VALUES (?,?,?,?,?,?)',
            (r[0], r[1], r[2], r[3], r[4], r[5] if len(r) > 5 else ''),
        )
        n += 1
    counts['bewijs'] = n

    ws = wb['Bewijskoppeling']
    header = [cell_str(c.value) for c in ws[4]]
    suspect_cols = {i: name for i, name in enumerate(header) if i >= 2 and name}
    n = 0
    for r in rows_from(ws):
        bewijs_nr, feit_nr = r[0], r[1]
        for idx, persoon in suspect_cols.items():
            strekking = r[idx] if idx < len(r) else ''
            if strekking:
                cur.execute(
                    'INSERT INTO bewijs_koppeling (bewijs_nr, feit_nr, persoon, strekking) '
                    'VALUES (?,?,?,?)',
                    (bewijs_nr, feit_nr, persoon, strekking),
                )
                n += 1
    counts['bewijs_koppeling'] = n

    n = 0
    for r in rows_from(wb['Beoordeling']):
        cur.execute(
            'INSERT INTO beoordelingen (verdachte, feit_nr, oordeel, toelichting) VALUES (?,?,?,?)',
            (r[0], r[1], r[2], r[3] if len(r) > 3 else ''),
        )
        n += 1
    counts['beoordelingen'] = n

    con.commit()
    con.close()
    return counts


def days_detention(start, end):
    if not start:
        return ''
    try:
        start_date = date.fromisoformat(start)
        end_date = date.fromisoformat(end) if end else date.today()
    except ValueError:
        return ''
    return str((end_date - start_date).days + 1)


def evidence_line(row):
    parts = [f"{row['bewijs_nr']} – {row['soort']}"]
    meta = []
    if row['pv_nummer']:
        meta.append(row['pv_nummer'])
    if row['pagina']:
        meta.append(f"pagina {row['pagina']}")
    if meta:
        parts[0] += f" ({', '.join(meta)})"
    line = ': '.join(parts) + f": {row['samenvatting']}"
    if row['verklaring_van']:
        line += f" — verklaring van {row['verklaring_van']}"
    return line


def generate_word(naam, db_path=DB_PATH):
    con = connect(db_path)
    persoon = con.execute('SELECT * FROM personen WHERE naam = ?', (naam,)).fetchone()
    doc = Document()
    doc.add_heading(f'Dossieroverzicht – {naam}', 0)

    doc.add_heading('Persoonlijke gegevens', 1)
    if persoon:
        fields = [
            ('Rol', persoon['rol']),
            ('Geboortedatum', persoon['geboortedatum']),
            ('Parketnummer', persoon['parketnummer']),
            ('Start voorarrest', persoon['start_voorarrest']),
            ('Einde voorarrest', persoon['einde_voorarrest'] or 'lopend'),
            ('Dagen voorarrest', days_detention(persoon['start_voorarrest'], persoon['einde_voorarrest'])),
            ('Antecedenten', persoon['antecedenten']),
            ('Toelichting', persoon['toelichting']),
        ]
        for label, value in fields:
            if value:
                p = doc.add_paragraph()
                p.add_run(f'{label}: ').bold = True
                p.add_run(str(value))
    else:
        doc.add_paragraph(f'Geen persoongegevens gevonden voor {naam}.')

    doc.add_heading('Feiten en bewijs', 1)
    feiten = con.execute(
        'SELECT k.feit_nr, k.hoedanigheid, k.rol AS koppel_rol, f.omschrijving, f.artikel, '
        'f.periode_van, f.periode_tot, plaats FROM koppelingen k '
        'LEFT JOIN feiten f ON f.feit_nr = k.feit_nr WHERE k.persoon = ? ORDER BY k.feit_nr',
        (naam,),
    ).fetchall()

    if not feiten:
        doc.add_paragraph('Geen feiten gekoppeld aan deze persoon.')

    for feit in feiten:
        doc.add_heading(f"Feit { feit['feit_nr']}: {feit['omschrijving'] or ''}", 2)
        meta = []
        if feit['artikel']:
            meta.append(f"Artikel: {feit['artikel']}")
        if feit['periode_van'] or feit['periode_tot']:
            meta.append(f"Periode: {feit['periode_van'] or '?'} t/m {feit['periode_tot'] or '?'}")
        if feit['plaats']:
            meta.append(f"Plaats: {feit['plaats']}")
        if feit['hoedanigheid']:
            meta.append(f"Hoedanigheid: {feit['hoedanigheid']}")
        if feit['koppel_rol']:
            meta.append(f"Rol: {feit['koppel_rol']}")
        if meta:
            doc.add_paragraph(' | '.join(meta))

        bewijs_rows = con.execute(
            'SELECT b.* FROM bewijs_koppeling bk JOIN bewijs b ON b.bewijs_nr = bk.bewijs_nr '
            'WHERE bk.persoon = ? AND bk.feit_nr = ? AND bk.strekking = ? ORDER BY b.bewijs_nr',
            (naam, feit['feit_nr'], 'belastend'),
        ).fetchall()
        doc.add_heading('Belastend bewijs', 3)
        if bewijs_rows:
            for row in bewijs_rows:
                doc.add_paragraph(evidence_line(row), style='List Bullet')
        else:
            doc.add_paragraph('Geen belastend bewijs gekoppeld.')

        ont_rows = con.execute(
            'SELECT b.* FROM bewijs_koppeling bk JOIN bewijs b ON b.bewijs_nr = bk.bewijs_nr '
            'WHERE bk.persoon = ? AND bk.feit_nr = ? AND bk.strekking = ? ORDER BY b.bewijs_nr',
            (naam, feit['feit_nr'], 'ontlastend'),
        ).fetchall()
        doc.add_heading('Ontlastend bewijs', 3)
        if ont_rows:
            for row in ont_rows:
                doc.add_paragraph(evidence_line(row), style='List Bullet')
        else:
            doc.add_paragraph('Geen ontlastend bewijs gekoppeld.')

        beoordeling = con.execute(
            'SELECT * FROM beoordelingen WHERE verdachte = ? AND feit_nr = ?',
            (naam, feit['feit_nr']),
        ).fetchone()
        if beoordeling:
            p = doc.add_paragraph()
            p.add_run('Mijn beoordeling: ').bold = True
            p.add_run(str(beoordeling['oordeel'] or ''))
            if beoordeling['toelichting']:
                doc.add_paragraph(str(beoordeling['toelichting']))

    doc.add_paragraph(f'Gegenereerd op {date.today().isoformat()} met Dossiertool.')
    con.close()
    buffer = BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def suspect_names(con):
    rows = con.execute(
        "SELECT DISTINCT naam FROM personen WHERE rol = 'verdachte' "
        'UNION SELECT DISTINCT persoon AS naam FROM koppelingen WHERE hoedanigheid = ?',
        ('verdachte',),
    ).fetchall()
    return sorted(r['naam'] for r in rows)


def generate_zip(db_path=DB_PATH):
    con = connect(db_path)
    names = suspect_names(con)
    con.close()
    buffer = BytesIO()
    with zipfile.ZipFile(buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
        for naam in names:
            safe = ''.join(c if c.isalnum() else '_' for c in naam)
            zf.writestr(f'Dossier_{safe}.docx', generate_word(naam, db_path))
    return buffer.getvalue()


def esc(value):
    return html.escape('' if value is None else str(value))


def page(title, body):
    nav = ' '.join(f"<a href='/{e}'>{esc(cfg['label'])}</a>" for e, cfg in ENTITIES.items())
    return f"""<!doctype html>
<html lang="nl"><head><meta charset="utf-8"><title>{esc(title)}</title>
<style>
body {{ font-family: sans-serif; max-width: 1100px; margin: 2em auto; padding: 0 1em; }}
table {{ border-collapse: collapse; margin: 1em 0; }}
td, th {{ border: 1px solid #ccc; padding: 4px 8px; text-align: left; vertical-align: top; }}
input, select {{ padding: 4px; margin: 2px; }}
nav a {{ margin-right: 1em; }}
form.inline {{ display: inline; }}
</style></head><body>
<nav><a href="/">Overzicht</a> {nav} <a href="/import">Excel importeren</a></nav>
<h1>{esc(title)}</h1>
{body}
</body></html>"""


def options_for(kind, con):
    if kind == 'select:personen':
        return [r['naam'] for r in con.execute('SELECT naam FROM personen ORDER BY naam')]
    if kind == 'select:feiten':
        return [r['feit_nr'] for r in con.execute('SELECT feit_nr FROM feiten ORDER BY feit_nr')]
    if kind == 'select:bewijs':
        return [r['bewijs_nr'] for r in con.execute('SELECT bewijs_nr FROM bewijs ORDER BY bewijs_nr')]
    return []


def entity_page(entity, con):
    cfg = ENTITIES[entity]
    fields = cfg['fields']
    rows = con.execute(f'SELECT * FROM {entity}').fetchall()
    out = ['<table><tr><th></th>']
    out += [f'<th>{esc(label)}</th>' for _, label, _ in fields]
    out.append('</tr>')
    for row in rows:
        out.append('<tr>')
        out.append(
            f"<td><form class='inline' method='post' action='/{entity}/delete'>"
            f"<input type='hidden' name='id' value='{row['id']}'><button type='submit'>Verwijder</button></form></td>"
        )
        for name, _, _ in fields:
            out.append(f'<td>{esc(row[name])}</td>')
        out.append('</tr>')
    out.append('</table>')

    out.append(f'<h2>Toevoegen aan {esc(cfg["label"])}</h2><form method="post" action="/{entity}/add">')
    for name, label, kind in fields:
        out.append(f'<div><label>{esc(label)}:<br>')
        if kind.startswith('select:'):
            opts = options_for(kind, con)
            out.append(f'<select name="{name}"><option value=""></option>')
            for opt in opts:
                out.append(f'<option value="{esc(opt)}">{esc(opt)}</option>')
            out.append('</select>')
        else:
            out.append(f'<input type="text" name="{name}" size="40">')
        out.append('</label></div>')
    out.append('<button type="submit">Opslaan</button></form>')
    return ''.join(out)


def index_page(con):
    parts = ['<h2>Gegevens</h2><ul>']
    for entity, cfg in ENTITIES.items():
        n = con.execute(f'SELECT COUNT(*) AS n FROM {entity}').fetchone()['n']
        parts.append(f"<li><a href='/{entity}'>{esc(cfg['label'])}</a>: {n}</li>")
    parts.append('</ul>')
    parts.append('<h2>Word-documenten per verdachte</h2><ul>')
    for naam in suspect_names(con):
        parts.append(f"<li>{esc(naam)} – <a href='/word/{quote(naam)}'>Word-document</a></li>")
    parts.append('</ul>')
    parts.append("<p><a href='/wordzip'>Alle Word-documenten downloaden (ZIP)</a></p>")
    parts.append("<p><a href='/import'>Excel importeren</a> (vervangt alle bestaande gegevens)</p>")
    return ''.join(parts)


def import_form_page():
    return page('Excel importeren', """
<p>Selecteer je dossieroverzicht (.xlsx). De import vervangt alle bestaande gegevens in de lokale database.</p>
<form method="post" action="/import" enctype="multipart/form-data">
<input type="file" name="excel" accept=".xlsx" required>
<button type="submit">Importeren</button>
</form>
""")


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def send_html(self, content, status=200):
        data = content.encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_file(self, data, filename, content_type):
        self.send_response(200)
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Disposition', f'attachment; filename="{filename}"')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def redirect(self, location):
        self.send_response(302)
        self.send_header('Location', location)
        self.end_headers()

    def read_body(self):
        length = int(self.headers.get('Content-Length', 0))
        return self.rfile.read(length)

    def do_GET(self):
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        con = connect()
        if path == '/':
            self.send_html(page('Dossiertool', index_page(con)))
        elif path == '/import':
            self.send_html(import_form_page())
        elif path == '/wordzip':
            con.close()
            self.send_file(generate_zip(), 'dossier_word_documenten.zip',
                           'application/zip')
            return
        elif path.startswith('/word/'):
            naam = path[len('/word/'):]
            data = generate_word(naam)
            con.close()
            safe = ''.join(c if c.isalnum() else '_' for c in naam)
            self.send_file(data, f'Dossier_{safe}.docx',
                           'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
            return
        elif path.strip('/') in ENTITIES:
            entity = path.strip('/')
            self.send_html(page(ENTITIES[entity]['label'], entity_page(entity, con)))
        else:
            self.send_html(page('Niet gevonden', '<p>Pagina niet gevonden.</p>'), status=404)
        con.close()

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        if path == '/import':
            content_type = self.headers.get('Content-Type', '')
            body = self.read_body()
            msg = BytesParser(policy=email_policy).parsebytes(
                b'Content-Type: ' + content_type.encode() + b'\r\nMIME-Version: 1.0\r\n\r\n' + body
            )
            excel_bytes = None
            for part in msg.iter_parts():
                if part.get_param('name', header='content-disposition') == 'excel':
                    excel_bytes = part.get_payload(decode=True)
            if not excel_bytes:
                self.send_html(page('Import mislukt', '<p>Geen bestand ontvangen.</p>'), status=400)
                return
            tmp_path = os.path.join(BASE_DIR, 'import_tijdelijk.xlsx')
            with open(tmp_path, 'wb') as fh:
                fh.write(excel_bytes)
            try:
                counts = import_excel(DB_PATH, tmp_path)
            finally:
                os.remove(tmp_path)
            lijst = ''.join(f'<li>{esc(k)}: {v}</li>' for k, v in counts.items())
            self.send_html(page('Import voltooid',
                                f'<p>Geïmporteerd:</p><ul>{lijst}</ul><p><a href="/">Terug naar overzicht</a></p>'))
            return
        parts = path.strip('/').split('/')
        entity = parts[0]
        action = parts[1] if len(parts) > 1 else ''
        if entity in ENTITIES and action in ('add', 'delete'):
            form = parse_qs(self.read_body().decode('utf-8'))
            con = connect()
            if action == 'add':
                cfg = ENTITIES[entity]
                values = [form.get(name, [''])[0].strip() for name, _, _ in cfg['fields']]
                cols = ', '.join(name for name, _, _ in cfg['fields'])
                con.execute(f'INSERT INTO {entity} ({cols}) VALUES ({",".join("?" * len(values))})', values)
            else:
                con.execute(f'DELETE FROM {entity} WHERE id = ?', (form.get('id', [''])[0],))
            con.commit()
            con.close()
            self.redirect(f'/{entity}')
            return
        self.send_html(page('Niet gevonden', '<p>Pagina niet gevonden.</p>'), status=404)


def main():
    init_db()
    server = ThreadingHTTPServer(('127.0.0.1', PORT), Handler)
    print(f'Dossiertool draait op http://127.0.0.1:{PORT} (stop met Ctrl+C)')
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == '__main__':
    main()
