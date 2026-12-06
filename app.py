from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import json
import io
import sqlite3
import threading
import webbrowser
import zipfile
from datetime import date, datetime
from urllib.parse import urlparse
from xml.sax.saxutils import escape

ROOT = Path(__file__).parent
DB = ROOT / "tramites.db"
STATUSES = {"Recibido", "En revisión", "Observado", "Aprobado", "Rechazado"}


def make_xlsx(rows):
    headers = ["Código", "Ciudadano", "Tipo de trámite", "Área", "Fecha de ingreso",
               "Fecha límite", "Estado", "Notas", "Observaciones", "Derivaciones", "Última actualización"]
    values = [headers]
    values.extend([[row[key] for key in ("code", "citizen", "procedure", "area", "received", "due",
                                         "status", "notes", "observations", "transfers", "updated")]
                   for row in rows])

    def cell_xml(value, ref):
        if isinstance(value, (int, float)):
            return f'<c r="{ref}"><v>{value}</v></c>'
        return f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(value or ""))}</t></is></c>'

    sheet_rows = []
    for row_num, row in enumerate(values, 1):
        cells = []
        for col_num, value in enumerate(row, 1):
            col = ""
            n = col_num
            while n:
                n, rem = divmod(n - 1, 26)
                col = chr(65 + rem) + col
            cells.append(cell_xml(value, f"{col}{row_num}"))
        sheet_rows.append(f'<row r="{row_num}">{"".join(cells)}</row>')
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             f'<sheetData>{"".join(sheet_rows)}</sheetData></worksheet>')
    files = {
        "[Content_Types].xml": ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
          '</Types>'),
        "_rels/.rels": ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
          '</Relationships>'),
        "xl/workbook.xml": ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
          '<sheets><sheet name="Trámites" sheetId="1" r:id="rId1"/></sheets></workbook>'),
        "xl/_rels/workbook.xml.rels": ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
          '</Relationships>'),
        "xl/worksheets/sheet1.xml": sheet,
    }
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as workbook:
        for name, content in files.items():
            workbook.writestr(name, content)
    return output.getvalue()


def connect():
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    return con


def init_db():
    with connect() as con:
        con.execute("""CREATE TABLE IF NOT EXISTS cases (
            id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT UNIQUE NOT NULL,
            citizen TEXT NOT NULL, procedure TEXT NOT NULL, area TEXT NOT NULL,
            received TEXT NOT NULL, due TEXT NOT NULL, status TEXT NOT NULL,
            notes TEXT NOT NULL DEFAULT '', observations INTEGER NOT NULL DEFAULT 0,
            transfers INTEGER NOT NULL DEFAULT 0, updated TEXT NOT NULL
        )""")
        con.execute("""CREATE TABLE IF NOT EXISTS events (
            id INTEGER PRIMARY KEY AUTOINCREMENT, case_id INTEGER NOT NULL,
            message TEXT NOT NULL, created TEXT NOT NULL,
            FOREIGN KEY(case_id) REFERENCES cases(id)
        )""")


def predict_risk(row):
    """Train a tiny logistic model from resolved local cases; use a transparent fallback until enough history exists."""
    with connect() as con:
        history = con.execute("SELECT * FROM cases WHERE status IN ('Aprobado','Rechazado')").fetchall()
    if len(history) >= 8 and len({int((date.fromisoformat(x['updated']) > date.fromisoformat(x['due']))) for x in history}) == 2:
        def features(x):
            total = max(1, (date.fromisoformat(x['due']) - date.fromisoformat(x['received'])).days)
            elapsed = max(0, (date.today() - date.fromisoformat(x['received'])).days)
            return [min(2, elapsed / total), min(4, int(x['observations'])) / 4, min(4, int(x['transfers'])) / 4]
        X = [features(x) for x in history]
        y = [int(date.fromisoformat(x['updated']) > date.fromisoformat(x['due'])) for x in history]
        w, b = [0.0] * 3, 0.0
        for _ in range(500):
            for xi, yi in zip(X, y):
                z = max(-20, min(20, b + sum(a*c for a,c in zip(w, xi))))
                p = 1 / (1 + __import__('math').exp(-z))
                err = p - yi
                w = [a - .08 * (err*c + .01*a) for a,c in zip(w, xi)]
                b -= .08 * err
        x = features(row)
        z = max(-20, min(20, b + sum(a*c for a,c in zip(w, x))))
        return round(100 / (1 + __import__('math').exp(-z))), "Modelo logístico entrenado con " + str(len(history)) + " trámites cerrados"
    days_left = (date.fromisoformat(row['due']) - date.today()).days
    age = (date.today() - date.fromisoformat(row['received'])).days
    ratio = age / max(1, (date.fromisoformat(row['due']) - date.fromisoformat(row['received'])).days)
    score = 15 + max(0, ratio - .55) * 90 + int(row['observations']) * 12 + int(row['transfers']) * 7
    if days_left < 0: score += 35
    return min(98, max(5, round(score))), "Estimación inicial por reglas; se entrenará al reunir historial suficiente"


def case_dict(row):
    item = dict(row)
    item['risk'], item['model'] = predict_risk(item)
    item['days_left'] = (date.fromisoformat(item['due']) - date.today()).days
    return item


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *_): pass

    def send_json(self, obj, code=200):
        data = json.dumps(obj, ensure_ascii=False).encode()
        self.send_response(code); self.send_header('Content-Type','application/json; charset=utf-8')
        self.send_header('Content-Length',str(len(data))); self.send_header('Access-Control-Allow-Origin','*'); self.end_headers(); self.wfile.write(data)

    def body(self):
        return json.loads(self.rfile.read(int(self.headers.get('Content-Length',0))) or b'{}')

    def do_GET(self):
        path = urlparse(self.path).path
        if path == '/':
            data = (ROOT/'index.html').read_bytes(); self.send_response(200); self.send_header('Content-Type','text/html; charset=utf-8'); self.send_header('Content-Length',str(len(data))); self.end_headers(); self.wfile.write(data); return
        if path == '/api/cases':
            with connect() as con: rows = con.execute('SELECT * FROM cases ORDER BY due, id DESC').fetchall()
            return self.send_json([case_dict(x) for x in rows])
        if path == '/api/export.xlsx':
            with connect() as con: rows = con.execute('SELECT * FROM cases ORDER BY received DESC, id DESC').fetchall()
            data = make_xlsx(rows)
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            self.send_header('Content-Disposition', 'attachment; filename="tramites_municipales.xlsx"')
            self.send_header('Content-Length', str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        if path.startswith('/api/events/'):
            case_id = int(path.rsplit('/',1)[1])
            with connect() as con: rows=con.execute('SELECT message,created FROM events WHERE case_id=? ORDER BY id DESC',(case_id,)).fetchall()
            return self.send_json([dict(x) for x in rows])
        if path == '/api/track':
            from urllib.parse import parse_qs
            code = parse_qs(urlparse(self.path).query).get('code',[''])[0].strip().upper()
            with connect() as con:
                row=con.execute('SELECT code,procedure,received,due,status,area,updated FROM cases WHERE code=?',(code,)).fetchone()
                if not row: return self.send_json({'error':'No encontramos un trámite con ese código.'},404)
                events=con.execute('SELECT message,created FROM events WHERE case_id=(SELECT id FROM cases WHERE code=?) ORDER BY id DESC',(code,)).fetchall()
            return self.send_json({'case':dict(row),'events':[dict(x) for x in events]})
        return self.send_json({'error':'No encontrado'},404)

    def do_POST(self):
        if self.path != '/api/cases': return self.send_json({'error':'No encontrado'},404)
        d=self.body()
        required=['citizen','procedure','area','received','due']
        if any(not str(d.get(k,'')).strip() for k in required): return self.send_json({'error':'Completa todos los campos obligatorios.'},400)
        try:
            date.fromisoformat(d['received']); date.fromisoformat(d['due'])
            with connect() as con:
                code='MPY-'+datetime.now().strftime('%y%m%d%H%M%S')
                cur=con.execute('INSERT INTO cases(code,citizen,procedure,area,received,due,status,notes,updated) VALUES(?,?,?,?,?,?,?,?,?)',(code,d['citizen'].strip(),d['procedure'],d['area'],d['received'],d['due'],'Recibido',d.get('notes','').strip(),date.today().isoformat()))
                con.execute('INSERT INTO events(case_id,message,created) VALUES(?,?,?)',(cur.lastrowid,'Solicitud registrada',datetime.now().isoformat(timespec='minutes')))
            return self.send_json({'ok':True,'code':code},201)
        except ValueError: return self.send_json({'error':'Las fechas no son válidas.'},400)

    def do_PATCH(self):
        try: case_id=int(urlparse(self.path).path.rsplit('/',1)[1]); d=self.body()
        except Exception: return self.send_json({'error':'Solicitud no válida.'},400)
        status=d.get('status')
        if status not in STATUSES: return self.send_json({'error':'Estado no válido.'},400)
        with connect() as con:
            old=con.execute('SELECT status FROM cases WHERE id=?',(case_id,)).fetchone()
            if not old: return self.send_json({'error':'Trámite no encontrado.'},404)
            con.execute('UPDATE cases SET status=?, observations=observations+?, transfers=transfers+?, updated=? WHERE id=?',(status,int(bool(d.get('observation'))),int(bool(d.get('transfer'))),date.today().isoformat(),case_id))
            msg='Estado actualizado: '+status
            if d.get('observation'): msg+=' · Se solicitó subsanación'
            if d.get('transfer'): msg+=' · Derivado a otra área'
            con.execute('INSERT INTO events(case_id,message,created) VALUES(?,?,?)',(case_id,msg,datetime.now().isoformat(timespec='minutes')))
        return self.send_json({'ok':True})

    def do_DELETE(self):
        try: case_id = int(urlparse(self.path).path.rsplit('/', 1)[1])
        except (ValueError, IndexError): return self.send_json({'error':'Identificador no válido.'},400)
        with connect() as con:
            exists = con.execute('SELECT id FROM cases WHERE id=?', (case_id,)).fetchone()
            if not exists: return self.send_json({'error':'Trámite no encontrado.'},404)
            con.execute('DELETE FROM events WHERE case_id=?', (case_id,))
            con.execute('DELETE FROM cases WHERE id=?', (case_id,))
        return self.send_json({'ok':True})


if __name__ == '__main__':
    init_db()
    server=ThreadingHTTPServer(('127.0.0.1',8000),Handler)
    print('Sistema de Trámites MPY: http://127.0.0.1:8000')
    threading.Timer(1.0, lambda: webbrowser.open('http://127.0.0.1:8000')).start()
    server.serve_forever()
