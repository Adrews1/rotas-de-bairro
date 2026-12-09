"""Comparador de destinos. Servidor local, restrito ao navegador desta máquina."""
import io
import json
import sqlite3
import threading
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

ROOT = Path(__file__).resolve().parents[1]
DB = ROOT / "listas.sqlite3"
HOST = "127.0.0.1"
API = "https://api.heigit.org/"


def provider(path, key, params):
    req = Request(API + path + "?" + urlencode(params), headers={"Authorization": key})
    try:
        with urlopen(req, timeout=25) as result:
            return json.load(result)
    except HTTPError as exc:
        messages = {401: "Chave inválida.", 403: "Confira a chave e a cota.", 429: "Limite de consultas atingido. Tente mais tarde."}
        raise ValueError(messages.get(exc.code, "Consulta recusada pelo serviço.")) from exc
    except (URLError, TimeoutError) as exc:
        raise ValueError("Serviço indisponível. Confira a conexão.") from exc


def maps_link(start, end, mode):
    return "https://www.google.com/maps/dir/?" + urlencode(dict(api=1, origin=start, destination=end, travelmode=mode))


def export(data):
    book = Workbook()
    sheet = book.active
    sheet.title = "Destinos"
    columns = ["Nome", "Endereço", "Atendimento / observações", "Endereço reconhecido", "Distância (km)", "Tempo (min)", "Situação", "Google Maps"]
    sheet.append(columns)
    for r in data["rows"]:
        sheet.append([r.get(k) for k in ("name", "addr", "notes", "label", "km", "minutes", "status")])
        if r.get("coordinates") and data.get("originCoordinates"):
            link = sheet.cell(sheet.max_row, 8, "Abrir rota")
            link.hyperlink = maps_link(data["originCoordinates"], r["coordinates"], data["mode"])
            link.style = "Hyperlink"
    meta = book.create_sheet("Consulta")
    for k in ("Origem", "Transporte", "Data", "Ordenação", "Limite de minutos", "Dados"):
        meta.append([k, data["meta"].get(k, "")])
    for ws in book:
        for row in ws:
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
        for cell in ws[1]:
            cell.font = Font(bold=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for col, width in zip("ABCDEFGH", (33, 45, 34, 50, 18, 16, 44, 18)):
        sheet.column_dimensions[col].width = width
    meta.column_dimensions["A"].width = 24
    meta.column_dimensions["B"].width = 85
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


def workbook_data(raw):
    with zipfile.ZipFile(io.BytesIO(raw)) as archive:
        if sum(f.file_size for f in archive.infolist()) > 32_000_000:
            raise ValueError("Planilha muito grande.")
    wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    sheets = {}
    try:
        for ws in wb:
            rows = []
            for row in ws.values:
                if len(row) > 100 or len(rows) > 5000:
                    raise ValueError("Use até 5.000 destinos e 100 colunas por aba.")
                if any(x is not None for x in row):
                    rows.append([str(x).strip() if x is not None else "" for x in row])
            if rows:
                sheets[ws.title] = rows
    finally:
        wb.close()
    if not sheets:
        raise ValueError("A planilha está vazia.")
    return sheets


def dispatch(path, d):
    if path == "/lookup":
        features = provider("pelias/v1/search", d["key"], {"text": d["address"], "boundary.country": "BR", "size": 3})["features"]
        return [{"label": f["properties"]["label"], "xy": f["geometry"]["coordinates"]} for f in features]
    if path == "/route":
        profile = {"walking": "foot-walking", "driving": "driving-car"}[d["mode"]]
        result = provider("openrouteservice/v2/directions/" + profile, d["key"], {"start": d["start"], "end": d["end"]})
        s = result["features"][0]["properties"]["summary"]
        return {"km": s["distance"] / 1000, "minutes": s["duration"] / 60}
    with sqlite3.connect(DB) as db:
        db.execute("CREATE TABLE IF NOT EXISTS lists(name TEXT PRIMARY KEY, places TEXT NOT NULL)")
        if path == "/lists":
            return [r[0] for r in db.execute("SELECT name FROM lists ORDER BY name")]
        if path == "/save":
            db.execute("INSERT OR REPLACE INTO lists VALUES (?,?)", (d["name"], json.dumps(d["places"])))
        elif path == "/load":
            row = db.execute("SELECT places FROM lists WHERE name=?", (d["name"],)).fetchone()
            if not row:
                raise ValueError("Lista não encontrada.")
            return json.loads(row[0])
        elif path == "/delete":
            db.execute("DELETE FROM lists WHERE name=?", (d["name"],))
        else:
            raise ValueError("Operação desconhecida.")
        return True


class Handler(BaseHTTPRequestHandler):
    def respond(self, body, mime, code=200):
        self.send_response(code)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        files = {"/": "frontend/index.html", "/exemplo.xlsx": "exemplos/exemplo.xlsx"}
        if self.path not in files:
            return self.send_error(404)
        self.respond((ROOT / files[self.path]).read_bytes(), "text/html; charset=utf-8" if self.path == "/" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    def do_POST(self):
        expected = f"{HOST}:{self.server.server_port}"
        if self.headers.get("Host") != expected or self.headers.get("Origin") != "http://" + expected:
            return self.send_error(403)
        try:
            size = int(self.headers["Content-Length"])
            if not 0 < size <= 8_000_000:
                raise ValueError("O limite por arquivo é 8 MB.")
            raw = self.rfile.read(size)
            if self.path == "/import":
                result = workbook_data(raw)
            else:
                data = json.loads(raw)
                if self.path == "/export":
                    return self.respond(export(data), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                result = dispatch(self.path, data)
            self.respond(json.dumps(result).encode(), "application/json")
        except Exception as exc:
            message = str(exc) if type(exc) == ValueError else "Não foi possível processar os dados. Confira a planilha ou tente novamente."
            self.respond(json.dumps({"error": message}).encode(), "application/json", 400)


def main():
    server = ThreadingHTTPServer((HOST, 0), Handler)
    url = f"http://{HOST}:{server.server_port}"
    print("Comparador aberto em", url, flush=True)
    threading.Timer(.4, webbrowser.open, args=(url,)).start()
    server.serve_forever()
