from flask import Flask, jsonify, request, send_from_directory
from openpyxl import load_workbook
from pathlib import Path
from datetime import datetime
import os
import shutil

BASE = Path(__file__).resolve().parent
DB = Path(os.environ.get("ESCALA_DB", BASE / "banco_escala_trabalho.xlsx"))
if not DB.exists():
    DB.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BASE / "banco_escala_trabalho.xlsx", DB)
app = Flask(__name__, static_folder=".", static_url_path="")

def date_key(value):
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    text = str(value)
    for pattern in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, pattern).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return text

def load_data():
    wb = load_workbook(DB)
    people = []
    tasks = []
    flights_catalog = []
    assignments = {}
    flights_day = {}

    ws = wb["Pessoas"]
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[0] and row[2] != "Não":
            people.append(str(row[1]))

    ws = wb["Tarefas"]
    roles = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[0] and row[4] != "Não":
            roles.append({"name": str(row[1]), "label": str(row[2] or ""), "color": str(row[3] or "#1769e0")})

    ws = wb["Voos"]
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[0] and row[2] != "Não":
            flights_catalog.append(str(row[1]))

    people_by_id = {}
    ws = wb["Pessoas"]
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[0]: people_by_id[int(row[0])] = str(row[1])

    task_by_id = {}
    ws = wb["Tarefas"]
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[0]: task_by_id[int(row[0])] = str(row[1])

    ws = wb["Escala"]
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row[0] or not row[1] or not row[2] or not row[3]:
            continue
        date = row[1]
        key = date_key(date)
        assignments.setdefault(key, []).append([people_by_id.get(int(row[2]), ""), task_by_id.get(int(row[3]), "")])

    flight_by_id = {}
    ws = wb["Voos"]
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[0]: flight_by_id[int(row[0])] = str(row[1])

    ws = wb["Voos_Dia"]
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row[0] or not row[1] or not row[3]:
            continue
        date = row[1]
        key = date_key(date)
        flights_day.setdefault(key, []).append([flight_by_id.get(int(row[2]), ""), str(row[3])])

    return {
        "people": people,
        "roles": roles,
        "flightCatalog": flights_catalog,
        "assignments": assignments,
        "flights": flights_day,
    }

def next_id(ws):
    vals = [r[0].value for r in ws.iter_rows(min_row=3, max_col=1) if isinstance(r[0].value, int)]
    return max(vals, default=0) + 1

def rewrite_sheet(wb, name, headers, rows):
    ws = wb[name]
    # Preserve header and description rows; rewrite data rows.
    if ws.max_row >= 3:
        ws.delete_rows(3, ws.max_row - 2)
    for r, row in enumerate(rows, 3):
        for c, value in enumerate(row, 1):
            ws.cell(r, c, value)

def save_data(data):
    wb = load_workbook(DB)

    # Rebuild master people/tasks/flight catalog using IDs in order.
    rewrite_sheet(wb, "Pessoas", ["pessoa_id","nome","ativo"], [
        (i+1, name, "Sim") for i, name in enumerate(data.get("people", []))
    ])
    rewrite_sheet(wb, "Tarefas", ["tarefa_id","nome","cor","cor_hex","ativo"], [
        (i+1, r["name"], r.get("label",""), r.get("color","#1769e0"), "Sim")
        for i, r in enumerate(data.get("roles", []))
    ])
    rewrite_sheet(wb, "Voos", ["voo_id","nome_voo","ativo"], [
        (i+1, name, "Sim") for i, name in enumerate(data.get("flightCatalog", []))
    ])

    people_id = {name:i+1 for i,name in enumerate(data.get("people", []))}
    role_id = {r["name"]:i+1 for i,r in enumerate(data.get("roles", []))}
    flight_id = {name:i+1 for i,name in enumerate(data.get("flightCatalog", []))}

    scale_rows=[]
    eid=1
    for date, rows in data.get("assignments", {}).items():
        for person, task in rows:
            if person in people_id and task in role_id:
                scale_rows.append((eid, datetime.strptime(date_key(date), "%Y-%m-%d"), people_id[person], role_id[task]))
                eid += 1
    rewrite_sheet(wb, "Escala", ["escala_id","data","pessoa_id","tarefa_id"], scale_rows)

    flight_rows=[]
    fid=1
    for date, rows in data.get("flights", {}).items():
        for flight, volumes in rows:
            if flight in flight_id:
                flight_rows.append((fid, datetime.strptime(date_key(date), "%Y-%m-%d"), flight_id[flight], int(volumes)))
                fid += 1
    rewrite_sheet(wb, "Voos_Dia", ["voo_dia_id","data","voo_id","volumes"], flight_rows)

    wb.save(DB)

@app.get("/")
def index():
    return send_from_directory(BASE, "index.html")

@app.get("/api/state")
def api_state():
    return jsonify(load_data())

@app.post("/api/state")
def api_save():
    save_data(request.get_json(force=True))
    return jsonify({"ok": True})

if __name__ == "__main__":
    host = os.environ.get("HOST", "127.0.0.1")
    port = int(os.environ.get("PORT", "5000"))
    print(f"Escala de Trabalho em http://{host}:{port}")
    app.run(host=host, port=port, debug=False)
