
import os
import json
import sqlite3
from typing import Optional, List, Any, Dict
import re

from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
import uvicorn
import csv
import time

# NEW: Excel support
from openpyxl import load_workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("CLIENTS_DB_PATH", os.path.join(BASE_DIR, "clients.db"))
DATA_DIR = os.path.join(BASE_DIR, "data")
STATIC_DIR = os.path.join(BASE_DIR, "static")

os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(STATIC_DIR, exist_ok=True)

INDEX_HTML = os.path.join(STATIC_DIR, "index.html")
APP_JS = os.path.join(STATIC_DIR, "app.js")
STYLES_CSS = os.path.join(STATIC_DIR, "styles.css")
if not os.path.exists(INDEX_HTML):
    with open(INDEX_HTML, "w", encoding="utf-8") as f:
        f.write("<!doctype html><meta charset='utf-8'><title>Qenani</title><a href='/'>Rifresko</a>")
if not os.path.exists(APP_JS):
    with open(APP_JS, "w", encoding="utf-8") as f: f.write("window.location='/'")
if not os.path.exists(STYLES_CSS):
    with open(STYLES_CSS, "w", encoding="utf-8") as f: f.write("")

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    try:
        c = conn.cursor()
        c.execute('PRAGMA journal_mode=WAL;')
        c.execute('PRAGMA synchronous=FULL;')
        c.execute('PRAGMA foreign_keys=ON;')
        conn.commit()
    except Exception:
        pass
    return conn

def init_db():
    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS clients (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            nipt TEXT,
            phone TEXT,
            email TEXT,
            address TEXT,
            client_type TEXT,
            status TEXT,
            notes TEXT,
            extra_json TEXT
        );
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS partners (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            role TEXT,
            share_pct REAL,
            note TEXT,
            FOREIGN KEY(client_id) REFERENCES clients(id) ON DELETE CASCADE
        );
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS administrators (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            start_date TEXT,
            end_date TEXT,
            note TEXT,
            FOREIGN KEY(client_id) REFERENCES clients(id) ON DELETE CASCADE
        );
        """
    )
    conn.commit()

    # If empty DB, try to seed from Excel first, then CSV
    cur.execute("SELECT COUNT(*) AS c FROM clients;")
    if cur.fetchone()["c"] == 0:
        xlsx_path = os.path.join(DATA_DIR, "seed.xlsx")
        csv_path = os.path.join(DATA_DIR, "clients.csv")
        if os.path.exists(xlsx_path):
            try:
                seed_from_excel(xlsx_path)
            except Exception as e:
                print("EXCEL seed failed:", e)
        elif os.path.exists(csv_path):
            try:
                seed_from_csv(csv_path)
            except Exception as e:
                print("CSV seed failed:", e)
    conn.close()

def seed_from_csv(csv_path: str):
    conn = get_db()
    cur = conn.cursor()
    with open(csv_path, "r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            return
        cols = [c.lower().strip() for c in reader.fieldnames]
        name_keys = [k for k in cols if "emri" in k or "subjekt" in k or "emer" in k or k == "name"]
        nipt_keys = [k for k in cols if "nipt" in k]
        address_keys = [k for k in cols if "adres" in k or "address" in k]
        type_keys = [k for k in cols if "forma" in k or "lloj" in k or "type" in k]
        admin_keys = [k for k in cols if "admin" in k]
        partner_keys = [k for k in cols if "ortak" in k or "partner" in k]

        for row in reader:
            def pick(keys):
                for k in keys:
                    for actual in row.keys():
                        if actual.lower().strip() == k:
                            return (row.get(actual, "") or "").strip()
                return ""

            name = pick(name_keys) or (list(row.values())[0] if row else "")
            nipt = pick(nipt_keys)
            address = pick(address_keys)
            client_type = pick(type_keys)
            admin_str = pick(admin_keys)
            partners_str = pick(partner_keys)

            cur.execute("INSERT INTO clients (name, nipt, address, client_type, status, notes, extra_json) VALUES (?, ?, ?, ?, ?, ?, ?);",
                        (name, nipt, address, client_type, "", "", json.dumps({}, ensure_ascii=False)))
            cid = cur.lastrowid

            # parse admin
            if admin_str:
                # Example: "Name (dd/mm/yyyy–dd/mm/yyyy)"
                m = re.match(r'\s*(.+?)\s*\((\d{2}/\d{2}/\d{4})\s*[–-]\s*(\d{2}/\d{2}/\d{4})\)\s*', admin_str)
                if m:
                    cur.execute("INSERT INTO administrators (client_id,name,start_date,end_date) VALUES (?,?,?,?)",
                                (cid, m.group(1).strip(), _date_to_iso(m.group(2)), _date_to_iso(m.group(3))))
                else:
                    cur.execute("INSERT INTO administrators (client_id,name) VALUES (?,?)", (cid, admin_str))

            # parse partners like "X 50%, Y 50%"
            if partners_str:
                parts = re.split(r'\s*[,;]\s*', partners_str)
                for p in parts:
                    if not p: continue
                    pm = re.match(r'\s*(.+?)\s+(\d+[.,]?\d*)\s*%?\s*$', p)
                    if pm:
                        cur.execute("INSERT INTO partners (client_id,name,share_pct) VALUES (?,?,?)",
                                    (cid, pm.group(1).strip(), float(pm.group(2).replace(',', '.'))))
                    else:
                        cur.execute("INSERT INTO partners (client_id,name) VALUES (?,?)", (cid, p.strip()))
    conn.commit()
    conn.close()

def _date_to_iso(s: str) -> str:
    # dd/mm/yyyy -> yyyy-mm-dd
    try:
        d,m,y = s.split("/")
        return f"{y}-{m}-{d}"
    except Exception:
        return s

def seed_from_excel(xlsx_path: str):
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb.active
    # find headers
    headers = []
    for i, cell in enumerate(ws[1], start=1):
        headers.append((i, (str(cell.value).strip() if cell.value is not None else "").lower()))
    # map columns
    def find_col(keys):
        for idx, h in headers:
            for k in keys:
                if k in h:
                    return idx
        return None

    col_name = find_col(["emri subjektit","emri","subjekt","name"])
    col_nipt = find_col(["nipt","nuis"])
    col_address = find_col(["adres"])
    col_type = find_col(["forma ligjore","forma","lloji","type"])
    col_admin = find_col(["administrator"])
    col_partners = find_col(["ortak","partner"])

    conn = get_db()
    cur = conn.cursor()

    for r in ws.iter_rows(min_row=2, values_only=True):
        name = (r[col_name-1] if col_name else "") or ""
        nipt = (r[col_nipt-1] if col_nipt else "") or ""
        address = (r[col_address-1] if col_address else "") or ""
        client_type = (r[col_type-1] if col_type else "") or ""
        admin_str = (r[col_admin-1] if col_admin else "") or ""
        partners_str = (r[col_partners-1] if col_partners else "") or ""

        name = str(name).strip()
        nipt = str(nipt).strip()
        address = str(address).strip()
        client_type = str(client_type).strip()
        admin_text = str(admin_str).strip()
        partners_text = str(partners_str).strip()

        if not name and not nipt:
            continue

        cur.execute("INSERT INTO clients (name, nipt, address, client_type, status, notes, extra_json) VALUES (?, ?, ?, ?, ?, ?, ?);",
                    (name, nipt, address, client_type, "", "", json.dumps({}, ensure_ascii=False)))
        cid = cur.lastrowid

        # parse admin(s) - could contain multiple separated by ';'
        if admin_text:
            admin_items = re.split(r'\s*[,;]\s*', admin_text)
            for item in admin_items:
                if not item: continue
                m = re.match(r'\s*(.+?)\s*\((\d{2}/\d{2}/\d{4})\s*[–-]\s*(\d{2}/\d{2}/\d{4})\)\s*', item)
                if m:
                    cur.execute("INSERT INTO administrators (client_id,name,start_date,end_date) VALUES (?,?,?,?)",
                                (cid, m.group(1).strip(), _date_to_iso(m.group(2)), _date_to_iso(m.group(3))))
                else:
                    cur.execute("INSERT INTO administrators (client_id,name) VALUES (?,?)", (cid, item.strip()))

        # parse partners with percentages
        if partners_text:
            parts = re.split(r'\s*[,;]\s*', partners_text)
            for p in parts:
                if not p: continue
                pm = re.match(r'\s*(.+?)\s+(\d+[.,]?\d*)\s*%?\s*$', p)
                if pm:
                    cur.execute("INSERT INTO partners (client_id,name,share_pct) VALUES (?,?,?)",
                                (cid, pm.group(1).strip(), float(pm.group(2).replace(',', '.'))))
                else:
                    cur.execute("INSERT INTO partners (client_id,name) VALUES (?,?)", (cid, p.strip()))

    conn.commit()
    conn.close()

class ClientIn(BaseModel):
    name: str = Field(...)
    nipt: Optional[str] = None
    phone: Optional[str] = None
    email: Optional[str] = None
    address: Optional[str] = None
    client_type: Optional[str] = None
    status: Optional[str] = None
    notes: Optional[str] = None
    extra: Optional[Dict[str, Any]] = None

class ClientOut(ClientIn):
    id: int
    admin_display: Optional[str] = None
    partners_display: Optional[str] = None

class PartnerIn(BaseModel):
    name: str
    role: Optional[str] = None
    share_pct: Optional[float] = None
    note: Optional[str] = None

class PartnerOut(PartnerIn):
    id: int
    client_id: int

class AdminIn(BaseModel):
    name: str
    start_date: Optional[str] = None
    end_date: Optional[str] = None
    note: Optional[str] = None

class AdminOut(AdminIn):
    id: int
    client_id: int

def backup_db():
    try:
        os.makedirs(os.path.join(DATA_DIR, 'backups'), exist_ok=True)
        ts = time.strftime('%Y%m%d-%H%M%S')
        dst = os.path.join(DATA_DIR, 'backups', f'clients-{ts}.db')
        # Use SQLite online backup API for consistency
        src = sqlite3.connect(DB_PATH)
        dstconn = sqlite3.connect(dst)
        src.backup(dstconn)
        dstconn.close()
        src.close()
    except Exception:
        pass

app = FastAPI(title="Qenani - Databaza e Klientëve", version="1.2.3")


@app.get("/health")
def health():
    return {"status": "ok"}

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")

@app.middleware("http")
async def add_no_cache_headers(request, call_next):
    response = await call_next(request)
    # prevent stale JS/CSS caching
    response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    response.headers['Pragma'] = 'no-cache'
    response.headers['Expires'] = '0'
    return response


@app.get("/", response_class=HTMLResponse)
def root_page():
    with open(INDEX_HTML, "r", encoding="utf-8") as f:
        return f.read()

def _admin_display(conn, client_id: int) -> str:
    cur = conn.cursor()
    cur.execute("SELECT name, start_date, end_date FROM administrators WHERE client_id=? ORDER BY id DESC", (client_id,))
    items = []
    for r in cur.fetchall():
        name = r["name"]
        a = ""
        if r["start_date"] and r["end_date"]:
            a = f" ({_iso_to_ddmmyyyy(r['start_date'])}–{_iso_to_ddmmyyyy(r['end_date'])})"
        elif r["start_date"] or r["end_date"]:
            a = f" ({_iso_to_ddmmyyyy(r['start_date'] or '')}–{_iso_to_ddmmyyyy(r['end_date'] or '')})"
        items.append(f"{name}{a}")
    return "; ".join(items) if items else "—"

def _partners_display(conn, client_id: int) -> str:
    cur = conn.cursor()
    cur.execute("SELECT name, share_pct FROM partners WHERE client_id=? ORDER BY id DESC", (client_id,))
    parts = []
    for r in cur.fetchall():
        if r["share_pct"] is not None:
            parts.append(f"{r['name']} {r['share_pct']:.2f}%")
        else:
            parts.append(r["name"])
    return "; ".join(parts) if parts else "—"

def _iso_to_ddmmyyyy(s: str) -> str:
    try:
        y,m,d = s.split("-")
        return f"{d}/{m}/{y}"
    except Exception:
        return s or ""

# -------- Clients CRUD with aggregate fields --------
@app.get("/api/clients", response_model=List[ClientOut])
def list_clients(search: Optional[str] = None, limit: int = 200, offset: int = 0, include_rel: int = 1):
    conn = get_db()
    cur = conn.cursor()
    if search:
        q = f"%{search}%"
        cur.execute(
            "SELECT * FROM clients WHERE name LIKE ? OR nipt LIKE ? OR address LIKE ? ORDER BY id DESC LIMIT ? OFFSET ?;",
            (q, q, q, limit, offset)
        )
    else:
        cur.execute("SELECT * FROM clients ORDER BY id DESC LIMIT ? OFFSET ?;", (limit, offset))
    rows = cur.fetchall()
    res = []
    for r in rows:
        admin_d = _admin_display(conn, r["id"]) if include_rel else None
        partners_d = _partners_display(conn, r["id"]) if include_rel else None
        res.append(
            ClientOut(
                id=r["id"],
                name=r["name"],
                nipt=r["nipt"],
                phone=r["phone"],
                email=r["email"],
                address=r["address"],
                client_type=r["client_type"],
                status=r["status"],
                notes=r["notes"],
                extra=json.loads(r["extra_json"]) if r["extra_json"] else None,
                admin_display=admin_d,
                partners_display=partners_d
            )
        )
    conn.close()
    return res

@app.get("/api/clients/{client_id}", response_model=ClientOut)
def get_client(client_id: int):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM clients WHERE id=?", (client_id,))
    r = cur.fetchone()
    if not r:
        conn.close()
        raise HTTPException(status_code=404, detail="Klienti nuk u gjet")
    out = ClientOut(
        id=r["id"],
        name=r["name"], nipt=r["nipt"], phone=r["phone"], email=r["email"],
        address=r["address"], client_type=r["client_type"], status=r["status"], notes=r["notes"],
        extra=json.loads(r["extra_json"]) if r["extra_json"] else None,
        admin_display=_admin_display(conn, r["id"]),
        partners_display=_partners_display(conn, r["id"])
    )
    conn.close()
    return out

@app.post("/api/clients", response_model=ClientOut)
def create_client(c: ClientIn):
    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        "INSERT INTO clients (name,nipt,phone,email,address,client_type,status,notes,extra_json) VALUES (?,?,?,?,?,?,?,?,?);",
        (c.name,c.nipt,c.phone,c.email,c.address,c.client_type,c.status,c.notes,json.dumps(c.extra or {}, ensure_ascii=False))
    )
    conn.commit()
    new_id = cur.lastrowid
    conn.close()
    backup_db()
    return get_client(new_id)

@app.put("/api/clients/{client_id}", response_model=ClientOut)
def update_client(client_id: int, c: ClientIn):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT 1 FROM clients WHERE id=?", (client_id,))
    if not cur.fetchone():
        conn.close()
        raise HTTPException(status_code=404, detail="Klienti nuk u gjet")
    cur.execute(
        "UPDATE clients SET name=?,nipt=?,phone=?,email=?,address=?,client_type=?,status=?,notes=?,extra_json=? WHERE id=?;",
        (c.name,c.nipt,c.phone,c.email,c.address,c.client_type,c.status,c.notes,json.dumps(c.extra or {}, ensure_ascii=False), client_id)
    )
    conn.commit()
    conn.close()
    backup_db()
    return get_client(client_id)

@app.delete("/api/clients/{client_id}")
def delete_client(client_id: int):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM clients WHERE id=?", (client_id,))
    conn.commit()
    conn.close()
    backup_db()
    return {"ok": True}

# -------- Partners CRUD --------
@app.get("/api/clients/{client_id}/partners", response_model=List[PartnerOut])
def list_partners(client_id: int):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM partners WHERE client_id=? ORDER BY id DESC", (client_id,))
    rows = cur.fetchall()
    conn.close()
    return [PartnerOut(id=r["id"], client_id=r["client_id"], name=r["name"], role=r["role"], share_pct=r["share_pct"], note=r["note"]) for r in rows]

@app.post("/api/clients/{client_id}/partners", response_model=PartnerOut)
def add_partner(client_id: int, p: PartnerIn):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT 1 FROM clients WHERE id=?", (client_id,))
    if not cur.fetchone():
        conn.close()
        raise HTTPException(status_code=404, detail="Klienti nuk u gjet")
    cur.execute("INSERT INTO partners (client_id,name,role,share_pct,note) VALUES (?,?,?,?,?)", (client_id, p.name, p.role, p.share_pct, p.note))
    conn.commit()
    pid = cur.lastrowid
    cur.execute("SELECT * FROM partners WHERE id=?", (pid,))
    r = cur.fetchone()
    conn.close()
    backup_db()
    return PartnerOut(id=r["id"], client_id=r["client_id"], name=r["name"], role=r["role"], share_pct=r["share_pct"], note=r["note"])

@app.put("/api/clients/{client_id}/partners/{pid}", response_model=PartnerOut)
def update_partner(client_id: int, pid: int, p: PartnerIn):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("UPDATE partners SET name=?, role=?, share_pct=?, note=? WHERE id=? AND client_id=?", (p.name, p.role, p.share_pct, p.note, pid, client_id))
    conn.commit()
    cur.execute("SELECT * FROM partners WHERE id=? AND client_id=?", (pid, client_id))
    r = cur.fetchone()
    conn.close()
    if not r:
        raise HTTPException(status_code=404, detail="Ortak nuk u gjet")
    backup_db()
    return PartnerOut(id=r["id"], client_id=r["client_id"], name=r["name"], role=r["role"], share_pct=r["share_pct"], note=r["note"])

@app.delete("/api/clients/{client_id}/partners/{pid}")
def delete_partner(client_id: int, pid: int):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM partners WHERE id=? AND client_id=?", (pid, client_id))
    conn.commit()
    conn.close()
    backup_db()
    return {"ok": True}

# -------- Administrators CRUD --------
@app.get("/api/clients/{client_id}/admins", response_model=List[AdminOut])
def list_admins(client_id: int):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM administrators WHERE client_id=? ORDER BY id DESC", (client_id,))
    rows = cur.fetchall()
    conn.close()
    return [AdminOut(id=r["id"], client_id=r["client_id"], name=r["name"], start_date=r["start_date"], end_date=r["end_date"], note=r["note"]) for r in rows]

@app.post("/api/clients/{client_id}/admins", response_model=AdminOut)
def add_admin(client_id: int, a: AdminIn):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT 1 FROM clients WHERE id=?", (client_id,))
    if not cur.fetchone():
        conn.close()
        raise HTTPException(status_code=404, detail="Klienti nuk u gjet")
    cur.execute("INSERT INTO administrators (client_id,name,start_date,end_date,note) VALUES (?,?,?,?,?)", (client_id, a.name, a.start_date, a.end_date, a.note))
    conn.commit()
    aid = cur.lastrowid
    cur.execute("SELECT * FROM administrators WHERE id=?", (aid,))
    r = cur.fetchone()
    conn.close()
    backup_db()
    return AdminOut(id=r["id"], client_id=r["client_id"], name=r["name"], start_date=r["start_date"], end_date=r["end_date"], note=r["note"])

@app.put("/api/clients/{client_id}/admins/{aid}", response_model=AdminOut)
def update_admin(client_id: int, aid: int, a: AdminIn):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("UPDATE administrators SET name=?, start_date=?, end_date=?, note=? WHERE id=? AND client_id=?", (a.name, a.start_date, a.end_date, a.note, aid, client_id))
    conn.commit()
    cur.execute("SELECT * FROM administrators WHERE id=? AND client_id=?", (aid, client_id))
    r = cur.fetchone()
    conn.close()
    if not r:
        raise HTTPException(status_code=404, detail="Administrator nuk u gjet")
    backup_db()
    return AdminOut(id=r["id"], client_id=r["client_id"], name=r["name"], start_date=r["start_date"], end_date=r["end_date"], note=r["note"])

@app.delete("/api/clients/{client_id}/admins/{aid}")
def delete_admin(client_id: int, aid: int):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM administrators WHERE id=? AND client_id=?", (aid, client_id))
    conn.commit()
    conn.close()
    backup_db()
    return {"ok": True}

# -------- Import endpoints (CSV + Excel) --------
@app.post("/api/import_csv")
async def import_csv(file: UploadFile = File(...)):
    contents = await file.read()
    tmp_path = os.path.join(DATA_DIR, "uploaded.csv")
    with open(tmp_path, "wb") as f:
        f.write(contents)
    try:
        seed_from_csv(tmp_path)
        backup_db()
        return {"ok": True}
    except Exception as e:
        return {"ok": False, "error": str(e)}

@app.post("/api/import_excel")
async def import_excel(file: UploadFile = File(...)):
    contents = await file.read()
    tmp_path = os.path.join(DATA_DIR, "uploaded.xlsx")
    with open(tmp_path, "wb") as f:
        f.write(contents)
    try:
        seed_from_excel(tmp_path)
        backup_db()
        return {"ok": True}
    except Exception as e:
        return {"ok": False, "error": str(e)}


@app.get("/api/export_csv")
def export_csv():
    out_path = os.path.join(DATA_DIR, "export.csv")
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM clients ORDER BY id DESC;")
    rows = cur.fetchall()
    conn.close()
    import csv as _csv
    with open(out_path, "w", encoding="utf-8", newline="") as f:
        w = _csv.writer(f)
        w.writerow(["id","name","nipt","phone","email","address","client_type","status","notes","extra_json"])
        for r in rows:
            w.writerow([
                r["id"],
                r["name"],
                r["nipt"] or "",
                r["phone"] or "",
                r["email"] or "",
                r["address"] or "",
                r["client_type"] or "",
                r["status"] or "",
                r["notes"] or "",
                r["extra_json"] or ""
            ])
    return FileResponse(out_path, filename="clients_export.csv")


@app.on_event("startup")
def on_startup():
    init_db()

if __name__ == "__main__":
    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=False)
