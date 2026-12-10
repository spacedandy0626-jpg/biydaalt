"""SmartSchedule backend (FastAPI + SQLite).
Run:  pip install -r requirements.txt && uvicorn main:app --reload
Open: http://127.0.0.1:8000
"""
import base64, hashlib, hmac, io, json, os, random, secrets, sqlite3, time
from contextlib import contextmanager
from typing import Optional

from fastapi import Depends, FastAPI, File, Header, HTTPException, UploadFile
from fastapi.responses import FileResponse, StreamingResponse
from openpyxl import Workbook, load_workbook
from pydantic import BaseModel, Field
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.enums import TA_CENTER
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

BASE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(BASE, "smartschedule.db")
SECRET_FILE = os.path.join(BASE, ".secret")
PERIODS = 6
GROUPS = ['1-1', '1-2', '1-3', '1-4', '2-1', '2-2', '2-3', '2-4', '3-1', '3-2', '3-3', '3-4', '4-1', '4-2', '4-3', '4-4', '5-1', '5-2', '5-3']
FIELDS = ("subject", "group", "teacher", "room", "day", "period")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
HEAD = ["Хичээл", "Анги", "Багш", "Танхим", "Өдөр (1-5)", "Пар (1-6)"]

if not os.path.exists(SECRET_FILE):
    with open(SECRET_FILE, "w") as f:
        f.write(secrets.token_hex(32))
SECRET = open(SECRET_FILE).read().strip().encode()

app = FastAPI(title="SmartSchedule")


# ---------- database ----------
@contextmanager
def conn():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA foreign_keys=ON")
    try:
        yield c
        c.commit()
    finally:
        c.close()


def hpw(pw, salt=None):
    salt = salt or secrets.token_hex(8)
    return salt + "$" + hashlib.pbkdf2_hmac("sha256", pw.encode(), salt.encode(), 120_000).hex()


def vpw(pw, stored):
    return hmac.compare_digest(hpw(pw, stored.split("$")[0]), stored)


SAMPLE = [
    (1, 1, "Объект хандлагат програмчлал", "1-1", "Б.Ганбат", "Лаб-1"), (1, 2, "Өгөгдлийн сан", "1-1", "Д.Оюун", "Лаб-2"),
    (1, 3, "Физик", "1-2", "Э.Билгүүн", "201"), (2, 1, "Математик", "1-1", "Н.Саруул", "105"),
    (2, 2, "Уран зохиол", "1-2", "Ц.Номин", "204"), (2, 4, "Объект хандлагат програмчлал", "1-2", "Б.Ганбат", "Лаб-1"),
    (3, 1, "Өгөгдлийн сан", "1-2", "Д.Оюун", "Лаб-2"), (3, 2, "Физик", "1-1", "Э.Билгүүн", "201"),
    (3, 3, "Англи хэл", "1-1", "С.Тунгалаг", "110"), (4, 1, "Математик", "1-2", "Н.Саруул", "105"),
    (4, 3, "Уран зохиол", "1-1", "Ц.Номин", "204"), (4, 5, "Англи хэл", "1-2", "С.Тунгалаг", "110"),
    (5, 1, "Объект хандлагат програмчлал", "1-1", "Б.Ганбат", "Лаб-1"), (5, 2, "Өгөгдлийн сан", "1-2", "Д.Оюун", "Лаб-2"),
]


def init_db():
    with conn() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, username TEXT UNIQUE, pw TEXT, name TEXT, role TEXT);
        CREATE TABLE IF NOT EXISTS schedules(id INTEGER PRIMARY KEY, name TEXT, status TEXT DEFAULT 'draft');
        CREATE TABLE IF NOT EXISTS entries(id INTEGER PRIMARY KEY, schedule_id INTEGER REFERENCES schedules(id) ON DELETE CASCADE,
          subject TEXT, grp TEXT, teacher TEXT, room TEXT, day INTEGER, period INTEGER, is_locked INTEGER DEFAULT 0);""")
        c.execute("UPDATE entries SET grp='1-1' WHERE grp='МТ-21'")
        c.execute("UPDATE entries SET grp='1-2' WHERE grp='МТ-22'")
        if not c.execute("SELECT 1 FROM users").fetchone():
            for u, p, n, r in [("admin", "admin123", "Админ", "admin"), ("manager", "manager123", "Сургалтын алба", "manager"),
                               ("student", "student123", "Оюутан", "student")]:
                c.execute("INSERT INTO users(username,pw,name,role) VALUES(?,?,?,?)", (u, hpw(p), n, r))
            sid = c.execute("INSERT INTO schedules(name,status) VALUES('Жишээ хуваарь','published')").lastrowid
            for d, p, s, g, t, r in SAMPLE:
                c.execute("INSERT INTO entries(schedule_id,subject,grp,teacher,room,day,period) VALUES(?,?,?,?,?,?,?)", (sid, s, g, t, r, d, p))


def ensure_admin():
    """Make sure an 'admin' account exists even if the DB was created earlier/without seed data.
    ADMIN_PASSWORD env var sets the password (default admin123). RESET_ADMIN=1 forces password+role reset."""
    pw = os.environ.get("ADMIN_PASSWORD", "admin123")
    with conn() as c:
        u = c.execute("SELECT id FROM users WHERE username='admin'").fetchone()
        if not u:
            c.execute("INSERT INTO users(username,pw,name,role) VALUES('admin',?,'Админ','admin')", (hpw(pw),))
            print("[SmartSchedule] admin account created")
        elif os.environ.get("RESET_ADMIN") == "1":
            c.execute("UPDATE users SET pw=?, role='admin' WHERE username='admin'", (hpw(pw),))
            print("[SmartSchedule] admin password/role reset")


init_db()
ensure_admin()


# ---------- auth ----------
def mk_token(uid):
    p = base64.urlsafe_b64encode(json.dumps({"u": uid, "e": int(time.time()) + 7 * 86400}).encode()).decode()
    return p + "." + hmac.new(SECRET, p.encode(), "sha256").hexdigest()


def auth(authorization: Optional[str] = Header(None)):
    try:
        scheme, token = (authorization or "").split(" ", 1)
        if scheme.lower() != "bearer":
            raise ValueError
        p, sig = token.strip().split(".", 1)
        expected = hmac.new(SECRET, p.encode(), "sha256").hexdigest()
        if not hmac.compare_digest(sig, expected):
            raise ValueError
        data = json.loads(base64.urlsafe_b64decode(p + "=" * (-len(p) % 4)))
        if int(data["e"]) < int(time.time()):
            raise ValueError
        with conn() as c:
            u = c.execute("SELECT * FROM users WHERE id=?", (int(data["u"]),)).fetchone()
        if not u:
            raise ValueError
        return dict(u)
    except Exception:
        raise HTTPException(401, "Нэвтрэх шаардлагатай")



def manager(u=Depends(auth)):
    if u["role"] not in ("manager", "admin"):
        raise HTTPException(403, "Энэ үйлдлийг зөвхөн менежер хийж чадна")
    return u


class Login(BaseModel):
    username: str
    password: str


@app.post("/api/auth/login")
def login(b: Login):
    name = b.username.strip()
    if not name or not b.password:
        raise HTTPException(422, "Нэвтрэх нэр болон нууц үгээ оруулна уу")
    with conn() as c:
        u = c.execute("SELECT * FROM users WHERE username=?", (name,)).fetchone()
    if not u or not vpw(b.password, u["pw"]):
        raise HTTPException(401, "Нэвтрэх нэр эсвэл нууц үг буруу байна")
    return {"token": mk_token(u["id"])}


@app.get("/api/auth/me")
def me(u=Depends(auth)):
    return {"name": u["name"], "role": u["role"]}


@app.get("/api/time-slots")
def time_slots(u=Depends(auth)):
    return [{"id": (d - 1) * PERIODS + p, "day": d, "period": p} for d in range(1, 6) for p in range(1, PERIODS + 1)]


# ---------- helpers ----------
def slot(sid):
    if not isinstance(sid, int) or not 1 <= sid <= 5 * PERIODS:
        raise HTTPException(422, "Цагийн сонголт буруу байна")
    return (sid - 1) // PERIODS + 1, (sid - 1) % PERIODS + 1


def ent(r):
    return {"id": r["id"], "subject": r["subject"], "group": r["grp"], "teacher": r["teacher"], "room": r["room"],
            "room_id": r["room"], "day": r["day"], "period": r["period"], "is_locked": bool(r["is_locked"]), "violations": []}


def find_conflicts(es):
    out = []
    for kind, lab, code in (("teacher", "Багш", "TEACHER_CLASH"), ("room", "Танхим", "ROOM_CLASH"), ("group", "Анги", "GROUP_CLASH")):
        m = {}
        for e in es:
            m.setdefault((e[kind], e["day"], e["period"]), []).append(e)
        for (v, d, p), l in m.items():
            if len(l) > 1:
                msg = f"{lab} {v}: {d}-р өдөр {p}-р парт давхцаж байна"
                out.append({"code": code, "message": msg})
                for e in l:
                    e["violations"].append(code)
    return out


def calc_stats(es, conf):
    windows = 0
    by = {}
    for e in es:
        by.setdefault(("g", e["group"], e["day"]), []).append(e["period"])
    for k, ps in by.items():
        windows += max(ps) - min(ps) + 1 - len(set(ps))
    td, load = {}, {}
    for e in es:
        td[(e["teacher"], e["day"])] = td.get((e["teacher"], e["day"]), 0) + 1
        load[e["teacher"]] = load.get(e["teacher"], 0) + 1
    fatigue = sum(max(0, n - 4) for n in td.values())
    imb = max(load.values()) - min(load.values()) if len(load) > 1 else 0
    return {"conflict_count": len(conf), "window_periods": windows, "fatigue_score": fatigue, "preference_misses": 0,
            "load_imbalance": imb, "total_score": len(conf) * 100 + windows * 3 + fatigue * 2 + imb}


def full(c, sid, user=None):
    s = c.execute("SELECT * FROM schedules WHERE id=?", (sid,)).fetchone()
    if not s or (user and user["role"] not in ("manager", "admin") and s["status"] != "published"):
        raise HTTPException(404, "Хуваарь олдсонгүй")
    es = [ent(r) for r in c.execute("SELECT * FROM entries WHERE schedule_id=? ORDER BY day,period", (sid,))]
    conf = find_conflicts(es)
    return {"schedule": dict(s), "entries": es, "stats": calc_stats(es, conf), "conflicts": conf}


class EntryIn(BaseModel):
    subject: Optional[str] = None
    group: Optional[str] = None
    teacher: Optional[str] = None
    room: Optional[str] = None
    day: Optional[int] = None
    period: Optional[int] = None
    time_slot_id: Optional[int] = None
    room_id: Optional[str] = None  # accepted for compatibility, ignored


def merged(o, base=None):
    v, data = dict(base or {}), o.model_dump(exclude_none=True)
    if "time_slot_id" in data:
        v["day"], v["period"] = slot(data["time_slot_id"])
    for k in FIELDS:
        if k in data and not (k in ("day", "period") and "time_slot_id" in data):
            v[k] = data[k].strip() if isinstance(data[k], str) else data[k]
    for k in FIELDS:
        if v.get(k) in (None, ""):
            raise HTTPException(422, f"'{k}' талбар хоосон байна")
    if v["group"] not in GROUPS:
        raise HTTPException(422, "Анги нь зөвхөн өгөгдсөн 19 ангиас сонгогдоно")
    if not (1 <= v["day"] <= 5 and 1 <= v["period"] <= PERIODS):
        raise HTTPException(422, "Өдөр эсвэл пар буруу байна")
    return v


def clashes(c, sid, v, exclude=None):
    out = []
    for r in c.execute("SELECT * FROM entries WHERE schedule_id=? AND day=? AND period=? AND id IS NOT ?", (sid, v["day"], v["period"], exclude)):
        for key, col, code, lab in (("teacher", "teacher", "TEACHER_CLASH", "Багш"), ("room", "room", "ROOM_CLASH", "Танхим"), ("group", "grp", "GROUP_CLASH", "Анги")):
            if r[col] == v[key]:
                out.append({"code": code, "message": f"{lab} {v[key]} энэ цагт «{r['subject']}» хичээлтэй"})
    return out


def entry_row(c, sid, eid):
    r = c.execute("SELECT * FROM entries WHERE id=? AND schedule_id=?", (eid, sid)).fetchone()
    if not r:
        raise HTTPException(404, "Хичээл олдсонгүй")
    return r


def reject(vio):
    raise HTTPException(409, {"message": "Давхцал үүснэ:\n" + "\n".join(x["message"] for x in vio), "violations": vio})


# ---------- schedules ----------
@app.get("/api/schedules")
def list_schedules(u=Depends(auth)):
    with conn() as c:
        q = "SELECT * FROM schedules" + ("" if u["role"] in ("manager", "admin") else " WHERE status='published'")
        return [dict(r) for r in c.execute(q + " ORDER BY id DESC")]


@app.get("/api/schedules/{sid}")
def get_schedule(sid: int, u=Depends(auth)):
    with conn() as c:
        return full(c, sid, u)


@app.delete("/api/schedules/{sid}")
def delete_schedule(sid: int, u=Depends(manager)):
    with conn() as c:
        full(c, sid)
        c.execute("DELETE FROM schedules WHERE id=?", (sid,))
    return {"ok": True}


@app.post("/api/schedules/{sid}/publish")
def publish(sid: int, u=Depends(manager)):
    with conn() as c:
        full(c, sid)
        c.execute("UPDATE schedules SET status='published' WHERE id=?", (sid,))
    return {"ok": True}


class Gen(BaseModel):
    name: str = "Шинэ хуваарь"
    time_limit: int = 20
    keep_locked_from: Optional[int] = None


@app.post("/api/schedules/generate")
def generate(b: Gen, u=Depends(manager)):
    """Heuristic generator: keeps locked classes, randomly re-places the rest and keeps the best attempt."""
    t0 = time.time()
    with conn() as c:
        src = b.keep_locked_from or (c.execute("SELECT MAX(id) m FROM schedules").fetchone()["m"])
        if not src:
            raise HTTPException(422, "Эх хуваарь байхгүй байна")
        rows = [dict(ent(r)) for r in c.execute("SELECT * FROM entries WHERE schedule_id=?", (src,))]
        fixed = [e for e in rows if e["is_locked"]]
        free = [e for e in rows if not e["is_locked"]]
        slots = [(d, p) for d in range(1, 6) for p in range(1, PERIODS + 1)]
        best, best_score = None, 10 ** 9
        deadline = t0 + min(max(int(b.time_limit), 1), 8)
        attempts = 0
        while time.time() < deadline or best is None:
            attempts += 1
            pending = list(free)
            random.shuffle(pending)
            placed = [dict(e) for e in fixed]
            valid = True
            for e in pending:
                candidates = slots[:]
                random.shuffle(candidates)
                ok = next(((d, p) for d, p in candidates
                           if not any(x["day"] == d and x["period"] == p and
                                      (x["teacher"] == e["teacher"] or
                                       x["room"] == e["room"] or
                                       x["group"] == e["group"]) for x in placed)), None)
                if ok is None:
                    valid = False
                    break
                placed.append({**e, "day": ok[0], "period": ok[1], "violations": []})
            if valid:
                sc = calc_stats(placed, find_conflicts(placed))["total_score"]
                if sc < best_score:
                    best, best_score = placed, sc
                if best_score == 0 and time.time() - t0 > 0.5:
                    break
            if attempts >= 5000:
                break
        if best is None:
            raise HTTPException(422, "Зөрчилгүй хуваарь үүсгэх боломжгүй байна. Хичээлийн тоо, багш, анги, танхимын мэдээллээ шалгана уу.")
        sid = c.execute("INSERT INTO schedules(name,status) VALUES(?,'draft')", (b.name.strip() or "Шинэ хуваарь",)).lastrowid
        for e in best:
            c.execute("INSERT INTO entries(schedule_id,subject,grp,teacher,room,day,period,is_locked) VALUES(?,?,?,?,?,?,?,?)",
                      (sid, e["subject"], e["group"], e["teacher"], e["room"], e["day"], e["period"], int(e["is_locked"])))
        s = dict(c.execute("SELECT * FROM schedules WHERE id=?", (sid,)).fetchone())
    return {"schedule": s, "solver": {"status": "HEURISTIC", "seconds": round(time.time() - t0, 2)}}


# ---------- entries ----------
@app.post("/api/schedules/{sid}/entries")
def add_entry(sid: int, o: EntryIn, u=Depends(manager)):
    with conn() as c:
        full(c, sid)
        v = merged(o)
        if (vio := clashes(c, sid, v)):
            reject(vio)
        c.execute("INSERT INTO entries(schedule_id,subject,grp,teacher,room,day,period) VALUES(?,?,?,?,?,?,?)",
                  (sid, v["subject"], v["group"], v["teacher"], v["room"], v["day"], v["period"]))
        return full(c, sid)


@app.put("/api/schedules/{sid}/entries/{eid}")
def edit_entry(sid: int, eid: int, o: EntryIn, u=Depends(manager)):
    with conn() as c:
        r = entry_row(c, sid, eid)
        if r["is_locked"]:
            raise HTTPException(409, "Түгжсэн хичээлийг өөрчлөх боломжгүй")
        v = merged(o, ent(r) | {"group": r["grp"]})
        if (vio := clashes(c, sid, v, eid)):
            reject(vio)
        c.execute("UPDATE entries SET subject=?,grp=?,teacher=?,room=?,day=?,period=? WHERE id=?",
                  (v["subject"], v["group"], v["teacher"], v["room"], v["day"], v["period"], eid))
        return full(c, sid)


@app.post("/api/schedules/{sid}/entries/{eid}/check")
def check_entry(sid: int, eid: int, o: EntryIn, u=Depends(manager)):
    with conn() as c:
        r = entry_row(c, sid, eid)
        vio = clashes(c, sid, merged(o, ent(r)), eid)
    return {"ok": not vio, "violations": vio}


class Lock(BaseModel):
    locked: bool


@app.put("/api/schedules/{sid}/entries/{eid}/lock")
def lock_entry(sid: int, eid: int, b: Lock, u=Depends(manager)):
    with conn() as c:
        entry_row(c, sid, eid)
        c.execute("UPDATE entries SET is_locked=? WHERE id=?", (int(b.locked), eid))
    return {"ok": True}


@app.delete("/api/schedules/{sid}/entries/{eid}")
def delete_entry(sid: int, eid: int, u=Depends(manager)):
    with conn() as c:
        if entry_row(c, sid, eid)["is_locked"]:
            raise HTTPException(409, "Түгжсэн хичээлийг устгах боломжгүй")
        c.execute("DELETE FROM entries WHERE id=?", (eid,))
        return full(c, sid)


# ---------- excel ----------
def pdf_response(rows, name):
    font_path = os.path.join(BASE, "DejaVuSans.ttf")
    if os.path.exists(font_path):
        try:
            pdfmetrics.registerFont(TTFont("DejaVu", font_path))
            font_name = "DejaVu"
        except Exception:
            font_name = "Helvetica"
    else:
        font_name = "Helvetica"
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=24, leftMargin=24, topMargin=24, bottomMargin=24)
    styles = getSampleStyleSheet()
    story = [Paragraph("SmartSchedule - Хичээлийн хуваарь", styles["Title"]), Spacer(1, 12)]
    data = [HEAD] + [[str(v) for v in row] for row in rows]
    table = Table(data, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#344d3c")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#d8ddd5")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f3f6f0")]),
        ("ALIGN", (4, 1), (-1, -1), "CENTER"),
        ("FONTNAME", (0, 0), (-1, -1), font_name),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.append(table)
    doc.build(story)
    buf.seek(0)
    return StreamingResponse(buf, media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{name}"'})


def xlsx_response(rows, name):
    wb = Workbook()
    ws = wb.active
    ws.append(HEAD)
    for r in rows:
        ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(buf, media_type=XLSX, headers={"Content-Disposition": f'attachment; filename="{name}"'})


@app.get("/api/schedules/{sid}/export")
def export(sid: int, format: str = "xlsx", u=Depends(auth)):
    if format not in ("xlsx", "pdf"):
        raise HTTPException(422, "Экспортын формат буруу байна")
    with conn() as c:
        es = full(c, sid, u)["entries"]
    rows = [[e["subject"], e["group"], e["teacher"], e["room"], e["day"], e["period"]] for e in es]
    if format == "pdf":
        return pdf_response(rows, f"schedule_{sid}.pdf")
    return xlsx_response(rows, f"schedule_{sid}.xlsx")


@app.get("/api/import/template")
def import_template(u=Depends(manager)):
    return xlsx_response([["Математик", "1-1", "Н.Саруул", "105", 1, 1]], "import_template.xlsx")


@app.post("/api/import/excel")
async def import_excel(file: UploadFile = File(...), u=Depends(manager)):
    try:
        rows = list(load_workbook(io.BytesIO(await file.read()), read_only=True).active.iter_rows(min_row=2, values_only=True))
    except Exception:
        raise HTTPException(422, "Excel файлыг уншиж чадсангүй")
    good, errors = [], []
    for i, r in enumerate(rows, start=2):
        if not r or all(x in (None, "") for x in r):
            continue
        try:
            s, g, t, rm, d, p = r[:6]
            v = {"subject": str(s).strip(), "group": str(g).strip(), "teacher": str(t).strip(), "room": str(rm).strip(), "day": int(d), "period": int(p)}
            if not all(v[k] and v[k] != "None" for k in ("subject", "group", "teacher", "room")) or not (1 <= v["day"] <= 5 and 1 <= v["period"] <= PERIODS):
                raise ValueError
            if v["group"] not in GROUPS:
                raise ValueError
            good.append(v)
        except Exception:
            errors.append(f"{i}-р мөр буруу байна")
    if not good:
        raise HTTPException(422, {"errors": errors or ["Мөр олдсонгүй"]})
    with conn() as c:
        sid = c.execute("INSERT INTO schedules(name,status) VALUES(?,'draft')", ("Импорт " + time.strftime("%Y-%m-%d %H:%M"),)).lastrowid
        for v in good:
            c.execute("INSERT INTO entries(schedule_id,subject,grp,teacher,room,day,period) VALUES(?,?,?,?,?,?,?)",
                      (sid, v["subject"], v["group"], v["teacher"], v["room"], v["day"], v["period"]))
    return {"imported": {"schedule_id": sid, "rows": len(good), "skipped": len(errors)}}


@app.get("/")
def index():
    return FileResponse(os.path.join(BASE, "index.html"))
