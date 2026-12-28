# -*- coding: utf-8 -*-
"""
कुंभ पंजीकरण फॉर्म - 2027 — स्टैंडअलोन Flask ऐप
==============================================
पूर्णतः स्वतंत्र प्रोजेक्ट — अपनी साइट, अपना डेटाबेस, अपना एडमिन।

- /                    → मुखपृष्ठ (फॉर्म कार्ड + आचार्य-डाउनलोड पट्टी)
- /f/kumbh             → सार्वजनिक पंजीकरण फॉर्म (कोई ईमेल/लॉगिन नहीं)
- /submit/kumbh        → उत्तर सहेजना (POST)
- /dhanyavaad/kumbh    → धन्यवाद पृष्ठ
- /kumbh/download      → आचार्य-वार सूची (PDF) का सार्वजनिक पेज
- /kumbh/pdf           → चुने आचार्य के पंजीकरणों की PDF
- /admin               → एडमिन डैशबोर्ड (संभाग-ट्रैकर + तालिका + Excel)
- /admin/export        → Excel — संभाग-वार शीटें + सारांश (60,000+ पंक्तियों तक)
- /admin/delete/<id>   → एक पंक्ति हटाओ (POST)
- /admin/clear         → सारा डेटा साफ़ (POST)
- /admin/api/data      → 10 सेकंड ऑटो-रिफ्रेश JSON
"""
import io
import os
import re
import json
import time
import hashlib
import sqlite3
import hmac
import secrets
from datetime import datetime, date, timedelta

from flask import (
    Flask, request, render_template, redirect, url_for,
    session, jsonify, send_file, flash, abort
)
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# PDF निर्यात (fpdf2 + uharfbuzz requirements.txt में हैं)
try:
    from fpdf import FPDF
    from fpdf.fonts import FontFace
except ImportError:
    FPDF = None

from survey_config import (
    SURVEYS, MONTHS, CURRENT_MONTH, ADMIN_PASSWORD, SITE_TITLE,
    ORG_NAME, ORG_TAGLINE, ORG_SUB, KUMBH_MAPPING, KUMBH_PAD,
    KUMBH_MASK_MOBILE
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "data", "responses.db")
FONTS_DIR = os.path.join(BASE_DIR, "static", "fonts")
LOGO_EXISTS = os.path.exists(os.path.join(BASE_DIR, "static", "logo.png"))
DEFAULT_SURVEY = "kumbh"

app = Flask(__name__)


def _load_secret_key():
    env = os.environ.get("SECRET_KEY")
    if env:
        return env
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    path = os.path.join(os.path.dirname(DB_PATH), "secret_key.txt")
    try:
        with open(path) as fh:
            k = fh.read().strip()
            if k:
                return k
    except FileNotFoundError:
        pass
    k = secrets.token_hex(32)
    with open(path, "w") as fh:
        fh.write(k)
    return k


app.secret_key = _load_secret_key()


# ---------------------------------------------------------------- सर्वे सहायक
def get_survey(key):
    cfg = SURVEYS.get(key)
    if not cfg:
        abort(404)
    return cfg


def flat_fields(cfg):
    """सर्वे के सभी फ़ील्ड सपाट सूची में"""
    out = []
    for sec in cfg.get("sections", []):
        for item in sec.get("items", []):
            for f in item.get("fields", []):
                out.append({
                    "id": f["id"],
                    "label": f.get("label", ""),
                    "short": f.get("short", ""),
                    "type": f.get("type", "text"),
                    "grp": item.get("grp", ""),
                    "item_label": item.get("label", ""),
                    "required": bool(f.get("required", True)),
                    "full": bool(f.get("full", False)),
                    "options": f.get("options") or [],
                    "show_if": f.get("show_if"),
                    "show_if_value": f.get("show_if_value"),
                })
    return out


FLATS = {k: flat_fields(v) for k, v in SURVEYS.items()}


def col_header(f):
    return f"{f['grp']} — {f['label']}" if f["grp"] else f["label"]


def org_ctx():
    return {"org_name": ORG_NAME, "org_tagline": ORG_TAGLINE,
            "org_sub": ORG_SUB, "logo": LOGO_EXISTS, "site": SITE_TITLE}


# ---------------------------------------------------------------- डेटाबेस
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()


def get_db():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def _pg():
    import psycopg2
    return psycopg2.connect(DATABASE_URL, sslmode="require")


def db_init():
    create_sqlite = """
        CREATE TABLE IF NOT EXISTS responses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT NOT NULL,
            survey TEXT NOT NULL DEFAULT 'kumbh',
            report_month TEXT,
            data TEXT NOT NULL
        )"""
    create_pg = create_sqlite.replace(
        "INTEGER PRIMARY KEY AUTOINCREMENT", "SERIAL PRIMARY KEY")

    if DATABASE_URL:
        conn = _pg()
        try:
            with conn:
                with conn.cursor() as c:
                    c.execute(create_pg)
        finally:
            conn.close()
    else:
        with get_db() as db:
            db.execute(create_sqlite)


def db_insert(created_at, survey, report_month, data_json):
    if DATABASE_URL:
        conn = _pg()
        try:
            with conn:
                with conn.cursor() as c:
                    c.execute(
                        "INSERT INTO responses (created_at, survey, report_month, data) VALUES (%s, %s, %s, %s)",
                        (created_at, survey, report_month, data_json))
        finally:
            conn.close()
    else:
        with get_db() as db:
            db.execute(
                "INSERT INTO responses (created_at, survey, report_month, data) VALUES (?, ?, ?, ?)",
                (created_at, survey, report_month, data_json))


def db_rows(survey=None, month=None):
    """फ़िल्टर किए उत्तर — नए पहले"""
    sql = "SELECT id, created_at, survey, report_month, data FROM responses"
    cond, args = [], []
    if survey:
        cond.append("survey = %s" if DATABASE_URL else "survey = ?")
        args.append(survey)
    if month and month != "all":
        cond.append("report_month = %s" if DATABASE_URL else "report_month = ?")
        args.append(month)
    if cond:
        sql += " WHERE " + " AND ".join(cond)
    sql += " ORDER BY id DESC"

    if DATABASE_URL:
        conn = _pg()
        try:
            with conn.cursor() as c:
                c.execute(sql, args)
                cols = [d[0] for d in c.description]
                return [dict(zip(cols, row)) for row in c.fetchall()]
        finally:
            conn.close()
    else:
        with get_db() as db:
            return [dict(r) for r in db.execute(sql, args).fetchall()]


def db_clear(survey):
    if DATABASE_URL:
        conn = _pg()
        try:
            with conn:
                with conn.cursor() as c:
                    c.execute("DELETE FROM responses WHERE survey = %s", (survey,))
        finally:
            conn.close()
    else:
        with get_db() as db:
            db.execute("DELETE FROM responses WHERE survey = ?", (survey,))


def db_delete(rid):
    """एक ही उत्तर (पंक्ति) हटाओ — डुप्लीकेट/गलत एंट्री के लिए"""
    if DATABASE_URL:
        conn = _pg()
        try:
            with conn:
                with conn.cursor() as c:
                    c.execute("DELETE FROM responses WHERE id = %s", (rid,))
        finally:
            conn.close()
    else:
        with get_db() as db:
            db.execute("DELETE FROM responses WHERE id = ?", (rid,))


db_init()


def parse_data(row):
    return json.loads(row["data"])


# ---------------------------------------------------------------- सार्वजनिक पेज
@app.route("/")
def index():
    return render_template("landing.html", surveys=SURVEYS, **org_ctx())


@app.route("/f/<survey>")
def form_page(survey):
    cfg = get_survey(survey)
    others = [(k, v["title"]) for k, v in SURVEYS.items() if k != survey]
    extra = {}
    if survey == "kumbh":
        extra = {"mapping_json": json.dumps(KUMBH_MAPPING, ensure_ascii=False),
                 "pad_options": KUMBH_PAD}
    return render_template(
        cfg.get("custom_template", "form.html"),
        survey_key=survey, cfg=cfg, title=cfg["title"], desc=cfg["desc"],
        instruction=cfg["instruction"], sections=cfg["sections"],
        month_field=False, months=MONTHS, current_month=CURRENT_MONTH,
        prov_dropdown=False, provinces=[],
        others=others, **extra, **org_ctx(),
    )


@app.route("/submit/<survey>", methods=["POST"])
def submit(survey):
    cfg = get_survey(survey)
    if request.form.get("website"):           # हनीपॉट — स्पैम बॉट
        return redirect(url_for("thank_you", survey=survey))

    flat = FLATS[survey]
    payload = {f["id"]: (request.form.get(f["id"]) or "").strip() for f in flat}

    ok = True
    for f in flat:
        if not f["required"] or payload[f["id"]]:
            continue
        if f.get("show_if") and payload.get(f["show_if"]) != f.get("show_if_value"):
            continue
        ok = False

    if not ok:
        flash("कृपया सभी ज़रूरी (*) खाने भरें।", "error")
        return redirect(url_for("form_page", survey=survey))

    # ---------- कुंभ पंजीकरण की विशेष जाँच ----------
    if survey == "kumbh":
        # मैपिंग-जाँच केवल दिल्ली प्रांत के लिए — "अन्य" प्रांत में
        # संभाग/जिला/आचार्य मुक्त-पाठ होते हैं (required-जाँच ऊपर हो चुकी)
        if payload.get("prant") == "दिल्ली":
            sb, jl, ac = payload.get("sambhag", ""), payload.get("jila", ""), payload.get("acharya", "")
            if sb not in KUMBH_MAPPING \
                    or jl not in KUMBH_MAPPING.get(sb, {}) \
                    or ac not in KUMBH_MAPPING.get(sb, {}).get(jl, []):
                flash("कृपया संभाग, जिला एवं आचार्य सूची से ही चुनें।", "error")
                return redirect(url_for("form_page", survey=survey))
        if payload.get("pad") not in KUMBH_PAD:
            flash("कृपया पद सूची से चुनें।", "error")
            return redirect(url_for("form_page", survey=survey))
        digits = "".join(ch for ch in payload.get("mobile", "") if ch.isdigit())
        if len(digits) != 10:
            flash("मोबाइल नंबर ठीक 10 अंकों का लिखें।", "error")
            return redirect(url_for("form_page", survey=survey))
        payload["mobile"] = digits

    db_insert(datetime.now().isoformat(timespec="seconds"),
              survey, None, json.dumps(payload, ensure_ascii=False))
    return redirect(url_for("thank_you", survey=survey))


@app.route("/dhanyavaad/<survey>")
def thank_you(survey):
    cfg = get_survey(survey)
    return render_template("thank_you.html", msg=cfg["thank_you"],
                           survey_key=survey, **org_ctx())


# ---------------------------------------------------------------- एडमिन प्रमाणीकरण
def make_admin_key(hours=24):
    ts = int(time.time()) + hours * 3600
    body = f"admin:{ts}".encode()
    sig = hmac.new(app.secret_key.encode(), body, hashlib.sha256).hexdigest()[:32]
    return body.decode() + "." + sig


def check_admin_key(key):
    if not key or "." not in key:
        return False
    body, sig = key.rsplit(".", 1)
    expected = hmac.new(app.secret_key.encode(), body.encode(), hashlib.sha256).hexdigest()[:32]
    if not hmac.compare_digest(sig, expected):
        return False
    try:
        parts = body.split(":")
        if parts[0] != "admin":
            return False
        if int(parts[1]) < time.time():
            return False
    except Exception:
        return False
    return True


def is_admin():
    if session.get("admin"):
        return True
    k = request.args.get("key") or request.headers.get("X-Admin-Key")
    return bool(k) and check_admin_key(k)


@app.route("/admin/login", methods=["POST"])
def admin_login():
    pw = request.form.get("password", "")
    expected = os.environ.get("ADMIN_PASSWORD", ADMIN_PASSWORD)
    if hmac.compare_digest(pw, expected):
        session["admin"] = True
        return redirect(url_for("admin", key=make_admin_key()))
    flash("गलत पासवर्ड!", "error")
    return redirect(url_for("admin"))


@app.route("/admin/logout", methods=["POST"])
def admin_logout():
    session.pop("admin", None)
    return redirect(url_for("admin"))


@app.route("/admin/clear", methods=["POST"])
def admin_clear():
    if not is_admin():
        abort(403)
    survey = request.form.get("survey", DEFAULT_SURVEY)
    get_survey(survey)
    db_clear(survey)
    return redirect(url_for("admin", survey=survey,
                            key=request.form.get("key") or None))


@app.route("/admin/delete/<int:rid>", methods=["POST"])
def admin_delete(rid):
    """एक पंक्ति हटाओ (डुप्लीकेट/गलत सबमिट) — डैशबोर्ड तालिका के 🗑 बटन से"""
    if not is_admin():
        abort(403)
    db_delete(rid)
    return ("", 204)


# ---------------------------------------------------------------- एडमिन डैशबोर्ड
@app.route("/admin")
def admin():
    key = request.args.get("key")
    if key and check_admin_key(key):
        session["admin"] = True
    elif not session.get("admin"):
        return render_template("admin_login.html", **org_ctx())

    survey = DEFAULT_SURVEY
    cfg = SURVEYS[survey]
    month = "all"

    def q(extra):
        return {**extra, "key": key} if key else extra

    return render_template(
        "admin.html",
        survey_key=survey, cfg=cfg, month=month, months=MONTHS,
        surveys=SURVEYS, url_key=key or "",
        export_url=url_for("admin_export", **q({"survey": survey, "month": month})),
        pdf_url=url_for("kumbh_download"),
        data_url=url_for("admin_api_data", **q({"survey": survey, "month": month})),
        title=cfg["title"], **org_ctx(),
    )


def to_num(v):
    v = (v or "").strip()
    if not v:
        return None
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def build_summary(survey, cfg, month):
    rows = db_rows(survey=survey, month=month)
    flat = FLATS[survey]

    total = len(rows)
    today_str = date.today().isoformat()
    week_start = (date.today() - timedelta(days=6)).isoformat()
    today_count = sum(1 for r in rows if r["created_at"][:10] == today_str)
    week_count = sum(1 for r in rows if r["created_at"][:10] >= week_start)
    last_time = rows[0]["created_at"] if rows else None

    series = {}
    for i in range(13, -1, -1):
        series[(date.today() - timedelta(days=i)).strftime("%d/%m")] = 0
    for r in rows:
        key = r["created_at"][8:10] + "/" + r["created_at"][5:7]
        if key in series:
            series[key] += 1

    # ---------- उत्तर-सूची ट्रैकर (संभाग-वार) ----------
    track_field = cfg.get("tracker_field", "sambhag")
    expected = cfg.get("tracker_expected") or []

    def _norm(s):
        return (s or "").replace(" ", "").replace("　", "").lower()

    filled, counts = {}, {}
    for r in rows:
        d = parse_data(r)
        val = (d.get(track_field) or "").strip()
        if not val:
            continue
        k = _norm(val)
        counts[k] = counts.get(k, 0) + 1
        if k in filled:
            continue
        filled[k] = {"name": val, "at": r["created_at"], "head": ""}

    tracker = {"expected": expected, "status": [], "extra": []}
    for name in expected:
        st = filled.pop(_norm(name), None)
        tracker["status"].append({
            "name": name, "filled": bool(st),
            "at": st["at"] if st else None, "head": None,
            "count": counts.get(_norm(name), 0)})
    tracker["extra"] = [{**filled[k], "count": counts.get(k, 0)} for k in filled]
    tracker["filled"] = sum(1 for s in tracker["status"] if s["filled"])
    tracker["total"] = len(tracker["status"])
    tracker["pending"] = [s["name"] for s in tracker["status"] if not s["filled"]]

    row_limit = cfg.get("dashboard_row_limit")
    shown_rows = rows[:row_limit] if row_limit else rows

    return {
        "total": total, "today": today_count, "week": week_count,
        "last_time": last_time,
        "tracker_label": cfg.get("tracker_label", "संभाग से पंजीकरण आए"),
        "rows_capped": bool(row_limit and total > row_limit),
        "row_limit": row_limit,
        "show_month_col": False,
        "series": [{"label": k, "value": v} for k, v in series.items()],
        "fields": [
            {"id": f["id"], "label": f["label"], "short": f.get("short", ""),
             "type": f["type"], "grp": f["grp"], "item_label": f["item_label"],
             "header": col_header(f),
             "show_if": f.get("show_if"), "show_if_value": f.get("show_if_value")}
            for f in flat
        ],
        "field_sums": {},
        "tracker": tracker,
        "rows": [
            {"id": r["id"], "created_at": r["created_at"],
             "report_month": r.get("report_month"), "data": parse_data(r)}
            for r in shown_rows
        ],
        "sections": [
            {"title": sec["title"],
             "items": [{"grp": it.get("grp", ""), "label": it.get("label", "")}
                       for it in sec.get("items", [])]}
            for sec in cfg.get("sections", [])
        ],
    }


@app.route("/admin/api/data")
def admin_api_data():
    if not is_admin():
        return jsonify({"error": "unauthorized"}), 401
    cfg = SURVEYS[DEFAULT_SURVEY]
    return jsonify(build_summary(DEFAULT_SURVEY, cfg, "all"))


# ---------------------------------------------------------------- Excel (संभाग-वार)
def _sheet_title(name, used):
    """Excel शीट-नाम सुरक्षित: 31 अक्षर तक, \\ / * ? : [ ] नहीं, न दोहराव"""
    t = re.sub(r"[\\/*?:\[\]]", " ", str(name)).strip()[:31] or "शीट"
    base, n = t, 2
    while t in used:
        t = (base[:28] + f"_{n}")
        n += 1
    used.add(t)
    return t


def build_kumbh_workbook():
    """शीट 1: सभी पंजीकरण · फिर हर संभाग की अपनी शीट · अंत में सारांश।
    write-only मोड — 60,000+ पंक्तियों तक हल्की।"""
    flat = FLATS["kumbh"]
    headers = ["क्रमांक", "जमा करने का समय (IST)"] + [col_header(f) for f in flat]
    head_font = Font(bold=True, color="FFFFFF", size=11)
    head_fill = PatternFill("solid", fgColor="C2410C")   # कुंभ-थीम नारंगी

    def sort_key(r):
        d = r["data"]
        return (d.get("sambhag", ""), d.get("jila", ""),
                d.get("acharya", ""), d.get("name", ""))

    rows = [{"id": r["id"], "created_at": r["created_at"],
             "data": parse_data(r)} for r in db_rows(survey="kumbh")]
    rows.sort(key=sort_key)

    wb = Workbook(write_only=True)
    used = set()

    def make_sheet(title, subset):
        ws = wb.create_sheet(_sheet_title(title, used))
        hcells = []
        for h in headers:
            c = WriteOnlyCell(ws, value=h)
            c.font = head_font
            c.fill = head_fill
            hcells.append(c)
        ws.append(hcells)
        for i, r in enumerate(subset, start=1):
            d = r["data"]
            ws.append([i, r["created_at"].replace("T", "  ")] +
                      [(d.get(f["id"], "") or "—").strip() or "—" for f in flat])
        for idx, w in enumerate([8, 21] + [min(30, 10 + len(f["label"]))
                                           for f in flat], start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(len(subset) + 1, 2)}"

    make_sheet("सभी पंजीकरण", rows)

    grouped = {}
    for r in rows:
        grouped.setdefault((r["data"].get("sambhag") or "").strip() or "अन्य", []).append(r)
    ordered = [s for s in KUMBH_MAPPING.keys() if s in grouped]
    ordered += [s for s in grouped if s not in KUMBH_MAPPING]
    for sb in ordered:
        make_sheet(sb, grouped[sb])

    # सारांश: संभाग → जिला → आचार्य → गिनती
    ws = wb.create_sheet(_sheet_title("सारांश", used))
    agg = {}
    for r in rows:
        d = r["data"]
        key = ((d.get("sambhag") or "—").strip() or "—",
               (d.get("jila") or "—").strip() or "—",
               (d.get("acharya") or "—").strip() or "—")
        agg[key] = agg.get(key, 0) + 1
    sh = []
    for h in ("संभाग", "जिला", "आचार्य", "पंजीकरण संख्या"):
        c = WriteOnlyCell(ws, value=h)
        c.font = head_font
        c.fill = head_fill
        sh.append(c)
    ws.append(sh)
    for key in sorted(agg):
        ws.append([key[0], key[1], key[2], agg[key]])
    t = WriteOnlyCell(ws, value="कुल")
    t.font = Font(bold=True)
    tv = WriteOnlyCell(ws, value=len(rows))
    tv.font = Font(bold=True)
    ws.append([t, "", "", tv])
    for idx, w in enumerate((28, 26, 32, 18), start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    return wb


@app.route("/admin/export")
def admin_export():
    if not is_admin():
        abort(403)
    wb = build_kumbh_workbook()
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"kumbh_panjikaran_{date.today().isoformat()}.xlsx"
    return send_file(
        buf, as_attachment=True, download_name=fname,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ---------------------------------------------------------------- आचार्य-वार PDF (सार्वजनिक)
def _mask_mobile(m):
    """सार्वजनिक PDF में मोबाइल छिपाओ: 98••••••21 (config से बंद कर सकते हैं)"""
    m = (m or "").strip()
    if not KUMBH_MASK_MOBILE or len(m) < 6:
        return m or "—"
    return m[:2] + "•" * (len(m) - 4) + m[-2:]


def _kumbh_rows_for(sambhag, jila, acharya):
    out = []
    for r in db_rows(survey="kumbh"):
        d = parse_data(r)
        if (d.get("sambhag"), d.get("jila"), d.get("acharya")) == (sambhag, jila, acharya):
            out.append({"created_at": r["created_at"], "data": d})
    out.sort(key=lambda r: r["data"].get("name", ""))
    return out


@app.route("/kumbh/download")
def kumbh_download():
    """आचार्य स्वयं अपनी पंजीकरण-सूची (PDF) डाउनलोड करें — कैस्केडिंग चयन"""
    cfg = get_survey("kumbh")
    return render_template(
        "kumbh_download.html", cfg=cfg, title=cfg["title"],
        mapping_json=json.dumps(KUMBH_MAPPING, ensure_ascii=False),
        mask_on=KUMBH_MASK_MOBILE, **org_ctx())


@app.route("/kumbh/pdf")
def kumbh_pdf():
    """चुने आचार्य के पंजीकरणों की PDF — portrait (एक पेज में ज़्यादा पंक्तियाँ)"""
    sambhag = (request.args.get("sambhag") or "").strip()
    jila = (request.args.get("jila") or "").strip()
    acharya = (request.args.get("acharya") or "").strip()
    if sambhag not in KUMBH_MAPPING \
            or jila not in KUMBH_MAPPING.get(sambhag, {}) \
            or acharya not in KUMBH_MAPPING.get(sambhag, {}).get(jila, []):
        return ("कृपया डाउनलोड पेज पर सूची से संभाग, जिला एवं आचार्य चुनें।", 400)

    rows = _kumbh_rows_for(sambhag, jila, acharya)

    if FPDF is None:
        return ("PDF लाइब्रेरी उपलब्ध नहीं — requirements.txt अपडेट करें", 500)
    reg = os.path.join(FONTS_DIR, "NotoSansDevanagari-Regular.ttf")
    bold = os.path.join(FONTS_DIR, "NotoSansDevanagari-Bold.ttf")
    if not (os.path.exists(reg) and os.path.exists(bold)):
        return ("static/fonts/ में हिंदी फ़ॉन्ट फ़ाइलें नहीं मिलीं", 500)

    pdf = FPDF(orientation="P", format="A4")
    pdf.set_auto_page_break(True, margin=10)
    pdf.set_margins(10, 10, 10)
    pdf.add_font("Noto", "", reg)
    pdf.add_font("Noto", "B", bold)
    try:
        pdf.set_text_shaping(True)
    except Exception as e:
        print("PDF shaping unavailable:", e)

    pdf.add_page()
    pdf.set_font("Noto", "B", 14)
    pdf.cell(0, 8, "कुंभ पंजीकरण फॉर्म - 2027", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.set_font("Noto", "", 10)
    pdf.cell(0, 6.5, f"संभाग: {sambhag}   •   जिला: {jila}", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.cell(0, 6.5, f"आचार्य: {acharya}", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.cell(0, 6.5, f"कुल पंजीकरण: {len(rows)}   •   निर्यात तिथि: {date.today().strftime('%d/%m/%Y')}",
             new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(2.5)

    if not rows:
        pdf.set_font("Noto", "", 12)
        pdf.cell(0, 10, "इस आचार्य के अंतर्गत अभी कोई पंजीकरण दर्ज नहीं हुआ।", align="C")
        return bytes(pdf.output())

    usable = pdf.w - pdf.l_margin - pdf.r_margin
    widths = (10, 48, 24, 48, 32, usable - 162)
    headers = ("क्र.", "प्रतिभागी का नाम", "पद", "प्र०वि० केन्द्र का नाम", "स्थान", "मोबाइल")
    head_style = FontFace(emphasis="BOLD", color=(255, 255, 255), fill_color=(194, 65, 12))

    pdf.set_font("Noto", "", 8)
    with pdf.table(col_widths=widths, text_align="LEFT", line_height=4.6,
                   width=usable, headings_style=head_style, repeat_headings=1) as table:
        hdr = table.row()
        for htxt in headers:
            hdr.cell(htxt)
        for i, r in enumerate(rows, start=1):
            d = r["data"]
            row = table.row()
            row.cell(str(i), align="CENTER")
            row.cell((d.get("name") or "—").strip() or "—")
            row.cell((d.get("pad") or "—").strip() or "—")
            row.cell((d.get("kendra") or "—").strip() or "—")
            row.cell((d.get("sthan") or "—").strip() or "—")
            row.cell(_mask_mobile(d.get("mobile", "")), align="CENTER")

    data = bytes(pdf.output())
    fname = f"kumbh_panjikaran_suchi_{date.today().isoformat()}.pdf"
    return send_file(io.BytesIO(data), as_attachment=True,
                     download_name=fname, mimetype="application/pdf")


# ---------------------------------------------------------------- रन
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    app.run(host="0.0.0.0", port=port, debug=False)
