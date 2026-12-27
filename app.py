import hashlib
import json
import os
import secrets
import time
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
from flask import (Flask, abort, flash, redirect, render_template, request, send_file, url_for)
from flask_login import (LoginManager, current_user, login_required, login_user, logout_user)
from flask_wtf.csrf import CSRFError, CSRFProtect
import io

from models import Analysis, Dismissal, Finding, Scan, User, db
from wbguard import ai, report
from wbguard.engine import VERDICT_LABEL, inr, scan_workbook, verdict

from costlens import datasets as cl_data
from costlens import profile as cl_profile
from costlens import engine as cl_engine
from costlens import ai as cl_ai
from costlens import narrative as cl_narr
from costlens import report as cl_report
from costlens.model import CANONICAL, KINDS, LABELS

load_dotenv()
BASE = Path(__file__).parent
SAMPLE = BASE / "sample" / "FAR_FY2025-26_demo.xlsx"
MAX_MB = 10
DEMO_EMAIL, DEMO_PASSWORD = "demo@demo.com", "demo1234"

app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.environ.get("SECRET_KEY", "dev-only-change-me"),
    SQLALCHEMY_DATABASE_URI=os.environ.get("DATABASE_URL", f"sqlite:///{BASE / 'local.db'}"),
    SQLALCHEMY_ENGINE_OPTIONS={"pool_pre_ping": True},
    MAX_CONTENT_LENGTH=MAX_MB * 1024 * 1024,
    # Session-cookie hardening. Secure only in the hosted (HTTPS) environment so
    # local http development can still sign in.
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=bool(os.environ.get("RENDER")),
    REMEMBER_COOKIE_HTTPONLY=True,
    REMEMBER_COOKIE_SAMESITE="Lax",
    REMEMBER_COOKIE_SECURE=bool(os.environ.get("RENDER")),
)
db.init_app(app)
csrf = CSRFProtect(app)  # protects every state-changing POST; forms carry {{ csrf_token() }}
login = LoginManager(app)
login.login_view = "login_page"
login.login_message = "Please log in to use the tools."

# Highlighted copies live in memory for 30 minutes only; files never touch disk or the database.
_copies: dict[int, tuple[float, bytes, str]] = {}
COPY_TTL = 30 * 60


def _keep_copy(scan_id, data, name):
    now = time.time()
    for k in [k for k, v in _copies.items() if now - v[0] > COPY_TTL]:
        _copies.pop(k, None)
    _copies[scan_id] = (now, data, name)


@login.user_loader
def load_user(uid):
    return db.session.get(User, int(uid))


@app.template_filter("inr")
def _inr(x):
    return inr(x)


with app.app_context():
    db.create_all()
    if not User.query.filter_by(email=DEMO_EMAIL).first():
        u = User(name="Demo user", email=DEMO_EMAIL)
        u.set_password(DEMO_PASSWORD)
        db.session.add(u)
        db.session.commit()


# ------------------------------------------------------------------ public pages

@app.route("/")
def home():
    return render_template("home.html")


@app.route("/signup", methods=["GET", "POST"])
def signup_page():
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        pw = request.form.get("password", "")
        if not name or "@" not in email or len(pw) < 8:
            flash("Enter your name, a valid email and a password of at least 8 characters.")
        elif User.query.filter_by(email=email).first():
            flash("An account with that email already exists. Log in instead.")
        else:
            u = User(name=name, email=email)
            u.set_password(pw)
            db.session.add(u)
            db.session.commit()
            login_user(u)
            return redirect(url_for("tools"))
    return render_template("auth.html", mode="signup")


@app.route("/login", methods=["GET", "POST"])
def login_page():
    if request.method == "POST":
        u = User.query.filter_by(email=request.form.get("email", "").strip().lower()).first()
        if u and u.check_password(request.form.get("password", "")):
            login_user(u, remember=bool(request.form.get("remember")))
            nxt = request.args.get("next", "")
            return redirect(nxt if nxt.startswith("/") and not nxt.startswith("//") else url_for("tools"))
        flash("That email and password don't match.")
    return render_template("auth.html", mode="login", demo=(DEMO_EMAIL, DEMO_PASSWORD))


def _demo_costlens_analysis(user):
    """Return the id of a ready-to-view CostLens sample analysis for `user`.
    Reuses an existing full-report analysis if one exists, otherwise builds a
    fresh foundry analysis end-to-end (so a visitor lands straight on output)."""
    for a in (Analysis.query.filter_by(user_id=user.id)
              .order_by(Analysis.created_at.desc()).limit(5).all()):
        if '"exec_summary"' in (a.result_json or ""):
            return a.id
    label, fn = cl_data.SAMPLES["foundry"]
    files = {"foundry_demo.xlsx": fn()}
    sheets, used_ai = _profile_files(files)
    tables = cl_engine.build_tables(files, sheets)
    materiality = cl_engine.suggest_materiality({"headline": {}, "delta_num": None})
    result = cl_engine.run_analysis(tables, cl_data.DEMO_CUR, cl_data.DEMO_PREV, materiality, "current_qty")
    _, nused = cl_narr.compile_narratives(result)
    cube = cl_engine.build_cube(tables)
    result["driver_trends"] = cl_engine.driver_trends(cube)
    result["conclusion"] = cl_engine.conclusion(result)
    replay = {
        "engine_version": result["engine_version"],
        "approved_by": user.name,
        "approved_at_utc": datetime.utcnow().strftime("%Y-%m-%d %H:%M"),
        "periods": f"{cl_data.DEMO_PREV} vs {cl_data.DEMO_CUR}",
        "methodology": "current_qty",
        "materiality": f"overall {materiality['overall']:,.0f} / performance "
                       f"{materiality['performance']:,.0f} / trivial {materiality['trivial']:,.0f}",
        "files": "foundry_demo.xlsx (synthetic sample)",
        "mappings": "; ".join(f"{s['sheet']}→{s['role']}" for s in sheets if s.get("role")),
        "ai_mapping": "used" if used_ai else "not used (heuristic)",
        "ai_narrative": "used" if nused else "not used (templates)",
    }
    h = result.get("headline") or {}
    a = Analysis(
        user_id=user.id, client_label=label + " (sample)",
        cur_period=cl_data.DEMO_CUR, prev_period=cl_data.DEMO_PREV,
        result_json=json.dumps(result), cube_json=json.dumps(cube), replay_json=json.dumps(replay),
        ratio_cur=h.get("ratio_cur"), ratio_prev=h.get("ratio_prev"), residual=result.get("residual"),
        ai_used=bool(used_ai or nused))
    db.session.add(a)
    db.session.commit()
    return a.id


def _demo_wbg_scan(user):
    """Return the id of a ready-to-view WorkbookGuard sample scan for `user`,
    reusing the latest one or building it from the bundled sample workbook."""
    existing = (Scan.query.filter_by(user_id=user.id)
                .order_by(Scan.created_at.desc()).first())
    if existing:
        return existing.id
    data, name = SAMPLE.read_bytes(), SAMPLE.name
    res = scan_workbook(data, name)
    rows = [f.to_dict() for f in res.findings]
    comments = ai.explain(rows)
    for i, r in enumerate(rows):
        if str(i) in comments:
            r["message"] = comments[str(i)]
    counts = {s: sum(1 for r in rows if r["severity"] == s) for s in ("high", "medium", "low")}
    sheets = []
    for s in res.sheets:
        sf = [r for r in rows if r["sheet"] == s["name"]]
        sheets.append({**s, "verdict": verdict(sf), "open": len(sf)})
    scan = Scan(user_id=user.id, filename=name, verdict=verdict(rows), formulas=res.stats["formulas"],
                sheets_json=json.dumps(sheets), ai_used=bool(comments), **counts)
    for r in rows:
        scan.findings.append(Finding(
            check=r["check"], title=r["title"], severity=r["severity"], sheet=r["sheet"], cell=r["cell"],
            message=r["message"], fix=r["fix"], found=str(r["found"])[:2000], expected=r["expected"],
            impact=r["impact"], signature=r["signature"], dismissed=False, note=""))
    db.session.add(scan)
    db.session.commit()
    _keep_copy(scan.id, report.highlighted_copy(data, name, scan.findings), name)
    return scan.id


@app.route("/demo", methods=["POST"])
def demo_login():
    """One-click demo: sign in to the shared, synthetic-data demo account without
    the visitor having to see or type a password. With a `tool` chosen, drop the
    visitor straight onto a live sample result instead of the tools menu."""
    u = User.query.filter_by(email=DEMO_EMAIL).first()
    if not u:
        return redirect(url_for("tools"))
    login_user(u)
    tool = (request.form.get("tool") or "").strip().lower()
    try:
        if tool == "costlens":
            return redirect(url_for("cl_view", aid=_demo_costlens_analysis(u)))
        if tool == "workbookguard":
            return redirect(url_for("wbg_result", scan_id=_demo_wbg_scan(u)))
    except Exception:
        app.logger.exception("demo sample build failed; falling back to tools menu")
    return redirect(url_for("tools"))


@app.route("/logout")
def logout():
    logout_user()
    return redirect(url_for("home"))


# ------------------------------------------------------------------ tools

@app.route("/tools")
@login_required
def tools():
    recent = current_user.scans.order_by(Scan.created_at.desc()).limit(5).all()
    return render_template("tools.html", recent=recent)


@app.route("/tools/workbookguard")
@login_required
def wbg():
    return render_template("wbg_upload.html", max_mb=MAX_MB)


@app.route("/tools/workbookguard/scan", methods=["POST"])
@login_required
def wbg_scan():
    if request.form.get("sample"):
        data, name = SAMPLE.read_bytes(), SAMPLE.name
    else:
        f = request.files.get("file")
        if not f or not f.filename:
            flash("Choose an Excel file first.")
            return redirect(url_for("wbg"))
        name = os.path.basename(f.filename)
        if not name.lower().endswith((".xlsx", ".xlsm")):
            flash("WorkbookGuard reads .xlsx and .xlsm files. Save older .xls files as .xlsx first.")
            return redirect(url_for("wbg"))
        data = f.read()
    try:
        res = scan_workbook(data, name)
    except Exception:
        flash("That file couldn't be read as an Excel workbook. Check that it opens in Excel and try again.")
        return redirect(url_for("wbg"))

    dismissed = {d.signature: d.note for d in Dismissal.query.filter_by(user_id=current_user.id, filename=name)}
    rows = [f.to_dict() for f in res.findings]
    comments = ai.explain([r for r in rows if r["signature"] not in dismissed])
    open_rows = [r for r in rows if r["signature"] not in dismissed]
    for i, r in enumerate(open_rows):
        if str(i) in comments:
            r["message"] = comments[str(i)]

    counts = {s: sum(1 for r in open_rows if r["severity"] == s) for s in ("high", "medium", "low")}
    sheets = []
    for s in res.sheets:
        sf = [r for r in open_rows if r["sheet"] == s["name"]]
        sheets.append({**s, "verdict": verdict(sf), "open": len(sf)})
    scan = Scan(user_id=current_user.id, filename=name, verdict=verdict(open_rows), formulas=res.stats["formulas"],
                sheets_json=json.dumps(sheets), ai_used=bool(comments), **counts)
    for r in rows:
        scan.findings.append(Finding(
            check=r["check"], title=r["title"], severity=r["severity"], sheet=r["sheet"], cell=r["cell"],
            message=r["message"], fix=r["fix"], found=str(r["found"])[:2000], expected=r["expected"],
            impact=r["impact"], signature=r["signature"],
            dismissed=r["signature"] in dismissed, note=dismissed.get(r["signature"], "")))
    db.session.add(scan)
    db.session.commit()
    _keep_copy(scan.id, report.highlighted_copy(data, name, scan.findings), name)
    return redirect(url_for("wbg_result", scan_id=scan.id))


def _own_scan(scan_id):
    scan = db.session.get(Scan, scan_id)
    if not scan or scan.user_id != current_user.id:
        abort(404)
    return scan


def _recount(scan):
    open_f = [f for f in scan.findings if not f.dismissed]
    for s in ("high", "medium", "low"):
        setattr(scan, s, sum(1 for f in open_f if f.severity == s))
    scan.verdict = verdict([{"severity": f.severity} for f in open_f])
    sheets = json.loads(scan.sheets_json)
    for s in sheets:
        sf = [{"severity": f.severity} for f in open_f if f.sheet == s["name"]]
        s["verdict"], s["open"] = verdict(sf), len(sf)
    scan.sheets_json = json.dumps(sheets)


@app.route("/tools/workbookguard/scan/<int:scan_id>")
@login_required
def wbg_result(scan_id):
    scan = _own_scan(scan_id)
    prev = (Scan.query.filter(Scan.user_id == current_user.id, Scan.filename == scan.filename,
                              Scan.id < scan.id).order_by(Scan.id.desc()).first())
    return render_template("wbg_result.html", scan=scan, sheets=json.loads(scan.sheets_json), prev=prev,
                           labels=VERDICT_LABEL, copy_ready=scan.id in _copies)


@app.route("/tools/workbookguard/finding/<int:fid>/toggle", methods=["POST"])
@login_required
def wbg_toggle(fid):
    f = db.session.get(Finding, fid)
    if not f or f.scan.user_id != current_user.id:
        abort(404)
    scan = f.scan
    existing = Dismissal.query.filter_by(user_id=current_user.id, filename=scan.filename,
                                         signature=f.signature).first()
    if f.dismissed:
        f.dismissed, f.note = False, ""
        if existing:
            db.session.delete(existing)
    else:
        note = request.form.get("note", "").strip()[:500]
        f.dismissed, f.note = True, note
        if not existing:
            db.session.add(Dismissal(user_id=current_user.id, filename=scan.filename,
                                     signature=f.signature, note=note))
    _recount(scan)
    db.session.commit()
    return redirect(url_for("wbg_result", scan_id=scan.id) + f"#f{f.id}")


@app.route("/tools/workbookguard/scan/<int:scan_id>/report.xlsx")
@login_required
def wbg_report(scan_id):
    scan = _own_scan(scan_id)
    data = report.findings_report(scan, scan.findings)
    return send_file(io.BytesIO(data), as_attachment=True,
                     download_name=f"WorkbookGuard findings - {Path(scan.filename).stem}.xlsx")


@app.route("/tools/workbookguard/scan/<int:scan_id>/highlighted")
@login_required
def wbg_copy(scan_id):
    scan = _own_scan(scan_id)
    item = _copies.get(scan.id)
    if not item:
        flash("The highlighted copy is kept for 30 minutes only, because your file is never stored. Scan it again to get a new copy.")
        return redirect(url_for("wbg_result", scan_id=scan.id))
    _, data, name = item
    stem, ext = os.path.splitext(name)
    return send_file(io.BytesIO(data), as_attachment=True, download_name=f"{stem} - reviewed{ext}")


@app.route("/history")
@login_required
def history():
    scans = current_user.scans.order_by(Scan.created_at.desc()).all()
    return render_template("history.html", scans=scans, labels=VERDICT_LABEL)


# ================================================================= CostLens
# Uploaded files live in memory only, between upload and the confirmed run.
_pending: dict[str, dict] = {}
PENDING_TTL = 60 * 60


def _stash(files, sheets, used_ai):
    now = time.time()
    for k in [k for k, v in _pending.items() if now - v["ts"] > PENDING_TTL]:
        _pending.pop(k, None)
    token = secrets.token_urlsafe(10)
    _pending[token] = {"ts": now, "files": files, "sheets": sheets, "used_ai": used_ai}
    return token


def _merge_ai(sheets, ai_map):
    """Fold AI role/field suggestions (field->column name) into column indexes."""
    if not ai_map:
        return
    for s in sheets:
        item = ai_map.get((s["file"], s["sheet"]))
        if not item or not item.get("role"):
            continue
        name_to_idx = {c["name"]: c["index"] for c in s["columns"]}
        fmap = {}
        for canon, colname in (item.get("fields") or {}).items():
            if colname in name_to_idx:
                fmap[canon] = name_to_idx[colname]
        if fmap:
            s["role"], s["map"] = item["role"], fmap
            s["field_conf"] = {k: "ai" for k in fmap}


def _profile_files(files):
    sheets = []
    for name, data in files.items():
        for s in cl_profile.profile_workbook(data, name):
            cl_profile.suggest_mapping(s)
            sheets.append(s)
    used_ai = False
    try:
        ai_map = cl_ai.refine_mapping(sheets)
        if ai_map:
            _merge_ai(sheets, ai_map)
            used_ai = True
    except Exception:
        pass
    return sheets, used_ai


@app.route("/tools/costlens")
@login_required
def cl_home():
    recent = current_user.analyses.order_by(Analysis.created_at.desc()).limit(6).all()
    return render_template("cl_intro.html", recent=recent, ai_on=cl_ai.available(), max_mb=MAX_MB)


@app.route("/tools/costlens/upload", methods=["POST"])
@login_required
def cl_upload():
    sample = request.form.get("sample")
    if sample in cl_data.SAMPLES:
        label, fn = cl_data.SAMPLES[sample]
        files = {f"{sample}_demo.xlsx": fn()}
        default_label = label + " (demo)"
    else:
        ups = [f for f in request.files.getlist("files") if f and f.filename]
        if not ups:
            flash("Choose one or more Excel files, or try a sample dataset.")
            return redirect(url_for("cl_home"))
        files = {}
        for f in ups:
            nm = os.path.basename(f.filename)
            if not nm.lower().endswith((".xlsx", ".xlsm")):
                flash("CostLens reads .xlsx and .xlsm files. Save older files as .xlsx first.")
                return redirect(url_for("cl_home"))
            files[nm] = f.read()
        default_label = request.form.get("client_label", "").strip() or "Untitled analysis"
    try:
        sheets, used_ai = _profile_files(files)
    except Exception:
        flash("Those files couldn't be read as Excel workbooks. Check they open in Excel.")
        return redirect(url_for("cl_home"))
    if not sheets:
        flash("No data rows were found in those files.")
        return redirect(url_for("cl_home"))
    token = _stash(files, sheets, used_ai)
    _pending[token]["label"] = default_label
    return redirect(url_for("cl_map", token=token))


def _pending_periods(files, sheets):
    try:
        tables = cl_engine.build_tables(files, sheets)
        return cl_engine.periods_in(tables)
    except Exception:
        return []


def _doubts(sheets):
    """Only the genuine questions: unknown sheets and missing required fields."""
    doubts = []
    roles = set()
    for i, s in enumerate(sheets):
        if not s.get("role"):
            # only ask about a sheet that actually looks like it holds data
            if s["rows"] >= 3 and len(s["columns"]) >= 2:
                doubts.append({"i": i, "sheet": s["sheet"],
                               "q": f"What is \u201c{s['sheet']}\u201d? Tell me its role, or leave it ignored."})
            continue
        roles.add(s["role"])
        req = [f for f in CANONICAL[s["role"]]["fields"] if f["required"]]
        missing = [f["label"] for f in req if f["key"] not in s["map"]]
        if missing:
            doubts.append({"i": i, "sheet": s["sheet"],
                           "q": f"In \u201c{s['sheet']}\u201d, I still need: {', '.join(missing)}."})
    if "financials" not in roles:
        doubts.append({"i": None, "sheet": None,
                       "q": "I didn't find a financial summary (cost of materials consumed, change in "
                            "inventories, revenue). Map one for the headline consumption % — or analyse "
                            "the operational factors without it."})
    return doubts


@app.route("/tools/costlens/map/<token>")
@login_required
def cl_map(token):
    p = _pending.get(token)
    if not p:
        flash("That upload has expired. Please upload again — files are kept for an hour only.")
        return redirect(url_for("cl_home"))
    periods = _pending_periods(p["files"], p["sheets"])
    preview = cl_ai.payload_preview(p["sheets"])
    doubts = _doubts(p["sheets"])
    mapped = [s for s in p["sheets"] if s.get("role")]
    return render_template("cl_map.html", token=token, sheets=p["sheets"], canonical=CANONICAL,
                           kinds=KINDS, periods=periods, label=p.get("label", ""),
                           preview=preview, ai_on=cl_ai.available(), used_ai=p["used_ai"],
                           doubts=doubts, mapped=mapped)


@app.route("/tools/costlens/map/<token>", methods=["POST"])
@login_required
def cl_run(token):
    p = _pending.get(token)
    if not p:
        flash("That upload has expired. Please upload again.")
        return redirect(url_for("cl_home"))
    sheets = p["sheets"]
    for i, s in enumerate(sheets):
        role = request.form.get(f"role_{i}") or None
        s["role"] = role if role in CANONICAL else None
        s["map"] = {}
        if s["role"]:
            for fdef in CANONICAL[s["role"]]["fields"]:
                raw = request.form.get(f"map_{i}_{fdef['key']}", "")
                if raw != "":
                    try:
                        s["map"][fdef["key"]] = int(raw)
                    except ValueError:
                        pass
    cur = request.form.get("cur_period", "")
    prev = request.form.get("prev_period", "")
    if not cur or not prev or cur == prev:
        flash("Pick two different periods to compare.")
        return redirect(url_for("cl_map", token=token))

    def _money(k, d):
        try:
            return float(request.form.get(k, "") or d)
        except ValueError:
            return d
    try:
        tables = cl_engine.build_tables(p["files"], sheets)
    except Exception:
        flash("Something went wrong reading the mapped data. Check your column choices.")
        return redirect(url_for("cl_map", token=token))
    prelim = cl_engine.suggest_materiality({"headline": {}, "delta_num": None})
    materiality = {"overall": _money("mat_overall", prelim["overall"]),
                   "performance": _money("mat_performance", prelim["performance"]),
                   "trivial": _money("mat_trivial", prelim["trivial"])}
    method = request.form.get("method", "current_qty")
    try:
        result = cl_engine.run_analysis(tables, cur, prev, materiality, method)
        _, used_ai = cl_narr.compile_narratives(result)
        cube = cl_engine.build_cube(tables)
        result["driver_trends"] = cl_engine.driver_trends(cube)
        result["conclusion"] = cl_engine.conclusion(result)
    except Exception:
        app.logger.exception("CostLens analysis failed")
        flash("CostLens couldn't analyse this mapping. It works best on plain data registers "
              "(one row per transaction or line), with a clear Period column on each sheet. "
              "Check the Period mapping and the two periods you picked, then try again.")
        return redirect(url_for("cl_map", token=token))
    if not result.get("headline") and not result.get("factors"):
        flash("Nothing could be calculated from this mapping. Make sure a Period column is mapped on "
              "each sheet and that the two periods you picked actually appear in the data. "
              "CostLens needs tabular registers, not a formatted workpaper.")
        return redirect(url_for("cl_map", token=token))

    replay = {
        "engine_version": result["engine_version"],
        "approved_by": current_user.name,
        "approved_at_utc": datetime.utcnow().strftime("%Y-%m-%d %H:%M"),
        "periods": f"{prev} vs {cur}",
        "methodology": method,
        "materiality": f"overall {materiality['overall']:,.0f} / performance "
                       f"{materiality['performance']:,.0f} / trivial {materiality['trivial']:,.0f}",
        "files": "; ".join(f"{n} (sha256:{hashlib.sha256(b).hexdigest()[:16]}, {len(b):,} bytes)"
                           for n, b in p["files"].items()),
        "mappings": "; ".join(f"{s['sheet']}→{s['role']}" for s in sheets if s["role"]),
        "ai_mapping": "used" if p["used_ai"] else "not used (heuristic)",
        "ai_narrative": "used" if used_ai else "not used (templates)",
    }
    h = result.get("headline") or {}
    a = Analysis(
        user_id=current_user.id, client_label=p.get("label", "Untitled analysis"),
        cur_period=cur, prev_period=prev,
        result_json=json.dumps(result), cube_json=json.dumps(cube), replay_json=json.dumps(replay),
        ratio_cur=h.get("ratio_cur"), ratio_prev=h.get("ratio_prev"), residual=result.get("residual"),
        ai_used=bool(p["used_ai"] or used_ai))
    db.session.add(a)
    db.session.commit()
    _pending.pop(token, None)
    return redirect(url_for("cl_view", aid=a.id))


def _own_analysis(aid):
    a = db.session.get(Analysis, aid)
    if not a or a.user_id != current_user.id:
        abort(404)
    return a


@app.route("/tools/costlens/analysis/<int:aid>")
@login_required
def cl_view(aid):
    a = _own_analysis(aid)
    result = a.result()
    cube = a.cube()
    # resolve custom KPIs against the cube
    kpis = []
    for k in a.kpis():
        periods, series = cl_engine.kpi_series(cube, k["table"], k["num"], k["den"])
        cur_v = series[periods.index(a.cur_period)] if a.cur_period in periods else None
        prev_v = series[periods.index(a.prev_period)] if a.prev_period in periods else None
        change = ((cur_v - prev_v) / prev_v * 100) if (cur_v is not None and prev_v) else None
        kpis.append({**k, "periods": periods, "series": series, "cur": cur_v, "prev": prev_v, "change": change})
    # fields available for the KPI builder
    kpi_fields = {t: sorted(d.get("fields", {}).keys()) for t, d in cube.items()}
    calcs = {c["calc_id"]: c for c in result.get("calcs", [])}
    return render_template("cl_result.html", a=a, r=result, cube=cube, kpis=kpis,
                           kpi_fields=kpi_fields, calcs=calcs, labels=LABELS,
                           challenges=a.challenges(), factor_labels=cl_engine.FACTOR_LABELS,
                           factor_driver=cl_engine.FACTOR_DRIVER)


@app.route("/tools/costlens/analysis/<int:aid>/kpi", methods=["POST"])
@login_required
def cl_kpi(aid):
    a = _own_analysis(aid)
    name = request.form.get("name", "").strip()[:80]
    table = request.form.get("table", "")
    num = request.form.get("num", "")
    den = request.form.get("den", "")
    cube = a.cube()
    if name and table in cube and num in cube[table]["fields"] and den in cube[table]["fields"]:
        kpis = a.kpis()
        kpis.append({"name": name, "table": table, "num": num, "den": den})
        a.kpis_json = json.dumps(kpis)
        db.session.commit()
    else:
        flash("Pick a name, a table, and a numerator and denominator field.")
    return redirect(url_for("cl_view", aid=a.id) + "#studio")


@app.route("/tools/costlens/analysis/<int:aid>/kpi/<int:idx>/delete", methods=["POST"])
@login_required
def cl_kpi_del(aid, idx):
    a = _own_analysis(aid)
    kpis = a.kpis()
    if 0 <= idx < len(kpis):
        kpis.pop(idx)
        a.kpis_json = json.dumps(kpis)
        db.session.commit()
    return redirect(url_for("cl_view", aid=a.id) + "#studio")


@app.route("/tools/costlens/analysis/<int:aid>/challenge", methods=["POST"])
@login_required
def cl_challenge(aid):
    a = _own_analysis(aid)
    fid = request.form.get("finding_id", "")
    text = request.form.get("text", "").strip()[:500]
    if fid and text:
        ch = a.challenges()
        ch.setdefault(fid, []).append({"text": text, "by": current_user.name,
                                       "at": datetime.utcnow().strftime("%d %b %H:%M")})
        a.challenges_json = json.dumps(ch)
        db.session.commit()
    return redirect(url_for("cl_view", aid=a.id) + f"#{fid}")


@app.route("/tools/costlens/analysis/<int:aid>/report.xlsx")
@login_required
def cl_report_dl(aid):
    a = _own_analysis(aid)
    data = cl_report.workpaper(a, a.result())
    return send_file(io.BytesIO(data), as_attachment=True,
                     download_name=f"CostLens workpaper - {a.client_label}.xlsx")


@app.errorhandler(413)
def too_big(_):
    flash(f"That file is over {MAX_MB} MB. Try a smaller workbook.")
    return redirect(url_for("wbg"))


@app.errorhandler(CSRFError)
def csrf_error(_):
    flash("Your session timed out for security. Please try that again.")
    return redirect(request.referrer or url_for("home"))


if __name__ == "__main__":
    app.run(debug=True)
