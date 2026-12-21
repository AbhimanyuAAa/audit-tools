import json
import os
import time
from pathlib import Path

from dotenv import load_dotenv
from flask import (Flask, abort, flash, redirect, render_template, request, send_file, url_for)
from flask_login import (LoginManager, current_user, login_required, login_user, logout_user)
import io

from models import Dismissal, Finding, Scan, User, db
from wbguard import ai, report
from wbguard.engine import VERDICT_LABEL, inr, scan_workbook, verdict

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
)
db.init_app(app)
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


@app.errorhandler(413)
def too_big(_):
    flash(f"That file is over {MAX_MB} MB. Try a smaller workbook.")
    return redirect(url_for("wbg"))


if __name__ == "__main__":
    app.run(debug=True)
