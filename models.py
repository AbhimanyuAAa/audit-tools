import json
from datetime import datetime

from flask_login import UserMixin
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import check_password_hash, generate_password_hash

db = SQLAlchemy()


class User(UserMixin, db.Model):
    __tablename__ = "users"
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(120), nullable=False)
    email = db.Column(db.String(255), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(255), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    scans = db.relationship("Scan", backref="user", lazy="dynamic", cascade="all, delete-orphan")
    analyses = db.relationship("Analysis", backref="user", lazy="dynamic", cascade="all, delete-orphan")

    def set_password(self, pw):
        self.password_hash = generate_password_hash(pw)

    def check_password(self, pw):
        return check_password_hash(self.password_hash, pw)


class Scan(db.Model):
    """One run of WorkbookGuard. The uploaded file itself is never stored."""
    __tablename__ = "scans"
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("users.id"), nullable=False, index=True)
    tool = db.Column(db.String(40), default="workbookguard", nullable=False)
    filename = db.Column(db.String(255), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    verdict = db.Column(db.String(20), nullable=False)
    high = db.Column(db.Integer, default=0)
    medium = db.Column(db.Integer, default=0)
    low = db.Column(db.Integer, default=0)
    formulas = db.Column(db.Integer, default=0)
    sheets_json = db.Column(db.Text, default="[]")
    ai_used = db.Column(db.Boolean, default=False)
    findings = db.relationship("Finding", backref="scan", lazy="select", cascade="all, delete-orphan",
                               order_by="Finding.id")

    @property
    def open_count(self):
        return self.high + self.medium + self.low

    @property
    def verdict_label(self):
        from wbguard.engine import VERDICT_LABEL
        return VERDICT_LABEL[self.verdict]


class Finding(db.Model):
    __tablename__ = "findings"
    id = db.Column(db.Integer, primary_key=True)
    scan_id = db.Column(db.Integer, db.ForeignKey("scans.id"), nullable=False, index=True)
    check = db.Column(db.String(40), nullable=False)
    title = db.Column(db.String(80), nullable=False)
    severity = db.Column(db.String(10), nullable=False)
    sheet = db.Column(db.String(120), nullable=False)
    cell = db.Column(db.String(40), default="")
    message = db.Column(db.Text, nullable=False)
    fix = db.Column(db.Text, default="")
    found = db.Column(db.Text, default="")
    expected = db.Column(db.Text, default="")
    impact = db.Column(db.Float, nullable=True)
    signature = db.Column(db.String(300), nullable=False)
    dismissed = db.Column(db.Boolean, default=False)
    note = db.Column(db.String(500), default="")


class Analysis(db.Model):
    """One CostLens investigation. Raw rows are never stored — only derived
    aggregates (the result, a per-period cube) and the audit-replay record."""
    __tablename__ = "analyses"
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("users.id"), nullable=False, index=True)
    tool = db.Column(db.String(40), default="costlens", nullable=False)
    client_label = db.Column(db.String(200), nullable=False)
    cur_period = db.Column(db.String(60), nullable=False)
    prev_period = db.Column(db.String(60), nullable=False)
    result_json = db.Column(db.Text, default="{}")
    cube_json = db.Column(db.Text, default="{}")
    replay_json = db.Column(db.Text, default="{}")
    kpis_json = db.Column(db.Text, default="[]")
    challenges_json = db.Column(db.Text, default="{}")
    ratio_cur = db.Column(db.Float, nullable=True)
    ratio_prev = db.Column(db.Float, nullable=True)
    residual = db.Column(db.Float, nullable=True)
    ai_used = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)

    def result(self):
        return json.loads(self.result_json or "{}")

    def cube(self):
        return json.loads(self.cube_json or "{}")

    def replay(self):
        return json.loads(self.replay_json or "{}")

    def kpis(self):
        return json.loads(self.kpis_json or "[]")

    def challenges(self):
        return json.loads(self.challenges_json or "{}")

    @property
    def movement_pp(self):
        if self.ratio_cur is None or self.ratio_prev is None:
            return None
        return (self.ratio_cur - self.ratio_prev) * 100


class Dismissal(db.Model):
    """'Mark as OK': silences a finding for this user and file name on later runs."""
    __tablename__ = "dismissals"
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("users.id"), nullable=False, index=True)
    filename = db.Column(db.String(255), nullable=False)
    signature = db.Column(db.String(300), nullable=False)
    note = db.Column(db.String(500), default="")
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    __table_args__ = (db.UniqueConstraint("user_id", "filename", "signature"),)
