# Abhimanyu A · audit tools

A small SaaS platform: a public profile page plus audit tools behind a login.
The first tool is **WorkbookGuard**, a self-review for Excel working papers. It checks a
workbook the way a strict senior would, before the preparer hands it to the reviewer.

## What WorkbookGuard checks

| Check | Example it catches |
| --- | --- |
| Formula DNA | 3 of 500 depreciation rows use a different rate cell |
| Hardcoded override | A typed number sitting in a column of formulas |
| Plug inside formula | `=ROUND(...)+25000` |
| Formula errors | #REF!, #DIV/0!, #N/A (root cause only, not every cell it flows into) |
| Short total | `=SUM(I2:I499)` when data runs to row 501 |
| Hidden items | Hidden rows, columns, and hidden or very hidden sheets |
| Disguised cells | White-font plugs, `;;;` number formats |
| External links | Formulas pulling from another workbook |
| Open items | "TBD", "pending", "??", yellow highlights |
| Working paper header | Missing client, period, W/P ref, prepared by, date |
| Unexplained hardcodes | Lone typed figures with no source noted |

Results: a verdict (Ready / Ready with notes / Not ready) for the workbook and each sheet,
findings written as review comments with the rupee impact, "Mark as OK" for genuine
exceptions, a highlighted copy of the file, a findings list in Excel, and scan history.

Uploaded files are processed in memory and never written to disk or the database.

## How it is built

- **Flask** (Python) web app with **Flask-Login**; passwords hashed with Werkzeug
- **openpyxl** reads formulas and last-saved values; the check engine is `wbguard/engine.py`
- **MySQL** (via SQLAlchemy + PyMySQL) stores users, scans, findings and "OK" marks
- **Claude API** (optional) rewrites findings as a senior's comments (`wbguard/ai.py`)

## Run it locally

```bash
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env        # then edit it
flask --app app run --debug
```

Open http://127.0.0.1:5000. Demo login: `demo@demo.com` / `demo1234`.
Without `DATABASE_URL` it uses a local SQLite file; set it to a MySQL URL for production.

## Deploy

`render.yaml` deploys the app to Render's free plan. Set `DATABASE_URL` to a MySQL URL, for example
TiDB Cloud Starter (MySQL-compatible, needs TLS):

```
mysql+pymysql://USER:PASSWORD@HOST:4000/workbookguard?ssl_ca=/etc/ssl/certs/ca-certificates.crt
```

## Sample data

`sample/FAR_FY2025-26_demo.xlsx` is a dummy fixed asset register (500 assets) with 20
planted errors. All data is invented; no client data is used anywhere in this project.
