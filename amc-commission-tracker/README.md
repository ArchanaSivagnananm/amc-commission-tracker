# AMC Commission Tracker

Commission-structure management for **Fliber Wealth** (mutual fund distribution, ARN-275255).
It replaces the manual Excel tracker of AMC trail rates with one web application backed by PostgreSQL.

All rates are **1st-year trail, % p.a., excluding GST**.

> **Keep this repository private.** `commission_app.py` contains the seed rate book (AMC × category rates as of
> 3-Dec-2026) taken from AMC commission letters, which are marked for distributor use only.

---

## What it does

| | |
|---|---|
| **Matrix** | Every AMC × category rate, as of any date. Highest rate per category highlighted; rates with no letter behind them greyed. |
| **Versioned rate book** | A change never overwrites: it closes the old rate and opens a new one from a date. Full history per cell, with who, when, why and the source letter. PostgreSQL blocks overlapping versions. |
| **Upload AMC letters** | PDF / Excel / CSV. Claude reads the 1st-year trail per scheme and maps it to a category. Python then converts GST-inclusive rates (÷ 1.18) and basis points (÷ 100) and flags implausible values, big moves, unknown categories and duplicates. Nothing changes until someone reviews and applies. The same file cannot be applied twice. |
| **Manual entry** | Edit any rate with a reason, end a rate, or key in a whole letter by hand (scanned letters, rates sent by email). |
| **Scheduled changes** | A letter for a future period takes effect on its start date (e.g. Motilal Oswal Arbitrage 0.90 → 0.50 on 1-Jan-2027). |
| **Alerts** | Expired letters, AMCs with no letter, letters awaiting review, large changes, scheduled changes. |
| **Excel** | Export a clean matrix, or fill the team's existing tracker workbook in place (layout and formatting kept). |
| **Roles** | `viewer` reads and exports · `editor` also uploads and edits · `admin` also manages AMCs and users. |

Everything (database schema, seed data, REST API and web front end) is in **one file**: `commission_app.py`.

## Repository layout

```
commission_app.py          the application: schema, seed data, API (/api/...), web page (/)
requirements.txt           runtime dependencies
requirements-dev.txt       + test dependencies
tests/                     pytest suite (runs against a real PostgreSQL)
.github/workflows/ci.yml   runs the tests on every push
Dockerfile, docker-compose.yml
render.yaml                one-click deploy on Render (web service + PostgreSQL)
.env.example               settings template (copy to .env, never commit .env)
```

## Deploy on Render (no terminal needed)

1. **Put the code on GitHub.** Create a *private* repository, click **uploading an existing file**, and drag in
   everything from this folder **except the `.git` folder**. Commit.
2. **Create the app on Render.** In https://dashboard.render.com click **New + → Blueprint**, connect your GitHub
   account, pick this repository, and click **Apply**. `render.yaml` creates the web service and a PostgreSQL database
   in Singapore and connects them.
3. **Wait for the first deploy** (a few minutes). On start-up the app creates its tables and loads the
   3-Dec-2026 rate book by itself.
4. **Get your sign-in key.** Open the web service → **Environment** → copy the value of `ADMIN_API_KEY`.
5. **Open the site** (the `…onrender.com` link at the top of the service page) and sign in with that key.
   Add team members from the **AMCs** tab → **Add user**.
6. *Optional:* to read AMC letters automatically, add `ANTHROPIC_API_KEY` in **Environment** and save (Render redeploys).

Every push or file upload to the repository redeploys the app automatically. The data stays in the database.

**Free-plan limits (Render):** the free web service sleeps after 15 minutes without visitors, so the next visit takes
about a minute; the **free database expires 30 days after creation** (14 days' grace to upgrade, then it is deleted)
and has no backups. Use the free plan to try it; move the database (and ideally the web service) to a paid plan
before relying on it.

Without the blueprint: create a PostgreSQL database and a Python web service by hand with
build command `pip install -r requirements.txt`, start command
`python commission_app.py serve --host 0.0.0.0 --port $PORT`, and environment variables `DATABASE_URL`
(the database's *Internal Database URL*) and `ADMIN_API_KEY` (any secret of 16+ characters).

## Run it yourself

### Option A: Docker

```bash
cp .env.example .env                    # set POSTGRES_PASSWORD; add ANTHROPIC_API_KEY to enable letter reading
docker compose up -d --build
docker compose run --rm app python commission_app.py init --seed --admin "Your Name"
```

The last command prints the **admin API key once**. Open http://localhost:8000 and sign in with it.

### Option B: Python + an existing PostgreSQL (14 or newer)

```bash
python -m venv .venv && source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt
createdb commissions
export DATABASE_URL=postgresql://user:password@localhost:5432/commissions
export ANTHROPIC_API_KEY=sk-ant-...                      # optional
python commission_app.py init --seed --admin "Your Name"
python commission_app.py serve --port 8000
```

### Add team members

```bash
python commission_app.py adduser "Ops desk" --role editor        # prints their key once
```

Admins can also add users from the **AMCs** tab in the web app.

## Settings (environment variables)

| Variable | Default | Meaning |
|---|---|---|
| `DATABASE_URL` | `postgresql://postgres:postgres@localhost:5432/commissions` | PostgreSQL connection |
| `ADMIN_API_KEY` | empty | If set (16+ characters), an admin with this key is created at start-up. Used on hosts without a terminal. |
| `AUTO_INIT` / `AUTO_SEED` | `1` / `1` | Create tables at start-up / load the seed rate book into an empty database. Set to `0` to turn off. |
| `PORT` | `8000` | Port for `serve` (set automatically by Render) |
| `ANTHROPIC_API_KEY` | empty | Enables automatic reading of letters. Without it, uploads are kept and rates are keyed in on the review screen. |
| `ANTHROPIC_MODEL` | `claude-sonnet-5-5` | Model used to read letters |
| `MAX_UPLOAD_MB` | `20` | Largest letter accepted |
| `GST_RATE` | `0.18` | Used to convert GST-inclusive rates |
| `LARGE_CHANGE_PCT` | `25` | Changes at or above this are flagged |
| `CORS_ORIGINS` | empty | Comma-separated origins, only if another site calls the API from a browser |

## Using it

1. **Matrix tab.** Pick a date to see the rates in force that day. Click a rate to edit it (with a reason and an effective date), end it, or see its history. *Export matrix* downloads an Excel file; *Fill my old tracker* writes current rates into your existing workbook.
2. **Letters tab.** Upload an AMC letter. Review each line: current rate, new rate, change and checks. Fix a category or rate, tick the lines to keep, set when the rates take effect, then *Apply*. Use *Key in a letter by hand* for scanned letters.
3. **AMCs tab.** Letter validity and status per AMC; admins edit RM details and add AMCs or users.
4. **History** and **Alerts** tabs. Every rate change, and what needs attention.

Before relying on automatic reading, upload one letter you have already checked by hand and compare the draft line by line.

## API

Interactive documentation: http://localhost:8000/docs. Send the key in the `X-API-Key` header.

```bash
curl -H "X-API-Key: $KEY" "http://localhost:8000/api/matrix?as_of=2027-01-01"
curl -H "X-API-Key: $KEY" -F file=@letter.pdf http://localhost:8000/api/structures/upload
curl -X PUT -H "X-API-Key: $KEY" -H "Content-Type: application/json" \
     -d '{"rate":0.70,"scheme_name":"Kotak Large Cap Fund","note":"RM email 3-Dec"}' \
     http://localhost:8000/api/rates/kotak/large_cap
```

| Endpoint | Role |
|---|---|
| `GET /api/matrix`, `/api/amcs`, `/api/categories`, `/api/rates/history`, `/api/structures`, `/api/alerts`, `/api/audit`, `/api/export/*` | viewer |
| `PUT` / `DELETE /api/rates/{amc}/{category}`, `POST /api/structures/upload`, `/manual`, `/{id}/lines`, `/{id}/apply`, `/{id}/discard` | editor |
| `POST` / `PATCH /api/amcs`, `POST /api/users` | admin |

## Data model

| Table | Holds |
|---|---|
| `amc` | AMCs (tracker columns), RM details, legacy Excel column |
| `category` | Fund categories (tracker rows), matching hints, legacy Excel row(s) |
| `structure` | Each letter received: file, hash, extracted text, validity period, GST basis, status (`draft`, `applied`, `discarded`, `failed`) |
| `structure_line` | Rates read from a letter, with warnings, awaiting review |
| `commission_rate` | The versioned rate book (`valid_from` / `valid_to`) |
| `app_user` | Users and roles; API keys stored as SHA-256 hashes |
| `audit_log` | Every change with before / after |

Useful SQL: `SELECT * FROM rates_as_of('2026-12-03');` · `SELECT * FROM v_amc_status;` · `SELECT * FROM v_large_changes;`

## Tests

```bash
pip install -r requirements-dev.txt
export TEST_DATABASE_URL=postgresql://postgres:postgres@localhost:5432/cms_test
pytest -q
```

The suite recreates that database and covers the front end loading, authentication and roles, the seeded matrix,
scheduled changes, versioning and same-day corrections, upload → review → apply (with a stand-in for the Claude call),
GST and bps conversion, duplicate handling, alerts and both Excel exports. GitHub Actions runs it on every push.

## Production notes

* Serve behind HTTPS (nginx, Caddy or a cloud load balancer). API keys travel in a header on every request.
* Back up PostgreSQL daily (`pg_dump`). Uploaded letters are stored in the database, so backups include them.
* To revoke a user: `UPDATE app_user SET active = false WHERE name = '...';`
* Reading a letter takes 20–60 seconds and runs inside the request. For many uploads at once, move it to a background worker.
