# Panasonic Colombia Retail Sales Dashboard

Sales data dashboard for Panasonic Colombia retail (Alkosto group). Upload Excel -> auto-clean & aggregate by preset rules -> bilingual (Chinese / Spanish) dashboard with monthly & cumulative views -> share via link + access password.

## Deploy to Railway (recommended, free tier available)

1. Push this folder to a GitHub repository.
2. Go to https://railway.app -> sign in with GitHub -> **New Project** -> **Deploy from GitHub repo** -> select the repo.
3. Railway auto-detects `railway.json` and starts with gunicorn.
4. In project **Variables**, set:
   - `UPLOAD_PWD` = your admin upload password
   - `VIEW_PWD` = your dashboard access password
5. **Persistence** (important, otherwise uploaded data is lost on restart):
   - **Settings -> Volumes -> Add Volume**, mount path `/data`
   - Add variable `DB_PATH=/data/board.db`
6. Open the generated URL, enter `VIEW_PWD`, then click "Share" to copy the link for colleagues.

Alternative: **Render** — `render.yaml` already defines the web service + 1GB persistent disk; just set `UPLOAD_PWD` and `VIEW_PWD` in Environment.

## Local run

```bash
pip install -r requirements.txt
python server.py
# open http://localhost:8000
```

## Default passwords (change before deploying!)

| Purpose | Env var | Default |
|---|---|---|
| Admin upload | `UPLOAD_PWD` | `Panasonic2026` |
| Viewer access | `VIEW_PWD` | `Ver2026` |

## How it works

- Admin uploads `.xlsx` (Sales + Inv sheets) with upload password.
- Rows are deduplicated, returns tracked separately, archived by month (`Fecha`).
- Monthly view shows daily trend; Cumulative view sums all months and shows monthly trend.
- Viewers open the link, enter access password, see the same shared data, auto-sync every 15s.
- `DB_PATH` points SQLite to a persistent volume; `gunicorn -w 1` avoids SQLite write conflicts.

See `部署说明.txt` for the Chinese step-by-step guide.
