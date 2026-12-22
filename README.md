# 豆瓣片单导出

A small mobile-friendly web app to export public Douban movie wish/collect lists as CSV.

## Run locally
```bash
pip install -r requirements.txt
python app.py
```

Open http://localhost:10000

## Notes
Only public movie lists can be read. Douban may rate-limit or require verification; the app reports that instead of asking for a password.
