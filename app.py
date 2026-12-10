#!/usr/bin/env python3
"""numdb web search - find anything in the arranged mobile database.

Run:  python app.py   (NUMDB_DB=path/to/numdb.duckdb, PORT=8000)
"""
import os
import threading

import duckdb
from flask import Flask, jsonify, render_template, request

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB = os.environ.get("NUMDB_DB", os.path.join(BASE_DIR, "numdb.duckdb"))
PAGE_SIZE = 50
MAX_PAGE = 400

app = Flask(__name__)
_lock = threading.Lock()
_con = None


def con():
    global _con
    if _con is None:
        if not os.path.exists(DB):
            raise RuntimeError(f"database not found: {DB} (run build_db.py first)")
        _con = duckdb.connect(DB, read_only=True)
    return _con


def _escape_like(q):
    return q.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")


def search(q, page):
    q = (q or "").strip()
    page = max(1, min(page, MAX_PAGE))
    offset = (page - 1) * PAGE_SIZE

    where, params = "", []
    if q:
        esc = _escape_like(q)
        like, pref = f"%{esc}%", f"{esc}%"
        parts = ['"Mobile Number"::VARCHAR LIKE ?']
        params.append(pref)
        for col in ("Name", "Email", "Address", "City", "State/Circle"):
            parts.append(f'"{col}" ILIKE ?')
            params.append(like)
        if q.isdigit():
            parts.append('"Pincode"::VARCHAR = ?')
            params.append(q)
        where = "WHERE (" + " OR ".join(parts) + ")"

    sql = f"""
        SELECT *, count(*) OVER () AS _total FROM records {where}
        ORDER BY CASE WHEN "Mobile Number"::VARCHAR = ? THEN 0 ELSE 1 END, "S.No"
        LIMIT ? OFFSET ?
    """
    with _lock:
        cur = con().execute(sql, params + [q, PAGE_SIZE, offset])
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()

    total = rows[0][-1] if rows else 0
    results = [dict(zip(cols[:-1], r[:-1])) for r in rows]
    return {"query": q, "page": page, "page_size": PAGE_SIZE,
            "total": total, "pages": min(MAX_PAGE, -(-total // PAGE_SIZE)), "results": results}


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/search")
def api_search():
    q = request.args.get("q", "")
    try:
        page = int(request.args.get("page", 1))
    except ValueError:
        page = 1
    return jsonify(search(q, page))


@app.route("/api/stats")
def api_stats():
    with _lock:
        total = con().execute("SELECT count(*) FROM records").fetchone()[0]
    return jsonify({"records": total})


@app.route("/healthz")
def healthz():
    return jsonify({"ok": True})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 8000)), threaded=True)
