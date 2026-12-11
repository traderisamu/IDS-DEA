"""
query_log.py

Logs every search query and whether it returned a good match, so the
KB owner can see top queries and content gaps (PRD 6.5). Also supports
recording explicit user feedback (thumbs up/down) on a result.

Local SQLite file - no data leaves the machine.
"""
import os
import sqlite3
import datetime
import csv

DB_FILENAME = "query_log.db"


def _connect(log_dir):
    os.makedirs(log_dir, exist_ok=True)
    db_path = os.path.join(log_dir, DB_FILENAME)
    conn = sqlite3.connect(db_path)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS queries (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            timestamp TEXT NOT NULL,
            query_text TEXT NOT NULL,
            top_score REAL,
            no_good_match INTEGER,
            top_source_file TEXT,
            feedback TEXT
        )
    """)
    conn.commit()
    return conn


def log_query(log_dir, query_text, top_score, no_good_match, top_source_file):
    conn = _connect(log_dir)
    conn.execute(
        "INSERT INTO queries (timestamp, query_text, top_score, no_good_match, "
        "top_source_file, feedback) VALUES (?, ?, ?, ?, ?, NULL)",
        (
            datetime.datetime.now().isoformat(timespec="seconds"),
            query_text,
            top_score,
            1 if no_good_match else 0,
            top_source_file,
        ),
    )
    conn.commit()
    last_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
    conn.close()
    return last_id


def record_feedback(log_dir, query_id, feedback):
    """feedback: 'up' or 'down'"""
    conn = _connect(log_dir)
    conn.execute("UPDATE queries SET feedback = ? WHERE id = ?", (feedback, query_id))
    conn.commit()
    conn.close()


def recent_queries(log_dir, limit=8):
    """Most recent distinct query texts, newest first - for the search
    home screen's one-click rerun list."""
    conn = _connect(log_dir)
    rows = conn.execute(
        "SELECT query_text, MAX(id) as _id FROM queries "
        "GROUP BY LOWER(query_text) ORDER BY _id DESC LIMIT ?",
        (limit,),
    ).fetchall()
    conn.close()
    return [r[0] for r in rows]


def clear_queries(log_dir):
    conn = _connect(log_dir)
    conn.execute("DELETE FROM queries")
    conn.commit()
    conn.close()


def top_queries(log_dir, limit=20):
    conn = _connect(log_dir)
    rows = conn.execute(
        "SELECT query_text, COUNT(*) as n FROM queries "
        "GROUP BY LOWER(query_text) ORDER BY n DESC LIMIT ?",
        (limit,),
    ).fetchall()
    conn.close()
    return rows


def no_match_queries(log_dir, limit=50):
    conn = _connect(log_dir)
    rows = conn.execute(
        "SELECT timestamp, query_text, top_score FROM queries "
        "WHERE no_good_match = 1 ORDER BY timestamp DESC LIMIT ?",
        (limit,),
    ).fetchall()
    conn.close()
    return rows


def export_csv(log_dir, out_path):
    """Exports the full query log to CSV for the KB owner's periodic review."""
    conn = _connect(log_dir)
    rows = conn.execute(
        "SELECT timestamp, query_text, top_score, no_good_match, "
        "top_source_file, feedback FROM queries ORDER BY timestamp DESC"
    ).fetchall()
    conn.close()

    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([
            "timestamp", "query_text", "top_score", "no_good_match",
            "top_source_file", "feedback",
        ])
        writer.writerows(rows)
    return out_path
