from __future__ import annotations

import argparse
import json
from pathlib import Path
import sqlite3


def main() -> None:
    parser = argparse.ArgumentParser(description="Query an Outlook Mail Analysis SQLite index.")
    parser.add_argument("--db", required=True, help="Path to mail-index.sqlite3")
    parser.add_argument("--search", help="Case-insensitive words matched across subject, sender, and payload")
    parser.add_argument("--sender", help="Case-insensitive sender substring")
    parser.add_argument("--since", help="Inclusive UTC ISO-8601 lower bound")
    parser.add_argument("--until", help="Inclusive UTC ISO-8601 upper bound")
    parser.add_argument("--limit", type=int, default=25)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()

    db_path = Path(args.db).expanduser().resolve()
    if not db_path.is_file():
        raise SystemExit(f"Database not found: {db_path}")
    limit = max(1, min(args.limit, 500))

    clauses: list[str] = []
    params: list[object] = []
    if args.search:
        for word in args.search.lower().split():
            clauses.append("lower(coalesce(subject,'') || ' ' || coalesce(sender_email,'') || ' ' || coalesce(payload_json,'')) LIKE ?")
            params.append(f"%{word}%")
    if args.sender:
        clauses.append("lower(coalesce(sender_email,'')) LIKE ?")
        params.append(f"%{args.sender.lower()}%")
    if args.since:
        clauses.append("received_at >= ?")
        params.append(args.since)
    if args.until:
        clauses.append("received_at <= ?")
        params.append(args.until)

    where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
    sql = f"""
        SELECT message_id, subject, sender_email, received_at, payload_json
        FROM messages
        {where}
        ORDER BY received_at DESC
        LIMIT ?
    """
    params.append(limit)

    connection = sqlite3.connect(db_path)
    connection.row_factory = sqlite3.Row
    try:
        rows = connection.execute(sql, params).fetchall()
    finally:
        connection.close()

    results = []
    for row in rows:
        payload = {}
        try:
            payload = json.loads(row["payload_json"] or "{}")
        except json.JSONDecodeError:
            pass
        results.append(
            {
                "message_id": row["message_id"],
                "subject": row["subject"],
                "sender_email": row["sender_email"],
                "received_at": row["received_at"],
                "sender_name": payload.get("sender_name"),
                "folder": payload.get("folder_path") or payload.get("source_folder"),
                "conversation_id": payload.get("conversation_id"),
                "body_text": payload.get("body_text"),
                "attachments": payload.get("attachment_manifest"),
            }
        )

    output = {"database": str(db_path), "count": len(results), "limit": limit, "results": results}
    if args.json:
        print(json.dumps(output, ensure_ascii=False, indent=2))
    else:
        for item in results:
            print(f"{item['received_at']} | {item['sender_name'] or item['sender_email']} | {item['subject']}")


if __name__ == "__main__":
    main()
