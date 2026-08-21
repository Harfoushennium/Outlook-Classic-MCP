---
name: outlook-mail-analysis
description: Index Outlook mail locally for fast historical analysis.
version: 0.1.0
author: WJGoArxiv, Mohamed Harfoush, Hermes Agent
license: MIT
platforms: [windows]
metadata:
  hermes:
    tags: [outlook, email, sqlite, indexing, reports, analysis]
    related_skills: [outlook]
    source: https://github.com/wjgoarxiv/outlook-mail-assistant-skill
---

# Outlook Mail Analysis

Use a local JSONL and SQLite index for bulk or repeated analysis of Outlook Classic mail. This is complementary to the persistent Outlook MCP: use MCP for ordinary live questions and this skill for bounded historical exports, recurring weekly/monthly analysis, task/deadline extraction, or mailbox-scale reporting.

## When to Use

- Search or analyze many historical messages repeatedly.
- Build weekly or monthly reports from a bounded mailbox period.
- Extract candidate tasks, deadlines, decisions, and follow-ups into Markdown, CSV, or XLSX.
- Create a private local evidence index for project correspondence.

Do not use it for a simple recent-message lookup; `mcp_outlook_outlook_search_mails` is faster and does not create local copies.

## Privacy and Safety

- Mail bodies, addresses, attachments manifests, JSONL files, SQLite databases, CSV/XLSX/DOCX reports, and audit output are sensitive.
- Keep the workspace under the current user's private profile, never inside the skill directory or a shared repository.
- Default workspace: `C:/Users/<user>/Documents/Hermes/OutlookMailAnalysis`.
- Export only the folders and date window required by the user.
- This installed edition is read-only: Outlook task/calendar mutation helpers are intentionally excluded.

## Prerequisites

- Windows with Outlook Classic and a configured profile.
- `uv` available.
- The project environment is resolved on demand with `--extra live`, which provides `pywin32`; `openpyxl` supports XLSX reports.

Resolve `<skill-directory>` from the path supplied when this skill is loaded.

## Bulk Export

Export a bounded Inbox window to JSONL and a run-local SQLite index:

```bash
uv run --project '<skill-directory>' --extra live python '<skill-directory>/scripts/export_outlook_json.py' \
  --workspace 'C:/Users/<user>/Documents/Hermes/OutlookMailAnalysis' \
  --folder Inbox \
  --received-after 2026-08-01T00:00:00+04:00 \
  --received-before 2026-09-01T00:00:00+04:00 \
  --sqlite
```

Always use an explicit folder and date window unless the user deliberately requests a broader export. The command prints the export summary and creates a timestamped run directory.

## Query an Index

Use the permanent helper `scripts/query_mail_index.py`; do not write one-off query scripts.

```bash
uv run --project '<skill-directory>' python '<skill-directory>/scripts/query_mail_index.py' \
  --db 'C:/Users/<user>/Documents/Hermes/OutlookMailAnalysis/exports/<run>/mail-index.sqlite3' \
  --search 'anchor pattern' --limit 25 --json
```

Available filters: `--search`, `--sender`, `--since`, `--until`, `--limit`, and `--json`. Search covers subject, sender address, and normalized payload text. Results are newest first.

## Generate Reports

Run against the JSONL files from a chosen export run:

```bash
uv run --project '<skill-directory>' python '<skill-directory>/scripts/export_task_reports.py' \
  --input-dir 'C:/Users/<user>/Documents/Hermes/OutlookMailAnalysis/exports/<run>' \
  --output-dir 'C:/Users/<user>/Documents/Hermes/OutlookMailAnalysis/reports/<run>'
```

This produces task candidates and summary artifacts in Markdown, CSV, and XLSX. Treat extracted items as candidates; verify them against the source message before reporting a commitment or creating any Outlook item.

## Verification

- Confirm the export summary states the expected stores, folders, date window, record count, and SQLite insert count.
- Confirm the SQLite file and JSONL chunks exist before querying.
- Query the newest and oldest rows to verify the intended coverage period.
- Report the export window and any excluded folders with every analysis.
- Never claim mailbox-wide completeness from a bounded export.

## Pitfalls

- Each export creates a separate run-local SQLite database; choose the intended run explicitly.
- PST ingestion requires an optional backend and is not enabled in this read-only installation.
- The source project is early-stage; one upstream PST test expects an optional Aspose dependency. Live Outlook and synthetic/indexing paths are independent of that optional backend.
- Local indexes become stale until another export is run.
