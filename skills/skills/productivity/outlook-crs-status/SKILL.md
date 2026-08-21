---
name: outlook-crs-status
version: 0.1.0
description: Track CRS/MWS/DRS approval status from Outlook Inbox.
author: Mohamed Harfoush, Hermes Agent
license: MIT
platforms: [windows]
metadata:
  hermes:
    tags: [outlook, crs, mws, drs, approvals, status, xlsx]
    related_skills: []
---

# Outlook CRS Status Tracker

Consolidate MWS Review, ABL, DRS, APP, and CRS correspondence from Outlook Inbox into a current document-status register with traceable source messages and accessible attachments.

## When to Use

- The user asks for CRS, MWS, DRS, APP, ABL, document-review, or approval status from Outlook.
- The user needs a consolidated status register with source-message traceability.
- The user wants an Excel tracker with locally accessible attachments.

## Scope

- Search **Inbox only** unless the user explicitly includes Archive, Sent, Deleted, or another folder.
- Accept a mailbox, date window, search terms, document-number pattern, and status vocabulary when the user supplies them. Define “latest” as the newest received timestamp for each normalized document number.
- If the mailbox is ambiguous, use `mcp_outlook_outlook_whoami` and `mcp_outlook_outlook_list_folders` before searching.
- Use the Outlook MCP tools from the `outlook` skill; do not write one-off mailbox scripts.
- Treat the mailbox as live project data. Read only unless the user explicitly requests attachment saving or another write action.

## Search Workflow

1. Run separate `mcp_outlook_outlook_search_mails` queries in `inbox` for `MWS Review`, `ABL`, `DRS`, `APP`, and `CRS`. The tool uses all-words matching, so separate searches are required rather than one OR query.
2. If a search reaches its 100-item limit or exhaustive coverage is required, do not claim completeness. Ask for a date window or paginate `mcp_outlook_outlook_list_mails` over a bounded Inbox population, and report the coverage period used.
3. Request JSON and collect `entry_id`, subject, sender, received time, preview, and attachment flag. Deduplicate by `entry_id`.
4. Call `mcp_outlook_outlook_get_mail` for relevant candidates to extract the full body and attachment manifest; do not determine final status from the 200-character preview alone.
5. Extract document number, title/description, explicit status, status date, and source subject. Never infer approval from silence or from an attachment name alone; use `Status not stated` when no explicit status exists.
6. Group by exact document number. Within each group, sort chronologically and use the newest explicit status as the current status. Retain contradictory statuses as a warning instead of silently choosing one.
7. Normalize status wording only into transparent categories such as Approved, Approved with comments, Open comments, Under review, Rejected/Revise and resubmit, Submitted, or Status not stated. Preserve the source wording in notes.

## Primary Output

Use this table in chat when it remains readable:

| Document No | Description | Latest Status | Status Date | Attachment(s) | Email Subject |
|---|---|---|---|---|---|

Use only attachment filenames and email subjects as display text. Never expose long raw URLs.

## Attachment and Email-Link Reality

Outlook Classic COM does not provide documented direct web URLs for ordinary file attachments or messages. The MCP exposes attachment filenames, `entry_id`, and local attachment saving—not verified web links.

- For direct attachment access, ask once for permission and an output folder, then use `mcp_outlook_outlook_save_attachments`. Link the filename to the verified local file path and label it as local access; same-machine file links may trigger Excel warnings and break if files move.
- Distinguish native attachments from genuine SharePoint, OneDrive, or document links found in the message body. A validated body-hosted document link may be preserved behind friendly link text, but it must not be mislabeled as a native attachment URL.
- Do not fabricate attachment URLs.
- On this machine the legacy `outlook:` protocol handler is not registered, so do not create `outlook:<entry_id>` hyperlinks unless a future capability check proves they open successfully.
- Keep each source `entry_id` in structured metadata so a follow-up Outlook call can retrieve the message. When no direct email link exists, provide the exact subject, sender, and received timestamp for manual location; do not display opaque IDs unless requested.

## Excel Deliverable

Create an `.xlsx` register when there are many rows, multiple attachments, or direct local attachment access is requested. Use the `xlsx` skill and include:

- Visible sheet `CRS Status`: Document No, Description, Latest Status, Status Date, Attachment(s), Email Subject.
- One filename hyperlink per attachment; use line breaks when several files belong to one message.
- Hidden or secondary sheet `_OutlookMeta`: Document No, Email Subject, received time, folder, `entry_id`, and conversation ID where available.
- Freeze the header row, enable filters, wrap text, and size columns for readability.

If a working email deep-link mechanism is later installed and verified, hyperlink the email subject; otherwise leave it as text and retain the `entry_id` in `_OutlookMeta`.

## Quality Check

Verify that Inbox was the only searched folder unless scope changed, every current status has a source message and date, duplicate document numbers are consolidated, contradictions are flagged, attachment links point to existing local files, no raw long URLs appear, no email hyperlink is claimed unless it was tested successfully, and any search limit or date-window caveat is stated.
