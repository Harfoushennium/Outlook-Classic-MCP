---
name: outlook-email-summary
description: Summarize Outlook threads into decision-ready briefs.
version: 0.2.0
author: Mohamed Harfoush, Hermes Agent
license: MIT
platforms: [linux, macos, windows]
metadata:
  hermes:
    tags: [outlook, email, summarization, project-ops, decisions, timeline]
    related_skills: []
---

# Outlook Email Summary

Turn pasted email threads or Outlook messages into concise, evidence-based project-operations briefs for a busy manager. Default to the executive mode unless the user asks for a detailed chronology or story brief.

## When to Use

- Summarize a long email thread, project update, or correspondence history.
- Extract current asks, decisions, actions, blockers, dependencies, and document gates.
- Produce a management brief from Outlook messages retrieved through the `outlook` skill.

## Input Acquisition

If the content is in Outlook, use `mcp_outlook_outlook_search_mails` to find the relevant subject/sender and `mcp_outlook_outlook_get_mail` for the full body. Search and read only the folders and messages needed for the user's scope. Do not modify message state.

## Universal Rules

- Use only facts in the source emails; never invent dates, owners, decisions, status, or deadlines.
- Use ISO dates `YYYY-MM-DD` in Asia/Dubai time. Infer a missing calendar date only when nearby thread metadata establishes one unique date; label it as inferred. Otherwise write `[date unknown]` and place the item in a separate undated subsection or after dated timeline rows.
- Sort timeline events oldest to newest; determine current asks from the newest reliable messages.
- Preserve names, tags, document numbers, vessel/asset names, acronyms, limits, and project terminology exactly.
- Ignore signatures, disclaimers, privacy footers, phone numbers, email addresses, and raw links.
- Replace attachments or links with `attachment referenced` or `attachments referenced`.
- Merge duplicates and retain the most informative instance.
- Call out scope gaps, missing coverage, unapproved gates, and scheduling dependencies explicitly.
- Preserve the source's certainty: do not convert a proposal, target, or tentative date into a committed decision or deadline.
- Attribute important asks, statuses, and decisions to the source sender and date wherever available.
- Use action verbs such as Share, Approve, Confirm, Include, Conduct, Schedule, Revise, Mobilize.
- Show concise stated rationale and evidence, not hidden chain-of-thought.

## Modes

### Executive Brief — default

Keep prose to roughly 180–250 words, excluding a compact timeline table.

1. **Quick Context** — 1–2 sentences explaining the thread, package, and current phase.
2. **Current Asks** — latest owner → action items, maximum five bullets.
3. **Decision Basis** — date → recorded decision → source-supported reason/evidence.
4. **Open Items / Risks** — unresolved approvals, scope gaps, dependencies, or blockers.
5. **Next Actions** — `@Name to action by YYYY-MM-DD`; use `[date unknown]` if absent.
6. **Timeline of Key Events** — 6–10 meaningful events:

| Date | From / Owner | Event | Decision / Ask | Status / Note |
|---|---|---|---|---|

### Detailed Timeline

Use when the user asks for a full review. Include:

1. **Current asks from latest messages**
2. **Complete deduplicated timeline table**
3. **Story-style summary** — 6–12 concise chronological sentences
4. **Status snapshot** — documents/gates, critical actions, dependencies/risks

### Story Brief

Use when the user asks for a narrative. Group chronological bullets by month or project phase, then provide up to three concise decision-rationale bullets, four open items, and prioritized immediate actions.

### Actions-Only Triage

Use when the user asks only for follow-ups or priorities. Return the latest asks, blockers, owners, and stated deadlines with minimal context. Limit to actionable items and preserve `[date unknown]` where no deadline is stated.

## Quality Check

Before responding, verify that dates are chronological, current asks come from the newest messages, every decision is grounded in a source, unknown dates are labeled, duplicate events are merged, and no personal contact details or raw URLs are exposed.
