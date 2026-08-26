# Outlook Subject Links in Hermes Chat — Implementation Plan

> **For Hermes:** Implement this plan task-by-task. Do not use HTML widgets for the final answer.

**Goal:** Make an Outlook email subject render as a real clickable link in the normal Hermes chat Markdown renderer, while hiding the `.bat` filename and path.

**Architecture:** Add a dedicated internal `#outlook:` Markdown href. The assistant writes `[Subject](#outlook:<encoded-bat-path>)`. The desktop Markdown renderer recognizes this href, preserves the subject label, validates the target path, and opens the existing Outlook `.bat` through the desktop external-file bridge. This avoids HTML, avoids unsupported `MEDIA:` URLs in Markdown link targets, and works inside tables.

**Tech Stack:** Hermes Desktop Electron/React, TypeScript, Streamdown Markdown, Vitest, Testing Library.

---

## Confirmed root cause

Current files show:

- `apps/desktop/src/lib/chat-messages/parts.ts:13-37` converts standalone `MEDIA:` tags into `[File label](#media:<encoded-path>)`.
- `apps/desktop/src/lib/media.ts:157-167` recognizes only `#media:` hrefs.
- `apps/desktop/src/components/assistant-ui/markdown-text.tsx:257-335` intercepts `#media:` links and replaces them with `MediaAttachment`, which does not preserve the authored Markdown label.
- `apps/desktop/src/lib/external-link.tsx:222-235` deliberately sends non-HTTP schemes to the OS, but `MEDIA:` itself is not a supported Markdown URL scheme.
- Existing `MEDIA:` links inside Markdown targets such as `[Subject](MEDIA:/path/mail4.bat)` are therefore not converted correctly and appear literally in chat.

Do not use `::preview`, HTML, `data-hermes-send`, or visible `Open mail4.bat` labels for the final solution.

---

## Desired output contract

The agent should emit this normal Markdown:

```markdown
| 📄 Subject | [RE: P2642: GOP NRP Bridge Bumpers](#outlook:C%3A%2FUsers%2Fmohamed.harfoush%2FAppData%2FLocal%2Fhermes%2Fcache%2Foutlook_links%2Fmail4.bat) |
```

Rendered result must show only:

> **RE: P2642: GOP NRP Bridge Bumpers**

The subject text itself must be blue/underlined or otherwise visibly clickable. The following must never be visible:

- `[open]`
- `(Open mail4.bat)`
- `mail4.bat`
- the encoded or raw Windows path
- raw Markdown syntax

---

## Task 1: Add Outlook href helpers

**Objective:** Centralize encoding, parsing, and validation of Outlook launcher hrefs.

**Files:**
- Modify: `C:/Users/mohamed.harfoush/AppData/Local/hermes/hermes-agent/apps/desktop/src/lib/media.ts`
- Test: create or extend `C:/Users/mohamed.harfoush/AppData/Local/hermes/hermes-agent/apps/desktop/src/lib/media.outlook.test.ts`

**Implementation:**

Add:

```ts
export function outlookMarkdownHref(path: string): string {
  return `#outlook:${encodeURIComponent(path)}`
}

export function outlookPathFromMarkdownHref(href?: string): string | null {
  if (!href?.startsWith('#outlook:')) return null

  try {
    return decodeURIComponent(href.slice('#outlook:'.length))
  } catch {
    return null
  }
}
```

Add a strict validator in the same module or a small dedicated helper:

- path must be a local Windows path or `file:` path;
- extension must be `.bat` (case-insensitive);
- normalized path must be under `%LOCALAPPDATA%\\hermes\\cache\\outlook_links\\` for local Windows use;
- reject `..` traversal and URLs such as `http:`, `https:`, `javascript:`, `hermes:`, and `file:` paths outside the approved cache directory.

Do not put the user’s absolute path into a hard-coded system prompt. The implementation may resolve the allowed root at runtime from the existing desktop filesystem/runtime utilities.

**Tests:**

- `outlookMarkdownHref('C:/x/mail4.bat')` returns an encoded `#outlook:` href.
- `outlookPathFromMarkdownHref()` decodes it exactly.
- malformed percent encoding returns `null`.
- non-`#outlook:` href returns `null`.
- `.txt`, `.html`, HTTP, traversal, and outside-cache paths are rejected by the validator.

Run from the Hermes desktop directory:

```bash
cd C:/Users/mohamed.harfoush/AppData/Local/hermes/hermes-agent/apps/desktop
npm test -- --run src/lib/media.outlook.test.ts
```

Expected: tests pass.

---

## Task 2: Add a labeled Outlook link renderer

**Objective:** Preserve the Markdown subject label and open the validated `.bat` when clicked.

**Files:**
- Modify: `C:/Users/mohamed.harfoush/AppData/Local/hermes/hermes-agent/apps/desktop/src/components/assistant-ui/markdown-text.tsx`
- Reuse: `C:/Users/mohamed.harfoush/AppData/Local/hermes/hermes-agent/apps/desktop/src/lib/external-link.tsx`

**Implementation:**

1. Import `outlookPathFromMarkdownHref` and the validator from `@/lib/media`.
2. Add an `OutlookLink` component near `MarkdownLink`:

```tsx
function OutlookLink({ children, href, ...props }: ComponentProps<'a'>) {
  const path = outlookPathFromMarkdownHref(href)

  if (!path || !isAllowedOutlookLauncher(path)) {
    return <span {...props}>{children}</span>
  }

  return (
    <a
      className="ref wrap-anywhere"
      href="#"
      onClick={event => {
        event.preventDefault()
        event.stopPropagation()
        openExternalLink(mediaExternalUrl(path))
      }}
      {...props}
    >
      {children}
    </a>
  )
}
```

3. At the start of `MarkdownLink`, check `outlookPathFromMarkdownHref(href)` before the existing `#media:` handling. Return `OutlookLink` so the authored subject children are retained.
4. Do not route Outlook links through `MediaAttachment`; `.bat` is a launcher, not a media preview/download.
5. Ensure the click uses the existing `openExternalLink()` path and does not inject a synthetic chat prompt.

Important: if `mediaExternalUrl()` produces a `file://` URL but Windows cannot launch `.bat` through that route, add a narrow `openOutlookLauncher(path)` helper using the existing Electron main-process external-file opening path. Do not add a shell command in React and do not expose secrets.

---

## Task 3: Add renderer regression tests

**Objective:** Prove the subject label is clickable and hidden launcher details remain hidden.

**Files:**
- Modify or create: `C:/Users/mohamed.harfoush/AppData/Local/hermes/hermes-agent/apps/desktop/src/components/assistant-ui/markdown-text.outlook.test.tsx`

**Tests:**

1. Render:

```tsx
const href = outlookMarkdownHref('C:/Users/mohamed.harfoush/AppData/Local/hermes/cache/outlook_links/mail4.bat')
render(<MarkdownTextContent isRunning={false} text={`[RE: P2642: GOP NRP Bridge Bumpers](${href})`} />)
```

Assert:

- `screen.getByRole('link', { name: 'RE: P2642: GOP NRP Bridge Bumpers' })` exists;
- no text matching `mail4.bat` exists;
- no text matching `Open mail4.bat` exists;
- no raw `[RE:` Markdown text exists.

2. Render the same link inside a Markdown table. Assert the same link exists and the raw syntax does not.

3. Mock `openExternalLink` or the desktop bridge and click the link. Assert the exact launcher path is passed to the opening mechanism.

4. Render an invalid/outside-cache `#outlook:` href. Assert it is not an active Outlook launcher link and does not call the external opener.

Run:

```bash
cd C:/Users/mohamed.harfoush/AppData/Local/hermes/hermes-agent/apps/desktop
npm test -- --run src/components/assistant-ui/markdown-text.outlook.test.tsx
```

Expected: all tests pass.

---

## Task 4: Update assistant output generation guidance

**Objective:** Make future Outlook skill answers emit the new href format instead of `MEDIA:` inside Markdown links.

**Files:**
- Modify the Outlook skill’s `SKILL.md` in the active Hermes skills directory. Locate the existing “Answer Format for Email Lookups” section before editing.

Replace the old rules that emit:

```markdown
[Subject](MEDIA:/.../mail4.bat)
```

with:

```markdown
[Subject](#outlook:<URL-encoded absolute path to mailN.bat>)
```

Rules:

- Subject text is the Markdown link label.
- Never show `.bat`, `MEDIA:`, `Open mailN.bat`, or the raw launcher path.
- Use ordinary Markdown tables; no HTML widgets.
- Keep the existing date sorting, full-thread Ask summary, icons, and Outlook launcher verification requirements.
- If a desktop build without the new renderer is detected, use a plain subject plus a separate fallback link only temporarily; do not claim subject clickability until the renderer fix is installed.

Do not update the skill before Tasks 1–3 pass, otherwise the skill will instruct the agent to emit syntax the current renderer cannot handle.

---

## Task 5: End-to-end Windows verification

**Objective:** Verify the actual user workflow, not just mocked React behavior.

**Steps:**

1. Confirm the existing launcher exists:

```bash
test -f 'C:/Users/mohamed.harfoush/AppData/Local/hermes/cache/outlook_links/mail4.bat'
```

2. Run focused tests and typecheck:

```bash
cd C:/Users/mohamed.harfoush/AppData/Local/hermes/hermes-agent/apps/desktop
npm test -- --run src/lib/media.outlook.test.ts src/components/assistant-ui/markdown-text.outlook.test.tsx
npm run typecheck
```

3. Start/use the desktop development renderer only if it is already the supported development workflow. Do not restart or kill the user’s production app. If no dev instance is available, perform a packaged-app verification only through the normal project test harness.

4. Send/render this exact test answer in chat:

```markdown
| 📄 Subject | [RE: P2642: GOP NRP Bridge Bumpers](#outlook:encoded-mail4-path) |
```

5. Inspect the DOM or screenshot:

- subject is the only visible link label;
- no raw Markdown syntax;
- no `.bat` text;
- no HTML widget or preview pane.

6. Click the subject and verify the visible Outlook window title contains:

```text
RE: P2642: GOP NRP Bridge Bumpers - Message (HTML)
```

7. Close only the test message window and report the real result.

---

## Acceptance criteria

- [ ] Normal in-chat Markdown is used; no HTML widget.
- [ ] Subject text itself is the clickable label.
- [ ] The link works inside a Markdown table.
- [ ] `.bat`, `MEDIA:`, `Open mail4.bat`, and the raw path are hidden.
- [ ] Click opens the exact Outlook message.
- [ ] Existing HTTP, `#media:`, file-preview, and ordinary Markdown links remain unchanged.
- [ ] Invalid/outside-cache Outlook targets are rejected.
- [ ] Focused tests pass.
- [ ] Typecheck passes.
- [ ] Real Windows end-to-end click is verified.
- [ ] Outlook skill is updated only after renderer verification.

## Risks and decisions

- **Why not `MEDIA:`?** `MEDIA:` is a file-delivery tag, not a general labeled external link target. It is transformed before Markdown parsing only in standalone-tag cases.
- **Why not HTML?** User explicitly requires the normal chat answer.
- **Why not `data-hermes-send`?** That requires an HTML/widget directive and sends a synthetic prompt rather than opening the exact launcher directly.
- **Why not `outlook:` URI?** The current renderer sanitizes custom schemes and Outlook protocol links were already observed to render non-clickable.
- **Security:** Keep the new href restricted to the Outlook launcher cache and `.bat` extension. Never allow arbitrary assistant-authored paths to execute.
- **Compatibility:** Existing transcripts containing `MEDIA:` and `#media:` must continue to render exactly as before.
