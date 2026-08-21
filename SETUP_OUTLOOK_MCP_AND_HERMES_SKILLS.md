# Outlook MCP + Hermes Skills Setup — Portable Reference

This folder (`outlook-classic-mcp/`) contains everything needed to reproduce the Outlook MCP server and Hermes skill setup on any Windows PC.

The portable copy lives under:

```text
C:\0\OneDrive - NMDC Group\Desktop\NPCC\AI PROJECTS\0 HERMES\outlook-classic-mcp\
```

**It is self-contained**: the Outlook MCP server, all 6 skill source folders, all 5 skill bundles, and the automated deploy script are all inside this one folder.

---

## What is inside this folder

```text
outlook-classic-mcp\
├── src\                        # MCP server package (outlook_mcp)
├── tests\                      # Server tests
├── scripts\                    # install_to_clients.py, preview_ui.py, etc.
├── skills\
│   ├── outlook\                # ← Outlook operational skill (SKILL.md + references/)
│   │   ├── SKILL.md
│   │   └── references\
│   └── skills\                 # ← Other 5 skill source folders (nested tree)
│       ├── productivity\
│       │   └── outlook-crs-status\  # CRS/MWS/DRS status skill
│       └── email\
│           ├── outlook-email-summary\
│           ├── outlook-email-writer\
│           ├── outlook-mail-analysis\
│           └── email-inbox-triage\
├── skill-bundles\              # ← All 5 skill bundle YAML files
│   ├── outlook-crs-report.yaml
│   ├── outlook-email-summary-full.yaml
│   ├── outlook-email-writer-full.yaml
│   ├── outlook-inbox-triage-full.yaml
│   └── outlook-mail-analysis-full.yaml
├── .gitignore                  # Blocks .venv/, __pycache__/, *.egg-info/ (incl. nested)
├── pyproject.toml              # Package metadata, dependencies, entrypoint
├── requirements.txt            # Runtime deps: mcp, pydantic, pywin32
├── uv.lock                      # Locked dependency tree
├── deploy.py                    # One-command deployment script
└── SETUP_OUTLOOK_MCP_AND_HERMES_SKILLS.md   # this file
```

**Note:** On the work PC, the `AppData\Local\hermes\skills` folder is a symlink to `hermes-home/skills` (a separately-tracked folder). The portable copy does NOT reference `hermes-home/` — `deploy.py` deploys directly to the target Hermes home.

---

## Step 0 — Copy this folder to the target PC

Copy `outlook-classic-mcp/` to the target PC. The recommended path is:

```text
C:\0\OneDrive - NMDC Group\Desktop\NPCC\AI PROJECTS\0 HERMES\outlook-classic-mcp
```

If the target PC username or OneDrive path differs, use any path — `deploy.py` accepts `--target-home` to set the Hermes home, and the MCP config uses the actual venv path.

---

## Step 1 — Install Python 3.11 and uv on the target PC

The Outlook MCP server needs Python 3.11 and `uv`.

Install Python 3.11 if not present, then install `uv`:

```powershell
powershell -ExecutionPolicy Bypass -c "irm https://astral.sh/uv/install.ps1 | iex"
```

Open a new terminal so `uv` is on PATH.

---

## Step 2 — Run the deploy script

From inside the copied `outlook-classic-mcp/` folder:

```bash
cd "C:\0\OneDrive - NMDC Group\Desktop\NPCC\AI PROJECTS\0 HERMES\outlook-classic-mcp"

.venv\Scripts\python.exe deploy.py
```

Or if `uv` is on PATH and the venv doesn't exist yet:

```bash
uv run deploy.py
```

**What `deploy.py` does automatically:**

1. Creates the `.venv` with Python 3.11 if missing.
2. Installs the `outlook_mcp` package in editable mode (`pip install -e .`).
3. Deploys all 6 skill source folders into the target Hermes `skills/` folder.
4. Deploys all 5 skill bundle YAML files into the target Hermes `skill-bundles/` folder.
5. Configures the Outlook MCP server in Hermes (sets `mcp_servers.outlook.command`, `args`, `connect_timeout`, `enabled`).

**Skill deployment mapping** (portable copy → target Hermes `skills/`):

| Portable copy source | Target path on home PC |
|---|---|
| `skills/outlook/` | `productivity/outlook/` |
| `skills/skills/productivity/outlook-crs-status/` | `productivity/outlook-crs-status/` |
| `skills/skills/email/outlook-email-summary/` | `email/outlook-email-summary/` |
| `skills/skills/email/outlook-email-writer/` | `email/outlook-email-writer/` |
| `skills/skills/email/outlook-mail-analysis/` | `email/outlook-mail-analysis/` |
| `skills/skills/email/email-inbox-triage/` | `email/email-inbox-triage/` |

**Optional flags:**

```bash
# Specify a non-default Hermes home (e.g. when HERMES_HOME is set differently)
.venv\Scripts\python.exe deploy.py --target-home "C:\Users\<user>\AppData\Local\hermes"

# Skip the hermes config set step (configure manually afterward)
.venv\Scripts\python.exe deploy.py --skip-config
```

**Deploy script output summary:**

```text
[deploy] Target Hermes home: C:\Users\<user>\AppData\Local\hermes
[deploy] Working dir (portable copy): C:\...\outlook-classic-mcp
[deploy] --- Step 1: ensure venv ---
[deploy]   venv already exists: ...
[deploy] --- Step 2: deploy skills ---
[deploy]   DEPLOYED (flat): productivity/outlook/
[deploy]   DEPLOYED (nested): productivity/outlook-crs-status/
[deploy]   DEPLOYED (nested): email/outlook-email-summary/
[deploy]   DEPLOYED (nested): email/outlook-email-writer/
[deploy]   DEPLOYED (nested): email/outlook-mail-analysis/
[deploy]   DEPLOYED (nested): email/email-inbox-triage/
[deploy] --- Step 3: deploy bundles ---
[deploy]   DEPLOYED: outlook-crs-report.yaml
[deploy]   DEPLOYED: outlook-email-summary-full.yaml
[deploy]   DEPLOYED: outlook-email-writer-full.yaml
[deploy]   DEPLOYED: outlook-inbox-triage-full.yaml
[deploy]   DEPLOYED: outlook-mail-analysis-full.yaml
[deploy] --- Step 4: configure MCP ---
[deploy]   CONFIG OK: ...
[deploy] === DEPLOYMENT COMPLETE ===
[deploy] Venv python: ...
[deploy] Skills deployed to: ...
[deploy] Bundles deployed to: ...
[deploy] Next steps on the target PC:
[deploy]   1. Reload skills:  /reload-skills
[deploy]   2. Reload MCP:     /reload-mcp
[deploy]   3. Test:           hermes mcp test outlook
```

---

## Step 3 — Reload and verify on the target PC

After the deploy script completes:

1. **Reload skills:**
   ```text
   /reload-skills
   ```
2. **Reload the MCP server:**
   ```text
   /reload-mcp
   ```
3. **Test the MCP connection:**
   ```bash
   hermes mcp test outlook
   ```
   Expected:
   ```text
   ✓ Connected
   ✓ Tools discovered: 32
   outlook_search_mails_multi
   ```

---

## Important notes

- The Outlook MCP server talks to classic Outlook via COM. It requires **Outlook classic on Windows**, not the new Outlook.
- The first Outlook MCP call may take a few seconds while Outlook's COM surface starts.
- The server uses the signed-in Outlook profile. No Azure app or Microsoft Graph OAuth is required.
- The `deploy.py` script uses `hermes config set` — this requires the `hermes` CLI to be on PATH on the target PC. If it's not, run the config commands manually (see below) or add the Hermes CLI to PATH.
- If you skip config (`--skip-config`), set these manually:
  ```bash
  hermes config set mcp_servers.outlook.command "<path-to>\outlook-classic-mcp\.venv\Scripts\python.exe"
  hermes config set mcp_servers.outlook.args '["-m","outlook_mcp"]'
  hermes config set mcp_servers.outlook.connect_timeout 180
  hermes config set mcp_servers.outlook.enabled true
  ```
- The searchable Archive path varies by Outlook profile. Use `outlook_list_folders` to find it on the target PC.
- The `deploy.py` script overwrites existing skill folders and bundles on the target — safe to re-run.
- The work PC's `AppData\Local\hermes\skills` is a symlink to `hermes-home/skills`. On the target PC, ensure the same symlink exists if Hermes expects it — or just ensure the target `skills/` folder path is the one Hermes reads.

---

## Files reference

### outlook-classic-mcp (portable copy)

| File | Purpose |
|---|---|
| `pyproject.toml` | Package metadata, dependencies, entrypoint |
| `requirements.txt` | Runtime deps: `mcp`, `pydantic`, `pywin32` |
| `uv.lock` | Locked dependency tree |
| `src/outlook_mcp/` | MCP server: bridge, client, tools, UI, schemas |
| `tests/` | Bridge, mail search, search performance, mail tools, UI, formatting, schemas, paths, safety, errors tests |
| `scripts/` | `install_to_clients.py`, `preview_ui.py`, `live_reconnect_test.py`, `ui_harness.html` |
| `skills/outlook/` | Outlook operational skill (SKILL.md + references/) — flat layout. deploy.py copies into `productivity/outlook/` on target. |
| `skills/skills/productivity/outlook-crs-status/` | CRS/MWS/DRS status skill (nested layout) |
| `skills/skills/email/outlook-email-summary/` | Thread summary skill (nested layout) |
| `skills/skills/email/outlook-email-writer/` | Diplomatic technical email drafting skill (nested layout) |
| `skills/skills/email/outlook-mail-analysis/` | Local JSONL/SQLite Outlook indexing skill (nested layout) |
| `skills/skills/email/email-inbox-triage/` | Inbox triage skill (nested layout) |
| `skill-bundles/outlook-crs-report.yaml` | Bundle: outlook + outlook-crs-status + xlsx |
| `skill-bundles/outlook-email-summary-full.yaml` | Bundle: outlook + outlook-email-summary |
| `skill-bundles/outlook-email-writer-full.yaml` | Bundle: outlook + outlook-email-writer |
| `skill-bundles/outlook-inbox-triage-full.yaml` | Bundle: outlook + email-inbox-triage + outlook-email-writer |
| `skill-bundles/outlook-mail-analysis-full.yaml` | Bundle: outlook + outlook-mail-analysis |
| `deploy.py` | One-command deployment script (venv + skills + bundles + MCP config) |
| `install.bat` | Windows installer (uv-based; delegates to `scripts/install_to_clients.py`) |
| `README.md` | Full install guide and tool catalog |
| `.github/workflows/publish.yml` | PyPI publish workflow |
| `.claude-plugin/` | Plugin marketplace manifest |

---

## Recovery if something is missing on the target PC

If a skill is not showing after reload:

1. Confirm the folder was copied to the correct `AppData\Local\hermes\skills\` path with the correct subdirectory structure.
2. Run `/reload-skills`.
3. Run `hermes skills list` and confirm the skill appears as enabled.
4. Restart Hermes and open a new chat.

If the Outlook MCP tools are missing:

1. Confirm `outlook-classic-mcp\.venv\Scripts\python.exe` exists on the target PC.
2. Confirm `hermes config get mcp_servers.outlook` returns the local python path, not `uvx`.
3. Run `/reload-mcp`.
4. Run `hermes mcp test outlook`.
5. If still missing, restart Hermes and open a new chat.

If the deploy script failed at the config step:

1. Confirm the `hermes` CLI is on PATH (`where hermes` on Windows).
2. Run the 4 `hermes config set` commands manually (see Important notes above).
3. Re-run `/reload-mcp`.
