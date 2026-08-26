#!/usr/bin/env python3
"""
Deploy Outlook MCP + Hermes skills from a portable copy to a target PC.

Run from inside the `outlook-classic-mcp` folder. Creates the venv,
deploys skill sources and bundles into the target Hermes home, and
configures the Outlook MCP server.

Usage:
    python deploy.py [--target-home C:\\Users\\<user>\\AppData\\Local\\hermes]
"""

import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path

WORK_DIR = Path(__file__).resolve().parent
REPO_PARENT = WORK_DIR.parent  # C:\0\...\0 HERMES (OneDrive root)


def info(msg: str) -> None:
    print(f"[deploy] {msg}")


def run(cmd: list[str], cwd: Path | None = None) -> subprocess.CompletedProcess:
    info(f"  RUN: {' '.join(cmd)}")
    return subprocess.run(cmd, cwd=cwd, capture_output=True, text=True)


def find_uv() -> Path:
    uv_path = shutil.which("uv")
    if uv_path:
        return Path(uv_path)
    r = subprocess.run(["where", "uv"], capture_output=True, text=True)
    if r.returncode == 0 and r.stdout.strip():
        return Path(r.stdout.strip().splitlines()[0])
    raise RuntimeError(
        "`uv` not found on PATH. Install it first:\n"
        "powershell -ExecutionPolicy Bypass -c \"irm https://astral.sh/uv/install.ps1 | iex\""
    )


def venv_is_healthy(venv_python: Path) -> bool:
    """Check the venv interpreter actually runs and can import the package.

    A `.venv` copied from another PC has uv-trampoline launchers that point
    at the source machine's base Python — they exist but cannot spawn.
    """
    try:
        r = subprocess.run(
            [str(venv_python), "-c", "import outlook_mcp, win32com.client"],
            capture_output=True, text=True, timeout=60,
        )
        return r.returncode == 0
    except (OSError, subprocess.TimeoutExpired):
        return False


def ensure_venv(root: Path) -> Path:
    venv_python = root / ".venv" / "Scripts" / "python.exe"

    if venv_python.exists():
        if not venv_is_healthy(venv_python):
            info("  WARN: existing .venv is broken (likely copied from another PC;")
            info("  uv trampolines are bound to the source machine's Python).")
            info("  Deleting and recreating it...")
            shutil.rmtree(root / ".venv", ignore_errors=True)
        else:
            info(f"  venv exists and is healthy: {venv_python}")

    if not venv_python.exists():
        info("  Creating venv with Python 3.11...")
        uv = find_uv()
        r = run([str(uv), "venv", ".venv", "--python", "3.11"], cwd=root)
        if r.returncode != 0:
            info(f"  uv venv failed: {r.stderr}")
            sys.exit(1)

    info("  Installing package in editable mode (uv pip)...")
    uv = find_uv()
    r = run([str(uv), "pip", "install", "-e", ".", "--quiet", "--no-build-isolation"], cwd=root)
    if r.returncode != 0:
        # Retry without --no-build-isolation if the first attempt fails
        info("  uv pip --no-build-isolation failed, retrying without it...")
        r = run([str(uv), "pip", "install", "-e", ".", "--quiet"], cwd=root)
        if r.returncode != 0:
            info(f"  install failed: {r.stderr}")
            sys.exit(1)
    info("  installed successfully")
    return venv_python


def find_hermes_home() -> Path:
    default = Path.home() / "AppData" / "Local" / "hermes"
    if default.exists():
        return default.resolve()
    fallback = REPO_PARENT / "hermes-home"
    if fallback.exists():
        return fallback.resolve()
    raise RuntimeError(
        f"Cannot determine Hermes home. "
        f"AppData\\Local\\hermes not found. "
        f"Use --target-home to specify the Hermes home path."
    )


def deploy_skills(source_root: Path, target_skills_dir: Path) -> None:
    """Copy skill source folders into the target Hermes skills directory.

    The portable copy has skills in two layouts:
      - skills/outlook/                     (flat, legacy — outlook skill)
      - skills/skills/<category>/<skill>/  (nested — all other skills)
    """
    target_skills_dir.mkdir(parents=True, exist_ok=True)

    # 1. Flat layout: skills/outlook/ → productivity/outlook/
    outlook_src = source_root / "skills" / "outlook"
    outlook_dst = target_skills_dir / "productivity" / "outlook"
    if outlook_src.exists():
        if outlook_dst.exists():
            shutil.rmtree(outlook_dst)
        shutil.copytree(outlook_src, outlook_dst)
        info(f"  DEPLOYED (flat): productivity/outlook/")
    else:
        info(f"  SKIP (source missing): skills/outlook/")

    # 2. Nested layout: skills/skills/<category>/<skill>/ → <category>/<skill>/
    nested_root = source_root / "skills" / "skills"
    mappings = [
        ("productivity/outlook-crs-status", "productivity/outlook-crs-status"),
        ("email/outlook-email-summary", "email/outlook-email-summary"),
        ("email/outlook-email-writer", "email/outlook-email-writer"),
        ("email/outlook-mail-analysis", "email/outlook-mail-analysis"),
        ("email/email-inbox-triage", "email/email-inbox-triage"),
    ]
    for src_rel, dst_rel in mappings:
        src = nested_root / src_rel
        dst = target_skills_dir / dst_rel
        if not src.exists():
            info(f"  SKIP (source missing): {src_rel}")
            continue
        if dst.exists():
            shutil.rmtree(dst)
        shutil.copytree(src, dst)
        info(f"  DEPLOYED (nested): {dst_rel}/")


def deploy_bundles(source_bundles_dir: Path, target_bundles_dir: Path) -> None:
    target_bundles_dir.mkdir(parents=True, exist_ok=True)
    for yaml in sorted(source_bundles_dir.glob("*.yaml")):
        dst = target_bundles_dir / yaml.name
        if dst.exists():
            dst.unlink()
        shutil.copy2(yaml, dst)
        info(f"  DEPLOYED: {yaml.name}")


def verify_mcp() -> bool:
    """Verify the registered server actually connects and exposes tools."""
    r = run(["hermes", "mcp", "test", "outlook"])
    output = r.stdout + r.stderr
    if "Connected" in output and "Tools discovered" in output:
        info("  VERIFY OK: outlook MCP connected and tools discovered.")
        return True
    info("  VERIFY FAILED: could not confirm the outlook MCP connection.")
    info("  Output (tail):")
    for line in output.strip().splitlines()[-5:]:
        info(f"    {line}")
    info("  Try manually: hermes mcp test outlook")
    return False


def configure_mcp(venv_python: Path) -> bool:
    python_path = str(venv_python)
    commands = [
        ["hermes", "config", "set", "mcp_servers.outlook.command", python_path],
        ["hermes", "config", "set", "mcp_servers.outlook.args", '["-m","outlook_mcp"]'],
        ["hermes", "config", "set", "mcp_servers.outlook.connect_timeout", "180"],
        ["hermes", "config", "set", "mcp_servers.outlook.enabled", "true"],
    ]
    all_ok = True
    for cmd in commands:
        r = run(cmd)
        if r.returncode != 0:
            info(f"  WARN: config failed: {r.stderr.strip()[:200]}")
            all_ok = False
        else:
            info(f"  CONFIG OK: {cmd[-1]}")
    return all_ok


def main() -> None:
    parser = argparse.ArgumentParser(description="Deploy Outlook MCP + Hermes skills")
    parser.add_argument(
        "--target-home",
        type=str,
        default=None,
        help="Hermes home folder (default: auto-detect AppData\\Local\\hermes)",
    )
    parser.add_argument(
        "--skip-config",
        action="store_true",
        help="Skip the hermes config set step (configure manually afterward)",
    )
    args = parser.parse_args()

    if args.target_home:
        target_home = Path(args.target_home).resolve()
        if not target_home.exists():
            info(f"Creating target home: {target_home}")
            target_home.mkdir(parents=True, exist_ok=True)
    else:
        target_home = find_hermes_home()

    info(f"Target Hermes home: {target_home}")
    info(f"Working dir (portable copy): {WORK_DIR}")

    # --- Step 1: ensure venv ---
    info("--- Step 1: ensure venv ---")
    venv_python = ensure_venv(WORK_DIR)

    # --- Step 2: deploy skills ---
    info("--- Step 2: deploy skills ---")
    target_skills = target_home / "skills"
    deploy_skills(WORK_DIR, target_skills)

    # --- Step 3: deploy bundles ---
    info("--- Step 3: deploy bundles ---")
    source_bundles = WORK_DIR / "skill-bundles"
    target_bundles = target_home / "skill-bundles"
    deploy_bundles(source_bundles, target_bundles)

    # --- Step 4: configure MCP ---
    if not args.skip_config:
        info("--- Step 4: configure MCP ---")
        ok = configure_mcp(venv_python)
        if not ok:
            info("  Some config commands failed. You may need to run them manually.")
        info("--- Step 5: verify MCP connection ---")
        verify_mcp()
    else:
        info("--- Step 4: SKIPPED (--skip-config) ---")

    # --- Summary ---
    info("")
    info("=== DEPLOYMENT COMPLETE ===")
    info(f"Venv python: {venv_python}")
    info(f"Skills deployed to: {target_skills}")
    info(f"Bundles deployed to: {target_bundles}")
    info("")
    info("Next steps on the target PC:")
    info("  1. Reload skills:  /reload-skills")
    info("  2. Reload MCP:     /reload-mcp")
    info("  3. Test:           hermes mcp test outlook")


if __name__ == "__main__":
    main()
