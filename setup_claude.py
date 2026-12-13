"""
Auto-configures Claude Desktop (both classic installer and Windows Store MSIX)
to connect to the local SOLIDWORKS AI MCP server.

Usage:
    python setup_claude.py
    python setup_claude.py --safe-mode
"""

import argparse
import glob
import json
import os
import sys


def find_claude_config_paths() -> list[str]:
    targets: list[str] = []
    appdata = os.environ.get("APPDATA", "")
    localappdata = os.environ.get("LOCALAPPDATA", "")

    # 1) New Windows Store / MSIX Claude-Data layout
    claude_data = os.path.join(localappdata, "Claude-Data")
    if os.path.isdir(claude_data):
        for entry in os.listdir(claude_data):
            full = os.path.join(claude_data, entry)
            if os.path.isdir(full) and entry.lower().startswith("claude"):
                targets.append(os.path.join(full, "claude_desktop_config.json"))

    # 2) Legacy MSIX Packages layout
    pkg_pattern = os.path.join(
        localappdata, "Packages", "Claude_*", "LocalCache", "Roaming", "Claude"
    )
    for folder in glob.glob(pkg_pattern):
        targets.append(os.path.join(folder, "claude_desktop_config.json"))

    # 3) Classic desktop installer layout
    classic_dir = os.path.join(appdata, "Claude")
    if os.path.isdir(classic_dir) or not targets:
        os.makedirs(classic_dir, exist_ok=True)
        targets.append(os.path.join(classic_dir, "claude_desktop_config.json"))

    # Deduplicate preserving order
    seen: set[str] = set()
    unique: list[str] = []
    for p in targets:
        norm = os.path.normcase(os.path.abspath(p))
        if norm not in seen:
            seen.add(norm)
            unique.append(p)
    return unique


def main() -> None:
    parser = argparse.ArgumentParser(description="Configure Claude Desktop for SOLIDWORKS AI MCP.")
    parser.add_argument(
        "--safe-mode",
        action="store_true",
        help="Disable run_solidworks_python arbitrary COM execution bridge.",
    )
    parser.add_argument(
        "--server-name",
        default="solidworks-bot",
        help="MCP server key in claude_desktop_config.json (default: solidworks-bot).",
    )
    args = parser.parse_args()

    repo_dir = os.path.dirname(os.path.abspath(__file__))
    venv_python = os.path.join(repo_dir, ".venv", "Scripts", "python.exe")
    python_exe = venv_python if os.path.isfile(venv_python) else sys.executable
    bot_script = os.path.join(repo_dir, "sw_bot.py")

    if not os.path.isfile(bot_script):
        print(f"[ERROR] sw_bot.py not found in {repo_dir}")
        sys.exit(1)

    mcp_args = [bot_script, "--mcp"]
    if args.safe_mode:
        mcp_args.append("--safe-mode")

    server_entry = {"command": python_exe, "args": mcp_args}
    paths = find_claude_config_paths()

    for path in paths:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        data: dict = {}
        if os.path.isfile(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = {}
        data.setdefault("mcpServers", {})[args.server_name] = server_entry
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        print(f"[OK] Configured -> {path}")

    mode_str = "SAFE MODE (Python bridge disabled)" if args.safe_mode else "FULL MODE (All 49 tools)"
    print(f"\nDone! Mode: {mode_str}")
    print("Restart Claude Desktop completely (Task Manager / taskkill /F /IM claude.exe) to load tools.")


if __name__ == "__main__":
    main()
