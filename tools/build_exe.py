"""Build the single-file Windows exe with PyInstaller."""
from __future__ import annotations
import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DEPS = ROOT / ".deps"
APP_NAME = "江南红本铜价单价工具"

def main() -> int:
    env = os.environ.copy()
    existing = env.get("PYTHONPATH", "")
    if DEPS.is_dir():
        env["PYTHONPATH"] = str(DEPS) + (os.pathsep + existing if existing else "")
    env["PYTHONUTF8"] = "1"
    env.setdefault("TEMP", str(ROOT / ".tmp"))
    env.setdefault("TMP", str(ROOT / ".tmp"))
    (ROOT / ".tmp").mkdir(exist_ok=True)
    icon = ROOT / "assets" / "app.ico"
    if not icon.is_file():
        subprocess.run([sys.executable, str(ROOT / "tools" / "make_icon.py")], check=True, env=env)
    dist = ROOT / "dist"
    build = ROOT / ".build"
    spec = build / "JiangnanPricing.spec"
    args = [
        sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
        "--name", APP_NAME, "--icon", str(icon),
        "--add-data", f"{ROOT / 'voltage_rules.json'};.",
        "--add-data", f"{icon};assets",
        "--version-file", str(ROOT / "assets" / "version_info.txt"),
        "--distpath", str(dist), "--workpath", str(build), "--specpath", str(build),
        "--paths", str(ROOT),
        *(["--paths", str(DEPS)] if DEPS.is_dir() else []),
        "--exclude-module", "numpy", "--exclude-module", "pandas", "--exclude-module", "PIL",
        "--exclude-module", "lxml", "--exclude-module", "pytest",
        str(ROOT / "desktop_app.py"),
    ]
    print("Building", APP_NAME, flush=True)
    result = subprocess.run(args, cwd=str(ROOT), env=env)
    if result.returncode != 0:
        return result.returncode
    exe = dist / f"{APP_NAME}.exe"
    if not exe.is_file():
        print("ERROR: exe not found at", exe, file=sys.stderr)
        return 1
    print(f"Built {exe} ({exe.stat().st_size:,} bytes)")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())