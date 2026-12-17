#!/usr/bin/env python3
"""Cai dat du an CineExcel tren moi may (Windows / macOS / Linux).

Chay tu thu muc goc cua repo, bang BAT KY shell nao:

    python setup.py
    python3 setup.py
    py setup.py

Script nay khong phu thuoc PowerShell hay bash, nen chay duoc tu:
    - PowerShell / cmd
    - Git Bash (MINGW64)
    - macOS / Linux terminal
    - VS Code terminal (bat ky shell)

No lam 4 viec:
    1. Tao .venv va cai requirements.txt
    2. Nap 66 test case vao store cua extension CPH
    3. Chay thu bo test white-box (khong can server)
    4. Kiem tra app khoi dong va tra 200 o cac trang chinh

Thong bao in ra chi dung ASCII de khong bi loi encoding tren console Windows.
"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
APP_DIR = ROOT / "cineexcel-movie-app"
VENV_DIR = APP_DIR / ".venv"
TESTING = ROOT / "testing"
IS_WINDOWS = os.name == "nt"
VENV_PY = VENV_DIR / ("Scripts/python.exe" if IS_WINDOWS else "bin/python")

ENV = os.environ.copy()
ENV["PYTHONIOENCODING"] = "utf-8"


def step(text: str) -> None:
    print(f"\n== {text} ==")


def fail(message: str) -> None:
    print(f"\n[LOI] {message}")
    sys.exit(1)


def run(cmd: list, cwd: Path | None = None) -> int:
    printable = " ".join(f'"{part}"' if " " in str(part) else str(part) for part in cmd)
    print(f"  $ {printable}")
    return subprocess.call([str(part) for part in cmd], cwd=str(cwd or ROOT), env=ENV)


def main() -> int:
    print("CineExcel - cai dat tu dong")
    print(f"Thu muc du an: {ROOT}")

    # ------------------------------------------------------------------
    step("0/4. Kiem tra moi truong")
    if sys.version_info < (3, 10):
        fail(f"Can Python 3.10 tro len, dang dung {sys.version.split()[0]}. "
             "Tai https://www.python.org/downloads/")
    print(f"  Python: {sys.version.split()[0]} ({sys.executable})")

    if not (APP_DIR / "requirements.txt").exists():
        fail("Khong thay cineexcel-movie-app/requirements.txt. "
             "Ban dang chay setup.py sai thu muc?")
    print("  Da thay source app va requirements.txt")

    cph = Path.home() / ".vscode" / "extensions"
    has_cph = cph.exists() and any("competitive-programming-helper" in p.name for p in cph.iterdir())
    if has_cph:
        print("  CPH extension: da cai")
    else:
        print("  CPH extension: CHUA CAI (chi can cho buoc test bang CPH)")
        print("    -> VS Code > Extensions > tim 'CPH' > Install")

    # ------------------------------------------------------------------
    step("1/4. Cai dat Python packages")
    if not VENV_PY.exists():
        print("  Chua co .venv, dang tao...")
        if run([sys.executable, "-m", "venv", str(VENV_DIR)]) != 0:
            fail("Tao virtualenv that bai.")
    else:
        print(f"  Da co .venv: {VENV_PY}")

    run([VENV_PY, "-m", "pip", "install", "--upgrade", "pip", "--quiet"])
    if run([VENV_PY, "-m", "pip", "install", "-r",
            str(APP_DIR / "requirements.txt"), "--quiet"]) != 0:
        fail("Cai requirements.txt that bai. Kiem tra ket noi mang.")
    print("  Da cai Flask + openpyxl")

    blackbox_requirements = TESTING / "blackbox" / "requirements.txt"
    if blackbox_requirements.exists():
        if run([VENV_PY, "-m", "pip", "install", "-r",
                str(blackbox_requirements), "--quiet"]) != 0:
            fail("Cai thu vien cho tool kiem thu hop den that bai.")
        print("  Da cai PySide6 cho tool kiem thu hop den (black-box)")

    # ------------------------------------------------------------------
    step("2/4. Nap 66 test case vao store cua CPH")
    if run([VENV_PY, str(TESTING / "make_cph_problem.py")]) != 0:
        fail("Nap test case vao CPH that bai.")

    # ------------------------------------------------------------------
    step("3/4. Chay thu bo test white-box (khong can server)")
    if run([VENV_PY, str(TESTING / "whitebox_lab.py"), "--all"]) != 0:
        fail("Bo test co case FAIL - xem log phia tren.")

    # ------------------------------------------------------------------
    step("4/4. Kiem tra app khoi dong")
    smoke = (
        "import sys; sys.path.insert(0, r'%s');"
        "from cineexcel import create_app;"
        "c = create_app().test_client();"
        "codes = [c.get(p).status_code for p in ('/', '/movies', '/login', '/register', '/health')];"
        "print('  HTTP:', codes);"
        "sys.exit(0 if all(x == 200 for x in codes) else 1)"
    ) % str(APP_DIR)
    if run([VENV_PY, "-c", smoke]) != 0:
        fail("App khong khoi dong dung.")

    print("\nXONG. Moi thu da san sang.\n")
    print("  Chay app:   " + ("cineexcel-movie-app\\run.bat" if IS_WINDOWS else "./cineexcel-movie-app/run.sh"))
    print("  Tool demo:  " + ("testing\\run_demo.bat" if IS_WINDOWS else "python testing/test_case_demo.py"))
    print("  Black-box:  " + ("testing\\blackbox\\run_blackbox.bat" if IS_WINDOWS else "python testing/blackbox/blackbox_tool.py"))
    print("  CPH:        mo testing/whitebox_lab.py roi bam Run All")
    print("              neu panel hien 'TC 1' rong: Reload Window, hoac bam nut Import")
    print("              (icon cloud) trong panel CPH va chon testing/cph_testcases.json")
    return 0


if __name__ == "__main__":
    sys.exit(main())
