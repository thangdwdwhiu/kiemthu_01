"""Ghi 66 test case vào store của extension CPH (VS Code).

VÌ SAO CẦN FILE NÀY
-------------------
Bản CPH đang cài không có nút "Import Testcases" trong panel. Nhưng CPH lưu
test case của mỗi file vào:

    <thư mục chứa file>/.cph/.<tên file>_<md5(đường dẫn tuyệt đối)>.prob

Nội dung là JSON:
    {"name", "url", "tests": [{"id", "input", "output"}],
     "interactive", "memoryLimit", "timeLimit", "srcPath", "group", "local"}

Script này tạo đúng file đó cho `whitebox_lab.py`, nên mở file bằng CPH là
thấy sẵn 66 test, không phải import tay.

CÁCH DÙNG

    python make_cph_problem.py

Sau đó trong VS Code:
    1. Mở testing/whitebox_lab.py
    2. Bấm nút chạy test của CPH (Run All) — panel sẽ hiện 66 test.
    3. Nếu panel vẫn trống: Ctrl+Shift+P -> "Developer: Reload Window".

Lưu ý: tên file .prob phụ thuộc đường dẫn tuyệt đối của project, nên chuyển
sang máy khác thì chạy lại script này.
"""

from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import whitebox_lab  # noqa: E402

SOURCE = HERE / "whitebox_lab.py"
CPH_DIR = HERE / ".cph"


def vscode_path(path: Path) -> str:
    """VS Code trên Windows báo document.fileName với chữ thường ở ổ đĩa."""
    text = str(path)
    return text[0].lower() + text[1:]


def main() -> int:
    # Console Windows mặc định cp1252 -> in tiếng Việt sẽ vỡ, ép UTF-8.
    whitebox_lab._force_utf8_io()

    if not SOURCE.exists():
        print(f"Không thấy {SOURCE}")
        return 2

    src_path = vscode_path(SOURCE)
    digest = hashlib.md5(src_path.encode("utf-8")).hexdigest()
    target = CPH_DIR / f".{SOURCE.name}_{digest}.prob"

    tests = [
        {
            "id": 1_796_900_000_000 + index,
            "input": whitebox_lab._pretty(case["payload"]),
            "output": case["expected"],
        }
        for index, case in enumerate(whitebox_lab.TESTS)
    ]

    problem = {
        "name": "Local: whitebox_lab",
        "url": src_path,
        "tests": tests,
        "interactive": False,
        "memoryLimit": 1024,
        "timeLimit": 3000,
        "srcPath": src_path,
        "group": "local",
        "local": True,
    }

    CPH_DIR.mkdir(exist_ok=True)
    target.write_text(json.dumps(problem, ensure_ascii=False), encoding="utf-8")

    print(f"Đã ghi {len(tests)} test case vào:")
    print(f"  {target}")
    print(f"  md5({src_path}) = {digest}")
    print("\nMở testing/whitebox_lab.py trong VS Code rồi bấm Run All của CPH.")
    print("Nếu panel vẫn trống: Ctrl+Shift+P -> 'Developer: Reload Window'.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
