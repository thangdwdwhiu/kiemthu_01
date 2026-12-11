"""Trích xuất hàm nguồn của app để hiển thị trong tool demo.

Dùng ast (thư viện chuẩn) nên không cần cài thêm gì, và luôn đọc đúng code
đang có trên đĩa — sửa code xong mở lại tool là thấy nội dung mới.
"""

from __future__ import annotations

import ast
from dataclasses import dataclass
from pathlib import Path

HERE = Path(__file__).resolve().parent
APP_DIR = (HERE.parent / "cineexcel-movie-app").resolve()

SOURCE_FILES = [
    APP_DIR / "cineexcel" / "services" / "auth_service.py",
    APP_DIR / "cineexcel" / "services" / "movie_service.py",
    APP_DIR / "cineexcel" / "services" / "library_service.py",
    APP_DIR / "cineexcel" / "routes.py",
    APP_DIR / "cineexcel" / "database.py",
]

# Module test case -> các hàm cần xem, hàm quan trọng nhất đứng đầu.
MODULE_FUNCTIONS: dict[str, list[str]] = {
    "Đăng ký": [
        "auth_service:validate_registration",
        "auth_service:register_user",
        "auth_service:normalize_email",
        "auth_service:is_valid_email",
        "routes:register",
    ],
    "Đăng nhập": [
        "auth_service:authenticate_user",
        "auth_service:verify_password",
        "auth_service:normalize_email",
        "auth_service:is_admin",
        "routes:login",
        "routes:check_csrf",
        "routes:login_required",
        "routes:admin_required",
    ],
    "Tìm kiếm phim": [
        "movie_service:filter_movies",
        "movie_service:paginate",
        "movie_service:_searchable_text",
        "routes:movie_list",
    ],
    "Đánh giá phim": [
        "library_service:validate_review",
        "library_service:add_or_update_review",
        "routes:create_review",
    ],
    "Xem sau": [
        "library_service:toggle_watchlist",
        "library_service:is_in_watchlist",
        "routes:toggle_watchlist",
    ],
    "Bảo mật": [
        "routes:check_csrf",
        "routes:_safe_next_url",
        "routes:login_required",
        "routes:admin_required",
    ],
    "Đổi mật khẩu": [
        "auth_service:validate_password_change",
        "auth_service:validate_new_password",
        "auth_service:change_password",
        "routes:change_password",
    ],
    "Quên mật khẩu": [
        "auth_service:request_password_reset",
        "auth_service:reset_password",
        "auth_service:is_reset_token_valid",
        "auth_service:find_user_by_reset_token",
        "auth_service:create_reset_token",
        "routes:forgot_password",
        "routes:reset_password",
    ],
}

# Vài test case trỏ thẳng vào một hàm cụ thể thay vì cả module.
CASE_FUNCTIONS: dict[str, str] = {
    "TC-REG-16": "routes:check_csrf",
    "TC-LOG-10": "routes:admin_required",
    "TC-LOG-11": "routes:login_required",
    "TC-LOG-12": "routes:admin_required",
    "TC-SEC-01": "routes:check_csrf",
    "TC-SEC-02": "routes:_safe_next_url",
    "TC-SEC-03": "routes:login_required",
    "TC-SEC-04": "routes:admin_required",
    "TC-PWD-07": "auth_service:change_password",
    "TC-PWD-08": "auth_service:change_password",
    "TC-FPW-05": "auth_service:request_password_reset",
    "TC-FPW-06": "auth_service:reset_password",
    "TC-FPW-07": "auth_service:reset_password",
}


@dataclass
class FunctionInfo:
    key: str            # ví dụ "auth_service:validate_registration"
    name: str
    path: Path
    rel_path: str
    lineno: int
    end_lineno: int
    decorators: list[str]
    source: str
    complexity: int
    conditions: int

    @property
    def label(self) -> str:
        return f"{self.name}()  ·  {self.path.name}:{self.lineno}-{self.end_lineno}"


def _estimate_complexity(node: ast.AST) -> int:
    """Độ phức tạp McCabe V(G) = 1 + số điểm quyết định (dùng cho basis path)."""
    score = 1
    for child in ast.walk(node):
        if isinstance(child, (ast.If, ast.For, ast.AsyncFor, ast.While, ast.IfExp, ast.ExceptHandler)):
            score += 1
        elif isinstance(child, ast.comprehension):
            score += 1 + len(child.ifs)
        elif hasattr(ast, "match_case") and isinstance(child, getattr(ast, "match_case")):
            score += 1
    return score


def _count_conditions(node: ast.AST) -> int:
    """Số điều kiện con (các vế and/or) — dùng khi thiết kế test condition coverage."""
    total = 0
    for child in ast.walk(node):
        if isinstance(child, ast.BoolOp):
            total += max(0, len(child.values) - 1)
    return total


def _decorator_text(node: ast.AST) -> str:
    try:
        return ast.unparse(node)
    except Exception:  # noqa: BLE001
        return "?"


def load_functions() -> dict[str, FunctionInfo]:
    """Quét toàn bộ file nguồn và trả về map key -> FunctionInfo."""
    functions: dict[str, FunctionInfo] = {}
    for path in SOURCE_FILES:
        if not path.exists():
            continue
        text = path.read_text(encoding="utf-8")
        lines = text.splitlines()
        try:
            tree = ast.parse(text)
        except SyntaxError:
            continue
        module_name = path.stem
        rel_path = path.relative_to(APP_DIR).as_posix()

        for node in ast.walk(tree):
            if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                continue
            start = node.lineno
            if node.decorator_list:
                start = min(start, *(item.lineno for item in node.decorator_list))
            end = getattr(node, "end_lineno", node.lineno) or node.lineno
            key = f"{module_name}:{node.name}"
            functions[key] = FunctionInfo(
                key=key,
                name=node.name,
                path=path,
                rel_path=rel_path,
                lineno=start,
                end_lineno=end,
                decorators=[_decorator_text(item) for item in node.decorator_list],
                source="\n".join(lines[start - 1:end]),
                complexity=_estimate_complexity(node),
                conditions=_count_conditions(node),
            )
    return functions


def functions_for_module(module: str, functions: dict[str, FunctionInfo]) -> list[FunctionInfo]:
    keys = MODULE_FUNCTIONS.get(module, [])
    return [functions[key] for key in keys if key in functions]


def functions_for_case(tc_id: str, module: str, functions: dict[str, FunctionInfo]) -> list[FunctionInfo]:
    """Trả về danh sách hàm liên quan; hàm của test case cụ thể đứng đầu."""
    available = functions_for_module(module, functions)
    override_key = CASE_FUNCTIONS.get(tc_id)
    if override_key and override_key in functions:
        main = functions[override_key]
        return [main] + [item for item in available if item.key != override_key]
    return available
