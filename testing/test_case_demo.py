"""Giao diện demo bộ test case CineExcel.

Chạy:
    run_demo.bat
hoặc
    ..\\cineexcel-movie-app\\.venv\\Scripts\\python.exe test_case_demo.py

Cửa sổ gồm 3 phần:
  - Trái : cây test case nhóm theo module (chọn để xem chi tiết, double-click để chạy)
  - Phải : chi tiết test case + kết quả lần chạy gần nhất
  - Dưới : nút chạy và nhật ký
"""

from __future__ import annotations

import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from test_case_runner import (
    DEFAULT_EXCEL,
    Result,
    TestCase,
    check_app,
    export_results,
    load_workbook_data,
    run_case,
)

HERE = Path(__file__).resolve().parent
APP_DIR = (HERE.parent / "cineexcel-movie-app").resolve()

BG = "#0f1117"
PANEL = "#171a21"
PANEL_ALT = "#1f232c"
FG = "#e6e8ee"
MUTED = "#9aa4b2"
ACCENT = "#f97316"
GREEN = "#22c55e"
RED = "#ef4444"
AMBER = "#f59e0b"
BORDER = "#2a2f3a"


class DemoApp:
    def __init__(self, root: tk.Tk, excel_path: Path) -> None:
        self.root = root
        self.excel_path = excel_path
        self.cases: list[TestCase] = []
        self.config: dict[str, str] = {}
        self.case_by_id: dict[str, TestCase] = {}
        self.results: dict[str, Result] = {}
        self.queue: queue.Queue = queue.Queue()
        self.app_process: subprocess.Popen | None = None
        self.temp_dir: str | None = None
        self.running = False
        self.worker_thread: threading.Thread | None = None
        self._closing = False

        self.root.title("CineExcel · Test Case Demo")
        self.root.geometry("1360x860")
        self.root.minsize(1120, 720)
        self.root.configure(bg=BG)
        self._setup_style()

        self._build_ui()
        self._load_excel(excel_path)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(100, self._drain_queue)
        self.root.after(400, self._auto_prepare_app)

    # ------------------------------------------------------------------
    # Giao diện
    # ------------------------------------------------------------------
    def _setup_style(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(".", background=BG, foreground=FG, font=("Segoe UI", 10))
        style.configure("TFrame", background=BG)
        style.configure("Panel.TFrame", background=PANEL)
        style.configure("TLabel", background=BG, foreground=FG)
        style.configure("Muted.TLabel", background=PANEL, foreground=MUTED, font=("Segoe UI", 9))
        style.configure("Title.TLabel", background=BG, foreground=FG, font=("Segoe UI Semibold", 15))
        style.configure("Stat.TLabel", background=PANEL, foreground=FG, font=("Segoe UI", 10))
        style.configure(
            "Treeview",
            background=PANEL, fieldbackground=PANEL, foreground=FG,
            rowheight=26, borderwidth=0, font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background=PANEL_ALT, foreground=MUTED, relief="flat",
            font=("Segoe UI Semibold", 9),
        )
        style.map("Treeview", background=[("selected", "#2b3a55")], foreground=[("selected", "#ffffff")])
        style.map("Treeview.Heading", background=[("active", PANEL_ALT)])
        style.configure("TButton", background=PANEL_ALT, foreground=FG, borderwidth=0, focusthickness=0, padding=(12, 7))
        style.map("TButton", background=[("active", "#2c3140"), ("disabled", "#1a1d24")],
                  foreground=[("disabled", "#5b6270")])
        style.configure("Accent.TButton", background=ACCENT, foreground="#111318", font=("Segoe UI Semibold", 10))
        style.map("Accent.TButton", background=[("active", "#fb923c"), ("disabled", "#4a3524")],
                  foreground=[("disabled", "#8a7460")])
        style.configure("TEntry", fieldbackground=PANEL_ALT, foreground=FG, borderwidth=0, insertcolor=FG)
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TPanedwindow", background=BG)
        style.configure("Sash", sashwidth=6, background=BG)

    def _build_ui(self) -> None:
        header = ttk.Frame(self.root, padding=(18, 14, 18, 8))
        header.pack(fill="x")
        ttk.Label(header, text="CineExcel · Kiểm thử hộp trắng", style="Title.TLabel").pack(side="left")
        self.file_label = ttk.Label(header, text="", style="Muted.TLabel")
        self.file_label.pack(side="left", padx=(16, 0))
        ttk.Button(header, text="Chọn file Excel…", command=self._choose_excel).pack(side="right")

        bar = ttk.Frame(self.root, padding=(18, 0, 18, 10))
        bar.pack(fill="x")
        ttk.Label(bar, text="Địa chỉ app").pack(side="left")
        self.base_var = tk.StringVar(value="http://127.0.0.1:5055")
        entry = ttk.Entry(bar, textvariable=self.base_var, width=34)
        entry.pack(side="left", padx=(8, 8))
        self.status_label = ttk.Label(bar, text="● chưa kiểm tra", foreground=MUTED)
        self.status_label.pack(side="left", padx=(0, 12))
        ttk.Button(bar, text="Kiểm tra", command=self._check_app_status).pack(side="left")
        self.start_button = ttk.Button(bar, text="Khởi động app (DB tạm)", command=self._start_temp_app)
        self.start_button.pack(side="left", padx=(8, 0))
        ttk.Button(bar, text="Mở trong trình duyệt", command=self._open_browser).pack(side="left", padx=(8, 0))

        middle = ttk.Panedwindow(self.root, orient="horizontal")
        middle.pack(fill="both", expand=True, padx=18, pady=(0, 8))

        left = ttk.Frame(middle, style="Panel.TFrame")
        middle.add(left, weight=2)
        self.tree = ttk.Treeview(left, columns=("result", "time"), show="tree headings", selectmode="browse")
        self.tree.heading("#0", text="Module / Test case", anchor="w")
        self.tree.heading("result", text="Kết quả", anchor="center")
        self.tree.heading("time", text="Giây", anchor="center")
        self.tree.column("#0", width=330, minwidth=240)
        self.tree.column("result", width=88, anchor="center", stretch=False)
        self.tree.column("time", width=56, anchor="center", stretch=False)
        self.tree.tag_configure("PASS", foreground=GREEN)
        self.tree.tag_configure("FAIL", foreground=RED)
        self.tree.tag_configure("ERROR", foreground=AMBER)
        self.tree.tag_configure("module", foreground=FG, font=("Segoe UI Semibold", 9))
        scroll = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Double-1>", self._on_double_click)

        right = ttk.Frame(middle, style="Panel.TFrame")
        middle.add(right, weight=3)
        self.detail = tk.Text(
            right, wrap="word", bg=PANEL, fg=FG, relief="flat", borderwidth=0,
            font=("Segoe UI", 10), padx=16, pady=14, spacing1=2, spacing3=2,
        )
        self.detail.pack(fill="both", expand=True)
        self.detail.tag_configure("h1", foreground=FG, font=("Segoe UI Semibold", 14), spacing3=6)
        self.detail.tag_configure("h2", foreground=ACCENT, font=("Segoe UI Semibold", 9), spacing1=10)
        self.detail.tag_configure("body", foreground=FG)
        self.detail.tag_configure("muted", foreground=MUTED)
        self.detail.tag_configure("ok", foreground=GREEN, font=("Segoe UI Semibold", 11))
        self.detail.tag_configure("bad", foreground=RED, font=("Segoe UI Semibold", 11))
        self.detail.tag_configure("warn", foreground=AMBER, font=("Segoe UI Semibold", 11))
        self.detail.configure(state="disabled")

        footer = ttk.Frame(self.root, padding=(18, 0, 18, 12))
        footer.pack(fill="x")
        self.run_button = ttk.Button(footer, text="▶  Chạy test case", style="Accent.TButton", command=self._run_selected)
        self.run_button.pack(side="left")
        self.run_module_button = ttk.Button(footer, text="Chạy cả module", command=self._run_module)
        self.run_module_button.pack(side="left", padx=(8, 0))
        self.run_all_button = ttk.Button(footer, text="Chạy tất cả", command=self._run_all)
        self.run_all_button.pack(side="left", padx=(8, 0))
        self.export_button = ttk.Button(footer, text="Xuất kết quả Excel", command=self._export)
        self.export_button.pack(side="left", padx=(8, 0))
        self.stats_label = ttk.Label(footer, text="0/0 PASS", foreground=MUTED)
        self.stats_label.pack(side="right")

        log_frame = ttk.Frame(self.root, style="Panel.TFrame")
        log_frame.pack(fill="x", padx=18, pady=(0, 16))
        self.log = tk.Text(
            log_frame, height=7, bg="#0b0d12", fg=MUTED, relief="flat", borderwidth=0,
            font=("Consolas", 9), padx=12, pady=8,
        )
        self.log.pack(fill="both", expand=True)
        for tag, color in (("pass", GREEN), ("fail", RED), ("error", AMBER), ("info", MUTED), ("accent", ACCENT)):
            self.log.tag_configure(tag, foreground=color)
        self.log.configure(state="disabled")

    # ------------------------------------------------------------------
    # Nạp dữ liệu
    # ------------------------------------------------------------------
    def _load_excel(self, path: Path) -> None:
        try:
            self.cases, self.config = load_workbook_data(path)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Không đọc được file Excel", str(exc))
            return
        self.excel_path = path
        self.case_by_id = {case.tc_id: case for case in self.cases}
        self.results.clear()
        self.file_label.configure(text=f"{path.name} · {len(self.cases)} test case")
        if self.config.get("base_url"):
            self.base_var.set(self.config["base_url"])
        self._populate_tree()
        self._show_module_summary(None)
        self._log(f"Đã nạp {len(self.cases)} test case từ {path.name}", "accent")

    def _populate_tree(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        modules: list[str] = []
        for case in self.cases:
            if case.module not in modules:
                modules.append(case.module)
        for module in modules:
            count = sum(1 for case in self.cases if case.module == module)
            node = self.tree.insert("", "end", iid=f"mod::{module}", text=f"  {module}  ({count})", open=True, tags=("module",))
            for case in self.cases:
                if case.module == module:
                    self.tree.insert(node, "end", iid=case.tc_id, text=f"{case.tc_id}  {case.name}", values=("", ""))

    def _current_case(self) -> TestCase | None:
        selection = self.tree.selection()
        if not selection:
            return None
        return self.case_by_id.get(selection[0])

    def _current_module(self) -> str | None:
        selection = self.tree.selection()
        if not selection:
            return None
        item = selection[0]
        if item.startswith("mod::"):
            return item[5:]
        case = self.case_by_id.get(item)
        return case.module if case else None

    # ------------------------------------------------------------------
    # Hiển thị chi tiết
    # ------------------------------------------------------------------
    def _write(self, chunks: list[tuple[str, str]]) -> None:
        self.detail.configure(state="normal")
        self.detail.delete("1.0", "end")
        for text, tag in chunks:
            self.detail.insert("end", text, tag)
        self.detail.configure(state="disabled")

    def _show_module_summary(self, module: str | None) -> None:
        modules: list[str] = []
        for case in self.cases:
            if case.module not in modules:
                modules.append(case.module)
        lines: list[tuple[str, str]] = [("Chọn một test case ở cột bên trái\n", "h1")]
        lines.append(("Bộ test case hiện có\n", "h2"))
        for name in modules:
            group = [case for case in self.cases if case.module == name]
            passed = sum(1 for case in group if self.results.get(case.tc_id, Result(case.tc_id, name, "")).passed)
            lines.append((f"  {name}: {len(group)} test case", "body"))
            lines.append((f"   → đã PASS {passed}/{len(group)}\n", "muted"))
        lines.append(("\nCách dùng\n", "h2"))
        lines.append((
            "1. Bấm “Khởi động app (DB tạm)” để chạy app với bản sao database,\n"
            "   tránh làm bẩn file Excel thật.\n"
            "2. Chọn test case → bấm “Chạy test case” (hoặc double-click).\n"
            "3. Kết quả PASS/FAIL hiện ngay trên cây và ở khung bên phải.\n"
            "4. “Xuất kết quả Excel” để nộp kèm báo cáo.\n",
            "muted",
        ))
        self._write(lines)

    def _show_case(self, case: TestCase) -> None:
        lines: list[tuple[str, str]] = [
            (f"{case.tc_id}  ·  {case.module}\n", "h2"),
            (f"{case.name}\n", "h1"),
        ]
        meta = " · ".join(part for part in (case.loai, case.ky_thuat, f"ưu tiên {case.uu_tien}" if case.uu_tien else "") if part)
        if meta:
            lines.append((meta + "\n", "muted"))

        sections = [
            ("Điều kiện trước", case.tien_dk),
            ("Dữ liệu đầu vào", case.dau_vao),
            ("Các bước thực hiện", case.buoc),
            ("Kết quả mong đợi", case.mong_doi),
            ("Yêu cầu kỹ thuật", self._technical_note(case)),
            ("Ghi chú hộp trắng", case.ghi_chu),
        ]
        for title, value in sections:
            if value:
                lines.append((title + "\n", "h2"))
                lines.append((value.strip() + "\n", "body"))

        result = self.results.get(case.tc_id)
        if result:
            lines.append(("\nKết quả lần chạy gần nhất\n", "h2"))
            tag = {"PASS": "ok", "FAIL": "bad", "ERROR": "warn"}.get(result.status, "muted")
            label = {"PASS": "PASS", "FAIL": "FAIL", "ERROR": "ERROR"}.get(result.status, result.status)
            lines.append((f"{label}  ·  {result.elapsed:.2f}s\n", tag))
            if result.http_status is not None:
                lines.append((f"HTTP {result.http_status}  ·  {result.url}\n", "muted"))
            if result.message:
                lines.append((result.message + "\n", "body"))
            if result.actual_messages:
                lines.append(("\nThông báo app thực tế trả về:\n", "h2"))
                for message in result.actual_messages[:5]:
                    lines.append((f"  • {message}\n", "muted"))

        self._write(lines)

    def _technical_note(self, case: TestCase) -> str:
        parts = [f"{case.session or 'none'}"]
        parts.append(f"{case.method} {case.path}")
        parts.append(f"mong đợi HTTP {case.expect_status}")
        if case.expect_text:
            parts.append(f"có chuỗi “{case.expect_text}”")
        if case.expect_text_any:
            parts.append("có một trong: " + ", ".join(f"“{x}”" for x in case.expect_text_any.split("||")))
        if case.expect_not_text:
            parts.append(f"không có chuỗi “{case.expect_not_text}”")
        return " · ".join(parts)

    # ------------------------------------------------------------------
    # Sự kiện
    # ------------------------------------------------------------------
    def _on_select(self, _event=None) -> None:
        case = self._current_case()
        if case:
            self._show_case(case)
        else:
            self._show_module_summary(self._current_module())

    def _on_double_click(self, _event=None) -> None:
        if self._current_case():
            self._run_selected()

    def _choose_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Chọn file test case",
            initialdir=str(self.excel_path.parent),
            filetypes=[("Excel", "*.xlsx"), ("Tất cả", "*.*")],
        )
        if path:
            self._load_excel(Path(path))

    # ------------------------------------------------------------------
    # Chạy test
    # ------------------------------------------------------------------
    def _set_running(self, running: bool) -> None:
        self.running = running
        state = "disabled" if running else "normal"
        for button in (self.run_button, self.run_module_button, self.run_all_button, self.export_button, self.start_button):
            button.configure(state=state)
        self.root.configure(cursor="watch" if running else "")

    def _run_selected(self) -> None:
        case = self._current_case()
        if not case:
            messagebox.showinfo("Chưa chọn test case", "Hãy chọn một test case ở cột bên trái trước.")
            return
        self._run_cases([case])

    def _run_module(self) -> None:
        module = self._current_module()
        if not module:
            messagebox.showinfo("Chưa chọn module", "Hãy chọn một test case hoặc module ở cột bên trái.")
            return
        selected = [case for case in self.cases if case.module == module]
        self._run_cases(selected)

    def _run_all(self) -> None:
        self._run_cases(list(self.cases))

    def _run_cases(self, cases: list[TestCase]) -> None:
        if self.running:
            return
        base_url = self.base_var.get().strip()
        if not check_app(base_url):
            messagebox.showwarning(
                "App chưa chạy",
                f"Không thấy app ở {base_url}.\nBấm “Khởi động app (DB tạm)” rồi thử lại.",
            )
            return
        self._set_running(True)
        self._log(f"Bắt đầu chạy {len(cases)} test case…", "accent")
        for case in cases:
            self._set_row(case.tc_id, "…", "", "module")

        def worker() -> None:
            for case in cases:
                if self._closing:
                    break
                self.queue.put(("start", case.tc_id))
                result = run_case(case, base_url, self.config)
                self.queue.put(("result", result))

        self.worker_thread = threading.Thread(target=worker, daemon=True)
        self.worker_thread.start()

    def _drain_queue(self) -> None:
        finished = 0
        while True:
            try:
                kind, payload = self.queue.get_nowait()
            except queue.Empty:
                break
            if kind == "start":
                self._set_row(payload, "đang chạy", "", None)
            elif kind == "result":
                result: Result = payload
                self.results[result.tc_id] = result
                self._set_row(result.tc_id, result.status, f"{result.elapsed:.2f}", result.status)
                self._log_result(result)
                finished += 1
            elif kind == "set_base":
                self.base_var.set(payload)
            elif kind == "status":
                text, color = payload
                self.status_label.configure(text=text, foreground=color)
            elif kind == "log":
                text, tag = payload
                self._log(text, tag)
            elif kind == "stopped":
                self.start_button.configure(state="normal")
        if finished:
            self._update_stats()
            current = self._current_case()
            if current:
                self._show_case(current)
        worker_alive = bool(self.worker_thread and self.worker_thread.is_alive())
        if self.running and not worker_alive and self.queue.empty():
            self._set_running(False)
        self.root.after(120, self._drain_queue)

    def _set_row(self, tc_id: str, result: str, elapsed: str, tag: str | None) -> None:
        if not self.tree.exists(tc_id):
            return
        self.tree.item(tc_id, values=(result, elapsed), tags=(tag,) if tag else ())

    def _update_stats(self) -> None:
        total = len(self.results)
        passed = sum(1 for result in self.results.values() if result.passed)
        color = GREEN if total and passed == total else (RED if total else MUTED)
        self.stats_label.configure(text=f"{passed}/{total} PASS", foreground=color)

    def _log(self, text: str, tag: str = "info") -> None:
        self.log.configure(state="normal")
        self.log.insert("end", f"[{time.strftime('%H:%M:%S')}] {text}\n", tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _log_result(self, result: Result) -> None:
        if result.status == "PASS":
            self._log(f"PASS  {result.tc_id}  {result.name}  ({result.elapsed:.2f}s)", "pass")
        elif result.status == "FAIL":
            self._log(f"FAIL  {result.tc_id}  {result.name}", "fail")
            self._log(f"      {result.message}", "fail")
        elif result.status == "ERROR":
            self._log(f"ERROR {result.tc_id}  {result.message}", "error")
        else:
            self._log(f"SKIP  {result.tc_id}  {result.name}", "info")

    # ------------------------------------------------------------------
    # Quản lý app demo
    # ------------------------------------------------------------------
    def _check_app_status(self) -> None:
        base_url = self.base_var.get().strip()

        def worker() -> None:
            ok = check_app(base_url)
            self.queue.put((
                "status",
                ("● app đang chạy", GREEN) if ok else ("● không kết nối được", RED),
            ))
            self.queue.put(("log", (f"Kiểm tra {base_url}: " + ("OK" if ok else "KHÔNG phản hồi"), "info")))

        threading.Thread(target=worker, daemon=True).start()

    def _auto_prepare_app(self) -> None:
        base_url = self.base_var.get().strip()
        if check_app(base_url):
            self.status_label.configure(text="● app đang chạy", foreground=GREEN)
            self._log(f"App đã chạy sẵn ở {base_url}", "info")
            return
        self._start_temp_app()

    def _start_temp_app(self) -> None:
        base_url = self.base_var.get().strip()
        if check_app(base_url):
            self.status_label.configure(text="● app đang chạy", foreground=GREEN)
            return
        self.start_button.configure(state="disabled")
        self.status_label.configure(text="● đang khởi động…", foreground=AMBER)

        def worker() -> None:
            try:
                port = self.config.get("demo_port", "5055") or "5055"
                db_config = self.config.get("database_path") or ""
                db_source = (HERE / db_config).resolve() if db_config else APP_DIR / "data" / "database.xlsx"
                if not db_source.exists():
                    raise FileNotFoundError(f"Không thấy database: {db_source}")

                self.temp_dir = tempfile.mkdtemp(prefix="cineexcel-demo-")
                shutil.copy2(db_source, Path(self.temp_dir) / "database.xlsx")

                python_exe = APP_DIR / ".venv" / "Scripts" / "python.exe"
                if not python_exe.exists():
                    python_exe = Path(sys.executable)

                env = os.environ.copy()
                env["PORT"] = port
                env["CINEEXCEL_DATABASE"] = str(Path(self.temp_dir) / "database.xlsx")
                env["PYTHONIOENCODING"] = "utf-8"
                flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)

                self.app_process = subprocess.Popen(
                    [str(python_exe), "app.py"],
                    cwd=str(APP_DIR),
                    env=env,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    creationflags=flags,
                )
                target = f"http://127.0.0.1:{port}"
                for _ in range(60):
                    if check_app(target, timeout=1.0):
                        break
                    if self.app_process.poll() is not None:
                        raise RuntimeError("Tiến trình app thoát ngay khi khởi động.")
                    time.sleep(0.5)
                else:
                    raise TimeoutError("App không phản hồi sau 30 giây.")

                self.queue.put(("set_base", target))
                self.queue.put(("status", (f"● app demo (DB tạm) · {target}", GREEN)))
                self.queue.put(("log", (f"Đã khởi động app với database tạm ở {target}", "accent")))
            except Exception as exc:  # noqa: BLE001
                self.queue.put(("status", ("● khởi động thất bại", RED)))
                self.queue.put(("log", (f"Lỗi khởi động app: {exc}", "error")))
            finally:
                self.queue.put(("stopped", None))

        threading.Thread(target=worker, daemon=True).start()

    def _open_browser(self) -> None:
        base_url = self.base_var.get().strip()
        if not check_app(base_url):
            messagebox.showinfo("App chưa chạy", "Hãy khởi động app trước.")
            return
        webbrowser.open(base_url)

    # ------------------------------------------------------------------
    # Xuất kết quả
    # ------------------------------------------------------------------
    def _export(self) -> None:
        if not self.results:
            messagebox.showinfo("Chưa có kết quả", "Hãy chạy ít nhất một test case trước.")
            return
        default_name = f"ket-qua-{time.strftime('%Y%m%d-%H%M%S')}.xlsx"
        path = filedialog.asksaveasfilename(
            title="Lưu kết quả",
            initialdir=str(HERE),
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        ordered = [self.results[case.tc_id] for case in self.cases if case.tc_id in self.results]
        export_results(ordered, path)
        self._log(f"Đã xuất kết quả: {path}", "accent")
        messagebox.showinfo("Đã xuất", f"Đã lưu kết quả vào:\n{path}")

    # ------------------------------------------------------------------
    def _on_close(self) -> None:
        self._closing = True
        if self.app_process and self.app_process.poll() is None:
            self.app_process.terminate()
        if self.temp_dir:
            shutil.rmtree(self.temp_dir, ignore_errors=True)
        self.root.destroy()


def main() -> None:
    excel = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_EXCEL
    root = tk.Tk()
    DemoApp(root, excel)
    root.mainloop()


if __name__ == "__main__":
    main()
