#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CineExcel - Công cụ KIỂM THỬ HỘP ĐEN (black-box) có trình duyệt nhúng.

Cách dùng
---------
Nháy đúp `run_blackbox.bat` (hoặc: python blackbox_tool.py).

1. Tool tự khởi động app CineExcel trên cổng 5056 với bản sao database tạm
   (không đụng tới data/database.xlsx thật).
2. Chọn file Excel test case (mặc định: test-cases-blackbox.xlsx).
   File có các cột: Mã | Module | Mô tả | input | output | trạng thái
3. Chọn một test case rồi bấm "Chạy test case", hoặc "Chạy tất cả".
4. Tool thao tác trực tiếp trên web app đang hiển thị trong khung trình duyệt
   bên phải: gõ từng ký tự vào ô nhập, chọn option, bấm nút - người dùng nhìn
   thấy từng bước. Sau đó tool so khớp với cột `output`, ghi PASS/FAIL vào cột
   `trạng thái` trong file Excel.

Cột `input` là JSON: {"page": "/login", "steps": [ ... ]}
    - {"action": "fill",   "selector": "input[name=email]", "value": "..."}
    - {"action": "select", "selector": "select[name=genre]", "value": "Hài"}
    - {"action": "click",  "selector": "form button[type=submit]"}
    - {"action": "goto",   "value": "/profile"}
    - {"action": "sleep",  "value": 500}

Cột `output` là JSON điều kiện mong đợi:
    {"url_contains": "/login", "url_not_contains": "/register",
     "text": ["..."], "text_any": ["..."], "not_text": ["..."]}

Trước mỗi test case, database tạm được chép lại từ file gốc và cookie được
xoá sạch, nên chạy đi chạy lại nhiều lần vẫn cho cùng kết quả.
"""

from __future__ import annotations

import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request
from pathlib import Path

from PySide6.QtCore import QEventLoop, QTimer, QUrl, Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)
from PySide6.QtWebEngineWidgets import QWebEngineView

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from blackbox_engine import (  # noqa: E402
    BlackboxCase,
    clear_statuses,
    evaluate,
    load_cases,
    update_status,
)

REPO_ROOT = HERE.parent.parent
APP_DIR = REPO_ROOT / "cineexcel-movie-app"
DB_SOURCE = APP_DIR / "data" / "database.xlsx"
DEFAULT_EXCEL = HERE / "test-cases-blackbox.xlsx"

PORT = 5056
BASE_URL = f"http://127.0.0.1:{PORT}"

GREEN = "#22c55e"
RED = "#ef4444"
AMBER = "#f59e0b"
MUTED = "#9aa4b2"

STYLE = """
QMainWindow, QWidget { background: #0f1117; color: #e6e8ee; font-family: 'Segoe UI'; font-size: 10pt; }
QLabel#title { font-size: 15pt; font-weight: 600; color: #ffffff; }
QLabel#fileLabel { color: #9aa4b2; }
QLabel#preview { color: #9aa4b2; background: #151922; border: 1px solid #262c38; border-radius: 8px; padding: 8px; }
QPushButton { background: #1f2430; color: #e6e8ee; border: 1px solid #2c3444; border-radius: 8px; padding: 8px 14px; }
QPushButton:hover { background: #2a3140; }
QPushButton:disabled { color: #5b6270; background: #171a21; }
QPushButton#runButton { background: #f97316; color: #14161c; border: none; font-weight: 600; }
QPushButton#runButton:hover { background: #fb923c; }
QPushButton#runButton:disabled { background: #4a3524; color: #8a7460; }
QPushButton#stopButton { background: #7f1d1d; color: #fecaca; border: none; }
QPushButton#stopButton:disabled { background: #2a1a1a; color: #6b4b4b; }
QTableWidget { background: #151922; alternate-background-color: #131720; gridline-color: #252b38;
               border: 1px solid #262c38; border-radius: 8px; selection-background-color: #2b3a55; }
QHeaderView::section { background: #1c2230; color: #cbd5e1; border: none; padding: 7px 8px; font-weight: 600; }
QPlainTextEdit { background: #0b0d12; color: #cbd5e1; border: 1px solid #262c38; border-radius: 8px;
                 font-family: Consolas; font-size: 9pt; }
QPlainTextEdit#logView { color: #9aa4b2; }
"""


def check_health(base_url: str = BASE_URL, timeout: float = 0.7) -> bool:
    try:
        with urllib.request.urlopen(base_url + "/health", timeout=timeout) as response:
            body = response.read().decode("utf-8", "replace")
            return response.status == 200 and '"ok"' in body
    except Exception:  # noqa: BLE001
        return False


def _port_listening(port: int, timeout: float = 0.3) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(timeout)
        return sock.connect_ex(("127.0.0.1", port)) == 0


def server_ready(port: int) -> bool:
    """Cổng có phải app CineExcel đang phản hồi đầy đủ (health + trang chủ)."""
    base = f"http://127.0.0.1:{port}"
    if not check_health(base, timeout=0.7):
        return False
    try:
        with urllib.request.urlopen(base + "/", timeout=2.0) as response:
            return response.status == 200
    except Exception:  # noqa: BLE001
        return False


class BlackboxWindow(QMainWindow):
    def __init__(self, excel_path: Path | None = None) -> None:
        super().__init__()
        self.setWindowTitle("CineExcel · Kiểm thử hộp đen (Black-box)")
        self.resize(1380, 850)

        self.base_url = BASE_URL
        self.excel_path = Path(excel_path) if excel_path else DEFAULT_EXCEL
        self.cases: list[BlackboxCase] = []
        self.running = False
        self.abort_requested = False

        self.app_process: subprocess.Popen | None = None
        self.temp_dir: str | None = None
        self.temp_db: Path | None = None

        self._build_ui()
        self.setStyleSheet(STYLE)
        self._load_excel(self.excel_path)
        self._set_app_status("● đang khởi động app…", AMBER)
        QTimer.singleShot(250, self._prepare_app)

    # ------------------------------------------------------------------
    # Giao diện
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(8)

        header = QHBoxLayout()
        title = QLabel("CineExcel · Kiểm thử hộp đen")
        title.setObjectName("title")
        header.addWidget(title)
        self.file_label = QLabel("")
        self.file_label.setObjectName("fileLabel")
        header.addSpacing(14)
        header.addWidget(self.file_label)
        header.addStretch(1)
        self.app_status = QLabel("● …")
        header.addWidget(self.app_status)
        root.addLayout(header)

        toolbar = QHBoxLayout()
        self.btn_choose = QPushButton("Chọn file Excel…")
        self.btn_choose.clicked.connect(self._choose_excel)
        toolbar.addWidget(self.btn_choose)

        self.btn_run = QPushButton("▶  Chạy test case")
        self.btn_run.setObjectName("runButton")
        self.btn_run.clicked.connect(self._run_selected)
        toolbar.addWidget(self.btn_run)

        self.btn_run_all = QPushButton("▶▶  Chạy tất cả")
        self.btn_run_all.clicked.connect(self._run_all)
        toolbar.addWidget(self.btn_run_all)

        self.btn_stop = QPushButton("⏹  Dừng")
        self.btn_stop.setObjectName("stopButton")
        self.btn_stop.setEnabled(False)
        self.btn_stop.clicked.connect(self._stop)
        toolbar.addWidget(self.btn_stop)

        toolbar.addSpacing(16)
        self.status_label = QLabel("Sẵn sàng")
        self.status_label.setStyleSheet(f"color: {MUTED};")
        toolbar.addWidget(self.status_label)
        toolbar.addStretch(1)
        self.stats_label = QLabel("0/0 PASS")
        self.stats_label.setStyleSheet(f"color: {MUTED};")
        toolbar.addWidget(self.stats_label)
        root.addLayout(toolbar)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setHandleWidth(8)

        left = QWidget()
        left_layout = QVBoxLayout(left)
        left_layout.setContentsMargins(0, 0, 0, 0)
        left_layout.setSpacing(6)

        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Mã", "Module", "Mô tả", "Trạng thái"])
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setWordWrap(False)
        header_view = self.table.horizontalHeader()
        header_view.setSectionResizeMode(0, QHeaderView.Interactive)
        header_view.setSectionResizeMode(1, QHeaderView.Interactive)
        header_view.setSectionResizeMode(2, QHeaderView.Stretch)
        header_view.setSectionResizeMode(3, QHeaderView.Interactive)
        self.table.setColumnWidth(0, 100)
        self.table.setColumnWidth(1, 122)
        self.table.setColumnWidth(3, 96)
        self.table.itemSelectionChanged.connect(self._on_select)
        left_layout.addWidget(self.table, 1)

        self.preview = QLabel("Chọn một test case để xem các bước thao tác.")
        self.preview.setObjectName("preview")
        self.preview.setWordWrap(True)
        self.preview.setMinimumHeight(92)
        left_layout.addWidget(self.preview)

        splitter.addWidget(left)

        self.view = QWebEngineView()
        self.view.setMinimumWidth(700)
        splitter.addWidget(self.view)
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([480, 880])
        root.addWidget(splitter, 1)

        self.log_view = QPlainTextEdit()
        self.log_view.setObjectName("logView")
        self.log_view.setReadOnly(True)
        self.log_view.setMaximumHeight(130)
        root.addWidget(self.log_view)

    # ------------------------------------------------------------------
    # Tiện ích hiển thị
    # ------------------------------------------------------------------
    def _set_app_status(self, text: str, color: str) -> None:
        self.app_status.setText(text)
        self.app_status.setStyleSheet(f"color: {color};")

    def _set_status_label(self, text: str, color: str = MUTED) -> None:
        self.status_label.setText(text)
        self.status_label.setStyleSheet(f"color: {color};")

    def _log(self, text: str, color: str | None = None) -> None:
        stamp = time.strftime("%H:%M:%S")
        prefix = f'<span style="color:#64748b">[{stamp}]</span> '
        body = f'<span style="color:{color}">{text}</span>' if color else text
        self.log_view.appendHtml(prefix + body)
        self.log_view.verticalScrollBar().setValue(self.log_view.verticalScrollBar().maximum())

    # ------------------------------------------------------------------
    # Nạp Excel
    # ------------------------------------------------------------------
    def _choose_excel(self) -> None:
        if self.running:
            return
        path, _ = QFileDialog.getOpenFileName(
            self, "Chọn file Excel test case", str(self.excel_path.parent), "Excel (*.xlsx)"
        )
        if path:
            self._load_excel(Path(path))

    def _load_excel(self, path: Path) -> None:
        try:
            cases, _note = load_cases(path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Không đọc được file Excel", str(exc))
            return
        self.excel_path = path
        self.cases = cases
        self.file_label.setText(f"{path.name} · {len(cases)} test case")
        self.table.setRowCount(0)
        self.table.setRowCount(len(cases))
        for index, case in enumerate(cases):
            self.table.setItem(index, 0, QTableWidgetItem(case.tc_id))
            self.table.setItem(index, 1, QTableWidgetItem(case.module))
            self.table.setItem(index, 2, QTableWidgetItem(case.title))
            status_item = QTableWidgetItem(case.status or "")
            status_item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(index, 3, status_item)
            self._paint_row(index, case.status)
        self._update_stats()
        self._log(f"Đã nạp {len(cases)} test case từ {path.name}", "#93c5fd")

    def _paint_row(self, index: int, status: str) -> None:
        item = self.table.item(index, 3)
        if item is None:
            return
        colors = {"PASS": ("#14361f", GREEN), "FAIL": ("#3b1414", "#fca5a5"), "đang chạy": ("#3a2a10", AMBER)}
        bg, fg = colors.get(status, ("transparent", "#e6e8ee"))
        from PySide6.QtGui import QColor

        item.setBackground(QColor(bg))
        item.setForeground(QColor(fg))

    def _on_select(self) -> None:
        row = self.table.currentRow()
        if row < 0 or row >= len(self.cases):
            return
        case = self.cases[row]
        if case.parse_error:
            self.preview.setText(f"⚠ {case.parse_error}")
            return
        expect = json.dumps(case.expect, ensure_ascii=False)
        action_names = ", ".join(str(step.get("action")) for step in case.steps)
        self.preview.setText(
            f"<b>Trang:</b> {case.page} &nbsp;·&nbsp; <b>Các bước:</b> {action_names}\n"
            f"<b>Mong đợi:</b> {expect}"
        )

    def _update_stats(self) -> None:
        passed = sum(1 for case in self.cases if case.status == "PASS")
        failed = sum(1 for case in self.cases if case.status == "FAIL")
        self.stats_label.setText(f"{passed}/{len(self.cases)} PASS · {failed} FAIL")
        color = GREEN if self.cases and passed == len(self.cases) else (RED if failed else MUTED)
        self.stats_label.setStyleSheet(f"color: {color};")

    # ------------------------------------------------------------------
    # Khởi động app tạm
    # ------------------------------------------------------------------
    def _prepare_app(self) -> None:
        # Chọn cổng: nếu có app CineExcel đang trả 200 đầy đủ ở 5056..5067 thì
        # dùng lại; nếu không thì lấy cổng trống đầu tiên và tự khởi động app.
        port = None
        for candidate in range(PORT, PORT + 12):
            if server_ready(candidate):
                self.base_url = f"http://127.0.0.1:{candidate}"
                self._set_app_status(f"● App đang chạy · {self.base_url}", GREEN)
                self._log(f"Đã có app chạy sẵn ở {self.base_url}", "#93c5fd")
                return
            if not _port_listening(candidate):
                port = candidate
                break

        if port is None:
            self._set_app_status("● hết cổng trống 5056–5067", RED)
            self._log(
                "Các cổng 5056–5067 đều bận. Hãy đóng bớt tiến trình python cũ rồi mở lại tool.",
                RED,
            )
            return

        self.base_url = f"http://127.0.0.1:{port}"
        if not DB_SOURCE.exists():
            self._set_app_status("● không thấy database", RED)
            self._log(f"Không thấy database gốc: {DB_SOURCE}", RED)
            return

        try:
            self.temp_dir = tempfile.mkdtemp(prefix="cineexcel-blackbox-")
            self.temp_db = Path(self.temp_dir) / "database.xlsx"
            shutil.copy2(DB_SOURCE, self.temp_db)

            python_exe = APP_DIR / ".venv" / "Scripts" / "python.exe"
            if not python_exe.exists():
                python_exe = Path(sys.executable)

            env = os.environ.copy()
            env["PORT"] = str(port)
            env["CINEEXCEL_DATABASE"] = str(self.temp_db)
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

            deadline = time.time() + 40
            while time.time() < deadline:
                if check_health(self.base_url):
                    break
                if self.app_process.poll() is not None:
                    break
                QApplication.processEvents()
                time.sleep(0.15)

            if check_health(self.base_url):
                self._set_app_status(f"● App demo (DB tạm) · {self.base_url}", GREEN)
                self._log(f"Đã khởi động app ở {self.base_url} với database tạm", "#93c5fd")
            else:
                self._set_app_status("● khởi động app thất bại", RED)
                self._log("Không khởi động được app. Kiểm tra cineexcel-movie-app/.venv", RED)
        except Exception as exc:  # noqa: BLE001
            self._set_app_status("● khởi động app thất bại", RED)
            self._log(f"Lỗi khởi động app: {exc}", RED)

    def _terminate_app(self) -> None:
        """Tắt cả cây tiến trình app (venv python.exe sinh thêm tiến trình con)."""
        proc = self.app_process
        self.app_process = None
        if proc is None or proc.poll() is not None:
            return
        if os.name == "nt":
            try:
                subprocess.run(
                    ["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                    capture_output=True,
                    timeout=10,
                )
            except Exception:  # noqa: BLE001
                pass
        if proc.poll() is None:
            try:
                proc.terminate()
            except Exception:  # noqa: BLE001
                pass

    def _reset_database(self) -> None:
        if self.temp_db and DB_SOURCE.exists():
            try:
                shutil.copy2(DB_SOURCE, self.temp_db)
            except OSError as exc:
                self._log(f"Không đặt lại được database tạm: {exc}", AMBER)

    # ------------------------------------------------------------------
    # Điều khiển trình duyệt nhúng
    # ------------------------------------------------------------------
    def _wait_ms(self, ms: int) -> None:
        loop = QEventLoop()
        QTimer.singleShot(ms, loop.quit)
        loop.exec()

    def _run_js(self, code: str, timeout_ms: int = 3000):
        loop = QEventLoop()
        state: dict = {"value": None}

        def callback(value):
            state["value"] = value
            loop.quit()

        QTimer.singleShot(timeout_ms, loop.quit)
        self.view.page().runJavaScript(code, callback)
        loop.exec()
        return state["value"]

    def _wait_js_true(self, expression: str, timeout_ms: int) -> bool:
        loop = QEventLoop()
        state = {"ok": False}
        timer = QTimer()
        timer.setInterval(80)

        def poll() -> None:
            def callback(value):
                if value:
                    state["ok"] = True
                    loop.quit()

            self.view.page().runJavaScript(expression, callback)

        timer.timeout.connect(poll)
        timer.start()
        poll()
        QTimer.singleShot(timeout_ms, loop.quit)
        loop.exec()
        timer.stop()
        return state["ok"]

    def _load(self, url: str, timeout_ms: int = 12000) -> bool:
        loop = QEventLoop()
        state = {"ok": None}

        def on_finished(ok: bool) -> None:
            state["ok"] = ok
            loop.quit()

        self.view.loadFinished.connect(on_finished)
        timer = QTimer()
        timer.setSingleShot(True)
        timer.timeout.connect(loop.quit)
        timer.start(timeout_ms)
        self.view.load(QUrl(url))
        loop.exec()
        timer.stop()
        try:
            self.view.loadFinished.disconnect(on_finished)
        except (RuntimeError, TypeError):
            pass
        return bool(state["ok"])

    def _wait_navigation(self, timeout_ms: int) -> bool:
        loop = QEventLoop()
        state = {"ok": False}

        def on_finished(ok: bool) -> None:
            state["ok"] = ok
            loop.quit()

        self.view.loadFinished.connect(on_finished)
        timer = QTimer()
        timer.setSingleShot(True)
        timer.timeout.connect(loop.quit)
        timer.start(timeout_ms)
        loop.exec()
        timer.stop()
        try:
            self.view.loadFinished.disconnect(on_finished)
        except (RuntimeError, TypeError):
            pass
        return state["ok"]

    def _exists(self, selector: str) -> bool:
        return bool(self._run_js(f"!!document.querySelector({json.dumps(selector, ensure_ascii=False)})"))

    # ------------------------------------------------------------------
    # Các action
    # ------------------------------------------------------------------
    def _do_fill(self, selector: str, value: str) -> tuple[bool, str]:
        if not self._exists(selector):
            return False, f"không tìm thấy phần tử {selector}"
        js = f"""(function() {{
  window.__bb_done = false; window.__bb_err = "";
  var sel = {json.dumps(selector, ensure_ascii=False)};
  var text = {json.dumps(value, ensure_ascii=False)};
  var el = document.querySelector(sel);
  if (!el) {{ window.__bb_err = "không tìm thấy phần tử " + sel; window.__bb_done = true; return "ERR"; }}
  el.scrollIntoView({{block: "center"}});
  el.focus();
  var prevOutline = el.style.outline, prevOffset = el.style.outlineOffset;
  el.style.outline = "3px solid #f97316"; el.style.outlineOffset = "2px";
  el.value = "";
  var i = 0;
  function tick() {{
    if (i < text.length) {{
      el.value += text.charAt(i); i += 1;
      el.dispatchEvent(new Event("input", {{bubbles: true}}));
      setTimeout(tick, 26);
      return;
    }}
    setTimeout(function() {{
      el.style.outline = prevOutline; el.style.outlineOffset = prevOffset;
      window.__bb_done = true;
    }}, 120);
  }}
  tick();
  return "OK";
}})();"""
        first = self._run_js(js, 3000)
        if first != "OK":
            error = self._run_js("window.__bb_err", 1000) or "không xác định"
            return False, str(error)
        done = self._wait_js_true("window.__bb_done === true", 12000)
        if not done:
            return False, "quá thời gian chờ gõ dữ liệu"
        error = self._run_js("window.__bb_err", 1000)
        self._wait_ms(90)
        return (not error), str(error or "")

    def _do_select(self, selector: str, value: str) -> tuple[bool, str]:
        if not self._exists(selector):
            return False, f"không tìm thấy phần tử {selector}"
        js = f"""(function() {{
  var sel = {json.dumps(selector, ensure_ascii=False)};
  var val = {json.dumps(value, ensure_ascii=False)};
  var el = document.querySelector(sel);
  el.scrollIntoView({{block: "center"}});
  el.focus();
  el.style.outline = "3px solid #f97316"; el.style.outlineOffset = "2px";
  el.value = val;
  el.dispatchEvent(new Event("input", {{bubbles: true}}));
  el.dispatchEvent(new Event("change", {{bubbles: true}}));
  return "OK";
}})();"""
        self._run_js(js, 1500)
        self._wait_navigation(4000)
        self._wait_ms(120)
        return True, ""

    def _do_click(self, selector: str) -> tuple[bool, str]:
        if not self._exists(selector):
            return False, f"không tìm thấy phần tử {selector}"
        js = f"""(function() {{
  var el = document.querySelector({json.dumps(selector, ensure_ascii=False)});
  el.scrollIntoView({{block: "center"}});
  el.style.outline = "3px solid #f97316"; el.style.outlineOffset = "2px";
  setTimeout(function() {{ el.click(); }}, 170);
  return "OK";
}})();"""
        self._run_js(js, 1500)
        self._wait_navigation(4500)
        self._wait_ms(140)
        return True, ""

    def _collect_page(self) -> dict:
        raw = self._run_js(
            "JSON.stringify({url: location.href, title: document.title, "
            "text: document.body ? document.body.innerText : ''})",
            3000,
        )
        try:
            data = json.loads(raw)
            return {
                "url": str(data.get("url") or ""),
                "title": str(data.get("title") or ""),
                "text": str(data.get("text") or ""),
            }
        except Exception:  # noqa: BLE001
            return {"url": self.view.url().toString(), "title": "", "text": ""}

    # ------------------------------------------------------------------
    # Thực thi test case
    # ------------------------------------------------------------------
    def _execute_case(self, case: BlackboxCase) -> tuple[str, str]:
        if case.parse_error:
            return "FAIL", case.parse_error

        # phiên mới + database sạch cho từng test case
        self.view.page().profile().cookieStore().deleteAllCookies()
        self._wait_ms(180)
        self._reset_database()

        if not self._load(self.base_url + case.page):
            return "FAIL", f"không tải được trang {case.page}"

        for index, step in enumerate(case.steps, start=1):
            if self.abort_requested:
                return "FAIL", "đã dừng theo yêu cầu"
            action = str(step.get("action", "")).lower()
            selector = str(step.get("selector", ""))
            value = step.get("value", "")

            if action == "fill":
                ok, error = self._do_fill(selector, str(value))
                if not ok:
                    return "FAIL", f"bước {index} (gõ vào {selector}): {error}"
            elif action == "select":
                ok, error = self._do_select(selector, str(value))
                if not ok:
                    return "FAIL", f"bước {index} (chọn {selector}): {error}"
            elif action == "click":
                ok, error = self._do_click(selector)
                if not ok:
                    return "FAIL", f"bước {index} (bấm {selector}): {error}"
            elif action == "goto":
                if not self._load(self.base_url + str(value)):
                    return "FAIL", f"bước {index}: không mở được {value}"
            elif action == "sleep":
                self._wait_ms(int(value or 300))

        self._wait_ms(260)
        page = self._collect_page()
        passed, reason = evaluate(case.expect, page)
        return ("PASS" if passed else "FAIL"), reason

    def _save_status(self, case: BlackboxCase, status: str) -> None:
        try:
            update_status(self.excel_path, case.sheet_name, case.row, case.status_col, status)
        except PermissionError:
            self._log(
                "Không ghi được vào file Excel: file bị khoá và không điều khiển được Excel đang mở. "
                "Hãy đóng Excel rồi chạy lại.",
                AMBER,
            )
        except Exception as exc:  # noqa: BLE001
            self._log(f"Không ghi được trạng thái vào Excel: {exc}", AMBER)

    # ------------------------------------------------------------------
    # Nút điều khiển
    # ------------------------------------------------------------------
    def _run_selected(self) -> None:
        if self.running:
            return
        row = self.table.currentRow()
        if row < 0 or row >= len(self.cases):
            QMessageBox.information(self, "Chưa chọn test case", "Hãy chọn một test case trong bảng bên trái.")
            return
        self._run_cases([self.cases[row]])

    def _run_all(self) -> None:
        if self.running:
            return
        if not self.cases:
            QMessageBox.information(self, "Chưa có test case", "Hãy chọn file Excel test case trước.")
            return
        self._run_cases(list(self.cases))

    def _stop(self) -> None:
        if self.running:
            self.abort_requested = True
            self._set_status_label("Đang dừng sau bước hiện tại…", AMBER)

    def _run_cases(self, cases: list[BlackboxCase]) -> None:
        if self.running or not cases:
            return
        if not check_health(self.base_url):
            QMessageBox.warning(
                self, "App chưa chạy",
                f"Không thấy app ở {self.base_url}. Chờ vài giây để tool khởi động app rồi thử lại.",
            )
            return

        self.running = True
        self.abort_requested = False
        self.btn_run.setEnabled(False)
        self.btn_run_all.setEnabled(False)
        self.btn_stop.setEnabled(True)

        # Mỗi lần chạy: xoá kết quả cũ (trong Excel + trên bảng) rồi mới ghi kết quả mới.
        self._clear_statuses(cases)

        try:
            for case in cases:
                if self.abort_requested:
                    break
                index = self.cases.index(case)
                self.table.selectRow(index)
                self.table.scrollToItem(self.table.item(index, 0))
                self._set_status_label(f"Đang chạy {case.tc_id}: {case.title}", "#93c5fd")
                self._set_row_status(index, "đang chạy")
                self._log(f"▶ {case.tc_id} · {case.title}", "#93c5fd")
                QApplication.processEvents()

                status, reason = self._execute_case(case)
                case.status = status
                self._set_row_status(index, status)
                self._save_status(case, status)
                color = GREEN if status == "PASS" else RED
                self._log(f"   {status} — {reason}", color)
                self._update_stats()
                QApplication.processEvents()
        finally:
            self.running = False
            self.btn_run.setEnabled(True)
            self.btn_run_all.setEnabled(True)
            self.btn_stop.setEnabled(False)
            self._set_status_label("Sẵn sàng")

    def _set_row_status(self, index: int, status: str) -> None:
        item = self.table.item(index, 3)
        if item is not None:
            item.setText(status)
            self._paint_row(index, status)

    def _clear_statuses(self, cases: list[BlackboxCase]) -> None:
        """Xoá trạng thái cũ trước khi chạy để lần chạy mới ghi đè hoàn toàn."""
        for case in cases:
            case.status = ""
            index = self.cases.index(case)
            self._set_row_status(index, "")
        self._update_stats()

        groups: dict[tuple[str, int], list[int]] = {}
        for case in cases:
            groups.setdefault((case.sheet_name, case.status_col), []).append(case.row)
        try:
            for (sheet_name, col), rows in groups.items():
                clear_statuses(self.excel_path, sheet_name, rows, col)
        except PermissionError:
            self._log(
                "Không xoá được trạng thái cũ trong Excel: file bị khoá và không điều khiển được "
                "Excel đang mở. Hãy đóng Excel rồi chạy lại.",
                AMBER,
            )
        except Exception as exc:  # noqa: BLE001
            self._log(f"Không xoá được trạng thái cũ trong Excel: {exc}", AMBER)

    # ------------------------------------------------------------------
    def closeEvent(self, event) -> None:  # noqa: N802
        self._terminate_app()
        if self.temp_dir:
            time.sleep(0.2)
            shutil.rmtree(self.temp_dir, ignore_errors=True)
            self.temp_dir = None
        super().closeEvent(event)


def main() -> int:
    app = QApplication(sys.argv)
    excel = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    window = BlackboxWindow(excel)
    window.showMaximized()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
