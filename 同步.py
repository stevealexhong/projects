# -*- coding: utf-8 -*-
"""
通用 Git 仓库同步工具 · Git Repo Sync（带 GUI）
=================================================
把任意本地 Git 仓库（以本地为蓝本）同步到它的远程仓库。

功能：
- 选择本地 Git 仓库，读取分支、最新提交、远程地址、上游与工作区状态
- 一键同步：git add -A → 有改动时自动提交 → git fetch → git push
- 支持以本地为蓝本（--force-with-lease）覆盖远程，或普通快进推送
- 自动记住最近使用的仓库路径
- 实时显示本机网络速度与到 GitHub 的 TCP 延迟


依赖
    pip install PyQt5
运行
    python git_repo_sync.py
"""

import os
import socket
import subprocess
import sys
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional
from urllib.parse import urlparse

try:
    from PyQt5.QtCore import QPointF, QRectF, Qt, QSettings, QUrl, pyqtSignal
    from PyQt5.QtGui import (
        QBrush, QColor, QDesktopServices, QFont,
        QLinearGradient, QPainter, QPen,
        QRadialGradient, QTextCursor, QTextOption,
    )
    from PyQt5.QtWidgets import (
        QApplication, QCheckBox, QFileDialog, QFrame, QHBoxLayout,
        QInputDialog, QLabel, QLineEdit, QMainWindow, QMessageBox,
        QPlainTextEdit, QProgressBar, QPushButton, QSizePolicy,
        QVBoxLayout, QWidget,
    )
except ImportError as _qt_import_err:
    raise SystemExit(
        "缺少依赖 PyQt5，请在命令行执行：\n"
        "    pip install PyQt5\n\n原始错误：" + repr(_qt_import_err)
    )


CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0

INK = "#2A2438"
INK_SOFT = "#5E5674"
INK_FAINT = "#8D85A3"
ACCENT = "#8B6FD4"
ACCENT_DEEP = "#6E52BE"


# ============================================================
# Git：通用读写辅助
# ============================================================
def run_git(root: Path, args: List[str], timeout: int = 30) -> subprocess.CompletedProcess:
    cmd = ["git", "-c", "core.quotepath=false", "-C", str(root)] + list(args)
    env = dict(os.environ)
    env.setdefault("GIT_TERMINAL_PROMPT", "0")
    return subprocess.run(
        cmd, capture_output=True, text=True, encoding="utf-8", errors="replace",
        timeout=timeout, creationflags=CREATE_NO_WINDOW, stdin=subprocess.DEVNULL, env=env,
    )


@dataclass
class GitState:
    ok: bool = False
    branch: str = ""
    commit: str = ""
    subject: str = ""
    dirty: int = 0
    ahead: int = 0
    behind: int = 0
    upstream: str = ""
    remote_url: str = ""
    error: str = ""


def read_git_state(root: Path) -> GitState:
    st = GitState()
    if root is None or not Path(root).exists():
        st.error = "路径不存在"
        return st
    try:
        probe = run_git(root, ["rev-parse", "--is-inside-work-tree"])
        if probe.returncode != 0 or probe.stdout.strip() != "true":
            st.error = "当前目录不是 Git 仓库"
            return st
        st.ok = True
        r = run_git(root, ["rev-parse", "--abbrev-ref", "HEAD"])
        st.branch = r.stdout.strip() or "main"
        r = run_git(root, ["log", "-1", "--format=%h%x1f%s"])
        if r.returncode == 0 and "\x1f" in r.stdout:
            st.commit, st.subject = r.stdout.strip().split("\x1f", 1)
        r = run_git(root, ["status", "--porcelain"])
        st.dirty = len([ln for ln in r.stdout.splitlines() if ln.strip()])
        r = run_git(root, ["remote", "get-url", "origin"])
        if r.returncode == 0:
            st.remote_url = r.stdout.strip()
        r = run_git(root, ["rev-parse", "--abbrev-ref", "--symbolic-full-name", "@{upstream}"])
        if r.returncode == 0 and r.stdout.strip():
            st.upstream = r.stdout.strip()
            r = run_git(root, ["rev-list", "--left-right", "--count", "HEAD...@{upstream}"])
            if r.returncode == 0:
                parts = r.stdout.split()
                if len(parts) == 2:
                    st.ahead, st.behind = int(parts[0]), int(parts[1])
    except FileNotFoundError:
        st.ok = False
        st.error = "未检测到 Git，请先安装 Git"
    except Exception as exc:
        st.ok = False
        st.error = "Git 状态读取失败：{}".format(exc)
    return st


def remote_web_url(url: str) -> str:
    """把 git 远程地址转换为可在浏览器打开的网页地址（失败返回空串）。"""
    if not url:
        return ""
    u = url.strip()
    if u.endswith(".git"):
        u = u[:-4]
    if u.startswith("git@"):
        host, _, path = u[4:].partition(":")
        if host and path:
            return "https://{}/{}".format(host, path)
    if u.startswith(("http://", "https://")):
        return u
    if u.startswith("ssh://"):
        try:
            parsed = urlparse(u)
            if parsed.hostname:
                return "https://{}/{}".format(parsed.hostname, parsed.path.lstrip("/"))
        except Exception:
            pass
    return ""


# ============================================================
# 网络监控
# ============================================================
def _fmt_speed(bps: float) -> str:
    v = max(0.0, float(bps or 0.0))
    if v < 1024.0:
        return "{:.0f} B/s".format(v)
    v /= 1024.0
    if v < 1024.0:
        return "{:.1f} KB/s".format(v)
    v /= 1024.0
    if v < 100.0:
        return "{:.1f} MB/s".format(v)
    return "{:.0f} MB/s".format(v)


def _linux_net_sample():
    recv = sent = 0
    with open("/proc/net/dev", "r", encoding="utf-8", errors="replace") as f:
        for line in f.readlines()[2:]:
            parts = line.split()
            if len(parts) >= 10:
                try:
                    recv += int(parts[1])
                    sent += int(parts[9])
                except ValueError:
                    pass
    return recv, sent


def _mac_net_sample():
    out = subprocess.run(
        ["netstat", "-ib"], capture_output=True, text=True,
        timeout=10, creationflags=CREATE_NO_WINDOW,
    ).stdout
    recv = sent = 0
    for line in out.splitlines()[1:]:
        parts = line.split()
        if len(parts) >= 10 and "<Link#" in parts[2]:
            try:
                recv += int(parts[6])
                sent += int(parts[9])
            except ValueError:
                pass
    return recv, sent


class SpeedMonitor(threading.Thread):
    def __init__(self, signal):
        super().__init__(daemon=True)
        self._signal = signal
        self._stop_event = threading.Event()
        self._proc: Optional[subprocess.Popen] = None

    def stop(self):
        self._stop_event.set()
        proc = self._proc
        if proc is not None:
            try:
                proc.terminate()
            except Exception:
                pass

    def run(self):
        try:
            if os.name == "nt":
                self._run_windows()
            elif sys.platform == "darwin":
                self._sample_loop(_mac_net_sample)
            else:
                self._sample_loop(_linux_net_sample)
        except Exception:
            pass

    def _run_windows(self):
        script = (
            "$ErrorActionPreference='SilentlyContinue';"
            "while($true){"
            "$r=0;$s=0;"
            "Get-NetAdapterStatistics | ForEach-Object { $r += $_.ReceivedBytes; $s += $_.SentBytes };"
            "[Console]::Out.WriteLine(('{0} {1}' -f $r,$s));"
            "[Console]::Out.Flush();"
            "Start-Sleep -Milliseconds 1000"
            "}"
        )
        self._proc = subprocess.Popen(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
            stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
            text=True, bufsize=1, creationflags=CREATE_NO_WINDOW,
        )
        prev_t = None
        prev_val = None
        stream = self._proc.stdout
        try:
            while not self._stop_event.is_set() and stream is not None:
                line = stream.readline()
                if not line:
                    break
                parts = line.split()
                if len(parts) != 2:
                    continue
                try:
                    recv, sent = int(parts[0]), int(parts[1])
                except ValueError:
                    continue
                now = time.monotonic()
                if prev_t is not None and now > prev_t:
                    dt = now - prev_t
                    dr = max(0, recv - prev_val[0])
                    ds = max(0, sent - prev_val[1])
                    self._signal.emit(dr / dt, ds / dt)
                prev_t = now
                prev_val = (recv, sent)
        except Exception:
            pass

    def _sample_loop(self, sample_fn):
        prev_t = None
        prev_val = None
        while not self._stop_event.is_set():
            try:
                recv, sent = sample_fn()
            except Exception:
                self._stop_event.wait(1.0)
                continue
            now = time.monotonic()
            if prev_t is not None and now > prev_t:
                dt = now - prev_t
                dr = max(0, recv - prev_val[0])
                ds = max(0, sent - prev_val[1])
                self._signal.emit(dr / dt, ds / dt)
            prev_t = now
            prev_val = (recv, sent)
            self._stop_event.wait(1.0)


class LatencyMonitor(threading.Thread):
    def __init__(self, signal, interval: float = 4.0, timeout: float = 1.5):
        super().__init__(daemon=True)
        self._signal = signal
        self._interval = interval
        self._timeout = timeout
        self._stop_event = threading.Event()

    def stop(self):
        self._stop_event.set()

    def run(self):
        while not self._stop_event.is_set():
            ms: Optional[float] = None
            try:
                t0 = time.perf_counter()
                with socket.create_connection(("github.com", 443), timeout=self._timeout):
                    ms = (time.perf_counter() - t0) * 1000.0
            except Exception:
                ms = None
            self._signal.emit(ms)
            self._stop_event.wait(self._interval)


# ============================================================
# 图形界面组件
# ============================================================
def _paint_glass(p, rect, radius=26, fill_alpha=150, border_alpha=220):
    p.setPen(QPen(QColor(255, 255, 255, border_alpha), 1))
    p.setBrush(QColor(255, 255, 255, fill_alpha))
    p.drawRoundedRect(rect, radius, radius)


class BackgroundWidget(QWidget):
    def paintEvent(self, ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        r = QRectF(self.rect())
        g = QLinearGradient(r.topLeft(), r.bottomRight())
        g.setColorAt(0.00, QColor("#FBF9FE"))
        g.setColorAt(0.38, QColor("#F6F2FC"))
        g.setColorAt(1.00, QColor("#EDE6F9"))
        p.fillRect(r, QBrush(g))
        rg = QRadialGradient(QPointF(r.width() * 0.10, r.height() * 0.05),
                             max(r.width() * 0.62, 1))
        rg.setColorAt(0.0, QColor(183, 156, 240, 78))
        rg.setColorAt(1.0, QColor(183, 156, 240, 0))
        p.fillRect(r, QBrush(rg))
        rg2 = QRadialGradient(QPointF(r.width() * 0.92, r.height() * 0.14),
                              max(r.width() * 0.55, 1))
        rg2.setColorAt(0.0, QColor(139, 111, 212, 55))
        rg2.setColorAt(1.0, QColor(139, 111, 212, 0))
        p.fillRect(r, QBrush(rg2))
        p.end()


class GlassPanel(QFrame):
    def __init__(self, radius=26, fill_alpha=150, border_alpha=220, parent=None):
        super().__init__(parent)
        self._radius = radius
        self._fill_alpha = fill_alpha
        self._border_alpha = border_alpha
        self.setFrameShape(QFrame.NoFrame)
        self.setAttribute(Qt.WA_StyledBackground, False)

    def paintEvent(self, ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        r = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        _paint_glass(p, r, self._radius, self._fill_alpha, self._border_alpha)
        p.end()


def _clear_layout(layout):
    while layout.count():
        item = layout.takeAt(0)
        widget = item.widget()
        if widget is not None:
            widget.hide()
            widget.setParent(None)
            widget.deleteLater()


# ============================================================
# 主应用
# ============================================================
class App(QMainWindow):
    _progress_signal = pyqtSignal(int)
    _log_signal = pyqtSignal(str)
    _done_signal = pyqtSignal(bool, str)
    _speed_signal = pyqtSignal(float, float)
    _latency_signal = pyqtSignal(object)

    def __init__(self):
        super().__init__()
        self.setWindowTitle("通用 Git 同步 · Git Repo Sync")
        self.resize(1120, 900)
        self.setMinimumSize(1000, 820)

        self.root: Optional[Path] = None
        self.git_state = GitState()
        self.worker: Optional[threading.Thread] = None
        self._busy = False

        self.settings = QSettings("Steve_Alex", "GitRepoHub")
        self.recent_paths: List[str] = []

        self._net_down = 0.0
        self._net_up = 0.0
        self._net_ready = False
        self._latency_ms: Optional[float] = None
        self._latency_tried = False
        self._speed_monitor: Optional[SpeedMonitor] = None
        self._latency_monitor: Optional[LatencyMonitor] = None

        app = QApplication.instance()
        if app is not None:
            app.setStyleSheet(STYLE)

        self._progress_signal.connect(self._on_progress)
        self._log_signal.connect(self.log)
        self._done_signal.connect(self._on_sync_done)
        self._speed_signal.connect(self._on_speed)
        self._latency_signal.connect(self._on_latency)

        self._load_recent()
        self._build_ui()
        self._rebuild_recent_ui()
        self._start_monitors()
        self._auto_load_last()

    # ------------------------------------------------------------------
    # 界面
    # ------------------------------------------------------------------
    def _build_ui(self):
        backdrop = BackgroundWidget(self)
        self.setCentralWidget(backdrop)
        outer = QVBoxLayout(backdrop)
        outer.setContentsMargins(12, 8, 12, 10)
        outer.setSpacing(10)

        # ---------- 顶部栏 ----------
        header = GlassPanel(radius=20)
        header.setFixedHeight(58)
        hlay = QHBoxLayout(header)
        hlay.setContentsMargins(14, 6, 14, 6)
        hlay.setSpacing(10)
        logo = QLabel("Git")
        logo.setObjectName("Logo")
        logo.setFixedSize(34, 34)
        logo.setAlignment(Qt.AlignCenter)
        hlay.addWidget(logo)
        words = QVBoxLayout()
        words.setContentsMargins(0, 0, 0, 0)
        words.setSpacing(0)
        kicker = QLabel("STEVE_ALEX · GIT REPO SYNC")
        kicker.setObjectName("Kicker")
        title = QLabel("通用 Git 同步")
        title.setObjectName("AppTitle")
        words.addWidget(kicker)
        words.addWidget(title)
        hlay.addLayout(words)
        hlay.addStretch(1)

        self.net_label = QLabel("↓ —   ↑ —   ·   GitHub —")
        self.net_label.setObjectName("NavTag")
        self.net_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.net_label.setMinimumWidth(250)
        self.net_label.setToolTip("实时网络速度（下载 / 上传）与到 GitHub 的 TCP 连接延迟")
        hlay.addWidget(self.net_label)

        self.btn_refresh = QPushButton("刷新")
        self.btn_refresh.setObjectName("GhostCompact")
        self.btn_refresh.setCursor(Qt.PointingHandCursor)
        self.btn_refresh.setFixedHeight(32)
        self.btn_refresh.setMinimumWidth(64)
        self.btn_refresh.setToolTip("重新读取当前仓库状态")
        self.btn_refresh.clicked.connect(lambda: self.refresh_repo(update_log=True))
        hlay.addWidget(self.btn_refresh)
        outer.addWidget(header)

        # ---------- 路径选择 ----------
        path_panel = GlassPanel(radius=22)
        play = QVBoxLayout(path_panel)
        play.setContentsMargins(16, 12, 16, 12)
        play.setSpacing(8)

        prow = QHBoxLayout()
        prow.setContentsMargins(0, 0, 0, 0)
        prow.setSpacing(8)
        plabel = QLabel("本地仓库路径")
        plabel.setObjectName("CardTitle")
        plabel.setFixedWidth(96)
        prow.addWidget(plabel)
        self.path_edit = QLineEdit()
        self.path_edit.setObjectName("PathEdit")
        self.path_edit.setPlaceholderText("例如 D:\\Projects\\my-repo 或 /home/user/repo")
        self.path_edit.setClearButtonEnabled(True)
        self.path_edit.setFixedHeight(34)
        self.path_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.path_edit.returnPressed.connect(self.load_from_edit)
        prow.addWidget(self.path_edit, 1)
        self.btn_browse = QPushButton("浏览…")
        self.btn_browse.setObjectName("GhostCompact")
        self.btn_browse.setCursor(Qt.PointingHandCursor)
        self.btn_browse.setFixedHeight(34)
        self.btn_browse.setMinimumWidth(72)
        self.btn_browse.clicked.connect(self.browse_path)
        prow.addWidget(self.btn_browse)
        self.btn_load = QPushButton("读取状态")
        self.btn_load.setObjectName("PrimaryPill")
        self.btn_load.setCursor(Qt.PointingHandCursor)
        self.btn_load.setFixedHeight(34)
        self.btn_load.setMinimumWidth(96)
        self.btn_load.clicked.connect(self.load_from_edit)
        prow.addWidget(self.btn_load)
        play.addLayout(prow)

        recent_row = QHBoxLayout()
        recent_row.setContentsMargins(0, 0, 0, 0)
        recent_row.setSpacing(6)
        rhint = QLabel("最近")
        rhint.setObjectName("FieldHelp")
        rhint.setFixedWidth(32)
        recent_row.addWidget(rhint)
        self.recent_layout = QHBoxLayout()
        self.recent_layout.setContentsMargins(0, 0, 0, 0)
        self.recent_layout.setSpacing(6)
        recent_row.addLayout(self.recent_layout, 1)
        play.addLayout(recent_row)
        outer.addWidget(path_panel)

        # ---------- 仓库信息 ----------
        info_panel = GlassPanel(radius=22)
        info_panel.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        ilay = QVBoxLayout(info_panel)
        ilay.setContentsMargins(20, 14, 20, 14)
        ilay.setSpacing(8)

        trow = QHBoxLayout()
        trow.setContentsMargins(0, 0, 0, 0)
        t = QLabel("仓库状态")
        t.setObjectName("CardTitle")
        trow.addWidget(t)
        trow.addStretch(1)
        self.chip_status = QLabel("未读取")
        self.chip_status.setObjectName("ChipMuted")
        trow.addWidget(self.chip_status)
        ilay.addLayout(trow)

        grid = QHBoxLayout()
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setSpacing(22)

        col1 = QVBoxLayout()
        col1.setSpacing(6)
        self.branch_label = QLabel("分支：—")
        self.branch_label.setObjectName("InfoLabel")
        col1.addWidget(self.branch_label)
        self.commit_label = QLabel("最新提交：—")
        self.commit_label.setObjectName("InfoLabel")
        col1.addWidget(self.commit_label)
        self.subject_label = QLabel("—")
        self.subject_label.setObjectName("InfoSub")
        self.subject_label.setWordWrap(True)
        col1.addWidget(self.subject_label)
        col1.addStretch(1)
        grid.addLayout(col1, 1)

        col2 = QVBoxLayout()
        col2.setSpacing(6)
        self.upstream_label = QLabel("上游：—")
        self.upstream_label.setObjectName("InfoLabel")
        self.upstream_label.setWordWrap(True)
        col2.addWidget(self.upstream_label)
        self.ahead_label = QLabel("—")
        self.ahead_label.setObjectName("InfoSub")
        self.ahead_label.setWordWrap(True)
        col2.addWidget(self.ahead_label)
        self.dirty_label = QLabel("工作区：—")
        self.dirty_label.setObjectName("InfoLabel")
        col2.addWidget(self.dirty_label)
        col2.addStretch(1)
        grid.addLayout(col2, 1)

        col3 = QVBoxLayout()
        col3.setSpacing(6)
        self.remote_label = QLabel("远程：—")
        self.remote_label.setObjectName("InfoLabel")
        self.remote_label.setWordWrap(True)
        col3.addWidget(self.remote_label)
        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)
        self.btn_remote = QPushButton("更改远程")
        self.btn_remote.setObjectName("GhostCompact")
        self.btn_remote.setCursor(Qt.PointingHandCursor)
        self.btn_remote.setFixedHeight(30)
        self.btn_remote.setMinimumWidth(84)
        self.btn_remote.clicked.connect(self.edit_remote)
        btn_row.addWidget(self.btn_remote)
        self.btn_open_folder = QPushButton("打开文件夹")
        self.btn_open_folder.setObjectName("GhostCompact")
        self.btn_open_folder.setCursor(Qt.PointingHandCursor)
        self.btn_open_folder.setFixedHeight(30)
        self.btn_open_folder.setMinimumWidth(96)
        self.btn_open_folder.clicked.connect(self.open_repo_folder)
        btn_row.addWidget(self.btn_open_folder)
        self.btn_open_web = QPushButton("打开网页")
        self.btn_open_web.setObjectName("GhostCompact")
        self.btn_open_web.setCursor(Qt.PointingHandCursor)
        self.btn_open_web.setFixedHeight(30)
        self.btn_open_web.setMinimumWidth(84)
        self.btn_open_web.clicked.connect(self.open_remote_web)
        btn_row.addWidget(self.btn_open_web)
        btn_row.addStretch(1)
        col3.addLayout(btn_row)
        col3.addStretch(1)
        grid.addLayout(col3, 1)

        ilay.addLayout(grid)
        ilay.addStretch(1)
        outer.addWidget(info_panel, 1)

        # ---------- 同步设置 ----------
        sync_panel = GlassPanel(radius=22)
        slay = QVBoxLayout(sync_panel)
        slay.setContentsMargins(18, 12, 18, 12)
        slay.setSpacing(8)

        srow = QHBoxLayout()
        srow.setContentsMargins(0, 0, 0, 0)
        srow.setSpacing(10)
        stitle = QLabel("同步设置")
        stitle.setObjectName("CardTitle")
        srow.addWidget(stitle)
        self.force_check = QCheckBox("以本地为蓝本（覆盖远程）")
        self.force_check.setChecked(True)
        self.force_check.setCursor(Qt.PointingHandCursor)
        self.force_check.setToolTip(
            "勾选：先 git fetch，再用 --force-with-lease 推送，使远程与本地一致。\n"
            "不勾选：只做普通快进推送，远程有分叉时会被拒绝。")
        srow.addWidget(self.force_check)
        srow.addStretch(1)
        self.btn_sync = QPushButton("同步到远程")
        self.btn_sync.setObjectName("PrimaryWide")
        self.btn_sync.setCursor(Qt.PointingHandCursor)
        self.btn_sync.setFixedHeight(38)
        self.btn_sync.setMinimumWidth(150)
        self.btn_sync.clicked.connect(self.start_sync)
        srow.addWidget(self.btn_sync)
        slay.addLayout(srow)

        crow = QHBoxLayout()
        crow.setContentsMargins(0, 0, 0, 0)
        crow.setSpacing(8)
        clabel = QLabel("提交信息")
        clabel.setObjectName("FieldHelp")
        clabel.setFixedWidth(56)
        crow.addWidget(clabel)
        self.commit_edit = QLineEdit("同步")
        self.commit_edit.setObjectName("CommitEdit")
        self.commit_edit.setPlaceholderText("工作区有改动时自动提交使用的信息")
        self.commit_edit.setFixedHeight(34)
        self.commit_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        crow.addWidget(self.commit_edit, 1)
        slay.addLayout(crow)
        outer.addWidget(sync_panel)

        # ---------- 日志 ----------
        log_panel = GlassPanel(radius=22)
        llog = QVBoxLayout(log_panel)
        llog.setContentsMargins(18, 12, 18, 12)
        llog.setSpacing(6)

        self.progress = QProgressBar()
        self.progress.setObjectName("Progress")
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFixedHeight(6)
        llog.addWidget(self.progress)

        self.status_label = QLabel("就绪")
        self.status_label.setObjectName("StatusText")
        self.status_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.status_label.setMinimumHeight(18)
        llog.addWidget(self.status_label)

        self.log_text = QPlainTextEdit()
        self.log_text.setObjectName("LogText")
        self.log_text.setReadOnly(True)
        self.log_text.setFrameShape(QFrame.NoFrame)
        self.log_text.setWordWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        self.log_text.setPlaceholderText("等待开始…同步日志会显示在这里")
        self.log_text.setFont(QFont("Microsoft YaHei", 9))
        self.log_text.document().setDocumentMargin(10)
        self.log_text.viewport().setAutoFillBackground(False)
        pal = self.log_text.palette()
        pal.setColor(pal.Base, QColor(0, 0, 0, 0))
        self.log_text.setPalette(pal)
        self.log_text.setMinimumHeight(120)
        self.log_text.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        llog.addWidget(self.log_text, 1)
        log_panel.setMinimumHeight(170)
        outer.addWidget(log_panel)

    # ------------------------------------------------------------------
    # 历史记录
    # ------------------------------------------------------------------
    def _load_recent(self):
        raw = self.settings.value("recent_paths", "")
        if isinstance(raw, str) and raw:
            self.recent_paths = [s for s in raw.split("\n") if s.strip()]
        elif isinstance(raw, list):
            self.recent_paths = [str(s) for s in raw if s]
        else:
            self.recent_paths = []

    def _save_recent(self):
        self.settings.setValue("recent_paths", "\n".join(self.recent_paths))

    def _add_recent(self, path: Path):
        s = str(path.resolve())
        if s in self.recent_paths:
            self.recent_paths.remove(s)
        self.recent_paths.insert(0, s)
        self.recent_paths = self.recent_paths[:8]
        self._save_recent()
        self._rebuild_recent_ui()

    @staticmethod
    def _short_path(p: str) -> str:
        parts = Path(p).parts
        if len(parts) >= 2:
            return "…/" + parts[-2] + "/" + parts[-1]
        return p

    def _rebuild_recent_ui(self):
        _clear_layout(self.recent_layout)
        if not self.recent_paths:
            hint = QLabel("（暂无历史记录，选择一次仓库路径后会自动记住）")
            hint.setObjectName("FieldHelp")
            self.recent_layout.addWidget(hint)
            self.recent_layout.addStretch(1)
            return
        for p in self.recent_paths[:6]:
            label = self._short_path(p)
            if len(label) > 22:
                label = "…" + label[-20:]
            btn = QPushButton(label)
            btn.setObjectName("GhostCompact")
            btn.setCursor(Qt.PointingHandCursor)
            btn.setFixedHeight(26)
            btn.setMinimumWidth(60)
            btn.setToolTip(p)
            btn.clicked.connect(lambda checked=False, path=p: self._load_from_recent(path))
            self.recent_layout.addWidget(btn)
        self.recent_layout.addStretch(1)

    def _load_from_recent(self, path_str: str):
        self.path_edit.setText(path_str)
        self.load_repo(Path(path_str))

    # ------------------------------------------------------------------
    # 启动时恢复上次路径
    # ------------------------------------------------------------------
    def _auto_load_last(self):
        last = self.settings.value("last_path", "")
        if last and Path(last).is_dir():
            self.path_edit.setText(str(last))
            self.load_repo(Path(last), silent=True)
        else:
            self._set_empty_state("请选择或输入一个本地 Git 仓库路径")
            self.log("请选择或输入一个本地 Git 仓库路径，然后点击「读取状态」")

    # ------------------------------------------------------------------
    # 状态 UI
    # ------------------------------------------------------------------
    def _set_empty_state(self, msg: str):
        self.chip_status.setText("未读取")
        self.chip_status.setObjectName("ChipMuted")
        self._restyle(self.chip_status)
        self.branch_label.setText("分支：—")
        self.commit_label.setText("最新提交：—")
        self.subject_label.setText("—")
        self.upstream_label.setText("上游：—")
        self.ahead_label.setText("—")
        self.dirty_label.setText("工作区：—")
        self.remote_label.setText("远程：—")
        self.btn_sync.setEnabled(False)
        self.btn_remote.setEnabled(False)
        self.btn_open_folder.setEnabled(False)
        self.btn_open_web.setEnabled(False)
        self.set_status(msg)

    def _update_repo_ui(self):
        st = self.git_state
        if not st.ok:
            self.chip_status.setText("不可用")
            self.chip_status.setObjectName("ChipMuted")
            self._restyle(self.chip_status)
            self.branch_label.setText("分支：—")
            self.commit_label.setText("最新提交：—")
            self.subject_label.setText(st.error or "—")
            self.upstream_label.setText("上游：—")
            self.ahead_label.setText("—")
            self.dirty_label.setText("工作区：—")
            self.remote_label.setText("远程：—")
            self.btn_sync.setEnabled(False)
            self.btn_remote.setEnabled(False)
            self.btn_open_folder.setEnabled(self.root is not None and self.root.is_dir())
            self.btn_open_web.setEnabled(False)
            return

        self.chip_status.setText("Git 仓库")
        self.chip_status.setObjectName("Chip")
        self._restyle(self.chip_status)
        self.branch_label.setText("分支：" + (st.branch or "—"))
        self.commit_label.setText("最新提交：" + (st.commit or "—"))
        self.subject_label.setText(st.subject or "（无提交说明）")
        self.upstream_label.setText("上游：" + (st.upstream or "（未关联远程分支）"))
        if st.upstream:
            seg = []
            if st.ahead:
                seg.append("领先 {} 个提交".format(st.ahead))
            if st.behind:
                seg.append("落后 {} 个提交".format(st.behind))
            self.ahead_label.setText(" · ".join(seg) if seg else "与上游一致")
        else:
            self.ahead_label.setText("尚未关联 upstream，push 时将自动创建远程分支")
        self.dirty_label.setText(
            "工作区：{} 项改动未提交".format(st.dirty) if st.dirty else "工作区：干净")
        self.remote_label.setText("远程：" + (st.remote_url or "（未配置 origin）"))
        self.btn_sync.setEnabled(bool(st.remote_url))
        self.btn_remote.setEnabled(True)
        self.btn_open_folder.setEnabled(self.root is not None and self.root.is_dir())
        self.btn_open_web.setEnabled(bool(remote_web_url(st.remote_url)))

    @staticmethod
    def _restyle(widget):
        widget.style().unpolish(widget)
        widget.style().polish(widget)
        widget.update()

    @staticmethod
    def _git_summary(st: GitState) -> str:
        parts = []
        if st.dirty:
            parts.append("{} 项改动未提交".format(st.dirty))
        else:
            parts.append("工作区干净")
        if st.upstream:
            if st.ahead or st.behind:
                seg = []
                if st.ahead:
                    seg.append("领先 {}".format(st.ahead))
                if st.behind:
                    seg.append("落后 {}".format(st.behind))
                parts.append("{} 个提交（相对 {}）".format(" / ".join(seg), st.upstream))
            else:
                parts.append("与 {} 一致".format(st.upstream))
        else:
            parts.append("尚未关联远程分支")
        return "就绪 · " + " · ".join(parts)

    def log(self, text):
        self.log_text.appendPlainText(str(text))
        self.log_text.moveCursor(QTextCursor.End)
        bar = self.log_text.verticalScrollBar()
        bar.setValue(bar.maximum())

    def set_status(self, text):
        self.status_label.setText(text)

    def _on_progress(self, value):
        self.progress.setValue(int(value))

    # ------------------------------------------------------------------
    # 加载仓库
    # ------------------------------------------------------------------
    def browse_path(self):
        d = QFileDialog.getExistingDirectory(
            self, "选择本地 Git 仓库",
            self.path_edit.text() or str(Path.home()))
        if d:
            self.path_edit.setText(d)
            self.load_repo(Path(d))

    def load_from_edit(self):
        text = self.path_edit.text().strip()
        if not text:
            QMessageBox.information(self, "提示", "请先输入或选择一个本地 Git 仓库路径")
            return
        self.load_repo(Path(text))

    def load_repo(self, path: Path, silent=False):
        if self._busy:
            return
        try:
            path = path.expanduser().resolve()
        except Exception:
            pass
        if not path.exists() or not path.is_dir():
            if not silent:
                QMessageBox.warning(self, "路径无效", "目录不存在或不是文件夹：\n{}".format(path))
            return
        self.root = path
        self.path_edit.setText(str(path))
        self.settings.setValue("last_path", str(path))
        self.git_state = read_git_state(path)
        self._update_repo_ui()
        if self.git_state.ok:
            self._add_recent(path)
            self.set_status(self._git_summary(self.git_state))
            if not silent:
                self.log("读取仓库：{}".format(path))
                self.log("分支 {} · 最新提交 {} · {}".format(
                    self.git_state.branch, self.git_state.commit,
                    self.git_state.subject or "（无提交说明）"))
                if self.git_state.remote_url:
                    self.log("远程 origin：{}".format(self.git_state.remote_url))
                else:
                    self.log("提示：尚未配置 origin 远程地址，可点击「更改远程」进行设置")
        else:
            self.set_status(self.git_state.error or "不是 Git 仓库")
            if not silent:
                self.log("路径 {}：{}".format(path, self.git_state.error or "不是 Git 仓库"))

    def refresh_repo(self, update_log=False):
        if self._busy or self.root is None:
            return
        st = read_git_state(self.root)
        self.git_state = st
        self._update_repo_ui()
        if st.ok:
            self.set_status(self._git_summary(st))
            if update_log:
                self.log("仓库状态：" + self._git_summary(st))
        else:
            self.set_status(st.error or "Git 不可用")
            if update_log:
                self.log("仓库状态：" + (st.error or "Git 不可用"))

    # ------------------------------------------------------------------
    # 远程 / 文件夹 / 网页
    # ------------------------------------------------------------------
    def edit_remote(self):
        if not self.git_state.ok or self.root is None:
            return
        cur = self.git_state.remote_url
        url, ok = QInputDialog.getText(
            self, "设置 origin 远程地址",
            "请输入 origin 的地址（https://… 或 git@…）：",
            text=cur)
        if not ok:
            return
        url = (url or "").strip()
        if not url:
            QMessageBox.information(self, "提示", "地址不能为空")
            return
        args = ["remote", "set-url", "origin", url] if cur else ["remote", "add", "origin", url]
        r = run_git(self.root, args)
        if r.returncode != 0:
            QMessageBox.warning(self, "操作失败",
                                (r.stderr or r.stdout).strip() or "未知错误")
            return
        self.log(("已修改" if cur else "已添加") + " origin：" + url)
        self.refresh_repo(update_log=False)

    def open_repo_folder(self):
        if self.root is None or not self.root.is_dir():
            return
        ok = QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.root)))
        if not ok:
            QMessageBox.warning(self, "无法打开", "系统无法打开该文件夹")

    def open_remote_web(self):
        if not self.git_state.ok:
            return
        url = remote_web_url(self.git_state.remote_url)
        if not url:
            QMessageBox.information(
                self, "提示",
                "当前远程地址无法转换为网页地址：\n{}".format(self.git_state.remote_url))
            return
        QDesktopServices.openUrl(QUrl(url))

    # ------------------------------------------------------------------
    # 同步
    # ------------------------------------------------------------------
    def start_sync(self):
        if self._busy or self.root is None:
            return
        if self.worker is not None and self.worker.is_alive():
            return
        self.refresh_repo()
        if not self.git_state.ok:
            QMessageBox.warning(self, "无法同步",
                                self.git_state.error or "当前不是有效的 Git 仓库")
            return
        if not self.git_state.remote_url:
            QMessageBox.warning(self, "无法同步",
                                "尚未配置 origin 远程地址，请先点击「更改远程」。")
            return
        force = self.force_check.isChecked()
        commit_msg = self.commit_edit.text().strip() or "同步"
        if not self._confirm_sync(force):
            return
        self._busy = True
        self._set_busy(True)
        self.progress.setValue(0)
        self.set_status("正在同步 …")
        self.worker = threading.Thread(
            target=self._sync_worker, args=(force, commit_msg), daemon=True)
        self.worker.start()

    def _set_busy(self, busy: bool):
        self.btn_sync.setEnabled(not busy)
        self.btn_load.setEnabled(not busy)
        self.btn_browse.setEnabled(not busy)
        self.btn_refresh.setEnabled(not busy)
        self.btn_remote.setEnabled(not busy and self.git_state.ok)
        self.force_check.setEnabled(not busy)
        self.commit_edit.setEnabled(not busy)
        self.path_edit.setEnabled(not busy)

    def _confirm_sync(self, force: bool) -> bool:
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle("同步到远程")
        box.setText("以本地为蓝本，把当前仓库同步到远程 origin？")
        if force:
            detail = ("将执行：git add -A → 有改动时自动提交 → git fetch → "
                      "git push --force-with-lease。\n"
                      "远程分支上与本地不同的提交将被覆盖。")
        else:
            detail = ("将执行：git add -A → 有改动时自动提交 → git push（仅快进）。\n"
                      "如果远程有本地没有的提交，推送会被拒绝。")
        box.setInformativeText(detail)
        btn_yes = box.addButton("开始同步", QMessageBox.YesRole)
        btn_no = box.addButton("取消", QMessageBox.NoRole)
        box.setDefaultButton(btn_yes)
        box.setEscapeButton(btn_no)
        box.exec_()
        return box.clickedButton() is btn_yes

    def _sync_worker(self, force: bool, commit_msg: str):
        def emit_log(text):
            self._log_signal.emit(str(text))

        def emit_progress(value):
            self._progress_signal.emit(int(value))

        try:
            root = self.root
            emit_log("=" * 42)
            emit_log("[1/5] 检查仓库 …")

            r = run_git(root, ["remote", "get-url", "origin"])
            if r.returncode != 0:
                raise RuntimeError("未配置 origin 远程仓库：" + (r.stderr or r.stdout).strip())

            r = run_git(root, ["rev-parse", "--abbrev-ref", "HEAD"])
            branch = r.stdout.strip()
            if r.returncode != 0 or not branch or branch == "HEAD":
                raise RuntimeError("当前处于游离 HEAD 或还没有提交，请先切换到分支后再同步。")

            r = run_git(root, ["rev-parse", "--verify", "HEAD"])
            if r.returncode != 0:
                raise RuntimeError("仓库还没有任何提交，无法推送。")
            emit_progress(15)

            emit_log("[2/5] 暂存所有本地改动（git add -A）")
            r = run_git(root, ["add", "-A"])
            if r.returncode != 0:
                raise RuntimeError((r.stderr or r.stdout).strip() or "git add 失败")
            emit_progress(30)

            r = run_git(root, ["status", "--porcelain"])
            porcelain = (r.stdout or "").strip()
            if porcelain:
                lines = porcelain.splitlines()
                emit_log("[3/5] 发现本地改动，提交 …")
                for line in lines[:20]:
                    emit_log("    " + line)
                if len(lines) > 20:
                    emit_log("    … 共 {} 项".format(len(lines)))
                r = run_git(root, ["commit", "-m", commit_msg])
                out = "\n".join(x for x in [r.stdout.strip(), r.stderr.strip()] if x)
                if r.returncode != 0:
                    raise RuntimeError(out or "git commit 失败")
                if out:
                    emit_log("    " + out.splitlines()[0])
            else:
                emit_log("[3/5] 工作区干净，无需提交")
            emit_progress(50)

            if force:
                emit_log("[4/5] 拉取远程引用（git fetch origin）")
                r = run_git(root, ["fetch", "origin"], timeout=180)
                out = "\n".join(x for x in [r.stdout.strip(), r.stderr.strip()] if x)
                if r.returncode != 0:
                    raise RuntimeError("git fetch 失败：" + (out or "请检查网络与远程凭据"))
                if out:
                    for line in out.splitlines():
                        emit_log("    " + line)
                emit_log("    以本地为蓝本推送（git push --force-with-lease）")
                push_args = ["push", "--force-with-lease", "origin",
                             "HEAD:refs/heads/{}".format(branch)]
            else:
                emit_log("[4/5] 推送到 origin/{}（普通快进推送）".format(branch))
                push_args = ["push", "origin", "HEAD:refs/heads/{}".format(branch)]

            emit_progress(65)
            r = run_git(root, push_args, timeout=240)
            out = "\n".join(x for x in [r.stdout.strip(), r.stderr.strip()] if x)
            if r.returncode != 0:
                if (not force) and any(k in out.lower() for k in
                                       ("rejected", "non-fast-forward", "fetch first")):
                    raise RuntimeError(
                        "远程仓库有本地没有的提交，普通推送被拒绝。\n"
                        "如需以本地为准，请勾选「以本地为蓝本（覆盖远程）」后再同步。")
                raise RuntimeError(out or "git push 失败（请检查网络、远程地址与凭据）")
            for line in out.splitlines():
                emit_log("    " + line)
            emit_progress(90)

            emit_log("[5/5] 校验同步结果 …")
            head = run_git(root, ["rev-parse", "HEAD"]).stdout.strip()
            r = run_git(root, ["ls-remote", "origin", "refs/heads/{}".format(branch)], timeout=120)
            remote_line = (r.stdout or "").strip().splitlines()
            remote_head = remote_line[0].split()[0] if remote_line else ""
            if r.returncode != 0 or remote_head != head:
                raise RuntimeError("推送命令已返回，但远程分支与本地 HEAD 不一致；请点击「刷新」后重试。")
            short = head[:7]
            emit_progress(100)
            emit_log("同步完成 ✓  origin/{}  →  {}（以本地为蓝本）".format(branch, short))
            self._done_signal.emit(True, "origin/{} 已同步到 {}".format(branch, short))
        except Exception as exc:
            emit_log("同步失败：" + str(exc))
            self._done_signal.emit(False, str(exc))

    def _on_sync_done(self, ok: bool, info: str):
        self._busy = False
        self._set_busy(False)
        self.refresh_repo()
        if ok:
            self.progress.setValue(100)
            web = remote_web_url(self.git_state.remote_url)
            if web and self._ask_open_web(info, web):
                QDesktopServices.openUrl(QUrl(web))
        else:
            self.progress.setValue(0)
            QMessageBox.critical(self, "同步失败", info)

    def _ask_open_web(self, info: str, web_url: str) -> bool:
        box = QMessageBox(QMessageBox.Question, "同步完成",
                          "已推送：{}\n\n是否在浏览器中打开远程仓库查看？\n{}".format(info, web_url),
                          QMessageBox.NoButton, self)
        btn_yes = box.addButton("打开网页", QMessageBox.YesRole)
        btn_no = box.addButton("暂不打开", QMessageBox.NoRole)
        box.setDefaultButton(btn_yes)
        box.setEscapeButton(btn_no)
        box.exec_()
        return box.clickedButton() is btn_yes

    # ------------------------------------------------------------------
    # 网络监控
    # ------------------------------------------------------------------
    def _start_monitors(self):
        self._speed_monitor = SpeedMonitor(self._speed_signal)
        self._speed_monitor.start()
        self._latency_monitor = LatencyMonitor(self._latency_signal)
        self._latency_monitor.start()
        self._refresh_net_label()

    def _on_speed(self, down: float, up: float):
        self._net_down = down
        self._net_up = up
        self._net_ready = True
        self._refresh_net_label()

    def _on_latency(self, ms):
        self._latency_tried = True
        self._latency_ms = ms
        self._refresh_net_label()

    def _refresh_net_label(self):
        down = _fmt_speed(self._net_down) if self._net_ready else "—"
        up = _fmt_speed(self._net_up) if self._net_ready else "—"
        if not self._latency_tried:
            lat = "GitHub —"
        elif self._latency_ms is None:
            lat = "GitHub 超时"
        else:
            lat = "GitHub {:.0f} ms".format(self._latency_ms)
        self.net_label.setText("↓ {}   ↑ {}   ·   {}".format(down, up, lat))

    def closeEvent(self, event):
        for mon in (self._speed_monitor, self._latency_monitor):
            try:
                if mon is not None:
                    mon.stop()
            except Exception:
                pass
        super().closeEvent(event)


# ============================================================
# 样式表
# ============================================================
STYLE = """
* {
    font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans SC", "Segoe UI", sans-serif;
    outline: none;
}
QMainWindow, QDialog, QMessageBox { background: #FBF9FE; }
QWidget { color: #2A2438; }
QLabel { background: transparent; }

QLabel#Logo {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #8B6FD4, stop:1 #B79CF0);
    color: #FFFFFF;
    border-radius: 17px;
    font-weight: 700;
    font-size: 15px;
}
QLabel#Kicker {
    color: #8B6FD4;
    font-size: 9px;
    font-weight: 700;
    letter-spacing: 1.4px;
}
QLabel#AppTitle {
    color: #2A2438;
    font-size: 20px;
    font-weight: 700;
}
QLabel#NavTag {
    color: #8D85A3;
    font-size: 11px;
    letter-spacing: 0.4px;
    padding-right: 4px;
}
QLabel#FieldHelp {
    color: #8D85A3;
    font-size: 11px;
}
QLabel#StatusText {
    color: #5E5674;
    font-size: 12px;
}
QLabel#CardTitle {
    color: #2A2438;
    font-size: 13px;
    font-weight: 700;
}
QLabel#InfoLabel {
    color: #2A2438;
    font-size: 13px;
    font-weight: 600;
}
QLabel#InfoSub {
    color: #8D85A3;
    font-size: 11px;
}

QLabel#Chip {
    background: rgba(139, 111, 212, 0.16);
    border: 1px solid rgba(139, 111, 212, 0.26);
    border-radius: 11px;
    color: #6E52BE;
    padding: 3px 10px;
    font-size: 11px;
    font-weight: 600;
}
QLabel#ChipMuted {
    background: rgba(255, 255, 255, 0.58);
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-radius: 11px;
    color: #8D85A3;
    padding: 3px 10px;
    font-size: 11px;
    font-weight: 500;
}

QLineEdit#PathEdit, QLineEdit#CommitEdit {
    background: rgba(255, 255, 255, 0.72);
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-radius: 11px;
    padding: 4px 12px;
    color: #2A2438;
    font-size: 13px;
    selection-background-color: rgba(139, 111, 212, 0.35);
    selection-color: #2A2438;
}
QLineEdit#PathEdit:focus, QLineEdit#CommitEdit:focus {
    border: 1px solid rgba(139, 111, 212, 0.55);
    background: rgba(255, 255, 255, 0.94);
}
QLineEdit#PathEdit:disabled, QLineEdit#CommitEdit:disabled {
    color: #B0A8C0;
    background: rgba(255, 255, 255, 0.35);
}

QPushButton#PrimaryWide {
    background: rgba(139, 111, 212, 0.18);
    border: 1px solid rgba(139, 111, 212, 0.10);
    border-radius: 14px;
    color: #6E52BE;
    padding: 8px 16px;
    font-weight: 700;
    font-size: 13px;
}
QPushButton#PrimaryWide:hover { background: rgba(139, 111, 212, 0.28); }
QPushButton#PrimaryWide:pressed { background: rgba(139, 111, 212, 0.38); }
QPushButton#PrimaryWide:disabled {
    background: rgba(139, 111, 212, 0.07);
    color: #B0A8C0;
}
QPushButton#PrimaryPill {
    background: rgba(139, 111, 212, 0.18);
    border: 1px solid rgba(139, 111, 212, 0.12);
    border-radius: 13px;
    color: #6E52BE;
    padding: 6px 18px;
    font-weight: 700;
    font-size: 13px;
}
QPushButton#PrimaryPill:hover { background: rgba(139, 111, 212, 0.28); }
QPushButton#PrimaryPill:pressed { background: rgba(139, 111, 212, 0.38); }
QPushButton#PrimaryPill:disabled {
    background: rgba(139, 111, 212, 0.07);
    color: #B0A8C0;
}
QPushButton#GhostCompact {
    background: rgba(255, 255, 255, 0.66);
    border: 1px solid rgba(255, 255, 255, 0.98);
    border-radius: 11px;
    color: #2A2438;
    padding: 4px 12px;
    font-weight: 600;
    font-size: 12px;
}
QPushButton#GhostCompact:hover { background: rgba(255, 255, 255, 0.92); }
QPushButton#GhostCompact:pressed { background: rgba(240, 234, 252, 0.95); }
QPushButton#GhostCompact:disabled {
    background: rgba(255, 255, 255, 0.32);
    color: #B0A8C0;
}
QMessageBox QPushButton {
    background: rgba(139, 111, 212, 0.16);
    border: 1px solid rgba(139, 111, 212, 0.24);
    border-radius: 10px;
    color: #6E52BE;
    padding: 7px 18px;
    font-weight: 600;
    min-width: 64px;
}
QMessageBox QPushButton:hover { background: rgba(139, 111, 212, 0.26); }

QCheckBox {
    color: #5E5674;
    font-size: 12px;
    spacing: 6px;
}
QCheckBox::indicator {
    width: 15px;
    height: 15px;
    border-radius: 4px;
    border: 1px solid rgba(139, 111, 212, 0.50);
    background: rgba(255, 255, 255, 0.78);
}
QCheckBox::indicator:hover { border: 1px solid #8B6FD4; }
QCheckBox::indicator:checked {
    background: #8B6FD4;
    border: 1px solid #8B6FD4;
}
QCheckBox:disabled { color: #B0A8C0; }

QProgressBar#Progress {
    background: rgba(139, 111, 212, 0.12);
    border: none;
    border-radius: 3px;
}
QProgressBar#Progress::chunk {
    border-radius: 3px;
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                                stop:0 #8B6FD4, stop:1 #B79CF0);
}

QPlainTextEdit#LogText {
    background: rgba(255, 255, 255, 0.62);
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-radius: 14px;
    color: #3A314C;
    font-size: 12px;
    selection-background-color: rgba(139, 111, 212, 0.28);
    selection-color: #2A2438;
}

QScrollBar:vertical {
    background: transparent;
    width: 10px;
    margin: 4px 1px;
}
QScrollBar::handle:vertical {
    background: rgba(139, 111, 212, 0.30);
    border-radius: 4px;
    min-height: 32px;
}
QScrollBar::handle:vertical:hover { background: rgba(139, 111, 212, 0.48); }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
    width: 0px;
    background: transparent;
    border: none;
}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {
    background: transparent;
}
QScrollBar:horizontal { height: 0px; background: transparent; }

QToolTip {
    background: #2A2438;
    color: white;
    border: none;
    padding: 4px 8px;
    border-radius: 4px;
}
"""


def main():
    if QApplication.instance() is None:
        try:
            if hasattr(Qt, "AA_EnableHighDpiScaling"):
                QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
            if hasattr(Qt, "AA_UseHighDpiPixmaps"):
                QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
        except Exception:
            pass

    app = QApplication.instance()
    if app is None:
        app = QApplication(sys.argv)
    app.setApplicationName("通用 Git 同步 · Git Repo Sync")
    font = QApplication.font()
    font.setFamily("Microsoft YaHei")
    if font.pointSize() > 0:
        font.setPointSize(max(font.pointSize(), 10))
    QApplication.setFont(font)

    win = App()
    screen = app.primaryScreen()
    if screen is not None:
        avail = screen.availableGeometry()
        win.move(avail.x() + max(0, (avail.width() - win.width()) // 2),
                 avail.y() + max(0, (avail.height() - win.height()) // 2))
    win.show()
    win.raise_()
    win.activateWindow()
    return app.exec_()


if __name__ == "__main__":
    sys.exit(main())
