# -*- coding: utf-8 -*-
"""
项目汇总 · Steve_Alex Project Hub（带 GUI）
==============================================
把本目录（作品集网站）汇总成一个桌面 GUI：

- 读取 index.html，整理出全部作品卡片：名称、简介、封面 / 截图、入口页面
- 列表选择作品，右侧查看大图、简介、可用素材与缺失资源提示
- 一键在浏览器打开本地可体验的页面（HTML 实时编辑、二维码生成器）
- 查看 Git 仓库状态，把本地改动提交并推送到 GitHub（以本地为蓝本）
- 界面沿用 animation_adder.py 的薰衣草玻璃拟态风格

依赖
    pip install PyQt5
运行
    python project_hub.py
"""

import os
import re
import socket        
import subprocess
import sys
import threading
import time         
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import unquote

try:
    from PyQt5.QtCore import QPointF, QRectF, Qt, QUrl, pyqtSignal
    from PyQt5.QtGui import (
        QBrush, QColor, QDesktopServices, QFont, QFontMetrics,
        QLinearGradient, QPainter, QPainterPath, QPen, QPixmap,
        QRadialGradient, QTextCursor, QTextOption,
    )
    from PyQt5.QtWidgets import (
        QAbstractButton, QApplication, QCheckBox, QFrame, QHBoxLayout,
        QLabel, QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar,
        QPushButton, QSizePolicy, QVBoxLayout, QWidget,
    )
except ImportError as _qt_import_err:
    raise SystemExit(
        "缺少依赖 PyQt5，请在命令行执行：\n"
        "    pip install PyQt5\n\n原始错误：" + repr(_qt_import_err)
    )


ROOT = Path(__file__).resolve().parent
GITHUB_URL = "https://github.com/stevealexhong/projects"
CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0

# 与 animation_adder.py / index.html 一致的配色
INK = "#2A2438"
INK_SOFT = "#5E5674"
INK_FAINT = "#8D85A3"
ACCENT = "#8B6FD4"
ACCENT_DEEP = "#6E52BE"


# ============================================================
# 数据：解析 index.html 里的作品卡片
# ============================================================
@dataclass
class Project:
    name: str
    desc: str
    cover: str = ""
    extras: List[str] = field(default_factory=list)
    body_bg: str = ""
    links: List[Tuple[str, str]] = field(default_factory=list)

    @property
    def images(self) -> List[str]:
        """封面 + data-covers 里的轮播图（去重、保序）。"""
        out: List[str] = []
        for rel in [self.cover] + list(self.extras):
            rel = (rel or "").strip()
            if rel and rel not in out:
                out.append(rel)
        return out


_URL_RE = re.compile(r"url\(\s*['\"]?([^'\")]+?)['\"]?\s*\)")


def _clean(text: str) -> str:
    return " ".join(text.split())


class _PortfolioParser(HTMLParser):
    """把 index.html 里的 article.project-card 解析为 Project 列表。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.projects: List[Project] = []
        self.page_title = ""
        self._cur: Optional[dict] = None
        self._in_title = False
        self._in_h3 = False
        self._in_p = False
        self._in_link = False
        self._link_href = ""
        self._link_text: List[str] = []
        self._title_text: List[str] = []

    @staticmethod
    def _attr(attrs, name):
        for key, value in attrs:
            if key == name:
                return value or ""
        return ""

    def handle_starttag(self, tag, attrs):
        if tag == "title":
            self._in_title = True
            return
        if self._cur is None:
            if tag == "article" and "project-card" in self._attr(attrs, "class").split():
                self._cur = {"name": "", "desc": "", "cover": "", "extras": [],
                             "body_bg": "", "links": []}
            return
        cls = self._attr(attrs, "class").split()
        if tag == "div" and "project-cover" in cls:
            m = _URL_RE.search(self._attr(attrs, "style"))
            if m:
                self._cur["cover"] = m.group(1).strip()
            covers = self._attr(attrs, "data-covers")
            self._cur["extras"] = [c.strip() for c in covers.split(",") if c.strip()]
        elif tag == "div" and "project-body" in cls:
            m = _URL_RE.search(self._attr(attrs, "style"))
            if m:
                self._cur["body_bg"] = m.group(1).strip()
        elif tag == "h3":
            self._in_h3 = True
        elif tag == "p":
            self._in_p = True
        elif tag == "a" and "project-link" in cls:
            self._in_link = True
            self._link_href = self._attr(attrs, "href").strip()
            self._link_text = []

    def handle_data(self, data):
        if self._in_title:
            self._title_text.append(data)
        if self._cur is None:
            return
        if self._in_h3:
            self._cur["name"] += data
        elif self._in_p:
            self._cur["desc"] += data
        elif self._in_link:
            self._link_text.append(data)

    def handle_endtag(self, tag):
        if tag == "title":
            self._in_title = False
            self.page_title = _clean("".join(self._title_text))
            return
        if self._cur is None:
            return
        if tag == "h3":
            self._in_h3 = False
            self._cur["name"] = _clean(self._cur["name"])
        elif tag == "p":
            self._in_p = False
            self._cur["desc"] = _clean(self._cur["desc"])
        elif tag == "a" and self._in_link:
            self._in_link = False
            label = _clean("".join(self._link_text))
            if self._link_href:
                self._cur["links"].append((self._link_href, label or self._link_href))
        elif tag == "article":
            cur = self._cur
            self._cur = None
            if cur.get("name"):
                self.projects.append(Project(
                    name=cur["name"], desc=cur["desc"], cover=cur["cover"],
                    extras=cur["extras"], body_bg=cur["body_bg"], links=cur["links"],
                ))


def load_projects(root: Path) -> Tuple[List[Project], str]:
    """读取并解析 root/index.html；失败时抛出异常，由界面给出提示。"""
    html = (root / "index.html").read_text(encoding="utf-8", errors="replace")
    parser = _PortfolioParser()
    parser.feed(html)
    parser.close()
    return parser.projects, parser.page_title


def _is_local_ref(href: str) -> bool:
    h = (href or "").strip()
    if not h or h.startswith("#"):
        return False
    low = h.lower()
    return not low.startswith(("http://", "https://", "mailto:", "tel:", "javascript:", "data:"))


def _href_path(root: Path, href: str) -> Path:
    target = href.split("#", 1)[0].split("?", 1)[0]
    return (root / unquote(target)).resolve()


def project_local_links(root: Path, project: Project) -> List[Tuple[str, str, Path]]:
    """作品卡片里指向本地文件的链接 -> (href, 文案, 绝对路径)。"""
    out: List[Tuple[str, str, Path]] = []
    for href, label in project.links:
        if _is_local_ref(href):
            out.append((href, label, _href_path(root, href)))
    return out


def project_meta(root: Path, project: Project):
    """返回 (是否已有本地入口, 状态文案, 缺失的入口页列表, 缺失的轮播图列表)。"""
    local = project_local_links(root, project)
    existing = [(h, l, p) for h, l, p in local if p.is_file()]
    missing_pages = [h for h, _l, p in local if not p.is_file()]
    missing_imgs = [img for img in project.images if not (root / img).is_file()]
    if existing:
        status = "本地可运行"
    elif missing_pages:
        status = "入口页待补全"
    else:
        status = "主页作品展示"
    return bool(existing), status, missing_pages, missing_imgs


# ============================================================
# Git：读取状态、同步（以本地为蓝本）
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
    error: str = ""


def read_git_state(root: Path) -> GitState:
    st = GitState()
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
        st.error = "未检测到 Git，请先安装 Git for Windows"
    except Exception as exc:  # 超时、权限等
        st.ok = False
        st.error = "Git 状态读取失败：{}".format(exc)
    return st

# ============================================================
# 网络监控：本机上传 / 下载速度 + GitHub 连接延迟
# ============================================================
def _fmt_speed(bps: float) -> str:
    """把字节/秒格式化为自动切换 B / KB / MB 的文本。"""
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


def _linux_net_sample() -> Tuple[int, int]:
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


def _mac_net_sample() -> Tuple[int, int]:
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
    """后台每秒采样一次本机网络收发字节数，计算上传 / 下载速度。"""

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
    """后台测量到 GitHub (443) 的 TCP 连接延迟。"""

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
# 图片：按内容加载（仓库里的封面没有扩展名），缓存缩放结果
# ============================================================
_PIX_CACHE: Dict[str, QPixmap] = {}
_FIT_CACHE: Dict[Tuple[str, int, int], QPixmap] = {}
_THUMB_CACHE: Dict[Tuple[str, int, int, int, float], QPixmap] = {}


def _cache_key(root: Path, rel: str) -> str:
    return str((root / rel).resolve()) if rel else ""


def _read_pixmap(root: Path, rel: str) -> QPixmap:
    key = _cache_key(root, rel)
    if key in _PIX_CACHE:
        return _PIX_CACHE[key]
    pm = QPixmap()
    try:
        path = root / rel
        if rel and path.is_file():
            if not pm.loadFromData(path.read_bytes()):
                pm = QPixmap()
    except Exception:
        pm = QPixmap()
    _PIX_CACHE[key] = pm
    return pm


def _fit_cover(pm: QPixmap, w: int, h: int, key: str) -> QPixmap:
    """按 CSS background-size: cover 的方式居中裁切到 w×h。"""
    if pm.isNull() or w <= 0 or h <= 0:
        return QPixmap()
    ck = (key, w, h)
    if ck in _FIT_CACHE:
        return _FIT_CACHE[ck]
    scaled = pm.scaled(w, h, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
    x = max(0, (scaled.width() - w) // 2)
    y = max(0, (scaled.height() - h) // 2)
    out = scaled.copy(x, y, w, h)
    _FIT_CACHE[ck] = out
    return out


def _rounded_thumb(root: Path, rel: str, w: int, h: int, radius: int, dpr: float) -> QPixmap:
    key = (_cache_key(root, rel), w, h, radius, round(dpr, 2))
    if key in _THUMB_CACHE:
        return _THUMB_CACHE[key]
    pm = _read_pixmap(root, rel)
    tw, th = max(1, int(round(w * dpr))), max(1, int(round(h * dpr)))
    out = QPixmap(tw, th)
    out.fill(Qt.transparent)
    if not pm.isNull():
        p = QPainter(out)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.SmoothPixmapTransform, True)
        path = QPainterPath()
        path.addRoundedRect(QRectF(0, 0, tw, th), radius * dpr, radius * dpr)
        p.setClipPath(path)
        p.drawPixmap(0, 0, _fit_cover(pm, tw, th, _cache_key(root, rel)))
        p.end()
    out.setDevicePixelRatio(dpr)
    _THUMB_CACHE[key] = out
    return out


# ============================================================
# 图形界面（PyQt5 · 薰衣草玻璃拟态，与 animation_adder.py 同一风格）
# ============================================================
def _paint_glass(p, rect, radius=26, fill_alpha=150, border_alpha=220):
    """柔白玻璃底 UI。"""
    p.setPen(QPen(QColor(255, 255, 255, border_alpha), 1))
    p.setBrush(QColor(255, 255, 255, fill_alpha))
    p.drawRoundedRect(rect, radius, radius)


class BackgroundWidget(QWidget):
    """薰衣草渐变 + 两团柔光背景。"""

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
    """圆角柔白玻璃卡片。"""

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


class CoverView(QWidget):
    """大图预览：按 cover 方式裁切、圆角、无图时显示占位。"""

    def __init__(self, width=404, height=282, radius=20, parent=None):
        super().__init__(parent)
        self._radius = radius
        self._root: Optional[Path] = None
        self._rel = ""
        self._title = ""
        self.setFixedSize(width, height)

    def set_source(self, root: Path, rel: str, title: str = ""):
        self._root = root
        self._rel = rel or ""
        self._title = title or ""
        self.update()

    def paintEvent(self, ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.SmoothPixmapTransform, True)
        w, h = self.width(), self.height()
        path = QPainterPath()
        path.addRoundedRect(QRectF(0.5, 0.5, w - 1, h - 1), self._radius, self._radius)
        p.save()
        p.setClipPath(path)
        pm = _read_pixmap(self._root, self._rel) if (self._root and self._rel) else QPixmap()
        if not pm.isNull():
            dpr = self.devicePixelRatioF()
            fitted = _fit_cover(pm, max(1, int(round(w * dpr))), max(1, int(round(h * dpr))),
                                _cache_key(self._root, self._rel))
            p.drawPixmap(QRectF(0, 0, w, h), fitted, QRectF(fitted.rect()))
        else:
            g = QLinearGradient(0, 0, w, h)
            g.setColorAt(0.0, QColor("#E7DFF8"))
            g.setColorAt(1.0, QColor("#D6C9F1"))
            p.fillRect(self.rect(), QBrush(g))
            rg = QRadialGradient(QPointF(w * 0.5, h * 0.45), max(w * 0.5, 1))
            rg.setColorAt(0.0, QColor(255, 255, 255, 125))
            rg.setColorAt(1.0, QColor(255, 255, 255, 0))
            p.fillRect(self.rect(), QBrush(rg))
            f = QFont("Microsoft YaHei")
            f.setPixelSize(56)
            f.setBold(True)
            p.setFont(f)
            p.setPen(QColor(255, 255, 255, 230))
            p.drawText(self.rect(), int(Qt.AlignCenter), (self._title or "项").strip()[:1])
        # 底部极淡的暗角，让图片更有层次
        vg = QLinearGradient(0, h * 0.76, 0, h)
        vg.setColorAt(0.0, QColor(42, 36, 56, 0))
        vg.setColorAt(1.0, QColor(42, 36, 56, 42))
        p.fillRect(QRectF(0, h * 0.76, w, h * 0.24), QBrush(vg))
        p.restore()
        p.setPen(QPen(QColor(255, 255, 255, 205), 1.2))
        p.setBrush(Qt.NoBrush)
        p.drawRoundedRect(QRectF(0.6, 0.6, w - 1.2, h - 1.2), self._radius, self._radius)
        p.end()


class ProjectRow(QAbstractButton):
    """左侧作品列表的一行：缩略图 + 名称 + 状态。"""

    def __init__(self, project: Project, root: Path, parent=None):
        super().__init__(parent)
        self.project = project
        self.root = root
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedHeight(52)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.setToolTip(project.desc)

        self._has_entry, self._status, _mp, _mi = project_meta(root, project)
        self._thumb = QPixmap()
        for img in project.images:
            pm = _rounded_thumb(root, img, 52, 38, 9, self.devicePixelRatioF())
            if not pm.isNull():
                self._thumb = pm
                break
        self._title_f = QFont("Microsoft YaHei")
        self._title_f.setPixelSize(14)
        self._title_f.setBold(True)
        self._sub_f = QFont("Microsoft YaHei")
        self._sub_f.setPixelSize(11)

    def enterEvent(self, e):
        self.update()
        super().enterEvent(e)

    def leaveEvent(self, e):
        self.update()
        super().leaveEvent(e)

    def paintEvent(self, ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.SmoothPixmapTransform, True)
        r = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        if self.isChecked():
            p.setPen(QPen(QColor(139, 111, 212, 96), 1))
            p.setBrush(QColor(139, 111, 212, 44))
        elif self.underMouse():
            p.setPen(QPen(QColor(255, 255, 255, 235), 1))
            p.setBrush(QColor(255, 255, 255, 150))
        else:
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(255, 255, 255, 66))
        p.drawRoundedRect(r, 13, 13)

        # 缩略图
        ty = (self.height() - 38) // 2
        if not self._thumb.isNull():
            p.drawPixmap(QPointF(10, ty), self._thumb)
        else:
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(139, 111, 212, 38))
            p.drawRoundedRect(QRectF(10, ty, 52, 38), 9, 9)

        # 标题
        x = 72
        avail = max(20, self.width() - x - 22)
        fm = QFontMetrics(self._title_f)
        title = fm.elidedText(self.project.name, Qt.ElideRight, avail)
        p.setFont(self._title_f)
        p.setPen(QColor(INK))
        p.drawText(QRectF(x, 7, avail, 21), int(Qt.AlignLeft | Qt.AlignVCenter), title)

        # 状态：圆点 + 文案
        dot = QColor(ACCENT if self._has_entry else INK_FAINT)
        dot.setAlpha(215 if self._has_entry else 150)
        p.setPen(Qt.NoPen)
        p.setBrush(dot)
        p.drawEllipse(QPointF(x + 4, 37), 3, 3)
        p.setFont(self._sub_f)
        p.setPen(QColor(ACCENT_DEEP if self._has_entry else INK_FAINT))
        p.drawText(QRectF(x + 14, 28, avail - 14, 18),
                   int(Qt.AlignLeft | Qt.AlignVCenter), self._status)

        # 右侧小箭头
        pen = QPen(QColor(139, 111, 212, 185 if self.isChecked() else 95), 1.6)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        cx = self.width() - 15
        arrow = QPainterPath()
        arrow.moveTo(cx - 3, 21)
        arrow.lineTo(cx + 2, 26)
        arrow.lineTo(cx - 3, 31)
        p.drawPath(arrow)
        p.end()


class ThumbButton(QAbstractButton):
    """底部截图 / 封面缩略图按钮。"""

    def __init__(self, root: Path, rel: str, dpr: float = 1.0, parent=None):
        super().__init__(parent)
        self.rel = rel
        self._thumb = _rounded_thumb(root, rel, 92, 56, 9, dpr)
        self.setCheckable(True)
        self.setFixedSize(104, 68)
        self.setCursor(Qt.PointingHandCursor)
        self.setToolTip(rel)

    def enterEvent(self, e):
        self.update()
        super().enterEvent(e)

    def leaveEvent(self, e):
        self.update()
        super().leaveEvent(e)

    def paintEvent(self, ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.SmoothPixmapTransform, True)
        if self.isChecked():
            p.setPen(QPen(QColor(ACCENT), 2))
            p.setBrush(QColor(255, 255, 255, 135))
        else:
            p.setPen(QPen(QColor(255, 255, 255, 235), 1))
            p.setBrush(QColor(255, 255, 255, 195 if self.underMouse() else 110))
        p.drawRoundedRect(QRectF(self.rect()).adjusted(1, 1, -1, -1), 14, 14)
        if not self._thumb.isNull():
            p.drawPixmap(QPointF(6, 6), self._thumb)
        p.end()


def _clear_layout(layout):
    while layout.count():
        item = layout.takeAt(0)
        widget = item.widget()
        if widget is not None:
            widget.hide()
            widget.setParent(None)
            widget.deleteLater()


class App(QMainWindow):
    _progress_signal = pyqtSignal(int)
    _log_signal = pyqtSignal(str)
    _done_signal = pyqtSignal(bool, str)
    _speed_signal = pyqtSignal(float, float)   
    _latency_signal = pyqtSignal(object)       

    def __init__(self):
        super().__init__()
        self.setWindowTitle("项目汇总 · Steve_Alex Project Hub")
        self.resize(1230, 840)
        self.setMinimumSize(1140, 770)

        self.root = ROOT
        self.projects: List[Project] = []
        self.rows: List[ProjectRow] = []
        self.thumbs: List[ThumbButton] = []
        self._current_images: List[str] = []
        self.current_index = -1
        self.git_state = GitState()
        self.worker: Optional[threading.Thread] = None
        self._busy = False

        # 网络监控状态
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

        self._build_ui()
        self.reload_projects(first=True)
        self._start_monitors()

    # ------------------------------------------------------------------
    # 界面：从上到下依次是 header / 作品列表 + 详情 / GitHub 同步
    # ------------------------------------------------------------------
    def _build_ui(self):
        backdrop = BackgroundWidget(self)
        self.setCentralWidget(backdrop)
        outer = QVBoxLayout(backdrop)
        outer.setContentsMargins(12, 8, 12, 10)
        outer.setSpacing(10)

        # ---------- 顶部玻璃栏 ----------
        header = GlassPanel(radius=20)
        header.setFixedHeight(58)
        hlay = QHBoxLayout(header)
        hlay.setContentsMargins(14, 6, 14, 6)
        hlay.setSpacing(10)
        logo = QLabel("汇")
        logo.setObjectName("Logo")
        logo.setFixedSize(34, 34)
        logo.setAlignment(Qt.AlignCenter)
        hlay.addWidget(logo)
        words = QVBoxLayout()
        words.setContentsMargins(0, 0, 0, 0)
        words.setSpacing(0)
        kicker = QLabel("STEVE_ALEX · PROJECT ARCHIVE")
        kicker.setObjectName("Kicker")
        title = QLabel("项目汇总")
        title.setObjectName("AppTitle")
        words.addWidget(kicker)
        words.addWidget(title)
        hlay.addLayout(words)
        hlay.addStretch(1)

        # 实时网速 / GitHub 延迟
        self.net_label = QLabel("↓ —   ↑ —   ·   GitHub —")
        self.net_label.setObjectName("NavTag")
        self.net_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.net_label.setMinimumWidth(250)
        self.net_label.setToolTip("实时网络速度（下载 / 上传）与到 GitHub 的 TCP 连接延迟")
        hlay.addWidget(self.net_label)

        self.stats_label = QLabel("")
        self.stats_label.setObjectName("NavTag")
        hlay.addWidget(self.stats_label)

        self.btn_refresh = QPushButton("刷新")
        self.btn_refresh.setObjectName("GhostCompact")
        self.btn_refresh.setCursor(Qt.PointingHandCursor)
        self.btn_refresh.setFixedHeight(32)
        self.btn_refresh.setMinimumWidth(64)
        self.btn_refresh.setToolTip("重新读取 index.html 并刷新 Git 状态")
        self.btn_refresh.clicked.connect(self.reload_projects)
        hlay.addWidget(self.btn_refresh)

        self.btn_home = QPushButton("项目主页 ↗")
        self.btn_home.setObjectName("GhostCompact")
        self.btn_home.setCursor(Qt.PointingHandCursor)
        self.btn_home.setFixedHeight(32)
        self.btn_home.setMinimumWidth(96)
        self.btn_home.setToolTip("在浏览器打开本地 index.html")
        self.btn_home.clicked.connect(lambda: self._open_local(self.root / "index.html"))
        hlay.addWidget(self.btn_home)

        self.btn_github = QPushButton("GitHub ↗")
        self.btn_github.setObjectName("GhostCompact")
        self.btn_github.setCursor(Qt.PointingHandCursor)
        self.btn_github.setFixedHeight(32)
        self.btn_github.setMinimumWidth(78)
        self.btn_github.setToolTip("在浏览器打开 GitHub 仓库：" + GITHUB_URL)
        self.btn_github.clicked.connect(
            lambda: QDesktopServices.openUrl(QUrl(GITHUB_URL)))
        hlay.addWidget(self.btn_github)
        outer.addWidget(header)

        # ---------- 中间：左列表 + 右详情 ----------
        body = QHBoxLayout()
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(10)

        side = GlassPanel(radius=24)
        side.setFixedWidth(322)
        slay = QVBoxLayout(side)
        slay.setContentsMargins(12, 12, 12, 10)
        slay.setSpacing(8)
        srow = QHBoxLayout()
        srow.setContentsMargins(4, 0, 4, 0)
        s_title = QLabel("作品列表")
        s_title.setObjectName("CardTitle")
        srow.addWidget(s_title)
        srow.addStretch(1)
        self.side_hint = QLabel("PROJECTS")
        self.side_hint.setObjectName("FieldHelp")
        srow.addWidget(self.side_hint)
        slay.addLayout(srow)

        self.list_host = QWidget()
        self.list_host.setAttribute(Qt.WA_TranslucentBackground, True)
        self.list_layout = QVBoxLayout(self.list_host)
        self.list_layout.setContentsMargins(0, 0, 0, 0)
        self.list_layout.setSpacing(4)
        slay.addWidget(self.list_host)
        slay.addStretch(1)

        foot = QHBoxLayout()
        foot.setContentsMargins(4, 0, 4, 0)
        self.side_stats = QLabel("")
        self.side_stats.setObjectName("FieldHelp")
        foot.addWidget(self.side_stats)
        foot.addStretch(1)
        slay.addLayout(foot)
        body.addWidget(side)

        detail = GlassPanel(radius=24)
        dlay = QVBoxLayout(detail)
        dlay.setContentsMargins(20, 16, 20, 14)
        dlay.setSpacing(8)

        hero = QHBoxLayout()
        hero.setContentsMargins(0, 0, 0, 0)
        hero.setSpacing(18)
        self.cover = CoverView(404, 282, 20)
        hero.addWidget(self.cover, 0, Qt.AlignTop)

        info_w = QWidget()
        info_w.setAttribute(Qt.WA_TranslucentBackground, True)
        info = QVBoxLayout(info_w)
        info.setContentsMargins(0, 2, 0, 2)
        info.setSpacing(8)
        self.detail_title = QLabel("")
        self.detail_title.setObjectName("DetailTitle")
        self.detail_title.setWordWrap(True)
        info.addWidget(self.detail_title)
        chips = QHBoxLayout()
        chips.setContentsMargins(0, 0, 0, 0)
        chips.setSpacing(8)
        self.chip_status = QLabel("")
        self.chip_status.setObjectName("Chip")
        self.chip_assets = QLabel("")
        self.chip_assets.setObjectName("ChipMuted")
        chips.addWidget(self.chip_status)
        chips.addWidget(self.chip_assets)
        chips.addStretch(1)
        info.addLayout(chips)
        self.detail_desc = QLabel("")
        self.detail_desc.setObjectName("DetailDesc")
        self.detail_desc.setWordWrap(True)
        self.detail_desc.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        self.detail_desc.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Minimum)
        info.addWidget(self.detail_desc)
        info.addStretch(1)
        self.actions = QHBoxLayout()
        self.actions.setContentsMargins(0, 0, 0, 0)
        self.actions.setSpacing(8)
        info.addLayout(self.actions)
        hero.addWidget(info_w, 1)
        dlay.addLayout(hero)

        dlay.addStretch(1)

        grow = QHBoxLayout()
        grow.setContentsMargins(0, 0, 0, 0)
        grow.setSpacing(8)
        gt = QLabel("封面与截图")
        gt.setObjectName("CardTitle")
        grow.addWidget(gt)
        gh = QLabel("点击缩略图切换主图")
        gh.setObjectName("FieldHelp")
        grow.addWidget(gh)
        grow.addStretch(1)
        self.gallery_count = QLabel("")
        self.gallery_count.setObjectName("FieldHelp")
        grow.addWidget(self.gallery_count)
        dlay.addLayout(grow)

        self.gallery_layout = QHBoxLayout()
        self.gallery_layout.setContentsMargins(0, 0, 0, 0)
        self.gallery_layout.setSpacing(10)
        dlay.addLayout(self.gallery_layout)

        self.note_label = QLabel("")
        self.note_label.setObjectName("FieldHelp")
        self.note_label.setWordWrap(True)
        dlay.addWidget(self.note_label)

        body.addWidget(detail, 1)
        outer.addLayout(body, 1)

        # ---------- 底部：GitHub 同步 ----------
        bottom = GlassPanel(radius=22)
        bottom.setFixedHeight(176)
        blay = QVBoxLayout(bottom)
        blay.setContentsMargins(18, 11, 18, 11)
        blay.setSpacing(6)

        brow = QHBoxLayout()
        brow.setContentsMargins(0, 0, 0, 0)
        brow.setSpacing(8)
        bt = QLabel("GitHub 同步")
        bt.setObjectName("CardTitle")
        brow.addWidget(bt)
        self.git_info = QLabel("—")
        self.git_info.setObjectName("FieldHelp")
        brow.addWidget(self.git_info)
        brow.addStretch(1)

        self.force_check = QCheckBox("以本地为蓝本（覆盖远程）")
        self.force_check.setChecked(True)
        self.force_check.setCursor(Qt.PointingHandCursor)
        self.force_check.setToolTip(
            "勾选：先 git fetch，再用 --force-with-lease 推送，使远程与本地一致。\n"
            "不勾选：只做普通快进推送，远程有分叉时会被拒绝。")
        brow.addWidget(self.force_check)

        self.btn_git_refresh = QPushButton("刷新状态")
        self.btn_git_refresh.setObjectName("GhostCompact")
        self.btn_git_refresh.setCursor(Qt.PointingHandCursor)
        self.btn_git_refresh.setFixedHeight(34)
        self.btn_git_refresh.setMinimumWidth(78)
        self.btn_git_refresh.setToolTip("重新读取当前分支、提交与工作区状态")
        self.btn_git_refresh.clicked.connect(lambda: self.refresh_git(update_log=True))
        brow.addWidget(self.btn_git_refresh)

        self.btn_sync = QPushButton("同步到 GitHub")
        self.btn_sync.setObjectName("PrimaryWide")
        self.btn_sync.setCursor(Qt.PointingHandCursor)
        self.btn_sync.setFixedHeight(36)
        self.btn_sync.setMinimumWidth(150)
        self.btn_sync.clicked.connect(self.start_sync)
        brow.addWidget(self.btn_sync)
        blay.addLayout(brow)

        self.progress = QProgressBar()
        self.progress.setObjectName("Progress")
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFixedHeight(6)
        blay.addWidget(self.progress)

        self.status_label = QLabel("就绪")
        self.status_label.setObjectName("StatusText")
        self.status_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.status_label.setMinimumHeight(18)
        blay.addWidget(self.status_label)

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
        self.log_text.setMinimumHeight(52)
        self.log_text.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        blay.addWidget(self.log_text, 1)

        outer.addWidget(bottom)

    # ------------------------------------------------------------------
    # 数据加载与详情刷新
    # ------------------------------------------------------------------
    def reload_projects(self, first=False):
        if self._busy:
            return
        old_name = ""
        if 0 <= self.current_index < len(self.projects):
            old_name = self.projects[self.current_index].name

        error_text = ""
        try:
            projects, _page_title = load_projects(self.root)
        except Exception as exc:
            projects, error_text = [], str(exc)

        # 重新读取资源，确保刷新后新增 / 删除的图片能立即生效
        _PIX_CACHE.clear()
        _FIT_CACHE.clear()
        _THUMB_CACHE.clear()

        _clear_layout(self.list_layout)
        self.rows = []
        self.projects = projects

        if not projects:
            self._show_empty_state(error_text)
            self.log("未能从 index.html 读取作品：" + (error_text or "没有找到 project-card 卡片"))
            self.refresh_git()
            return

        for i, project in enumerate(projects):
            row = ProjectRow(project, self.root)
            row.clicked.connect(lambda checked=False, idx=i: self.select_project(idx))
            self.rows.append(row)
            self.list_layout.addWidget(row)

        entry_count = sum(1 for p in projects if project_meta(self.root, p)[0])
        total_imgs = sum(len(p.images) for p in projects)
        available = sum(1 for p in projects for img in p.images if (self.root / img).is_file())

        self.stats_label.setText("{} 个项目 · {} 个本地入口".format(len(projects), entry_count))
        self.side_hint.setText("PROJECTS · {:02d}".format(len(projects)))
        self.side_stats.setText("本地入口 {} 个 · 可用截图 {} 张".format(entry_count, available))

        index = 0
        if old_name:
            for i, p in enumerate(projects):
                if p.name == old_name:
                    index = i
                    break
        self.select_project(index)
        self.refresh_git()

        if first:
            self.log("已读取 index.html：{} 个项目".format(len(projects)))
            self.log("本地入口 {} 个 · 可用封面 / 截图 {}/{} 张".format(entry_count, available, total_imgs))
            st = self.git_state
            if st.ok:
                self.log("Git：{} @ {} · {}".format(st.branch, st.commit, st.subject))
            else:
                self.log("Git：" + (st.error or "状态未知"))
        else:
            self.log("已刷新：{} 个项目 · 本地入口 {} 个 · 可用截图 {}/{} 张".format(
                len(projects), entry_count, available, total_imgs))

    def _show_empty_state(self, error_text=""):
        self.stats_label.setText("0 个项目")
        self.side_hint.setText("PROJECTS · 00")
        self.side_stats.setText("未找到可展示的作品")
        self.detail_title.setText("没有可展示的作品")
        self.chip_status.setText("未读取到数据")
        self.chip_assets.setText("可用素材 0/0")
        self.detail_desc.setText(
            "未能从本目录的 index.html 解析出作品卡片。\n"
            "请确认 project_hub.py 与 index.html 位于同一目录后点击右上角「刷新」。"
            + ("\n错误：" + error_text if error_text else ""))
        self.cover.set_source(self.root, "", "项")
        self.gallery_count.setText("")
        _clear_layout(self.gallery_layout)
        self.thumbs = []
        _clear_layout(self.actions)
        self.actions.addStretch(1)
        self.note_label.setText("")

    def select_project(self, index):
        if index < 0 or index >= len(self.projects):
            return
        self.current_index = index
        for j, row in enumerate(self.rows):
            row.setChecked(j == index)
            row.update()

        project = self.projects[index]
        has_entry, status, missing_pages, missing_imgs = project_meta(self.root, project)
        available = [img for img in project.images if (self.root / img).is_file()]

        self.detail_title.setText(project.name)
        self.chip_status.setText(status)
        self.chip_assets.setText("可用素材 {}/{}".format(len(available), len(project.images)))
        self.detail_desc.setText(project.desc or "（作品主页未填写简介）")

        self._current_images = available
        self._show_cover(0)

        # 缩略图
        _clear_layout(self.gallery_layout)
        self.thumbs = []
        if available:
            for k, img in enumerate(available):
                tb = ThumbButton(self.root, img, self.devicePixelRatioF())
                tb.setChecked(k == 0)
                tb.clicked.connect(lambda checked=False, idx=k: self._show_cover(idx))
                self.thumbs.append(tb)
                self.gallery_layout.addWidget(tb)
            self.gallery_layout.addStretch(1)
            self.gallery_count.setText("可用 {} / {}".format(len(available), len(project.images)))
        else:
            empty = QLabel("暂无可用封面或截图")
            empty.setObjectName("FieldHelp")
            self.gallery_layout.addWidget(empty)
            self.gallery_layout.addStretch(1)
            self.gallery_count.setText("可用 0 / {}".format(len(project.images)))

        # 操作按钮：能体验的本地入口 + 打开文件夹
        _clear_layout(self.actions)
        local = project_local_links(self.root, project)
        existing = [(h, l, p) for h, l, p in local if p.is_file()]
        for _href, label, path in existing:
            btn = QPushButton(label or "立即体验")
            btn.setObjectName("PrimaryPill")
            btn.setCursor(Qt.PointingHandCursor)
            btn.setFixedHeight(38)
            btn.setMinimumWidth(92)
            btn.setToolTip("在浏览器打开：" + str(path))
            btn.clicked.connect(lambda checked=False, target=str(path): self._open_local(Path(target)))
            self.actions.addWidget(btn)
        if not existing:
            btn = QPushButton("打开作品主页")
            btn.setObjectName("PrimaryPill")
            btn.setCursor(Qt.PointingHandCursor)
            btn.setFixedHeight(38)
            btn.setMinimumWidth(120)
            btn.setToolTip("该项目暂无可直接体验的本地入口，打开作品主页查看更多")
            btn.clicked.connect(lambda: self._open_local(self.root / "index.html"))
            self.actions.addWidget(btn)

        btn_folder = QPushButton("打开文件夹")
        btn_folder.setObjectName("GhostCompact")
        btn_folder.setCursor(Qt.PointingHandCursor)
        btn_folder.setFixedHeight(38)
        btn_folder.setMinimumWidth(96)
        btn_folder.setToolTip("在资源管理器中打开本地 projects 目录")
        btn_folder.clicked.connect(lambda: self._open_local(self.root))
        self.actions.addWidget(btn_folder)
        self.actions.addStretch(1)

        # 资源检查提示
        parts = []
        if missing_pages:
            parts.append("本地缺少入口页：" + "、".join(missing_pages))
        if missing_imgs:
            parts.append("本地缺少轮播图：" + "、".join(missing_imgs))
        if parts:
            self.note_label.setText("资源提示 · " + "；".join(parts))
        else:
            self.note_label.setText("资源检查 · 当前作品引用的本地入口与轮播图均可用")

    def _show_cover(self, idx: int):
        images = self._current_images
        if not images:
            title = self.projects[self.current_index].name if 0 <= self.current_index < len(self.projects) else ""
            self.cover.set_source(self.root, "", title)
            return
        idx = max(0, min(idx, len(images) - 1))
        for j, tb in enumerate(self.thumbs):
            tb.setChecked(j == idx)
            tb.update()
        title = self.projects[self.current_index].name if 0 <= self.current_index < len(self.projects) else ""
        self.cover.set_source(self.root, images[idx], title)

    # ------------------------------------------------------------------
    # 打开文件 / 浏览器
    # ------------------------------------------------------------------
    def _open_local(self, path: Path):
        try:
            path = Path(path)
            if not path.exists():
                QMessageBox.warning(self, "无法打开", "路径不存在：\n{}".format(path))
                return
            ok = QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))
            if not ok:
                raise RuntimeError("系统没有可打开该路径的关联程序")
            try:
                shown = path.resolve().relative_to(self.root.resolve())
            except Exception:
                shown = path
            self.log("已打开：{}".format(shown if str(shown) != "." else "项目文件夹"))
        except Exception as exc:
            QMessageBox.warning(self, "无法打开", str(exc))

    # ------------------------------------------------------------------
    # 日志 / 状态
    # ------------------------------------------------------------------
    def log(self, text):
        self.log_text.appendPlainText(str(text))
        self.log_text.moveCursor(QTextCursor.End)
        bar = self.log_text.verticalScrollBar()
        bar.setValue(bar.maximum())

    def set_status(self, text):
        self.status_label.setText(text)

    def _on_progress(self, value):
        self.progress.setValue(int(value))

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

    def refresh_git(self, update_log=False):
        if self._busy:
            return
        st = read_git_state(self.root)
        self.git_state = st
        if st.ok:
            self.git_info.setText("{} @ {}".format(st.branch, st.commit))
            self.git_info.setToolTip(st.subject)
            self.set_status(self._git_summary(st))
            if update_log:
                self.log("仓库状态：" + self._git_summary(st))
        else:
            self.git_info.setText("Git 不可用")
            self.git_info.setToolTip(st.error)
            self.set_status(st.error or "Git 不可用")
            if update_log:
                self.log("仓库状态：" + (st.error or "Git 不可用"))

    # ------------------------------------------------------------------
    # 网络速度 / GitHub 延迟：后台线程 -> 信号 -> 这里更新标签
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

    # ------------------------------------------------------------------
    # 同步到 GitHub（后台线程，日志 / 进度通过信号回到界面线程）
    # ------------------------------------------------------------------
    def start_sync(self):
        if self._busy or (self.worker is not None and self.worker.is_alive()):
            return
        self.refresh_git()
        if not self.git_state.ok:
            QMessageBox.warning(self, "无法同步", self.git_state.error or "未检测到可用的 Git 仓库")
            return
        force = self.force_check.isChecked()
        if not self._confirm_sync(force):
            return

        self._busy = True
        self.progress.setValue(0)
        self.btn_sync.setEnabled(False)
        self.btn_refresh.setEnabled(False)
        self.btn_git_refresh.setEnabled(False)
        self.force_check.setEnabled(False)
        self.set_status("正在同步到 GitHub …")
        self.worker = threading.Thread(target=self._sync_worker, args=(force,), daemon=True)
        self.worker.start()

    def _confirm_sync(self, force: bool) -> bool:
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle("同步到 GitHub")
        box.setText("以本地为蓝本，把当前项目同步到 GitHub？")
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

    def _sync_worker(self, force: bool):
        def emit_log(text):
            self._log_signal.emit(str(text))

        def emit_progress(value):
            self._progress_signal.emit(int(value))

        try:
            emit_log("=" * 42)
            emit_log("[1/5] 检查仓库 …")

            r = run_git(self.root, ["remote", "get-url", "origin"])
            if r.returncode != 0:
                raise RuntimeError("未配置 origin 远程仓库：" + (r.stderr or r.stdout).strip())

            r = run_git(self.root, ["rev-parse", "--abbrev-ref", "HEAD"])
            branch = r.stdout.strip()
            if r.returncode != 0 or not branch or branch == "HEAD":
                raise RuntimeError("当前处于游离 HEAD 或还没有提交，请先切换到分支后再同步。")

            r = run_git(self.root, ["rev-parse", "--verify", "HEAD"])
            if r.returncode != 0:
                raise RuntimeError("仓库还没有任何提交，无法推送。")
            emit_progress(15)

            emit_log("[2/5] 暂存所有本地改动（git add -A）")
            r = run_git(self.root, ["add", "-A"])
            if r.returncode != 0:
                raise RuntimeError((r.stderr or r.stdout).strip() or "git add 失败")
            emit_progress(30)

            r = run_git(self.root, ["status", "--porcelain"])
            porcelain = (r.stdout or "").strip()
            if porcelain:
                lines = porcelain.splitlines()
                emit_log("[3/5] 发现本地改动，提交 …")
                for line in lines[:20]:
                    emit_log("    " + line)
                if len(lines) > 20:
                    emit_log("    … 共 {} 项".format(len(lines)))
                r = run_git(self.root, ["commit", "-m", "以本地为蓝本同步（项目汇总 GUI）"])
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
                r = run_git(self.root, ["fetch", "origin"], timeout=180)
                out = "\n".join(x for x in [r.stdout.strip(), r.stderr.strip()] if x)
                if r.returncode != 0:
                    raise RuntimeError("git fetch 失败：" + (out or "请检查网络与 GitHub 凭据"))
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
            r = run_git(self.root, push_args, timeout=240)
            out = "\n".join(x for x in [r.stdout.strip(), r.stderr.strip()] if x)
            if r.returncode != 0:
                if (not force) and any(k in out.lower() for k in
                                       ("rejected", "non-fast-forward", "fetch first")):
                    raise RuntimeError(
                        "远程仓库有本地没有的提交，普通推送被拒绝。\n"
                        "如需以本地为准，请勾选「以本地为蓝本（覆盖远程）」后再同步。")
                raise RuntimeError(out or "git push 失败（请检查网络、远程地址与 GitHub 凭据）")
            for line in out.splitlines():
                emit_log("    " + line)
            emit_progress(90)

            emit_log("[5/5] 校验同步结果 …")
            head = run_git(self.root, ["rev-parse", "HEAD"]).stdout.strip()
            r = run_git(self.root, ["ls-remote", "origin", "refs/heads/{}".format(branch)], timeout=120)
            remote_line = (r.stdout or "").strip().splitlines()
            remote_head = remote_line[0].split()[0] if remote_line else ""
            if r.returncode != 0 or remote_head != head:
                raise RuntimeError("推送命令已返回，但远程分支与本地 HEAD 不一致；请点击「刷新状态」后重试。")
            short = head[:7]
            emit_progress(100)
            emit_log("同步完成 ✓  origin/{}  →  {}（以本地为蓝本）".format(branch, short))
            self._done_signal.emit(True, "origin/{} 已同步到 {}".format(branch, short))
        except Exception as exc:
            emit_log("同步失败：" + str(exc))
            self._done_signal.emit(False, str(exc))

    def _on_sync_done(self, ok: bool, info: str):
        self._busy = False
        self.btn_sync.setEnabled(True)
        self.btn_refresh.setEnabled(True)
        self.btn_git_refresh.setEnabled(True)
        self.force_check.setEnabled(True)
        self.refresh_git()
        if ok:
            self.progress.setValue(100)
            if self._ask_open_github(info):
                QDesktopServices.openUrl(QUrl(GITHUB_URL + "/tree/" + self.git_state.branch))
        else:
            self.progress.setValue(0)
            QMessageBox.critical(self, "同步失败", info)

    def _ask_open_github(self, info: str) -> bool:
        box = QMessageBox(QMessageBox.Question, "同步完成",
                          "已推送：{}\n\n是否在浏览器中打开 GitHub 查看？".format(info),
                          QMessageBox.NoButton, self)
        btn_yes = box.addButton("打开 GitHub", QMessageBox.YesRole)
        btn_no = box.addButton("暂不打开", QMessageBox.NoRole)
        box.setDefaultButton(btn_yes)
        box.setEscapeButton(btn_no)
        box.exec_()
        return box.clickedButton() is btn_yes
    
    def closeEvent(self, event):
        for mon in (self._speed_monitor, self._latency_monitor):
            try:
                if mon is not None:
                    mon.stop()
            except Exception:
                pass
        super().closeEvent(event)


# ============================================================
# 全局样式表（沿用 animation_adder.py 的视觉语言）
# ============================================================
STYLE = """
* {
    font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans SC", "Segoe UI", sans-serif;
    outline: none;
}
QMainWindow, QDialog, QMessageBox { background: #FBF9FE; }
QWidget { color: #2A2438; }
QLabel { background: transparent; }

/* ── 顶部玻璃栏 ───────────────────────────────────────── */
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

/* ── 作品详情 ─────────────────────────────────────────── */
QLabel#DetailTitle {
    color: #2A2438;
    font-size: 25px;
    font-weight: 700;
}
QLabel#DetailDesc {
    color: #5E5674;
    font-size: 13px;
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

/* ── 按钮 ─────────────────────────────────────────────── */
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

/* ── 复选框 ───────────────────────────────────────────── */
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

/* ── 进度条 ───────────────────────────────────────────── */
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

/* ── 日志内嵌文本框 ───────────────────────────────────── */
QPlainTextEdit#LogText {
    background: rgba(255, 255, 255, 0.62);
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-radius: 14px;
    color: #3A314C;
    font-size: 12px;
    selection-background-color: rgba(139, 111, 212, 0.28);
    selection-color: #2A2438;
}

/* ── 滚动条 ───────────────────────────────────────────── */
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
    app.setApplicationName("项目汇总 · Steve_Alex Project Hub")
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
