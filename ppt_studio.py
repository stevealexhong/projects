# -*- coding: utf-8 -*-
"""
PPT 自动生成 + 批量动画工具（整合版）
====================================
在一个窗口里提供两项功能：
  1. PPT 自动生成：按大纲文本生成排版精美的演示文稿（支持封面取色、逻辑关系版式）
  2. 批量添加动画：给已有 PPT 逐页添加统一的飞入/淡入、飞出/淡出动画
两项功能可独立使用；在「PPT 自动生成」页勾选「生成后加动画」可一键串联。

依赖（按需安装）
    pip install PyQt5
    pip install python-pptx Pillow      # 生成 PPT
    pip install pywin32                 # 批量添加动画（另需 Windows + Microsoft PowerPoint）
"""


import os
import re
import sys
import json as _json
import time as _time
import hashlib
import math
import random
import secrets
import subprocess
import threading
import traceback

try:
    from PyQt5.QtCore import Qt, QRectF, QPointF, pyqtSignal
    from PyQt5.QtGui import (
        QColor, QPainter, QPen, QBrush, QLinearGradient, QRadialGradient,
        QPainterPath, QFont, QPalette, QTextOption, QTextCursor
    )
    from PyQt5.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
        QLabel, QLineEdit, QPushButton, QComboBox, QCheckBox, QPlainTextEdit,
        QProgressBar, QFrame, QFileDialog, QMessageBox, QDialog, QScrollArea,
        QSizePolicy, QTabWidget
    )
except ImportError as _qt_import_err:
    raise SystemExit(
        "缺少依赖 PyQt5，请在命令行执行：\n"
        "    pip install PyQt5\n\n原始错误：" + repr(_qt_import_err)
    )

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
    from pptx.oxml.ns import qn, nsdecls
    from pptx.oxml import parse_xml
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

try:
    from lxml import etree
except Exception:
    etree = None

try:
    from PIL import Image
    HAS_PIL = True
except Exception:
    HAS_PIL = False

try:
    import pythoncom
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    pythoncom = None
    win32com = None
    HAS_WIN32 = False


# ==========================================================

# 第一部分：PowerPoint COM 动画核心

# ==========================================================

# ---------- COM 常量（优先从类型库读取，失败时回退数值） ----------
try:
    from win32com.client import constants as _c
    MSO_ANIM_EFFECT_FLY = _c.msoAnimEffectFly
    MSO_ANIM_EFFECT_FADE = _c.msoAnimEffectFade
    MSO_ANIM_TRIGGER_AFTER_PREVIOUS = _c.msoAnimTriggerAfterPrevious
    MSO_ANIM_TRIGGER_WITH_PREVIOUS = _c.msoAnimTriggerWithPrevious
    MSO_ANIM_TRIGGER_ON_PAGE_CLICK = _c.msoAnimTriggerOnPageClick
    MSO_ANIM_DIRECTION_LEFT = _c.msoAnimDirectionLeft
    MSO_ANIM_DIRECTION_RIGHT = _c.msoAnimDirectionRight
    MSO_ANIM_DIRECTION_UP = _c.msoAnimDirectionUp
    MSO_ANIM_DIRECTION_DOWN = _c.msoAnimDirectionDown
    MSO_TRUE = _c.msoTrue
except Exception:
    MSO_ANIM_EFFECT_FLY = 2
    MSO_ANIM_EFFECT_FADE = 10
    MSO_ANIM_TRIGGER_AFTER_PREVIOUS = 3
    MSO_ANIM_TRIGGER_WITH_PREVIOUS = 2
    MSO_ANIM_TRIGGER_ON_PAGE_CLICK = 1
    MSO_ANIM_DIRECTION_LEFT = 1
    MSO_ANIM_DIRECTION_RIGHT = 2
    MSO_ANIM_DIRECTION_UP = 3
    MSO_ANIM_DIRECTION_DOWN = 4
    MSO_TRUE = -1


def random_fly_direction():
    """随机挑选水平或竖直方向，飞入/飞出起点自动落在屏幕外。"""
    if random.choice(["horizontal", "vertical"]) == "horizontal":
        return random.choice([MSO_ANIM_DIRECTION_LEFT, MSO_ANIM_DIRECTION_RIGHT])
    return random.choice([MSO_ANIM_DIRECTION_UP, MSO_ANIM_DIRECTION_DOWN])


def add_animation(sequence, shape, effect_id, trigger,
                  duration=1.0, direction=None, smooth=True, is_exit=False):
    """添加动画并设置时长、方向、平滑。关键：如果是出场动画，设置 Exit 属性。"""
    effect = sequence.AddEffect(Shape=shape, effectId=effect_id, trigger=trigger)
    effect.Timing.Duration = duration

    if direction is not None:
        effect.EffectParameters.Direction = direction

    if smooth:
        try:
            effect.Timing.SmoothStart = MSO_TRUE
            effect.Timing.SmoothEnd = MSO_TRUE
        except Exception:
            pass

    # 【核心修复】强制将动画设置为“出场”
    if is_exit:
        try:
            effect.Exit = MSO_TRUE
        except Exception as e:
            print("设置出场属性失败（可能是Office版本过低）：", e)

    return effect


def process_pptx(input_path, output_path, progress_cb=None, log_cb=None):
    """后台处理逻辑：打开 PPT，逐页添加动画。"""
    if not HAS_WIN32:
        raise RuntimeError("未安装 pywin32，请先执行：pip install pywin32")

    pythoncom.CoInitialize()
    ppt_app = None
    presentation = None
    try:
        if log_cb:
            log_cb("启动 PowerPoint 进程…")
        ppt_app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            ppt_app.DisplayAlerts = 1
        except Exception:
            pass

        if log_cb:
            log_cb("打开文件：{}".format(input_path))
        try:
            presentation = ppt_app.Presentations.Open(
                input_path, ReadOnly=False, WithWindow=False
            )
        except Exception:
            presentation = ppt_app.Presentations.Open(input_path)

        try:
            ppt_app.WindowState = 2
        except Exception:
            pass

        slide_w = presentation.PageSetup.SlideWidth
        slide_h = presentation.PageSetup.SlideHeight
        tolerance = 5.0
        total = presentation.Slides.Count

        for slide_index, slide in enumerate(presentation.Slides, start=1):
            shapes = []
            for shape in slide.Shapes:
                if (abs(shape.Width - slide_w) < tolerance and
                        abs(shape.Height - slide_h) < tolerance):
                    continue
                shapes.append(shape)

            if log_cb:
                log_cb("第 {} 页：{} 个元素参与动画".format(slide_index, len(shapes)))

            if shapes:
                timeline = slide.TimeLine.MainSequence

                # ---------- 入场（切换后立即 / 其余同步） ----------
                for idx, shape in enumerate(shapes):
                    entry_trigger = (
                        MSO_ANIM_TRIGGER_AFTER_PREVIOUS if idx == 0
                        else MSO_ANIM_TRIGGER_WITH_PREVIOUS
                    )
                    # 入场飞入
                    add_animation(
                        timeline, shape, MSO_ANIM_EFFECT_FLY,
                        entry_trigger, duration=1.0,
                        direction=random_fly_direction(), smooth=True,
                        is_exit=False  # 入场
                    )
                    # 入场淡入
                    add_animation(
                        timeline, shape, MSO_ANIM_EFFECT_FADE,
                        MSO_ANIM_TRIGGER_WITH_PREVIOUS, duration=1.0, smooth=True,
                        is_exit=False
                    )

                # ---------- 出场（第一个点击触发 / 其余同步） ----------
                for idx, shape in enumerate(shapes):
                    exit_trigger = (
                        MSO_ANIM_TRIGGER_ON_PAGE_CLICK if idx == 0
                        else MSO_ANIM_TRIGGER_WITH_PREVIOUS
                    )
                    # 出场飞出
                    add_animation(
                        timeline, shape, MSO_ANIM_EFFECT_FLY,
                        exit_trigger, duration=1.0,
                        direction=random_fly_direction(), smooth=True,
                        is_exit=True  # 【关键】出场
                    )
                    # 出场淡出
                    add_animation(
                        timeline, shape, MSO_ANIM_EFFECT_FADE,
                        MSO_ANIM_TRIGGER_WITH_PREVIOUS, duration=1.0, smooth=True,
                        is_exit=True
                    )

            if progress_cb:
                progress_cb(slide_index, total)

        if log_cb:
            log_cb("保存到：{}".format(output_path))
        presentation.SaveAs(output_path)
    finally:
        try:
            if presentation is not None:
                presentation.Close()
        except Exception:
            pass
        try:
            if ppt_app is not None:
                ppt_app.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()

# ==========================================================

# 第二部分：大纲解析、配色与 PPT 生成核心

# ==========================================================

# ============================================================
# 大纲格式说明（GUI 显示用）
# ============================================================
OUTLINE_SPEC_MD = r"""
# 大纲文本格式规范（修订版）

## 一、页面与文本格式

- 每页以一行 `### 第N页 · 标题` 开头；标题写结论或主题，不要只写“其他”“说明”。
- 封面页/结尾页使用 `**标题**：...`、`**副标题**：...`；封面页**不要**夹带讲稿、视觉建议或多余段落。
- `- ` / `* ` / `+ ` / `· ` 开头为无序列表；`1. ` / `1、` 开头为有序列表。
- `| a | b |` 开头为表格行；`> ` 开头为引用。
- `**标签**：正文` 为带标签段落；`**分组名**`（或 `分组名：标题` 独立一行且无正文）为下一组列表的标题。
- `**视觉建议**：`、`视觉建议：`、`讲稿：`、`**备注**：`、`**讲稿**：` 只进入备注栏（`notes`），**绝不会渲染到幻灯片正文中**。
- 大纲文本末尾不要附带 AI 寒暄或总结说明（如“这个已经严格按照…”）。

## 二、先判断内容逻辑，再写“逻辑关系”提示

每张正文页都要在标题下方单独写一行逻辑关系提示（支持 `**逻辑关系**：流程` 或 `逻辑关系：流程`）：

| 提示值 | 要表达的逻辑 | 正文应该怎么写 |
|---|---|---|
| 流程 | 先做什么、后做什么 | 2–6 个有先后顺序的步骤，用有序列表或“第一步/第二步”等逐条写 |
| 对比 | 两个对象的优劣、异同 | 恰好两个分组（**方案A** / **方案B** 各带一组要点），或“维度｜方案A｜方案B”三列表格 |
| 循环 | 环节首尾相接、反馈迭代 | 3–6 个闭环环节，按循环发生的顺序写成一组要点 |
| 四象限 | 两个维度交叉分类 | 恰好 4 个要点，按左上、右上、左下、右下的顺序写 |
| 层级 | 自下而上支撑或自上而下分解 | 3–5 个层级，按顶层→基层列出；标题注明“自下而上”时按基层→顶层写 |
| 辐射 | 一个核心引出多个并列要素 | 3–6 个围绕核心的要素；中心词写进标题（可加引号），各要素写成一组要点 |
| 并列 | 没有先后、主次或因果的并列信息 | 普通要点、段落或表格；只从通用版式中随机匹配，不强行套关系图 |
| 自动 | 暂时无法判断 | 可省略提示，或写“自动”；生成器按标题关键词推测，可能退回通用版式 |

## 三、内容逻辑的写法要求

1. **一页一个中心**：标题是观点，正文是支撑观点的证据或步骤。
2. **提示必须与正文一致**：写“流程”就要有先后步骤；写“四象限”就必须正好 4 点；数量不符时解析器/版式器会安全退回通用版式且不把控制标签印在页面上。
3. **关系页只放一组关系要点**：选定一种关系提示后，正文只写该组要点（可带一个分组标题）。
4. **顺序就是逻辑**：流程按发生顺序写，循环按环节顺序写，四象限按固定顺序写，层级按指定方向写。
5. **要点等长、同级**：同组要点使用相近的句式与详细程度；小标题用 `**小标题**：说明` 帮图形抓取主干。
6. **版式由系统随机匹配**：同一逻辑关系有多套对应版式，生成时随机抽取且整份不重复。
"""

# ============================================================
# 全局版式常量（16:9）
# ============================================================
SW, SH = 13.333, 7.5
MARGIN_L = 0.75
CONTENT_W = SW - 2 * MARGIN_L

_GEOMETRY_POOL = [MSO_SHAPE.OVAL, MSO_SHAPE.ROUNDED_RECTANGLE]


# ============================================================
# 颜色工具
# ============================================================
def hex2rgb(h):
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def rgb2hex(rgb):
    return "%02X%02X%02X" % (int(rgb[0]), int(rgb[1]), int(rgb[2]))


def rgb2hsl(r, g, b):
    r, g, b = r / 255.0, g / 255.0, b / 255.0
    mx, mn = max(r, g, b), min(r, g, b)
    l = (mx + mn) / 2.0
    if mx == mn:
        return 0.0, 0.0, l
    d = mx - mn
    s = d / (2.0 - mx - mn) if l > 0.5 else d / (mx + mn)
    if mx == r:
        h = (g - b) / d + (6.0 if g < b else 0.0)
    elif mx == g:
        h = (b - r) / d + 2.0
    else:
        h = (r - g) / d + 4.0
    return h / 6.0, s, l


def hsl2rgb(h, s, l):
    h = h % 1.0
    if s <= 0:
        v = int(round(l * 255))
        return v, v, v

    def _h2r(p, q, t):
        t = t % 1.0
        if t < 1 / 6.0:
            return p + (q - p) * 6 * t
        if t < 1 / 2.0:
            return q
        if t < 2 / 3.0:
            return p + (q - p) * (2 / 3.0 - t) * 6
        return p

    q = l * (1 + s) if l < 0.5 else l + s - l * s
    p = 2 * l - q
    r = _h2r(p, q, h + 1 / 3.0)
    g = _h2r(p, q, h)
    b = _h2r(p, q, h - 1 / 3.0)
    return int(round(r * 255)), int(round(g * 255)), int(round(b * 255))


def hue_dist(h1, h2):
    d = abs(h1 - h2) % 1.0
    return min(d, 1.0 - d)


def _blend_hue(h_base, h_target, weight):
    diff = (h_target - h_base + 0.5) % 1.0 - 0.5
    return (h_base + diff * max(0.0, min(1.0, weight))) % 1.0


# ============================================================
# 感知均匀配色（OKLCH）
# ============================================================
def _srgb_to_linear(v):
    v = v / 255.0
    return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4


def _linear_to_srgb(v):
    v = max(0.0, min(1.0, v))
    return v * 12.92 if v <= 0.0031308 else 1.055 * (v ** (1.0 / 2.4)) - 0.055


def rgb2oklch(rgb):
    """sRGB → OKLCH，返回 (感知明度 L, 彩度 C, 色相角 h°)。"""
    r, g, b = (_srgb_to_linear(rgb[0]), _srgb_to_linear(rgb[1]),
               _srgb_to_linear(rgb[2]))
    l = 0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b
    m = 0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b
    s = 0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b
    l_ = math.copysign(abs(l) ** (1.0 / 3.0), l)
    m_ = math.copysign(abs(m) ** (1.0 / 3.0), m)
    s_ = math.copysign(abs(s) ** (1.0 / 3.0), s)
    L = 0.2104542553 * l_ + 0.7936177850 * m_ - 0.0040720468 * s_
    a = 1.9779984951 * l_ - 2.4285922050 * m_ + 0.4505937099 * s_
    b_ = 0.0259040371 * l_ + 0.7827717662 * m_ - 0.8086757660 * s_
    C = math.hypot(a, b_)
    h = math.degrees(math.atan2(b_, a)) % 360.0
    return L, C, h


def oklch2rgb(L, C, h):
    """OKLCH → sRGB；超出色域时沿同一色相降低彩度，避免硬裁切造成色相漂移。"""
    hr = math.radians(h)

    def _linear(c):
        a, b = c * math.cos(hr), c * math.sin(hr)
        l_ = L + 0.3963377774 * a + 0.2158037573 * b
        m_ = L - 0.1055613458 * a - 0.0638541728 * b
        s_ = L - 0.0894841775 * a - 1.2914855480 * b
        l, m, s = l_ ** 3, m_ ** 3, s_ ** 3
        return (4.0767416621 * l - 3.3077115913 * m + 0.2309699292 * s,
                -1.2684380046 * l + 2.6097574011 * m - 0.3413193965 * s,
                -0.0041960863 * l - 0.7034186147 * m + 1.7076147010 * s)

    C = max(0.0, C)
    if not all(-1e-7 <= v <= 1.0 + 1e-7 for v in _linear(C)):
        lo, hi = 0.0, C
        for _ in range(20):
            mid = (lo + hi) / 2.0
            if all(-1e-7 <= v <= 1.0 + 1e-7 for v in _linear(mid)):
                lo = mid
            else:
                hi = mid
        C = lo
    return tuple(int(round(_linear_to_srgb(v) * 255.0)) for v in _linear(C))


def _relative_luminance(rgb):
    r, g, b = (_srgb_to_linear(rgb[0]), _srgb_to_linear(rgb[1]),
               _srgb_to_linear(rgb[2]))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contrast_ratio(a, b):
    la, lb = _relative_luminance(a), _relative_luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def _clamp(v, lo, hi):
    return max(lo, min(hi, v))


def _hue_gap(h1, h2):
    d = abs(h1 - h2) % 360.0
    return min(d, 360.0 - d)


def _shift_hue(h_from, h_to, weight):
    d = (h_to - h_from + 180.0) % 360.0 - 180.0
    return (h_from + d * weight) % 360.0


def _read_rgb_image(image_path):
    """读取为 RGB；透明 PNG 先合成到白底，避免透明区域被误当成深色。"""
    if not HAS_PIL:
        raise RuntimeError("未安装 Pillow，请执行：pip install Pillow")
    img = Image.open(image_path)
    if img.mode in ("RGBA", "LA") or "transparency" in img.info:
        rgba = img.convert("RGBA")
        canvas = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        img = Image.alpha_composite(canvas, rgba).convert("RGB")
    else:
        img = img.convert("RGB")
    return img


# ============================================================
# 莫奈取色（光感取色：主色看高光与鲜艳度，辅色看色相和声）
# ============================================================
def extract_palette(image_path, n=16):
    """按面积提取基础色，保留完整分布；只作为取色证据之一，不再直接决定主题深色底。"""
    img = _read_rgb_image(image_path)
    img.thumbnail((220, 220))
    q = img.quantize(colors=max(4, n))
    raw_palette = q.getpalette()
    pairs = [p for p in q.getcolors() if p is not None]
    pairs.sort(key=lambda x: x[0], reverse=True)

    out = []
    for count, idx in pairs:
        base = idx * 3
        if base + 2 >= len(raw_palette):
            continue
        r, g, b = raw_palette[base:base + 3]
        out.append((count, (r, g, b)))
    return out


def _vivid_color_clusters(image_path):
    """按颜色鲜艳度与明暗对比找“有光感”的色相，防止夜色中的金色灯火被深色背景淹没。"""
    img = _read_rgb_image(image_path)
    img.thumbnail((180, 180))
    pixels = list(img.getdata())
    data = []
    lightness = []
    for rgb in pixels:
        L, C, h = rgb2oklch(rgb)
        lightness.append(L)
        if C >= 0.035 and 0.05 <= L <= 0.987:
            data.append((L, C, h))
    if not data:
        return []
    lightness.sort()
    median_l = lightness[len(lightness) // 2]
    chroma_sorted = sorted(v[1] for v in data)
    c_cut = chroma_sorted[int(len(chroma_sorted) * 0.65)]
    chroma_cut = max(0.065, c_cut)
    bins = [{"w": 0.0, "L": 0.0, "a": 0.0, "b": 0.0} for _ in range(24)]
    for L, C, h in data:
        if C < chroma_cut:
            continue
        boost = 0.5 + 0.5 * _clamp((L - median_l + 0.10) / 0.35, 0.0, 1.0)
        w = (C ** 2) * boost
        i = int(h // 15) % len(bins)
        bucket = bins[i]
        bucket["w"] += w
        bucket["L"] += L * w
        bucket["a"] += C * math.cos(math.radians(h)) * w
        bucket["b"] += C * math.sin(math.radians(h)) * w
    raw = [b["w"] for b in bins]
    # 环形平滑并合并相邻色相，避免同一朵夕照被 15° 网格切成两半。
    smoothed = [raw[(i - 1) % len(bins)] * 0.22 + raw[i] +
                raw[(i + 1) % len(bins)] * 0.22 for i in range(len(bins))]
    if max(smoothed) <= 1e-9:
        return []
    threshold = max(smoothed) * 0.18
    active = [v >= threshold for v in smoothed]
    starts = [i for i in range(len(bins))
              if active[i] and not active[(i - 1) % len(bins)]]
    if all(active):
        starts = [0]
    clusters = []
    for start in starts:
        group = []
        i = start
        while active[i] and i not in group:
            group.append(i)
            i = (i + 1) % len(bins)
        w = sum(bins[j]["w"] for j in group)
        if w <= 0:
            continue
        L = sum(bins[j]["L"] for j in group) / w
        a = sum(bins[j]["a"] for j in group) / w
        b_ = sum(bins[j]["b"] for j in group) / w
        C = math.hypot(a, b_)
        h = math.degrees(math.atan2(b_, a)) % 360.0
        clusters.append({"weight": w, "L": L, "C": C, "h": h,
                         "rgb": oklch2rgb(L, C, h)})
    clusters.sort(key=lambda v: v["weight"], reverse=True)
    return clusters


def _harmony_weight(gap):
    """相邻色最稳妥，柔和的互补/三角色其次；太近的色相不作为辅色。"""
    if gap < 20.0:
        return 0.0
    if gap < 32.0:
        return 0.42 + 0.58 * (gap - 20.0) / 12.0
    if gap <= 78.0:
        return 1.0
    if gap <= 108.0:
        return 0.78
    if gap <= 170.0:
        return 0.70
    if gap <= 195.0:
        return 0.48
    return 0.18


def _pick_colors(palette, vivid_clusters):
    """从照片中选出有主次、能搭成和声的两个色相；灰阶图也有稳健的默认值。"""
    total_count = max(1, sum(count for count, _ in palette))
    source_l = sum(count * rgb2oklch(rgb)[0] for count, rgb in palette) / total_count
    if vivid_clusters:
        primary = vivid_clusters[0]
        accent_h, accent_c, accent_l = primary["h"], primary["C"], primary["L"]
        accent_ref = primary["rgb"]
        source = "vivid"
    else:
        best = None
        for count, rgb in palette:
            L, C, h = rgb2oklch(rgb)
            score = (count ** 0.4) * ((C + 0.002) ** 0.8)
            if best is None or score > best[0]:
                best = (score, L, C, h, rgb)
        if best is not None and best[2] > 0.012:
            _, accent_l, accent_c, accent_h, accent_ref = best
        else:
            accent_l, accent_c, accent_h = 0.62, 0.035, 248.0
            accent_ref = oklch2rgb(accent_l, accent_c, accent_h)
        source = "neutral"

    secondary = None
    secondary_source = "rotate"
    best_score = 0.0
    if vivid_clusters:
        peak_weight = vivid_clusters[0]["weight"]
        for cl in vivid_clusters[1:]:
            gap = _hue_gap(cl["h"], accent_h)
            hw = _harmony_weight(gap)
            if hw <= 0:
                continue
            rel = cl["weight"] / max(peak_weight, 1e-9)
            score = (rel ** 0.55) * hw
            if rel >= 0.09 and score > best_score:
                best_score, secondary = score, cl
                secondary_source = "vivid"

    if secondary is None:
        total = max(1, sum(count for count, _ in palette))
        for count, rgb in palette:
            L, C, h = rgb2oklch(rgb)
            hw = _harmony_weight(_hue_gap(h, accent_h))
            if C < 0.028 or hw <= 0:
                continue
            score = ((count / total) ** 0.40) * (C ** 0.85) * hw
            if score > best_score:
                best_score = score
                secondary = {"L": L, "C": C, "h": h, "rgb": rgb}
                secondary_source = "palette"
        if best_score < 0.018:
            secondary = None

    if secondary is not None:
        secondary_h, secondary_c = secondary["h"], secondary["C"]
        secondary_l = secondary["L"]
        secondary_ref = secondary.get("rgb")
    else:
        rot = 28.0 if accent_h < 325.0 else -32.0
        secondary_h = (accent_h + rot) % 360.0
        secondary_c = max(0.032, min(0.075, 0.032 + 0.28 * accent_c))
        secondary_l = 0.74
        secondary_ref = oklch2rgb(secondary_l, secondary_c, secondary_h)
        secondary_source = "rotate"

    return {
        "accent_h": accent_h, "accent_c": accent_c, "accent_l": accent_l,
        "accent_ref": accent_ref, "source": source,
        "secondary_h": secondary_h, "secondary_c": secondary_c,
        "secondary_l": secondary_l, "secondary_ref": secondary_ref,
        "secondary_source": secondary_source,
        "source_l": source_l,
    }


def extract_color_profile(image_path):
    """返回一张封面图的配色画像，供 PPT 主题与界面动态取色面板共用。"""
    palette = extract_palette(image_path)
    if not palette:
        raise RuntimeError("无法从图片中提取颜色")
    return _pick_colors(palette, _vivid_color_clusters(image_path))


def _image_lightness(image_path):
    """快速估计原图平均感知明度，用于让封面蒙版随原图明暗自动调整。"""
    try:
        img = _read_rgb_image(image_path)
        img.thumbnail((64, 64))
        pixels = list(img.getdata())
        return sum(rgb2oklch(rgb)[0] for rgb in pixels) / max(1, len(pixels))
    except Exception:
        return 0.56


def _compose_light_theme(info, font_name, page_num=True, cover_image=None):
    """把照片色相转译为明亮、克制、有层次的演示主题（不再把整体压成深色）。"""
    h1 = info["accent_h"] % 360.0
    cs = info["accent_c"]
    h2 = info["secondary_h"] % 360.0
    c2s = info["secondary_c"]
    l2s = info.get("secondary_l", 0.65)
    neutral = info.get("source") == "neutral" or cs < 0.025

    # 主强调色：为浅底做可读性校正，同时保留来源色的饱和度个性。
    if neutral:
        ca = _clamp(0.028 + cs * 0.85, 0.030, 0.070)
    else:
        ca = _clamp(0.060 + cs * 0.72, 0.078, 0.158)
    on_accent = oklch2rgb(0.985, min(0.012, ca * 0.06), h1)
    L_accent = 0.57
    while L_accent > 0.34:
        accent = oklch2rgb(L_accent, ca, h1)
        if _contrast_ratio(accent, on_accent) >= 4.8:
            break
        L_accent -= 0.004
    accent = oklch2rgb(L_accent, ca, h1)

    # 辅色：真正取自图片或色相转译的柔和浅彩色，用于横幅、色带与卡片装饰。
    c2 = _clamp(0.043 + c2s * 0.46, 0.045, 0.106)
    l2 = _clamp(0.758 + (l2s - 0.58) * 0.12, 0.730, 0.782)
    accent2 = oklch2rgb(l2, c2, h2)

    # 纸感底色：始终高明度、低彩度；暖图与冷图的差别只在色温与色相，不再变成暗底。
    h_bg = _shift_hue(h1, h2, 0.24)
    c_top = _clamp(0.014 + ca * 0.085, 0.015, 0.027)
    c_bottom = _clamp(0.030 + ca * 0.15, 0.033, 0.053)
    bg_top = oklch2rgb(0.974, c_top, h1)
    bg_bottom = oklch2rgb(0.934, c_bottom, h_bg)
    light = oklch2rgb(0.969, _clamp(0.013 + ca * 0.045, 0.014, 0.022),
                      _shift_hue(h1, h2, 0.12))
    dark = oklch2rgb(0.190, _clamp(0.014 + ca * 0.115, 0.016, 0.034), h1)
    body = oklch2rgb(0.315, _clamp(0.013 + ca * 0.105, 0.015, 0.030), h1)
    c_muted = _clamp(0.016 + ca * 0.085, 0.018, 0.031)
    L_muted = 0.49
    while L_muted > 0.36:
        muted = oklch2rgb(L_muted, c_muted, h1)
        if _contrast_ratio(muted, bg_bottom) >= 4.6:
            break
        L_muted -= 0.004
    muted = oklch2rgb(L_muted, c_muted, h1)
    deco1 = oklch2rgb(0.80, _clamp(0.036 + ca * 0.32, 0.046, 0.078), h1)
    deco2 = oklch2rgb(0.83, _clamp(0.030 + c2 * 0.40, 0.040, 0.070), h2)
    return {
        "accent": hex2rgb(rgb2hex(accent)),
        "accent2": hex2rgb(rgb2hex(accent2)),
        "on_accent": hex2rgb(rgb2hex(on_accent)),
        "dark": hex2rgb(rgb2hex(dark)),
        "body": hex2rgb(rgb2hex(body)),
        "muted": hex2rgb(rgb2hex(muted)),
        "light": hex2rgb(rgb2hex(light)),
        "bg": RGBColor(0xFF, 0xFF, 0xFF),
        "bg_top": hex2rgb(rgb2hex(bg_top)),
        "bg_bottom": hex2rgb(rgb2hex(bg_bottom)),
        "deco1": hex2rgb(rgb2hex(deco1)),
        "deco2": hex2rgb(rgb2hex(deco2)),
        "font": font_name,
        "page_num": page_num,
        "cover_image": cover_image,
        "source_l": info.get("source_l"),
    }


def build_monet_theme(image_path, font_name, page_num=True):
    info = extract_color_profile(image_path)
    return _compose_light_theme(info, font_name,
                                page_num=page_num, cover_image=image_path)


# ============================================================
# 静态主题（无图时）—— 同样只作色种，最终明度由浅色主题统一校正
# ============================================================
THEME_HEX = {
    "酒红": dict(accent="9C3F52", accent2="C79568"),
    "深蓝": dict(accent="295E8C", accent2="5AA6A6"),
    "石绿": dict(accent="3F7661", accent2="B99A6B"),
    "墨黑": dict(accent="434A56", accent2="8B86A6"),
}


def make_cfg(theme_name, font_name, page_num=True):
    t = THEME_HEX.get(theme_name, THEME_HEX["酒红"])
    accent = tuple(hex2rgb(t["accent"]))
    accent2 = tuple(hex2rgb(t["accent2"]))
    l1, c1, h1 = rgb2oklch(accent)
    l2, c2, h2 = rgb2oklch(accent2)
    info = {
        "accent_h": h1, "accent_c": c1, "accent_l": l1,
        "source": "neutral" if theme_name == "墨黑" else "static",
        "secondary_h": h2, "secondary_c": c2, "secondary_l": l2,
        "secondary_source": "static",
    }
    return _compose_light_theme(info, font_name,
                                page_num=page_num, cover_image=None)


# ============================================================
# 文本工具
# ============================================================
def _rich_split(text):
    out = []
    for part in re.split(r"(\*\*.+?\*\*)", text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            out.append((part[2:-2], True))
        else:
            out.append((part, False))
    return out


def plain(t):
    return re.sub(r"\*\*(.+?)\*\*", r"\1", t or "")


def _est_lines(text, width_in, font_pt):
    if not text:
        return 1
    avail = max(1.0, width_in * 72.0)
    wsum = 0.0
    for ch in text:
        wsum += 1.0 if ord(ch) > 0x2E7F else 0.55
    # 微软雅黑的中文全角字宽约等于字号；取 0.94 留出行尾与标点的安全余量。
    per_line = max(1.0, avail * 0.94 / float(font_pt))
    return max(1, int(math.ceil(wsum / per_line)))


def _visual_len(text):
    return sum(2 if ord(c) > 0x2E7F else 1 for c in text or "")


# ============================================================
# 绘图基础
# ============================================================
def _add_rect(slide, x, y, w, h, color):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    try:
        shp.shadow.inherit = False
    except Exception:
        pass
    return shp


def _set_fill_alpha(shape, alpha_pct):
    if etree is None:
        return
    try:
        spPr = shape._element.spPr
        solidFill = spPr.find(qn("a:solidFill"))
        if solidFill is None:
            return
        srgb = solidFill.find(qn("a:srgbClr"))
        if srgb is None:
            return
        for old in srgb.findall(qn("a:alpha")):
            srgb.remove(old)
        al = etree.SubElement(srgb, qn("a:alpha"))
        al.set("val", str(int(alpha_pct * 1000)))
    except Exception:
        pass


def _add_gradient_bg(slide, c1, c2, angle=135):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, Inches(SW), Inches(SH))
    shp.line.fill.background()
    try:
        shp.shadow.inherit = False
    except Exception:
        pass
    try:
        fill = shp.fill
        fill.gradient()
        stops = fill.gradient_stops
        if len(stops) >= 2:
            stops[0].color.rgb = c1
            stops[1].color.rgb = c2
            try:
                stops[0].position = 0.0
                stops[1].position = 1.0
            except Exception:
                pass
        try:
            fill.gradient_angle = angle
        except Exception:
            pass
    except Exception:
        shp.fill.solid()
        shp.fill.fore_color.rgb = c1
    return shp


def _add_gradient_overlay(slide, x, y, w, h, rgb, a1, a2, angle=0):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.line.fill.background()
    try:
        shp.shadow.inherit = False
    except Exception:
        pass
    fill = shp.fill
    fill.gradient()
    stops = fill.gradient_stops
    c = RGBColor(int(rgb[0]), int(rgb[1]), int(rgb[2]))
    if len(stops) >= 2:
        stops[0].color.rgb = c
        stops[1].color.rgb = c
        try:
            stops[0].position = 0.0
            stops[1].position = 1.0
            fill.gradient_angle = angle
        except Exception:
            pass
    if etree is not None:
        try:
            gradFill = shp._element.spPr.find(qn("a:gradFill"))
            if gradFill is not None:
                gsLst = gradFill.find(qn("a:gsLst"))
                gss = gsLst.findall(qn("a:gs"))
                for i, alpha in enumerate([a1, a2]):
                    if i >= len(gss):
                        break
                    srgb = gss[i].find(qn("a:srgbClr"))
                    if srgb is None:
                        continue
                    for old in srgb.findall(qn("a:alpha")):
                        srgb.remove(old)
                    al = etree.SubElement(srgb, qn("a:alpha"))
                    al.set("val", str(int(alpha * 1000)))
        except Exception:
            pass
    return shp


def _textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    shp = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shp.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    return shp, tf


def _set_run_font(run, name):
    if not name:
        return
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        if rPr.find(qn(tag)) is None:
            el = parse_xml('<%s %s typeface="%s"/>' % (tag, nsdecls("a"), name))
            rPr.append(el)


def _set_hanging(p, inch):
    pPr = p._p.get_or_add_pPr()
    v = int(inch * 914400)
    pPr.set("marL", str(v))
    pPr.set("indent", str(-v))


def _add_para(tf, text, size, color, bold=False, font=None, first=False,
              space_before=0, space_after=4, line_spacing=1.3,
              align=PP_ALIGN.LEFT, highlight_color=None):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    try:
        p.line_spacing = line_spacing
    except Exception:
        pass
    for seg, is_bold in _rich_split(text):
        r = p.add_run()
        r.text = seg
        r.font.size = Pt(size)
        r.font.bold = bool(is_bold or bold)
        if is_bold and highlight_color is not None and not bold:
            r.font.color.rgb = highlight_color
        else:
            r.font.color.rgb = color
        _set_run_font(r, font)
    return p


# ============================================================
# 随机几何装饰
# ============================================================
def _jitter_color(base, rng, hue_j=0.015, sat_j=0.05, light_j=0.03):
    h, s, l = rgb2hsl(base[0], base[1], base[2])
    h = (h + rng.uniform(-hue_j, hue_j)) % 1.0
    s = max(0.0, min(0.75, s + rng.uniform(-sat_j, sat_j)))
    l = max(0.24, min(0.90, l + rng.uniform(-light_j, light_j)))
    r, g, b = hsl2rgb(h, s, l)
    return RGBColor(r, g, b)


def _add_random_shape(slide, shape_type, x, y, w, h, color, alpha, rotation=0):
    shp = slide.shapes.add_shape(
        shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    try:
        shp.shadow.inherit = False
    except Exception:
        pass
    if rotation:
        try:
            shp.rotation = rotation
        except Exception:
            pass
    if alpha < 100:
        _set_fill_alpha(shp, alpha)
    return shp


def _add_random_geo(slide, cfg, rng, size_range, alpha_range, anchor_slot=None):
    st = rng.choice(_GEOMETRY_POOL)
    if st == MSO_SHAPE.OVAL:
        d = rng.uniform(*size_range)
        w = h = d
    else:
        if rng.random() < 0.5:
            w = rng.uniform(*size_range)
            h = rng.uniform(SH * 0.35, SH * 0.80)
        else:
            w = rng.uniform(*size_range)
            h = rng.uniform(*size_range)
    if anchor_slot == 0:
        x = rng.uniform(-w * 0.45, -w * 0.10)
        y = rng.uniform(-h * 0.45, SH * 0.25 - h * 0.3)
    elif anchor_slot == 1:
        x = rng.uniform(SW - w * 0.85, SW - w * 0.45)
        y = rng.uniform(-h * 0.40, SH * 0.35 - h * 0.3)
    elif anchor_slot == 2:
        x = rng.uniform(-w * 0.40, SW * 0.30 - w * 0.3)
        y = rng.uniform(SH - h * 0.85, SH - h * 0.45)
    elif anchor_slot == 3:
        x = rng.uniform(SW - w * 0.90, SW - w * 0.45)
        y = rng.uniform(SH - h * 0.90, SH - h * 0.45)
    else:
        x = rng.uniform(-w * 0.35, SW - w * 0.65)
        y = rng.uniform(-h * 0.35, SH - h * 0.65)
    base = rng.choice([cfg["deco1"], cfg["deco2"], cfg["accent2"]])
    color = _jitter_color(base, rng)
    alpha = rng.uniform(*alpha_range)
    rot = 0
    if st == MSO_SHAPE.ROUNDED_RECTANGLE:
        rot = rng.choice([0, 0, 15, -15, 30, -30])
    return _add_random_shape(slide, st, x, y, w, h, color, alpha, rot)


def _decorate(slide, cfg, rng, alpha_scale=1.0):
    try:
        n_shapes = rng.randint(3, 7)
        min_size = SW * 0.40
        max_size = SW * 0.78
        slots = [0, 1, 2, 3, None, None, None]
        rng.shuffle(slots)
        for idx in range(n_shapes):
            if idx == 0:
                a_rng = (14.0 * alpha_scale, 24.0 * alpha_scale)
            elif idx == 1:
                a_rng = (9.0 * alpha_scale, 16.0 * alpha_scale)
            else:
                a_rng = (4.0 * alpha_scale, 9.0 * alpha_scale)
            _add_random_geo(
                slide, cfg, rng,
                size_range=(min_size, max_size),
                alpha_range=a_rng,
                anchor_slot=slots[idx % len(slots)],
            )
    except Exception:
        pass


# ============================================================
# 高度估算 / 字号自适应
# ============================================================
def estimate_height(blocks, w, size):
    total = 0.0
    for b in blocks:
        k = b["kind"]
        if k == "heading":
            total += size * 1.75 / 72 + 0.06
        elif k == "para":
            txt = ("**%s**：" % b["label"] if b.get("label") else "") + b["text"]
            total += _est_lines(plain(txt), w, size) * size * 1.42 / 72 + 0.11
        elif k == "bullets":
            if b.get("label"):
                total += _est_lines(plain(b["label"]), w, size) * size * 1.42 / 72 + 0.08
            for it in b["items"]:
                total += _est_lines(plain(it), w - 0.30, size) * size * 1.42 / 72 + 0.075
        elif k == "quote":
            total += _est_lines(b["text"], w - 0.45, size) * size * 1.42 / 72 + 0.32
        elif k == "table":
            ncol = max(1, len(b["header"]))
            ts = min(size, 12)
            colw = w / float(ncol)
            for r in [b["header"]] + b["rows"]:
                rl = max([_est_lines(plain(c), colw - 0.22, ts) for c in r] + [1])
                total += rl * ts * 1.40 / 72 + 0.13
            total += 0.12
    return total


def choose_size(blocks, w, h):
    for sz in (22, 21, 20, 19, 18, 17, 16, 15, 14, 13, 12, 11, 10, 9):
        if estimate_height(blocks, w, sz) <= h * 0.98:
            return sz
    return 9


# ============================================================
# 内容块绘制
# ============================================================
def _draw_table(slide, b, x, y, w, size, cfg):
    header = [plain(c) for c in b["header"]]
    rows = [[plain(c) for c in r] for r in b["rows"]]
    ncol = max(1, len(header))
    tsize = min(size, 12)
    colw = w / float(ncol)
    heights = []
    hl = max([_est_lines(c, colw - 0.22, tsize) for c in header] + [1])
    heights.append(hl * tsize * 1.40 / 72 + 0.14)
    for r in rows:
        rl = max([_est_lines(c, colw - 0.22, tsize) for c in r] + [1])
        heights.append(rl * tsize * 1.40 / 72 + 0.14)
    total = sum(heights)
    gt = slide.shapes.add_table(len(heights), ncol,
                                Inches(x), Inches(y), Inches(w), Inches(total))
    tbl = gt.table
    for i in range(ncol):
        tbl.columns[i].width = Inches(colw)
    for i, hh in enumerate(heights):
        tbl.rows[i].height = Inches(hh)
    for ri in range(len(heights)):
        for ci in range(ncol):
            cell = tbl.cell(ri, ci)
            if ri == 0:
                txt = header[ci] if ci < len(header) else ""
            else:
                rr = rows[ri - 1]
                txt = rr[ci] if ci < len(rr) else ""
            cell.margin_left = Inches(0.09)
            cell.margin_right = Inches(0.09)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if ri == 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = txt
            r.font.size = Pt(tsize)
            r.font.bold = (ri == 0)
            _set_run_font(r, cfg["font"])
            cell.fill.solid()
            if ri == 0:
                cell.fill.fore_color.rgb = cfg["accent"]
                r.font.color.rgb = cfg.get("on_accent", cfg["dark"])
            else:
                cell.fill.fore_color.rgb = (
                    cfg["light"] if ri % 2 == 0 else cfg["bg_bottom"])
                r.font.color.rgb = cfg["body"]
    return total


def draw_blocks(slide, blocks, x, y, w, size, cfg):
    cy = y
    font = cfg["font"]
    for b in blocks:
        k = b["kind"]
        if k == "heading":
            _, tf = _textbox(slide, x, cy, w, size * 1.7 / 72 + 0.10)
            _add_para(tf, b["text"], size * 1.02, cfg["accent"], bold=True,
                      font=font, first=True, space_after=0)
            cy += size * 1.75 / 72 + 0.06
        elif k == "para":
            txt = ("**%s**：" % b["label"] if b.get("label") else "") + b["text"]
            lines = _est_lines(plain(txt), w, size)
            hh = lines * size * 1.42 / 72
            _, tf = _textbox(slide, x, cy, w, hh + 0.12)
            _add_para(tf, txt, size, cfg["body"], font=font,
                      first=True, line_spacing=1.35, space_after=0,
                      highlight_color=cfg["dark"])
            cy += hh + 0.11
        elif k == "bullets":
            if b.get("label"):
                lbl_h = _est_lines(plain(b["label"]), w, size) * size * 1.42 / 72
                # 分栏续接的半组只保留同名标签的占位高度，不重复显示标签。
                if not b.get("label_spacer"):
                    _, tf = _textbox(slide, x, cy, w, lbl_h + 0.10)
                    _add_para(tf, b["label"], size, cfg["accent"], bold=True,
                              font=font, first=True, space_after=0)
                cy += lbl_h + 0.08
            for it in b["items"]:
                lines = _est_lines(plain(it), w - 0.30, size)
                hh = lines * size * 1.42 / 72
                _, tf = _textbox(slide, x, cy, w, hh + 0.08)
                p = _add_para(tf, "• " + it, size, cfg["body"], font=font,
                              first=True, line_spacing=1.35, space_after=0,
                              highlight_color=cfg["dark"])
                _set_hanging(p, 0.26)
                cy += hh + 0.075
        elif k == "quote":
            lines = _est_lines(b["text"], w - 0.45, size)
            hh = lines * size * 1.42 / 72 + 0.20
            _add_rect(slide, x, cy, 0.055, hh, cfg["accent"])
            _, tf = _textbox(slide, x + 0.25, cy + 0.08, w - 0.45, hh)
            _add_para(tf, b["text"], size, cfg["dark"], font=font,
                      first=True, line_spacing=1.40, space_after=0)
            cy += hh + 0.12
        elif k == "table":
            cy += _draw_table(slide, b, x, cy, w, size, cfg) + 0.12
    return cy


# ============================================================
# 页面画像 & 版式池（新增核心）
# ============================================================
def _page_profile(d, w=CONTENT_W):
    """对一页的内容做量化画像，供版式选择使用。"""
    blocks = d.get("blocks") or []
    title = plain(d.get("title") or "")
    body_h14 = estimate_height(blocks, w, 14) if blocks else 0.0
    body_h18 = estimate_height(blocks, w, 18) if blocks else 0.0

    n_table = sum(1 for b in blocks if b["kind"] == "table")
    n_quote = sum(1 for b in blocks if b["kind"] == "quote")
    n_bullets = sum(len(b.get("items", [])) for b in blocks if b["kind"] == "bullets")
    n_para = sum(1 for b in blocks if b["kind"] == "para")
    n_heading = sum(1 for b in blocks if b["kind"] == "heading")
    n_labels = sum(1 for b in blocks if b.get("label"))
    char_cnt = sum(len(plain(b.get("text", ""))) for b in blocks if b["kind"] == "para")
    char_cnt += sum(len(plain(i)) for b in blocks if b["kind"] == "bullets" for i in b["items"])
    char_cnt += sum(len(plain(b.get("text", ""))) for b in blocks if b["kind"] == "quote")

    title_vis_len = _visual_len(title)
    title_lines_24 = _est_lines(title, CONTENT_W, 24) if title else 0

    return {
        "title_len": len(title),
        "title_vis_len": title_vis_len,
        "title_lines_24": title_lines_24,
        "body_h14": body_h14,
        "body_h18": body_h18,
        "body_chars": char_cnt,
        "n_table": n_table,
        "n_quote": n_quote,
        "n_bullets": n_bullets,
        "n_para": n_para,
        "n_heading": n_heading,
        "n_labels": n_labels,
        "n_blocks": len(blocks),
    }


def _classify_page(p):
    """根据画像判定页面类型，对应一组候选版式。"""
    # 表格优先
    if p["n_table"] >= 1:
        return "table_dense" if p["body_h14"] >= 4.2 else "table_light"
    # 金句页：只有 1 条引用，且其他块少
    if p["n_quote"] >= 1 and p["body_h14"] <= 3.2 and p["n_para"] + p["n_bullets"] <= 3:
        return "quote_focus"
    # 内容密度
    if p["body_h14"] >= 6.2:
        return "very_dense"
    if p["body_h14"] >= 4.2:
        return "dense"
    # 文字少但标题长
    if p["body_h14"] <= 1.6 and p["title_vis_len"] >= 32:
        return "big_title_light"
    # 文字少
    if p["body_h14"] <= 2.4:
        return "light"
    return "normal"


# ============================================================
# 逻辑关系识别：让「内容结构」决定「图形结构」
# ============================================================
_REL_COMPARE_RE = re.compile(
    r"(对比|比较|优劣|利弊|优缺点|异同|区别|差异|正反|两面|取舍|权衡|"
    r"还是|如何选|怎么选|选哪个|\bvs\.?\b|\bversus\b|方案\s*[abAB]|"
    r"方案[一二12]|路径\s*[abAB])", re.I)
_REL_CMP_LEFT_RE = re.compile(
    r"(优势|优点|长处|机会|收益|支持|赞成|正面|利好|现状|保留|自建|现有|原因|问题|痛点|过去|之前|内部)")
_REL_CMP_RIGHT_RE = re.compile(
    r"(劣势|缺点|短板|威胁|成本|风险|挑战|反对|负面|目标|替代|采购|外包|对策|措施|结果|成效|未来|之后|外部)")
_REL_CYCLE_RE = re.compile(
    r"(闭环|循环|回路|飞轮|PDCA|生命周期|迭代|正反馈|负反馈|反馈回路|良性循环)", re.I)
_REL_QUADRANT_RE = re.compile(r"(四象限|象限|矩阵|SWOT|2\s*[x×X*]\s*2|四格)", re.I)
_REL_HIERARCHY_RE = re.compile(
    r"(金字塔|层级|层次|分层|递进|阶梯|自下而上|自上而下|由下而上|由上而下|"
    r"从下到上|从上到下|[三四五六\d]+层(?:模型|架构|体系|结构|支撑))")
_REL_HUB_RE = re.compile(
    r"(核心要素|关键要素|主要要素|构成要素|组成要素|核心组成|主要组成|核心构成|"
    r"主要构成|核心支柱|关键支柱|四大支柱|五大支柱|围绕|放射|辐射|星型|"
    r"有机整体|整体框架|系统框架|能力模型|要素模型|支撑体系|能力体系|"
    r"全景图|框架图)")
_REL_PROCESS_RE = re.compile(
    r"(流程|步骤|工序|工作流|实施路径|操作路径|执行路径|路线图|时间线|时间轴|"
    r"发展历程|历程|沿革|里程碑|推进计划|行动计划|实施计划|分步实施|"
    r"先后顺序|依次|第一步|第二阶段)")
_REL_ORDER_NUM_RE = re.compile(r"^\s*(\d+)\s*[\.、．\)）]\s*")
_RELATION_KINDS = (
    "process_flow", "comparison", "cycle_loop", "quadrant_matrix",
    "hierarchy_levels", "hub_spoke",
)


def _strip_order_number(text):
    return _REL_ORDER_NUM_RE.sub("", (text or "").strip(), count=1)


def _is_ordered_items(items):
    hits = sum(1 for it in items if _REL_ORDER_NUM_RE.match(it or ""))
    return hits >= max(2, int(math.ceil(len(items) * 0.75)))


def _single_relation_items(d):
    """只在一张幻灯片恰好是一组并列要点时返回 (items, label, origin)。"""
    blocks = d.get("blocks") or []
    if not blocks:
        return None
    bullets = [b for b in blocks if b.get("kind") == "bullets" and b.get("items")]
    paras = [b for b in blocks if b.get("kind") == "para" and b.get("text")]
    other = [b for b in blocks if b.get("kind") not in ("bullets", "para", "heading")]
    if other:
        return None
    if len(bullets) == 1 and not paras:
        b = bullets[0]
        items = list(b.get("items") or [])
        return (items, plain(b.get("label") or ""), "bullets") if items else None
    if bullets:
        return None
    named = [b for b in paras if b.get("label")]
    if len(named) == len(paras) and 3 <= len(named) <= 6:
        items = ["**%s**：%s" % (plain(b["label"]), b["text"]) for b in named]
        return items, "", "named_paras"
    if not named and 3 <= len(paras) <= 5:
        return [b["text"] for b in paras], "", "paras"
    return None


def _comparison_sides(d, force_cue=False):
    """从两个并列分组或「维度｜方案A｜方案B」表中取出对比双方。"""
    blocks = d.get("blocks") or []
    title = plain(d.get("title") or "")
    cue = bool(force_cue or _REL_COMPARE_RE.search(title))
    tables = [b for b in blocks if b.get("kind") == "table"]
    if len(tables) == 1 and not any(
            b.get("kind") in ("bullets", "para", "quote") for b in blocks):
        t = tables[0]
        header = [plain(c) for c in t.get("header") or []]
        rows = [[plain(c) for c in r] for r in t.get("rows") or []]
        alt_re = re.compile(r"(方案|模式|方式|路径|策略|产品|选项|类型|路线|做法|方法|"
                            r"[AB甲乙]|现状|目标|之前|之后|过去|未来|优势|劣势)")
        alt_headers = (len(header) == 3 and bool(alt_re.search(header[1]))
                       and bool(alt_re.search(header[2])))
        if len(header) == 3 and rows and (cue or alt_headers):
            sides = []
            for col in (1, 2):
                items = []
                for row in rows:
                    if col >= len(row):
                        continue
                    dim = row[0].strip() if row else ""
                    val = row[col].strip()
                    if not val:
                        continue
                    items.append(("**%s**：%s" % (dim, val)) if dim else val)
                if items:
                    sides.append({"label": header[col] or ("方案 A" if col == 1 else "方案 B"),
                                  "items": items})
            if len(sides) == 2:
                return sides
        return None
    groups = []
    for b in blocks:
        if b.get("kind") == "bullets" and b.get("label") and b.get("items"):
            groups.append({"label": plain(b["label"]), "items": list(b["items"])})
        elif b.get("kind") == "para" and b.get("label") and b.get("text"):
            groups.append({"label": plain(b["label"]), "items": [b["text"]]})
    if len(groups) != 2:
        return None
    left, right = groups[0]["label"], groups[1]["label"]
    paired = bool(_REL_CMP_LEFT_RE.search(left + right)
                  and _REL_CMP_RIGHT_RE.search(left + right))
    alt_re = re.compile(r"(方案|模式|方式|路径|策略|产品|选项|类型|路线|做法|方法|"
                        r"[AB甲乙12一二]\s*$|方案\s*[AB甲乙12一二]|[甲乙]\s*方)")
    pair_like = bool(alt_re.search(left) and alt_re.search(right))
    if cue or paired or pair_like:
        return groups
    return None


def _hierarchy_bottom_up(items, ctx):
    """把层级条目排成「底层 → 顶层」；有明确关键词时以关键词为准。"""
    def rank(text):
        t = plain(text)
        if re.search(r"(顶层|最高|愿景|战略|引领|上层|总目标|核心层|指南针|使命)", t):
            return 3
        if re.search(r"(中层|战术|业务|支撑|桥梁|机制|平台|能力|流程|资源)", t):
            return 2
        if re.search(r"(底层|基础|基层|执行|保障|底座|根基|土壤|落地|操作|一线)", t):
            return 1
        return None
    ranks = [rank(it) for it in items]
    if sum(r is not None for r in ranks) >= max(2, len(items) - 1) and len(set(r for r in ranks if r is not None)) >= 2:
        return [it for _, it in sorted(zip(ranks, items), key=lambda p: (p[0] is None, p[0] or 0))]
    if re.search(r"(自上而下|由上而下|从上到下|从顶层|顶层先行)", ctx):
        return list(reversed(items))
    if re.search(r"(自下而上|由下而上|从下到上|从底层|基础先行)", ctx):
        return list(items)
    # 金字塔类大纲通常先写顶层再写基层；绘图时自底向上叠放。
    return list(reversed(items))


def _hub_label_from(d, label=""):
    title = plain(d.get("title") or "")
    m = re.search(r"[「“\"]([^」”\"]{2,8})[」”\"]", title)
    if m:
        return m.group(1)
    generic = re.compile(r"(要素|维度|支柱|环节|组成|构成|框架|模型|体系|关系|逻辑)")
    if "：" in title or ":" in title:
        head, tail = re.split(r"[：:]", title, maxsplit=1)
        tail = re.sub(r"^(?:一个|一种|一套|这个|该|整个|几个)+", "", tail.strip())
        if 2 <= len(tail) <= 8 and not generic.search(tail):
            return tail
        if 2 <= len(tail) <= 5 and tail in ("有机整体", "完整闭环"):
            return tail
        head = re.sub(r"^(?:关于|打造|构建)", "", head.strip())
        if 2 <= len(head) <= 8:
            return head
    m = re.match(r"^(.{2,8}?)的(?:[三四五六七八九十\d]+(?:大|个|项|条|种|类)?|几个?)?(?:核心|关键|主要)?"
                 r"(?:要素|组成|构成|维度|支柱|逻辑|框架|模型|体系|关系|环节)", title)
    if m:
        return m.group(1).strip()
    if label and 2 <= len(label) <= 6 and not generic.search(label):
        return label
    return "核心"


def _cycle_hub_from(d):
    s = plain(d.get("title") or "") + " " + " ".join(
        plain(b.get("label") or "") for b in (d.get("blocks") or []) if b.get("label"))
    s += " " + (d.get("logic_hint_raw") or "")
    if re.search(r"PDCA", s, re.I):
        return "PDCA"
    for token in ("正反馈", "负反馈", "飞轮", "生命周期", "闭环", "反馈", "迭代", "循环"):
        if token in s:
            return token
    return "循环"


def _detect_relation(d, profile=None):
    """返回识别到的逻辑关系；置信度不足时返回 None，不强行套模板。

    d["logic_hint"] 是解析大纲时归一化后的显式提示，优先级高于标题关键词。
    """
    if not d or d.get("is_cover"):
        return None
    hint = d.get("logic_hint")
    if hint == "parallel":
        return None
    forced = hint if hint in _RELATION_KINDS else None
    sides = _comparison_sides(d, force_cue=(forced == "comparison"))
    if sides and forced in (None, "comparison"):
        return {"kind": "comparison", "sides": sides}
    if forced == "comparison":
        return None
    sr = _single_relation_items(d)
    if not sr:
        return None
    items, label, origin = sr
    title = plain(d.get("title") or "")
    ctx = title + " " + label + " " + (d.get("logic_hint_raw") or "")
    n = len(items)

    # 用户明确写了“逻辑关系”时，以提示为准，不再让标题里的其他关键词抢占。
    if forced == "cycle_loop":
        if 3 <= n <= 6:
            return {"kind": "cycle_loop", "items": items, "hub": _cycle_hub_from(d),
                    "label": label}
        return None
    if forced == "quadrant_matrix":
        if n == 4:
            return {"kind": "quadrant_matrix", "items": items, "label": label}
        return None
    if forced == "hierarchy_levels":
        if 3 <= n <= 5:
            return {"kind": "hierarchy_levels", "items": items,
                    "items_bottom_up": _hierarchy_bottom_up(items, ctx), "label": label}
        return None
    if forced == "hub_spoke":
        if 3 <= n <= 6:
            return {"kind": "hub_spoke", "items": items,
                    "hub": _hub_label_from(d, label), "label": label}
        return None
    if forced == "process_flow":
        if 2 <= n <= 6:
            return {"kind": "process_flow", "items": items, "label": label,
                    "ordered": _is_ordered_items(items)}
        return None
    if forced:
        return None

    # 以下是“未写提示 / 写自动 / 并列”时的启发式识别。
    if 3 <= n <= 6 and _REL_CYCLE_RE.search(ctx):
        return {"kind": "cycle_loop", "items": items, "hub": _cycle_hub_from(d),
                "label": label}
    if n == 4 and _REL_QUADRANT_RE.search(ctx):
        return {"kind": "quadrant_matrix", "items": items, "label": label}
    if 3 <= n <= 5 and _REL_HIERARCHY_RE.search(ctx):
        return {"kind": "hierarchy_levels", "items": items,
                "items_bottom_up": _hierarchy_bottom_up(items, ctx), "label": label}
    if 3 <= n <= 6 and _REL_HUB_RE.search(ctx):
        return {"kind": "hub_spoke", "items": items,
                "hub": _hub_label_from(d, label), "label": label}
    if 3 <= n <= 5 and (_is_ordered_items(items) or _REL_PROCESS_RE.search(ctx)):
        # 无名段落只在有明确流程/时间线索时启用，避免误伤普通正文页。
        if origin == "paras" and not _REL_PROCESS_RE.search(ctx):
            return None
        return {"kind": "process_flow", "items": items, "label": label,
                "ordered": _is_ordered_items(items)}
    return None


# ============================================================
# 封面变体
# ============================================================
COVER_VARIANTS = ["cover_a", "cover_b", "cover_c"]
_COVER_ALIGN = {
    "cover_a": PP_ALIGN.LEFT,
    "cover_b": PP_ALIGN.CENTER,
    "cover_c": PP_ALIGN.RIGHT,
}


def _fit_title_size(text, width_in, base, max_lines=2):
    s = base
    while s >= 20:
        if _est_lines(plain(text), width_in, s) <= max_lines:
            return s
        s -= 4
    return 16


def _collect_cover_items(d):
    items = []
    for b in d["blocks"]:
        if b["kind"] == "bullets":
            items.extend(b["items"])
        elif b["kind"] == "para" and b.get("label") and b["label"] not in (
                "视觉建议", "制作提示", "备注", "讲稿", "标题", "主标题", "副标题", "副题"):
            items.append("%s：%s" % (b["label"], b["text"]))
    return items


def _add_cover_picture(slide, path):
    if HAS_PIL:
        try:
            with Image.open(path) as im:
                iw, ih = im.size
            ratio_img = float(iw) / max(1, ih)
            ratio_tgt = SW / SH
            pic = slide.shapes.add_picture(path, 0, 0, Inches(SW), Inches(SH))
            if ratio_img > ratio_tgt:
                c = (1.0 - ratio_tgt / ratio_img) / 2.0
                pic.crop_left = c
                pic.crop_right = c
            else:
                c = (1.0 - ratio_img / ratio_tgt) / 2.0
                pic.crop_top = c
                pic.crop_bottom = c
            return pic
        except Exception:
            pass
    return slide.shapes.add_picture(path, 0, 0, Inches(SW), Inches(SH))


def render_cover(prs, d, cfg, rng, cover_variant="cover_a"):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    img = cfg.get("cover_image")
    title = d.get("title") or "演示文稿"
    sub = d.get("subtitle", "")
    items = _collect_cover_items(d)
    align = _COVER_ALIGN.get(cover_variant, PP_ALIGN.LEFT)

    if img and os.path.exists(img):
        _add_cover_picture(s, img)
        _decorate(s, cfg, rng, alpha_scale=0.55)
        # 浅色主题的封面用“光感蒙版”：原图越暗，奶白/浅彩的罩染越强；
        # 高调照片则保留更多花瓣、水纹等细节，而不是套用同一档透明度。
        veil = cfg["bg_bottom"]
        rgb = (veil[0], veil[1], veil[2])
        src_l = cfg.get("source_l")
        if src_l is None:
            src_l = _image_lightness(img)
        darkness = _clamp((0.78 - src_l) / 0.55, 0.0, 1.0)
        if cover_variant == "cover_c":
            _add_gradient_overlay(s, 0, 0, SW, SH, rgb,
                                  58 + 24 * darkness, 80 + 16 * darkness, angle=0)
        elif cover_variant == "cover_b":
            mid = 68 + 22 * darkness
            _add_gradient_overlay(s, 0, 0, SW, SH, rgb, mid, mid, angle=0)
        else:
            _add_gradient_overlay(s, 0, 0, SW, SH, rgb,
                                  72 + 22 * darkness, 58 + 28 * darkness, angle=0)
        _add_rect(s, 0, 0, SW, 0.09, cfg["accent"])
        _add_rect(s, 0, SH - 0.09, SW, 0.09, cfg["accent"])
        if cover_variant == "cover_c":
            tx, tw = SW - 1.10 - 8.4, 8.4
        elif cover_variant == "cover_b":
            tw = 9.0
            tx = (SW - tw) / 2
        else:
            tx, tw = 1.10, 8.4
        tsize = _fit_title_size(title, tw, 36, max_lines=2)
        _, tf = _textbox(s, tx, 1.95, tw, 1.9)
        _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
                  first=True, line_spacing=1.20, align=align)
        if sub:
            _, tf = _textbox(s, tx, 3.85, tw, 0.62)
            _add_para(tf, sub, 18, cfg["body"], font=cfg["font"], first=True,
                      align=align)
        if cover_variant == "cover_b":
            bx = SW / 2 - 1.4
        elif cover_variant == "cover_c":
            bx = tx + tw - 2.8
        else:
            bx = tx
        _add_rect(s, bx, 4.50, 2.8, 0.05, cfg["accent"])
        yy = 4.92
        for it in items[:6]:
            _, tf = _textbox(s, tx, yy, tw, 0.40)
            _add_para(tf, "• " + plain(it), 14, cfg["body"], font=cfg["font"],
                      first=True, space_after=0, align=align)
            yy += 0.42
    else:
        angle = rng.choice([120, 135, 150])
        _add_gradient_bg(s, cfg["bg_top"], cfg["bg_bottom"], angle)
        _decorate(s, cfg, rng, alpha_scale=1.0)
        if cover_variant == "cover_c":
            _add_rect(s, SW - 0.22, 0, 0.22, SH, cfg["accent"])
        else:
            _add_rect(s, 0, 0, 0.22, SH, cfg["accent"])
        _add_rect(s, 0, 0, SW, 0.09, cfg["accent"])
        if cover_variant == "cover_c":
            tx, tw = SW - 1.25 - 10.9, 10.9
        elif cover_variant == "cover_b":
            tw = 10.9
            tx = (SW - tw) / 2
        else:
            tx, tw = 1.25, 10.9
        tsize = _fit_title_size(title, tw, 38, max_lines=2)
        _, tf = _textbox(s, tx, 1.90, tw, 1.9)
        _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
                  first=True, line_spacing=1.20, align=align)
        if sub:
            _, tf = _textbox(s, tx, 3.72, tw, 0.62)
            _add_para(tf, sub, 19, cfg["muted"], font=cfg["font"], first=True,
                      align=align)
        if cover_variant == "cover_b":
            bx = SW / 2 - 1.4
        elif cover_variant == "cover_c":
            bx = tx + tw - 2.8
        else:
            bx = tx
        _add_rect(s, bx, 4.42, 2.8, 0.05, cfg["accent"])
        yy = 4.85
        for it in items[:6]:
            _, tf = _textbox(s, tx, yy, tw, 0.40)
            _add_para(tf, "• " + plain(it), 14, cfg["body"], font=cfg["font"],
                      first=True, space_after=0, align=align)
            yy += 0.42
    return s


# ============================================================
# 通用版式组件
# ============================================================
def _pagenum(slide, cfg, page_no, total, color=None):
    if cfg.get("page_num"):
        _, tf = _textbox(slide, SW - 1.45, SH - 0.52, 0.95, 0.32)
        _add_para(tf, "%02d / %02d" % (page_no, total), 10,
                  color or cfg["muted"],
                  font=cfg["font"], first=True, align=PP_ALIGN.RIGHT)


def _page_chrome(slide, cfg, rng, alpha_scale=0.90, top_bar=True,
                 left_rail=None, right_rail=None):
    angle = rng.choice([120, 135, 150])
    _add_gradient_bg(slide, cfg["bg_top"], cfg["bg_bottom"], angle)
    _decorate(slide, cfg, rng, alpha_scale)
    if top_bar:
        _add_rect(slide, 0, 0, SW, 0.10, cfg["accent"])
    if left_rail:
        _add_rect(slide, 0, 0, left_rail, SH, cfg["accent"])
    if right_rail:
        _add_rect(slide, SW - right_rail, 0, right_rail, SH, cfg["accent"])


def _title_with_rule(slide, d, page_no, cfg, x, w, y, bar_x, rule_y,
                     rule_w, size, align=PP_ALIGN.LEFT):
    title = d.get("title") or ("第 %d 页" % page_no)
    _, tf = _textbox(slide, x, y, w, 0.85)
    _add_para(tf, title, size, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0, align=align)
    _add_rect(slide, bar_x, rule_y, rule_w, 0.055, cfg["accent"])


def _body_autofit(d, w, y, h_max, align="top"):
    """根据正文量返回 (字号, 实际高, 起始 y)，实现文本框自适应。"""
    size = choose_size(d["blocks"], w, h_max)
    actual = estimate_height(d["blocks"], w, size)
    if align == "center":
        y0 = y + max(0.0, (h_max - actual) / 2.0)
    elif align == "bottom":
        y0 = y + max(0.0, h_max - actual)
    else:
        y0 = y
    return size, actual, y0


def _balance_split(blocks, eval_w=CONTENT_W, eval_size=12):
    n = len(blocks)
    if n < 2:
        # 只有一个项目符号列表时，把列表按文字量拆到两栏，让 split / two_column
        # 也能服务最常见的“标题 + 一组要点”页面，而不是永远只落在左栏。
        if n == 1 and blocks[0].get("kind") == "bullets":
            items = list(blocks[0].get("items") or [])
            if len(items) >= 2:
                weights = [max(1, _visual_len(plain(it))) + 6 for it in items]
                label = blocks[0].get("label")
                label_w = (max(1, _visual_len(plain(label))) + 8) if label else 0
                total = sum(weights) + label_w
                best = None
                for cut in range(1, len(items)):
                    left_w = label_w + sum(weights[:cut])
                    diff = abs(left_w - (total - left_w))
                    if best is None or diff < best[0]:
                        best = (diff, cut)
                cut = best[1]
                left = dict(blocks[0])
                left["items"] = items[:cut]
                right = dict(blocks[0])
                right["items"] = items[cut:]
                if label:
                    right["label_spacer"] = True
                return [left], [right]
        return blocks, []
    hs = [estimate_height([b], eval_w, eval_size) for b in blocks]
    total = sum(hs)
    if total <= 0:
        return blocks[:1], blocks[1:]
    target = total / 2.0
    cum = 0.0
    cut = n
    for i in range(n):
        cum += hs[i]
        if cum >= target:
            cut = i + 1
            break
    if cut == n and n >= 2:
        cut = n - 1
    if cut < 1:
        cut = 1
    return blocks[:cut], blocks[cut:]


# ============================================================
# 关系图形基础组件（卡片、连接线、卡片内文字自适应）
# ============================================================
def _mix_rgb(a, b, amount):
    amount = _clamp(amount, 0.0, 1.0)
    return RGBColor(*(int(round(a[i] * (1.0 - amount) + b[i] * amount))
                      for i in range(3)))


def _best_text_color(bg, cfg):
    """在近白与深墨之间选择与底色对比度更高的一个。"""
    light = tuple(cfg.get("on_accent", cfg["light"]))
    dark = tuple(cfg["dark"])
    bg = tuple(bg)
    return (cfg.get("on_accent", cfg["light"])
            if _contrast_ratio(bg, light) >= _contrast_ratio(bg, dark)
            else cfg["dark"])


def _add_connector(slide, x1, y1, x2, y2, color, width=1.3):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                       Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = color
    conn.line.width = Pt(width)
    return conn


def _split_card_item(text):
    """把「**小标题**：说明」拆成视觉标题与正文；也兼容普通冒号与编号前缀。"""
    s = _strip_order_number((text or "").strip())
    title = ""
    body = ""
    m = re.match(r"^\*\*(.+?)\*\*(.*)$", s, re.S)
    if m:
        title = m.group(1).strip()
        body = re.sub(r"^[\s：:，,、\-—–]+", "", m.group(2)).strip()
        body = re.sub(r"^(?:是|就是|即|指|包括|主要包括)\s*", "", body, count=1).strip()
        mm = re.match(r"^([^：:]{1,12})[：:]\s*(.+)$", title)
        if mm and not body:
            title, body = mm.group(1).strip(), mm.group(2).strip()
        elif mm and re.search(r"(第.+步|步骤|阶段|环节|层级|层|方案|模式)", mm.group(1)):
            # 「第一步：需求调研」这种把序号写成小标题前缀的格式
            title = mm.group(2).strip()
    else:
        mm = re.match(r"^([^：:]{1,16})[：:]\s*(.+)$", s, re.S)
        if mm:
            title, body = mm.group(1).strip(), mm.group(2).strip()
        else:
            body = s
    body = re.sub(r"^[\s；;，,、。\.\-—–]+", "", body).strip()
    if title and len(title) > 24:
        body = title + ("：" + body if body else "")
        title = ""
    if not title and body and len(body) <= 14 and "，" not in body:
        title, body = body, ""
    return title, body


def _draw_info_text(slide, raw, x, y, w, h, cfg, title_color=None,
                    body_color=None, max_title=18, max_body=13,
                    min_title=12, min_body=9, align=PP_ALIGN.LEFT,
                    vertical_center=False):
    """在固定画框里自动缩放标题与正文，保持卡片排版完整。"""
    title, body = _split_card_item(raw)
    if not title and not body:
        return
    title_color = title_color or cfg["dark"]
    body_color = body_color or cfg["body"]
    chosen = None
    for ts in range(max_title, min_title - 1, -1):
        for bs in range(max_body, min_body - 1, -1):
            tl = _est_lines(plain(title), w, ts) if title else 0
            bl = _est_lines(plain(body), w, bs) if body else 0
            th = tl * ts * 1.22 / 72.0 if title else 0.0
            bh = bl * bs * 1.32 / 72.0 if body else 0.0
            gap = ts * 0.28 / 72.0 if title and body else 0.0
            if th + bh + gap <= h + 0.02:
                chosen = (ts, bs)
                break
        if chosen:
            break
    ts, bs = chosen or (min_title, min_body)
    anchor = MSO_ANCHOR.MIDDLE if vertical_center else MSO_ANCHOR.TOP
    _, tf = _textbox(slide, x, y, w, h, anchor=anchor)
    first = True
    if title:
        _add_para(tf, title, ts, title_color, bold=True, font=cfg["font"],
                  first=True, line_spacing=1.12, space_after=0, align=align)
        first = False
    if body:
        _add_para(tf, body, bs, body_color, bold=False, font=cfg["font"],
                  first=first, line_spacing=1.28, space_after=0,
                  space_before=(2 if title else 0), align=align)


# ============================================================
# 版式 1：classic —— 顶部标题 + 单栏全宽
# ============================================================
def _content_classic(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.46,
                     MARGIN_L, 1.30, 1.10, 26)
    bt = 1.68
    bh = SH - bt - 0.55
    size, _, y0 = _body_autofit(d, CONTENT_W, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], MARGIN_L, y0, CONTENT_W, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 2：kicker —— 左侧竖色带 + kicker 小条
# ============================================================
def _content_kicker(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng, left_rail=0.34)
    tx = MARGIN_L + 0.22
    tw = CONTENT_W - 0.22
    _add_rect(slide, tx, 0.34, 0.95, 0.07, cfg["accent2"])
    _title_with_rule(slide, d, page_no, cfg, tx, tw, 0.50,
                     tx, 1.34, 1.10, 26)
    bt = 1.70
    bh = SH - bt - 0.60
    bx = MARGIN_L + 0.35
    bw = CONTENT_W - 0.35
    size, _, y0 = _body_autofit(d, bw, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], bx, y0, bw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 3：centered —— 居中标题
# ============================================================
def _content_centered(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    title = d.get("title") or ("第 %d 页" % page_no)
    cx = 1.60
    cw = SW - 3.20
    tsize = _fit_title_size(title, cw, 28, max_lines=2)
    _, tf = _textbox(slide, cx, 0.50, cw, 0.95)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    _add_rect(slide, SW / 2 - 0.55, 1.34, 1.10, 0.055, cfg["accent"])
    bt = 1.75
    bh = SH - bt - 0.60
    size, _, y0 = _body_autofit(d, CONTENT_W, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], MARGIN_L, y0, CONTENT_W, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 4：split —— 左右均衡分栏
# ============================================================
def _content_split(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.46,
                     MARGIN_L, 1.30, 1.10, 26)
    bt = 1.66
    bh = SH - bt - 0.60
    gap = 0.70
    wcol = (CONTENT_W - gap) / 2.0
    # 给文字框留极窄安全边距即可；过窄会造成中文标点被挤到下一行。
    wdraw = wcol - 0.02
    col1, col2 = _balance_split(d["blocks"], CONTENT_W, 12)

    def _col_size(bl):
        return choose_size(bl, wdraw, bh) if bl else 14

    size = max(10, min(_col_size(col1), _col_size(col2)) - 1)
    if col1:
        draw_blocks(slide, col1, MARGIN_L, bt, wdraw, size, cfg)
    if col2:
        draw_blocks(slide, col2, MARGIN_L + wcol + gap, bt, wdraw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 5：panel —— 左侧大标题 + 右侧正文
# ============================================================
def _content_panel(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    left_w = SW * 0.34
    title = d.get("title") or ("第 %d 页" % page_no)
    _add_rect(slide, MARGIN_L, 0.72, 0.85, 0.07, cfg["accent"])
    tsize = _fit_title_size(title, left_w, 30, max_lines=4)
    _, tf = _textbox(slide, MARGIN_L, 0.92, left_w, 3.2, anchor=MSO_ANCHOR.TOP)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0, line_spacing=1.18)
    div_x = MARGIN_L + left_w + 0.20
    _add_rect(slide, div_x, 0.92, 0.03, SH - 0.92 - 0.70, cfg["muted"])
    bx = div_x + 0.25
    bw = SW - MARGIN_L - bx
    bt = 0.92
    bh = SH - bt - 0.60
    size, _, y0 = _body_autofit(d, bw, bt, bh, align="top")
    size = min(size, 18)
    draw_blocks(slide, d["blocks"], bx, y0, bw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 6：full_width —— 极窄边距，全宽正文（表格 / 密集最佳）
# ============================================================
def _content_full_width(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    left = 0.55
    tw = SW - 1.10
    _title_with_rule(slide, d, page_no, cfg, left, tw, 0.42,
                     left, 1.26, 1.10, 25)
    bt = 1.60
    bh = SH - bt - 0.55
    size, _, y0 = _body_autofit(d, tw, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], left, y0, tw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 7：top_banner —— 顶部色块横幅内嵌标题
# ============================================================
def _content_top_banner(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng, top_bar=False)
    _add_rect(slide, 0, 0, SW, 1.50, cfg["accent2"])
    _add_rect(slide, 0, 1.50, SW, 0.06, cfg["accent"])
    title = d.get("title") or ("第 %d 页" % page_no)
    tsize = _fit_title_size(title, CONTENT_W, 26, max_lines=1)
    _, tf = _textbox(slide, MARGIN_L, 0.62, CONTENT_W, 0.75)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0)
    bt = 1.85
    bh = SH - bt - 0.55
    size, _, y0 = _body_autofit(d, CONTENT_W, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], MARGIN_L, y0, CONTENT_W, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 8：side_card —— 左侧半透明卡片承载标题 + 右侧正文
# ============================================================
def _content_side_card(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    card_w = 3.85
    card_x = MARGIN_L
    card_y = 0.55
    card_h = SH - 1.10
    _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                      card_x, card_y, card_w, card_h,
                      cfg["deco1"], 30)
    _add_rect(slide, card_x + 0.40, card_y + 0.55, 0.85, 0.06, cfg["accent"])
    title = d.get("title") or ("第 %d 页" % page_no)
    tsize = _fit_title_size(title, card_w - 0.80, 26, max_lines=4)
    _, tf = _textbox(slide, card_x + 0.40, card_y + 0.80,
                     card_w - 0.80, card_h - 1.10)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, line_spacing=1.20, space_after=0)
    bx = card_x + card_w + 0.55
    bw = SW - MARGIN_L - bx
    bt = 0.72
    bh = SH - bt - 0.60
    size, _, y0 = _body_autofit(d, bw, bt, bh, align="top")
    size = min(size, 20)
    draw_blocks(slide, d["blocks"], bx, y0, bw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 9：minimal —— 极简，小标题 + 全宽正文
# ============================================================
def _content_minimal(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng, top_bar=False, alpha_scale=0.55)
    _add_rect(slide, MARGIN_L, 0.52, 0.55, 0.05, cfg["accent"])
    title = d.get("title") or ("第 %d 页" % page_no)
    tsize = _fit_title_size(title, CONTENT_W, 22, max_lines=2)
    _, tf = _textbox(slide, MARGIN_L, 0.68, CONTENT_W, 0.75)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0)
    _add_rect(slide, MARGIN_L, 1.42, CONTENT_W, 0.02, cfg["muted"])
    bt = 1.62
    bh = SH - bt - 0.55
    size, _, y0 = _body_autofit(d, CONTENT_W, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], MARGIN_L, y0, CONTENT_W, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 10：bottom_accent —— 底部大色块收尾
# ============================================================
def _content_bottom_accent(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.46,
                     MARGIN_L, 1.30, 1.10, 26)
    band_h = 0.95
    band = _add_rect(slide, 0, SH - band_h, SW, band_h, cfg["accent2"])
    _set_fill_alpha(band, 55)
    bt = 1.66
    bh = SH - bt - band_h - 0.20
    size, _, y0 = _body_autofit(d, CONTENT_W, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], MARGIN_L, y0, CONTENT_W, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 11：center_card —— 半透明卡片居中承载正文（适合金句/短内容）
# ============================================================
def _content_center_card(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    card_w = 10.2
    card_h = 5.3
    cx = (SW - card_w) / 2.0
    cy = (SH - card_h) / 2.0 + 0.20
    _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                      cx, cy, card_w, card_h, cfg["deco1"], 28)
    title = d.get("title") or ("第 %d 页" % page_no)
    tsize = _fit_title_size(title, card_w - 1.2, 26, max_lines=2)
    _, tf = _textbox(slide, cx + 0.6, cy + 0.45, card_w - 1.2, 0.75)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    _add_rect(slide, SW / 2 - 0.55, cy + 1.24, 1.10, 0.05, cfg["accent"])
    bx = cx + 0.65
    bw = card_w - 1.30
    bt = cy + 1.55
    bh = card_h - 1.85
    size, _, y0 = _body_autofit(d, bw, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], bx, y0, bw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 12：two_column —— 居中标题 + 正文自动二分栏
# ============================================================
def _content_two_column(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    title = d.get("title") or ("第 %d 页" % page_no)
    cx = 1.60
    cw = SW - 3.20
    tsize = _fit_title_size(title, cw, 26, max_lines=1)
    _, tf = _textbox(slide, cx, 0.46, cw, 0.80)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    _add_rect(slide, SW / 2 - 0.55, 1.22, 1.10, 0.055, cfg["accent"])
    bt = 1.62
    bh = SH - bt - 0.55
    gap = 0.60
    wcol = (CONTENT_W - gap) / 2.0
    wdraw = wcol - 0.02
    col1, col2 = _balance_split(d["blocks"], CONTENT_W, 12)

    def _col_size(bl):
        return choose_size(bl, wdraw, bh) if bl else 14

    size = max(10, min(_col_size(col1), _col_size(col2)) - 1)
    if col1:
        draw_blocks(slide, col1, MARGIN_L, bt, wdraw, size, cfg)
    if col2:
        draw_blocks(slide, col2, MARGIN_L + wcol + gap, bt, wdraw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 版式 13：quote_band —— 大字引用为主，辅以短文
# ============================================================
def _content_quote_band(slide, d, page_no, total, cfg, rng, profile):
    _page_chrome(slide, cfg, rng)
    _add_rect(slide, 0, SH / 2 - 0.02, 0.22, SH / 2, cfg["accent2"])
    title = d.get("title") or ("第 %d 页" % page_no)
    tsize = _fit_title_size(title, CONTENT_W, 22, max_lines=1)
    _, tf = _textbox(slide, MARGIN_L, 0.44, CONTENT_W, 0.65)
    _add_para(tf, title, tsize, cfg["muted"], bold=True, font=cfg["font"],
              first=True, space_after=0)
    _add_rect(slide, MARGIN_L, 1.15, 1.10, 0.045, cfg["accent"])
    bt = 1.45
    bh = SH - bt - 0.55
    size, _, y0 = _body_autofit(d, CONTENT_W, bt, bh, align="center")
    draw_blocks(slide, d["blocks"], MARGIN_L, y0, CONTENT_W, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 1：process_flow —— 有序流程 / 步骤 / 时间序列
# ============================================================
def _content_process_flow(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "process_flow" else []
    if not (2 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.66)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    gap = 0.68 if n == 3 else 0.56 if n == 4 else 0.44 if n == 5 else 0.34
    card_w = (CONTENT_W - gap * (n - 1)) / float(n)
    card_y = 1.94 if n <= 4 else 1.86
    card_h = 3.88 if n <= 4 else 3.72
    max_title = 20 if n <= 3 else 18 if n == 4 else 16
    max_body = 14 if n <= 3 else 13 if n == 4 else 12
    for i, item in enumerate(items):
        x = MARGIN_L + i * (card_w + gap)
        fill = cfg["light"] if i % 2 == 0 else _mix_rgb(cfg["light"], cfg["accent2"], 0.24)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, card_y, card_w, card_h, fill, 100)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x + 0.22, card_y + 0.16, card_w - 0.44, 0.07,
                          cfg["accent"], 100)
        dnum = 0.62 if n <= 4 else 0.56
        bx, by = x + 0.24, card_y + 0.38
        _add_random_shape(slide, MSO_SHAPE.OVAL, bx, by, dnum, dnum,
                          cfg["accent"], 100)
        _, tf = _textbox(slide, bx, by, dnum, dnum, anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, "%02d" % (i + 1), 13 if n <= 4 else 11,
                  _best_text_color(cfg["accent"], cfg), bold=True,
                  font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, x + 0.24, card_y + 1.16,
                        card_w - 0.48, card_h - 1.34, cfg,
                        title_color=cfg["dark"], body_color=cfg["body"],
                        max_title=max_title, max_body=max_body,
                        min_title=12, min_body=9)
        if i < n - 1:
            gap_x = x + card_w
            aw = min(0.48, gap * 0.84)
            ah = 0.25
            _add_random_shape(slide, MSO_SHAPE.RIGHT_ARROW,
                              gap_x + (gap - aw) / 2.0,
                              card_y + 0.38 + dnum / 2.0 - ah / 2.0,
                              aw, ah, cfg["accent"], 100)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 2：comparison —— 正反 / 优劣 / 方案对比
# ============================================================
def _content_comparison(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    sides = rel.get("sides") if rel and rel.get("kind") == "comparison" else None
    if not sides or len(sides) != 2:
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    _page_chrome(slide, cfg, rng, alpha_scale=0.66)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top = 1.66
    panel_h = 5.16
    gap = 0.88
    pw = (CONTENT_W - gap) / 2.0
    colors = [cfg["accent"], cfg["accent2"]]
    for idx, side in enumerate(sides):
        x = MARGIN_L + idx * (pw + gap)
        bg = (cfg["light"] if idx == 0 else
              _mix_rgb(cfg["light"], cfg["accent2"], 0.24))
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, top, pw, panel_h, bg, 100)
        hx, hy, hw, hh = x + 0.28, top + 0.26, pw - 0.56, 0.72
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          hx, hy, hw, hh, colors[idx], 100)
        label = plain(side.get("label") or ("方案 A" if idx == 0 else "方案 B"))
        tsz = 20
        while tsz > 14 and _est_lines(label, hw - 0.30, tsz) > 1:
            tsz -= 1
        _, tf = _textbox(slide, hx + 0.12, hy, hw - 0.24, hh, anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, label, tsz, _best_text_color(colors[idx], cfg),
                  bold=True, font=cfg["font"], first=True, space_after=0,
                  align=PP_ALIGN.CENTER)
        inner_x, inner_y = x + 0.34, top + 1.22
        inner_w, inner_h = pw - 0.68, panel_h - 1.48
        blocks = [{"kind": "bullets", "label": None, "items": list(side["items"])}]
        size = min(18, choose_size(blocks, inner_w, inner_h))
        draw_blocks(slide, blocks, inner_x, inner_y, inner_w, size, cfg)
    # 中间的 VS 徽章
    vs_d = 0.78
    vx, vy = SW / 2.0 - vs_d / 2.0, top + 0.26 + 0.36 - vs_d / 2.0
    _add_random_shape(slide, MSO_SHAPE.OVAL, vx, vy, vs_d, vs_d, cfg["dark"], 100)
    _, tf = _textbox(slide, vx, vy, vs_d, vs_d, anchor=MSO_ANCHOR.MIDDLE)
    _add_para(tf, "VS", 14, cfg.get("on_accent", cfg["light"]), bold=True,
              font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.CENTER)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 3：cycle_loop —— 闭环 / 循环 / 反馈回路
# ============================================================
def _content_cycle_loop(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "cycle_loop" else []
    if not (3 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.62)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    cx, cy = SW / 2.0, 4.28
    rx, ry = 4.06, 1.84
    ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - rx), Inches(cy - ry),
                                  Inches(2 * rx), Inches(2 * ry))
    ring.fill.background()
    ring.line.color.rgb = cfg["accent2"]
    ring.line.width = Pt(1.4)
    # 沿椭圆切线方向的箭头，强化“回到起点”的闭环语义。
    angles = [math.radians(-90.0 + i * 360.0 / n) for i in range(n)]
    for i in range(n):
        mid = angles[i] + math.pi / n
        ax, ay = cx + rx * math.cos(mid), cy + ry * math.sin(mid)
        dx, dy = -rx * math.sin(mid), ry * math.cos(mid)
        rotation = math.degrees(math.atan2(dy, dx))
        aw, ah = 0.42, 0.25
        _add_random_shape(slide, MSO_SHAPE.RIGHT_ARROW,
                          ax - aw / 2.0, ay - ah / 2.0, aw, ah,
                          cfg["accent"], 100, rotation)
    hub_r = 0.84
    _add_random_shape(slide, MSO_SHAPE.OVAL, cx - hub_r - 0.18, cy - hub_r - 0.18,
                      (hub_r + 0.18) * 2, (hub_r + 0.18) * 2, cfg["accent2"], 28)
    _add_random_shape(slide, MSO_SHAPE.OVAL, cx - hub_r, cy - hub_r,
                      hub_r * 2, hub_r * 2, cfg["accent"], 100)
    hub = rel.get("hub") or "循环"
    _, tf = _textbox(slide, cx - hub_r + 0.08, cy - hub_r + 0.08,
                     (hub_r - 0.08) * 2, (hub_r - 0.08) * 2, anchor=MSO_ANCHOR.MIDDLE)
    _add_para(tf, hub, 17 if len(hub) <= 4 else 14,
              _best_text_color(cfg["accent"], cfg), bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    nw, nh = (2.72, 1.14) if n <= 4 else (2.46, 1.10)
    for i, item in enumerate(items):
        nx, ny = cx + rx * math.cos(angles[i]), cy + ry * math.sin(angles[i])
        x, y = nx - nw / 2.0, ny - nh / 2.0
        fill = cfg["light"] if i % 2 == 0 else _mix_rgb(cfg["light"], cfg["accent2"], 0.20)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, nw, nh, fill, 100)
        dnum = 0.42
        _add_random_shape(slide, MSO_SHAPE.OVAL, x + 0.15, y + (nh - dnum) / 2.0,
                          dnum, dnum, cfg["accent"], 100)
        _, tf = _textbox(slide, x + 0.15, y + (nh - dnum) / 2.0, dnum, dnum,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, str(i + 1), 10.5, _best_text_color(cfg["accent"], cfg),
                  bold=True, font=cfg["font"], first=True, space_after=0,
                  align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, x + 0.68, y + 0.11, nw - 0.82, nh - 0.22, cfg,
                        title_color=cfg["accent"], body_color=cfg["body"],
                        max_title=15, max_body=11, min_title=11, min_body=8,
                        vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 4：quadrant_matrix —— 2×2 四象限 / 矩阵
# ============================================================
def _content_quadrant_matrix(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "quadrant_matrix" else []
    if len(items) != 4:
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    _page_chrome(slide, cfg, rng, alpha_scale=0.60)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.66, 6.88, 0.24
    cw = (CONTENT_W - gap) / 2.0
    ch = (bottom - top - gap) / 2.0
    axis_x = MARGIN_L + cw + gap / 2.0
    axis_y = top + ch + gap / 2.0
    _add_rect(slide, MARGIN_L, axis_y - 0.014, CONTENT_W, 0.028, cfg["accent"])
    _add_rect(slide, axis_x - 0.014, top, 0.028, bottom - top, cfg["accent"])
    for i, item in enumerate(items):
        row, col = divmod(i, 2)
        x, y = MARGIN_L + col * (cw + gap), top + row * (ch + gap)
        fill = (cfg["light"] if i in (0, 3) else
                _mix_rgb(cfg["light"], cfg["accent2"], 0.24))
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch, fill, 100)
        dnum = 0.54
        _add_random_shape(slide, MSO_SHAPE.OVAL, x + 0.28, y + 0.26,
                          dnum, dnum, cfg["accent"], 100)
        _, tf = _textbox(slide, x + 0.28, y + 0.26, dnum, dnum, anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, "%02d" % (i + 1), 12, _best_text_color(cfg["accent"], cfg),
                  bold=True, font=cfg["font"], first=True, space_after=0,
                  align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, x + 0.30, y + 0.98, cw - 0.60, ch - 1.18, cfg,
                        title_color=cfg["accent"], body_color=cfg["body"],
                        max_title=22, max_body=14, min_title=14, min_body=10)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 5：hierarchy_levels —— 金字塔 / 分层 / 递进模型
# ============================================================
def _content_hierarchy_levels(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = (list(rel.get("items_bottom_up") or rel.get("items") or [])
             if rel and rel.get("kind") == "hierarchy_levels" else [])
    if not (3 <= len(items) <= 5):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.64)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom = 1.68, 6.82
    gap = 0.18 if n == 3 else 0.15
    band_h = (bottom - top - gap * (n - 1)) / float(n)
    bottom_w, top_w = ((10.4, 4.2) if n == 3 else (10.8, 3.8) if n == 4 else (11.2, 3.6))
    span = max(1, n - 2)
    for i, item in enumerate(items):
        t = i / float(n - 1)
        bw = bottom_w - (bottom_w - top_w) * t
        x = (SW - bw) / 2.0
        # items 为「底层 → 顶层」；画布从上往下排，因此底层放在最下方。
        y = bottom - band_h - i * (band_h + gap)
        if i == n - 1:
            band = cfg["accent"]
        else:
            band = _mix_rgb(cfg["light"], cfg["accent2"], 0.36 + 0.38 * i / float(span))
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, bw, band_h, band, 100)
        txt = _best_text_color(band, cfg)
        _draw_info_text(slide, item, x + 0.28, y + 0.06, bw - 0.56, band_h - 0.12, cfg,
                        title_color=txt, body_color=txt,
                        max_title=19 if n <= 3 else 18 if n == 4 else 16,
                        max_body=14 if n <= 4 else 12, min_title=11, min_body=9,
                        align=PP_ALIGN.CENTER, vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 6：hub_spoke —— 核心要素 / 辐射 / 有机整体
# ============================================================
def _content_hub_spoke(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "hub_spoke" else []
    if not (3 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.62)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    cx, cy, rx, ry = SW / 2.0, 4.24, 4.26, 1.84
    angles = [math.radians(-90.0 + i * 360.0 / n) for i in range(n)]
    nw, nh = (2.56, 1.12) if n <= 4 else (2.36, 1.08)
    for ang in angles:
        _add_connector(slide, cx, cy, cx + rx * math.cos(ang), cy + ry * math.sin(ang),
                       cfg["accent2"], 1.3)
    hub_r = 0.95
    _add_random_shape(slide, MSO_SHAPE.OVAL, cx - hub_r - 0.20, cy - hub_r - 0.20,
                      (hub_r + 0.20) * 2, (hub_r + 0.20) * 2, cfg["accent2"], 25)
    _add_random_shape(slide, MSO_SHAPE.OVAL, cx - hub_r, cy - hub_r,
                      hub_r * 2, hub_r * 2, cfg["accent"], 100)
    hub = rel.get("hub") or "核心"
    _, tf = _textbox(slide, cx - hub_r + 0.10, cy - hub_r + 0.10,
                     (hub_r - 0.10) * 2, (hub_r - 0.10) * 2, anchor=MSO_ANCHOR.MIDDLE)
    _add_para(tf, hub, 18 if len(hub) <= 4 else 15,
              _best_text_color(cfg["accent"], cfg), bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    for i, (ang, item) in enumerate(zip(angles, items)):
        x = cx + rx * math.cos(ang) - nw / 2.0
        y = cy + ry * math.sin(ang) - nh / 2.0
        fill = cfg["light"] if i % 2 == 0 else _mix_rgb(cfg["light"], cfg["accent2"], 0.20)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, nw, nh, fill, 100)
        dnum = 0.42
        _add_random_shape(slide, MSO_SHAPE.OVAL, x + 0.15, y + (nh - dnum) / 2.0,
                          dnum, dnum, cfg["accent"], 100)
        _, tf = _textbox(slide, x + 0.15, y + (nh - dnum) / 2.0, dnum, dnum,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, str(i + 1), 10.5, _best_text_color(cfg["accent"], cfg),
                  bold=True, font=cfg["font"], first=True, space_after=0,
                  align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, x + 0.68, y + 0.10, nw - 0.82, nh - 0.20, cfg,
                        title_color=cfg["accent"], body_color=cfg["body"],
                        max_title=15, max_body=11, min_title=11, min_body=8,
                        vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 通用版式的镜像与容器变体：让普通内容页也有足够多不重样的构图
# ============================================================
def _content_panel_right(slide, d, page_no, total, cfg, rng, profile):
    """panel 的镜像：标题在右，正文在左。"""
    _page_chrome(slide, cfg, rng)
    right_w = SW * 0.34
    title_x = SW - MARGIN_L - right_w
    title = d.get("title") or ("第 %d 页" % page_no)
    _add_rect(slide, SW - MARGIN_L - 0.85, 0.72, 0.85, 0.07, cfg["accent"])
    tsize = _fit_title_size(title, right_w, 30, max_lines=4)
    _, tf = _textbox(slide, title_x, 0.92, right_w, 3.2)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0, line_spacing=1.18,
              align=PP_ALIGN.RIGHT)
    div_x = title_x - 0.23
    _add_rect(slide, div_x, 0.92, 0.03, SH - 0.92 - 0.70, cfg["muted"])
    bx = MARGIN_L
    bw = div_x - bx - 0.25
    bt, bh = 0.92, SH - 0.92 - 0.60
    size, _, y0 = _body_autofit(d, bw, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], bx, y0, bw, min(size, 18), cfg)
    _pagenum(slide, cfg, page_no, total)


def _content_side_card_right(slide, d, page_no, total, cfg, rng, profile):
    """side_card 的镜像：标题卡片在右，正文在左。"""
    _page_chrome(slide, cfg, rng)
    card_w, card_x, card_y, card_h = 3.85, SW - MARGIN_L - 3.85, 0.55, SH - 1.10
    _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                      card_x, card_y, card_w, card_h, cfg["deco1"], 30)
    _add_rect(slide, card_x + card_w - 1.25, card_y + 0.55, 0.85, 0.06,
              cfg["accent"])
    title = d.get("title") or ("第 %d 页" % page_no)
    tsize = _fit_title_size(title, card_w - 0.80, 26, max_lines=4)
    _, tf = _textbox(slide, card_x + 0.40, card_y + 0.80,
                     card_w - 0.80, card_h - 1.10)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, line_spacing=1.20, space_after=0,
              align=PP_ALIGN.RIGHT)
    bx = MARGIN_L
    bw = card_x - 0.55 - bx
    bt, bh = 0.72, SH - 0.72 - 0.60
    size, _, y0 = _body_autofit(d, bw, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], bx, y0, bw, min(size, 20), cfg)
    _pagenum(slide, cfg, page_no, total)


def _content_kicker_right(slide, d, page_no, total, cfg, rng, profile):
    """kicker 的镜像：竖色带移到右侧，标题右对齐。"""
    _page_chrome(slide, cfg, rng, right_rail=0.34)
    tx = MARGIN_L
    tw = CONTENT_W - 0.22
    _add_rect(slide, tx + tw - 0.95, 0.34, 0.95, 0.07, cfg["accent2"])
    _title_with_rule(slide, d, page_no, cfg, tx, tw, 0.50,
                     tx + tw - 1.10, 1.34, 1.10, 26, align=PP_ALIGN.RIGHT)
    bt, bh = 1.70, SH - 1.70 - 0.60
    bw = CONTENT_W - 0.35
    size, _, y0 = _body_autofit(d, bw, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], MARGIN_L, y0, bw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


def _content_bottom_banner(slide, d, page_no, total, cfg, rng, profile):
    """top_banner 的底部变体：色块横幅在底部承载标题。"""
    _page_chrome(slide, cfg, rng)
    band_h = 1.52
    _add_rect(slide, 0, SH - band_h, SW, band_h, cfg["accent2"])
    _add_rect(slide, 0, SH - band_h - 0.06, SW, 0.06, cfg["accent"])
    title = d.get("title") or ("第 %d 页" % page_no)
    tsize = _fit_title_size(title, CONTENT_W, 26, max_lines=1)
    _, tf = _textbox(slide, MARGIN_L, SH - band_h + 0.22, CONTENT_W, 0.82)
    _add_para(tf, title, tsize, cfg["dark"], bold=True, font=cfg["font"],
              first=True, space_after=0)
    bt = 0.78
    bh = SH - band_h - bt - 0.26
    size, _, y0 = _body_autofit(d, CONTENT_W, bt, bh, align="top")
    draw_blocks(slide, d["blocks"], MARGIN_L, y0, CONTENT_W, size, cfg)
    _pagenum(slide, cfg, page_no, total,
             color=_best_text_color(cfg["accent2"], cfg))


def _content_columns_card(slide, d, page_no, total, cfg, rng, profile):
    """两栏各放在独立浅色卡片中，适合并列要点。"""
    col1, col2 = _balance_split(d["blocks"], CONTENT_W, 12)
    if not col2:
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    _page_chrome(slide, cfg, rng, alpha_scale=0.72)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.46,
                     MARGIN_L, 1.30, 1.10, 26)
    bt = 1.66
    bh = SH - bt - 0.55
    gap = 0.55
    wcol = (CONTENT_W - gap) / 2.0
    pad = 0.28
    inner_w = wcol - pad * 2
    inner_y = bt + 0.40
    inner_h = bh - 0.56
    fills = [cfg["light"], _mix_rgb(cfg["light"], cfg["accent2"], 0.18)]
    for idx, blocks in enumerate((col1, col2)):
        x = MARGIN_L + idx * (wcol + gap)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, bt, wcol, bh, fills[idx], 100)
        _add_rect(slide, x + pad, bt + 0.17, 0.86, 0.055,
                  cfg["accent"] if idx == 0 else cfg["accent2"])
        size = max(10, choose_size(blocks, inner_w, inner_h) - 1) if blocks else 14
        if blocks:
            draw_blocks(slide, blocks, x + pad, inner_y, inner_w, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 7–9：流程的更多构图（时间轴 / 箭头带 / 阶梯）
# ============================================================
def _content_process_timeline(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "process_flow" else []
    if not (2 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.66)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.66, 6.86, 0.16
    avail = bottom - top
    row_h = min(1.45, (avail - gap * (n - 1)) / float(n))
    total_h = n * row_h + gap * (n - 1)
    y0 = top + (avail - total_h) / 2.0
    line_x = MARGIN_L + 0.34
    _add_random_shape(slide, MSO_SHAPE.RECTANGLE, line_x - 0.018,
                      y0 + row_h / 2.0, 0.036,
                      total_h - row_h, cfg["accent2"], 58)
    badge_d = min(0.56, row_h * 0.72)
    card_x = MARGIN_L + 0.86
    card_w = SW - MARGIN_L - card_x
    for i, item in enumerate(items):
        y = y0 + i * (row_h + gap)
        bg = cfg["light"] if i % 2 == 0 else _mix_rgb(cfg["light"], cfg["accent2"], 0.18)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          card_x, y, card_w, row_h, bg, 100)
        cy = y + row_h / 2.0
        _add_random_shape(slide, MSO_SHAPE.OVAL, line_x - badge_d / 2.0,
                          cy - badge_d / 2.0, badge_d, badge_d, cfg["accent"], 100)
        _, tf = _textbox(slide, line_x - badge_d / 2.0, cy - badge_d / 2.0,
                         badge_d, badge_d, anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, "%02d" % (i + 1), 11.5 if badge_d >= 0.52 else 10,
                  _best_text_color(cfg["accent"], cfg), bold=True,
                  font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, card_x + 0.22, y + 0.05, card_w - 0.44,
                        row_h - 0.10, cfg, title_color=cfg["accent"],
                        body_color=cfg["body"], max_title=17 if row_h < 1.05 else 19,
                        max_body=11 if row_h < 1.05 else 13, min_title=11,
                        min_body=8 if row_h < 0.90 else 9, vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


def _content_process_chevron(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "process_flow" else []
    if not (2 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.64)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    gap = 0.10 if n >= 5 else 0.14
    cw = (CONTENT_W - gap * (n - 1)) / float(n)
    top, arrow_h = 1.78, 0.90
    for i, item in enumerate(items):
        x = MARGIN_L + i * (cw + gap)
        t = i / float(max(1, n - 1))
        fill = _mix_rgb(cfg["accent"], cfg["accent2"], 0.15 + 0.70 * t)
        st = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        _add_random_shape(slide, st, x, top, cw, arrow_h, fill, 100)
        _, tf = _textbox(slide, x + 0.12, top, cw - 0.24, arrow_h,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, "%02d" % (i + 1), 19 if n <= 4 else 15,
                  _best_text_color(fill, cfg), bold=True, font=cfg["font"],
                  first=True, space_after=0, align=PP_ALIGN.CENTER)
        _add_rect(slide, x + cw * 0.30, top + arrow_h + 0.30,
                  cw * 0.40, 0.045, cfg["accent2"])
        _draw_info_text(slide, item, x + 0.03, top + arrow_h + 0.52,
                        cw - 0.06, 6.82 - (top + arrow_h + 0.52), cfg,
                        title_color=cfg["dark"], body_color=cfg["body"],
                        max_title=19 if n <= 4 else 16,
                        max_body=13 if n <= 4 else 11, min_title=12,
                        min_body=9, align=PP_ALIGN.CENTER, vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


def _content_process_staircase(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "process_flow" else []
    if not (2 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.64)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.68, 6.88, 0.14
    cw = (CONTENT_W - gap * (n - 1)) / float(n)
    min_h, max_h = 2.58, 4.92
    _add_rect(slide, MARGIN_L, bottom + 0.04, CONTENT_W, 0.025, cfg["muted"])
    for i, item in enumerate(items):
        t = i / float(max(1, n - 1))
        hh = min_h + (max_h - min_h) * t
        x = MARGIN_L + i * (cw + gap)
        y = bottom - hh
        band = cfg["accent"] if i == n - 1 else _mix_rgb(
            cfg["light"], cfg["accent2"], 0.16 + 0.60 * t)
        txt = _best_text_color(band, cfg)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, y, cw, hh, band, 100)
        _, tf = _textbox(slide, x + 0.18, y + 0.13, cw - 0.36, 0.42)
        _add_para(tf, "%02d" % (i + 1), 18 if n <= 4 else 15, txt, bold=True,
                  font=cfg["font"], first=True, space_after=0)
        _draw_info_text(slide, item, x + 0.16, y + 0.63, cw - 0.32,
                        hh - 0.75, cfg, title_color=txt, body_color=txt,
                        max_title=19 if n <= 4 else 16,
                        max_body=13 if n <= 4 else 11, min_title=11,
                        min_body=8)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 10–11：对比的更多构图（对阵双方 / 上下对照）
# ============================================================
def _content_comparison_duel(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    sides = rel.get("sides") if rel and rel.get("kind") == "comparison" else None
    if not sides or len(sides) != 2:
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    _page_chrome(slide, cfg, rng, alpha_scale=0.60)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.64, 6.88, 0.14
    pw = (SW - 0.50 - gap) / 2.0
    colors = [cfg["accent"], cfg["accent2"]]
    for idx, side in enumerate(sides):
        x = 0.25 + idx * (pw + gap)
        tint = _mix_rgb(cfg["light"], colors[idx], 0.15 if idx == 0 else 0.20)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, top, pw, bottom - top, tint, 100)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x + 0.22, top + 0.22, pw - 0.44, 0.78,
                          colors[idx], 100)
        label = plain(side.get("label") or ("方案 A" if idx == 0 else "方案 B"))
        tsz = 21
        while tsz > 14 and _est_lines(label, pw - 0.90, tsz) > 1:
            tsz -= 1
        _, tf = _textbox(slide, x + 0.38, top + 0.22, pw - 0.76, 0.78,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, label, tsz, _best_text_color(colors[idx], cfg), bold=True,
                  font=cfg["font"], first=True, space_after=0,
                  align=PP_ALIGN.CENTER)
        inner_x, inner_y = x + 0.42, top + 1.24
        inner_w, inner_h = pw - 0.84, bottom - top - 1.48
        blocks = [{"kind": "bullets", "label": None, "items": list(side["items"])}]
        size = min(19, choose_size(blocks, inner_w, inner_h))
        draw_blocks(slide, blocks, inner_x, inner_y, inner_w, size, cfg)
    dsize = 0.72
    _add_random_shape(slide, MSO_SHAPE.OVAL, SW / 2.0 - dsize / 2.0,
                      top + 0.27, dsize, dsize, cfg["dark"], 100)
    _, tf = _textbox(slide, SW / 2.0 - dsize / 2.0, top + 0.27, dsize, dsize,
                     anchor=MSO_ANCHOR.MIDDLE)
    _add_para(tf, "VS", 14, cfg.get("on_accent", cfg["light"]), bold=True,
              font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.CENTER)
    _pagenum(slide, cfg, page_no, total)


def _content_comparison_stack(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    sides = rel.get("sides") if rel and rel.get("kind") == "comparison" else None
    if not sides or len(sides) != 2:
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    _page_chrome(slide, cfg, rng, alpha_scale=0.62)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.64, 6.88, 0.26
    row_h = (bottom - top - gap) / 2.0
    colors = [cfg["accent"], cfg["accent2"]]
    for idx, side in enumerate(sides):
        y = top + idx * (row_h + gap)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          MARGIN_L, y, 3.02, row_h, colors[idx], 100)
        label = plain(side.get("label") or ("方案 A" if idx == 0 else "方案 B"))
        tsz = 22
        while tsz > 14 and _est_lines(label, 2.42, tsz) > 2:
            tsz -= 1
        _, tf = _textbox(slide, MARGIN_L + 0.27, y + 0.20, 2.48, row_h - 0.40,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, label, tsz, _best_text_color(colors[idx], cfg), bold=True,
                  font=cfg["font"], first=True, space_after=0,
                  align=PP_ALIGN.CENTER)
        bx = MARGIN_L + 3.20
        bw = SW - MARGIN_L - bx
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          bx, y, bw, row_h,
                          cfg["light"] if idx == 0 else _mix_rgb(cfg["light"], colors[1], 0.14),
                          100)
        blocks = [{"kind": "bullets", "label": None, "items": list(side["items"])}]
        iw, ih = bw - 0.58, row_h - 0.30
        size = min(19, choose_size(blocks, iw, ih))
        draw_blocks(slide, blocks, bx + 0.30, y + 0.15, iw, size, cfg)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 12–13：循环的更多构图（圆环飞轮 / 卡片回流）
# ============================================================
def _content_cycle_wheel(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "cycle_loop" else []
    if not (3 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.60)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    cx, cy, rr = SW / 2.0, 4.27, 2.18
    ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - rr), Inches(cy - rr),
                                  Inches(2 * rr), Inches(2 * rr))
    ring.fill.background()
    ring.line.color.rgb = cfg["accent2"]
    ring.line.width = Pt(1.7)
    angles = [math.radians(-90.0 + i * 360.0 / n) for i in range(n)]
    for i in range(n):
        mid = angles[i] + math.pi / n
        ax, ay = cx + rr * math.cos(mid), cy + rr * math.sin(mid)
        rotation = math.degrees(mid) + 90.0
        aw, ah = 0.42, 0.25
        _add_random_shape(slide, MSO_SHAPE.RIGHT_ARROW,
                          ax - aw / 2.0, ay - ah / 2.0, aw, ah,
                          cfg["accent"], 100, rotation)
    hub_r = 0.82
    _add_random_shape(slide, MSO_SHAPE.OVAL, cx - hub_r - 0.18, cy - hub_r - 0.18,
                      (hub_r + 0.18) * 2, (hub_r + 0.18) * 2, cfg["accent2"], 27)
    _add_random_shape(slide, MSO_SHAPE.OVAL, cx - hub_r, cy - hub_r,
                      hub_r * 2, hub_r * 2, cfg["accent"], 100)
    hub = rel.get("hub") or "循环"
    _, tf = _textbox(slide, cx - hub_r + 0.08, cy - hub_r + 0.08,
                     (hub_r - 0.08) * 2, (hub_r - 0.08) * 2, anchor=MSO_ANCHOR.MIDDLE)
    _add_para(tf, hub, 17 if len(hub) <= 4 else 14,
              _best_text_color(cfg["accent"], cfg), bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    nw, nh = (2.44, 1.08) if n <= 4 else (2.14, 1.00)
    for i, item in enumerate(items):
        x = cx + rr * math.cos(angles[i]) - nw / 2.0
        y = cy + rr * math.sin(angles[i]) - nh / 2.0
        fill = cfg["light"] if i % 2 == 0 else _mix_rgb(cfg["light"], cfg["accent2"], 0.20)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, nw, nh, fill, 100)
        dnum = 0.42
        _add_random_shape(slide, MSO_SHAPE.OVAL, x + 0.15, y + (nh - dnum) / 2.0,
                          dnum, dnum, cfg["accent"], 100)
        _, tf = _textbox(slide, x + 0.15, y + (nh - dnum) / 2.0, dnum, dnum,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, str(i + 1), 10.5, _best_text_color(cfg["accent"], cfg),
                  bold=True, font=cfg["font"], first=True, space_after=0,
                  align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, x + 0.68, y + 0.11, nw - 0.82, nh - 0.22, cfg,
                        title_color=cfg["accent"], body_color=cfg["body"],
                        max_title=15 if n <= 4 else 14,
                        max_body=11 if n <= 4 else 10, min_title=11,
                        min_body=8, vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


def _content_cycle_feedback(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "cycle_loop" else []
    if not (3 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.64)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    gap = 0.42 if n <= 4 else 0.30
    cw = (CONTENT_W - gap * (n - 1)) / float(n)
    card_y, card_h = 1.78, 2.96
    for i, item in enumerate(items):
        x = MARGIN_L + i * (cw + gap)
        fill = cfg["light"] if i % 2 == 0 else _mix_rgb(cfg["light"], cfg["accent2"], 0.22)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, card_y, cw, card_h, fill, 100)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x + 0.20, card_y + 0.17, cw - 0.40, 0.065,
                          cfg["accent"], 100)
        dnum = 0.50
        _add_random_shape(slide, MSO_SHAPE.OVAL, x + 0.22, card_y + 0.38,
                          dnum, dnum, cfg["accent"], 100)
        _, tf = _textbox(slide, x + 0.22, card_y + 0.38, dnum, dnum,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, "%02d" % (i + 1), 12,
                  _best_text_color(cfg["accent"], cfg), bold=True,
                  font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, x + 0.22, card_y + 1.03, cw - 0.44,
                        card_h - 1.16, cfg, title_color=cfg["dark"],
                        body_color=cfg["body"], max_title=18 if n <= 4 else 16,
                        max_body=12 if n <= 4 else 11, min_title=12, min_body=9)
        if i < n - 1:
            aw = min(0.28, gap * 0.74)
            _add_random_shape(slide, MSO_SHAPE.RIGHT_ARROW,
                              x + cw + (gap - aw) / 2.0, card_y + 0.48,
                              aw, 0.23, cfg["accent2"], 100)
    arrow_y, arrow_h = 5.18, 0.66
    _add_random_shape(slide, MSO_SHAPE.LEFT_ARROW, MARGIN_L, arrow_y,
                      CONTENT_W, arrow_h, cfg["accent2"], 100)
    _, tf = _textbox(slide, MARGIN_L + 0.80, arrow_y, CONTENT_W - 1.60,
                     arrow_h, anchor=MSO_ANCHOR.MIDDLE)
    hub = rel.get("hub") or "闭环"
    hub_part = "" if hub in ("闭环", "反馈", "反馈回路", "循环") else (" · " + hub)
    _add_para(tf, "反馈闭环%s · 回到起点" % hub_part, 13,
              _best_text_color(cfg["accent2"], cfg), bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 14–15：四象限的更多构图（分离卡片 / 彩色砖块）
# ============================================================
def _content_quadrant_cards(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "quadrant_matrix" else []
    if len(items) != 4:
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    _page_chrome(slide, cfg, rng, alpha_scale=0.60)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.68, 6.88, 0.34
    cw = (CONTENT_W - gap) / 2.0
    ch = (bottom - top - gap) / 2.0
    for i, item in enumerate(items):
        row, col = divmod(i, 2)
        x, y = MARGIN_L + col * (cw + gap), top + row * (ch + gap)
        bg = cfg["light"] if i in (0, 3) else _mix_rgb(cfg["light"], cfg["accent2"], 0.21)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch, bg, 100)
        _add_rect(slide, x + 0.30, y + 0.26, 0.72, 0.07, cfg["accent"])
        _, tf = _textbox(slide, x + cw - 1.02, y + 0.17, 0.72, 0.46)
        _add_para(tf, "%02d" % (i + 1), 22, cfg["accent2"], bold=True,
                  font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.RIGHT)
        _draw_info_text(slide, item, x + 0.30, y + 0.73, cw - 0.60, ch - 0.90,
                        cfg, title_color=cfg["dark"], body_color=cfg["body"],
                        max_title=21, max_body=14, min_title=13, min_body=9)
    _pagenum(slide, cfg, page_no, total)


def _content_quadrant_tiles(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "quadrant_matrix" else []
    if len(items) != 4:
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    _page_chrome(slide, cfg, rng, alpha_scale=0.52)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.66, 6.88, 0.16
    cw = (CONTENT_W - gap) / 2.0
    ch = (bottom - top - gap) / 2.0
    fills = [
        cfg["accent"], cfg["accent2"],
        _mix_rgb(cfg["light"], cfg["accent2"], 0.46),
        _mix_rgb(cfg["light"], cfg["accent"], 0.22),
    ]
    for i, item in enumerate(items):
        row, col = divmod(i, 2)
        x, y = MARGIN_L + col * (cw + gap), top + row * (ch + gap)
        txt = _best_text_color(fills[i], cfg)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, y, cw, ch, fills[i], 100)
        _, tf = _textbox(slide, x + 0.30, y + 0.22, 1.10, 0.56)
        _add_para(tf, "%02d" % (i + 1), 25,
                  _mix_rgb(txt, fills[i], 0.18), bold=True,
                  font=cfg["font"], first=True, space_after=0)
        _draw_info_text(slide, item, x + 0.34, y + 0.88, cw - 0.68, ch - 1.08,
                        cfg, title_color=txt, body_color=txt,
                        max_title=23, max_body=15, min_title=14, min_body=10,
                        vertical_center=True)
    _pagenum(slide, cfg, page_no, total,
             color=_best_text_color(fills[3], cfg))


# ============================================================
# 关系版式 16–17：层级的更多构图（阶梯 / 左对齐层级条）
# ============================================================
def _content_hierarchy_stairs(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = (list(rel.get("items_bottom_up") or rel.get("items") or [])
             if rel and rel.get("kind") == "hierarchy_levels" else [])
    if not (3 <= len(items) <= 5):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.60)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.68, 6.88, 0.16
    cw = (CONTENT_W - gap * (n - 1)) / float(n)
    min_h, max_h = 2.58, 4.75
    _add_rect(slide, MARGIN_L, bottom + 0.04, CONTENT_W, 0.025, cfg["muted"])
    for i, item in enumerate(items):
        t = i / float(n - 1)
        hh = min_h + (max_h - min_h) * t
        x = MARGIN_L + i * (cw + gap)
        y = bottom - hh
        band = cfg["accent"] if i == n - 1 else _mix_rgb(
            cfg["light"], cfg["accent2"], 0.20 + 0.56 * t)
        txt = _best_text_color(band, cfg)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          x, y, cw, hh, band, 100)
        _, tf = _textbox(slide, x + 0.18, y + 0.13, cw - 0.36, 0.44)
        _add_para(tf, "L%02d" % (i + 1), 17 if n <= 4 else 15, txt, bold=True,
                  font=cfg["font"], first=True, space_after=0)
        _draw_info_text(slide, item, x + 0.16, y + 0.66, cw - 0.32,
                        hh - 0.78, cfg, title_color=txt, body_color=txt,
                        max_title=19 if n <= 4 else 17,
                        max_body=13 if n <= 4 else 11, min_title=11,
                        min_body=8)
    _pagenum(slide, cfg, page_no, total)


def _content_hierarchy_bars(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = (list(rel.get("items_bottom_up") or rel.get("items") or [])
             if rel and rel.get("kind") == "hierarchy_levels" else [])
    if not (3 <= len(items) <= 5):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.62)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.66, 6.88, 0.16
    row_h = (bottom - top - gap * (n - 1)) / float(n)
    min_w = 5.15
    for i, item in enumerate(items):
        t = i / float(n - 1)
        y = bottom - row_h - i * (row_h + gap)
        bar_w = min_w + (CONTENT_W - min_w) * t
        band = cfg["accent"] if i == n - 1 else _mix_rgb(
            cfg["light"], cfg["accent2"], 0.16 + 0.55 * t)
        txt = _best_text_color(band, cfg)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          MARGIN_L, y, bar_w, row_h, band, 100)
        _draw_info_text(slide, item, MARGIN_L + 0.30, y + 0.05,
                        bar_w - 1.42, row_h - 0.10, cfg, title_color=txt,
                        body_color=txt, max_title=19, max_body=13,
                        min_title=12, min_body=9, vertical_center=True)
        _, tf = _textbox(slide, MARGIN_L + bar_w - 1.02, y + 0.05,
                         0.76, row_h - 0.10, anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, "L%02d" % (i + 1), 20 if n <= 4 else 17, txt, bold=True,
                  font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.RIGHT)
    _pagenum(slide, cfg, page_no, total)


# ============================================================
# 关系版式 18–19：辐射的更多构图（正圆放射 / 侧边核心）
# ============================================================
def _content_hub_radial(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "hub_spoke" else []
    if not (3 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.60)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    cx, cy, rr = SW / 2.0, 4.25, 2.14
    angles = [math.radians(-90.0 + i * 360.0 / n) for i in range(n)]
    nw, nh = (2.42, 1.06) if n <= 4 else (2.14, 1.00)
    for ang in angles:
        _add_connector(slide, cx, cy, cx + rr * math.cos(ang), cy + rr * math.sin(ang),
                       cfg["accent2"], 1.3)
    hub_r = 0.86
    _add_random_shape(slide, MSO_SHAPE.OVAL, cx - hub_r - 0.18, cy - hub_r - 0.18,
                      (hub_r + 0.18) * 2, (hub_r + 0.18) * 2, cfg["accent2"], 25)
    _add_random_shape(slide, MSO_SHAPE.OVAL, cx - hub_r, cy - hub_r,
                      hub_r * 2, hub_r * 2, cfg["accent"], 100)
    hub = rel.get("hub") or "核心"
    _, tf = _textbox(slide, cx - hub_r + 0.10, cy - hub_r + 0.10,
                     (hub_r - 0.10) * 2, (hub_r - 0.10) * 2, anchor=MSO_ANCHOR.MIDDLE)
    _add_para(tf, hub, 18 if len(hub) <= 4 else 15,
              _best_text_color(cfg["accent"], cfg), bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    for i, (ang, item) in enumerate(zip(angles, items)):
        x = cx + rr * math.cos(ang) - nw / 2.0
        y = cy + rr * math.sin(ang) - nh / 2.0
        fill = cfg["light"] if i % 2 == 0 else _mix_rgb(cfg["light"], cfg["accent2"], 0.20)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, nw, nh, fill, 100)
        dnum = 0.42
        _add_random_shape(slide, MSO_SHAPE.OVAL, x + 0.15, y + (nh - dnum) / 2.0,
                          dnum, dnum, cfg["accent"], 100)
        _, tf = _textbox(slide, x + 0.15, y + (nh - dnum) / 2.0, dnum, dnum,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, str(i + 1), 10.5, _best_text_color(cfg["accent"], cfg),
                  bold=True, font=cfg["font"], first=True, space_after=0,
                  align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, x + 0.68, y + 0.10, nw - 0.82, nh - 0.20, cfg,
                        title_color=cfg["accent"], body_color=cfg["body"],
                        max_title=15 if n <= 4 else 14,
                        max_body=11 if n <= 4 else 10, min_title=11,
                        min_body=8, vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


def _content_hub_side(slide, d, page_no, total, cfg, rng, profile):
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "hub_spoke" else []
    if not (3 <= len(items) <= 6):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.60)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.66, 6.86, 0.16
    avail = bottom - top
    row_h = min(1.34, (avail - gap * (n - 1)) / float(n))
    total_h = n * row_h + gap * (n - 1)
    y0 = top + (avail - total_h) / 2.0
    hx, hy, hr = 2.08, 4.24, 1.04
    card_x = 3.92
    card_w = SW - MARGIN_L - card_x
    for i in range(n):
        y = y0 + i * (row_h + gap)
        _add_connector(slide, hx, hy, card_x, y + row_h / 2.0, cfg["accent2"], 1.2)
    _add_random_shape(slide, MSO_SHAPE.OVAL, hx - hr - 0.17, hy - hr - 0.17,
                      (hr + 0.17) * 2, (hr + 0.17) * 2, cfg["accent2"], 25)
    _add_random_shape(slide, MSO_SHAPE.OVAL, hx - hr, hy - hr,
                      hr * 2, hr * 2, cfg["accent"], 100)
    hub = rel.get("hub") or "核心"
    _, tf = _textbox(slide, hx - hr + 0.12, hy - hr + 0.12,
                     (hr - 0.12) * 2, (hr - 0.12) * 2, anchor=MSO_ANCHOR.MIDDLE)
    _add_para(tf, hub, 20 if len(hub) <= 4 else 15,
              _best_text_color(cfg["accent"], cfg), bold=True, font=cfg["font"],
              first=True, space_after=0, align=PP_ALIGN.CENTER)
    for i, item in enumerate(items):
        y = y0 + i * (row_h + gap)
        fill = cfg["light"] if i % 2 == 0 else _mix_rgb(cfg["light"], cfg["accent2"], 0.20)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          card_x, y, card_w, row_h, fill, 100)
        dnum = min(0.48, row_h * 0.64)
        _add_random_shape(slide, MSO_SHAPE.OVAL, card_x + 0.18,
                          y + (row_h - dnum) / 2.0, dnum, dnum, cfg["accent"], 100)
        _, tf = _textbox(slide, card_x + 0.18, y + (row_h - dnum) / 2.0,
                         dnum, dnum, anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, str(i + 1), 10.5 if dnum < 0.44 else 11.5,
                  _best_text_color(cfg["accent"], cfg), bold=True,
                  font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, card_x + 0.80, y + 0.04,
                        card_w - 1.00, row_h - 0.08, cfg,
                        title_color=cfg["accent"], body_color=cfg["body"],
                        max_title=17 if row_h < 1.05 else 19,
                        max_body=11 if row_h < 0.95 else 13, min_title=11,
                        min_body=8, vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


def _content_quadrant_bubbles(slide, d, page_no, total, cfg, rng, profile):
    """四个圆形气泡围成四象限，适合短标题与单句解释。"""
    rel = profile.get("relation") or _detect_relation(d)
    items = list(rel.get("items") or []) if rel and rel.get("kind") == "quadrant_matrix" else []
    if len(items) != 4:
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    _page_chrome(slide, cfg, rng, alpha_scale=0.58)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    diameter = 2.46
    centers = [
        (3.68, 3.03), (SW - 3.68, 3.03),
        (3.68, 5.53), (SW - 3.68, 5.53),
    ]
    fills = [
        cfg["light"], _mix_rgb(cfg["light"], cfg["accent2"], 0.25),
        _mix_rgb(cfg["light"], cfg["accent2"], 0.25), cfg["light"],
    ]
    for i, item in enumerate(items):
        cx, cy = centers[i]
        x, y = cx - diameter / 2.0, cy - diameter / 2.0
        _add_random_shape(slide, MSO_SHAPE.OVAL, x - 0.10, y - 0.10,
                          diameter + 0.20, diameter + 0.20, cfg["accent2"], 22)
        _add_random_shape(slide, MSO_SHAPE.OVAL, x, y, diameter, diameter,
                          fills[i], 100)
        dnum = 0.44
        _add_random_shape(slide, MSO_SHAPE.OVAL, x + 0.24, y + 0.24,
                          dnum, dnum, cfg["accent"], 100)
        _, tf = _textbox(slide, x + 0.24, y + 0.24, dnum, dnum,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, "%02d" % (i + 1), 11,
                  _best_text_color(cfg["accent"], cfg), bold=True,
                  font=cfg["font"], first=True, space_after=0, align=PP_ALIGN.CENTER)
        _draw_info_text(slide, item, x + 0.34, y + 0.78,
                        diameter - 0.68, diameter - 0.94, cfg,
                        title_color=cfg["dark"], body_color=cfg["body"],
                        max_title=17, max_body=13, min_title=12, min_body=9,
                        align=PP_ALIGN.CENTER, vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


def _content_hierarchy_ladder(slide, d, page_no, total, cfg, rng, profile):
    """等宽梯级：左侧色块标层级，右侧整行写说明，自上而下排列。"""
    rel = profile.get("relation") or _detect_relation(d)
    items = (list(rel.get("items_bottom_up") or rel.get("items") or [])
             if rel and rel.get("kind") == "hierarchy_levels" else [])
    if not (3 <= len(items) <= 5):
        return _content_classic(slide, d, page_no, total, cfg, rng, profile)
    n = len(items)
    _page_chrome(slide, cfg, rng, alpha_scale=0.62)
    _title_with_rule(slide, d, page_no, cfg, MARGIN_L, CONTENT_W, 0.44,
                     MARGIN_L, 1.26, 1.10, 25)
    top, bottom, gap = 1.68, 6.88, 0.15
    avail = bottom - top
    row_h = min(1.40, (avail - gap * (n - 1)) / float(n))
    total_h = n * row_h + gap * (n - 1)
    y0 = top + (avail - total_h) / 2.0
    tab_w = 1.25
    for step_idx in range(n):
        i = n - 1 - step_idx  # step_idx=0 是最顶层
        t = i / float(n - 1)
        y = y0 + step_idx * (row_h + gap)
        bg = _mix_rgb(cfg["light"], cfg["accent2"], 0.08 + 0.14 * t)
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          MARGIN_L, y, CONTENT_W, row_h, bg, 100)
        tab = cfg["accent"] if i == n - 1 else _mix_rgb(
            cfg["accent"], cfg["accent2"], 0.18 + 0.55 * (1.0 - t))
        _add_random_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                          MARGIN_L, y, tab_w, row_h, tab, 100)
        _, tf = _textbox(slide, MARGIN_L, y, tab_w, row_h,
                         anchor=MSO_ANCHOR.MIDDLE)
        _add_para(tf, "L%02d" % (i + 1), 20 if n <= 4 else 17,
                  _best_text_color(tab, cfg), bold=True, font=cfg["font"],
                  first=True, space_after=0, align=PP_ALIGN.CENTER)
        _draw_info_text(slide, items[i], MARGIN_L + tab_w + 0.30,
                        y + 0.05, CONTENT_W - tab_w - 0.52, row_h - 0.10,
                        cfg, title_color=cfg["accent"], body_color=cfg["body"],
                        max_title=19 if row_h < 1.25 else 21,
                        max_body=13, min_title=12, min_body=9,
                        vertical_center=True)
    _pagenum(slide, cfg, page_no, total)


def _mirror_slide_layout(slide):
    """左右镜像一页的所有元素，生成真正不同的“右起”版式变体。"""
    page_w = Inches(SW)
    for shape in list(slide.shapes):
        try:
            if hasattr(shape, "begin_x") and hasattr(shape, "end_x"):
                # 连接线需改两个端点；只移动 left 会让终点仍按旧方向翻转而飞出版面。
                bx, by = int(shape.begin_x), int(shape.begin_y)
                ex, ey = int(shape.end_x), int(shape.end_y)
                shape.begin_x = page_w - bx
                shape.begin_y = by
                shape.end_x = page_w - ex
                shape.end_y = ey
                continue
            left, width = int(shape.left), int(shape.width)
            shape.left = page_w - left - width
            try:
                rot = float(shape.rotation or 0.0)
                if hasattr(shape, "auto_shape_type"):
                    # 自选图形（含指向箭头）一同反向；矩形、椭圆等旋转 180° 外观不变。
                    shape.rotation = (180.0 - rot) % 360.0
                elif abs(rot) > 1e-6:
                    shape.rotation = (180.0 - rot) % 360.0
            except Exception:
                pass
            if getattr(shape, "has_text_frame", False):
                for p in shape.text_frame.paragraphs:
                    if p.alignment == PP_ALIGN.LEFT:
                        p.alignment = PP_ALIGN.RIGHT
                    elif p.alignment == PP_ALIGN.RIGHT:
                        p.alignment = PP_ALIGN.LEFT
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        for p in cell.text_frame.paragraphs:
                            if p.alignment == PP_ALIGN.LEFT:
                                p.alignment = PP_ALIGN.RIGHT
                            elif p.alignment == PP_ALIGN.RIGHT:
                                p.alignment = PP_ALIGN.LEFT
        except Exception:
            continue


def _mirror_renderer(renderer):
    def _mirrored(slide, d, page_no, total, cfg, rng, profile):
        renderer(slide, d, page_no, total, cfg, rng, profile)
        _mirror_slide_layout(slide)
    _mirrored.__name__ = renderer.__name__ + "_mirrored"
    return _mirrored


# 镜像后的右起/反向阅读变体：箭头、编号、连接线、文字对齐一同镜像。
_content_process_timeline_right = _mirror_renderer(_content_process_timeline)
_content_process_flow_reverse = _mirror_renderer(_content_process_flow)
_content_comparison_reverse = _mirror_renderer(_content_comparison)
_content_comparison_duel_reverse = _mirror_renderer(_content_comparison_duel)
_content_comparison_stack_right = _mirror_renderer(_content_comparison_stack)
_content_cycle_loop_reverse = _mirror_renderer(_content_cycle_loop)
_content_cycle_wheel_reverse = _mirror_renderer(_content_cycle_wheel)
_content_cycle_feedback_reverse = _mirror_renderer(_content_cycle_feedback)
_content_hierarchy_stairs_right = _mirror_renderer(_content_hierarchy_stairs)
_content_hierarchy_bars_right = _mirror_renderer(_content_hierarchy_bars)
_content_hub_spoke_reverse = _mirror_renderer(_content_hub_spoke)
_content_hub_radial_reverse = _mirror_renderer(_content_hub_radial)
_content_hub_side_right = _mirror_renderer(_content_hub_side)


_CONTENT_LAYOUTS = {
    "classic": _content_classic,
    "kicker": _content_kicker,
    "centered": _content_centered,
    "split": _content_split,
    "panel": _content_panel,
    "full_width": _content_full_width,
    "top_banner": _content_top_banner,
    "side_card": _content_side_card,
    "minimal": _content_minimal,
    "bottom_accent": _content_bottom_accent,
    "center_card": _content_center_card,
    "two_column": _content_two_column,
    "quote_band": _content_quote_band,
    "panel_right": _content_panel_right,
    "side_card_right": _content_side_card_right,
    "kicker_right": _content_kicker_right,
    "bottom_banner": _content_bottom_banner,
    "columns_card": _content_columns_card,
    "process_flow": _content_process_flow,
    "process_timeline": _content_process_timeline,
    "process_chevron": _content_process_chevron,
    "process_staircase": _content_process_staircase,
    "process_timeline_right": _content_process_timeline_right,
    "process_flow_reverse": _content_process_flow_reverse,
    "comparison": _content_comparison,
    "comparison_duel": _content_comparison_duel,
    "comparison_stack": _content_comparison_stack,
    "comparison_reverse": _content_comparison_reverse,
    "comparison_duel_reverse": _content_comparison_duel_reverse,
    "comparison_stack_right": _content_comparison_stack_right,
    "cycle_loop": _content_cycle_loop,
    "cycle_wheel": _content_cycle_wheel,
    "cycle_feedback": _content_cycle_feedback,
    "cycle_loop_reverse": _content_cycle_loop_reverse,
    "cycle_wheel_reverse": _content_cycle_wheel_reverse,
    "cycle_feedback_reverse": _content_cycle_feedback_reverse,
    "quadrant_matrix": _content_quadrant_matrix,
    "quadrant_cards": _content_quadrant_cards,
    "quadrant_tiles": _content_quadrant_tiles,
    "quadrant_bubbles": _content_quadrant_bubbles,
    "hierarchy_levels": _content_hierarchy_levels,
    "hierarchy_stairs": _content_hierarchy_stairs,
    "hierarchy_bars": _content_hierarchy_bars,
    "hierarchy_stairs_right": _content_hierarchy_stairs_right,
    "hierarchy_bars_right": _content_hierarchy_bars_right,
    "hierarchy_ladder": _content_hierarchy_ladder,
    "hub_spoke": _content_hub_spoke,
    "hub_radial": _content_hub_radial,
    "hub_side": _content_hub_side,
    "hub_spoke_reverse": _content_hub_spoke_reverse,
    "hub_radial_reverse": _content_hub_radial_reverse,
    "hub_side_right": _content_hub_side_right,
}


# ============================================================
# 页面类型 → 候选版式池
# ============================================================
_LAYOUT_FAMILY = {
    "classic": "single", "kicker": "single", "centered": "single",
    "minimal": "single", "quote_band": "single", "kicker_right": "single",
    "full_width": "wide",
    "split": "columns", "two_column": "columns", "columns_card": "columns",
    "panel": "sidebar", "side_card": "sidebar",
    "panel_right": "sidebar", "side_card_right": "sidebar",
    "top_banner": "banner", "bottom_banner": "banner", "bottom_accent": "band",
    "center_card": "card",
    "process_flow": "flow", "process_timeline": "flow",
    "process_chevron": "flow", "process_staircase": "flow",
    "process_timeline_right": "flow", "process_flow_reverse": "flow",
    "comparison": "comparison", "comparison_duel": "comparison",
    "comparison_stack": "comparison", "comparison_reverse": "comparison",
    "comparison_duel_reverse": "comparison", "comparison_stack_right": "comparison",
    "cycle_loop": "cycle", "cycle_wheel": "cycle", "cycle_feedback": "cycle",
    "cycle_loop_reverse": "cycle", "cycle_wheel_reverse": "cycle",
    "cycle_feedback_reverse": "cycle",
    "quadrant_matrix": "matrix", "quadrant_cards": "matrix",
    "quadrant_tiles": "matrix", "quadrant_bubbles": "matrix",
    "hierarchy_levels": "pyramid", "hierarchy_stairs": "pyramid",
    "hierarchy_bars": "pyramid", "hierarchy_stairs_right": "pyramid",
    "hierarchy_bars_right": "pyramid", "hierarchy_ladder": "pyramid",
    "hub_spoke": "hub", "hub_radial": "hub", "hub_side": "hub",
    "hub_spoke_reverse": "hub", "hub_radial_reverse": "hub",
    "hub_side_right": "hub",
}

# 每种逻辑关系只从自己的“对应版式”里抽；不是目标关系的通用版式不会混入。
_RELATION_LAYOUTS = {
    "process_flow": ("process_flow", "process_timeline", "process_chevron",
                     "process_staircase", "process_timeline_right",
                     "process_flow_reverse"),
    "comparison": ("comparison", "comparison_duel", "comparison_stack",
                   "comparison_reverse", "comparison_duel_reverse",
                   "comparison_stack_right"),
    "cycle_loop": ("cycle_loop", "cycle_wheel", "cycle_feedback",
                   "cycle_loop_reverse", "cycle_wheel_reverse",
                   "cycle_feedback_reverse"),
    "quadrant_matrix": ("quadrant_matrix", "quadrant_cards", "quadrant_tiles",
                        "quadrant_bubbles"),
    "hierarchy_levels": ("hierarchy_levels", "hierarchy_stairs", "hierarchy_bars",
                         "hierarchy_ladder", "hierarchy_stairs_right",
                         "hierarchy_bars_right"),
    "hub_spoke": ("hub_spoke", "hub_radial", "hub_side", "hub_spoke_reverse",
                  "hub_radial_reverse", "hub_side_right"),
}

_LAYOUT_POOLS = {
    "table_dense": [
        ("full_width", 1.00), ("classic", 0.86), ("top_banner", 0.82),
        ("centered", 0.68), ("panel", 0.46), ("panel_right", 0.46),
    ],
    "table_light": [
        ("full_width", 1.00), ("top_banner", 0.95), ("side_card", 0.88),
        ("side_card_right", 0.88), ("bottom_banner", 0.72),
        ("classic", 0.82), ("centered", 0.78), ("bottom_accent", 0.76),
        ("kicker", 0.68), ("kicker_right", 0.68), ("panel", 0.64),
        ("panel_right", 0.64), ("minimal", 0.62),
        ("center_card", 0.55),
    ],
    "quote_focus": [
        ("quote_band", 1.00), ("center_card", 0.98), ("side_card", 0.90),
        ("side_card_right", 0.90), ("panel", 0.82), ("panel_right", 0.82),
        ("bottom_accent", 0.82), ("top_banner", 0.74), ("bottom_banner", 0.72),
        ("centered", 0.66), ("minimal", 0.60), ("two_column", 0.58),
        ("split", 0.55), ("kicker", 0.48), ("kicker_right", 0.48),
        ("full_width", 0.45),
        ("classic", 0.38),
    ],
    "very_dense": [
        ("full_width", 1.00), ("split", 0.92), ("two_column", 0.90),
        ("top_banner", 0.78), ("panel", 0.74), ("classic", 0.66),
        ("kicker", 0.46),
    ],
    "dense": [
        ("top_banner", 0.95), ("split", 0.93), ("two_column", 0.91),
        ("columns_card", 0.82), ("bottom_banner", 0.86), ("full_width", 0.89),
        ("panel", 0.86), ("panel_right", 0.86), ("side_card", 0.80),
        ("side_card_right", 0.80), ("classic", 0.68), ("bottom_accent", 0.66),
        ("kicker", 0.56), ("kicker_right", 0.56),
        ("centered", 0.48), ("quote_band", 0.42),
    ],
    "light": [
        ("center_card", 1.00), ("side_card", 0.94), ("side_card_right", 0.94),
        ("top_banner", 0.92), ("bottom_banner", 0.82), ("columns_card", 0.84),
        ("bottom_accent", 0.90), ("quote_band", 0.88), ("panel", 0.84),
        ("panel_right", 0.84),
        ("two_column", 0.82), ("split", 0.76), ("centered", 0.72),
        ("kicker", 0.68), ("kicker_right", 0.68), ("minimal", 0.62),
        ("full_width", 0.44),
        ("classic", 0.40),
    ],
    "big_title_light": [
        ("panel", 1.00), ("panel_right", 1.00), ("center_card", 0.88),
        ("side_card", 0.84), ("side_card_right", 0.84),
        ("centered", 0.82), ("minimal", 0.80), ("bottom_accent", 0.74),
        ("top_banner", 0.70), ("bottom_banner", 0.68), ("quote_band", 0.60),
        ("full_width", 0.56), ("kicker", 0.52), ("kicker_right", 0.52),
        ("two_column", 0.50), ("split", 0.46), ("columns_card", 0.50),
        ("classic", 0.42),
    ],
    "normal": [
        ("top_banner", 0.95), ("side_card", 0.94), ("panel", 0.88),
        ("side_card_right", 0.94), ("panel_right", 0.88),
        ("bottom_banner", 0.86), ("columns_card", 0.84),
        ("split", 0.86), ("two_column", 0.85), ("bottom_accent", 0.84),
        ("full_width", 0.82), ("center_card", 0.80), ("centered", 0.76),
        ("classic", 0.68), ("kicker", 0.66), ("kicker_right", 0.66),
        ("quote_band", 0.62),
        ("minimal", 0.60),
    ],
}


def _columns_possible(d):
    """单段落/单表格无法拆成两栏；项目符号列表与多块内容可以。"""
    blocks = d.get("blocks") or []
    if len(blocks) >= 2:
        return True
    return bool(blocks and blocks[0].get("kind") == "bullets"
                and len(blocks[0].get("items") or []) >= 2)


def _layout_fits_profile(variant, profile):
    """表格字号不会随 choose_size 缩小，因此按表格高度避开过窄/过矮的画框。"""
    if profile.get("n_table", 0) <= 0:
        return True
    h = profile.get("body_h14", 0.0)
    limits = {
        "center_card": 2.30, "panel": 3.40, "panel_right": 3.40,
        "side_card": 3.40, "side_card_right": 3.40,
        "bottom_accent": 4.40, "bottom_banner": 4.40,
        "top_banner": 4.80, "minimal": 4.80,
        "centered": 5.00, "kicker": 5.05, "kicker_right": 5.05,
        "classic": 5.15,
    }
    return h <= limits.get(variant, 99.0)


def _layout_base(signature):
    """``classic~2`` → ``classic``；普通版式名原样返回。"""
    return str(signature).split("~", 1)[0]


def _choose_content_layout(d, cls, rng_picker, prev_variant,
                           variant_counts, family_counts, history,
                           profile=None, relation=None, used_signatures=None,
                           force_skin=0):
    """按内容逻辑随机抽一个未用过的版式，返回本份 PPT 内唯一的版式签名。

    规则：
    1. 识别到逻辑关系时，只从该关系的对应版式池里抽；否则从内容画像的通用池里抽。
    2. 优先抽本份 PPT 尚未用过的“基础构图”，因此同一份里的页面版式不会重样。
    3. 同一关系页特别多、基础构图用尽后，继续在对应池内生成未使用的派生版本
       （签名形如 ``process_flow~2``，使用不同的配色与装饰落点），仍不重复。
    4. ``force_skin`` 用于「跨次也不重样」：当此前所有基础组合都已用过时，
       整份 PPT 的每张新构图都带上同一新版本号，形成此前没有的版式序列。
    """
    if profile is None:
        profile = _page_profile(d)
    if relation is None:
        relation = _detect_relation(d, profile)
    kind = (relation or {}).get("kind")
    if kind in _RELATION_LAYOUTS:
        pool = [(v, 1.0) for v in _RELATION_LAYOUTS[kind]
                if v in _CONTENT_LAYOUTS]
    else:
        pool = list(_LAYOUT_POOLS.get(cls, _LAYOUT_POOLS["normal"]))
        if not _columns_possible(d):
            pool = [(v, w) for v, w in pool
                    if v not in ("split", "two_column", "columns_card")]
        pool = [(v, w) for v, w in pool
                if v in _CONTENT_LAYOUTS and _layout_fits_profile(v, profile)]
    if not pool:
        pool = [("classic", 1.0), ("full_width", 0.82), ("centered", 0.78)]
    if used_signatures is None:
        used_signatures = set()

    recent = [str(x) for x in list(history)[-36:]]
    prev_base = _layout_base(prev_variant) if prev_variant else None
    prev_family = _LAYOUT_FAMILY.get(prev_base) if prev_base else None
    fresh = [(v, w) for v, w in pool if variant_counts.get(v, 0) == 0]
    candidates = fresh if fresh else pool
    weights = []
    for variant, fit in candidates:
        hist_use = sum(1 for old in recent if _layout_base(old) == variant)
        family = _LAYOUT_FAMILY.get(variant, "other")
        weight = float(fit) / (1.0 + 0.42 * hist_use)
        weight /= (1.0 + 0.12 * family_counts.get(family, 0))
        if prev_family == family:
            weight *= 0.58
        if not fresh:
            # 派生版本先分给本份里使用次数最少的对应基础构图。
            weight /= (1.0 + variant_counts.get(variant, 0))
        weights.append(max(0.001, weight))
    chosen = rng_picker.choices([v for v, _ in candidates], weights=weights, k=1)[0]
    if fresh:
        if force_skin and int(force_skin) > 0:
            skin = int(force_skin)
            signature = "%s~%d" % (chosen, skin)
            while signature in used_signatures:
                skin += 1
                signature = "%s~%d" % (chosen, skin)
            return signature
        return chosen
    # 所有基础构图都已在本份使用过：给对应池里的版式追加序号，生成派生版本。
    skin = variant_counts.get(chosen, 0) + 1
    signature = "%s~%d" % (chosen, skin)
    while signature in used_signatures:
        skin += 1
        signature = "%s~%d" % (chosen, skin)
    return signature


# ============================================================
# 统一渲染入口
# ============================================================
def render_content(prs, d, page_no, total, cfg, rng, variant="classic",
                   profile=None):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base = _layout_base(variant)
    fn = _CONTENT_LAYOUTS.get(base, _content_classic)
    profile = dict(profile or _page_profile(d))
    skin = 0
    if "~" in str(variant):
        try:
            skin = int(str(variant).rsplit("~", 1)[1])
        except Exception:
            skin = 0
    profile["layout_signature"] = str(variant)
    profile["layout_skin"] = skin
    if "relation" not in profile:
        profile["relation"] = _detect_relation(d, profile)
    # cfg 逐页复制，避免某一个页面的派生皮肤影响其他页和封面。
    page_cfg = dict(cfg)
    page_cfg["layout_skin"] = skin
    fn(s, d, page_no, total, page_cfg, rng, profile)
    return s


# ============================================================
# 跨运行状态
# ============================================================
import json as _json
import time as _time

_LAYOUT_STATE_PATH = os.path.join(os.path.expanduser("~"),
                                  ".ppt_auto_layout_state.json")
# 保留足够长的种子历史，避免短 PPT（尤其只有封面的 PPT）在几十次后复用旧视觉轨迹。
_STATE_MAX_SEEDS = 20000
_STATE_MAX_DECKS = 48
_STATE_MAX_HISTORY = 80
_STATE_MAX_USED_PLANS = 20000
_DECK_SALT = 0x9E3779B97F4A7C15
_MASK63 = (1 << 63) - 1


def _load_layout_state():
    try:
        with open(_LAYOUT_STATE_PATH, "r", encoding="utf-8") as f:
            st = _json.load(f)
        if isinstance(st, dict):
            return st
    except Exception:
        pass
    return {}


def _save_layout_state(st):
    try:
        path = _LAYOUT_STATE_PATH
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            _json.dump(st, f, ensure_ascii=False)
        os.replace(tmp, path)
    except Exception:
        pass


# ============================================================
# 整套版式规划：整份 PPT 的“版式序列”全局不复用
# ============================================================
def _plan_fingerprint(plan):
    """整份 PPT 的版式指纹：只看内容页的版式序列（封面不算版式组合）。

    这样即使 A、B 两份大纲的封面碰巧不同，只要正文逐页版式一样，也会被视为
    同一套版式方案并被拒绝。只有封面的 PPT 则把封面变体作为方案指纹。
    """
    seq = [str(p["signature"]) for p in plan if not p.get("is_cover")]
    if seq:
        return tuple(seq)
    cover = next((str(p["signature"]) for p in plan if p.get("is_cover")),
                 COVER_VARIANTS[0])
    return ("<cover-only>", cover)


def _plan_digest(plan):
    raw = _json.dumps(list(_plan_fingerprint(plan)), ensure_ascii=False,
                      separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def _digest_signature_sequence(sequence):
    raw = _json.dumps([str(v) for v in sequence], ensure_ascii=False,
                      separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def _load_used_plan_hashes(state):
    """读取历史版式方案指纹，并兼容旧版带 ``cover=`` 前缀的记录。"""
    used = set()
    for value in state.get("used_plan_hashes") or []:
        if isinstance(value, str) and len(value) == 64:
            used.add(value)
    for old in state.get("deck_signatures") or []:
        if not isinstance(old, (list, tuple)) or not old:
            continue
        seq = [str(v) for v in old]
        if seq and seq[0].startswith("cover="):
            seq = seq[1:]
        if seq:
            used.add(_digest_signature_sequence(seq))
    return used


def _plan_deck_layouts(slides, rng_seed, history, force_skin=0):
    sel = random.Random(rng_seed)
    cover_choice = sel.choice(COVER_VARIANTS)
    variant_counts = {}
    family_counts = {}
    used_signatures = set()
    plan = []
    prev_base = None
    for d in slides:
        if d.get("is_cover"):
            plan.append({"is_cover": True, "signature": cover_choice})
            continue
        prof = dict(_page_profile(d))
        cls = _classify_page(prof)
        relation = _detect_relation(d, prof)
        sig = _choose_content_layout(
            d, cls, sel, prev_base, variant_counts, family_counts, history,
            profile=prof, relation=relation, used_signatures=used_signatures,
            force_skin=force_skin)
        base = _layout_base(sig)
        variant_counts[base] = variant_counts.get(base, 0) + 1
        family = _LAYOUT_FAMILY.get(base, "other")
        family_counts[family] = family_counts.get(family, 0) + 1
        used_signatures.add(sig)
        prof["relation"] = relation
        plan.append({"is_cover": False, "signature": sig, "base": base,
                     "profile": prof})
        prev_base = base
    if len(used_signatures) != sum(1 for p in plan if not p["is_cover"]):
        raise RuntimeError("版式唯一性校验失败")
    return cover_choice, plan, used_signatures


# ============================================================
# 构建整份 PPT
# ============================================================
def build_pptx(slides, out_path, cfg, seed=None):
    state = _load_layout_state()
    if not slides:
        raise ValueError("没有可生成的幻灯片")

    # 视觉种子：默认用高熵随机数；即使调用方固定 seed，第二次也换盐，
    # 因此同一份大纲不会因为固定种子而生成两份一样的 PPT。
    used_seeds = set()
    for value in list(state.get("visual_seeds") or []) + [state.get("seed")]:
        try:
            used_seeds.add(int(value))
        except Exception:
            pass
    if seed is None:
        base = secrets.randbits(63)
    else:
        base = int(seed) & _MASK63
    for _ in range(256):
        if base not in used_seeds:
            break
        base = (base + _DECK_SALT) & _MASK63

    history = state.get("variant_history")
    if not isinstance(history, list):
        history = state.get("variants") if isinstance(state.get("variants"), list) else []
    history = [str(v) for v in history if _layout_base(v) in _CONTENT_LAYOUTS][-_STATE_MAX_HISTORY:]

    recent_decks = state.get("deck_signatures")
    if not isinstance(recent_decks, list):
        recent_decks = []
    recent_decks = [list(x) for x in recent_decks
                    if isinstance(x, (list, tuple)) and len(x) > 0][-_STATE_MAX_DECKS:]
    used_plan_hashes = _load_used_plan_hashes(state)
    has_content_pages = any(not d.get("is_cover") for d in slides)

    chosen = None
    # 第一阶段：随机抽取“基础构图”组成的整套方案；只接受历史上从未出现过的
    # 内容页版式序列。该约束对同一大纲、不同大纲一律生效，且不把封面计入组合。
    for attempt in range(64):
        trial_seed = (base + attempt * _DECK_SALT) & _MASK63
        if trial_seed in used_seeds and attempt > 0:
            continue
        cover_choice, plan, used = _plan_deck_layouts(slides, trial_seed, history)
        digest = _plan_digest(plan)
        if digest not in used_plan_hashes:
            chosen = (trial_seed, cover_choice, plan, digest, used)
            break

    # 第二阶段：若基础构图组成的方案都已出现过（例如同一结构的大纲已生成过
    # 许多次），给整份 PPT 的内容页统一加新版本号（如 process_flow~2）。
    # 第一张内容页永远是基础构图，所以版本号变化必定产生全新的版式序列。
    if chosen is None and has_content_pages:
        attempt_no = 64
        edition = 2
        while chosen is None and edition <= 4096:
            for _ in range(4):
                trial_seed = (base + attempt_no * _DECK_SALT) & _MASK63
                attempt_no += 1
                if trial_seed in used_seeds:
                    continue
                cover_choice, plan, used = _plan_deck_layouts(
                    slides, trial_seed, history, force_skin=edition)
                digest = _plan_digest(plan)
                if digest not in used_plan_hashes:
                    chosen = (trial_seed, cover_choice, plan, digest, used)
                    break
            edition += 1

    # 极短 PPT（仅封面）没有正文版式可重新排列：封面变体用完后，仍以全新的
    # 视觉种子重新生成背景与装饰，保证文件不相同。
    if chosen is None:
        attempt_no = 64
        for _ in range(64):
            trial_seed = (base + attempt_no * _DECK_SALT) & _MASK63
            attempt_no += 1
            if trial_seed in used_seeds:
                continue
            cover_choice, plan, used = _plan_deck_layouts(slides, trial_seed, history)
            digest = _plan_digest(plan)
            chosen = (trial_seed, cover_choice, plan, digest, used)
            break
    if chosen is None:
        raise RuntimeError("无法为本次生成分配新的视觉种子")
    effective_seed, cover_choice, plan, digest, used = chosen

    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)

    total = len(slides)
    for i, d in enumerate(slides, 1):
        rng = random.Random(effective_seed + i * 7919)
        item = plan[i - 1]
        if d.get("is_cover"):
            d["layout_id"] = cover_choice
            s = render_cover(prs, d, cfg, rng, cover_choice)
        else:
            d["layout_id"] = item["signature"]
            d["layout_family"] = _LAYOUT_FAMILY.get(item["base"], "other")
            s = render_content(prs, d, i, total, cfg, rng,
                               item["signature"], item["profile"])

        if d.get("notes"):
            try:
                s.notes_slide.notes_text_frame.text = "\n".join(d["notes"])
            except Exception:
                pass

    prs.save(out_path)
    used_bases = [p["base"] for p in plan if not p["is_cover"]]
    used_plan_hashes.add(digest)
    history = (history + used_bases)[-_STATE_MAX_HISTORY:]
    used_seed_list = (list(state.get("visual_seeds") or []) + [effective_seed])
    used_seed_list = used_seed_list[-_STATE_MAX_SEEDS:]
    fp = ["cover=" + cover_choice] + [p["signature"] for p in plan if not p["is_cover"]]
    recent_decks = (recent_decks + [fp])[-_STATE_MAX_DECKS:]
    used_plan_hash_list = sorted(used_plan_hashes)[-_STATE_MAX_USED_PLANS:]
    _save_layout_state({
        "version": 3,
        "cover": cover_choice,
        "seed": effective_seed,
        "visual_seeds": used_seed_list,
        "deck_signatures": recent_decks,
        "used_plan_hashes": used_plan_hash_list,
        "variants": used_bases[-24:],
        "variant_history": history,
    })
    return out_path


# ============================================================
# 大纲解析
# ============================================================
BOLD_LINE = re.compile(r"^\*\*(.+?)\*\*(.*)$")
HEAD_LINE = re.compile(r"^(#{1,6})\s+(.*)$")
UL_LINE = re.compile(r"^[-*+•·]\s+(.*)$")
OL_LINE = re.compile(r"^(\d+)\s*[\.、\)）]\s*(.*)$")
HR_LINE = re.compile(r"^[-_*]{3,}$")
PAGE_PREFIX = re.compile(r"^第\s*[0-9一二三四五六七八九十百]+\s*页\s*[·•\.\-—:：]?\s*")

# 大纲里的“内容逻辑”指令。值既可是规范名称，也可是常见同义词。
_LOGIC_HINT_LABELS = ("逻辑关系", "逻辑结构", "内容逻辑", "逻辑版式")
_RELATION_HINT_ALIASES = {
    "process_flow": (
        "流程", "步骤", "时间线", "时间轴", "工序", "先后顺序", "实施路径",
        "推进路径", "工作流", "里程碑", "路线图", "发展历程", "时间序列",
    ),
    "comparison": (
        "对比", "比较", "正反", "优劣", "利弊", "优缺点", "优缺点对比",
        "对照", "异同", "方案对比", "优劣势", "两面", "取舍", "权衡",
    ),
    "cycle_loop": (
        "循环", "闭环", "反馈", "反馈回路", "正反馈", "负反馈", "飞轮",
        "迭代", "PDCA", "良性循环", "生命周期", "回路",
    ),
    "quadrant_matrix": (
        "四象限", "象限", "矩阵", "SWOT", "2x2", "四格", "双轴矩阵",
    ),
    "hierarchy_levels": (
        "层级", "分层", "金字塔", "阶梯", "层级递进", "自上而下", "自下而上",
        "由上而下", "由下而上", "从上到下", "从下到上", "体系层级", "递进层级",
    ),
    "hub_spoke": (
        "辐射", "核心辐射", "中心辐射", "要素", "核心要素", "关键要素",
        "主要要素", "构成要素", "组成要素", "核心构成", "核心组成",
        "主要构成", "主要组成", "构成", "组成", "支柱", "核心支柱",
        "围绕", "星型", "放射", "能力模型", "框架模型", "有机整体",
        "框架", "模型", "体系", "支撑体系", "能力体系", "要素模型",
    ),
}


def _canonical_relation_hint(raw):
    """把大纲中的逻辑提示归一到关系类型。

    返回 ``(kind, explicit)``：kind 为关系类型、"parallel"（只用通用版式）、
    None（自动识别）；explicit 表示是否由用户明确指定。
    """
    text = (raw or "").strip()
    if not text:
        return None, False
    key = re.sub(r"[\s\u3000（）()【】\[\]：:，,。；;、\-—_/]+", "", text).lower()
    key = re.sub(r"^(用于|采用|使用|选择|请用|请按|按)", "", key)
    if not key:
        return None, False
    if key in ("自动", "自动识别", "auto", "未知", "无", "无特定", "none"):
        return None, False
    if key in ("并列", "并列关系", "平列", "通用", "自由", "自由版式", "parallel"):
        return "parallel", True
    # 先比完整值，再匹配同义词，长词优先，避免“反馈回路”只命中“反馈”。
    aliases = []
    for kind, words in _RELATION_HINT_ALIASES.items():
        for word in words:
            aliases.append((word.lower(), kind))
    aliases.sort(key=lambda item: len(item[0]), reverse=True)
    for word, kind in aliases:
        if key == word:
            return kind, True
    for word, kind in aliases:
        if word and word in key:
            return kind, True
    return None, False


def parse_outline(text):
    text = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    slides = []
    state = {"cur": None, "label": None, "bullets": None, "table": None}

    def new_slide(title):
        d = {"title": title, "subtitle": "", "is_cover": False,
             "blocks": [], "notes": [], "logic_hint": None,
             "logic_hint_raw": ""}
        slides.append(d)
        return d

    def flush_bullets():
        cur = state["cur"]
        if cur is not None:
            if state["bullets"] is not None:
                cur["blocks"].append({
                    "kind": "bullets",
                    "label": state["label"],
                    "items": state["bullets"],
                })
            elif state["label"] is not None:
                cur["blocks"].append({"kind": "heading", "text": state["label"]})
        state["label"] = None
        state["bullets"] = None

    def flush_table():
        cur = state["cur"]
        if state["table"] and cur is not None:
            rows = []
            for r in state["table"]:
                cells = list(r)
                if all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
                    continue
                rows.append(cells)
            if rows:
                cur["blocks"].append({
                    "kind": "table",
                    "header": rows[0],
                    "rows": rows[1:],
                })
        state["table"] = None

    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        if HR_LINE.fullmatch(line):
            continue

        m = HEAD_LINE.match(line)
        if m:
            flush_bullets()
            flush_table()
            t = PAGE_PREFIX.sub("", m.group(2).strip())
            state["cur"] = new_slide(t or "未命名")
            continue

        if state["cur"] is None:
            state["cur"] = new_slide("正文")

        if line.startswith("|"):
            flush_bullets()
            if state["table"] is None:
                state["table"] = []
            state["table"].append([c.strip() for c in line.strip("|").split("|")])
            continue
        if state["table"] is not None:
            flush_table()

        if line.startswith(">"):
            flush_bullets()
            q = line.lstrip(">").strip()
            if q:
                state["cur"]["blocks"].append({"kind": "quote", "text": q})
            continue

        m = UL_LINE.match(line)
        if m:
            if state["bullets"] is None:
                state["bullets"] = []
            state["bullets"].append(m.group(1).strip())
            continue

        m = OL_LINE.match(line)
        if m:
            if state["bullets"] is None:
                state["bullets"] = []
            state["bullets"].append("%s. %s" % (m.group(1), m.group(2).strip()))
            continue

        flush_bullets()

        # 兼容无星号元数据行（如 `逻辑关系：流程`、`分组名：核心内涵`、`视觉建议：...`、`讲稿：...`）
        plain_meta = re.match(
            r"^(逻辑关系|逻辑结构|内容逻辑|逻辑版式|分组名|视觉建议|制作提示|备注|讲稿)\s*[：:]+\s*(.*)$",
            line,
        )
        if plain_meta:
            plabel = plain_meta.group(1).strip()
            ptail = re.sub(r"^[：:]\s*", "", plain_meta.group(2)).strip()
            if plabel in ("视觉建议", "制作提示", "备注", "讲稿"):
                if ptail:
                    state["cur"]["notes"].append("%s：%s" % (plabel, ptail))
            elif plabel in _LOGIC_HINT_LABELS:
                kind, recognized = _canonical_relation_hint(ptail)
                state["cur"]["logic_hint"] = kind if recognized else None
                state["cur"]["logic_hint_raw"] = ptail if recognized else ""
            elif plabel == "分组名":
                if ptail:
                    state["label"] = ptail
                    state["bullets"] = None
            continue

        m = BOLD_LINE.match(line)
        if m:
            label = m.group(1).strip()
            tail = m.group(2)
            tail = re.sub(r"^\s*[（(][^）)]*[）)]", "", tail).strip()
            tail = re.sub(r"^[：:]\s*", "", tail).strip()
            if label in ("标题", "主标题"):
                state["cur"]["title"] = tail or state["cur"]["title"]
                state["cur"]["is_cover"] = True
            elif label in ("副标题", "副题"):
                state["cur"]["subtitle"] = tail
                state["cur"]["is_cover"] = True
            elif label in ("视觉建议", "制作提示", "备注", "讲稿"):
                if tail:
                    state["cur"]["notes"].append("%s：%s" % (label, tail))
            elif label in _LOGIC_HINT_LABELS:
                # “逻辑关系”是内容逻辑指令，不进入正文；版式选择阶段由此强制关系类型。
                kind, recognized = _canonical_relation_hint(tail)
                state["cur"]["logic_hint"] = kind if recognized else None
                state["cur"]["logic_hint_raw"] = tail if recognized else ""
            elif tail:
                state["cur"]["blocks"].append(
                    {"kind": "para", "label": label, "text": tail})
            else:
                state["label"] = label
                state["bullets"] = None
            continue

        state["cur"]["blocks"].append({"kind": "para", "label": None, "text": line})

    flush_bullets()
    flush_table()
    return [s for s in slides if s["blocks"] or s["title"] or s["is_cover"]]


# ============================================================
# 动态取色面板
# ============================================================
MUY_TONES = [0, 10, 20, 30, 40, 50, 60, 70, 80, 90, 95, 100]
MUY_KEY_LIGHT = 40
MUY_KEY_DARK = 80


def build_muy_palettes(seed_rgb, seed2_rgb=None):
    h, s, _ = rgb2hsl(*seed_rgb)
    h2 = rgb2hsl(*seed2_rgb)[0] if seed2_rgb else (h + 0.18) % 1.0
    spec = [
        ("Primary",   h,  min(0.78, max(0.45, s))),
        ("Secondary", h,  min(0.42, max(0.16, s * 0.50))),
        ("Tertiary",  h2, min(0.60, max(0.26, s * 0.70))),
        ("Neutral",   h,  0.045),
        ("Ntl.Var.",  h,  0.11),
        ("Error",     0.0, 0.72),
    ]
    out = []
    for name, hue, sat in spec:
        tones = []
        for tone in MUY_TONES:
            if tone <= 5:
                l = 0.02
            elif tone >= 98:
                l = 0.99
            else:
                l = tone / 100.0
            tones.append(hsl2rgb(hue, sat, l))
        out.append((name, tones))
    return out


def _hex(rgb):
    return "#%02x%02x%02x" % (int(rgb[0]), int(rgb[1]), int(rgb[2]))


class DynamicColorPanel(QWidget):
    """动态取色面板：保留原来的位置和绘制内容，改用薰衣草玻璃卡片外观。"""

    INK = "#2A2438"
    SOFT = "#5E5674"
    MUTED = "#8D85A3"
    ACCENT = "#8B6FD4"
    ACCENT_DARK = "#6E52BE"

    def __init__(self, master=None, width=300, height=446, family="微软雅黑"):
        super().__init__(master)
        self.family = family
        self.setFixedSize(width, height)
        self._seed = None
        self._seed2 = None
        self._theme_cfg = None
        self._empty()

    # ------------------------------------------------------------------
    # 状态
    # ------------------------------------------------------------------
    def _empty(self):
        self._seed = None
        self._seed2 = None
        self._theme_cfg = None
        self.update()

    def show(self, seed_rgb, theme_cfg=None, seed2_rgb=None):
        self._seed = tuple(seed_rgb)
        self._theme_cfg = theme_cfg
        self._seed2 = tuple(seed2_rgb) if seed2_rgb is not None else None
        self.update()

    # ------------------------------------------------------------------
    # 绘制辅助
    # ------------------------------------------------------------------
    def _font(self, px, bold=False, weight=None, spacing=None):
        f = QFont(self.family)
        f.setPixelSize(px)
        if weight is not None:
            f.setWeight(weight)
        elif bold:
            f.setWeight(QFont.Bold)
        if spacing:
            f.setLetterSpacing(QFont.AbsoluteSpacing, spacing)
        return f

    @staticmethod
    def _rounded_clip(p, rect, radius):
        path = QPainterPath()
        path.addRoundedRect(rect, radius, radius)
        p.setClipPath(path)
        return path

    def paintEvent(self, ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.TextAntialiasing, True)
        w, h = float(self.width()), float(self.height())
        rect = QRectF(0.5, 0.5, w - 1.0, h - 1.0)
        _paint_glass(p, rect, CARD_RADIUS, CARD_FILL_ALPHA, CARD_BORDER_ALPHA)

        if self._seed is None:
            self._paint_empty(p, w)
        else:
            self._paint_palette(p, w)
        p.end()

    def _paint_empty(self, p, w):
        p.setPen(QColor(self.ACCENT))
        p.setFont(self._font(15, weight=QFont.DemiBold, spacing=1.4))
        p.drawText(QRectF(0, 157, w, 26), Qt.AlignHCenter | Qt.AlignVCenter,
                   "PALETTE")
        p.setPen(QColor(self.MUTED))
        p.setFont(self._font(12))
        p.drawText(QRectF(12, 216, w - 24, 20),
                   Qt.AlignHCenter | Qt.AlignVCenter, "导入图片并勾选「取色」后")
        p.drawText(QRectF(12, 240, w - 24, 20),
                   Qt.AlignHCenter | Qt.AlignVCenter, "此处将显示取色概览")

    def _paint_palette(self, p, w):
        seed = QColor(_hex(self._seed))
        cfg = self._theme_cfg
        f = self.family

        # 标题
        p.setPen(QColor(self.INK))
        p.setFont(self._font(13, weight=QFont.DemiBold))
        p.drawText(QRectF(14, 11, w - 28, 22), Qt.AlignLeft | Qt.AlignVCenter,
                   "取色概览")

        # 取色主色
        sx, sy, sw, sh = 14.0, 38.0, 56.0, 56.0
        swatch = QRectF(sx, sy, sw, sh)
        p.setPen(QPen(QColor(255, 255, 255, 238), 2))
        p.setBrush(QBrush(seed))
        p.drawRoundedRect(swatch.adjusted(1, 1, -1, -1), 12, 12)
        p.setPen(QColor(self.MUTED))
        p.setFont(self._font(11))
        p.drawText(QRectF(sx + 70, 42, w - sx - 82, 20),
                   Qt.AlignLeft | Qt.AlignVCenter, "取色主色")
        p.setPen(QColor(self.INK))
        p.setFont(self._font(17, weight=QFont.Bold))
        p.drawText(QRectF(sx + 70, 61, w - sx - 82, 26),
                   Qt.AlignLeft | Qt.AlignVCenter, "#" + rgb2hex(self._seed))

        # 色调板
        grid_top = 122.0
        p.setPen(QColor(self.SOFT))
        p.setFont(self._font(11, weight=QFont.DemiBold))
        p.drawText(QRectF(14, grid_top - 21, w - 28, 19),
                   Qt.AlignLeft | Qt.AlignVCenter, "色调板（Tonal Palettes）")
        label_w = 64.0
        left = 14.0 + label_w + 4.0
        cell_w = (w - left - 14.0) / float(len(MUY_TONES))
        row_h = 22.0
        y = grid_top + 6.0
        palettes = build_muy_palettes(self._seed, self._seed2)
        for name, tones in palettes:
            p.setPen(QColor(self.SOFT))
            p.setFont(self._font(10))
            p.drawText(QRectF(14, y, label_w, row_h - 3),
                       Qt.AlignLeft | Qt.AlignVCenter, name)
            for i, tone in enumerate(MUY_TONES):
                x0 = left + i * cell_w
                sw = QRectF(x0 + 1.2, y + 1.0, cell_w - 2.4, row_h - 4.0)
                p.setPen(Qt.NoPen)
                p.setBrush(QColor(_hex(tones[i])))
                p.drawRoundedRect(sw, 3, 3)
                if tone in (MUY_KEY_LIGHT, MUY_KEY_DARK):
                    key_pen = QColor(self.ACCENT) if tone == MUY_KEY_LIGHT else QColor(self.INK)
                    p.setPen(QPen(key_pen, 1.3))
                    p.setBrush(Qt.NoBrush)
                    p.drawRoundedRect(sw.adjusted(0.7, 0.7, -0.7, -0.7), 2.5, 2.5)
            y += row_h

        tick_y = y + 3.0
        p.setFont(self._font(9))
        for i, tone in enumerate(MUY_TONES):
            if tone in (0, 40, 80, 100):
                x0 = left + i * cell_w + cell_w / 2.0
                p.setPen(QColor(self.MUTED))
                p.drawText(QRectF(x0 - 12, tick_y - 8, 24, 16), Qt.AlignCenter,
                           str(tone))

        # PPT 主题预览
        if cfg:
            prev_y = tick_y + 18.0
            p.setPen(QColor(self.SOFT))
            p.setFont(self._font(11, weight=QFont.DemiBold))
            p.drawText(QRectF(14, prev_y - 9, w - 28, 18),
                       Qt.AlignLeft | Qt.AlignVCenter, "PPT 主题预览")
            px, py, pw, ph = 14.0, prev_y + 14.0, w - 28.0, 78.0
            preview = QRectF(px, py, pw, ph)
            p.save()
            self._rounded_clip(p, preview, 12)
            p.fillRect(preview, QColor(_hex(cfg["bg_bottom"])))
            p.fillRect(QRectF(px, py, pw, 5), QColor(_hex(cfg["accent"])))
            p.fillRect(QRectF(px, py + 5, pw * 0.5, ph - 5),
                       QColor(_hex(cfg["bg_top"])))
            p.fillRect(QRectF(px + 12, py + 18, 110, 8),
                       QColor(_hex(cfg["dark"])))
            p.fillRect(QRectF(px + 12, py + 34, 150, 5),
                       QColor(_hex(cfg["muted"])))
            p.fillRect(QRectF(px + 12, py + 45, 118, 5),
                       QColor(_hex(cfg["muted"])))
            p.fillRect(QRectF(px + pw - 46, py + 16, 32, 32),
                       QColor(_hex(cfg["accent"])))
            p.fillRect(QRectF(px + pw - 80, py + 16, 24, 26),
                       QColor(_hex(cfg["accent2"])))
            p.restore()
            p.setPen(QPen(QColor(255, 255, 255, 170), 1))
            p.setBrush(Qt.NoBrush)
            p.drawRoundedRect(preview.adjusted(0.5, 0.5, -0.5, -0.5), 12, 12)


# ==========================================================

# 第三部分：共享 GUI 组件（薰衣草玻璃拟态）

# ==========================================================

# ── 统一 UI 设计令牌（所有页面共享） ─────────────────────────
CARD_RADIUS = 20
CARD_FILL_ALPHA = 170
CARD_BORDER_ALPHA = 225
PAGE_MARGINS = (12, 10, 12, 10)
PAGE_SPACING = 10
CARD_MARGINS = (18, 16, 18, 16)
CARD_SPACING = 10
CONTROL_HEIGHT = 36
PRIMARY_HEIGHT = 42
PROGRESS_HEIGHT = 8


def _paint_glass(p, rect, radius=CARD_RADIUS,
                 fill_alpha=CARD_FILL_ALPHA, border_alpha=CARD_BORDER_ALPHA):
    """统一柔白玻璃底：半透明白 + 柔白细描边。"""
    p.setPen(QPen(QColor(255, 255, 255, border_alpha), 1))
    p.setBrush(QColor(255, 255, 255, fill_alpha))
    p.drawRoundedRect(rect, radius, radius)


class BackgroundWidget(QWidget):
    """统一浅薰衣草渐变背景与两团柔光；主窗口与两个页面共用。"""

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
    """统一圆角柔白玻璃卡片。"""

    def __init__(self, radius=CARD_RADIUS,
                 fill_alpha=CARD_FILL_ALPHA, border_alpha=CARD_BORDER_ALPHA,
                 parent=None):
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


class SoftComboBox(QComboBox):
    """圆角淡紫下拉框；原生下拉列表保留键盘与鼠标操作。"""

    def paintEvent(self, ev):
        super().paintEvent(ev)
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        c = QColor("#8B6FD4") if self.isEnabled() else QColor("#B9B0CA")
        pen = QPen(c, 1.7)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        cx = self.width() - 17.0
        cy = self.height() / 2.0 + 0.5
        path = QPainterPath()
        path.moveTo(cx - 4.0, cy - 2.0)
        path.lineTo(cx, cy + 2.0)
        path.lineTo(cx + 4.0, cy - 2.0)
        p.drawPath(path)
        p.end()


class SpecDialog(QDialog):
    """《大纲格式规范》独立查看窗口。"""

    def __init__(self, on_save, parent=None):
        super().__init__(parent)
        self._on_save = on_save
        self.setObjectName("SpecDialog")
        self.setWindowTitle("大纲格式规范")
        self.resize(680, 760)
        self.setMinimumSize(480, 420)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 14)
        lay.setSpacing(10)
        top = QHBoxLayout()
        top.setContentsMargins(0, 0, 0, 0)
        top.addStretch(1)
        btn = QPushButton("💾 另存为大纲规范")
        btn.setObjectName("GhostButton")
        btn.setCursor(Qt.PointingHandCursor)
        btn.clicked.connect(self._on_save)
        top.addWidget(btn)
        lay.addLayout(top)

        self.txt = QPlainTextEdit(self)
        self.txt.setObjectName("SpecText")
        self.txt.setReadOnly(True)
        self.txt.setFrameShape(QFrame.NoFrame)
        self.txt.setFont(QFont("Consolas", 11))
        self.txt.setWordWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        self.txt.document().setDocumentMargin(12)
        self.txt.setPlainText(OUTLINE_SPEC_MD)
        lay.addWidget(self.txt, 1)


FONT_CHOICES = ["微软雅黑", "思源黑体", "等线", "宋体", "黑体", "楷体"]

THEME_CHOICES = list(THEME_HEX.keys())

# ==========================================================

# 第四部分：页面一 · PPT 自动生成

# ==========================================================

class GeneratorPage(BackgroundWidget):
    _generation_done = pyqtSignal(str, int, str)

    def __init__(self):
        super().__init__()
        self.cover_image_path = None
        self.on_send_to_animation = None
        self._busy = False
        self._profile_cache_path = None
        self._profile_cache = None

        self._generation_done.connect(self._done)

        self._outer = QVBoxLayout(self)
        self._outer.setContentsMargins(*PAGE_MARGINS)
        self._outer.setSpacing(PAGE_SPACING)

        family = "Microsoft YaHei"
        self._build_body(family)
        self._build_bottom(family)

    # ------------------------------------------------------------------
    # 界面搭建 —— 与「批量添加动画」页共用同一套卡片、控件与间距规范
    # ------------------------------------------------------------------
    def _build_body(self, family):
        body = QWidget()
        body.setObjectName("Body")
        self._outer.addWidget(body, 1)
        body_lay = QHBoxLayout(body)
        body_lay.setContentsMargins(0, 0, 0, 0)
        body_lay.setSpacing(12)

        # ── 左侧：工具栏 + 大纲编辑区（宽度自适应）──────────────────
        left = QWidget()
        left.setObjectName("LeftColumn")
        left.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        body_lay.addWidget(left, 1)
        left_lay = QVBoxLayout(left)
        left_lay.setContentsMargins(0, 0, 0, 0)
        left_lay.setSpacing(6)

        tbar = QWidget()
        tbar.setObjectName("TopBar")
        tbar_lay = QHBoxLayout(tbar)
        tbar_lay.setContentsMargins(0, 0, 0, 0)
        tbar_lay.setSpacing(6)
        for text, command in (
            ("📂 导入大纲文件", self.import_file),
            ("🗑 清空", self.clear_text),
        ):
            btn = QPushButton(text)
            btn.setObjectName("GhostButton")
            btn.setFixedHeight(CONTROL_HEIGHT)
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(command)
            tbar_lay.addWidget(btn)
        tbar_lay.addStretch(1)
        hint = QLabel("支持 .txt / .md 纯文本")
        hint.setObjectName("ToolbarHint")
        tbar_lay.addWidget(hint)
        left_lay.addWidget(tbar)

        self.editor_panel = GlassPanel()
        editor_lay = QVBoxLayout(self.editor_panel)
        editor_lay.setContentsMargins(0, 0, 0, 0)
        editor_lay.setSpacing(0)
        self.editor = QPlainTextEdit()
        self.editor.setObjectName("Editor")
        self.editor.setFrameShape(QFrame.NoFrame)
        self.editor.setFont(QFont(family, 10))
        self.editor.setWordWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        self.editor.setUndoRedoEnabled(True)
        self.editor.document().setDocumentMargin(14)
        self.editor.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.editor.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.editor.viewport().setAutoFillBackground(False)
        pal = self.editor.palette()
        pal.setColor(QPalette.Base, QColor(0, 0, 0, 0))
        pal.setColor(QPalette.Text, QColor("#2A2438"))
        self.editor.setPalette(pal)
        editor_lay.addWidget(self.editor)
        left_lay.addWidget(self.editor_panel, 1)

        # ── 右侧：固定 320px 的可滚动设置栏（顺序与原版一致）───────────
        right_outer = QScrollArea()
        right_outer.setObjectName("SideScroll")
        right_outer.setFixedWidth(320)
        right_outer.setFrameShape(QFrame.NoFrame)
        right_outer.setWidgetResizable(True)
        right_outer.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        right_outer.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        right_outer.viewport().setAutoFillBackground(False)
        body_lay.addWidget(right_outer)

        right = QWidget()
        right.setObjectName("SideContent")
        right_outer.setWidget(right)
        right_lay = QVBoxLayout(right)
        right_lay.setContentsMargins(0, 0, 10, 4)
        right_lay.setSpacing(10)

        # 1) 封面图片（可选）
        img_box = GlassPanel()
        img_box.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        img_lay = QVBoxLayout(img_box)
        img_lay.setContentsMargins(14, 11, 14, 11)
        img_lay.setSpacing(6)
        img_title = QLabel("封面图片（可选）")
        img_title.setObjectName("CardTitle")
        img_lay.addWidget(img_title)

        self.lbl_image = QLabel("未选择")
        self.lbl_image.setObjectName("FileWell")
        self.lbl_image.setProperty("selected", False)
        self.lbl_image.setMinimumHeight(32)
        self.lbl_image.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.lbl_image.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        img_lay.addWidget(self.lbl_image)

        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        btn_choose = QPushButton("选择图片")
        btn_choose.setObjectName("GhostButton")
        btn_choose.setCursor(Qt.PointingHandCursor)
        btn_choose.clicked.connect(self.choose_image)
        btn_clear = QPushButton("清除")
        btn_clear.setObjectName("GhostButton")
        btn_clear.setCursor(Qt.PointingHandCursor)
        btn_clear.clicked.connect(self.clear_image)
        row.addWidget(btn_choose, 1)
        row.addWidget(btn_clear, 1)
        img_lay.addLayout(row)

        self.var_monet = QCheckBox("从图片取色")
        self.var_monet.setObjectName("OptionCheck")
        self.var_monet.setChecked(True)
        self.var_monet.setCursor(Qt.PointingHandCursor)
        self.var_monet.stateChanged.connect(self._sync_theme_state)
        img_lay.addWidget(self.var_monet)
        if not HAS_PIL:
            pil_tip = QLabel("⚠ 未检测到 Pillow，取色不可用\n   pip install Pillow")
            pil_tip.setObjectName("WarningText")
            pil_tip.setWordWrap(True)
            img_lay.addWidget(pil_tip)
        right_lay.addWidget(img_box)

        # 2) 动态取色面板
        self.color_panel = DynamicColorPanel(right, width=300, family=family)
        right_lay.addWidget(self.color_panel, 0, Qt.AlignLeft)

        # 3) 生成选项
        box = GlassPanel()
        box.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        box_lay = QVBoxLayout(box)
        box_lay.setContentsMargins(14, 12, 14, 13)
        box_lay.setSpacing(5)
        box_title = QLabel("生成选项")
        box_title.setObjectName("CardTitle")
        box_lay.addWidget(box_title)
        box_lay.addSpacing(2)

        self.lbl_theme_hint = QLabel("配色主题（无图或关闭取色时使用）")
        self.lbl_theme_hint.setObjectName("FieldHelp")
        self.lbl_theme_hint.setWordWrap(True)
        box_lay.addWidget(self.lbl_theme_hint)

        self.var_theme = SoftComboBox()
        self.var_theme.addItems(THEME_CHOICES)
        self.var_theme.setCurrentIndex(0)
        self.var_theme.setFixedHeight(34)
        self.var_theme.setCursor(Qt.PointingHandCursor)
        box_lay.addWidget(self.var_theme)
        box_lay.addSpacing(3)

        lbl_font = QLabel("正文字体")
        lbl_font.setObjectName("FieldLabel")
        box_lay.addWidget(lbl_font)
        self.cmb_font = SoftComboBox()
        self.cmb_font.addItems(FONT_CHOICES)
        self.cmb_font.setCurrentIndex(0)
        self.cmb_font.setFixedHeight(34)
        self.cmb_font.setCursor(Qt.PointingHandCursor)
        box_lay.addWidget(self.cmb_font)
        box_lay.addSpacing(2)

        self.var_pagenum = QCheckBox("显示页码")
        self.var_pagenum.setObjectName("OptionCheck")
        self.var_pagenum.setChecked(True)
        self.var_pagenum.setCursor(Qt.PointingHandCursor)
        box_lay.addWidget(self.var_pagenum)
        self.cmb_theme = self.var_theme
        right_lay.addWidget(box)

        # 4) 使用说明
        help_box = GlassPanel()
        help_box.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        help_lay = QVBoxLayout(help_box)
        help_lay.setContentsMargins(14, 12, 14, 12)
        help_lay.setSpacing(7)
        help_title = QLabel("使用说明")
        help_title.setObjectName("CardTitle")
        help_lay.addWidget(help_title)
        help_text = QLabel("下方为《大纲格式规范》全文，\n可滚动查看或另存为 .md。")
        help_text.setObjectName("FieldHelp")
        help_text.setWordWrap(True)
        help_text.setAlignment(Qt.AlignLeft | Qt.AlignTop)
        help_lay.addWidget(help_text)

        spec_text = QPlainTextEdit()
        spec_text.setObjectName("InsetText")
        spec_text.setReadOnly(True)
        spec_text.setFrameShape(QFrame.NoFrame)
        spec_text.setFont(QFont("Consolas", 9))
        spec_text.setWordWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        spec_text.document().setDocumentMargin(9)
        spec_text.setFixedHeight(190)
        spec_text.setPlainText(OUTLINE_SPEC_MD)
        spec_text.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        spec_text.viewport().setAutoFillBackground(False)
        help_lay.addWidget(spec_text)

        _srow = QWidget()
        _srow.setObjectName("HelpRow")
        srow_lay = QHBoxLayout(_srow)
        srow_lay.setContentsMargins(0, 0, 0, 0)
        srow_lay.setSpacing(6)
        btn_spec = QPushButton("📖 完整规范")
        btn_spec.setObjectName("GhostButton")
        btn_spec.setCursor(Qt.PointingHandCursor)
        btn_spec.clicked.connect(self._view_outline_spec)
        btn_spec_save = QPushButton("💾 另存为大纲规范")
        btn_spec_save.setObjectName("GhostButton")
        btn_spec_save.setCursor(Qt.PointingHandCursor)
        btn_spec_save.clicked.connect(self._save_outline_spec)
        srow_lay.addWidget(btn_spec)
        srow_lay.addWidget(btn_spec_save)
        srow_lay.addStretch(1)
        help_lay.addWidget(_srow)
        right_lay.addWidget(help_box)
        right_lay.addStretch(1)

        self._sync_theme_state()

    def _build_bottom(self, family):
        bottom = QWidget()
        bottom.setObjectName("BottomBar")
        bottom.setFixedHeight(PRIMARY_HEIGHT + 2)
        lay = QHBoxLayout(bottom)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)

        self.status = QLabel("就绪")
        self.status.setObjectName("StatusText")
        self.status.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.status.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        lay.addWidget(self.status)

        self.progress = QProgressBar()
        self.progress.setObjectName("Progress")
        self.progress.setTextVisible(False)
        self.progress.setFixedWidth(170)
        self.progress.setFixedHeight(PROGRESS_HEIGHT)
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        lay.addWidget(self.progress, 0, Qt.AlignVCenter)

        self.animate_next = QCheckBox("生成后加动画")
        self.animate_next.setObjectName("OptionCheck")
        self.animate_next.setCursor(Qt.PointingHandCursor)
        self.animate_next.setToolTip("生成完成后自动送入「批量添加动画」页处理")
        lay.addWidget(self.animate_next)

        self.btn_gen = QPushButton("▶  生成 PPT")
        self.btn_gen.setObjectName("PrimaryAction")
        self.btn_gen.setCursor(Qt.PointingHandCursor)
        self.btn_gen.setFixedHeight(PRIMARY_HEIGHT)
        self.btn_gen.setMinimumWidth(118)
        self.btn_gen.clicked.connect(self.generate)
        lay.addWidget(self.btn_gen)
        self._outer.addWidget(bottom)

    # ------------------------------------------------------------------
    # 样式状态
    # ------------------------------------------------------------------
    @staticmethod
    def _repolish(widget):
        widget.style().unpolish(widget)
        widget.style().polish(widget)
        widget.update()

    def _set_image_label(self, text, selected):
        self.lbl_image.setText(text)
        self.lbl_image.setToolTip("" if not selected else text)
        self.lbl_image.setProperty("selected", bool(selected))
        self._repolish(self.lbl_image)

    def _set_busy(self, busy):
        self._busy = bool(busy)
        self.btn_gen.setEnabled(not busy)
        if busy:
            self.progress.setRange(0, 0)
        else:
            self.progress.setRange(0, 1)
            self.progress.setValue(0)

    # ------------------------------------------------------------------
    # 大纲格式规范
    # ------------------------------------------------------------------
    def _view_outline_spec(self):
        dlg = SpecDialog(self._save_outline_spec, self)
        dlg.setAttribute(Qt.WA_DeleteOnClose, True)
        self._spec_dialog = dlg
        dlg.show()
        dlg.raise_()
        dlg.activateWindow()

    def _save_outline_spec(self):
        out, _ = QFileDialog.getSaveFileName(
            self, "另存为大纲规范", "大纲格式规范.md",
            "Markdown 文档 (*.md);;文本文件 (*.txt)")
        if not out:
            return
        if not os.path.splitext(out)[1]:
            out += ".md"
        try:
            with open(out, "w", encoding="utf-8") as f:
                f.write(OUTLINE_SPEC_MD)
            QMessageBox.information(self, "已保存", "大纲规范已另存为：" + out)
        except Exception as e:
            QMessageBox.critical(self, "保存失败", str(e))

    # ------------------------------------------------------------------
    # 动态取色
    # ------------------------------------------------------------------
    @staticmethod
    def _shorten_name(name, max_len=24):
        if len(name) <= max_len:
            return name
        keep = max_len - 3
        left_n = keep // 2 + keep % 2
        right_n = keep // 2
        return "%s...%s" % (name[:left_n], name[-right_n:])

    def _sync_theme_state(self, _checked=None):
        using_monet = (bool(self.cover_image_path)
                       and self.var_monet.isChecked() and HAS_PIL)
        if using_monet:
            self.cmb_theme.setEnabled(False)
            self.lbl_theme_hint.setText("配色主题（当前由封面莫奈取色接管）")
            self.lbl_theme_hint.setStyleSheet("color: #A39BB7;")
        else:
            self.cmb_theme.setEnabled(True)
            self.lbl_theme_hint.setText("配色主题（无图或关闭取色时使用）")
            self.lbl_theme_hint.setStyleSheet("color: #5E5674;")
        self._update_color_panel()

    def _update_color_panel(self):
        if (self.cover_image_path and self.var_monet.isChecked() and HAS_PIL):
            try:
                info = self._get_color_profile()
                cfg = _compose_light_theme(info, self.cmb_font.currentText(),
                                           cover_image=None)
                self.color_panel.show(cfg["accent"], cfg, cfg["accent2"])
                return
            except Exception:
                pass
        self.color_panel._empty()

    def _get_color_profile(self):
        """缓存当前封面的配色画像，选图时只分析一次。"""
        path = self.cover_image_path
        if (path != self._profile_cache_path) or self._profile_cache is None:
            self._profile_cache = extract_color_profile(path)
            self._profile_cache_path = path
        return self._profile_cache

    # ------------------------------------------------------------------
    # 文件与编辑
    # ------------------------------------------------------------------
    def choose_image(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择封面图片", "",
            "图片文件 (*.jpg *.jpeg *.png *.bmp *.gif *.webp);;所有文件 (*.*)")
        if not path:
            return
        self.cover_image_path = path
        base = os.path.basename(path)
        self._set_image_label(self._shorten_name(base), True)
        self.lbl_image.setToolTip(base)
        self._sync_theme_state()
        self.status.setText("已选择封面：%s" % base)
        if HAS_PIL:
            try:
                info = self._get_color_profile()
                cfg = _compose_light_theme(info, self.cmb_font.currentText())
                r1 = cfg["accent"]
                r2 = cfg["accent2"]
                self.status.setText(
                    "已选择封面：%s  主色 #%s / 辅色 #%s"
                    % (base, rgb2hex(r1), rgb2hex(r2)))
            except Exception:
                pass

    def clear_image(self):
        self.cover_image_path = None
        self._profile_cache_path = None
        self._profile_cache = None
        self._set_image_label("未选择", False)
        self._sync_theme_state()
        self.status.setText("已清除封面图片")

    def import_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择大纲文件", "",
            "文本文件 (*.txt *.md *.markdown);;所有文件 (*.*)")
        if not path:
            return
        content = None
        for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030", "big5"):
            try:
                with open(path, "r", encoding=enc) as f:
                    content = f.read()
                break
            except UnicodeDecodeError:
                continue
        if content is None:
            QMessageBox.critical(self, "读取失败",
                                 "无法识别文件编码，请另存为 UTF-8 后重试")
            return
        self.editor.setPlainText(content)
        self.status.setText("已导入：%s" % os.path.basename(path))

    def clear_text(self):
        self.editor.clear()
        self.status.setText("已清空")

    # ------------------------------------------------------------------
    # 生成
    # ------------------------------------------------------------------
    def generate(self):
        if self._busy:
            return
        if not HAS_PPTX:
            QMessageBox.critical(
                self, "缺少依赖",
                "生成 PPT 需要 python-pptx，请执行：\n\npip install python-pptx")
            return
        text = self.editor.toPlainText().strip()
        if not text:
            QMessageBox.warning(self, "提示", "请先粘贴或导入大纲文本")
            return

        out, _ = QFileDialog.getSaveFileName(
            self, "保存 PPT", "output.pptx",
            "PowerPoint 演示文稿 (*.pptx)")
        if not out:
            return
        if not out.lower().endswith(".pptx"):
            out += ".pptx"

        use_monet = bool(self.cover_image_path) and self.var_monet.isChecked()
        if use_monet and HAS_PIL:
            self.status.setText("正在从封面提取莫奈配色…")
            try:
                cfg = build_monet_theme(self.cover_image_path,
                                        self.cmb_font.currentText(),
                                        self.var_pagenum.isChecked())
            except Exception as e:
                QMessageBox.warning(self, "取色失败",
                                    "将改用静态主题配色。\n\n%s" % e)
                cfg = make_cfg(self.var_theme.currentText(),
                               self.cmb_font.currentText(),
                               self.var_pagenum.isChecked())
                if self.cover_image_path:
                    cfg["cover_image"] = self.cover_image_path
        else:
            if use_monet and not HAS_PIL:
                QMessageBox.warning(
                    self, "未安装 Pillow",
                    "封面取色需要 Pillow。\n将跳过取色，仅将图片用作封面背景。")
            cfg = make_cfg(self.var_theme.currentText(),
                           self.cmb_font.currentText(),
                           self.var_pagenum.isChecked())
            if self.cover_image_path:
                cfg["cover_image"] = self.cover_image_path

        self._set_busy(True)
        self.status.setText("正在解析大纲并生成幻灯片…")
        seed = random.randint(0, 2 ** 31 - 1)

        def work():
            try:
                slides = parse_outline(text)
                if not slides:
                    raise ValueError("未能从文本中解析出任何幻灯片内容")
                build_pptx(slides, out, cfg, seed=seed)
            except Exception:
                self._generation_done.emit(out, 0, traceback.format_exc())
            else:
                self._generation_done.emit(out, len(slides), "")

        threading.Thread(target=work, daemon=True).start()

    def _done(self, path, n, err):
        self._set_busy(False)
        if err:
            self.status.setText("生成失败")
            QMessageBox.critical(self, "生成失败", err)
            return
        self.status.setText("✅ 已生成 %d 页：%s" % (n, os.path.basename(path)))
        if self.animate_next.isChecked() and self.on_send_to_animation is not None:
            self.on_send_to_animation(path)
            return
        if self._ask_open(path, n):
            try:
                if os.name == "nt":
                    os.startfile(path)
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", path])
                else:
                    subprocess.Popen(["xdg-open", path])
            except Exception:
                pass

    def _ask_open(self, path, n):
        """生成完成后的询问框；使用中文按钮，保持与整套界面一致的淡紫样式。"""
        box = QMessageBox(QMessageBox.Question, "完成",
                          "已生成 %d 页幻灯片：\n%s\n\n是否立即打开？" % (n, path),
                          QMessageBox.NoButton, self)
        btn_yes = box.addButton("立即打开", QMessageBox.YesRole)
        btn_no = box.addButton("暂不打开", QMessageBox.NoRole)
        box.setDefaultButton(btn_yes)
        box.setEscapeButton(btn_no)
        box.exec_()
        return box.clickedButton() is btn_yes


# ==========================================================

# 第五部分：页面二 · 批量添加动画

# ==========================================================

class AnimationPage(BackgroundWidget):
    _progress_signal = pyqtSignal(int, int)
    _log_signal = pyqtSignal(str)
    _done_signal = pyqtSignal(bool, str)

    def __init__(self):
        super().__init__()
        self.worker = None
        self._busy = False

        self._progress_signal.connect(self._update_progress)
        self._log_signal.connect(self.log)
        self._done_signal.connect(self._on_done)

        family = "Microsoft YaHei"
        self._build_ui(family)

    # ------------------------------------------------------------------
    # 界面：与「PPT 自动生成」页共用同一套卡片、控件与间距规范
    # ------------------------------------------------------------------
    def _build_ui(self, family):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(*PAGE_MARGINS)
        outer.setSpacing(PAGE_SPACING)

        body = GlassPanel()
        self.body_card = body
        outer.addWidget(body, 1)
        lay = QVBoxLayout(body)
        lay.setContentsMargins(*CARD_MARGINS)
        lay.setSpacing(CARD_SPACING)

        # 输入 / 输出：统一的「标签｜输入框｜按钮」三列网格
        form = QGridLayout()
        form.setContentsMargins(0, 0, 0, 0)
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(11)
        form.setColumnStretch(1, 1)

        lbl_in = QLabel("输入 PPT：")
        lbl_in.setObjectName("FieldLabel")
        form.addWidget(lbl_in, 0, 0, Qt.AlignVCenter)
        self.in_edit = QLineEdit()
        self.in_edit.setObjectName("TextInput")
        self.in_edit.setFixedHeight(CONTROL_HEIGHT)
        self.in_edit.setPlaceholderText("选择或粘贴要处理的演示文稿路径")
        self.in_edit.setClearButtonEnabled(False)
        form.addWidget(self.in_edit, 0, 1)
        self.btn_in = QPushButton("浏览…")
        self.btn_in.setObjectName("GhostButton")
        self.btn_in.setCursor(Qt.PointingHandCursor)
        self.btn_in.setFixedSize(96, CONTROL_HEIGHT)
        self.btn_in.clicked.connect(self.choose_input)
        form.addWidget(self.btn_in, 0, 2)

        lbl_out = QLabel("输出 PPT：")
        lbl_out.setObjectName("FieldLabel")
        form.addWidget(lbl_out, 1, 0, Qt.AlignVCenter)
        self.out_edit = QLineEdit()
        self.out_edit.setObjectName("TextInput")
        self.out_edit.setFixedHeight(CONTROL_HEIGHT)
        self.out_edit.setPlaceholderText("选择动画演示文稿的保存位置")
        self.out_edit.setClearButtonEnabled(False)
        form.addWidget(self.out_edit, 1, 1)
        self.btn_out = QPushButton("另存为…")
        self.btn_out.setObjectName("GhostButton")
        self.btn_out.setCursor(Qt.PointingHandCursor)
        self.btn_out.setFixedSize(96, CONTROL_HEIGHT)
        self.btn_out.clicked.connect(self.choose_output)
        form.addWidget(self.btn_out, 1, 2)
        lay.addLayout(form)

        # 一键导出
        self.start_btn = QPushButton("导出")
        self.start_btn.setObjectName("PrimaryAction")
        self.start_btn.setCursor(Qt.PointingHandCursor)
        self.start_btn.setFixedHeight(PRIMARY_HEIGHT)
        self.start_btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.start_btn.clicked.connect(self.start)
        lay.addWidget(self.start_btn)

        # 进度条与状态
        self.progress = QProgressBar()
        self.progress.setObjectName("Progress")
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFixedHeight(PROGRESS_HEIGHT)
        lay.addWidget(self.progress)

        self.status_label = QLabel("就绪")
        self.status_label.setObjectName("StatusText")
        self.status_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.status_label.setMinimumHeight(19)
        lay.addWidget(self.status_label)

        log_row = QHBoxLayout()
        log_row.setContentsMargins(0, 0, 0, 0)
        log_row.setSpacing(8)
        log_title = QLabel("日志")
        log_title.setObjectName("CardTitle")
        log_row.addWidget(log_title)
        log_row.addStretch(1)
        log_hint = QLabel("实时记录处理进度")
        log_hint.setObjectName("FieldHelp")
        log_row.addWidget(log_hint)
        lay.addLayout(log_row)

        # 与其他文本区共用 InsetText 表面，仅保留字体与滚动行为差异
        self.log_text = QPlainTextEdit()
        self.log_text.setObjectName("InsetText")
        self.log_text.setReadOnly(True)
        self.log_text.setFrameShape(QFrame.NoFrame)
        self.log_text.setWordWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        self.log_text.setPlaceholderText("等待开始…处理日志会显示在这里")
        self.log_text.setFont(QFont(family, 10))
        self.log_text.document().setDocumentMargin(12)
        self.log_text.setMinimumHeight(120)
        self.log_text.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        lay.addWidget(self.log_text, 1)

    # ------------------------------------------------------------------
    # 事件（与原版方法同名，便于继续维护）
    # ------------------------------------------------------------------
    def choose_input(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择要处理的 PPT", "",
            "PowerPoint 文件 (*.pptx *.ppt *.pptm);;所有文件 (*.*)")
        if path:
            self.in_edit.setText(path)
            if not self.out_edit.text().strip():
                base, ext = os.path.splitext(path)
                self.out_edit.setText(base + "_animated" + (ext or ".pptx"))

    def choose_output(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "选择导出位置", "",
            "PowerPoint 文件 (*.pptx *.ppt *.pptm);;所有文件 (*.*)")
        if path:
            if not os.path.splitext(path)[1]:
                path += ".pptx"
            self.out_edit.setText(path)

    def log(self, text):
        self.log_text.appendPlainText(str(text))
        self.log_text.moveCursor(QTextCursor.End)
        bar = self.log_text.verticalScrollBar()
        bar.setValue(bar.maximum())

    def set_status(self, text):
        self.status_label.setText(text)

    def _update_progress(self, cur, total):
        self.progress.setMaximum(max(int(total), 1))
        self.progress.setValue(int(cur))
        self.set_status("正在处理：{}/{}".format(cur, total))

    def start(self):
        if self.worker and self.worker.is_alive():
            return
        if not HAS_WIN32:
            QMessageBox.critical(
                self, "缺少依赖",
                "批量添加动画需要 pywin32，请执行：\n\npip install pywin32")
            return
        inp = self.in_edit.text().strip()
        out = self.out_edit.text().strip()
        if not inp or not os.path.isfile(inp):
            QMessageBox.critical(self, "错误", "请选择有效的输入 PPT 文件")
            return
        if not out:
            QMessageBox.critical(self, "错误", "请选择输出路径")
            return
        if os.path.abspath(inp) == os.path.abspath(out):
            QMessageBox.critical(self, "错误", "输出路径不能与输入相同")
            return
        if not os.path.splitext(out)[1]:
            out += ".pptx"
            self.out_edit.setText(out)

        self.progress.setValue(0)
        self.start_btn.setEnabled(False)
        self._busy = True
        self.set_status("正在启动…")
        self.log("=" * 42)
        self.log("输入：{}".format(inp))
        self.log("输出：{}".format(out))

        self.worker = threading.Thread(target=self._run, args=(inp, out), daemon=True)
        self.worker.start()

    def _run(self, inp, out):
        try:
            process_pptx(
                inp, out,
                progress_cb=lambda cur, total: self._progress_signal.emit(cur, total),
                log_cb=lambda text: self._log_signal.emit(text),
            )
            self._done_signal.emit(True, out)
        except Exception as e:
            self._done_signal.emit(False, str(e))

    def _ask_open_folder(self, info):
        """导出完成后用与界面一致的中文淡紫对话框询问。"""
        box = QMessageBox(QMessageBox.Question, "完成",
                          "导出完成：\n{}\n\n是否打开输出所在文件夹？".format(info),
                          QMessageBox.NoButton, self)
        btn_yes = box.addButton("打开文件夹", QMessageBox.YesRole)
        btn_no = box.addButton("暂不打开", QMessageBox.NoRole)
        box.setDefaultButton(btn_yes)
        box.setEscapeButton(btn_no)
        box.exec_()
        return box.clickedButton() is btn_yes

    def _on_done(self, ok, info):
        self._busy = False
        self.start_btn.setEnabled(True)
        if ok:
            self.set_status("完成")
            self.log("处理完成 ✓")
            if self._ask_open_folder(info):
                folder = os.path.dirname(os.path.abspath(info))
                try:
                    os.startfile(folder)
                except Exception:
                    pass
        else:
            self.set_status("失败")
            self.log("处理失败：{}".format(info))
            QMessageBox.critical(self, "失败", info)

# ==========================================================

# 全局样式表（合并两版视觉规则）

# ==========================================================

STYLE = """
/* ============================================================
   PPT Studio · 统一视觉系统
   主色 #8B6FD4 / #6E52BE / #B79CF0
   文字 #2A2438 / #5E5674 / #8D85A3
   卡片圆角 20px · 控件圆角 11px · 输入框 36px · 主按钮 42px · 进度条 8px
   ============================================================ */
* {
    font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans SC", "Segoe UI", sans-serif;
    outline: none;
}
QMainWindow, QDialog, QMessageBox { background: #FBF9FE; }
QDialog#SpecDialog {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                                stop:0 #FBF9FE, stop:0.38 #F6F2FC, stop:1 #EDE6F9);
}
QWidget { color: #2A2438; }
QLabel { background: transparent; }
QWidget#Body, QWidget#LeftColumn, QWidget#TopBar, QWidget#BottomBar,
QWidget#HelpRow, QWidget#SideContent, QWidget#MainTabs,
QScrollArea#SideScroll { background: transparent; border: none; }
QScrollArea { background: transparent; border: none; }
QScrollArea > QWidget > QWidget { background: transparent; }

/* ── 文字层级 ─────────────────────────────────────────────── */
QLabel#ToolbarHint { color: #8D85A3; font-size: 11px; }
QLabel#CardTitle { color: #2A2438; font-size: 13px; font-weight: 700; }
QLabel#FieldLabel { color: #2A2438; font-size: 12px; font-weight: 600; }
QLabel#FieldHelp { color: #8D85A3; font-size: 11px; }
QLabel#StatusText { color: #5E5674; font-size: 12px; }
QLabel#WarningText { color: #C25772; font-size: 11px; }

/* ── 统一表面：输入框 / 文件位 / 文本区 ────────────────────── */
QLineEdit#TextInput {
    background: rgba(255, 255, 255, 0.72);
    border: 1px solid rgba(139, 111, 212, 0.24);
    border-radius: 11px;
    padding: 0px 12px;
    color: #2A2438;
    font-size: 12px;
}
QLineEdit#TextInput:hover {
    border-color: rgba(139, 111, 212, 0.48);
    background: rgba(255, 255, 255, 0.88);
}
QLineEdit#TextInput:focus {
    border-color: #8B6FD4;
    background: rgba(255, 255, 255, 0.97);
}
QLabel#FileWell {
    background: rgba(255, 255, 255, 0.72);
    border: 1px solid rgba(139, 111, 212, 0.24);
    border-radius: 11px;
    padding: 7px 10px;
    color: #8D85A3;
    font-size: 11px;
}
QLabel#FileWell[selected="true"] {
    background: rgba(255, 255, 255, 0.86);
    border-color: rgba(139, 111, 212, 0.36);
    color: #2A2438;
}
QPlainTextEdit {
    selection-background-color: rgba(139, 111, 212, 0.28);
    selection-color: #2A2438;
}
QPlainTextEdit#Editor {
    background: transparent;
    border: none;
    color: #2A2438;
}
QPlainTextEdit#InsetText, QPlainTextEdit#LogText, QPlainTextEdit#SpecText {
    background: rgba(255, 255, 255, 0.66);
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-radius: 12px;
    color: #3A314C;
}

/* ── 按钮体系：Primary / Ghost（保留旧 objectName 别名） ────── */
QPushButton#PrimaryAction, QPushButton#Primary, QPushButton#PrimaryWide {
    background: rgba(139, 111, 212, 0.18);
    border: 1px solid rgba(139, 111, 212, 0.12);
    border-radius: 12px;
    color: #6E52BE;
    padding: 8px 18px;
    font-weight: 700;
    font-size: 13px;
}
QPushButton#PrimaryAction:hover, QPushButton#Primary:hover, QPushButton#PrimaryWide:hover {
    background: rgba(139, 111, 212, 0.28);
}
QPushButton#PrimaryAction:pressed, QPushButton#Primary:pressed, QPushButton#PrimaryWide:pressed {
    background: rgba(139, 111, 212, 0.38);
}
QPushButton#PrimaryAction:disabled, QPushButton#Primary:disabled, QPushButton#PrimaryWide:disabled {
    background: rgba(139, 111, 212, 0.07);
    color: #B0A8C0;
}
QPushButton#GhostButton, QPushButton#Ghost, QPushButton#GhostCompact {
    background: rgba(255, 255, 255, 0.68);
    border: 1px solid rgba(255, 255, 255, 0.98);
    border-radius: 11px;
    color: #2A2438;
    padding: 6px 12px;
    min-height: 34px;
    font-weight: 600;
    font-size: 12px;
}
QPushButton#GhostButton:hover, QPushButton#Ghost:hover, QPushButton#GhostCompact:hover {
    background: rgba(255, 255, 255, 0.92);
}
QPushButton#GhostButton:pressed, QPushButton#Ghost:pressed, QPushButton#GhostCompact:pressed {
    background: rgba(240, 234, 252, 0.95);
}
QPushButton#GhostButton:disabled, QPushButton#Ghost:disabled, QPushButton#GhostCompact:disabled {
    background: rgba(255, 255, 255, 0.32);
    color: #B0A8C0;
}

/* ── 勾选框 ─────────────────────────────────────────────── */
QCheckBox#OptionCheck { color: #2A2438; font-size: 12px; spacing: 8px; }
QCheckBox#OptionCheck::indicator {
    width: 16px;
    height: 16px;
    border-radius: 5px;
    border: 1px solid #B79CF0;
    background: #FFFFFF;
}
QCheckBox#OptionCheck::indicator:hover { border-color: #8B6FD4; }
QCheckBox#OptionCheck::indicator:checked { background: #8B6FD4; border-color: #8B6FD4; }

/* ── 下拉框 ─────────────────────────────────────────────── */
QComboBox {
    background: rgba(255, 255, 255, 0.78);
    border: 1px solid rgba(139, 111, 212, 0.26);
    border-radius: 10px;
    padding: 4px 30px 4px 10px;
    color: #2A2438;
    font-size: 12px;
    font-weight: 500;
}
QComboBox:hover {
    border-color: rgba(139, 111, 212, 0.55);
    background: rgba(255, 255, 255, 0.94);
}
QComboBox:focus { border-color: #8B6FD4; }
QComboBox:disabled {
    background: rgba(255, 255, 255, 0.38);
    border-color: rgba(139, 111, 212, 0.14);
    color: #9C94B0;
}
QComboBox::drop-down { border: none; background: transparent; width: 28px; }
QComboBox::down-arrow { image: none; width: 0px; height: 0px; }
QComboBox QAbstractItemView {
    background: #FBF9FE;
    border: 1px solid rgba(139, 111, 212, 0.30);
    border-radius: 8px;
    padding: 4px;
    selection-background-color: #EEE7FA;
    selection-color: #5F46AD;
    outline: 0;
}
QComboBox QAbstractItemView::item { min-height: 28px; padding: 2px 8px; }

/* ── 进度条 ─────────────────────────────────────────────── */
QProgressBar#Progress {
    background: rgba(139, 111, 212, 0.12);
    border: none;
    border-radius: 4px;
}
QProgressBar#Progress::chunk {
    border-radius: 4px;
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                                stop:0 #8B6FD4, stop:1 #B79CF0);
}

/* ── 滚动条 ─────────────────────────────────────────────── */
QScrollBar:vertical { background: transparent; width: 10px; margin: 4px 1px; }
QScrollBar::handle:vertical {
    background: rgba(139, 111, 212, 0.30);
    border-radius: 4px;
    min-height: 32px;
}
QScrollBar::handle:vertical:hover { background: rgba(139, 111, 212, 0.48); }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px; width: 0px; background: transparent; border: none;
}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: transparent; }
QScrollBar:horizontal { height: 0px; background: transparent; }

/* ── 主窗口标签栏（清除默认底部分隔线） ────────────────────── */
QTabWidget { border: none; background: transparent; }
QTabWidget::pane {
    border: none;
    border-top: none;
    background: transparent;
}
QTabBar {
    background: transparent;
    border: none;
    border-bottom: none;
}
QTabBar::tab {
    background: rgba(255, 255, 255, 0.45);
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-bottom: none;
    border-top-left-radius: 12px;
    border-top-right-radius: 12px;
    color: #5E5674;
    padding: 10px 28px;
    margin-top: 2px;
    margin-right: 8px;
    font-size: 13px;
    font-weight: 600;
}
QTabBar::tab:hover:!selected { background: rgba(255, 255, 255, 0.76); }
QTabBar::tab:selected {
    background: rgba(255, 255, 255, 0.96);
    border: 1px solid rgba(139, 111, 212, 0.28);
    border-bottom: none;
    color: #6E52BE;
}

/* ── 对话框按钮与提示 ───────────────────────────────────── */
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
QToolTip {
    background: #2A2438;
    color: white;
    border: none;
    padding: 4px 8px;
    border-radius: 4px;
}
"""

# ============================================================
# 主窗口与入口
# ============================================================
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PPT 辅助工具")
        self.resize(1240, 820)
        self.setMinimumSize(1000, 680)

        backdrop = BackgroundWidget(self)
        self.setCentralWidget(backdrop)
        outer = QVBoxLayout(backdrop)
        outer.setContentsMargins(*PAGE_MARGINS)
        outer.setSpacing(PAGE_SPACING)

        # 顶部不再放置品牌栏，直接由标签栏进入功能页
        self.tabs = QTabWidget()
        self.tabs.setObjectName("MainTabs")
        self.gen_page = GeneratorPage()
        self.anim_page = AnimationPage()
        self.tabs.addTab(self.gen_page, "PPT 生成")
        self.tabs.addTab(self.anim_page, "批量添加动画")
        self.gen_page.on_send_to_animation = self.send_to_animation
        outer.addWidget(self.tabs, 1)

        if not HAS_PPTX or not HAS_WIN32 or not HAS_PIL:
            missing = []
            if not HAS_PPTX:
                missing.append("python-pptx（生成 PPT）")
            if not HAS_PIL:
                missing.append("Pillow（封面取色）")
            if not HAS_WIN32:
                missing.append("pywin32（批量动画）")
            self.gen_page.status.setText(
                "提示：未安装 " + "、".join(missing) + "，对应功能不可用")

    def send_to_animation(self, path):
        """从「自动生成」跳转到「批量添加动画」，自动填入路径并启动。"""
        self.tabs.setCurrentWidget(self.anim_page)
        self.anim_page.in_edit.setText(path)
        base, ext = os.path.splitext(path)
        self.anim_page.out_edit.setText(base + "_animated" + (ext or ".pptx"))
        self.anim_page.log("=" * 42)
        self.anim_page.log("来自「PPT 生成」的联动任务")
        self.anim_page.start()


def main():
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
    app.setApplicationName("PPT 辅助工具")
    app.setStyleSheet(STYLE)
    font = QApplication.font()
    font.setFamily("Microsoft YaHei")
    if font.pointSize() > 0:
        font.setPointSize(max(font.pointSize(), 10))
    QApplication.setFont(font)

    win = MainWindow()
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

