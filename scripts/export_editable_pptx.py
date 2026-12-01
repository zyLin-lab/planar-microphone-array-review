"""
Export 100% Object-Level Editable PowerPoint (.pptx) for All 5 Plain-Labeled v12 Figures
(Planar_Array_Review_Figures_Editable_v12_20261201.pptx).

Slide 1: Editing & Export Guide
Slide 2: Figure 1 (fig1_overview.pdf)
Slide 3: Figure 2 (fig2_classification.pdf — 5 branches aligned with Sections II-VI)
Slide 4: Figure 3 (fig3_array_basics.pdf — monotonic PSF colormap, exact F & MSL, distinct Form. I & IV)
Slide 5: Figure 4 (fig4_coherence_example.pdf — calibrated dB re unit source, legend above plot)
Slide 6: Figure 5 (fig5_offset_example.pdf — SINR, BPFO SNR, and dB envelope spectrum including LCMV)
Slide 7: Alternative Colormap Library (Viridis, Jet, YlOrRd)
"""
import io
import os
import re
import sys
import numpy as np
from scipy import signal
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml import parse_xml

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import run_review_illustrations as rb

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIG_DIR = os.path.join(ROOT_DIR, "figures")
DELIV_DIR = os.path.join(ROOT_DIR, "delivery")
os.makedirs(FIG_DIR, exist_ok=True)
os.makedirs(DELIV_DIR, exist_ok=True)

NAVY        = "#00629B"
NAVY_ROOT   = "#1F497D"
STEEL       = "#0F4C5C"
HDR_GRAY    = "#808080"
HDR_BLACK   = "#000000"
INK_DARK    = "#0B2D48"
SLATE_DARK  = "#1E293B"
SLATE_MID   = "#475569"
BORDER_GRAY = "#94A3B8"
FRAME_GRAY  = "#BFD3E4"
BG_LIGHT    = "#F7FAFD"
BG_TINT     = "#FFFFFF"
ACCENT_ERR  = "#A93226"
BG_ERR      = "#FFFFFF"
STRIP_ERR   = "#FFFFFF"


def rgb(hex_str):
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


DASH_MAP = {
    "-":  MSO_LINE_DASH_STYLE.SOLID,
    "--": MSO_LINE_DASH_STYLE.DASH,
    "-.": MSO_LINE_DASH_STYLE.DASH_DOT,
    ":":  MSO_LINE_DASH_STYLE.ROUND_DOT,
}


def apply_line_style(shape, color_hex="#111111", lw_pt=1.0, dash="-", arrow_end=False, arrow_size="med"):
    if color_hex is None:
        shape.line.fill.background()
        return
    shape.line.color.rgb = rgb(color_hex)
    shape.line.width = Pt(lw_pt)
    if dash and dash != "-":
        shape.line.dash_style = DASH_MAP.get(dash, MSO_LINE_DASH_STYLE.SOLID)
    if arrow_end:
        ln = shape.line._get_or_add_ln()
        for old in ln.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd"):
            ln.remove(old)
        ln.append(parse_xml(
            f'<a:tailEnd xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            f'type="triangle" w="{arrow_size}" len="{arrow_size}"/>'
        ))


def set_rich_runs(p, text, font_size=9.0, bold=False, italic=False, color_hex="#111111", font_name="Times New Roman"):
    token_re = re.compile(r"(_\{[^}]+\}|\^\{[^}]+\}|\*[^*]+\*)")
    parts = token_re.split(text)
    for part in parts:
        if not part:
            continue
        r = p.add_run()
        r.font.name = font_name
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = rgb(color_hex)
        if part.startswith("_{") and part.endswith("}"):
            r.text = part[2:-1]
            r.font._element.set("baseline", "-25000")
        elif part.startswith("^{") and part.endswith("}"):
            r.text = part[2:-1]
            r.font._element.set("baseline", "30000")
        elif part.startswith("*") and part.endswith("*"):
            r.text = part[1:-1]
            r.font.italic = True
        else:
            r.text = part


def add_textbox(slide_or_grp, x, y, w, h, text, fs=9.5, bold=False, italic=False,
                color="#111111", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                font_name="Times New Roman", rotation=0, fill=None, border=None, lw_pt=0.6, name=None):
    if fill or border:
        sh = slide_or_grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.shadow.inherit = False
        if fill:
            sh.fill.solid()
            sh.fill.fore_color.rgb = rgb(fill)
        else:
            sh.fill.background()
        apply_line_style(sh, border, lw_pt=lw_pt)
    else:
        sh = slide_or_grp.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        sh.name = name
    if rotation:
        sh.rotation = rotation
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Pt(2)
    tf.margin_right = Pt(2)
    tf.margin_top = Pt(1)
    tf.margin_bottom = Pt(1)
    lines = text.split("\n")
    for li, line in enumerate(lines):
        p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(1)
        set_rich_runs(p, line, font_size=fs, bold=bold, italic=italic, color_hex=color, font_name=font_name)
    return sh


def add_rect(slide_or_grp, x, y, w, h, fill="#FFFFFF", border=SLATE_MID, lw_pt=1.0,
             dash="-", rounded=False, name=None):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide_or_grp.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.shadow.inherit = False
    if rounded and len(sh.adjustments) > 0:
        sh.adjustments[0] = 0.04
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill)
    else:
        sh.fill.background()
    apply_line_style(sh, border, lw_pt=lw_pt, dash=dash)
    if name:
        sh.name = name
    return sh


def add_polyline(slide_or_grp, pts_xy, color="#111111", lw_pt=1.25, dash="-",
                 arrow_end=False, arrow_size="med", name=None):
    if len(pts_xy) < 2:
        return None
    x0, y0 = pts_xy[0]
    fb = slide_or_grp.shapes.build_freeform(Inches(x0), Inches(y0))
    segs = [(Inches(px), Inches(py)) for px, py in pts_xy[1:]]
    fb.add_line_segments(segs, close=False)
    sh = fb.convert_to_shape()
    sh.shadow.inherit = False
    sh.fill.background()
    apply_line_style(sh, color, lw_pt=lw_pt, dash=dash, arrow_end=arrow_end, arrow_size=arrow_size)
    if name:
        sh.name = name
    return sh


def add_card(slide, x, y, w, h, title, body="", fc="#FFFFFF", ec=SLATE_MID, lw_pt=1.0,
             title_color=NAVY, body_color="#1E293B", title_fs=9.5, body_fs=8.0,
             header_strip=False, strip_fc=BG_TINT, name=None):
    add_rect(slide, x, y, w, h, fill=fc, border=ec, lw_pt=lw_pt, rounded=True, name=name or title)
    if body:
        if header_strip:
            hh = min(h * 0.34, 0.52)
            add_rect(slide, x + 0.01, y + 0.01, w - 0.02, hh - 0.01, fill=strip_fc, border=None)
            add_polyline(slide, [(x, y + hh), (x + w, y + hh)], color=ec, lw_pt=0.65)
            add_textbox(slide, x + 0.03, y + 0.01, w - 0.06, hh, title, fs=title_fs, bold=True, color=title_color)
            add_textbox(slide, x + 0.04, y + hh + 0.02, w - 0.08, h - hh - 0.04, body, fs=body_fs, color=body_color)
        else:
            hh = h * 0.38
            add_textbox(slide, x + 0.03, y + 0.03, w - 0.06, hh, title, fs=title_fs, bold=True, color=title_color)
            add_textbox(slide, x + 0.04, y + hh, w - 0.08, h - hh - 0.03, body, fs=body_fs, color=body_color)
    else:
        add_textbox(slide, x + 0.04, y + 0.04, w - 0.08, h - 0.08, title, fs=title_fs, bold=True, color=title_color)


def render_array_to_png_bytes(arr_2d, cmap, vmin, vmax, dpi=260, interp="bilinear"):
    h_px, w_px = arr_2d.shape
    fig = plt.figure(figsize=(2.4, 2.4 * h_px / max(w_px, 1)), dpi=dpi)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.axis("off")
    ax.imshow(arr_2d, origin="lower", vmin=vmin, vmax=vmax, cmap=cmap,
              interpolation=interp, aspect="auto")
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, pad_inches=0)
    plt.close(fig)
    buf.seek(0)
    return buf


def render_colorbar_bytes(cmap, vmin, vmax, dpi=240):
    grad = np.linspace(vmin, vmax, 256)[:, None]
    return render_array_to_png_bytes(grad, cmap, vmin, vmax, dpi=dpi, interp="bilinear")


def add_colorbar(slide, x, y, w, h, cmap, vmin, vmax, ticks, label, fs=8.5):
    buf = render_colorbar_bytes(cmap, vmin, vmax)
    pic = slide.shapes.add_picture(buf, Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = f"Colorbar Fill: {label}"
    add_rect(slide, x, y, w, h, fill=None, border="#111111", lw_pt=0.85, name="Colorbar Frame")
    for tv in ticks:
        frac = (tv - vmin) / (vmax - vmin)
        ty = y + h * (1.0 - frac)
        add_polyline(slide, [(x + w - 0.04, ty), (x + w, ty)], color="#111111", lw_pt=0.75)
        lbl = f"{tv:.1f}" if abs(tv - round(tv)) > 1e-6 else f"{int(round(tv))}"
        add_textbox(slide, x + w + 0.02, ty - 0.11, 0.52, 0.22, lbl, fs=fs, align=PP_ALIGN.LEFT)
    cx = x + w + 0.48
    cy = y + h / 2.0
    add_textbox(slide, cx - h/2, cy - 0.14, h, 0.28, label, fs=fs + 0.5, rotation=270)


class NativePlotBox:
    def __init__(self, slide, x, y, w, h, xlim, ylim):
        self.slide = slide
        self.x, self.y, self.w, self.h = x, y, w, h
        self.xmin, self.xmax = xlim
        self.ymin, self.ymax = ylim

    def map_x(self, vx):
        return self.x + ((vx - self.xmin) / (self.xmax - self.xmin)) * self.w

    def map_y(self, vy):
        frac = (vy - self.ymin) / (self.ymax - self.ymin)
        return self.y + self.h * (1.0 - frac)

    def draw_axes(self, xticks, yticks, xlabel="", ylabel="", title="",
                  show_xticklabels=True, show_yticklabels=True, grid=True,
                  fs_title=9.6, fs_lbl=9.0, fs_tick=8.0, bg_fill="#FFFFFF"):
        if bg_fill:
            add_rect(self.slide, self.x, self.y, self.w, self.h, fill=bg_fill, border=None, name="Plot Background")
        if grid:
            grp_g = self.slide.shapes.add_group_shape()
            grp_g.name = f"Gridlines: {title}"
            for xt in xticks:
                if self.xmin < xt < self.xmax:
                    px = self.map_x(xt)
                    add_polyline(grp_g, [(px, self.y), (px, self.y + self.h)], color="#E0E0E0", lw_pt=0.5)
            for yt in yticks:
                if self.ymin < yt < self.ymax:
                    py = self.map_y(yt)
                    add_polyline(grp_g, [(self.x, py), (self.x + self.w, py)], color="#E0E0E0", lw_pt=0.5)

        add_rect(self.slide, self.x, self.y, self.w, self.h, fill=None, border="#262626", lw_pt=0.9, name=f"Axes Frame: {title}")
        grp_t = self.slide.shapes.add_group_shape()
        grp_t.name = f"Ticks: {title}"
        tlen = 0.055
        for xt in xticks:
            if self.xmin - 1e-9 <= xt <= self.xmax + 1e-9:
                px = self.map_x(xt)
                add_polyline(grp_t, [(px, self.y + self.h - tlen), (px, self.y + self.h)], color="#262626", lw_pt=0.75)
                add_polyline(grp_t, [(px, self.y), (px, self.y + tlen)], color="#262626", lw_pt=0.75)
                if show_xticklabels:
                    add_textbox(self.slide, px - 0.25, self.y + self.h + 0.02, 0.50, 0.20, f"{xt:g}", fs=fs_tick)

        for yt in yticks:
            if self.ymin - 1e-9 <= yt <= self.ymax + 1e-9:
                py = self.map_y(yt)
                add_polyline(grp_t, [(self.x, py), (self.x + tlen, py)], color="#262626", lw_pt=0.75)
                add_polyline(grp_t, [(self.x + self.w - tlen, py), (self.x + self.w, py)], color="#262626", lw_pt=0.75)
                if show_yticklabels:
                    add_textbox(self.slide, self.x - 0.52, py - 0.11, 0.48, 0.22, f"{yt:g}", fs=fs_tick, align=PP_ALIGN.RIGHT)

        if title:
            th = 0.36 if "\n" in title else 0.24
            add_textbox(self.slide, self.x - 0.18, self.y - th - 0.02, self.w + 0.36, th, title, fs=fs_title, bold=False)
        if xlabel:
            add_textbox(self.slide, self.x, self.y + self.h + 0.22, self.w, 0.24, xlabel, fs=fs_lbl)
        if ylabel:
            cx = self.x - 0.62
            cy = self.y + self.h / 2.0
            add_textbox(self.slide, cx - self.h/2, cy - 0.14, self.h, 0.28, ylabel, fs=fs_lbl, rotation=270)

    def plot_curve(self, xv, yv, color="#0072B2", lw_pt=1.4, dash="-",
                   marker=None, markevery=1, ms_in=0.085, mfc="#FFFFFF", label="Series"):
        xv = np.asarray(xv, dtype=float)
        yv = np.asarray(yv, dtype=float)
        yv_c = np.clip(yv, self.ymin, self.ymax)
        pts = [(self.map_x(x), self.map_y(y)) for x, y in zip(xv, yv_c) if self.xmin <= x <= self.xmax]
        add_polyline(self.slide, pts, color=color, lw_pt=lw_pt, dash=dash, name=f"Curve: {label}")
        if marker:
            grp_m = self.slide.shapes.add_group_shape()
            grp_m.name = f"Markers: {label}"
            mk_shape = {
                "o": MSO_SHAPE.OVAL,
                "s": MSO_SHAPE.RECTANGLE,
                "^": MSO_SHAPE.ISOSCELES_TRIANGLE,
                "D": MSO_SHAPE.DIAMOND,
            }.get(marker, MSO_SHAPE.OVAL)
            for idx in range(0, len(xv), markevery):
                if self.xmin <= xv[idx] <= self.xmax and self.ymin <= yv[idx] <= self.ymax:
                    px, py = self.map_x(xv[idx]), self.map_y(yv[idx])
                    sh = grp_m.shapes.add_shape(mk_shape, Inches(px - ms_in/2), Inches(py - ms_in/2), Inches(ms_in), Inches(ms_in))
                    if mfc:
                        sh.fill.solid()
                        sh.fill.fore_color.rgb = rgb(mfc)
                    else:
                        sh.fill.background()
                    apply_line_style(sh, color, lw_pt=1.05)


def add_legend_box(slide, x, y, w, h, items, ncol=1, fs=7.8):
    grp = slide.shapes.add_group_shape()
    grp.name = "Legend"
    add_rect(grp, x, y, w, h, fill="#FFFFFF", border="#262626", lw_pt=0.75)
    nrows = int(np.ceil(len(items) / ncol))
    col_w = (w - 0.10) / ncol
    row_h = (h - 0.08) / max(nrows, 1)
    for idx, (lbl, col, dsh, mk) in enumerate(items):
        c = idx // nrows if ncol > 1 else 0
        r = idx % nrows if ncol > 1 else idx
        ix = x + 0.06 + c * col_w
        iy = y + 0.04 + (r + 0.5) * row_h
        add_polyline(grp, [(ix, iy), (ix + 0.30, iy)], color=col, lw_pt=1.35, dash=dsh)
        if mk:
            mk_shape = {"o": MSO_SHAPE.OVAL, "s": MSO_SHAPE.RECTANGLE, "^": MSO_SHAPE.ISOSCELES_TRIANGLE, "D": MSO_SHAPE.DIAMOND}[mk]
            ms = 0.078
            sh = grp.shapes.add_shape(mk_shape, Inches(ix + 0.15 - ms/2), Inches(iy - ms/2), Inches(ms), Inches(ms))
            sh.fill.solid()
            sh.fill.fore_color.rgb = rgb("#FFFFFF")
            apply_line_style(sh, col, lw_pt=1.0)
        add_textbox(grp, ix + 0.33, iy - row_h*0.52, col_w - 0.35, row_h*1.04, lbl,
                    fs=fs, align=PP_ALIGN.LEFT)


def set_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def build_guide_slide(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(sl, 0.5, 0.45, 12.333, 0.80, fill=NAVY, border=NAVY)
    add_textbox(sl, 0.7, 0.50, 11.9, 0.70,
                "终版配图（v14）全套对象级原生可编辑 PowerPoint（图 1 至 图 5）",
                fs=18, bold=True, color="#FFFFFF", font_name="Microsoft YaHei")

    guide_text = (
        "1. 100% 原生对象级可编辑（与 v14 中英文综述正稿图 1 至图 5 完全同步，结合五席位专家评审优化与经典声学相机云图）：\n"
        "   • 第 2 页（图 1 总体处理流程）与第 3 页（图 2 五部分主题分类）：严格对齐五大成像分支与提取方法（补入 TDBF 与 Cyclic Wiener / CS2-VBI）。\n"
        "   • 第 4 页（图 3 修正 0.60 m 等口径 Pruned URA 阵列 PSF 经典声学相机云图、导向深度偏移与相位误差）、第 5 页（图 4 相干双源成像）、第 6 页（图 5 含 MVDR 曲线的宽带 SINR、包络信噪比与 10 mm 分贝包络谱）：全部坐标轴、数据曲线、标记与图例均为独立原生 PPT 对象。\n\n"
        "2. 二维热力图（图 3a–d、图 3f）快速换色方法：\n"
        "   • 第 7 页预置了 3 套备选期刊色标（Viridis、经典 Jet、暖色 YlOrRd）的无边框底图，复制替换后点击「置于底层」即可。\n\n"
        "3. 修改后导回 LaTeX 论文：按 Ctrl + A 全选当前幻灯片图形 → 右键「另存为图片」→ 选择 PDF (*.pdf) 覆盖 en/figures/ 与 zh/figures/ 下对应同名文件即可。"
    )
    add_card(sl, 0.5, 1.45, 12.333, 5.45, "PowerPoint 编辑与导出说明", guide_text,
             fc="#F8FAFC", ec=STEEL, lw_pt=1.1, title_fs=13, body_fs=10.8,
             header_strip=True, strip_fc="#EBF4FA")
    for shape in sl.shapes:
        if shape.has_text_frame and "100% 原生对象级" in shape.text:
            for p in shape.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT


def build_fig1_slide(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_notes(sl, "Figure 1 (fig1_overview.pdf)")
    X0, Y0, W, H = 0.45, 0.55, 12.43, 6.35
    def sx(u): return X0 + u * W
    def sy(v): return Y0 + (1.0 - v) * H
    def sw(u): return u * W
    def sh(v): return v * H

    stages = [
        (0.006, 0.03, 0.242, 0.93, HDR_GRAY,  "1. ARRAY MEASUREMENT"),
        (0.262, 0.03, 0.468, 0.93, HDR_GRAY,  "2. SOURCE LOCALIZATION AND SIGNAL EXTRACTION"),
        (0.744, 0.03, 0.250, 0.93, HDR_BLACK, "3. DIAGNOSTIC EVALUATION"),
    ]
    hdr_h = 0.064
    for ux, uy, uw, uh, hcol, lbl in stages:
        add_rect(sl, sx(ux), sy(uy + uh), sw(uw), sh(uh), fill="#FFFFFF", border=FRAME_GRAY, lw_pt=1.0, name=lbl)
        add_rect(sl, sx(ux), sy(uy + uh), sw(uw), sh(hdr_h), fill=hcol, border=hcol, lw_pt=1.0)
        add_textbox(sl, sx(ux), sy(uy + uh), sw(uw), sh(hdr_h), lbl, fs=8.8, bold=True, color="#FFFFFF")

    add_card(sl, sx(0.022), sy(0.865), sw(0.210), sh(0.200), "Sound Field",
             "Rotating machinery, gas leaks,\npartial discharge, impacts,\nand background noise",
             fc="#FFFFFF", ec=SLATE_MID, title_color=INK_DARK, title_fs=9.6, body_fs=8.1, header_strip=True)
    add_card(sl, sx(0.022), sy(0.580), sw(0.210), sh(0.215), "Planar Microphone Array",
             "Rectangular, circular, spiral,\nor co-prime layout (*M* mics)\nNear-field *z*_{s} or far-field DOA",
             fc="#FFFFFF", ec=NAVY, title_color=INK_DARK, title_fs=9.6, body_fs=8.1, header_strip=True)
    add_card(sl, sx(0.022), sy(0.280), sw(0.210), sh(0.215), "Calibration & Errors",
             "Position Δr_{m}, phase Δφ_{m},\nclock offset Δ*t*_{s}, reflections,\nand noise covariance R_{n}",
             fc=BG_ERR, ec=ACCENT_ERR, title_color=ACCENT_ERR, title_fs=9.6, body_fs=8.1,
             header_strip=True, strip_fc=STRIP_ERR)

    add_polyline(sl, [(sx(0.127), sy(0.665)), (sx(0.127), sy(0.582))], color=SLATE_DARK, lw_pt=1.2, arrow_end=True)
    add_polyline(sl, [(sx(0.127), sy(0.280)), (sx(0.127), sy(0.363))], color=ACCENT_ERR, lw_pt=1.2, dash="--", arrow_end=True)

    add_card(sl, sx(0.280), sy(0.870), sw(0.432), sh(0.135), "Multichannel STFT Signals   x_{f,ℓ} ∈ ℂ^{M}",
             "Synchronized sampling, windowing, and time blocks\n(preserves inter-channel phase and envelope modulation)",
             fc="#FFFFFF", ec=NAVY, lw_pt=1.15, title_color=INK_DARK, title_fs=9.6, body_fs=8.1, header_strip=True)
    add_polyline(sl, [(sx(0.232), sy(0.472)), (sx(0.252), sy(0.472)), (sx(0.252), sy(0.802)), (sx(0.279), sy(0.802))],
                 color=NAVY, lw_pt=1.2, arrow_end=True)

    add_card(sl, sx(0.280), sy(0.665), sw(0.196), sh(0.175), "Cross-Spectral Matrix",
             "R_{x} = ⟨x_{f,ℓ}x_{f,ℓ}^{H}⟩_{ℓ}\nDiagonal removal or\ndiagonal denoising",
             fc="#FFFFFF", ec=NAVY, title_color=INK_DARK, title_fs=9.2, body_fs=8.0)
    add_card(sl, sx(0.508), sy(0.665), sw(0.204), sh(0.175), "Source Localization",
             "TDBF, SRP, CFDBF, Capon/RAB,\nDAMAS, CLEAN-SC, CS/SBL,\nDL/PINN, Cyclostationary BF",
             fc="#FFFFFF", ec=NAVY, title_color=INK_DARK, title_fs=9.2, body_fs=7.6)
    add_card(sl, sx(0.280), sy(0.405), sw(0.196), sh(0.175), "Time-Block Signals",
             "Complex STFT x_{f,ℓ}\nRetains frame phase for\ninverse STFT waveform",
             fc="#FFFFFF", ec=SLATE_MID, title_color=SLATE_DARK, title_fs=9.2, body_fs=7.9)
    add_card(sl, sx(0.508), sy(0.405), sw(0.204), sh(0.175), "Signal Extraction",
             "DAS, MVDR / RAB, LCMV,\nMWF, AuxIVA / MNMF,\nCyclic Wiener, CS2-VBI",
             fc="#FFFFFF", ec=NAVY, lw_pt=1.15, title_color=INK_DARK, title_fs=9.2, body_fs=7.8)
    add_card(sl, sx(0.280), sy(0.184), sw(0.432), sh(0.132),
             "Filter Output:   *y*_{t,f,ℓ} = *H*_{tt}*d*_{t,f,ℓ} + Σ_{q≠t} *H*_{tq}*d*_{q,f,ℓ} + w_{t}^{H}n_{f,ℓ}",
             "Target gain (*H*_{tt}), interference leakage (*H*_{tq}), and filtered sensor noise\nlink steering offset Δz_{t} to extracted waveform and envelope metrics",
             fc=BG_TINT, ec=NAVY, lw_pt=1.05, title_color=INK_DARK, title_fs=9.0, body_fs=7.8)

    add_polyline(sl, [(sx(0.378), sy(0.735)), (sx(0.378), sy(0.667))], color=NAVY, lw_pt=1.15, arrow_end=True)
    add_polyline(sl, [(sx(0.476), sy(0.578)), (sx(0.507), sy(0.578))], color=NAVY, lw_pt=1.15, arrow_end=True)
    add_polyline(sl, [(sx(0.280), sy(0.775)), (sx(0.270), sy(0.775)), (sx(0.270), sy(0.318)), (sx(0.279), sy(0.318))],
                 color=SLATE_DARK, lw_pt=1.15, arrow_end=True)
    add_polyline(sl, [(sx(0.476), sy(0.318)), (sx(0.507), sy(0.318))], color=SLATE_DARK, lw_pt=1.15, arrow_end=True)
    add_polyline(sl, [(sx(0.418), sy(0.490)), (sx(0.545), sy(0.407))], color=SLATE_MID, lw_pt=1.1, dash="--", arrow_end=True)
    add_textbox(sl, sx(0.425), sy(0.450), sw(0.038), sh(0.040), "R_{x}", fs=8.6, bold=True, color=SLATE_DARK, fill="#FFFFFF", border=FRAME_GRAY)
    add_polyline(sl, [(sx(0.610), sy(0.490)), (sx(0.610), sy(0.407))], color=NAVY, lw_pt=1.15, arrow_end=True)
    add_textbox(sl, sx(0.615), sy(0.472), sw(0.050), sh(0.045), "z_{t}", fs=8.8, bold=True, color=INK_DARK, align=PP_ALIGN.LEFT)
    add_polyline(sl, [(sx(0.610), sy(0.230)), (sx(0.610), sy(0.186))], color=NAVY, lw_pt=1.15, arrow_end=True)

    layers = [
        (0.764, 0.867, "1. Source Position",  "Position or DOA error,\nsource recall, SPL error"),
        (0.764, 0.673, "2. Waveform Quality", "Output SINR, target gain\n*H*_{tt}, spectral error"),
        (0.764, 0.479, "3. Fault Features",   "Envelope spectrum, cyclic\ncoherence, ultrasonic band"),
        (0.764, 0.285, "4. Fault Detection",  "AUC / pAUC and detection\nrate at fixed low FPR"),
    ]
    for ux, uy_top, t, b in layers:
        add_card(sl, sx(ux), sy(uy_top), sw(0.210), sh(0.145), t, b,
                 fc="#FFFFFF", ec=STEEL, title_color=STEEL, title_fs=9.2, body_fs=7.9)
    add_polyline(sl, [(sx(0.712), sy(0.578)), (sx(0.736), sy(0.578)), (sx(0.736), sy(0.795)), (sx(0.763), sy(0.795))],
                 color=STEEL, lw_pt=1.15, arrow_end=True)
    add_polyline(sl, [(sx(0.712), sy(0.318)), (sx(0.750), sy(0.318)), (sx(0.750), sy(0.600)), (sx(0.763), sy(0.600))],
                 color=NAVY, lw_pt=1.15, arrow_end=True)
    add_polyline(sl, [(sx(0.712), sy(0.118)), (sx(0.750), sy(0.118)), (sx(0.750), sy(0.318))],
                 color=NAVY, lw_pt=1.15, arrow_end=False)
    for y_top in (0.722, 0.528, 0.334):
        add_polyline(sl, [(sx(0.869), sy(y_top)), (sx(0.869), sy(y_top - 0.046))], color=STEEL, lw_pt=1.15, arrow_end=True)
    add_textbox(sl, sx(0.760), sy(0.115), sw(0.220), sh(0.075),
                "*Evaluated Across Separate*\n*Recordings and Loads*", fs=8.2, color=SLATE_MID)


def build_fig2_classification_slide(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_notes(sl, "Figure 2 (fig2_classification.pdf)")
    X0, Y0, W, H = 0.45, 0.42, 12.43, 6.65
    def sx(u): return X0 + u * W
    def sy(v): return Y0 + (1.0 - v) * H
    def sw(u): return u * W
    def sh(v): return v * H

    add_card(sl, sx(0.008), sy(0.610), sw(0.152), sh(0.220),
             "Planar Array\nFault Diagnosis", "Sections II–VI",
             fc=NAVY_ROOT, ec=INK_DARK, lw_pt=1.2, title_color="#FFFFFF", body_color="#DCEBF7",
             title_fs=10.0, body_fs=8.4)
    groups = [
        (0.818, 0.162, NAVY_ROOT, "#FFFFFF", "1. Array Geometry\n& Calibration (Sec. II)", [
            ("Regular & Circular", "URA, cross array, UCA, concentric rings"),
            ("Spiral & Sparse",    "Underbrink spiral, Vogel spiral, nested, co-prime"),
            ("Array Calibration",  "Amplitude/phase calibration, position & pose errors"),
        ]),
        (0.530, 0.262, "#1D6FA5", "#FFFFFF", "2. Source Localization\n& Acoustic Imaging\n(Secs. III & IV-D)", [
            ("Direct & Subspace",       "TDBF, SRP-PHAT, CFDBF, Capon/RAB, MUSIC, ESPRIT, OB/FB"),
            ("Deconvolution & NAH",     "DAMAS/NNLS, DAMAS-C, CLEAN-SC/HR, short-range NAH & ESM"),
            ("Compressive & Grid-Free", "ℓ_{1}-SVD, CMF, SBL, dynamic-grid NOMP, far-field URA ANM"),
            ("Deep Learning & PINN",    "Supervised CNN/Transformer, unfolded FISTA-Net, physics-informed NN"),
            ("Cyclostationary",         "CCSM / CSC beamforming, cyclostationary deconvolution (Sec. IV-D)"),
        ]),
        (0.346, 0.160, "#007F70", "#FFFFFF", "3. Signal Extraction\n& Separation (Sec. IV)", [
            ("Spatial Filtering", "DAS, MPDR / MVDR, loaded RAB, LCMV, Wiener filter"),
            ("Blind Separation",  "AuxIVA, MNMF, ILRMA, neural mask beamforming"),
            ("Cyclic Extraction", "Frequency-shift cyclic Wiener, cyclostationary VBI"),
        ]),
        (0.162, 0.160, "#2C5282", "#FFFFFF", "4. Fault Diagnosis\nApplications (Sec. V)", [
            ("Rotating Machinery",      "Bearings, gearboxes, motors, fans, rotating blades"),
            ("Gas & Fluid Leaks",       "Pneumatic brakes, gas pipelines, valves, cavitation"),
            ("Electrical & Structural", "Partial discharge, corona, transformers, railway monitoring"),
        ]),
        (0.020, 0.118, "#334E68", "#FFFFFF", "5. Evaluation &\nBenchmarks (Sec. VI)", [
            ("Four-Stage Metrics", "Position error/OSPA, *H*_{tt} & SINR, envelope/CSC, AUC/pAUC"),
            ("Open Datasets",      "Acoular, aeroacoustic cases, MIRACLE, LOCATA, MIMII/DUE"),
        ]),
    ]
    x_t1 = 0.180
    y_cs = [y0 + h/2 for y0, h, *_ in groups]
    add_polyline(sl, [(sx(0.160), sy(0.500)), (sx(x_t1), sy(0.500))], color=NAVY, lw_pt=1.3)
    add_polyline(sl, [(sx(x_t1), sy(max(y_cs))), (sx(x_t1), sy(min(y_cs)))], color=NAVY, lw_pt=1.3)
    for y0, h, ec, fc, p_title, items in groups:
        yc = y0 + h/2
        add_polyline(sl, [(sx(x_t1), sy(yc)), (sx(0.201), sy(yc))], color=ec, lw_pt=1.2, arrow_end=True)
        add_card(sl, sx(0.202), sy(y0 + h), sw(0.160), sh(h), p_title, fc=fc, ec=ec, lw_pt=1.1,
                 title_color=INK_DARK, title_fs=8.8)
        add_rect(sl, sx(0.202), sy(y0 + h), sw(0.008), sh(h), fill=ec, border=None)
        n = len(items)
        ih = (h - 0.010*(n - 1)) / n
        leaf_ys = []
        for idx, (k, desc) in enumerate(items):
            iy = y0 + h - (idx + 1)*ih - idx*0.010
            iyc = iy + ih/2
            leaf_ys.append(iyc)
            add_rect(sl, sx(0.394), sy(iy + ih), sw(0.596), sh(ih), fill="#FFFFFF", border=BORDER_GRAY, lw_pt=0.85)
            add_rect(sl, sx(0.394), sy(iy + ih), sw(0.166), sh(ih), fill=BG_LIGHT, border=None)
            add_polyline(sl, [(sx(0.560), sy(iy + ih)), (sx(0.560), sy(iy))], color="#DCE6F0", lw_pt=0.75)
            add_textbox(sl, sx(0.400), sy(iy + ih), sw(0.158), sh(ih), k, fs=8.2, bold=True, color=INK_DARK, align=PP_ALIGN.LEFT)
            add_textbox(sl, sx(0.568), sy(iy + ih), sw(0.418), sh(ih), desc, fs=8.0, color=SLATE_DARK, align=PP_ALIGN.LEFT)
        x_t2 = 0.377
        add_polyline(sl, [(sx(0.362), sy(yc)), (sx(x_t2), sy(yc))], color=SLATE_MID, lw_pt=1.05)
        add_polyline(sl, [(sx(x_t2), sy(max(leaf_ys))), (sx(x_t2), sy(min(leaf_ys)))], color=SLATE_MID, lw_pt=1.05)
        for iyc in leaf_ys:
            add_polyline(sl, [(sx(x_t2), sy(iyc)), (sx(0.393), sy(iyc))], color=SLATE_MID, lw_pt=1.0, arrow_end=True, arrow_size="sm")


def build_fig3_array_basics_slide(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_notes(sl, "Figure 3 (fig3_array_basics.pdf)")
    D, z0 = 0.60, 1.0
    geoms = {
        "Pruned URA": rb.make_ura_32(D),
        "Uniform Circular (UCA)": rb.make_uca_32(D),
        "Underbrink Spiral": rb.make_underbrink_32(D),
        "Vogel Spiral": rb.make_vogel_32(D),
    }
    nx = 241
    gx = np.linspace(-0.5, 0.5, nx)
    XX, YY = np.meshgrid(gx, gx)
    grid = np.column_stack([XX.ravel(), YY.ravel(), np.full(XX.size, z0)])
    src = np.array([[0.0, 0.0, z0]])
    psf_maps, unicity, bw_4k, msl_4k = {}, {}, {}, {}
    for name, mic in geoms.items():
        unicity[name] = rb.coarray_unicity(mic, tol=1e-5)
        g_src, _ = rb.steering_matrix(mic, src, 4000.0, formulation=3)
        C_src = g_src @ g_src.conj().T
        _, W = rb.steering_matrix(mic, grid, 4000.0, formulation=3)
        B = np.real(np.einsum("mj,mn,nj->j", W.conj(), C_src, W))
        B_db = 10.0 * np.log10(np.maximum(B, 1e-12) / np.max(B)).reshape(nx, nx)
        psf_maps[name] = B_db
        bw_m, msl_db = rb.compute_bw_and_true_msl(B_db, gx)
        bw_4k[name] = bw_m
        msl_4k[name] = msl_db

    names = list(geoms.keys())
    tags = ["(a)", "(b)", "(c)", "(d)"]
    pw, ph = 2.22, 2.22
    top_y = 0.65
    xs_top = [0.95 + i * 2.58 for i in range(4)]
    for i, name in enumerate(names):
        px = xs_top[i]
        buf = render_array_to_png_bytes(np.clip(psf_maps[name], -20.0, 0.0), rb.ACOUSTIC_CMAP, -20, 0, interp="bicubic")
        sl.shapes.add_picture(buf, Inches(px), Inches(top_y), Inches(pw), Inches(ph))
        pb = NativePlotBox(sl, px, top_y, pw, ph, (-0.5, 0.5), (-0.5, 0.5))
        pb.draw_axes([-0.4, 0.0, 0.4], [-0.4, 0.0, 0.4],
                     xlabel="*x* (m)", ylabel="*y* (m)" if i == 0 else "",
                     title=f"{tags[i]} {name}\n*F*={unicity[name]:.2f}, BW={bw_4k[name]:.2f} m, MSL={msl_4k[name]:.1f} dB",
                     show_yticklabels=(i == 0), grid=False, bg_fill=None, fs_title=7.4)
        iw, ih = 0.75, 0.75
        ix, iy = px + pw - iw - 0.06, top_y + 0.06
        grp_ins = sl.shapes.add_group_shape()
        add_rect(grp_ins, ix, iy, iw, ih, fill="#FFFFFF", border="#262626", lw_pt=0.7)
        cx, cy = ix + iw/2, iy + ih/2
        for mx, my, _ in geoms[name]:
            dx_in = (mx / 0.35) * (iw / 2.0)
            dy_in = -(my / 0.35) * (ih / 2.0)
            dot = grp_ins.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx + dx_in - 0.02), Inches(cy + dy_in - 0.02), Inches(0.04), Inches(0.04))
            dot.fill.solid(); dot.fill.fore_color.rgb = rgb("#000000"); apply_line_style(dot, None)
    add_colorbar(sl, 11.42, top_y + 0.05, 0.22, ph - 0.10, rb.ACOUSTIC_CMAP, -20, 0, [-20, -15, -10, -5, 0], "PSF Level (dB)")

    mic_v = geoms["Vogel Spiral"]
    depths = np.linspace(0.45, 1.60, 24)
    lvl_err = {f: [] for f in [1, 2, 3, 4]}
    loc_bias_mm = {f: [] for f in [1, 2, 3, 4]}
    for z_true in depths:
        sp = np.array([[0.0, 0.0, z_true]])
        g_t, _ = rb.steering_matrix(mic_v, sp, 3000.0, formulation=3)
        C_t = g_t @ g_t.conj().T
        z_scan = np.linspace(max(0.25, z_true - 0.15), z_true + 0.15, 601)
        g_scan = np.column_stack([np.zeros_like(z_scan), np.zeros_like(z_scan), z_scan])
        for f_id in [1, 2, 3, 4]:
            _, W_f = rb.steering_matrix(mic_v, sp, 3000.0, formulation=f_id)
            lvl_err[f_id].append(10.0 * np.log10(max(float(np.real(W_f.conj().T @ C_t @ W_f)[0, 0]), 1e-12)))
            _, W_sc = rb.steering_matrix(mic_v, g_scan, 3000.0, formulation=f_id)
            b_sc = np.real(np.einsum("mj,mn,nj->j", W_sc.conj(), C_t, W_sc))
            ipk = int(np.argmax(b_sc))
            loc_bias_mm[f_id].append((z_scan[ipk] - z_true) * 1e3)

    pbe = NativePlotBox(sl, 0.95, 3.85, 4.95, 2.85, (0.45, 1.60), (-158.0, 14.0))
    pbe.draw_axes([0.5, 0.75, 1.0, 1.25, 1.5], [-150, -100, -50, 0],
                  xlabel="Source Distance *z*_{s} (m)", ylabel="Depth Peak Shift *z* − *z*_{s} (mm)",
                  title="(e) Depth Shift of Steering Formulations I–IV (*f* = 3 kHz)", grid=False)
    cols_s = [rb.CHARCOAL, rb.VERM_ACC, rb.NAVY, rb.TEAL_ACC]
    lss_s = ["-", "-.", ":", "--"]
    mks_s = [None, None, None, "o"]
    idx_06 = int(np.argmin(np.abs(depths - 0.60)))
    leg_e = []
    for i, f_id in enumerate([1, 2, 3, 4]):
        lbl = f"Form. {['I','II','III','IV'][i]} ({lvl_err[f_id][idx_06]:+.2f} dB at *z*_{{s}}=0.6 m)"
        pbe.plot_curve(depths, loc_bias_mm[f_id], color=cols_s[i], lw_pt=1.8 if i==0 else 1.4, dash=lss_s[i],
                       marker=mks_s[i], markevery=4, label=lbl)
        leg_e.append((lbl, cols_s[i], lss_s[i], mks_s[i]))
    add_legend_box(sl, 3.12, 4.10, 2.75, 1.06, leg_e, fs=7.0)

    f_hm = np.linspace(0.5, 8.0, 120)
    dr_hm = np.linspace(0.5, 12.0, 120)
    FF, DR = np.meshgrid(f_hm, dr_hm)
    PHI = 360.0 * (FF * 1e3) * (DR * 1e-3) / rb.C0
    buf_f = render_array_to_png_bytes(np.minimum(PHI, 120.0), rb.IEEE_BLUE_CMAP, 0, 100)
    sl.shapes.add_picture(buf_f, Inches(6.95), Inches(3.85), Inches(4.45), Inches(2.85))
    pbf = NativePlotBox(sl, 6.95, 3.85, 4.45, 2.85, (0.5, 8.0), (0.5, 12.0))
    pbf.draw_axes([2, 4, 6, 8], [2, 4, 6, 8, 10, 12],
                  xlabel="Frequency *f* (kHz)", ylabel="Path or Clock Error Δ*r* (mm)",
                  title="(f) Audible-Band Phase Error (Δφ = 360°*f*Δ*r*/*c*)", grid=False, bg_fill=None)
    for deg, ccol in [(15, "#FFFFFF"), (30, "#000000"), (60, "#000000"), (90, "#FFFFFF")]:
        f_curve = np.linspace(max(0.5, deg * rb.C0 / (360.0 * 12.0)), 8.0, 80)
        dr_curve = (deg * rb.C0) / (360.0 * f_curve)
        mask_c = (dr_curve >= 0.5) & (dr_curve <= 12.0)
        pbf.plot_curve(f_curve[mask_c], dr_curve[mask_c], color=ccol, lw_pt=1.15, dash="-")
    dr_1samp = (rb.C0 / 48000.0) * 1e3
    pbf.plot_curve([0.5, 8.0], [dr_1samp, dr_1samp], color="#000000", lw_pt=1.35, dash="--")
    add_textbox(sl, pbf.map_x(0.75), pbf.map_y(2.15), 2.15, 0.24,
                f"1-sample @ 48 kHz ({dr_1samp:.2f} mm)", fs=7.3, bold=True, color="#000000", fill="#FFFFFF", border="#262626")
    add_colorbar(sl, 11.55, 3.85, 0.22, 2.85, rb.IEEE_BLUE_CMAP, 0, 100, [0, 20, 40, 60, 80, 100], "|Δφ| (deg)")
    return psf_maps, PHI


def build_fig4_coherence_slide(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_notes(sl, "Figure 4 (fig4_coherence_example.pdf)")
    mic = rb.make_vogel_32(D=0.60)
    z0, freq = 1.0, 3000.0
    M = len(mic)
    x_line = np.linspace(-0.45, 0.45, 91)
    grid_1d = np.column_stack([x_line, np.zeros_like(x_line), np.full_like(x_line, z0)])
    src_2 = np.array([[-0.12, 0.0, z0], [0.12, 0.0, z0]])
    G_s, _ = rb.steering_matrix(mic, src_2, freq, formulation=3)
    G_1d, W_1d = rb.steering_matrix(mic, grid_1d, freq, formulation=3)
    noise_cov = 1e-2 * np.eye(M)
    C_inc = G_s @ np.diag([1.0, 1.0]) @ G_s.conj().T + noise_cov
    C_coh = G_s @ np.array([[1.0, 1.0], [1.0, 1.0]]) @ G_s.conj().T + noise_cov
    mvdr_inc = rb.mvdr_map(C_inc, G_1d, diag_load=5e-3)
    mvdr_coh = rb.mvdr_map(C_coh, G_1d, diag_load=5e-3)
    damas_coh = rb.damas_map(C_coh, G_1d, W_1d, n_iter=300)
    evals_c, evecs_c = np.linalg.eigh(C_coh)
    p_coh = np.sqrt(evals_c[-1]) * evecs_c[:, -1]
    L_c = float(np.linalg.norm(G_1d, 2) ** 2) * 1.05
    lam_c = 0.08 * np.max(np.abs(G_1d.conj().T @ p_coh))
    s_hat = np.zeros(len(x_line), dtype=complex); y_hat = s_hat.copy(); t_f = 1.0
    for _ in range(400):
        grad = G_1d.conj().T @ (G_1d @ y_hat - p_coh)
        z_tmp = y_hat - grad / L_c
        mag = np.abs(z_tmp)
        s_next = np.where(mag > lam_c / L_c, z_tmp * (1.0 - (lam_c / L_c) / np.maximum(mag, 1e-12)), 0.0)
        t_next = 0.5 * (1.0 + np.sqrt(1.0 + 4.0 * t_f * t_f))
        y_hat = s_next + ((t_f - 1.0) / t_next) * (s_next - s_hat)
        s_hat, t_f = s_next, t_next
    l1_raw = np.abs(s_hat) ** 2
    def to_db_unit(v):
        return 10.0 * np.log10(np.maximum(v, 1e-12))

    pb = NativePlotBox(sl, 3.10, 1.55, 7.15, 5.05, (-0.42, 0.42), (-34.0, 3.0))
    pb.draw_axes([-0.4, -0.2, 0.0, 0.2, 0.4], [-30, -25, -20, -15, -10, -5, 0],
                 xlabel="Scan Position *x* (m)", ylabel="Level re Unit Source (dB)",
                 title="One-Dimensional Source Maps Referenced to Unit Source Power (*x* = ±0.12 m, *f* = 3 kHz)",
                 fs_title=10.5, grid=False)
    pb.plot_curve([-0.12, -0.12], [-34, 3], color=rb.GRAY_REF, lw_pt=0.95, dash=":")
    pb.plot_curve([ 0.12,  0.12], [-34, 3], color=rb.GRAY_REF, lw_pt=0.95, dash=":")
    pb.plot_curve(x_line, np.maximum(to_db_unit(mvdr_inc), -34.0),  color=rb.NAVY, lw_pt=1.50, dash="--")
    pb.plot_curve(x_line, np.maximum(to_db_unit(mvdr_coh), -34.0),  color=rb.CHARCOAL, lw_pt=1.60, dash="-")
    pb.plot_curve(x_line, np.maximum(to_db_unit(damas_coh), -34.0), color=rb.VERM_ACC, lw_pt=1.50, dash="-.")
    pb.plot_curve(x_line, np.maximum(to_db_unit(l1_raw), -34.0),    color=rb.TEAL_ACC, lw_pt=1.55, dash="-")
    add_legend_box(sl, 4.05, 0.48, 5.25, 0.68, [
        ("MVDR (ρ = 0, incoh.)",       rb.NAVY, "--", None),
        ("MVDR (ρ = 1, coh.)",         rb.CHARCOAL, "-",  None),
        ("DAMAS (ρ = 1, coh.)",        rb.VERM_ACC, "-.", None),
        ("Complex ℓ_{1} (ρ = 1, raw)", rb.TEAL_ACC, "-",  None),
    ], ncol=2, fs=8.0)


def build_fig5_offset_slide(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_notes(sl, "Figure 5 (fig5_offset_example.pdf)")
    droot = rb.resolve_data_root()
    fs, N, bpfo, z0, mic, ref_idx, d_target, x_t_time, x_i_time, x_n_time, _ = rb.prepare_cwru_mimii_array_mixture(droot)
    M = len(mic)
    x_mix = x_t_time + x_i_time + x_n_time
    nperseg, noverlap = 256, 192
    f_stft, _, Z_t = signal.stft(x_t_time, fs=fs, nperseg=nperseg, noverlap=noverlap, axis=1)
    _, _, Z_i = signal.stft(x_i_time, fs=fs, nperseg=nperseg, noverlap=noverlap, axis=1)
    _, _, Z_n = signal.stft(x_n_time, fs=fs, nperseg=nperseg, noverlap=noverlap, axis=1)
    Z_mix = Z_t + Z_i + Z_n
    F_bins, L_frames = Z_mix.shape[1], Z_mix.shape[2]
    R_mix = np.einsum("mfl,nfl->fmn", Z_mix, Z_mix.conj()) / L_frames
    clean_env_snr, env_f, _ = rb.envelope_fault_snr(d_target, fs, bpfo)
    raw_env_snr, _, env_psd_raw = rb.envelope_fault_snr(x_mix[ref_idx], fs, bpfo)
    dx_mm_list = np.array([0, 5, 10, 15, 20, 30, 40, 50, 60], dtype=float)
    names_f = ["DAS", "MVDR (δ_{0} = 10^{−4})", "RAB (δ_{0} = 0.06)", "LCMV (δ_{0} = 0.06)"]
    res_sinr = {k: [] for k in names_f}; res_esnr = {k: [] for k in names_f}; saved_env_10mm = {}

    for dx_mm in dx_mm_list:
        z_est = np.array([dx_mm * 1e-3, 0.0, z0])
        r_est = np.linalg.norm(z_est[None, :] - mic, axis=1)
        zi_est = np.array([0.35 + dx_mm * 1e-3, 0.0, z0])
        ri_est = np.linalg.norm(zi_est[None, :] - mic, axis=1)
        W_dict = {k: np.zeros((M, F_bins), dtype=complex) for k in names_f}
        for fi, ff in enumerate(f_stft):
            kf = 2.0 * np.pi * ff / rb.C0
            g_est = (r_est[ref_idx] / r_est) * np.exp(-1j * kf * (r_est - r_est[ref_idx]))
            gi_est = (ri_est[ref_idx] / ri_est) * np.exp(-1j * kf * (ri_est - ri_est[ref_idx]))
            W_dict["DAS"][:, fi] = g_est / np.real(np.vdot(g_est, g_est))
            Rm = R_mix[fi]; tr = np.real(np.trace(Rm)) / M + 1e-12
            w_u = np.linalg.solve(Rm + 1e-4 * tr * np.eye(M), g_est)
            W_dict["MVDR (δ_{0} = 10^{−4})"][:, fi] = w_u / np.vdot(g_est, w_u)
            R_r = Rm + 0.06 * tr * np.eye(M)
            w_r = np.linalg.solve(R_r, g_est)
            W_dict["RAB (δ_{0} = 0.06)"][:, fi] = w_r / np.vdot(g_est, w_r)
            C_mat = np.column_stack([g_est, gi_est]); RinvC = np.linalg.solve(R_r, C_mat)
            W_dict["LCMV (δ_{0} = 0.06)"][:, fi] = RinvC @ np.linalg.solve(C_mat.conj().T @ RinvC + 1e-6 * np.eye(2), np.array([1.0, 0.0]))
        for name, Wf in W_dict.items():
            Yt = np.einsum("mf,mfl->fl", Wf.conj(), Z_t)
            Yin = np.einsum("mf,mfl->fl", Wf.conj(), Z_i + Z_n)
            _, yt_sig = signal.istft(Yt, fs=fs, nperseg=nperseg, noverlap=noverlap)
            _, yin_sig = signal.istft(Yin, fs=fs, nperseg=nperseg, noverlap=noverlap)
            _, ymix_sig = signal.istft(Yt + Yin, fs=fs, nperseg=nperseg, noverlap=noverlap)
            yt_sig, yin_sig, ymix_sig = yt_sig[:N], yin_sig[:N], ymix_sig[:N]
            res_sinr[name].append(float(10.0 * np.log10(np.sum(yt_sig**2) / max(np.sum(yin_sig**2), 1e-15))))
            esnr_db, ef, epsd = rb.envelope_fault_snr(ymix_sig, fs, bpfo)
            res_esnr[name].append(float(esnr_db))
            if abs(dx_mm - 10.0) < 0.1:
                saved_env_10mm[name] = (ef, epsd)

    cols = {"DAS": rb.NAVY, "MVDR (δ_{0} = 10^{−4})": rb.VERM_ACC, "RAB (δ_{0} = 0.06)": rb.TEAL_ACC, "LCMV (δ_{0} = 0.06)": rb.INDG_ACC}
    lss  = {"DAS": "--",    "MVDR (δ_{0} = 10^{−4})": "-",         "RAB (δ_{0} = 0.06)": "-",         "LCMV (δ_{0} = 0.06)": "-."}
    mks  = {"DAS": "o",     "MVDR (δ_{0} = 10^{−4})": "s",         "RAB (δ_{0} = 0.06)": "^",         "LCMV (δ_{0} = 0.06)": "D"}

    add_legend_box(sl, 1.35, 0.45, 8.60, 0.46,
                   [(k, cols[k], lss[k], mks[k]) for k in names_f] + [("Single Mic (c)", rb.GRAY_BG, "-", None)], ncol=5, fs=7.5)

    py, pw, ph = 1.45, 3.25, 4.35
    pba = NativePlotBox(sl, 0.88, py, pw, ph, (0.0, 60.0), (-13.0, 27.5))
    pba.draw_axes([0, 10, 20, 30, 40, 50, 60], [-10, 0, 10, 20],
                  xlabel="Lateral Offset Δ*x* (mm)", ylabel="Full-Band SINR (dB)",
                  title="(a) Full-Band Output SINR (0–6 kHz)", grid=True)
    pba.plot_curve([0, 60], [-10, -10], color=rb.GRAY_REF, lw_pt=1.0, dash=":")
    add_textbox(sl, pba.map_x(29.0), pba.map_y(-8.5), 1.75, 0.22, "Single Mic (−10 dB)", fs=7.0, color=rb.AXIS_DARK)
    for k in names_f:
        pba.plot_curve(dx_mm_list, res_sinr[k], color=cols[k], lw_pt=1.4, dash=lss[k], marker=mks[k], label=k)

    pbb = NativePlotBox(sl, 5.18, py, pw, ph, (0.0, 60.0), (4.5, 48.5))
    pbb.draw_axes([0, 10, 20, 30, 40, 50, 60], [10, 20, 30, 40],
                  xlabel="Lateral Offset Δ*x* (mm)", ylabel="BPFO Envelope SNR (dB)",
                  title="(b) Bearing Envelope Harmonic SNR", grid=True)
    pbb.plot_curve([0, 60], [clean_env_snr]*2, color=rb.BLACK, lw_pt=1.0, dash=":")
    pbb.plot_curve([0, 60], [raw_env_snr]*2,   color=rb.GRAY_REF, lw_pt=1.0, dash="--")
    for k in names_f:
        pbb.plot_curve(dx_mm_list, res_esnr[k], color=cols[k], lw_pt=1.4, dash=lss[k], marker=mks[k], label=k)
    add_legend_box(sl, 6.10, py + ph - 1.75, 2.25, 0.56, [
        (f"Clean Source ({clean_env_snr:.1f} dB)", rb.BLACK, ":", None),
        (f"Single Mic ({raw_env_snr:.1f} dB)",     rb.GRAY_REF, "--", None),
    ], fs=7.0)

    pbc = NativePlotBox(sl, 9.48, py, pw, ph, (10.0, 360.0), (-36.0, 5.5))
    pbc.draw_axes([100, 200, 300], [-30, -20, -10, 0],
                  xlabel="Frequency (Hz)", ylabel="Normalized Envelope PSD (dB)",
                  title="(c) Envelope Spectrum (Δ*x* = 10 mm)", grid=True)
    m_f = (env_f >= 10.0) & (env_f <= 360.0)
    f_sub = env_f[m_f]
    def norm_db(p):
        ps = p[m_f]
        return np.maximum(10.0 * np.log10(np.maximum(ps / max(np.max(ps), 1e-20), 1e-6)), -36.0)
    pbc.plot_curve(f_sub, norm_db(env_psd_raw), color=rb.GRAY_BG, lw_pt=0.90, dash="-")
    pbc.plot_curve(f_sub, norm_db(saved_env_10mm["MVDR (δ_{0} = 10^{−4})"][1]), color=rb.VERM_ACC, lw_pt=0.95, dash="-")
    pbc.plot_curve(f_sub, norm_db(saved_env_10mm["DAS"][1]), color=rb.NAVY, lw_pt=1.05, dash="--")
    pbc.plot_curve(f_sub, norm_db(saved_env_10mm["RAB (δ_{0} = 0.06)"][1]), color=rb.TEAL_ACC, lw_pt=1.20, dash="-")
    pbc.plot_curve(f_sub, norm_db(saved_env_10mm["LCMV (δ_{0} = 0.06)"][1]), color=rb.INDG_ACC, lw_pt=1.15, dash="-.")
    for h, _ in [(1, "BPFO"), (2, "2×"), (3, "3×")]:
        pbc.plot_curve([h*bpfo, h*bpfo], [-36.0, 0.8], color=rb.CRIM_ACC, lw_pt=0.85, dash=":")


def build_colormap_swap_slide(prs, psf_maps, phi_2d):
    sl1 = prs.slides.add_slide(prs.slide_layouts[6])
    add_textbox(sl1, 0.5, 0.25, 12.3, 0.40,
                "备选热力图色标替换库（图 3 PSF 与 相位误差底图，复制替换后置于底层即可）",
                fs=12.5, bold=True, color=NAVY, font_name="Microsoft YaHei")
    alt_cmaps = [
        ("MATLAB Viridis 风", "viridis"),
        ("经典声学相机 Jet 风", "jet"),
        ("暖色期刊 YlOrRd 风", "YlOrRd"),
    ]
    for row_i, (cname, cm) in enumerate(alt_cmaps):
        ry = 0.85 + row_i * 2.12
        add_textbox(sl1, 0.45, ry + 0.65, 1.95, 0.50, cname, fs=10.0, bold=True, color=NAVY, font_name="Microsoft YaHei")
        for ci, (_, arr) in enumerate(psf_maps.items()):
            buf = render_array_to_png_bytes(arr, cm, -20, 0)
            sl1.shapes.add_picture(buf, Inches(2.50 + ci * 1.85), Inches(ry), Inches(1.70), Inches(1.70))
        sl1.shapes.add_picture(render_colorbar_bytes(cm, -20, 0), Inches(9.95), Inches(ry), Inches(0.18), Inches(1.70))
        sl1.shapes.add_picture(render_array_to_png_bytes(np.minimum(phi_2d, 120.0), cm, 0, 100), Inches(10.55), Inches(ry), Inches(2.05), Inches(1.70))
        sl1.shapes.add_picture(render_colorbar_bytes(cm, 0, 100), Inches(12.68), Inches(ry), Inches(0.18), Inches(1.70))


def main():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.500)
    build_guide_slide(prs)
    build_fig1_slide(prs)
    build_fig2_classification_slide(prs)
    psf_maps, phi_2d = build_fig3_array_basics_slide(prs)
    build_fig4_coherence_slide(prs)
    build_fig5_offset_slide(prs)
    build_colormap_swap_slide(prs, psf_maps, phi_2d)

    out1 = os.path.join(DELIV_DIR, "Planar_Array_Review_Figures_Editable_v14_20261201.pptx")
    out2 = os.path.join(FIG_DIR, "Planar_Array_Review_Figures_Editable.pptx")
    prs.save(out1)
    prs.save(out2)
    print(f"Saved 100% object-editable v14 PPTX -> {out1} ({os.path.getsize(out1)/1024:.1f} KB)")


if __name__ == "__main__":
    main()
