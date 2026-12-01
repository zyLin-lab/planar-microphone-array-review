"""
Generate Plain, Clear Conceptual Figures for v12 (Figure-Harmonized IEEE Access Edition):
- Fig. 1 (fig1_overview.pdf): Overview of planar microphone array localization and signal extraction
  * Harmonized STFT subscript x_{f,ell}, non-overlapping R_x label, decoupled H_{tt}=1 vs H_{tq}
- Fig. 2 (fig2_classification.pdf): Five-branch topic map aligned 1:1 with Sections II-VI (including NAH/ESM and Evaluation & Open Benchmarks)
"""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Rectangle

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
V12_ROOT = os.path.dirname(SCRIPT_DIR)
OUT_DIR = os.path.join(V12_ROOT, "figures")
os.makedirs(OUT_DIR, exist_ok=True)

plt.rcParams.update({
    "font.family": "serif",
    "font.serif": ["Times New Roman", "DejaVu Serif"],
    "mathtext.fontset": "stix",
    "font.size": 8.2,
    "savefig.dpi": 300,
    "pdf.fonttype": 42,
    "ps.fonttype": 42,
    "svg.fonttype": "none",
})

# V13 User-Harmonized IEEE Access + Minimalist Acoustic Engineering Palette
# Synced with user's edited PPTX (Stage 1-2 gray #808080, Stage 3 #000000, Root #1F497D, clean white cards)
NAVY        = "#00629B"   # IEEE Access primary blue borders & signal arrows
NAVY_ROOT   = "#1F497D"   # Deep IEEE navy for Fig. 2 root & primary group stripe
STEEL       = "#0F4C5C"   # Deep acoustic teal-slate (Stage 3 card borders)
HDR_GRAY    = "#808080"   # User-selected Stage 1 & Stage 2 neutral slate header bar
HDR_BLACK   = "#000000"   # User-selected Stage 3 high-contrast black header bar
INK_DARK    = "#0B2D48"   # Deep navy-charcoal for titles & strong structural lines
SLATE_DARK  = "#1E293B"   # Charcoal body/secondary arrows
SLATE_MID   = "#475569"   # Secondary connectors and labels
BORDER_GRAY = "#94A3B8"   # Crisp card borders
FRAME_GRAY  = "#BFD3E4"   # Soft cool stage container borders
BG_LIGHT    = "#F7FAFD"   # Subtle cool leaf-key tint
BG_TINT     = "#FFFFFF"   # Clean white card header strip (matching user's edited Slide 2)
ACCENT_ERR  = "#A93226"   # Restrained crimson for calibration error / fault markers
BG_ERR      = "#FFFFFF"   # Crisp white card background for Calibration & Errors
STRIP_ERR   = "#FFFFFF"   # Clean white header strip with crimson border/title


def draw_card(ax, x, y, w, h, title, body="", fc="#FFFFFF", ec=SLATE_MID, lw=0.85,
              title_color=NAVY, body_color="#1E293B", title_fs=7.3, body_fs=6.1,
              header_strip=False, strip_fc=BG_TINT):
    rect = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.0,rounding_size=0.004",
                          facecolor=fc, edgecolor=ec, linewidth=lw, zorder=3)
    ax.add_patch(rect)
    if body:
        if header_strip:
            hh = h * 0.34
            hdr = FancyBboxPatch((x, y + h - hh), w, hh,
                                 boxstyle="round,pad=0.0,rounding_size=0.004",
                                 facecolor=strip_fc, edgecolor="none", zorder=3.2)
            ax.add_patch(hdr)
            ax.plot([x, x + w], [y + h - hh, y + h - hh], color=ec, lw=0.55, zorder=3.5)
            ax.text(x + w/2, y + h - hh/2, title, ha="center", va="center",
                    fontsize=title_fs, fontweight="bold", color=title_color, zorder=4)
            ax.text(x + w/2, y + (h - hh)/2, body, ha="center", va="center",
                    fontsize=body_fs, color=body_color, linespacing=1.22, zorder=4)
        else:
            ax.text(x + w/2, y + h*0.73, title, ha="center", va="center",
                    fontsize=title_fs, fontweight="bold", color=title_color, zorder=4)
            ax.text(x + w/2, y + h*0.31, body, ha="center", va="center",
                    fontsize=body_fs, color=body_color, linespacing=1.22, zorder=4)
    else:
        ax.text(x + w/2, y + h/2, title, ha="center", va="center",
                fontsize=title_fs, fontweight="bold", color=title_color, linespacing=1.22, zorder=4)


def arrow(ax, x1, y1, x2, y2, color=SLATE_DARK, ls="-", lw=0.9):
    arr = FancyArrowPatch((x1, y1), (x2, y2),
                          arrowstyle="-|>,head_length=4.2,head_width=2.3",
                          color=color, linestyle=ls, linewidth=lw, zorder=5)
    ax.add_patch(arr)


def draw_fig1():
    fig, ax = plt.subplots(figsize=(9.0, 4.45))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    stages = [
        (0.006, 0.03, 0.242, 0.93, HDR_GRAY,  "1. ARRAY MEASUREMENT"),
        (0.262, 0.03, 0.468, 0.93, HDR_GRAY,  "2. SOURCE LOCALIZATION AND SIGNAL EXTRACTION"),
        (0.744, 0.03, 0.250, 0.93, HDR_BLACK, "3. DIAGNOSTIC EVALUATION"),
    ]
    hdr_h = 0.062
    for x, y, w, h, hcol, lbl in stages:
        frame = Rectangle((x, y), w, h, facecolor="#FFFFFF", edgecolor=FRAME_GRAY, linewidth=0.90, zorder=1)
        ax.add_patch(frame)
        hbar = Rectangle((x, y + h - hdr_h), w, hdr_h, facecolor=hcol, edgecolor=hcol, linewidth=0.85, zorder=2)
        ax.add_patch(hbar)
        ax.text(x + w/2, y + h - hdr_h/2, lbl, ha="center", va="center",
                fontsize=6.8, fontweight="bold", color="white", zorder=3)

    draw_card(ax, 0.020, 0.665, 0.214, 0.200, "Sound Field",
              "Rotating machinery, gas leaks,\npartial discharge, impacts,\nand background noise",
              fc="#FFFFFF", ec=SLATE_MID, title_color=INK_DARK, title_fs=7.5, body_fs=6.4,
              header_strip=True, strip_fc=BG_TINT)
    draw_card(ax, 0.020, 0.365, 0.214, 0.215, "Planar Microphone Array",
              "Rectangular, circular, spiral,\nor co-prime layout ($M$ mics)\nNear-field $z_s$ or far-field DOA",
              fc="#FFFFFF", ec=NAVY, title_color=INK_DARK, title_fs=7.5, body_fs=7.15,
              header_strip=True, strip_fc=BG_TINT)
    draw_card(ax, 0.020, 0.065, 0.214, 0.215, "Calibration & Errors",
              "Position $\\Delta\\mathbf{r}_m$, phase $\\Delta\\phi_m$,\nclock offset $\\Delta t_s$, reflections,\nand noise covariance $\\mathbf{R}_n$",
              fc=BG_ERR, ec=ACCENT_ERR, title_color=ACCENT_ERR, title_fs=7.5, body_fs=7.15,
              header_strip=True, strip_fc=STRIP_ERR)

    arrow(ax, 0.127, 0.662, 0.127, 0.585, SLATE_DARK)
    arrow(ax, 0.127, 0.285, 0.127, 0.360, ACCENT_ERR, ls="--")

    draw_card(ax, 0.278, 0.735, 0.436, 0.135, "Multichannel STFT Signals  $\\mathbf{x}_{f,\\ell}\\in\\mathbb{C}^M$",
              "Synchronized sampling, windowing, and time blocks\n(preserves inter-channel phase and envelope modulation)",
              fc="#FFFFFF", ec=NAVY, lw=0.95, title_color=INK_DARK, title_fs=7.5, body_fs=6.4,
              header_strip=True, strip_fc=BG_TINT)

    ax.plot([0.234, 0.252, 0.252], [0.472, 0.472, 0.802], color=NAVY, lw=0.95, zorder=5)
    arrow(ax, 0.252, 0.802, 0.276, 0.802, NAVY)

    draw_card(ax, 0.278, 0.490, 0.198, 0.175, "Cross-Spectral Matrix",
              "$\\hat{\\mathbf{R}}_x = \\langle\\mathbf{x}_{f,\\ell}\\mathbf{x}_{f,\\ell}^H\\rangle_\\ell$\nDiagonal removal or\ndiagonal denoising",
              fc="#FFFFFF", ec=NAVY, title_color=INK_DARK, title_fs=7.3, body_fs=7.15)
    draw_card(ax, 0.506, 0.490, 0.208, 0.175, "Source Localization",
              "TDBF, SRP, CFDBF, Capon/RAB,\nDAMAS, CLEAN-SC, CS/SBL,\nDL/PINN, Cyclostationary BF",
              fc="#FFFFFF", ec=NAVY, title_color=INK_DARK, title_fs=7.3, body_fs=6.1)

    draw_card(ax, 0.278, 0.230, 0.198, 0.175, "Time-Block Signals",
              "Complex STFT $\\mathbf{x}_{f,\\ell}$\nRetains frame phase for\ninverse STFT waveform",
              fc="#FFFFFF", ec=SLATE_MID, title_color=SLATE_DARK, title_fs=7.3, body_fs=7.15)
    draw_card(ax, 0.506, 0.230, 0.208, 0.175, "Signal Extraction",
              "DAS, MVDR / RAB, LCMV,\nMWF, AuxIVA / MNMF,\nCyclic Wiener, CS2-VBI",
              fc="#FFFFFF", ec=NAVY, lw=0.95, title_color=INK_DARK, title_fs=7.3, body_fs=6.25)

    box_out = FancyBboxPatch((0.278, 0.052), 0.436, 0.132, boxstyle="round,pad=0.0,rounding_size=0.004",
                             facecolor=BG_TINT, edgecolor=NAVY, linewidth=0.90, zorder=3)
    ax.add_patch(box_out)
    ax.text(0.496, 0.151, "Filter Output:  $y_{t,f,\\ell} = H_{tt}d_{t,f,\\ell} + \\Sigma_{q\\neq t}\\, H_{tq}d_{q,f,\\ell} + \\mathbf{w}_t^H\\mathbf{n}_{f,\\ell}$",
            ha="center", va="center", fontsize=7.25, fontweight="bold", color=INK_DARK, zorder=4)
    ax.text(0.496, 0.088, "Target gain ($H_{tt}$), interference leakage ($H_{tq}$), and filtered sensor noise\nlink steering offset $\\Delta\\mathbf{z}_t$ to extracted waveform and envelope metrics",
            ha="center", va="center", fontsize=7.15, color=SLATE_DARK, linespacing=1.22, zorder=4)

    arrow(ax, 0.377, 0.732, 0.377, 0.670, NAVY)
    arrow(ax, 0.478, 0.578, 0.503, 0.578, NAVY)
    ax.plot([0.278, 0.268, 0.268], [0.775, 0.775, 0.318], color=SLATE_DARK, lw=0.85, zorder=5)
    arrow(ax, 0.268, 0.318, 0.276, 0.318, SLATE_DARK)
    arrow(ax, 0.478, 0.318, 0.503, 0.318, SLATE_DARK)
    arrow(ax, 0.418, 0.486, 0.545, 0.410, SLATE_MID, ls="--")
    ax.text(0.442, 0.432, "$\\hat{\\mathbf{R}}_x$", fontsize=7.3, color=SLATE_DARK,
            ha="center", va="center", zorder=7,
            bbox=dict(boxstyle="round,pad=0.14", fc="#FFFFFF", ec=FRAME_GRAY, lw=0.5))
    arrow(ax, 0.610, 0.486, 0.610, 0.410, NAVY)
    ax.text(0.625, 0.448, "$\\hat{\\mathbf{z}}_t$", fontsize=7.3, color=INK_DARK)
    arrow(ax, 0.610, 0.226, 0.610, 0.188, NAVY)

    layers = [
        (0.762, 0.722, 0.214, 0.145, "1. Source Position", "Position or DOA error,\nsource recall, SPL error"),
        (0.762, 0.528, 0.214, 0.145, "2. Waveform Quality", "Output SINR, target gain\n$H_{tt}$, spectral error"),
        (0.762, 0.334, 0.214, 0.145, "3. Fault Features", "Envelope spectrum, cyclic\ncoherence, ultrasonic band"),
        (0.762, 0.140, 0.214, 0.145, "4. Fault Detection", "AUC / pAUC and detection\nrate at fixed low FPR"),
    ]
    for x, y, w, h, t, b in layers:
        use_fs = 7.15 if "$" in b else 6.4
        draw_card(ax, x, y, w, h, t, b, fc="#FFFFFF", ec=STEEL, title_color=STEEL, title_fs=7.3, body_fs=use_fs)

    ax.plot([0.714, 0.736, 0.736], [0.578, 0.578, 0.795], color=STEEL, lw=0.88, zorder=5)
    arrow(ax, 0.736, 0.795, 0.759, 0.795, STEEL)
    ax.plot([0.714, 0.750, 0.750], [0.318, 0.318, 0.600], color=NAVY, lw=0.88, zorder=5)
    ax.plot([0.714, 0.750], [0.118, 0.118], color=NAVY, lw=0.88, zorder=5)
    ax.plot([0.750, 0.750], [0.118, 0.318], color=NAVY, lw=0.88, zorder=5)
    arrow(ax, 0.750, 0.600, 0.759, 0.600, NAVY)

    arrow(ax, 0.869, 0.718, 0.869, 0.677, STEEL)
    arrow(ax, 0.869, 0.524, 0.869, 0.483, STEEL)
    arrow(ax, 0.869, 0.330, 0.869, 0.289, STEEL)

    ax.text(0.869, 0.078, "Evaluated Across Separate\nRecordings and Loads", ha="center", va="center",
            fontsize=6.5, style="italic", color=SLATE_MID)

    for ext in ("pdf", "png", "svg"):
        fig.savefig(os.path.join(OUT_DIR, f"fig1_overview.{ext}"), bbox_inches="tight", pad_inches=0.04)
    plt.close(fig)


def draw_fig2_classification():
    fig, ax = plt.subplots(figsize=(9.0, 5.25))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    draw_card(ax, 0.008, 0.390, 0.152, 0.220, "Planar Array\nFault Diagnosis",
              "Sections II–VI", fc=NAVY_ROOT, ec=INK_DARK, lw=1.05,
              title_color="white", body_color="#DCEBF7", title_fs=7.8, body_fs=6.8)

    groups = [
        (0.818, 0.162, NAVY_ROOT, "#FFFFFF", "1. Array Geometry\n& Calibration (Sec. II)", [
            ("Regular & Circular",   "URA, cross array, UCA, concentric rings"),
            ("Spiral & Sparse",      "Underbrink spiral, Vogel spiral, nested, co-prime"),
            ("Array Calibration",    "Amplitude/phase calibration, position & pose errors"),
        ]),
        (0.530, 0.262, "#1D6FA5", "#FFFFFF", "2. Source Localization\n& Acoustic Imaging\n(Secs. III & IV-D)", [
            ("Direct & Subspace",       "TDBF, SRP-PHAT, CFDBF, Capon/RAB, MUSIC, ESPRIT, OB/FB"),
            ("Deconvolution & NAH",     "DAMAS/NNLS, DAMAS-C, CLEAN-SC/HR, short-range NAH & ESM"),
            ("Compressive & Grid-Free", "$\\ell_1$-SVD, CMF, SBL, dynamic-grid NOMP, far-field URA ANM"),
            ("Deep Learning & PINN",    "Supervised CNN/Transformer, unfolded FISTA-Net, physics-informed NN"),
            ("Cyclostationary",         "CCSM / CSC beamforming, cyclostationary deconvolution (Sec. IV-D)"),
        ]),
        (0.346, 0.160, "#007F70", "#FFFFFF", "3. Signal Extraction\n& Separation (Sec. IV)", [
            ("Spatial Filtering",  "DAS, MPDR / MVDR, loaded RAB, LCMV, Wiener filter"),
            ("Blind Separation",   "AuxIVA, MNMF, ILRMA, neural mask beamforming"),
            ("Cyclic Extraction",  "Frequency-shift cyclic Wiener, cyclostationary VBI"),
        ]),
        (0.162, 0.160, "#2C5282", "#FFFFFF", "4. Fault Diagnosis\nApplications (Sec. V)", [
            ("Rotating Machinery",      "Bearings, gearboxes, motors, fans, rotating blades"),
            ("Gas & Fluid Leaks",       "Pneumatic brakes, gas pipelines, valves, cavitation"),
            ("Electrical & Structural", "Partial discharge, corona, transformers, railway monitoring"),
        ]),
        (0.020, 0.118, "#334E68", "#FFFFFF", "5. Evaluation &\nBenchmarks (Sec. VI)", [
            ("Four-Stage Metrics", "Position error/OSPA, $H_{tt}$ & SINR, envelope/CSC, AUC/pAUC"),
            ("Open Datasets",      "Acoular, aeroacoustic cases, MIRACLE, LOCATA, MIMII/DUE"),
        ]),
    ]

    x_trunk1 = 0.180
    y_centers = [y0 + h/2 for y0, h, *_ in groups]
    ax.plot([0.160, x_trunk1], [0.500, 0.500], color=NAVY, lw=1.05, zorder=4)
    ax.plot([x_trunk1, x_trunk1], [min(y_centers), max(y_centers)], color=NAVY, lw=1.05, zorder=4)

    for y0, h, ec, fc, p_title, items in groups:
        yc = y0 + h/2
        arrow(ax, x_trunk1, yc, 0.200, yc, ec, lw=0.95)
        draw_card(ax, 0.202, y0, 0.160, h, p_title, fc=fc, ec=ec, lw=0.9, title_color=INK_DARK, title_fs=7.1)
        bar = Rectangle((0.202, y0), 0.007, h, facecolor=ec, edgecolor="none", zorder=4)
        ax.add_patch(bar)

        n = len(items)
        ih = (h - 0.010*(n - 1)) / n
        leaf_ys = []
        for idx, (k, desc) in enumerate(items):
            iy = y0 + h - (idx + 1)*ih - idx*0.010
            iyc = iy + ih/2
            leaf_ys.append(iyc)
            box = FancyBboxPatch((0.394, iy), 0.596, ih,
                                 boxstyle="round,pad=0.0,rounding_size=0.003",
                                 facecolor="#FFFFFF", edgecolor=BORDER_GRAY, lw=0.75, zorder=3)
            ax.add_patch(box)
            stub = Rectangle((0.394, iy), 0.166, ih, facecolor=BG_LIGHT, edgecolor="none", zorder=3.1)
            ax.add_patch(stub)
            ax.plot([0.560, 0.560], [iy, iy + ih], color="#DCE6F0", lw=0.65, zorder=3.2)
            ax.text(0.402, iyc, k, ha="left", va="center",
                    fontsize=6.6, fontweight="bold", color=INK_DARK, zorder=4)
            desc_fs = 7.15 if "$" in desc else 6.4
            ax.text(0.568, iyc, desc, ha="left", va="center",
                    fontsize=desc_fs, color=SLATE_DARK, zorder=4)

        x_trunk2 = 0.377
        ax.plot([0.362, x_trunk2], [yc, yc], color=SLATE_MID, lw=0.82, zorder=4)
        ax.plot([x_trunk2, x_trunk2], [min(leaf_ys), max(leaf_ys)], color=SLATE_MID, lw=0.82, zorder=4)
        for iyc in leaf_ys:
            arrow(ax, x_trunk2, iyc, 0.392, iyc, SLATE_MID, lw=0.78)

    for ext in ("pdf", "png", "svg"):
        fig.savefig(os.path.join(OUT_DIR, f"fig2_classification.{ext}"), bbox_inches="tight", pad_inches=0.04)
    plt.close(fig)


if __name__ == "__main__":
    draw_fig1()
    draw_fig2_classification()
    print(f"Generated v12 Fig. 1 and Fig. 2 in {OUT_DIR}")
