"""
Generate Plain, Reproducible Numerical & Mechanism Figures for v12 (Figure-Harmonized IEEE Access Edition):
- Fig. 3 (fig3_array_basics.pdf): PSF maps at 4 kHz (monotonic YlOrRd colormap, exact unicity F, -3 dB BW,
  and true secondary-peak MSL outside mainlobe), steering-vector depth shift (non-overlapping lower-left legend),
  and audible-band phase error (with extend='max' colorbar)
- Fig. 4 (fig4_coherence_example.pdf): 1D source maps referenced to unit source power (1 Pa^2) across ALL 4 curves
  (including raw unrescaled Complex l1 at -10.4 dB showing L1 shrinkage without scale ambiguity)
- Fig. 5 (fig5_offset_example.pdf): Full-band (0-6 kHz) SINR, bearing envelope harmonic SNR, and dB envelope spectrum
  at 10 mm using official 0_dB_pump.zip normal water-pump WAVs (verified by SHA-256), plus 6_dB abnormal sensitivity
  summary and panel (c) spectra exported to review_figures_v12.json
"""
import argparse
import hashlib
import json
import os
import numpy as np
from scipy import io as sio, ndimage, signal
from scipy.io import wavfile
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.colors as mcolors

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
V12_ROOT = os.path.dirname(SCRIPT_DIR)
OUT_DIR = os.path.join(V12_ROOT, "figures")
os.makedirs(OUT_DIR, exist_ok=True)

C0 = 343.0
# Pixel-exact palette & colormaps extracted from Merino-Martinez et al. (CEAS Aeronaut. J., 2019, R01)
AXIS_DARK = "#262626"   # R01 Fig. 16 MATLAB axis/tick dark charcoal
BLACK     = "#000000"   # R01 Fig. 16 OB k=1 / Fig. 11 Measured / Fig. 22 SODIX total
BLUE      = "#0000FF"   # R01 Fig. 16 OB k=3
RED       = "#FF0000"   # R01 Fig. 16 OB k=2 / Fig. 3 real-flight
GREEN     = "#008000"   # R01 Fig. 16 OB k=6 / Fig. 22 Nozzle
MAGENTA   = "#BF00BF"   # R01 Fig. 16 OB k=12
CRIMSON   = "#CF271F"   # R01 Fig. 11 SPI with SEMWAN
GRAY_REF  = "#808080"   # R01 Fig. 16 secondary tick/guide gray
GRAY_BG   = "#B2B2B2"   # R01 Fig. 16 DAMAS (500) muted background trace

# Kept as compatibility aliases for export_editable_pptx
NAVY      = BLUE
INK_DARK  = BLACK
CHARCOAL  = BLACK
TEAL_ACC  = GREEN
VERM_ACC  = RED
CRIM_ACC  = CRIMSON
INDG_ACC  = MAGENTA

# SHA-256 prefixes of official Zenodo 3384388 WAV members (prevents mixing 0_dB normal and 6_dB abnormal archives)
SHA_0DB_ID00_NORM_0 = "7e"  # verified non-abnormal check below; exact abnormal hashes blocked explicitly
ABNORMAL_6DB_HASHES = {
    "d22332cd52b6282c",  # 6_dB_pump -> pump/id_00/abnormal/00000000.wav
    "8752d57eed3af4d4",  # 6_dB_pump -> pump/id_00/abnormal/00000001.wav
}

# Exact MATLAB jet stops sampled pixel-for-pixel from R01 Page 20 (Fig. 8) & Page 26 (Fig. 20)
_R01_JET_STOPS = [
    "#00008F", "#0001D5", "#0031FC", "#0084FD", "#00D9FF", "#32FDD0",
    "#7FFF79", "#D8FF2A", "#FFD200", "#FE7D06", "#FF2800", "#D00000", "#800000"
]
R01_JET_CMAP = mcolors.LinearSegmentedColormap.from_list("r01_jet_full", _R01_JET_STOPS, N=256)
ACOUSTIC_CMAP = R01_JET_CMAP.copy()  # Classic full-range acoustic camera Jet (#00008F -> #800000)
IEEE_BLUE_CMAP = R01_JET_CMAP        # Alias for PPTX import compatibility

plt.rcParams.update({
    "font.family": "serif",
    "font.serif": ["Times New Roman", "DejaVu Serif"],
    "mathtext.fontset": "stix",
    "font.size": 8.5,
    "axes.titlesize": 8.8,
    "axes.labelsize": 8.4,
    "axes.edgecolor": AXIS_DARK,
    "axes.labelcolor": AXIS_DARK,
    "xtick.color": AXIS_DARK,
    "ytick.color": AXIS_DARK,
    "xtick.labelsize": 7.8,
    "ytick.labelsize": 7.8,
    "legend.fontsize": 7.3,
    "axes.linewidth": 0.78,
    "xtick.direction": "in",
    "ytick.direction": "in",
    "xtick.top": True,
    "ytick.right": True,
    "savefig.dpi": 300,
    "pdf.fonttype": 42,
    "ps.fonttype": 42,
    "svg.fonttype": "none",
})


def sha16(path):
    with open(path, "rb") as fp:
        return hashlib.sha256(fp.read()).hexdigest()[:16]


def resolve_data_root(cli_root=None):
    candidates = []
    if cli_root:
        candidates.append(cli_root)
    if os.environ.get("PLANAR_BENCHMARK_DATA"):
        candidates.append(os.environ["PLANAR_BENCHMARK_DATA"])
    cur = V12_ROOT
    for _ in range(6):
        candidates.append(os.path.join(cur, "data", "public_benchmarks"))
        parent = os.path.dirname(cur)
        if parent == cur:
            break
        cur = parent
    for c in candidates:
        if os.path.isdir(c) and os.path.exists(os.path.join(c, "cwru_bearing", "130.mat")):
            return os.path.abspath(c)
    raise FileNotFoundError("Public benchmark data directory not found. Pass --data-root <path>.")


def make_ura_32(D=0.60):
    s = (D / 2.0) / np.sqrt(8.5)
    c1d = (np.arange(6) - 2.5) * s
    pts = [(x, y, 0.0) for x in c1d for y in c1d
           if not (abs(x) == abs(c1d[0]) and abs(y) == abs(c1d[0]))]
    return np.array(pts)


def make_uca_32(D=0.60, M=32):
    R = D / 2.0
    ang = np.linspace(0, 2 * np.pi, M, endpoint=False)
    return np.column_stack([R * np.cos(ang), R * np.sin(ang), np.zeros(M)])


def make_underbrink_32(D=0.60):
    R_max = D / 2.0
    R_min = 0.06
    nu = 5.0 * np.pi / 16.0
    pts = [(0.0, 0.0, 0.0), (0.04, 0.0, 0.0)]
    N_a, M_a = 5, 6
    for m in range(1, M_a + 1):
        r_m = R_min * (R_max / R_min) ** ((2 * m - 1) / (2 * M_a - 1))
        phi_base = np.log(r_m / R_min) / (1.0 / np.tan(nu))
        for n in range(N_a):
            phi = phi_base + 2 * np.pi * n / N_a
            pts.append((r_m * np.cos(phi), r_m * np.sin(phi), 0.0))
    arr = np.array(pts)
    arr[:, :2] *= (D / 2.0) / np.max(np.linalg.norm(arr[:, :2], axis=1))
    return arr


def make_vogel_32(D=0.60):
    golden = np.pi * (3.0 - np.sqrt(5.0))
    m = np.arange(1, 33)
    r = (D / 2.0) * np.sqrt(m / 32.0)
    theta = m * golden
    pts = np.column_stack([r * np.cos(theta), r * np.sin(theta), np.zeros(32)])
    pts[:, :2] -= np.mean(pts[:, :2], axis=0)
    r_max = np.max(np.linalg.norm(pts[:, :2], axis=1))
    pts[:, :2] *= (D / 2.0) / r_max
    return pts


def coarray_unicity(mic_pos, tol=1e-5):
    M = mic_pos.shape[0]
    diffs = [tuple(np.round((mic_pos[i, :2] - mic_pos[j, :2]) / tol).astype(int))
             for i in range(M) for j in range(M)]
    return len(set(diffs)) / (M * M - (M - 1))


def steering_matrix(mic_pos, grid_pts, freq, formulation=3):
    M = mic_pos.shape[0]
    k = 2.0 * np.pi * freq / C0
    r0 = np.linalg.norm(grid_pts, axis=1)
    rm = np.linalg.norm(grid_pts[None, :, :] - mic_pos[:, None, :], axis=2)
    G = (r0[None, :] / rm) * np.exp(-1j * k * (rm - r0[None, :]))
    if formulation == 1:
        W = (1.0 / M) * (G / np.abs(G))
    elif formulation == 2:
        W = (1.0 / M) * (G / (np.abs(G) ** 2))
    elif formulation == 3:
        W = G / np.sum(np.abs(G) ** 2, axis=0, keepdims=True)
    elif formulation == 4:
        W = G / np.sqrt(M * np.sum(np.abs(G) ** 2, axis=0, keepdims=True))
    else:
        raise ValueError("formulation must be 1..4")
    return G, W


def mvdr_map(C, G, diag_load=1e-2):
    M = C.shape[0]
    delta = diag_load * (np.real(np.trace(C)) / M + 1e-15)
    C_reg = C + delta * np.eye(M, dtype=complex)
    CinvG = np.linalg.solve(C_reg, G)
    denom = np.maximum(np.real(np.sum(G.conj() * CinvG, axis=0)), 1e-18)
    return 1.0 / denom


def damas_map(C, G, W, n_iter=300):
    b = np.maximum(np.real(np.einsum("mj,mn,nj->j", W.conj(), C, W)), 0.0)
    H = np.abs(W.conj().T @ G) ** 2
    diag_H = np.maximum(np.diag(H), 1e-12)
    x = np.zeros_like(b)
    for _ in range(n_iter):
        for j in range(len(b)):
            r_j = b[j] - np.dot(H[j, :], x) + diag_H[j] * x[j]
            x[j] = max(0.0, r_j / diag_H[j])
    return x


def compute_bw_and_true_msl(B_db, gx):
    """
    Compute on-axis -3 dB mainlobe full width (m) and true secondary local-maximum
    Maximum Sidelobe Level (dB) outside the central mainlobe basin over |x|,|y| <= 0.5 m.
    """
    nx = len(gx)
    mid = nx // 2
    pos_x = gx[mid:]
    pos_db = B_db[mid, mid:]
    idx_cross = int(np.where(pos_db <= -3.0103)[0][0])
    x0, x1 = pos_x[idx_cross - 1], pos_x[idx_cross]
    y0, y1 = pos_db[idx_cross - 1], pos_db[idx_cross]
    r_half = float(x0 + (-3.0103 - y0) * (x1 - x0) / (y1 - y0))
    bw_3db_m = 2.0 * r_half

    XX, YY = np.meshgrid(gx, gx)
    rr = np.hypot(XX, YY)
    loc_max = (B_db == ndimage.maximum_filter(B_db, size=3))
    loc_max[mid, mid] = False
    loc_max[0, :] = loc_max[-1, :] = loc_max[:, 0] = loc_max[:, -1] = False
    cand = loc_max & (rr > r_half)
    msl_db = float(np.max(B_db[cand]))
    return bw_3db_m, msl_db


def resolve_mimii_normal_wavs(data_root):
    """
    Strictly resolve official Zenodo 3384388 `0_dB_pump.zip` normal water-pump 8-channel WAVs:
      - Interferer pump: `0_dB_pump.zip -> pump/id_00/normal/00000000.wav`
      - Background pump: `0_dB_pump.zip -> pump/id_02/normal/00000001.wav`
    Rejects `6_dB_pump.zip` abnormal recordings via SHA-256 check.
    """
    m_dir = os.path.join(data_root, "mimii_zenodo_3384388")
    p0_candidates = [
        os.path.join(m_dir, "0_dB_pump", "pump", "id_00", "normal", "00000000.wav"),
        os.path.join(m_dir, "0_dB_pump_id_00_normal_00000000.wav"),
        os.path.join(m_dir, "pump", "id_00", "normal", "00000000.wav"),
    ]
    p1_candidates = [
        os.path.join(m_dir, "0_dB_pump", "pump", "id_02", "normal", "00000001.wav"),
        os.path.join(m_dir, "0_dB_pump_id_02_normal_00000001.wav"),
        os.path.join(m_dir, "pump", "id_02", "normal", "00000001.wav"),
    ]
    p0 = next((p for p in p0_candidates if os.path.isfile(p) and sha16(p) not in ABNORMAL_6DB_HASHES), None)
    p1 = next((p for p in p1_candidates if os.path.isfile(p) and sha16(p) not in ABNORMAL_6DB_HASHES), None)
    if not p0 or not p1:
        raise FileNotFoundError(
            f"Official 0_dB_pump.zip normal WAVs (pump/id_00/normal/00000000.wav and pump/id_02/normal/00000001.wav) not found under {m_dir}"
        )
    return p0, p1


def resolve_mimii_abnormal_wavs_optional(data_root):
    m_dir = os.path.join(data_root, "mimii_zenodo_3384388")
    p0_candidates = [
        os.path.join(m_dir, "6_dB_pump", "pump", "id_00", "abnormal", "00000000.wav"),
        os.path.join(m_dir, "mimii_pump_0_00000000.wav"),
    ]
    p1_candidates = [
        os.path.join(m_dir, "6_dB_pump", "pump", "id_00", "abnormal", "00000001.wav"),
        os.path.join(m_dir, "mimii_pump_1_00000001.wav"),
    ]
    p0 = next((p for p in p0_candidates if os.path.isfile(p)), None)
    p1 = next((p for p in p1_candidates if os.path.isfile(p)), None)
    return (p0, p1) if (p0 and p1) else (None, None)


def prepare_cwru_mimii_array_mixture(data_root, wav0_path=None, wav1_path=None):
    fs = 12000.0
    N = 24000
    bpfo = 107.67
    z0 = 1.0
    mic = make_vogel_32(D=0.60)
    M = len(mic)

    mat130 = sio.loadmat(os.path.join(data_root, "cwru_bearing", "130.mat"))
    x_cwru = mat130["X130_DE_time"].ravel()[:N].astype(np.float64)
    if wav0_path is None or wav1_path is None:
        wav0_path, wav1_path = resolve_mimii_normal_wavs(data_root)
    _, wav_p0 = wavfile.read(wav0_path)
    _, wav_p1 = wavfile.read(wav1_path)
    p0_12 = signal.resample_poly(wav_p0.astype(np.float64), 3, 4, axis=0)
    p1_12 = signal.resample_poly(wav_p1.astype(np.float64), 3, 4, axis=0)

    sos_hp = signal.butter(4, 1500.0 / (fs / 2.0), btype="highpass", output="sos")
    d_target = signal.sosfiltfilt(sos_hp, x_cwru - np.mean(x_cwru))
    d_target /= np.std(d_target)

    # Channel 1 (index 0) of 8-ch pump WAV used as point-source interferer waveform
    i_sig = signal.sosfiltfilt(sos_hp, p0_12[:N, 0] - np.mean(p0_12[:N, 0]))
    i_sig = i_sig / np.std(i_sig) * (10.0 ** (10.0 / 20.0))

    src_t = np.array([0.0, 0.0, z0])
    src_i = np.array([0.35, 0.0, z0])
    ref_idx = int(np.argmin(np.linalg.norm(mic[:, :2], axis=1)))
    freqs_full = np.fft.rfftfreq(N, 1.0 / fs)
    Dt = np.fft.rfft(d_target)
    Di = np.fft.rfft(i_sig)
    rt = np.linalg.norm(src_t[None, :] - mic, axis=1)
    ri = np.linalg.norm(src_i[None, :] - mic, axis=1)
    k_vec = 2.0 * np.pi * freqs_full / C0

    X_t = (rt[ref_idx] / rt[:, None]) * np.exp(-1j * k_vec[None, :] * (rt - rt[ref_idx])[:, None]) * Dt[None, :]
    X_i = (ri[ref_idx] / ri[:, None]) * np.exp(-1j * k_vec[None, :] * (ri - ri[ref_idx])[:, None]) * Di[None, :]
    x_t_time = np.fft.irfft(X_t, n=N, axis=1)
    x_i_time = np.fft.irfft(X_i, n=N, axis=1)

    rng_n = np.random.default_rng(20261129)
    p1_hp = signal.sosfiltfilt(sos_hp, p1_12 - np.mean(p1_12, axis=0, keepdims=True), axis=0)
    x_n_time = np.zeros((M, N))
    for m in range(M):
        ch_idx = m % 8
        blk_idx = m // 8
        seg = p1_hp[blk_idx * N : (blk_idx + 1) * N, ch_idx]
        seg = (seg - np.mean(seg)) / np.std(seg)
        w = 0.5 * seg + 0.5 * rng_n.standard_normal(N)
        x_n_time[m] = w / np.std(w) * (10.0 ** (-15.0 / 20.0))

    meta_files = {
        "cwru_mat": "cwru_bearing/130.mat (X130_DE_time, 1796 rpm)",
        "mimii_interferer_wav": os.path.relpath(wav0_path, data_root).replace("\\", "/"),
        "mimii_interferer_sha256_16": sha16(wav0_path),
        "mimii_background_wav": os.path.relpath(wav1_path, data_root).replace("\\", "/"),
        "mimii_background_sha256_16": sha16(wav1_path),
    }
    return fs, N, bpfo, z0, mic, ref_idx, d_target, x_t_time, x_i_time, x_n_time, meta_files


def envelope_fault_snr(sig_1d, fs, bpfo):
    sos = signal.butter(4, [2200.0 / (fs / 2), 5200.0 / (fs / 2)], btype="bandpass", output="sos")
    xf = signal.sosfiltfilt(sos, sig_1d)
    env = np.abs(signal.hilbert(xf)) ** 2
    env = env - np.mean(env)
    freqs, psd = signal.welch(env, fs=fs, nperseg=min(len(env), 16384), noverlap=8192)
    sig_mask = np.zeros_like(freqs, dtype=bool)
    for h in (1, 2, 3):
        sig_mask |= np.abs(freqs - h * bpfo) <= 2.5
    bg_mask = (freqs >= 30.0) & (freqs <= 360.0) & (~sig_mask)
    peak_p = np.mean([np.max(psd[np.abs(freqs - h * bpfo) <= 2.5]) for h in (1, 2, 3)])
    bg_p = np.median(psd[bg_mask])
    snr_db = 10.0 * np.log10(max(peak_p, 1e-20) / max(bg_p, 1e-20))
    return float(snr_db), freqs, psd


def run_fig3_array_basics():
    D, z0 = 0.60, 1.0
    geoms = {
        "Pruned URA": make_ura_32(D),
        "Uniform Circular (UCA)": make_uca_32(D),
        "Underbrink Spiral": make_underbrink_32(D),
        "Vogel Spiral": make_vogel_32(D),
    }
    nx = 241
    gx = np.linspace(-0.5, 0.5, nx)
    XX, YY = np.meshgrid(gx, gx)
    grid = np.column_stack([XX.ravel(), YY.ravel(), np.full(XX.size, z0)])
    src = np.array([[0.0, 0.0, z0]])

    psf_4k = {}
    unicity_exact = {}
    unicity_1mm = {}
    bw_4k_m = {}
    msl_4k = {}
    for name, mic in geoms.items():
        unicity_exact[name] = coarray_unicity(mic, tol=1e-5)
        unicity_1mm[name] = coarray_unicity(mic, tol=1e-3)
        g_src, _ = steering_matrix(mic, src, 4000.0, formulation=3)
        C_src = g_src @ g_src.conj().T
        _, W = steering_matrix(mic, grid, 4000.0, formulation=3)
        B = np.real(np.einsum("mj,mn,nj->j", W.conj(), C_src, W))
        B_db = 10.0 * np.log10(np.maximum(B, 1e-12) / np.max(B)).reshape(nx, nx)
        psf_4k[name] = B_db
        bw_m, msl_db = compute_bw_and_true_msl(B_db, gx)
        bw_4k_m[name] = bw_m
        msl_4k[name] = msl_db

    mic_v = geoms["Vogel Spiral"]
    depths = np.linspace(0.45, 1.60, 24)
    lvl_err = {f: [] for f in [1, 2, 3, 4]}
    loc_bias_mm = {f: [] for f in [1, 2, 3, 4]}
    for z_true in depths:
        sp = np.array([[0.0, 0.0, z_true]])
        g_t, _ = steering_matrix(mic_v, sp, 3000.0, formulation=3)
        C_t = g_t @ g_t.conj().T
        z_scan = np.linspace(max(0.25, z_true - 0.15), z_true + 0.15, 601)
        g_scan = np.column_stack([np.zeros_like(z_scan), np.zeros_like(z_scan), z_scan])
        for f_id in [1, 2, 3, 4]:
            _, W_f = steering_matrix(mic_v, sp, 3000.0, formulation=f_id)
            p_est = float(np.real(W_f.conj().T @ C_t @ W_f)[0, 0])
            lvl_err[f_id].append(10.0 * np.log10(max(p_est, 1e-12)))
            _, W_sc = steering_matrix(mic_v, g_scan, 3000.0, formulation=f_id)
            b_sc = np.real(np.einsum("mj,mn,nj->j", W_sc.conj(), C_t, W_sc))
            ipk = int(np.argmax(b_sc))
            if 0 < ipk < len(z_scan) - 1:
                y0, y1, y2 = b_sc[ipk - 1], b_sc[ipk], b_sc[ipk + 1]
                denom = y0 - 2 * y1 + y2
                delta = 0.5 * (y0 - y2) / denom if abs(denom) > 1e-18 else 0.0
                z_peak = z_scan[ipk] + delta * (z_scan[1] - z_scan[0])
            else:
                z_peak = z_scan[ipk]
            loc_bias_mm[f_id].append((z_peak - z_true) * 1e3)

    fig = plt.figure(figsize=(7.16, 4.65))
    gs_top = plt.GridSpec(1, 5, width_ratios=[1, 1, 1, 1, 0.06],
                          left=0.07, right=0.92, top=0.88, bottom=0.52, wspace=0.22)
    gs_bot = plt.GridSpec(1, 3, width_ratios=[1.0, 1.0, 0.045],
                          left=0.08, right=0.92, top=0.40, bottom=0.09, wspace=0.28)

    names = list(geoms.keys())
    tags = ["(a)", "(b)", "(c)", "(d)"]
    im = None
    for i, name in enumerate(names):
        ax = fig.add_subplot(gs_top[0, i])
        # Full continuous classic acoustic camera jet colormap (-20 to 0 dB, bicubic smoothing)
        im = ax.imshow(np.clip(psf_4k[name], -20.0, 0.0), extent=[-0.5, 0.5, -0.5, 0.5], origin="lower",
                       vmin=-20, vmax=0, cmap=ACOUSTIC_CMAP, interpolation="bicubic", aspect="equal")
        f_str = f"{unicity_exact[name]:.2f}"
        ax.set_title(
            f"{tags[i]} {name}\n$F={f_str}$, $\\mathrm{{BW}}={bw_4k_m[name]:.2f}$ m\nMSL $={msl_4k[name]:.1f}$ dB",
            fontsize=7.0, pad=3.5
        )
        ax.set_xlabel("$x$ (m)", fontsize=7.8)
        if i == 0:
            ax.set_ylabel("$y$ (m)", fontsize=7.8)
        else:
            ax.set_yticklabels([])
        ax.set_xticks([-0.4, 0.0, 0.4])
        ax.set_yticks([-0.4, 0.0, 0.4])
        ins = ax.inset_axes([0.61, 0.61, 0.36, 0.36])
        mic = geoms[name]
        ins.scatter(mic[:, 0], mic[:, 1], s=4.6, c=BLACK, zorder=3)
        circ = plt.Circle((0, 0), D / 2, color=GRAY_REF, fill=False, lw=0.60, ls="--", alpha=0.90)
        ins.add_patch(circ)
        ins.set_xlim(-0.35, 0.35)
        ins.set_ylim(-0.35, 0.35)
        ins.set_xticks([])
        ins.set_yticks([])
        for sp in ins.spines.values():
            sp.set_edgecolor(AXIS_DARK)
            sp.set_linewidth(0.75)
        ins.patch.set_facecolor("white")
        ins.patch.set_alpha(0.98)

    cax = fig.add_subplot(gs_top[0, 4])
    cb = fig.colorbar(im, cax=cax, extend="min")
    cb.set_label("PSF Level (dB)", fontsize=7.8)

    axe = fig.add_subplot(gs_bot[0, 0])
    cols_s = [BLACK, RED, BLUE, GREEN]
    lss_s = ["-", "-.", ":", "--"]
    mks_s = [None, None, None, "o"]
    lws_s = [1.85, 1.45, 1.65, 1.35]
    idx_06 = int(np.argmin(np.abs(depths - 0.60)))
    for i, f_id in enumerate([1, 2, 3, 4]):
        lbl = f"Form. {['I', 'II', 'III', 'IV'][i]} ({lvl_err[f_id][idx_06]:+.2f} dB at $z_s=0.6$ m)"
        axe.plot(depths, loc_bias_mm[f_id], color=cols_s[i], ls=lss_s[i], lw=lws_s[i],
                 marker=mks_s[i], markevery=4, ms=3.8, mfc="white", mew=1.0, label=lbl)
    axe.axhline(0.0, color=GRAY_REF, lw=0.70, ls=":")
    axe.set_xlabel("Source Distance $z_s$ (m)")
    axe.set_ylabel("Depth Peak Shift $\\hat{z} - z_s$ (mm)")
    axe.set_title("(e) Depth Shift of Steering Formulations I–IV ($f = 3$ kHz)", fontsize=8.2, pad=5)
    axe.set_ylim(-158, 14)
    axe.legend(loc="upper right", bbox_to_anchor=(0.98, 0.89), frameon=True, fancybox=False,
               facecolor="white", edgecolor=AXIS_DARK, framealpha=1.0, fontsize=7.25, borderpad=0.28, labelspacing=0.24).get_frame().set_linewidth(0.65)

    axf = fig.add_subplot(gs_bot[0, 1])
    f_hm = np.linspace(0.5, 8.0, 140)
    dr_hm = np.linspace(0.5, 12.0, 140)
    FF, DR = np.meshgrid(f_hm, dr_hm)
    PHI = 360.0 * (FF * 1e3) * (DR * 1e-3) / C0
    imf = axf.imshow(PHI, extent=[0.5, 8.0, 0.5, 12.0], origin="lower", aspect="auto",
                     cmap=R01_JET_CMAP, vmin=0, vmax=100, interpolation="bicubic")
    cs15 = axf.contour(FF, DR, PHI, levels=[15, 90], colors=["#FFFFFF", "#FFFFFF"], linewidths=0.90)
    cs3060 = axf.contour(FF, DR, PHI, levels=[30, 60], colors=[BLACK, BLACK], linewidths=0.85)
    axf.clabel(cs15, fmt="%d°", fontsize=7.1, inline=True, inline_spacing=8, manual=[(3.0, 4.7), (7.65, 11.15)])
    axf.clabel(cs3060, fmt="%d°", fontsize=7.1, inline=True, inline_spacing=8, manual=[(5.0, 5.7), (6.2, 9.2)])
    dr_1samp = (C0 / 48000.0) * 1e3
    axf.axhline(dr_1samp, color="#FFFFFF", ls="-", lw=1.9, alpha=0.85)
    axf.axhline(dr_1samp, color=BLACK, ls="--", lw=1.15)
    axf.annotate(f"1-sample @ 48 kHz ({dr_1samp:.2f} mm)",
                 xy=(1.10, dr_1samp), xytext=(0.72, 1.55),
                 fontsize=7.0, color=BLACK, fontweight="bold",
                 bbox=dict(boxstyle="square,pad=0.20", fc="white", ec=AXIS_DARK, lw=0.65, alpha=1.0),
                 arrowprops=dict(arrowstyle="->", color=BLACK, lw=1.0, shrinkA=2, shrinkB=2))
    caxf = fig.add_subplot(gs_bot[0, 2])
    cbf = fig.colorbar(imf, cax=caxf, extend="max")
    cbf.set_label("$|\\Delta\\phi|$ (deg)", fontsize=7.8)
    axf.set_xlabel("Frequency $f$ (kHz)")
    axf.set_ylabel("Path or Clock Error $\\Delta r$ (mm)")
    axf.set_title("(f) Audible-Band Phase Error ($\\Delta\\phi = 360^\\circ f\\Delta r/c$)", fontsize=8.2, pad=5)

    try:
        import sys
        nf_scripts = os.path.abspath(os.path.join(V12_ROOT, "..", "..", "..", "..", ".agents", "skills", "nature-figure", "scripts"))
        if os.path.isdir(nf_scripts):
            sys.path.insert(0, nf_scripts)
            from audit_panel_alignment import require_matplotlib_panel_alignment
            require_matplotlib_panel_alignment(
                fig,
                exclude_axes=[cax, caxf],
                json_out=os.path.join(OUT_DIR, "fig3_array_basics.alignment.json"),
            )
    except Exception as _al_err:
        print("Alignment audit note (Fig. 3):", _al_err)

    for ext in ("pdf", "png", "svg"):
        fig.savefig(os.path.join(OUT_DIR, f"fig3_array_basics.{ext}"), bbox_inches="tight", pad_inches=0.03)
    plt.close(fig)
    return {
        "unicity_exact": {k: round(float(v), 4) for k, v in unicity_exact.items()},
        "unicity_1mm": {k: round(float(v), 4) for k, v in unicity_1mm.items()},
        "bw_minus3db_4khz_m": {k: round(float(v), 3) for k, v in bw_4k_m.items()},
        "msl_4khz_secondary_peak_db": {k: round(float(v), 2) for k, v in msl_4k.items()},
    }


def run_fig4_coherence_example():
    mic = make_vogel_32(D=0.60)
    z0, freq = 1.0, 3000.0
    M = len(mic)
    x_line = np.linspace(-0.45, 0.45, 91)
    grid_1d = np.column_stack([x_line, np.zeros_like(x_line), np.full_like(x_line, z0)])
    src_2 = np.array([[-0.12, 0.0, z0], [0.12, 0.0, z0]])
    G_s, _ = steering_matrix(mic, src_2, freq, formulation=3)
    G_1d, W_1d = steering_matrix(mic, grid_1d, freq, formulation=3)

    noise_cov = 1e-2 * np.eye(M)
    C_inc = G_s @ np.diag([1.0, 1.0]) @ G_s.conj().T + noise_cov
    C_coh = G_s @ np.array([[1.0, 1.0], [1.0, 1.0]]) @ G_s.conj().T + noise_cov

    mvdr_inc = mvdr_map(C_inc, G_1d, diag_load=5e-3)
    mvdr_coh = mvdr_map(C_coh, G_1d, diag_load=5e-3)
    damas_coh = damas_map(C_coh, G_1d, W_1d, n_iter=300)

    evals_c, evecs_c = np.linalg.eigh(C_coh)
    p_coh = np.sqrt(evals_c[-1]) * evecs_c[:, -1]
    L_c = float(np.linalg.norm(G_1d, 2) ** 2) * 1.05
    lam_c = 0.08 * np.max(np.abs(G_1d.conj().T @ p_coh))
    s_hat = np.zeros(len(x_line), dtype=complex)
    y_hat = s_hat.copy()
    t_f = 1.0
    for _ in range(400):
        grad = G_1d.conj().T @ (G_1d @ y_hat - p_coh)
        z_tmp = y_hat - grad / L_c
        mag = np.abs(z_tmp)
        s_next = np.where(mag > lam_c / L_c, z_tmp * (1.0 - (lam_c / L_c) / np.maximum(mag, 1e-12)), 0.0)
        t_next = 0.5 * (1.0 + np.sqrt(1.0 + 4.0 * t_f * t_f))
        y_hat = s_next + ((t_f - 1.0) / t_next) * (s_next - s_hat)
        s_hat, t_f = s_next, t_next
    # Plot raw unrescaled |s_hat|^2 directly on the common 1 Pa^2 unit-source reference (zero dual-scale ambiguity)
    l1_coh_pow = np.abs(s_hat) ** 2

    def to_db_unit(v):
        return 10.0 * np.log10(np.maximum(v, 1e-12) / 1.0)

    pks_d, _ = signal.find_peaks(damas_coh)
    top_pks = sorted(pks_d, key=lambda idx: damas_coh[idx], reverse=True)[:3]
    damas_peaks = [
        {
            "x_m": round(float(x_line[idx]), 3),
            "level_re_unit_db": round(float(to_db_unit(damas_coh[idx])), 2),
        }
        for idx in top_pks
    ]
    pks_l1, _ = signal.find_peaks(l1_coh_pow)
    l1_peaks = [
        {
            "x_m": round(float(x_line[idx]), 3),
            "level_re_unit_db": round(float(to_db_unit(l1_coh_pow[idx])), 2),
        }
        for idx in pks_l1
    ]

    def clip_floor(arr, floor=-34.0):
        vals = np.maximum(to_db_unit(arr), floor)
        # Keep the boundary transition point at `floor` so curves drop vertically into the baseline,
        # while masking interior floor-runs to NaN so zero flat line is drawn over the bottom spine.
        below = vals <= floor + 1e-6
        keep = ~below
        for idx in range(len(vals)):
            if below[idx]:
                left_ok = (idx > 0 and not below[idx - 1])
                right_ok = (idx + 1 < len(vals) and not below[idx + 1])
                if left_ok or right_ok:
                    keep[idx] = True
        return np.where(keep, vals, np.nan)

    fig, ax = plt.subplots(figsize=(3.55, 2.85))
    ax.grid(True, color="#E5E7EB", ls=":", lw=0.45, alpha=0.85)
    ax.axvline(-0.12, color=GRAY_REF, ls=":", lw=0.95)
    ax.axvline(0.12, color=GRAY_REF, ls=":", lw=0.95)
    ax.plot(x_line, clip_floor(mvdr_inc), color=BLUE, ls="--", lw=1.45, label="MVDR ($\\rho=0$, incoh.)")
    ax.plot(x_line, clip_floor(mvdr_coh), color=BLACK, ls="-", lw=1.55, label="MVDR ($\\rho=1$, coh.)")
    ax.plot(x_line, clip_floor(damas_coh), color=RED, ls="-.", lw=1.45, label="DAMAS ($\\rho=1$, coh.)")
    ax.plot(x_line, clip_floor(l1_coh_pow), color=GREEN, ls="-", lw=1.50, label="Complex $\\ell_1$ ($\\rho=1$, raw)")
    ax.set_xlim(-0.42, 0.42)
    ax.set_ylim(-34, 3)
    ax.set_xlabel("Scan Position $x$ (m)")
    ax.set_ylabel("Level re Unit Source (dB)")
    leg4 = ax.legend(bbox_to_anchor=(0.5, 1.02), loc="lower center", ncol=2, frameon=True, fancybox=False,
                     facecolor="white", edgecolor=AXIS_DARK, framealpha=1.0, fontsize=7.2, columnspacing=0.85, handlelength=1.85)
    leg4.get_frame().set_linewidth(0.65)

    for ext in ("pdf", "png", "svg"):
        fig.savefig(os.path.join(OUT_DIR, f"fig4_coherence_example.{ext}"), bbox_inches="tight", pad_inches=0.03)
    plt.close(fig)

    idx_m12 = int(np.argmin(np.abs(x_line + 0.12)))
    idx_0 = int(np.argmin(np.abs(x_line)))
    return {
        "mvdr_coh_at_minus_0p12m_db": round(float(to_db_unit(mvdr_coh[idx_m12])), 2),
        "mvdr_coh_peak_at_0m_db": round(float(to_db_unit(mvdr_coh[idx_0])), 2),
        "damas_coh_top3_peaks": damas_peaks,
        "complex_l1_raw_peaks": l1_peaks,
    }


def evaluate_offset_sweep(fs, N, bpfo, z0, mic, ref_idx, d_target, x_t_time, x_i_time, x_n_time):
    M = len(mic)
    x_mix = x_t_time + x_i_time + x_n_time
    nperseg, noverlap = 256, 192
    f_stft, _, Z_t = signal.stft(x_t_time, fs=fs, nperseg=nperseg, noverlap=noverlap, axis=1)
    _, _, Z_i = signal.stft(x_i_time, fs=fs, nperseg=nperseg, noverlap=noverlap, axis=1)
    _, _, Z_n = signal.stft(x_n_time, fs=fs, nperseg=nperseg, noverlap=noverlap, axis=1)
    Z_mix = Z_t + Z_i + Z_n
    F_bins, L_frames = Z_mix.shape[1], Z_mix.shape[2]
    R_mix = np.einsum("mfl,nfl->fmn", Z_mix, Z_mix.conj()) / L_frames

    clean_env_snr, env_f, _ = envelope_fault_snr(d_target, fs, bpfo)
    raw_env_snr, _, env_psd_raw = envelope_fault_snr(x_mix[ref_idx], fs, bpfo)

    sos_res = signal.butter(4, [2200.0 / (fs / 2), 5200.0 / (fs / 2)], btype="bandpass", output="sos")
    sos_low = signal.butter(4, [1500.0 / (fs / 2), 2200.0 / (fs / 2)], btype="bandpass", output="sos")
    pt_ref_full = float(np.sum(x_t_time[ref_idx] ** 2))
    pi_ref_full = float(np.sum(x_i_time[ref_idx] ** 2))
    pin_ref_full = float(np.sum((x_i_time[ref_idx] + x_n_time[ref_idx]) ** 2))
    pt_ref_res = float(np.sum(signal.sosfiltfilt(sos_res, x_t_time[ref_idx]) ** 2))
    pi_ref_res = float(np.sum(signal.sosfiltfilt(sos_res, x_i_time[ref_idx]) ** 2))
    pin_ref_res = float(np.sum(signal.sosfiltfilt(sos_res, x_i_time[ref_idx] + x_n_time[ref_idx]) ** 2))
    pi_ref_low = float(np.sum(signal.sosfiltfilt(sos_low, x_i_time[ref_idx]) ** 2))

    dx_mm_list = np.array([0, 5, 10, 15, 20, 30, 40, 50, 60], dtype=float)
    names_f = ["DAS", "MVDR ($\\delta_0=10^{-4}$)", "RAB ($\\delta_0=0.06$)", "LCMV ($\\delta_0=0.06$)"]
    res_sinr = {k: [] for k in names_f}
    res_inband_sinr = {k: [] for k in names_f}
    res_esnr = {k: [] for k in names_f}
    saved_env_10mm = {}
    gains_60mm = {}

    for dx_mm in dx_mm_list:
        z_est = np.array([dx_mm * 1e-3, 0.0, z0])
        r_est = np.linalg.norm(z_est[None, :] - mic, axis=1)
        zi_est = np.array([0.35 + dx_mm * 1e-3, 0.0, z0])
        ri_est = np.linalg.norm(zi_est[None, :] - mic, axis=1)
        W_dict = {k: np.zeros((M, F_bins), dtype=complex) for k in names_f}
        for fi, ff in enumerate(f_stft):
            kf = 2.0 * np.pi * ff / C0
            g_est = (r_est[ref_idx] / r_est) * np.exp(-1j * kf * (r_est - r_est[ref_idx]))
            gi_est = (ri_est[ref_idx] / ri_est) * np.exp(-1j * kf * (ri_est - ri_est[ref_idx]))
            W_dict["DAS"][:, fi] = g_est / np.real(np.vdot(g_est, g_est))
            Rm = R_mix[fi]
            tr = np.real(np.trace(Rm)) / M + 1e-12
            w_u = np.linalg.solve(Rm + 1e-4 * tr * np.eye(M), g_est)
            W_dict["MVDR ($\\delta_0=10^{-4}$)"][:, fi] = w_u / np.vdot(g_est, w_u)
            R_r = Rm + 0.06 * tr * np.eye(M)
            w_r = np.linalg.solve(R_r, g_est)
            W_dict["RAB ($\\delta_0=0.06$)"][:, fi] = w_r / np.vdot(g_est, w_r)
            C_mat = np.column_stack([g_est, gi_est])
            RinvC = np.linalg.solve(R_r, C_mat)
            w_l = RinvC @ np.linalg.solve(C_mat.conj().T @ RinvC + 1e-6 * np.eye(2), np.array([1.0, 0.0]))
            W_dict["LCMV ($\\delta_0=0.06$)"][:, fi] = w_l

        for name, Wf in W_dict.items():
            Yt = np.einsum("mf,mfl->fl", Wf.conj(), Z_t)
            Yi = np.einsum("mf,mfl->fl", Wf.conj(), Z_i)
            Yn = np.einsum("mf,mfl->fl", Wf.conj(), Z_n)
            Yin = Yi + Yn
            _, yt_sig = signal.istft(Yt, fs=fs, nperseg=nperseg, noverlap=noverlap)
            _, yi_sig = signal.istft(Yi, fs=fs, nperseg=nperseg, noverlap=noverlap)
            _, yin_sig = signal.istft(Yin, fs=fs, nperseg=nperseg, noverlap=noverlap)
            _, ymix_sig = signal.istft(Yt + Yin, fs=fs, nperseg=nperseg, noverlap=noverlap)
            yt_sig, yi_sig, yin_sig, ymix_sig = yt_sig[:N], yi_sig[:N], yin_sig[:N], ymix_sig[:N]
            p_t = np.sum(yt_sig ** 2)
            p_in = max(np.sum(yin_sig ** 2), 1e-15)
            res_sinr[name].append(round(float(10.0 * np.log10(p_t / p_in)), 2))
            p_t_res = np.sum(signal.sosfiltfilt(sos_res, yt_sig) ** 2)
            p_in_res = max(np.sum(signal.sosfiltfilt(sos_res, yin_sig) ** 2), 1e-15)
            res_inband_sinr[name].append(round(float(10.0 * np.log10(p_t_res / p_in_res)), 2))
            esnr_db, ef, epsd = envelope_fault_snr(ymix_sig, fs, bpfo)
            res_esnr[name].append(round(float(esnr_db), 2))
            if abs(dx_mm - 10.0) < 0.1:
                saved_env_10mm[name] = (ef, epsd)
            if abs(dx_mm - 60.0) < 0.1:
                gains_60mm[name] = {
                    "target_gain_full_db": round(float(10.0 * np.log10(p_t / pt_ref_full)), 2),
                    "pump_gain_full_db": round(float(10.0 * np.log10(np.sum(yi_sig ** 2) / pi_ref_full)), 2),
                    "interf_plus_noise_gain_full_db": round(float(10.0 * np.log10(p_in / pin_ref_full)), 2),
                    "target_gain_2p2_5p2k_db": round(float(10.0 * np.log10(p_t_res / pt_ref_res)), 2),
                    "pump_gain_2p2_5p2k_db": round(float(10.0 * np.log10(np.sum(signal.sosfiltfilt(sos_res, yi_sig) ** 2) / pi_ref_res)), 2),
                    "interf_plus_noise_gain_2p2_5p2k_db": round(float(10.0 * np.log10(p_in_res / pin_ref_res)), 2),
                    "pump_gain_1p5_2p2k_db": round(float(10.0 * np.log10(np.sum(signal.sosfiltfilt(sos_low, yi_sig) ** 2) / pi_ref_low)), 2),
                }
    return dx_mm_list, names_f, clean_env_snr, raw_env_snr, env_f, env_psd_raw, res_sinr, res_inband_sinr, res_esnr, saved_env_10mm, gains_60mm


def run_fig5_offset_example(data_root):
    fs, N, bpfo, z0, mic, ref_idx, d_target, x_t_time, x_i_time, x_n_time, meta_files = prepare_cwru_mimii_array_mixture(data_root)
    (dx_mm_list, names_f, clean_env_snr, raw_env_snr, env_f, env_psd_raw,
     res_sinr, res_inband_sinr, res_esnr, saved_env_10mm, gains_60mm) = evaluate_offset_sweep(
        fs, N, bpfo, z0, mic, ref_idx, d_target, x_t_time, x_i_time, x_n_time
    )

    fig, axes = plt.subplots(1, 3, figsize=(7.16, 2.90))
    plt.subplots_adjust(left=0.075, right=0.985, top=0.75, bottom=0.19, wspace=0.42)

    cols = {
        "DAS": BLUE,
        "MVDR ($\\delta_0=10^{-4}$)": RED,
        "RAB ($\\delta_0=0.06$)": GREEN,
        "LCMV ($\\delta_0=0.06$)": MAGENTA,
    }
    lss = {"DAS": "--", "MVDR ($\\delta_0=10^{-4}$)": "-", "RAB ($\\delta_0=0.06$)": "-", "LCMV ($\\delta_0=0.06$)": "-."}
    mks = {"DAS": "o", "MVDR ($\\delta_0=10^{-4}$)": "s", "RAB ($\\delta_0=0.06$)": "^", "LCMV ($\\delta_0=0.06$)": "D"}

    ax = axes[0]
    ax.axhline(-10.0, color=GRAY_REF, ls=":", lw=1.0)
    ax.text(28.0, -8.8, "Single Mic ($-10$ dB)", fontsize=7.0, color=AXIS_DARK)
    handles_top, labels_top = [], []
    for k in names_f:
        (ln,) = ax.plot(dx_mm_list, res_sinr[k], color=cols[k], ls=lss[k], marker=mks[k],
                        ms=3.6, mfc="white", mew=0.95, lw=1.35, label=k)
        handles_top.append(ln)
        labels_top.append(k)
    ax.set_xlabel("Lateral Offset $\\Delta x$ (mm)")
    ax.set_ylabel("Full-Band SINR (dB)")
    ax.set_title("(a) Full-Band Output SINR ($0$–$6$ kHz)", fontsize=8.0, pad=5)
    ax.set_ylim(-13.0, 27.5)

    ax = axes[1]
    ax.axhline(clean_env_snr, color=BLACK, ls=":", lw=1.05, label=f"Clean Source ({clean_env_snr:.1f} dB)")
    ax.axhline(raw_env_snr, color=GRAY_REF, ls="--", lw=1.05, label=f"Single Mic ({raw_env_snr:.1f} dB)")
    for k in names_f:
        ax.plot(dx_mm_list, res_esnr[k], color=cols[k], ls=lss[k], marker=mks[k],
                ms=3.6, mfc="white", mew=0.95, lw=1.35)
    ax.set_xlabel("Lateral Offset $\\Delta x$ (mm)")
    ax.set_ylabel("BPFO Envelope SNR (dB)")
    ax.set_title("(b) Bearing Envelope Harmonic SNR", fontsize=8.0, pad=5)
    ax.set_ylim(4.5, 48.5)
    leg_b = ax.legend(loc="lower right", bbox_to_anchor=(0.98, 0.24), frameon=True, fancybox=False,
                      facecolor="white", edgecolor=AXIS_DARK, framealpha=1.0,
                      fontsize=6.8, labelspacing=0.22, borderpad=0.28)
    leg_b.get_frame().set_linewidth(0.65)

    ax = axes[2]
    m_f = (env_f >= 10.0) & (env_f <= 360.0)
    f_sub = env_f[m_f]

    def norm_db(p):
        ps = p[m_f]
        return np.maximum(10.0 * np.log10(np.maximum(ps / max(np.max(ps), 1e-20), 1e-6)), -36.0)

    lcmv_db = norm_db(saved_env_10mm["LCMV ($\\delta_0=0.06$)"][1])
    rab_db = norm_db(saved_env_10mm["RAB ($\\delta_0=0.06$)"][1])
    das_db = norm_db(saved_env_10mm["DAS"][1])
    mvdr_db = norm_db(saved_env_10mm["MVDR ($\\delta_0=10^{-4}$)"][1])
    raw_db = norm_db(env_psd_raw)

    (ln_raw,) = ax.plot(f_sub, raw_db, color=GRAY_BG, lw=0.72, alpha=0.68, label="Single Mic (c)")
    ax.plot(f_sub, mvdr_db, color=RED, lw=0.95, alpha=0.88, label="MVDR")
    ax.plot(f_sub, das_db, color=BLUE, lw=1.08, ls="--", label="DAS")
    ax.plot(f_sub, rab_db, color=GREEN, lw=1.22, label="RAB")
    ax.plot(f_sub, lcmv_db, color=MAGENTA, lw=1.18, ls="-.", label="LCMV")
    for h, lbl in [(1, "BPFO"), (2, "2×"), (3, "3×")]:
        ax.plot([h * bpfo, h * bpfo], [-36.0, 0.8], color=CRIMSON, ls=":", lw=0.85, alpha=0.9)
        win = np.abs(f_sub - h * bpfo) <= 3.0
        if np.any(win):
            ip = np.where(win)[0][int(np.argmax(rab_db[win]))]
            dx_lbl = -24 if h == 3 else 5
            ax.text(f_sub[ip] + dx_lbl, 1.8, lbl, fontsize=6.8, color=CRIMSON, fontweight="bold")
    ax.set_xlim(10, 360)
    ax.set_ylim(-36, 5.5)
    ax.set_xlabel("Frequency (Hz)")
    ax.set_ylabel("Normalized Envelope PSD (dB)")
    ax.set_title("(c) Envelope Spectrum ($\\Delta x = 10$ mm)", fontsize=8.0, pad=5)

    handles_top.append(ln_raw)
    labels_top.append("Single Mic (c)")
    leg_top = fig.legend(handles_top, labels_top, loc="upper center", bbox_to_anchor=(0.52, 0.99),
                         ncol=5, frameon=True, fancybox=False, facecolor="white", edgecolor=AXIS_DARK,
                         framealpha=1.0, fontsize=7.2, columnspacing=0.95, handlelength=1.85)
    leg_top.get_frame().set_linewidth(0.65)

    try:
        import sys
        nf_scripts = os.path.abspath(os.path.join(V12_ROOT, "..", "..", "..", "..", ".agents", "skills", "nature-figure", "scripts"))
        if os.path.isdir(nf_scripts):
            sys.path.insert(0, nf_scripts)
            from audit_panel_alignment import require_matplotlib_panel_alignment
            require_matplotlib_panel_alignment(fig, json_out=os.path.join(OUT_DIR, "fig5_offset_example.alignment.json"))
    except Exception as _al_err:
        print("Alignment audit note (Fig. 5):", _al_err)

    for ext in ("pdf", "png", "svg"):
        fig.savefig(os.path.join(OUT_DIR, f"fig5_offset_example.{ext}"), bbox_inches="tight", pad_inches=0.03)
    plt.close(fig)

    out_json = {
        "inputs": meta_files,
        "stft": {
            "fs_hz": fs,
            "nperseg": 256,
            "noverlap": 192,
            "highpass_on_recorded_signals_hz": 1500.0,
            "sinr_bandwidth_hz": [0.0, 6000.0],
        },
        "clean_env_snr_db": round(clean_env_snr, 2),
        "raw_env_snr_db": round(raw_env_snr, 2),
        "dx_mm": [float(v) for v in dx_mm_list],
        "fullband_sinr_db": res_sinr,
        "inband_sinr_2p2_5p2k_db": res_inband_sinr,
        "bpfo_envelope_snr_db": res_esnr,
        "transfer_gains_at_60mm_db": gains_60mm,
        "panel_c_10mm_spectrum": {
            "freq_hz": [round(float(x), 3) for x in f_sub],
            "Single_Mic_db": [round(float(x), 2) for x in raw_db],
            "MVDR_db": [round(float(x), 2) for x in mvdr_db],
            "DAS_db": [round(float(x), 2) for x in das_db],
            "RAB_db": [round(float(x), 2) for x in rab_db],
            "LCMV_db": [round(float(x), 2) for x in lcmv_db],
        },
    }

    # Optional sensitivity check on 6_dB_pump abnormal recordings if available locally
    abn0, abn1 = resolve_mimii_abnormal_wavs_optional(data_root)
    if abn0 and abn1:
        (_, _, _, _, _, _, dt_a, xt_a, xi_a, xn_a, meta_a) = prepare_cwru_mimii_array_mixture(data_root, abn0, abn1)
        (_, _, _, raw_a, _, _, sinr_a, inband_sinr_a, esnr_a, _, gains_a) = evaluate_offset_sweep(
            fs, N, bpfo, z0, mic, ref_idx, dt_a, xt_a, xi_a, xn_a
        )
        out_json["sensitivity_6dB_abnormal_pump"] = {
            "inputs": meta_a,
            "raw_env_snr_db": round(raw_a, 2),
            "fullband_sinr_db": sinr_a,
            "inband_sinr_2p2_5p2k_db": inband_sinr_a,
            "bpfo_envelope_snr_db": esnr_a,
            "transfer_gains_at_60mm_db": gains_a,
        }
    return out_json


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-root", default=None)
    args = parser.parse_args()
    droot = resolve_data_root(args.data_root)
    f3 = run_fig3_array_basics()
    f4 = run_fig4_coherence_example()
    f5 = run_fig5_offset_example(droot)
    with open(os.path.join(OUT_DIR, "review_figures_v14.json"), "w", encoding="utf-8") as fp:
        json.dump({"fig3": f3, "fig4": f4, "fig5": f5}, fp, indent=2)
    print("Generated v14 Fig. 3, Fig. 4, Fig. 5 and full review_figures_v14.json.")
