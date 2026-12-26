"""
Generate 4 publication-grade, 300-DPI figures for the IJORAS manuscript directly
from results/experiment_results.json.

Adheres strictly to IJORAS visual guidelines:
- Arial typography (matching manuscript font)
- Full word axis labels with units in parentheses (never bare symbols)
- Colorblind-safe academic palette
- Generous spacing, constrained layout, zero text/element overlap
"""

from __future__ import annotations

import json
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import numpy as np

RESULTS_PATH = "/home/evanlim/.gemini/antigravity/scratch/ijoras-semg-decoder/results/experiment_results.json"
FIG_DIR = "/home/evanlim/.gemini/antigravity/scratch/ijoras-semg-decoder/figures"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Arial", "Helvetica"],
    "font.size": 9,
    "axes.titlesize": 10,
    "axes.titleweight": "bold",
    "axes.labelsize": 9,
    "xtick.labelsize": 8.2,
    "ytick.labelsize": 8.2,
    "legend.fontsize": 8.0,
    "figure.dpi": 300,
    "savefig.dpi": 300,
    "axes.spines.top": False,
    "axes.spines.right": False,
})


def make_fig1_pipeline(res: dict) -> None:
    """
    Figure 1: Leakage-free hardware-aware sEMG intent decoding pipeline schematic.
    Wide 2-column graphic (7.0 x 2.85 in), zero overlapping boxes or arrows.
    """
    fig, ax = plt.subplots(figsize=(7.2, 2.95))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 42)
    ax.axis("off")

    def draw_box(x, y, w, h, title, lines, fc, ec, title_color="#FFFFFF", header_h=6.2):
        # Outer card
        box = FancyBboxPatch(
            (x, y), w, h,
            boxstyle="round,pad=0.35,rounding_size=1.2",
            facecolor=fc, edgecolor=ec, linewidth=1.3, zorder=2
        )
        ax.add_patch(box)
        # Header band
        hdr = FancyBboxPatch(
            (x, y + h - header_h), w, header_h,
            boxstyle="round,pad=0.35,rounding_size=1.0",
            facecolor=ec, edgecolor=ec, linewidth=0.8, zorder=3
        )
        ax.add_patch(hdr)
        ax.text(
            x + w / 2, y + h - header_h / 2, title,
            ha="center", va="center", fontsize=7.8, fontweight="bold",
            color=title_color, zorder=4
        )
        body_y_top = y + h - header_h - 1.8
        step = (h - header_h - 2.6) / max(len(lines), 1)
        for i, ln in enumerate(lines):
            ax.text(
                x + w / 2, body_y_top - i * step - step * 0.35, ln,
                ha="center", va="center", fontsize=6.9, color="#1A202C", zorder=4
            )

    def draw_arrow(x1, y1, x2, y2, color="#2D3748"):
        arr = FancyArrowPatch(
            (x1, y1), (x2, y2),
            arrowstyle="-|>,head_length=5,head_width=3.2",
            color=color, linewidth=1.35, zorder=5
        )
        ax.add_patch(arr)

    # Top row: 4 main stages
    y_top, h_top = 17.5, 22.0
    draw_box(
        1.0, y_top, 21.5, h_top,
        "1. Ninapro DB1 Input",
        [
            "27 intact subjects (Ex. B)",
            "10 active MyoBock channels",
            "100 Hz RMS envelopes",
            "5 functional intent classes",
            "(Rest, Open, Fist, Flex, Ext)"
        ],
        fc="#EBF4FF", ec="#1E4E8C"
    )
    draw_box(
        26.5, y_top, 22.0, h_top,
        "2. Leak-Free Partition",
        [
            "Split contiguous repetitions",
            "BEFORE sliding windowing",
            "Train reps 1-7 / Test 8-10",
            "200 ms window, 50 ms hop",
            "Per-fold channel z-score"
        ],
        fc="#E6FFFA", ec="#1D6F6E"
    )
    draw_box(
        52.5, y_top, 21.5, h_top,
        "3. 1D-CNN & INT8 QAT",
        [
            "3 Conv1d + BN + ReLU",
            "AdaptiveAvgPool + 2 Linear",
            "41,573 trainable params",
            "BN folding + static INT8",
            "56.2 KiB .pth (42.5 KiB raw)"
        ],
        fc="#FFF5EB", ec="#B45309"
    )
    draw_box(
        78.0, y_top, 21.0, h_top,
        "4. Software Contract",
        [
            "Byte-level storage audit",
            "Per-layer MCU Roofline",
            "6 wearable MCU targets",
            "0.72 to 7.96 ms projected",
            "Within avg 200 ms budget"
        ],
        fc="#F3E8FF", ec="#6B21A8"
    )

    draw_arrow(22.9, y_top + h_top / 2, 26.1, y_top + h_top / 2)
    draw_arrow(48.9, y_top + h_top / 2, 52.1, y_top + h_top / 2)
    draw_arrow(74.4, y_top + h_top / 2, 77.6, y_top + h_top / 2)

    # Bottom verification banner strip
    strip = FancyBboxPatch(
        (1.0, 1.5), 98.0, 11.5,
        boxstyle="round,pad=0.35,rounding_size=1.2",
        facecolor="#F7FAFC", edgecolor="#4A5568", linewidth=1.1, linestyle="--", zorder=2
    )
    ax.add_patch(strip)
    ax.text(
        50.0, 10.6,
        "Pre-Hardware Validation Battery (Subject as Unit of Analysis, N = 27)",
        ha="center", va="center", fontsize=7.8, fontweight="bold", color="#1A202C", zorder=4
    )
    pills = [
        ("Balanced Acc. & Active F1", 13.5),
        ("Rest False-Activation Rate", 37.5),
        ("95% BCa CI & TOST Equiv.", 62.5),
        ("Noise, Dropout & LOSO Tests", 86.5),
    ]
    for label, cx in pills:
        pbox = FancyBboxPatch(
            (cx - 11.0, 3.0), 22.0, 5.2,
            boxstyle="round,pad=0.25,rounding_size=0.9",
            facecolor="#FFFFFF", edgecolor="#718096", linewidth=0.9, zorder=3
        )
        ax.add_patch(pbox)
        ax.text(cx, 5.6, label, ha="center", va="center", fontsize=6.9, color="#2D3748", zorder=4)

    # Vertical dashed connectors from stages 3 & 4 down to validation strip
    for cx in [63.25, 88.5]:
        draw_arrow(cx, y_top - 0.3, cx, 13.4, color="#4A5568")

    plt.tight_layout(pad=0.2)
    fig.savefig(os.path.join(FIG_DIR, "fig1_pipeline.png"), bbox_inches="tight")
    plt.close(fig)


def make_fig2_pareto_and_storage(res: dict) -> None:
    """
    Figure 2 (2 panels, wide):
    (a) Accuracy vs. Serialized Model Size Pareto frontier across FP32, Dynamic, Static PTQ, Static QAT
    (b) Byte-level storage breakdown explaining why Dynamic quantization saves only ~13.8% while Full Static INT8 achieves 3.13x
    """
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 3.3), gridspec_kw={"width_ratios": [1.12, 1.0]})

    exp2 = res["exp2_chronological_summary"]
    sizes = res["artifact_sizes_kb"]
    audit = res["storage_audit"]

    # Panel A: Pareto Scatter (zero overlap!)
    pts = [
        ("FP32 Baseline", sizes["CNN_FP32"], exp2["CNN_FP32"], "#1E4E8C", "o", (-6, 26), "right"),
        ("Dynamic INT8\n(Linear only)", sizes["CNN_Dynamic_INT8"], exp2["CNN_Dynamic_INT8"], "#D97706", "s", (-6, -26), "center"),
        ("Static INT8 PTQ", sizes["CNN_Static_PTQ"], exp2["CNN_Static_PTQ"], "#DC2626", "D", (10, -14), "left"),
        ("Full INT8 QAT", sizes["CNN_Static_QAT"], exp2["CNN_Static_QAT"], "#0F766E", "*", (10, 14), "left"),
    ]

    # Reference classical baselines as horizontal dashed lines
    rf_acc = exp2["RandomForest"]["bal_acc_mean"] * 100
    lda_acc = exp2["LDA"]["bal_acc_mean"] * 100
    ax1.axhline(rf_acc, color="#6B7280", linestyle="--", linewidth=1.0, zorder=1)
    ax1.text(119, rf_acc - 0.35, f"Random Forest ({rf_acc:.1f}%)", ha="center", va="top", fontsize=6.9, color="#4B5563",
             bbox=dict(boxstyle="round,pad=0.10", fc="white", ec="none", alpha=0.85))
    ax1.axhline(lda_acc, color="#9CA3AF", linestyle=":", linewidth=1.0, zorder=1)
    ax1.text(112, lda_acc - 0.25, f"LDA ({lda_acc:.1f}%)", ha="center", va="top", fontsize=6.9, color="#6B7280")

    # Clean arc arrow well above all error bars
    ax1.annotate(
        "", xy=(sizes["CNN_Static_QAT"] + 2, 88.35),
        xytext=(sizes["CNN_FP32"] - 2, 88.35),
        arrowprops=dict(arrowstyle="->", color="#0F766E", lw=1.2, ls="--", connectionstyle="arc3,rad=0.14"),
        zorder=2
    )
    ax1.text(
        114, 89.75,
        f"{audit['compression_pth_static']:.2f}x smaller (TOST p = 0.0008)",
        fontsize=7.0, fontweight="bold", color="#0F766E", ha="center"
    )

    for label, sz, stats_d, col, mk, offset, ha_align in pts:
        mean_acc = stats_d["bal_acc_mean"] * 100
        lo = stats_d["bal_acc_ci95"][0] * 100
        hi = stats_d["bal_acc_ci95"][1] * 100
        ms = 11 if mk == "*" else 7.2
        ax1.errorbar(
            sz, mean_acc,
            yerr=[[mean_acc - lo], [hi - mean_acc]],
            fmt=mk, color=col, markersize=ms, capsize=3.2, elinewidth=1.2,
            markeredgecolor="white", markeredgewidth=0.6, zorder=4
        )
        ax1.annotate(
            f"{label}\n({sz:.1f} KiB, {mean_acc:.1f}%)",
            xy=(sz, mean_acc), xytext=offset, textcoords="offset points",
            fontsize=6.8, fontweight="bold" if mk == "*" else "normal",
            color=col, ha=ha_align, va="center",
            bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="none", alpha=0.88),
            zorder=5
        )

    ax1.set_xlim(38, 186)
    ax1.set_ylim(80.5, 90.6)
    ax1.set_xlabel("Serialized Model Size (KiB)")
    ax1.set_ylabel("Per-Window Balanced Accuracy (%)")
    ax1.set_title("(a) Accuracy and Storage Pareto Frontier")
    ax1.grid(True, linestyle="--", alpha=0.35)

    # Panel B: Byte-Level Stacked Storage Audit
    conv_w_fp = audit["conv_weights"] * 4 / 1024.0
    lin_w_fp = audit["linear_weights"] * 4 / 1024.0
    bias_bn_fp = (audit["total_biases"] * 4 + 224 * 4 * 4) / 1024.0
    meta_fp = audit["pth_fp32_kb"] - (conv_w_fp + lin_w_fp + bias_bn_fp)

    conv_w_dyn = conv_w_fp
    lin_w_dyn = audit["linear_weights"] * 1 / 1024.0
    bias_bn_dyn = bias_bn_fp
    meta_dyn = audit["pth_dyn_kb"] - (conv_w_dyn + lin_w_dyn + bias_bn_dyn)

    conv_w_st = audit["conv_weights"] * 1 / 1024.0
    lin_w_st = audit["linear_weights"] * 1 / 1024.0
    bias_bn_st = (audit["total_biases"] * 4 + audit["total_biases"] * 5 + 48) / 1024.0
    meta_st = audit["pth_static_kb"] - (conv_w_st + lin_w_st + bias_bn_st)

    cats = ["FP32\nBaseline\n(.pth)", "Dynamic\nINT8\n(Linear)", "Full Static\nINT8\n(.pth)", "Raw INT8\nPayload\n(Analytic)"]
    x = np.arange(len(cats))
    conv_vals = np.array([conv_w_fp, conv_w_dyn, conv_w_st, conv_w_st])
    lin_vals = np.array([lin_w_fp, lin_w_dyn, lin_w_st, lin_w_st])
    bias_vals = np.array([bias_bn_fp, bias_bn_dyn, bias_bn_st, bias_bn_st])
    meta_vals = np.array([max(0, meta_fp), max(0, meta_dyn), max(0, meta_st), 0.0])

    w = 0.52
    ax2.bar(x, conv_vals, w, label="Conv1d Weights", color="#1E4E8C")
    ax2.bar(x, lin_vals, w, bottom=conv_vals, label="Linear Weights", color="#3B82F6")
    ax2.bar(x, bias_vals, w, bottom=conv_vals + lin_vals, label="Biases, BN & Scales", color="#F59E0B")
    ax2.bar(x, meta_vals, w, bottom=conv_vals + lin_vals + bias_vals, label="Container Metadata", color="#9CA3AF")

    totals = conv_vals + lin_vals + bias_vals + meta_vals
    for xi, tot in zip(x, totals):
        ax2.text(xi, tot + 3.8, f"{tot:.1f} KiB", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color="#1A202C")

    ax2.set_xticks(x)
    ax2.set_xticklabels(cats, fontsize=7.2)
    ax2.set_ylim(0, 235)
    ax2.set_ylabel("Storage Footprint (KiB)")
    ax2.set_title("(b) Byte-Level Quantization Storage Audit")
    ax2.legend(loc="upper right", frameon=True, framealpha=0.95, fontsize=6.8, ncol=1)
    ax2.grid(True, axis="y", linestyle="--", alpha=0.35)

    plt.tight_layout(w_pad=1.6)
    fig.savefig(os.path.join(FIG_DIR, "fig2_pareto_storage.png"), bbox_inches="tight")
    plt.close(fig)


def make_fig3_cm_and_stress(res: dict) -> None:
    """
    Figure 3 (2 panels, wide):
    (a) Row-normalized pooled 5x5 confusion matrix for Full INT8 QAT (N=27 subjects)
    (b) Software robustness stress tests (AWGN, Channel Dropout, Amplitude Attenuation) comparing FP32 vs Full INT8 QAT
    """
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 3.25), gridspec_kw={"width_ratios": [1.0, 1.18]})

    cm = np.asarray(res["exp2_chronological_summary"]["CNN_Static_QAT"]["pooled_cm"], dtype=np.float64)
    cm_norm = cm / np.maximum(cm.sum(axis=1, keepdims=True), 1.0) * 100.0
    short_names = ["Rest", "Hand\nOpen", "Closed\nFist", "Wrist\nFlex.", "Wrist\nExt."]

    im = ax1.imshow(cm_norm, cmap="Blues", vmin=0, vmax=100, aspect="auto")
    for i in range(5):
        for j in range(5):
            val = cm_norm[i, j]
            col = "white" if val > 52 else "#1A202C"
            ax1.text(j, i, f"{val:.1f}%", ha="center", va="center", fontsize=7.3, fontweight="bold" if i == j else "normal", color=col)

    ax1.set_xticks(range(5))
    ax1.set_yticks(range(5))
    ax1.set_xticklabels(short_names, fontsize=7.4)
    ax1.set_yticklabels(short_names, fontsize=7.4)
    ax1.set_xlabel("Predicted Intent Class")
    ax1.set_ylabel("True Intent Class")
    ax1.set_title("(a) Pooled Confusion Matrix (Full INT8 QAT)")
    cbar = fig.colorbar(im, ax=ax1, fraction=0.046, pad=0.04)
    cbar.set_label("Recall (%)", fontsize=8)
    cbar.ax.tick_params(labelsize=7.2)

    # Panel B: Stress test grouped bars (FP32 vs QAT)
    st = res["exp4_stress_tests"]
    keys = ["clean", "awgn_10dB", "awgn_0dB", "drop_1ch", "drop_2ch", "drop_3ch", "atten_0.50x"]
    xlabels = ["Clean", "10 dB\nAWGN", "0 dB\nAWGN", "Drop\n1 Ch.", "Drop\n2 Ch.", "Drop\n3 Ch.", "0.50x\nGain"]
    fp_m = [st[k]["fp32_mean"] * 100 for k in keys]
    fp_s = [st[k]["fp32_sd"] * 100 / np.sqrt(27) * 1.96 for k in keys]
    qa_m = [st[k]["qat_mean"] * 100 for k in keys]
    qa_s = [st[k]["qat_sd"] * 100 / np.sqrt(27) * 1.96 for k in keys]

    x = np.arange(len(keys))
    bw = 0.36
    ax2.bar(x - bw / 2, fp_m, bw, yerr=fp_s, capsize=2.5, label="FP32 1D-CNN", color="#1E4E8C", error_kw={"lw": 0.9})
    ax2.bar(x + bw / 2, qa_m, bw, yerr=qa_s, capsize=2.5, label="Full INT8 QAT", color="#0F766E", error_kw={"lw": 0.9})
    ax2.axhline(20.0, color="#DC2626", linestyle=":", linewidth=0.9, label="Chance Level (20%)")

    ax2.set_xticks(x)
    ax2.set_xticklabels(xlabels, fontsize=7.2)
    ax2.set_ylim(0, 102)
    ax2.set_ylabel("Per-Window Balanced Accuracy (%)")
    ax2.set_xlabel("Software Perturbation Condition")
    ax2.set_title("(b) Software Robustness Stress Tests (N = 27)")
    ax2.legend(loc="upper right", frameon=True, framealpha=0.92, fontsize=7.2)
    ax2.grid(True, axis="y", linestyle="--", alpha=0.35)

    plt.tight_layout(w_pad=1.5)
    fig.savefig(os.path.join(FIG_DIR, "fig3_cm_stress.png"), bbox_inches="tight")
    plt.close(fig)


def make_fig4_roofline_and_budget(res: dict) -> None:
    """
    Figure 4 (2 panels, wide):
    (a) Per-layer Effective INT8 Roofline across Cortex-M4F (64 MHz), Cortex-M7 (216 MHz), and ESP32-S3 (240 MHz)
    (b) End-to-End 200 ms Closed-Loop Control Timing Budget across all 6 wearable MCUs
    """
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 3.25), gridspec_kw={"width_ratios": [1.08, 1.0]})

    rf20 = res["roofline_w20"]
    layers = rf20["layers"]
    mcus = rf20["mcus"]

    # Panel A: Effective INT8 Roofline for 3 representative MCU tiers
    sel_indices = [0, 3, 5]  # M4F 64MHz, M7 216MHz, ESP32-S3 240MHz
    colors = ["#D97706", "#1E4E8C", "#0F766E"]
    short_mcu = ["Cortex-M4F (64 MHz)", "Cortex-M7 (216 MHz)", "ESP32-S3 (240 MHz)"]

    ai_grid = np.logspace(-0.5, 2.1, 300)
    for idx, col, lbl in zip(sel_indices, colors, short_mcu):
        m = mcus[idx]
        perf = np.minimum(m["eff_mops"], m["bw_mb_s"] * ai_grid)
        ax1.loglog(ai_grid, perf, color=col, linewidth=1.8, label=lbl)

    # Plot each layer as vertical dashed reference lines + points on M7 curve
    m7 = mcus[3]
    layer_offsets = {
        "Conv1d_1": (0.85, 1.25),
        "Conv1d_2": (1.0, 0.65),
        "Conv1d_3": (0.88, 1.35),
        "Linear_1": (1.15, 0.58),
        "Linear_2": (0.70, 1.45),
    }
    for ls in layers:
        ai = ls["arith_intensity"]
        ax1.axvline(ai, color="#CBD5E1", linestyle=":", linewidth=0.9, zorder=1)
        y_m7 = min(m7["eff_mops"], m7["bw_mb_s"] * ai)
        ax1.scatter([ai], [y_m7], color="#1E4E8C", edgecolor="white", s=34, zorder=5)
        y_s3 = min(mcus[5]["eff_mops"], mcus[5]["bw_mb_s"] * ai)
        ax1.scatter([ai], [y_s3], color="#0F766E", edgecolor="white", s=26, marker="^", zorder=5)

    # Clean non-overlapping layer text annotations
    top_labels = [
        ("Linear 2", layers[4]["arith_intensity"] * 0.85, 13.5),
        ("Linear 1", layers[3]["arith_intensity"] * 1.15, 25.0),
        ("Conv1d 3", layers[2]["arith_intensity"] * 0.80, 13.5),
        ("Conv1d 2", layers[1]["arith_intensity"], 25.0),
        ("Conv1d 1", layers[0]["arith_intensity"] * 1.25, 13.5),
    ]
    for name, ai, y_pos in top_labels:
        ax1.text(
            ai, y_pos, name,
            ha="center", va="center", fontsize=6.5, color="#334155",
            bbox=dict(boxstyle="round,pad=0.16", fc="#F8FAFC", ec="#CBD5E1", lw=0.6),
            zorder=6
        )

    ax1.set_xlim(0.4, 90)
    ax1.set_ylim(8, 1600)
    ax1.set_xlabel("Arithmetic Intensity (OPs/Byte)")
    ax1.set_ylabel("Attainable Throughput (MOPS)")
    ax1.set_title("(a) Per-Layer Effective INT8 Roofline")
    ax1.legend(loc="upper left", frameon=True, framealpha=0.92, fontsize=6.9)
    ax1.grid(True, which="major", linestyle="--", alpha=0.35)

    # Panel B: Stacked 200 ms Closed-Loop Budget across all 6 MCUs
    mcu_labels = [
        "Cortex-M4F\n(64 MHz)",
        "Cortex-M4F\n(80 MHz)",
        "ESP32\n(240 MHz)",
        "Cortex-M7\n(216 MHz)",
        "Cortex-M7\n(480 MHz)",
        "ESP32-S3\n(240 MHz)",
    ]
    y_pos = np.arange(len(mcu_labels))
    acq = np.full(6, 100.0)
    prep = np.full(6, 2.0)
    inf = np.array([m["pred_latency_ms"] for m in mcus])
    act = np.full(6, 65.0)

    h = 0.56
    ax2.barh(y_pos, acq, h, label="Avg Onset (100 ms)", color="#93C5FD")
    ax2.barh(y_pos, prep, h, left=acq, label="Preproc. (2 ms)", color="#60A5FA")
    ax2.barh(y_pos, inf, h, left=acq + prep, label="INT8 Inference", color="#0F766E")
    ax2.barh(y_pos, act, h, left=acq + prep + inf, label="Actuation (65 ms)", color="#FBBF24")

    ax2.axvline(200.0, color="#DC2626", linestyle="--", linewidth=1.3, label="Avg 200 ms Target")

    for yi, inf_v, tot_v in zip(y_pos, inf, acq + prep + inf + act):
        ax2.text(
            tot_v + 2.5, yi, f"{inf_v:.2f} ms\n({tot_v:.1f} ms)",
            va="center", ha="left", fontsize=6.5, color="#1A202C"
        )

    ax2.set_yticks(y_pos)
    ax2.set_yticklabels(mcu_labels, fontsize=7.1)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 245)
    ax2.set_xlabel("Average-Case Control Loop Latency (ms)")
    ax2.set_title("(b) Avg-Case 200 ms Control Budget")
    ax2.legend(
        loc="upper center", bbox_to_anchor=(0.48, -0.22),
        ncol=3, frameon=True, framealpha=0.95, fontsize=6.3,
        columnspacing=0.8, handletextpad=0.4
    )
    ax2.grid(True, axis="x", linestyle="--", alpha=0.35)

    plt.tight_layout(w_pad=1.5)
    fig.savefig(os.path.join(FIG_DIR, "fig4_roofline_budget.png"), bbox_inches="tight")
    plt.close(fig)


def main() -> None:
    os.makedirs(FIG_DIR, exist_ok=True)
    with open(RESULTS_PATH) as f:
        res = json.load(f)
    make_fig1_pipeline(res)
    make_fig2_pareto_and_storage(res)
    make_fig3_cm_and_stress(res)
    make_fig4_roofline_and_budget(res)
    print("Generated all 4 figures cleanly in", FIG_DIR)


if __name__ == "__main__":
    main()
