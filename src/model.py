"""
EMGDecoderCNN architecture, quantization wrappers (Dynamic Linear-only,
Full Static INT8 PTQ, Full INT8 QAT), byte-level storage auditor, and
per-layer effective INT8 Roofline latency/energy model.
"""

from __future__ import annotations

import copy
import os
import tempfile
import time
from typing import Dict, List, Tuple

import numpy as np
import torch
import torch.nn as nn


class EMGDecoderCNN(nn.Module):
    """
    Exact 3-block 1D CNN architecture from the original SYNAPSE prototype,
    augmented with QuantStub/DeQuantStub and BatchNorm folding support so
    that FP32, Dynamic Linear-only INT8, Full Static INT8 PTQ, and Full INT8
    QAT share identical layer dimensions (41,573 trainable parameters).
    """

    def __init__(self, n_channels: int = 10, n_classes: int = 5):
        super().__init__()
        self.quant = torch.ao.quantization.QuantStub()

        self.block1 = nn.Sequential(
            nn.Conv1d(n_channels, 32, kernel_size=5, padding=2),
            nn.BatchNorm1d(32),
            nn.ReLU(),
            nn.MaxPool1d(2),
            nn.Dropout(0.3),
        )

        self.block2 = nn.Sequential(
            nn.Conv1d(32, 64, kernel_size=3, padding=1),
            nn.BatchNorm1d(64),
            nn.ReLU(),
            nn.MaxPool1d(2),
            nn.Dropout(0.3),
        )

        self.block3 = nn.Sequential(
            nn.Conv1d(64, 128, kernel_size=3, padding=1),
            nn.BatchNorm1d(128),
            nn.ReLU(),
            nn.AdaptiveAvgPool1d(1),
        )

        self.classifier = nn.Sequential(
            nn.Flatten(),
            nn.Linear(128, 64),
            nn.ReLU(),
            nn.Dropout(0.5),
            nn.Linear(64, n_classes),
        )

        self.dequant = torch.ao.quantization.DeQuantStub()

    def forward(self, x: torch.Tensor) -> torch.Tensor:
        x = self.quant(x)
        x = self.block1(x)
        x = self.block2(x)
        x = self.block3(x)
        x = self.classifier(x)
        x = self.dequant(x)
        return x

    def fuse_model(self) -> None:
        """Fold BatchNorm1d and ReLU into Conv1d/Linear prior to static INT8."""
        torch.ao.quantization.fuse_modules(self.block1, ["0", "1", "2"], inplace=True)
        torch.ao.quantization.fuse_modules(self.block2, ["0", "1", "2"], inplace=True)
        torch.ao.quantization.fuse_modules(self.block3, ["0", "1", "2"], inplace=True)
        torch.ao.quantization.fuse_modules(self.classifier, ["1", "2"], inplace=True)


def quantize_dynamic_linear_only(model_fp32: EMGDecoderCNN) -> nn.Module:
    """
    Reproduce the original notebook's dynamic quantization call.
    PyTorch silently skips nn.Conv1d and quantizes only nn.Linear (~20.85% of weights).
    """
    m = copy.deepcopy(model_fp32).eval().cpu()
    return torch.ao.quantization.quantize_dynamic(
        m, {nn.Linear, nn.Conv1d}, dtype=torch.qint8
    )


def quantize_static_ptq(
    model_fp32: EMGDecoderCNN,
    calib_X: np.ndarray,
    backend: str = "fbgemm",
) -> nn.Module:
    """
    Full static INT8 Post-Training Quantization with BatchNorm folding,
    calibrated strictly on training-fold windows.
    """
    torch.backends.quantized.engine = backend
    m = copy.deepcopy(model_fp32).eval().cpu()
    m.fuse_model()
    m.qconfig = torch.ao.quantization.get_default_qconfig(backend)
    torch.ao.quantization.prepare(m, inplace=True)
    with torch.no_grad():
        # Run calibration in batches over training data
        n = len(calib_X)
        for i in range(0, n, 128):
            xb = torch.from_numpy(calib_X[i : i + 128])
            m(xb)
    torch.ao.quantization.convert(m, inplace=True)
    return m


def quantize_qat(
    model_fp32: EMGDecoderCNN,
    X_train: np.ndarray,
    y_train: np.ndarray,
    class_weights: np.ndarray | None = None,
    epochs: int = 12,
    lr: float = 3e-4,
    backend: str = "fbgemm",
    seed: int = 42,
) -> nn.Module:
    """
    Full INT8 Quantization-Aware Training initialized from converged FP32 weights,
    with BatchNorm folded and fake-quantization fine-tuning strictly on training data.
    """
    torch.manual_seed(seed)
    torch.backends.quantized.engine = backend
    m = copy.deepcopy(model_fp32).eval().cpu()
    m.fuse_model()
    m.train()
    m.qconfig = torch.ao.quantization.get_default_qat_qconfig(backend)
    torch.ao.quantization.prepare_qat(m, inplace=True)

    weight_t = torch.tensor(class_weights, dtype=torch.float32) if class_weights is not None else None
    criterion = nn.CrossEntropyLoss(weight=weight_t)
    optimizer = torch.optim.Adam(m.parameters(), lr=lr, weight_decay=1e-4)

    ds = torch.utils.data.TensorDataset(
        torch.from_numpy(X_train), torch.from_numpy(y_train)
    )
    loader = torch.utils.data.DataLoader(ds, batch_size=64, shuffle=True)

    for _ in range(epochs):
        m.train()
        for xb, yb in loader:
            optimizer.zero_grad()
            loss = criterion(m(xb), yb)
            loss.backward()
            optimizer.step()

    m.eval()
    torch.ao.quantization.convert(m, inplace=True)
    return m


def serialized_size_kb(model: nn.Module) -> float:
    with tempfile.NamedTemporaryFile(suffix=".pth", delete=False) as tf:
        p = tf.name
    try:
        torch.save(model.state_dict(), p)
        return os.path.getsize(p) / 1024.0
    finally:
        if os.path.exists(p):
            os.remove(p)


def measure_host_cpu_latency_ms(
    model: nn.Module, input_shape: Tuple[int, int, int] = (1, 10, 20), n_runs: int = 300
) -> float:
    model.eval()
    x = torch.randn(*input_shape)
    with torch.no_grad():
        for _ in range(30):
            _ = model(x)
        t0 = time.perf_counter()
        for _ in range(n_runs):
            _ = model(x)
        t1 = time.perf_counter()
    return ((t1 - t0) / n_runs) * 1000.0


def compute_storage_audit(
    fp32_pth_kb: float, dyn_pth_kb: float, static_pth_kb: float
) -> Dict:
    """
    Exact byte-level storage decomposition of EMGDecoderCNN matching Equation (1)
    and Equation (2).
    """
    layers = [
        {"name": "Conv1d_1 (10->32, k=5)", "type": "Conv1d", "n_w": 10 * 32 * 5, "n_b": 32, "n_bn": 32 * 4},
        {"name": "Conv1d_2 (32->64, k=3)", "type": "Conv1d", "n_w": 32 * 64 * 3, "n_b": 64, "n_bn": 64 * 4},
        {"name": "Conv1d_3 (64->128, k=3)", "type": "Conv1d", "n_w": 64 * 128 * 3, "n_b": 128, "n_bn": 128 * 4},
        {"name": "Linear_1 (128->64)", "type": "Linear", "n_w": 128 * 64, "n_b": 64, "n_bn": 0},
        {"name": "Linear_2 (64->5)", "type": "Linear", "n_w": 64 * 5, "n_b": 5, "n_bn": 0},
    ]

    total_w = sum(l["n_w"] for l in layers)
    conv_w = sum(l["n_w"] for l in layers if l["type"] == "Conv1d")
    lin_w = sum(l["n_w"] for l in layers if l["type"] == "Linear")
    total_b = sum(l["n_b"] for l in layers)
    total_bn_vals = sum(l["n_bn"] for l in layers)  # gamma, beta, running_mean, running_var
    trainable_params = total_w + total_b + (total_bn_vals // 2)  # BN has 2 trainable (gamma, beta)

    # Raw payload bytes (no serialization wrapper):
    # FP32 includes BN gamma/beta/running_mean/running_var (4*224=896 float32 = 3,584 B)
    raw_fp32_bytes = (total_w + total_b + total_bn_vals) * 4
    # Dynamic Linear-only keeps Conv1d + BN in FP32, Linear weights in INT8, biases FP32, + 2 per-tensor scales/zp (16 B)
    raw_dyn_bytes = (conv_w + total_b + total_bn_vals) * 4 + lin_w * 1 + 16
    # Full static INT8 (BN folded into Conv1d): ALL weights INT8 (1 B), biases INT32 (4 B),
    # per-channel scales (4 B) + zero-points (1 B) across all 293 output channels + 6 activation Q/DQ pairs (48 B)
    raw_static_bytes = total_w * 1 + total_b * 4 + total_b * 5 + 48

    # Implied quantized weight fraction f_q from measured PyTorch container sizes
    # M_schema_fp32 = measured fp32_pth_bytes - raw_fp32_bytes
    m_schema_fp32_kb = fp32_pth_kb - (raw_fp32_bytes / 1024.0)
    f_q_observed = (fp32_pth_kb - dyn_pth_kb) / (0.75 * (fp32_pth_kb - m_schema_fp32_kb))

    # TFLM FlatBuffer estimate (~4.5 KB FlatBuffer schema overhead over raw binary payload)
    tflm_schema_kb = 4.5

    return {
        "layers": layers,
        "total_weights": total_w,
        "conv_weights": conv_w,
        "linear_weights": lin_w,
        "conv_weight_fraction": conv_w / total_w,
        "linear_weight_fraction": lin_w / total_w,
        "total_biases": total_b,
        "trainable_params": trainable_params,
        "raw_fp32_kb": raw_fp32_bytes / 1024.0,
        "raw_dyn_kb": raw_dyn_bytes / 1024.0,
        "raw_static_kb": raw_static_bytes / 1024.0,
        "pth_fp32_kb": fp32_pth_kb,
        "pth_dyn_kb": dyn_pth_kb,
        "pth_static_kb": static_pth_kb,
        "m_schema_fp32_kb": m_schema_fp32_kb,
        "f_q_observed_from_pth": f_q_observed,
        "tflm_fp32_est_kb": (raw_fp32_bytes / 1024.0) + tflm_schema_kb,
        "tflm_static_int8_est_kb": (raw_static_bytes / 1024.0) + tflm_schema_kb,
        "compression_pth_dyn": fp32_pth_kb / dyn_pth_kb,
        "compression_pth_static": fp32_pth_kb / static_pth_kb,
        "compression_raw_static": raw_fp32_bytes / raw_static_bytes,
    }


def compute_layerwise_profile_and_roofline(window_size: int = 20) -> Dict:
    """
    Exact per-layer MACs, OPs (2*MACs), activation bytes, peak SRAM arena, and
    per-layer effective INT8 Roofline latency/energy across 6 wearable MCUs.

    Calibration anchor: Lai et al. (2018) CMSIS-NN STM32F746ZG @ 216 MHz:
    24.7 MOPS (12.35 MMACs) in 96.4 ms -> 0.593 MACs/cycle = 1.186 OPs/cycle
    (29.65% of 2.0 MACs/cycle SMLAD dual-16-bit peak).
    """
    t1 = window_size              # 20 (or 30)
    t1_pool = t1 // 2             # 10 (or 15)
    t2 = t1_pool                  # 10 (or 15)
    t2_pool = t2 // 2             # 5  (or 7)
    t3 = t2_pool                  # 5  (or 7)

    # Layer specs for INT8 execution (1 byte/activation, 1 byte/weight, 4 bytes/bias)
    layer_specs = [
        {
            "name": "Conv1d_1",
            "cin": 10, "cout": 32, "k": 5, "tout": t1,
            "macs": 10 * 32 * 5 * t1,
            "act_in_bytes": 10 * t1,
            "act_out_bytes": 32 * t1,
            "weight_bytes": 10 * 32 * 5,
            "bias_bytes": 32 * 4,
            "im2col_bytes": 2 * (10 * 5) * 2,  # CMSIS-NN 2-column partial im2col in q15 (2 B)
        },
        {
            "name": "Conv1d_2",
            "cin": 32, "cout": 64, "k": 3, "tout": t2,
            "macs": 32 * 64 * 3 * t2,
            "act_in_bytes": 32 * t2,
            "act_out_bytes": 64 * t2,
            "weight_bytes": 32 * 64 * 3,
            "bias_bytes": 64 * 4,
            "im2col_bytes": 2 * (32 * 3) * 2,
        },
        {
            "name": "Conv1d_3",
            "cin": 64, "cout": 128, "k": 3, "tout": t3,
            "macs": 64 * 128 * 3 * t3,
            "act_in_bytes": 64 * t3,
            "act_out_bytes": 128 * t3,
            "weight_bytes": 64 * 128 * 3,
            "bias_bytes": 128 * 4,
            "im2col_bytes": 2 * (64 * 3) * 2,
        },
        {
            "name": "Linear_1",
            "cin": 128, "cout": 64, "k": 1, "tout": 1,
            "macs": 128 * 64,
            "act_in_bytes": 128,
            "act_out_bytes": 64,
            "weight_bytes": 128 * 64,
            "bias_bytes": 64 * 4,
            "im2col_bytes": 0,
        },
        {
            "name": "Linear_2",
            "cin": 64, "cout": 5, "k": 1, "tout": 1,
            "macs": 64 * 5,
            "act_in_bytes": 64,
            "act_out_bytes": 5,
            "weight_bytes": 64 * 5,
            "bias_bytes": 5 * 4,
            "im2col_bytes": 0,
        },
    ]

    for ls in layer_specs:
        ls["ops"] = 2 * ls["macs"]
        ls["traffic_bytes"] = (
            ls["act_in_bytes"] + ls["act_out_bytes"] + ls["weight_bytes"] + ls["bias_bytes"] + ls["im2col_bytes"]
        )
        ls["arith_intensity"] = ls["ops"] / ls["traffic_bytes"]
        ls["peak_sram_layer_bytes"] = ls["act_in_bytes"] + ls["act_out_bytes"] + ls["im2col_bytes"]

    total_macs = sum(ls["macs"] for ls in layer_specs)
    total_ops = sum(ls["ops"] for ls in layer_specs)
    peak_activation_sram_bytes = max(ls["peak_sram_layer_bytes"] for ls in layer_specs)
    # TFLM tensor arena = peak live activations + scratch + alignment/interpreter metadata (~12 KB minimal MicroMutableOpResolver)
    tflm_minimal_arena_kb = (peak_activation_sram_bytes + 12 * 1024) / 1024.0
    tflm_standard_arena_kb = (peak_activation_sram_bytes + 28 * 1024) / 1024.0

    # Target MCU hardware parameters (grounded in Lai et al. 2018 & published datasheet specs)
    # Peak INT8 OPs = 2 * MAC_peak_per_cyc * f_clk; eta = empirical sustained efficiency
    mcus = [
        {
            "platform": "ARM Cortex-M4F (nRF52840)",
            "clock_mhz": 64.0,
            "sram_kb": 256,
            "flash_kb": 1024,
            "peak_macs_per_cyc": 2.0,
            "eff_macs_per_cyc": 0.45,   # eta = 0.225 (scalar/SMLAD + q7 unpack)
            "bw_mb_s": 67.3,
            "p_active_mw": 15.0,
            "overhead_ms": 0.15,
        },
        {
            "platform": "ARM Cortex-M4F (STM32L476RG)",
            "clock_mhz": 80.0,
            "sram_kb": 128,
            "flash_kb": 1024,
            "peak_macs_per_cyc": 2.0,
            "eff_macs_per_cyc": 0.45,
            "bw_mb_s": 86.9,
            "p_active_mw": 24.0,
            "overhead_ms": 0.12,
        },
        {
            "platform": "ESP32 (Xtensa LX6)",
            "clock_mhz": 240.0,
            "sram_kb": 520,
            "flash_kb": 4096,
            "peak_macs_per_cyc": 1.0,
            "eff_macs_per_cyc": 0.20,
            "bw_mb_s": 160.0,
            "p_active_mw": 140.0,
            "overhead_ms": 0.10,
        },
        {
            "platform": "ARM Cortex-M7 (STM32F746/767)",
            "clock_mhz": 216.0,
            "sram_kb": 320,
            "flash_kb": 1024,
            "peak_macs_per_cyc": 2.0,
            "eff_macs_per_cyc": 0.593,  # Directly calibrated to Lai et al. (2018) CMSIS-NN!
            "bw_mb_s": 251.6,
            "p_active_mw": 150.0,
            "overhead_ms": 0.08,
        },
        {
            "platform": "ARM Cortex-M7 (STM32H743)",
            "clock_mhz": 480.0,
            "sram_kb": 1024,
            "flash_kb": 2048,
            "peak_macs_per_cyc": 2.0,
            "eff_macs_per_cyc": 0.65,
            "bw_mb_s": 560.0,
            "p_active_mw": 280.0,
            "overhead_ms": 0.05,
        },
        {
            "platform": "ESP32-S3 (Xtensa LX7 + PIE)",
            "clock_mhz": 240.0,
            "sram_kb": 512,
            "flash_kb": 8192,
            "peak_macs_per_cyc": 8.0,   # 128-bit PIE SIMD
            "eff_macs_per_cyc": 1.50,
            "bw_mb_s": 240.0,
            "p_active_mw": 180.0,
            "overhead_ms": 0.08,
        },
    ]

    mcu_results = []
    for m in mcus:
        peak_mops = 2.0 * m["peak_macs_per_cyc"] * m["clock_mhz"]
        eff_mops = 2.0 * m["eff_macs_per_cyc"] * m["clock_mhz"]
        eta = m["eff_macs_per_cyc"] / m["peak_macs_per_cyc"]
        ridge = eff_mops / m["bw_mb_s"]  # OPs / byte

        layer_latencies = []
        n_mem_bound = 0
        for ls in layer_specs:
            t_comp_ms = (ls["ops"] / (eff_mops * 1e6)) * 1000.0
            t_mem_ms = (ls["traffic_bytes"] / (m["bw_mb_s"] * 1e6)) * 1000.0
            bound = "Memory" if t_mem_ms > t_comp_ms else "Compute"
            if bound == "Memory":
                n_mem_bound += 1
            layer_latencies.append(
                {
                    "layer": ls["name"],
                    "t_comp_ms": t_comp_ms,
                    "t_mem_ms": t_mem_ms,
                    "t_ms": max(t_comp_ms, t_mem_ms),
                    "bound": bound,
                }
            )
        total_lat_ms = sum(x["t_ms"] for x in layer_latencies) + m["overhead_ms"]
        energy_mj = m["p_active_mw"] * total_lat_ms / 1000.0  # mW * ms = uJ -> /1000 = mJ
        max_mflops_10ms = max(0.0, (10.0 - m["overhead_ms"]) * eff_mops / 1000.0)
        max_mflops_20ms = max(0.0, (20.0 - m["overhead_ms"]) * eff_mops / 1000.0)

        mcu_results.append(
            {
                **m,
                "eta": eta,
                "peak_mops": peak_mops,
                "eff_mops": eff_mops,
                "ridge_ops_per_byte": ridge,
                "layer_latencies": layer_latencies,
                "mem_bound_layers": n_mem_bound,
                "pred_latency_ms": total_lat_ms,
                "pred_energy_mj": energy_mj,
                "max_mflops_10ms": max_mflops_10ms,
                "max_mflops_20ms": max_mflops_20ms,
            }
        )

    return {
        "window_size": window_size,
        "layers": layer_specs,
        "total_macs": total_macs,
        "total_ops": total_ops,
        "total_mflops": total_ops / 1e6,
        "peak_activation_sram_bytes": peak_activation_sram_bytes,
        "tflm_minimal_arena_kb": tflm_minimal_arena_kb,
        "tflm_standard_arena_kb": tflm_standard_arena_kb,
        "mcus": mcu_results,
    }
