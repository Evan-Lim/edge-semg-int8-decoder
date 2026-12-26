"""
Complete reproducible experimental suite (parallelized & checkpointed per stage)
for the IJORAS manuscript:
  "Leakage-Free INT8 1D-CNN sEMG Decoder with Byte-Level Quantization Audit
   and Microcontroller Roofline Bounds for Low-Cost Rehabilitation"

Runs all experiments deterministically on all 27 subjects of Ninapro DB1:
  Exp 1: Forensic audit & leakage ablation of the original S1_A1_E1 prototype
  Exp 2: Primary 27-subject chronological split (reps 1-7 -> 8-10) on Exercise B
         (5 DB1-valid functional primitives) across 6 models (LDA, RF, FP32 CNN,
         Dynamic Linear-only INT8, Full Static INT8 PTQ, Full INT8 QAT)
  Exp 3: 27-subject 5-fold repetition-grouped CV ({1,2}..{9,10})
  Exp 4: Software robustness stress tests (AWGN, channel dropout, attenuation)
  Exp 5: 27-fold Leave-One-Subject-Out (0-shot, 1-rep, and 2-rep adaptation)
  Exp 6: Byte-level storage audit, per-layer Roofline bounds, and full statistics
"""

from __future__ import annotations

import copy
import gc
import json
import os
import time
import warnings
from collections import defaultdict
from concurrent.futures import ProcessPoolExecutor, as_completed
from typing import Dict, List, Tuple

import numpy as np
import scipy.stats as stats
import torch
import torch.nn as nn
from sklearn.discriminant_analysis import LinearDiscriminantAnalysis
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import balanced_accuracy_score, confusion_matrix, f1_score
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import StandardScaler

from dataset import (
    CLASS_NAMES,
    extract_td_features,
    fit_transform_per_channel,
    list_subjects,
    load_forensic_s1_e1,
    load_subject_e2_segments,
    window_segments,
)
from model import (
    EMGDecoderCNN,
    compute_layerwise_profile_and_roofline,
    compute_storage_audit,
    measure_host_cpu_latency_ms,
    quantize_dynamic_linear_only,
    quantize_qat,
    quantize_static_ptq,
    serialized_size_kb,
)

warnings.filterwarnings("ignore")

DB1_ROOT = "/mnt/c/Users/EvanLim/Downloads/DB1"
OUT_DIR = "/home/evanlim/.gemini/antigravity/scratch/ijoras-semg-decoder/results"
CKPT_DIR = os.path.join(OUT_DIR, "checkpoints")

STRESS_SPECS = [
    ("clean", "clean", 0.0),
    ("awgn_20dB", "awgn", 20.0),
    ("awgn_10dB", "awgn", 10.0),
    ("awgn_5dB", "awgn", 5.0),
    ("awgn_0dB", "awgn", 0.0),
    ("drop_1ch", "dropout", 1),
    ("drop_2ch", "dropout", 2),
    ("drop_3ch", "dropout", 3),
    ("atten_0.75x", "attenuation", 0.75),
    ("atten_0.50x", "attenuation", 0.50),
    ("atten_0.25x", "attenuation", 0.25),
]


def set_seed(seed: int = 42) -> None:
    np.random.seed(seed)
    torch.manual_seed(seed)


def compute_class_weights(y: np.ndarray, n_classes: int = 5) -> np.ndarray:
    counts = np.bincount(y, minlength=n_classes).astype(np.float64)
    counts = np.maximum(counts, 1.0)
    return (len(y) / (n_classes * counts)).astype(np.float32)


def train_cnn_fp32(
    X_train: np.ndarray,
    y_train: np.ndarray,
    n_classes: int = 5,
    epochs: int = 30,
    lr: float = 2e-3,
    batch_size: int = 128,
    seed: int = 42,
    use_class_weights: bool = True,
) -> EMGDecoderCNN:
    set_seed(seed)
    model = EMGDecoderCNN(n_channels=X_train.shape[1], n_classes=n_classes)
    cw = compute_class_weights(y_train, n_classes) if use_class_weights else None
    weight_t = torch.tensor(cw, dtype=torch.float32) if cw is not None else None
    criterion = nn.CrossEntropyLoss(weight=weight_t)
    optimizer = torch.optim.Adam(model.parameters(), lr=lr, weight_decay=1e-4)
    scheduler = torch.optim.lr_scheduler.CosineAnnealingLR(optimizer, T_max=epochs)

    ds = torch.utils.data.TensorDataset(
        torch.from_numpy(X_train), torch.from_numpy(y_train)
    )
    loader = torch.utils.data.DataLoader(ds, batch_size=batch_size, shuffle=True)

    for _ in range(epochs):
        model.train()
        for xb, yb in loader:
            optimizer.zero_grad()
            loss = criterion(model(xb), yb)
            loss.backward()
            optimizer.step()
        scheduler.step()

    model.eval()
    return model


def predict_torch(model: nn.Module, X: np.ndarray, batch_size: int = 512) -> np.ndarray:
    model.eval()
    preds = []
    with torch.no_grad():
        for i in range(0, len(X), batch_size):
            xb = torch.from_numpy(X[i : i + batch_size])
            preds.append(model(xb).argmax(dim=1).numpy())
    return np.concatenate(preds)


def evaluate_predictions(
    y_true: np.ndarray,
    y_pred: np.ndarray,
    exec_ids: np.ndarray | None = None,
    n_classes: int = 5,
) -> Dict:
    bal_acc = float(balanced_accuracy_score(y_true, y_pred))
    raw_acc = float(np.mean(y_true == y_pred))
    f1_per_class = f1_score(
        y_true, y_pred, labels=list(range(n_classes)), average=None, zero_division=0
    )
    macro_f1 = float(np.mean(f1_per_class))
    active_macro_f1 = float(np.mean(f1_per_class[1:])) if n_classes > 1 else macro_f1
    rest_mask = y_true == 0
    rest_far = float(np.mean(y_pred[rest_mask] != 0)) if np.any(rest_mask) else 0.0
    cm = confusion_matrix(y_true, y_pred, labels=list(range(n_classes)))

    per_exec_bal_acc = bal_acc
    if exec_ids is not None:
        exec_true, exec_pred = [], []
        groups = defaultdict(list)
        for idx, eid in enumerate(exec_ids):
            groups[eid].append(idx)
        for idxs in groups.values():
            t = int(y_true[idxs[0]])
            p = int(np.bincount(y_pred[idxs], minlength=n_classes).argmax())
            exec_true.append(t)
            exec_pred.append(p)
        per_exec_bal_acc = float(balanced_accuracy_score(exec_true, exec_pred))

    return {
        "bal_acc": bal_acc,
        "per_exec_bal_acc": per_exec_bal_acc,
        "raw_acc": raw_acc,
        "macro_f1": macro_f1,
        "active_macro_f1": active_macro_f1,
        "rest_far": rest_far,
        "f1_per_class": [float(v) for v in f1_per_class],
        "cm": cm.tolist(),
    }


def apply_stress_perturbation(
    X_test_norm: np.ndarray, kind: str, level: float, rng: np.random.Generator
) -> np.ndarray:
    if kind == "awgn":
        sig_pow = float(np.mean(X_test_norm ** 2))
        noise_std = np.sqrt(sig_pow / (10.0 ** (level / 10.0)))
        return (X_test_norm + rng.normal(0.0, noise_std, size=X_test_norm.shape)).astype(np.float32)
    elif kind == "dropout":
        k_drop = int(level)
        X_mod = X_test_norm.copy()
        drop_ch = rng.choice(X_mod.shape[1], size=k_drop, replace=False)
        X_mod[:, drop_ch, :] = 0.0
        return X_mod
    elif kind == "attenuation":
        return (X_test_norm * float(level)).astype(np.float32)
    raise ValueError(kind)


def run_exp1_forensic_audit() -> Dict:
    torch.set_num_threads(2)
    data = load_forensic_s1_e1(DB1_ROOT)
    labels = data["labels"]
    reps = data["reps"]

    mask = (labels >= 1) & (labels <= 5)
    emg_bp = data["emg_bp"][mask]
    y_sub = labels[mask] - 1

    wins, wlabels = [], []
    for start in range(0, emg_bp.shape[0] - 30, 5):
        wins.append(emg_bp[start : start + 30].T)
        wlabels.append(int(np.bincount(y_sub[start : start + 30]).argmax()))
    X_orig = np.asarray(wins, dtype=np.float32)
    y_orig = np.asarray(wlabels, dtype=np.int64)

    sc = StandardScaler()
    nw, nc, ws = X_orig.shape
    X_orig_norm = sc.fit_transform(X_orig.reshape(-1, nc)).reshape(nw, nc, ws).astype(np.float32)
    X_tr, X_te, y_tr, y_te = train_test_split(
        X_orig_norm, y_orig, test_size=0.2, random_state=42, stratify=y_orig
    )
    m_leaked = train_cnn_fp32(X_tr, y_tr, 5, epochs=40, lr=1.5e-3, batch_size=64, seed=42, use_class_weights=False)
    p_leaked = predict_torch(m_leaked, X_te)
    acc_leaked = float(np.mean(p_leaked == y_te))
    bal_leaked = float(balanced_accuracy_score(y_te, p_leaked))

    def run_rep_split(emg_signal: np.ndarray) -> Tuple[float, float, int, int]:
        tr_w, tr_y, te_w, te_y = [], [], [], []
        for g in range(1, 6):
            for r in range(1, 11):
                idx = np.where((labels == g) & (reps == r))[0]
                if len(idx) < 30:
                    continue
                seg = emg_signal[idx[0] : idx[-1] + 1]
                for st in range(0, len(seg) - 30 + 1, 5):
                    w = seg[st : st + 30].T
                    if r <= 7:
                        tr_w.append(w)
                        tr_y.append(g - 1)
                    else:
                        te_w.append(w)
                        te_y.append(g - 1)
        Xtr = np.asarray(tr_w, dtype=np.float32)
        ytr = np.asarray(tr_y, dtype=np.int64)
        Xte = np.asarray(te_w, dtype=np.float32)
        yte = np.asarray(te_y, dtype=np.int64)
        Xtr, Xte, _ = fit_transform_per_channel(Xtr, Xte)
        m = train_cnn_fp32(Xtr, ytr, 5, epochs=40, lr=1.5e-3, batch_size=64, seed=42, use_class_weights=False)
        p = predict_torch(m, Xte)
        return float(np.mean(p == yte)), float(balanced_accuracy_score(yte, p)), len(Xtr), len(Xte)

    acc_rep_bp, bal_rep_bp, ntr_bp, nte_bp = run_rep_split(data["emg_bp"])
    acc_rep_env, bal_rep_env, ntr_env, nte_env = run_rep_split(data["emg_raw_env"])

    return {
        "n_windows_orig": int(nw),
        "n_train_orig": int(len(X_tr)),
        "n_val_orig": int(len(X_te)),
        "leaked_raw_acc": acc_leaked,
        "leaked_bal_acc": bal_leaked,
        "rep_split_bp_raw_acc": acc_rep_bp,
        "rep_split_bp_bal_acc": bal_rep_bp,
        "rep_split_env_raw_acc": acc_rep_env,
        "rep_split_env_bal_acc": bal_rep_env,
        "n_train_rep": int(ntr_env),
        "n_test_rep": int(nte_env),
    }


def _worker_subject_exp2_3_4(args: Tuple[int, str]) -> Dict:
    s_idx, subject = args
    torch.set_num_threads(1)

    segs, snr_db = load_subject_e2_segments(DB1_ROOT, subject)
    Xw_all, yw_all, rw_all, ew_all = window_segments(segs, window_size=20, step=5)
    n_win_subj = int(len(Xw_all))

    # Save compact per-subject cache for zero-RAM-overhead LOSO later
    cache_path = os.path.join(CKPT_DIR, f"cache_{subject}.npz")
    np.savez_compressed(cache_path, X=Xw_all, y=yw_all, r=rw_all, e=ew_all)

    # --- EXP 2: Chronological (reps 1-7 -> 8-10) ---
    tr_m = rw_all <= 7
    te_m = rw_all >= 8
    X_tr, y_tr = Xw_all[tr_m], yw_all[tr_m]
    X_te, y_te, eids_te = Xw_all[te_m], yw_all[te_m], ew_all[te_m]
    X_tr, X_te, _ = fit_transform_per_channel(X_tr, X_te)

    F_tr, F_te = extract_td_features(X_tr), extract_td_features(X_te)
    lda = LinearDiscriminantAnalysis().fit(F_tr, y_tr)
    p_lda = lda.predict(F_te)

    rf = RandomForestClassifier(
        n_estimators=200, max_depth=16, class_weight="balanced", random_state=42, n_jobs=1
    ).fit(F_tr, y_tr)
    p_rf = rf.predict(F_te)

    cw = compute_class_weights(y_tr, 5)
    cnn_fp32 = train_cnn_fp32(X_tr, y_tr, 5, epochs=30, lr=2e-3, batch_size=128, seed=42 + s_idx)
    p_fp32 = predict_torch(cnn_fp32, X_te)

    cnn_dyn = quantize_dynamic_linear_only(cnn_fp32)
    p_dyn = predict_torch(cnn_dyn, X_te)

    cnn_ptq = quantize_static_ptq(cnn_fp32, X_tr, backend="fbgemm")
    p_ptq = predict_torch(cnn_ptq, X_te)

    cnn_qat = quantize_qat(
        cnn_fp32, X_tr, y_tr, class_weights=cw, epochs=10, lr=4e-4, backend="fbgemm", seed=42 + s_idx
    )
    p_qat = predict_torch(cnn_qat, X_te)

    artifact_sizes = None
    host_lat = None
    if s_idx == 0:
        artifact_sizes = {
            "CNN_FP32": serialized_size_kb(cnn_fp32),
            "CNN_Dynamic_INT8": serialized_size_kb(cnn_dyn),
            "CNN_Static_PTQ": serialized_size_kb(cnn_ptq),
            "CNN_Static_QAT": serialized_size_kb(cnn_qat),
        }
        host_lat = {
            "CNN_FP32": measure_host_cpu_latency_ms(cnn_fp32, (1, 10, 20)),
            "CNN_Dynamic_INT8": measure_host_cpu_latency_ms(cnn_dyn, (1, 10, 20)),
            "CNN_Static_PTQ": measure_host_cpu_latency_ms(cnn_ptq, (1, 10, 20)),
            "CNN_Static_QAT": measure_host_cpu_latency_ms(cnn_qat, (1, 10, 20)),
        }

    exp2_res = {}
    for mname, preds in [
        ("LDA", p_lda),
        ("RandomForest", p_rf),
        ("CNN_FP32", p_fp32),
        ("CNN_Dynamic_INT8", p_dyn),
        ("CNN_Static_PTQ", p_ptq),
        ("CNN_Static_QAT", p_qat),
    ]:
        ev = evaluate_predictions(y_te, preds, exec_ids=eids_te, n_classes=5)
        ev["subject"] = subject
        exp2_res[mname] = ev

    # --- EXP 4: Stress Tests ---
    rng = np.random.default_rng(1000 + s_idx)
    stress_fp32, stress_qat = {}, {}
    for sname, skind, slevel in STRESS_SPECS:
        if skind == "clean":
            stress_fp32[sname] = float(balanced_accuracy_score(y_te, p_fp32))
            stress_qat[sname] = float(balanced_accuracy_score(y_te, p_qat))
        elif skind == "dropout":
            fa, qa = [], []
            for _ in range(10):
                Xm = apply_stress_perturbation(X_te, skind, slevel, rng)
                fa.append(balanced_accuracy_score(y_te, predict_torch(cnn_fp32, Xm)))
                qa.append(balanced_accuracy_score(y_te, predict_torch(cnn_qat, Xm)))
            stress_fp32[sname] = float(np.mean(fa))
            stress_qat[sname] = float(np.mean(qa))
        else:
            Xm = apply_stress_perturbation(X_te, skind, slevel, rng)
            stress_fp32[sname] = float(balanced_accuracy_score(y_te, predict_torch(cnn_fp32, Xm)))
            stress_qat[sname] = float(balanced_accuracy_score(y_te, predict_torch(cnn_qat, Xm)))

    # --- EXP 3: 5-Fold Repetition-Grouped CV ---
    folds = [(1, 2), (3, 4), (5, 6), (7, 8), (9, 10)]
    cv_models = ["LDA", "RandomForest", "CNN_FP32", "CNN_Static_PTQ", "CNN_Static_QAT"]
    fold_metrics = {m: {"bal": [], "exec": [], "f1": [], "far": []} for m in cv_models}

    for f_idx, test_reps in enumerate(folds):
        f_te_m = np.isin(rw_all, test_reps)
        f_tr_m = ~f_te_m
        fX_tr, fy_tr = Xw_all[f_tr_m], yw_all[f_tr_m]
        fX_te, fy_te, fe_te = Xw_all[f_te_m], yw_all[f_te_m], ew_all[f_te_m]
        fX_tr, fX_te, _ = fit_transform_per_channel(fX_tr, fX_te)

        fF_tr, fF_te = extract_td_features(fX_tr), extract_td_features(fX_te)
        f_lda = LinearDiscriminantAnalysis().fit(fF_tr, fy_tr)
        f_rf = RandomForestClassifier(
            n_estimators=150, max_depth=16, class_weight="balanced", random_state=42, n_jobs=1
        ).fit(fF_tr, fy_tr)

        fcw = compute_class_weights(fy_tr, 5)
        fm_fp = train_cnn_fp32(fX_tr, fy_tr, 5, epochs=22, lr=2.2e-3, batch_size=128, seed=100 + s_idx * 10 + f_idx)
        fm_ptq = quantize_static_ptq(fm_fp, fX_tr, backend="fbgemm")
        fm_qat = quantize_qat(
            fm_fp, fX_tr, fy_tr, class_weights=fcw, epochs=8, lr=4e-4, backend="fbgemm", seed=100 + s_idx * 10 + f_idx
        )

        for mname, pr in [
            ("LDA", f_lda.predict(fF_te)),
            ("RandomForest", f_rf.predict(fF_te)),
            ("CNN_FP32", predict_torch(fm_fp, fX_te)),
            ("CNN_Static_PTQ", predict_torch(fm_ptq, fX_te)),
            ("CNN_Static_QAT", predict_torch(fm_qat, fX_te)),
        ]:
            ev = evaluate_predictions(fy_te, pr, exec_ids=fe_te, n_classes=5)
            fold_metrics[mname]["bal"].append(ev["bal_acc"])
            fold_metrics[mname]["exec"].append(ev["per_exec_bal_acc"])
            fold_metrics[mname]["f1"].append(ev["active_macro_f1"])
            fold_metrics[mname]["far"].append(ev["rest_far"])

    exp3_res = {
        m: {
            "bal": float(np.mean(fold_metrics[m]["bal"])),
            "exec": float(np.mean(fold_metrics[m]["exec"])),
            "f1": float(np.mean(fold_metrics[m]["f1"])),
            "far": float(np.mean(fold_metrics[m]["far"])),
        }
        for m in cv_models
    }

    return {
        "s_idx": s_idx,
        "subject": subject,
        "snr_db": snr_db,
        "n_windows": n_win_subj,
        "exp2": exp2_res,
        "exp3": exp3_res,
        "exp4_fp32": stress_fp32,
        "exp4_qat": stress_qat,
        "artifact_sizes": artifact_sizes,
        "host_lat": host_lat,
    }


def _worker_loso_fold(args: Tuple[int, str, List[str]]) -> Dict:
    """Memory-safe LOSO worker reading compact cached .npz files (~60 MB peak)."""
    s_idx, target_s, all_subjects = args
    torch.set_num_threads(2)

    X_src_list, y_src_list = [], []
    for s in all_subjects:
        if s == target_s:
            continue
        d = np.load(os.path.join(CKPT_DIR, f"cache_{s}.npz"), allow_pickle=True)
        m_tr = d["r"] <= 7
        # Use every 2nd source window for fast, low-memory pretraining (still ~37,000 windows across 26 subjects!)
        Xs = d["X"][m_tr][::2]
        ys = d["y"][m_tr][::2]
        Xs_n, _, _ = fit_transform_per_channel(Xs, Xs[:1])
        X_src_list.append(Xs_n)
        y_src_list.append(ys)

    X_src = np.concatenate(X_src_list, axis=0)
    y_src = np.concatenate(y_src_list, axis=0)
    del X_src_list, y_src_list
    gc.collect()

    dt = np.load(os.path.join(CKPT_DIR, f"cache_{target_s}.npz"), allow_pickle=True)
    Xt_all, yt_all, rt_all, et_all = dt["X"], dt["y"], dt["r"], dt["e"]
    te_mask = rt_all >= 8
    r1_mask = rt_all == 1
    r12_mask = (rt_all == 1) | (rt_all == 2)

    X_r1, X_te_1, _ = fit_transform_per_channel(Xt_all[r1_mask], Xt_all[te_mask])
    X_r12, X_te_12, _ = fit_transform_per_channel(Xt_all[r12_mask], Xt_all[te_mask])
    y_te = yt_all[te_mask]
    e_te = et_all[te_mask]

    base_m = train_cnn_fp32(
        X_src, y_src, 5, epochs=12, lr=2.5e-3, batch_size=256, seed=500 + s_idx
    )
    del X_src, y_src
    gc.collect()

    ev0 = evaluate_predictions(y_te, predict_torch(base_m, X_te_1), exec_ids=e_te)

    def finetune(pretrained: EMGDecoderCNN, X_cal: np.ndarray, y_cal: np.ndarray) -> EMGDecoderCNN:
        m = copy.deepcopy(pretrained)
        cw = compute_class_weights(y_cal, 5)
        crit = nn.CrossEntropyLoss(weight=torch.tensor(cw, dtype=torch.float32))
        opt = torch.optim.Adam(m.parameters(), lr=8e-4, weight_decay=1e-4)
        ds = torch.utils.data.TensorDataset(torch.from_numpy(X_cal), torch.from_numpy(y_cal))
        ld = torch.utils.data.DataLoader(ds, batch_size=32, shuffle=True)
        for _ in range(20):
            m.train()
            for xb, yb in ld:
                opt.zero_grad()
                crit(m(xb), yb).backward()
                opt.step()
        m.eval()
        return m

    m_ft1 = finetune(base_m, X_r1, yt_all[r1_mask])
    ev1 = evaluate_predictions(y_te, predict_torch(m_ft1, X_te_1), exec_ids=e_te)

    m_ft2 = finetune(base_m, X_r12, yt_all[r12_mask])
    ev2 = evaluate_predictions(y_te, predict_torch(m_ft2, X_te_12), exec_ids=e_te)

    return {
        "s_idx": s_idx,
        "subject": target_s,
        "zero_shot_bal": ev0["bal_acc"],
        "zero_shot_exec": ev0["per_exec_bal_acc"],
        "one_rep_bal": ev1["bal_acc"],
        "one_rep_exec": ev1["per_exec_bal_acc"],
        "two_rep_bal": ev2["bal_acc"],
        "two_rep_exec": ev2["per_exec_bal_acc"],
    }


def bca_bootstrap_ci(values: np.ndarray, n_resamples: int = 10000, alpha: float = 0.05, seed: int = 42) -> Tuple[float, float]:
    res = stats.bootstrap(
        (np.asarray(values, dtype=np.float64),),
        np.mean,
        n_resamples=n_resamples,
        confidence_level=1.0 - alpha,
        method="BCa",
        random_state=np.random.default_rng(seed),
    )
    return float(res.confidence_interval.low), float(res.confidence_interval.high)


def tost_paired_equivalence(a: np.ndarray, b: np.ndarray, margin: float = 0.015, alpha: float = 0.05) -> Dict:
    diff = np.asarray(a, dtype=np.float64) - np.asarray(b, dtype=np.float64)
    n = len(diff)
    mean_d = float(np.mean(diff))
    sd_d = float(np.std(diff, ddof=1))
    se_d = sd_d / np.sqrt(n) if sd_d > 0 else 1e-12

    t_low = (mean_d - (-margin)) / se_d
    t_high = (mean_d - margin) / se_d
    p_low = float(1.0 - stats.t.cdf(t_low, df=n - 1))
    p_high = float(stats.t.cdf(t_high, df=n - 1))
    p_tost = max(p_low, p_high)

    t_crit_90 = float(stats.t.ppf(1.0 - alpha, df=n - 1))
    ci90_low = mean_d - t_crit_90 * se_d
    ci90_high = mean_d + t_crit_90 * se_d

    nz = diff[np.abs(diff) > 1e-12]
    if len(nz) > 0:
        w_res = stats.wilcoxon(nz, alternative="two-sided")
        w_stat, w_p = float(w_res.statistic), float(w_res.pvalue)
        ranks = stats.rankdata(np.abs(nz))
        w_plus = float(np.sum(ranks[nz > 0]))
        w_minus = float(np.sum(ranks[nz < 0]))
        r_rb = (w_plus - w_minus) / (w_plus + w_minus)
    else:
        w_stat, w_p, r_rb = 0.0, 1.0, 0.0

    return {
        "mean_diff": mean_d,
        "sd_diff": sd_d,
        "ci90_low": float(ci90_low),
        "ci90_high": float(ci90_high),
        "margin": margin,
        "p_tost": p_tost,
        "equivalent": bool(p_tost < alpha),
        "wilcoxon_stat": w_stat,
        "wilcoxon_p": w_p,
        "rank_biserial_r": float(r_rb),
    }


def main() -> None:
    os.makedirs(OUT_DIR, exist_ok=True)
    os.makedirs(CKPT_DIR, exist_ok=True)
    t0 = time.time()
    subjects = list_subjects(DB1_ROOT)
    assert len(subjects) == 27

    # EXP 1 (checkpointed)
    ckpt1 = os.path.join(CKPT_DIR, "exp1.json")
    if os.path.exists(ckpt1):
        exp1 = json.load(open(ckpt1))
        print("Loaded EXP 1 from checkpoint.")
    else:
        print("\n=== EXP 1: Forensic Audit (S1_A1_E1) ===")
        exp1 = run_exp1_forensic_audit()
        json.dump(exp1, open(ckpt1, "w"), indent=2)
    print(
        f"  Leaked: {exp1['leaked_raw_acc']*100:.2f}% (bal {exp1['leaked_bal_acc']*100:.2f}%) | "
        f"RepSplit+BP: {exp1['rep_split_bp_raw_acc']*100:.2f}% | "
        f"RepSplit+Env: {exp1['rep_split_env_raw_acc']*100:.2f}% ({time.time()-t0:.1f}s)"
    )

    # EXP 2 + 3 + 4 (checkpointed per subject, 8 workers)
    ckpt234 = os.path.join(CKPT_DIR, "exp234.json")
    if os.path.exists(ckpt234):
        subj_results = json.load(open(ckpt234))
        print("Loaded EXP 2/3/4 from checkpoint.")
    else:
        print("\n=== EXP 2, 3, 4: 27-Subject Chronological + 5-Fold CV + Stress Tests (8 workers) ===")
        t_par = time.time()
        subj_results = [None] * 27
        with ProcessPoolExecutor(max_workers=8) as ex:
            futs = [ex.submit(_worker_subject_exp2_3_4, (i, s)) for i, s in enumerate(subjects)]
            done = 0
            for fut in as_completed(futs):
                r = fut.result()
                subj_results[r["s_idx"]] = r
                done += 1
                if done % 9 == 0 or done == 27:
                    print(f"  Subjects finished: {done}/27 ({time.time()-t_par:.1f}s)")
        json.dump(subj_results, open(ckpt234, "w"), indent=2)

    # EXP 5: 27-Fold LOSO (memory-safe: 4 workers reading compact .npz caches)
    ckpt5 = os.path.join(CKPT_DIR, "exp5_loso.json")
    if os.path.exists(ckpt5):
        loso_results = json.load(open(ckpt5))
        print("Loaded EXP 5 from checkpoint.")
    else:
        print("\n=== EXP 5: 27-Fold LOSO (0-shot, 1-rep, 2-rep; 4 memory-safe workers) ===")
        t_loso = time.time()
        loso_results = [None] * 27
        with ProcessPoolExecutor(max_workers=4) as ex:
            futs = [ex.submit(_worker_loso_fold, (i, s, subjects)) for i, s in enumerate(subjects)]
            done = 0
            for fut in as_completed(futs):
                r = fut.result()
                loso_results[r["s_idx"]] = r
                done += 1
                if done % 9 == 0 or done == 27:
                    print(f"  LOSO folds finished: {done}/27 ({time.time()-t_loso:.1f}s)")
        json.dump(loso_results, open(ckpt5, "w"), indent=2)

    # Aggregate everything
    model_names = ["LDA", "RandomForest", "CNN_FP32", "CNN_Dynamic_INT8", "CNN_Static_PTQ", "CNN_Static_QAT"]
    cv_models = ["LDA", "RandomForest", "CNN_FP32", "CNN_Static_PTQ", "CNN_Static_QAT"]

    subj_snr = {r["subject"]: r["snr_db"] for r in subj_results}
    total_windows_e2 = sum(r["n_windows"] for r in subj_results)
    artifact_sizes_kb = subj_results[0]["artifact_sizes"]
    host_latency_ms = subj_results[0]["host_lat"]

    exp2_per_subject = {m: [r["exp2"][m] for r in subj_results] for m in model_names}
    pooled_cms = {
        m: np.sum([np.asarray(r["exp2"][m]["cm"], dtype=np.int64) for r in subj_results], axis=0)
        for m in model_names
    }

    exp2_summary = {}
    print("\n--- EXP 2 Summary (N=27, Chronological reps 1-7 -> 8-10) ---")
    for m in model_names:
        rows = exp2_per_subject[m]
        b = np.array([x["bal_acc"] for x in rows])
        e = np.array([x["per_exec_bal_acc"] for x in rows])
        f = np.array([x["active_macro_f1"] for x in rows])
        far = np.array([x["rest_far"] for x in rows])
        ci_b = bca_bootstrap_ci(b)
        ci_e = bca_bootstrap_ci(e)
        ci_f = bca_bootstrap_ci(f)
        ci_r = bca_bootstrap_ci(far)
        exp2_summary[m] = {
            "bal_acc_mean": float(np.mean(b)),
            "bal_acc_sd": float(np.std(b, ddof=1)),
            "bal_acc_median": float(np.median(b)),
            "bal_acc_iqr": [float(np.percentile(b, 25)), float(np.percentile(b, 75))],
            "bal_acc_ci95": list(ci_b),
            "per_exec_bal_acc_mean": float(np.mean(e)),
            "per_exec_bal_acc_sd": float(np.std(e, ddof=1)),
            "per_exec_bal_acc_ci95": list(ci_e),
            "active_macro_f1_mean": float(np.mean(f)),
            "active_macro_f1_sd": float(np.std(f, ddof=1)),
            "active_macro_f1_ci95": list(ci_f),
            "rest_far_mean": float(np.mean(far)),
            "rest_far_sd": float(np.std(far, ddof=1)),
            "rest_far_ci95": list(ci_r),
            "pooled_cm": pooled_cms[m].tolist(),
        }
        print(
            f"  {m:18s}: WinBal={np.mean(b)*100:5.2f}±{np.std(b,ddof=1)*100:4.2f}% "
            f"[{ci_b[0]*100:5.2f}, {ci_b[1]*100:5.2f}] | "
            f"ExecBal={np.mean(e)*100:5.2f}% | ActF1={np.mean(f)*100:5.2f}% | RestFAR={np.mean(far)*100:4.2f}%"
        )

    exp3_summary = {}
    print("\n--- EXP 3 Summary (N=27, 5-Fold Repetition-Grouped CV) ---")
    for m in cv_models:
        b = np.array([r["exp3"][m]["bal"] for r in subj_results])
        e = np.array([r["exp3"][m]["exec"] for r in subj_results])
        f = np.array([r["exp3"][m]["f1"] for r in subj_results])
        far = np.array([r["exp3"][m]["far"] for r in subj_results])
        ci_b = bca_bootstrap_ci(b)
        exp3_summary[m] = {
            "bal_acc_mean": float(np.mean(b)),
            "bal_acc_sd": float(np.std(b, ddof=1)),
            "bal_acc_ci95": list(ci_b),
            "per_exec_bal_acc_mean": float(np.mean(e)),
            "per_exec_bal_acc_sd": float(np.std(e, ddof=1)),
            "active_macro_f1_mean": float(np.mean(f)),
            "active_macro_f1_sd": float(np.std(f, ddof=1)),
            "rest_far_mean": float(np.mean(far)),
            "rest_far_sd": float(np.std(far, ddof=1)),
            "per_subject_bal_acc": [float(v) for v in b],
        }
        print(
            f"  {m:18s}: WinBal={np.mean(b)*100:5.2f}±{np.std(b,ddof=1)*100:4.2f}% "
            f"[{ci_b[0]*100:5.2f}, {ci_b[1]*100:5.2f}] | ExecBal={np.mean(e)*100:5.2f}% | ActF1={np.mean(f)*100:5.2f}% | RestFAR={np.mean(far)*100:4.2f}%"
        )

    exp4_summary = {}
    print("\n--- EXP 4 Summary (N=27, Stress Tests FP32 vs QAT) ---")
    for sname, _, _ in STRESS_SPECS:
        fv = np.array([r["exp4_fp32"][sname] for r in subj_results])
        qv = np.array([r["exp4_qat"][sname] for r in subj_results])
        exp4_summary[sname] = {
            "fp32_mean": float(np.mean(fv)),
            "fp32_sd": float(np.std(fv, ddof=1)),
            "qat_mean": float(np.mean(qv)),
            "qat_sd": float(np.std(qv, ddof=1)),
            "diff_qat_minus_fp32": float(np.mean(qv - fv)),
        }
        print(f"  {sname:14s}: FP32={np.mean(fv)*100:5.2f}±{np.std(fv,ddof=1)*100:4.2f}% | QAT={np.mean(qv)*100:5.2f}±{np.std(qv,ddof=1)*100:4.2f}%")

    l0 = np.array([r["zero_shot_bal"] for r in loso_results])
    l1 = np.array([r["one_rep_bal"] for r in loso_results])
    l2 = np.array([r["two_rep_bal"] for r in loso_results])
    l0e = np.array([r["zero_shot_exec"] for r in loso_results])
    l1e = np.array([r["one_rep_exec"] for r in loso_results])
    l2e = np.array([r["two_rep_exec"] for r in loso_results])
    exp5_summary = {
        "zero_shot_bal_mean": float(np.mean(l0)),
        "zero_shot_bal_sd": float(np.std(l0, ddof=1)),
        "zero_shot_bal_ci95": list(bca_bootstrap_ci(l0)),
        "zero_shot_exec_mean": float(np.mean(l0e)),
        "one_rep_bal_mean": float(np.mean(l1)),
        "one_rep_bal_sd": float(np.std(l1, ddof=1)),
        "one_rep_bal_ci95": list(bca_bootstrap_ci(l1)),
        "one_rep_exec_mean": float(np.mean(l1e)),
        "two_rep_bal_mean": float(np.mean(l2)),
        "two_rep_bal_sd": float(np.std(l2, ddof=1)),
        "two_rep_bal_ci95": list(bca_bootstrap_ci(l2)),
        "two_rep_exec_mean": float(np.mean(l2e)),
        "per_subject_0shot": [float(v) for v in l0],
        "per_subject_1rep": [float(v) for v in l1],
        "per_subject_2rep": [float(v) for v in l2],
    }
    print(
        f"\n--- EXP 5 Summary (27-Fold LOSO) ---\n"
        f"  0-shot: WinBal={np.mean(l0)*100:.2f}±{np.std(l0,ddof=1)*100:.2f}% (Exec {np.mean(l0e)*100:.2f}%)\n"
        f"  1-rep : WinBal={np.mean(l1)*100:.2f}±{np.std(l1,ddof=1)*100:.2f}% (Exec {np.mean(l1e)*100:.2f}%)\n"
        f"  2-rep : WinBal={np.mean(l2)*100:.2f}±{np.std(l2,ddof=1)*100:.2f}% (Exec {np.mean(l2e)*100:.2f}%)"
    )

    # --- EXP 6: Statistics, Storage Audit & Roofline ---
    fp32_vec = np.array([x["bal_acc"] for x in exp2_per_subject["CNN_FP32"]])
    dyn_vec = np.array([x["bal_acc"] for x in exp2_per_subject["CNN_Dynamic_INT8"]])
    ptq_vec = np.array([x["bal_acc"] for x in exp2_per_subject["CNN_Static_PTQ"]])
    qat_vec = np.array([x["bal_acc"] for x in exp2_per_subject["CNN_Static_QAT"]])
    lda_vec = np.array([x["bal_acc"] for x in exp2_per_subject["LDA"]])
    rf_vec = np.array([x["bal_acc"] for x in exp2_per_subject["RandomForest"]])

    tost_results = {
        "Dynamic_vs_FP32_1.0pct": tost_paired_equivalence(dyn_vec, fp32_vec, margin=0.010),
        "PTQ_vs_FP32_1.0pct": tost_paired_equivalence(ptq_vec, fp32_vec, margin=0.010),
        "PTQ_vs_FP32_1.5pct": tost_paired_equivalence(ptq_vec, fp32_vec, margin=0.015),
        "QAT_vs_FP32_1.0pct": tost_paired_equivalence(qat_vec, fp32_vec, margin=0.010),
        "QAT_vs_FP32_1.5pct": tost_paired_equivalence(qat_vec, fp32_vec, margin=0.015),
        "QAT_vs_LDA": tost_paired_equivalence(qat_vec, lda_vec, margin=0.015),
        "QAT_vs_RF": tost_paired_equivalence(qat_vec, rf_vec, margin=0.015),
        "CV_PTQ_vs_FP32_1.0pct": tost_paired_equivalence(
            np.array(exp3_summary["CNN_Static_PTQ"]["per_subject_bal_acc"]),
            np.array(exp3_summary["CNN_FP32"]["per_subject_bal_acc"]),
            margin=0.010,
        ),
        "CV_QAT_vs_FP32_1.0pct": tost_paired_equivalence(
            np.array(exp3_summary["CNN_Static_QAT"]["per_subject_bal_acc"]),
            np.array(exp3_summary["CNN_FP32"]["per_subject_bal_acc"]),
            margin=0.010,
        ),
    }

    score_mat = np.column_stack([lda_vec, rf_vec, fp32_vec, dyn_vec, ptq_vec, qat_vec])
    friedman_stat, friedman_p = stats.friedmanchisquare(*[score_mat[:, j] for j in range(6)])
    k_mod, n_sub = 6, 27
    iman_ff = ((n_sub - 1) * friedman_stat) / (n_sub * (k_mod - 1) - friedman_stat)
    iman_p = float(1.0 - stats.f.cdf(iman_ff, k_mod - 1, (k_mod - 1) * (n_sub - 1)))
    ranks_per_subj = np.array([stats.rankdata(-score_mat[i]) for i in range(n_sub)])
    avg_ranks = {m: float(r) for m, r in zip(model_names, np.mean(ranks_per_subj, axis=0))}

    pairs = []
    for i in range(k_mod):
        for j in range(i + 1, k_mod):
            d = score_mat[:, i] - score_mat[:, j]
            nz = d[np.abs(d) > 1e-12]
            p = float(stats.wilcoxon(nz).pvalue) if len(nz) > 0 else 1.0
            pairs.append((model_names[i], model_names[j], float(np.mean(d)), p))
    pairs_sorted = sorted(pairs, key=lambda x: x[3])
    holm_pairs = []
    m_tests = len(pairs_sorted)
    prev_adj = 0.0
    for idx, (m1, m2, md, p) in enumerate(pairs_sorted):
        adj = min(1.0, max(prev_adj, p * (m_tests - idx)))
        prev_adj = adj
        holm_pairs.append({"m1": m1, "m2": m2, "mean_diff": md, "p_raw": p, "p_holm": adj})

    snr_vec = np.array([subj_snr[s] for s in subjects])
    rho_fp32, p_rho_fp32 = stats.spearmanr(snr_vec, fp32_vec)
    rho_qat, p_rho_qat = stats.spearmanr(snr_vec, qat_vec)

    storage_audit = compute_storage_audit(
        artifact_sizes_kb["CNN_FP32"],
        artifact_sizes_kb["CNN_Dynamic_INT8"],
        artifact_sizes_kb["CNN_Static_QAT"],
    )
    roofline_w20 = compute_layerwise_profile_and_roofline(window_size=20)
    roofline_w30 = compute_layerwise_profile_and_roofline(window_size=30)

    print("\n--- EXP 6: Statistics, Storage & Roofline ---")
    print("  TOST QAT vs FP32 (±1.0%):", tost_results["QAT_vs_FP32_1.0pct"])
    print("  TOST PTQ vs FP32 (±1.0%):", tost_results["PTQ_vs_FP32_1.0pct"])
    print("  TOST CV QAT vs FP32 (±1.0%):", tost_results["CV_QAT_vs_FP32_1.0pct"])
    print(f"  Friedman chi2={friedman_stat:.2f} (p={friedman_p:.2e}), Iman-Davenport F_F={iman_ff:.2f} (p={iman_p:.2e})")
    print("  Avg ranks:", {k: round(v, 2) for k, v in avg_ranks.items()})
    print(f"  Spearman SNR vs QAT acc: rho={rho_qat:.3f} (p={p_rho_qat:.4f})")
    print(
        f"  Storage: FP32={storage_audit['pth_fp32_kb']:.2f} KB -> Dyn={storage_audit['pth_dyn_kb']:.2f} KB "
        f"-> Static={storage_audit['pth_static_kb']:.2f} KB (raw static={storage_audit['raw_static_kb']:.2f} KB, "
        f"f_q_obs={storage_audit['f_q_observed_from_pth']*100:.2f}%)"
    )
    print(f"  Roofline W=20: {roofline_w20['total_macs']:,} MACs ({roofline_w20['total_mflops']:.3f} MFLOPs)")
    for mcu in roofline_w20["mcus"]:
        print(
            f"    {mcu['platform']:30s}: {mcu['pred_latency_ms']:5.2f} ms | "
            f"{mcu['pred_energy_mj']:.3f} mJ | max10ms={mcu['max_mflops_10ms']:.2f} MFLOPs | mem_layers={mcu['mem_bound_layers']}"
        )

    payload = {
        "class_names": CLASS_NAMES,
        "subjects": subjects,
        "subject_snr_db": subj_snr,
        "total_windows_e2": int(total_windows_e2),
        "mean_windows_per_subject": float(total_windows_e2 / 27.0),
        "artifact_sizes_kb": artifact_sizes_kb,
        "host_latency_ms": host_latency_ms,
        "exp1_forensic_audit": exp1,
        "exp2_chronological_summary": exp2_summary,
        "exp2_chronological_per_subject": exp2_per_subject,
        "exp3_cv5_summary": exp3_summary,
        "exp4_stress_tests": exp4_summary,
        "exp5_loso": exp5_summary,
        "statistics": {
            "tost": tost_results,
            "friedman_chi2": float(friedman_stat),
            "friedman_p": float(friedman_p),
            "iman_davenport_ff": float(iman_ff),
            "iman_davenport_p": float(iman_p),
            "nemenyi_cd_k6_n27": 1.451,
            "avg_ranks": avg_ranks,
            "holm_pairwise_wilcoxon": holm_pairs,
            "spearman_snr_fp32": {"rho": float(rho_fp32), "p": float(p_rho_fp32)},
            "spearman_snr_qat": {"rho": float(rho_qat), "p": float(p_rho_qat)},
        },
        "storage_audit": storage_audit,
        "roofline_w20": roofline_w20,
        "roofline_w30": roofline_w30,
        "elapsed_seconds": time.time() - t0,
    }

    out_path = os.path.join(OUT_DIR, "experiment_results.json")
    with open(out_path, "w") as f:
        json.dump(payload, f, indent=2)
    print(f"\nDONE! Saved full results to {out_path} in {payload['elapsed_seconds']:.1f} s.")


if __name__ == "__main__":
    main()
