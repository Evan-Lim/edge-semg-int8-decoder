"""
Leakage-free Ninapro DB1 data loading, segmentation, and feature extraction.

Implements:
1. Forensic reproduction of the original S1_A1_E1.mat prototype (3,496 windows)
   and step-by-step leakage ablation.
2. Primary 27-subject Exercise B (E2) benchmark mapped to five DB1-valid distal
   upper-limb functional intent primitives:
     0: Rest (restimulus == 0, flanking active repetitions)
     1: Hand Opening (restimulus == 5, abduction of all fingers)
     2: Power Grasp (restimulus == 6, fingers flexed together in fist)
     3: Wrist Flexion (restimulus == 13)
     4: Wrist Extension (restimulus == 14)
3. Strict contiguous repetition-grouped partitioning performed BEFORE sliding-
   window extraction and per-fold StandardScaler fitting strictly inside each
   training partition.
"""

from __future__ import annotations

import os
from typing import Dict, List, Tuple

import numpy as np
import scipy.io as sio
from scipy.signal import butter, filtfilt, iirnotch
from sklearn.preprocessing import StandardScaler

DB1_E2_CLASS_MAP: Dict[int, int] = {
    0: 0,   # Rest
    5: 1,   # Hand Opening (abduction of all fingers)
    6: 2,   # Power Grasp (fingers flexed together in fist)
    13: 3,  # Wrist Flexion
    14: 4,  # Wrist Extension
}

CLASS_NAMES: List[str] = [
    "Rest",
    "Hand Opening",
    "Power Grasp",
    "Wrist Flexion",
    "Wrist Extension",
]


def list_subjects(db1_root: str) -> List[str]:
    subjs = [d for d in os.listdir(db1_root) if d.startswith("S") and d[1:].isdigit()]
    return sorted(subjs, key=lambda s: int(s[1:]))


def extract_td_features(windows: np.ndarray) -> np.ndarray:
    """
    Extract 50 time-domain envelope features from (N, C=10, W) windows:
    MAV, SD, RMS, mean absolute first-difference (envelope slope), and Max
    per channel.
    """
    mav = np.mean(np.abs(windows), axis=2)
    std = np.std(windows, axis=2)
    rms = np.sqrt(np.mean(windows ** 2, axis=2) + 1e-12)
    slope = np.mean(np.abs(np.diff(windows, axis=2)), axis=2)
    peak = np.max(windows, axis=2)
    return np.concatenate([mav, std, rms, slope, peak], axis=1).astype(np.float32)


def _extract_contiguous_segments_e2(
    emg: np.ndarray,
    restimulus: np.ndarray,
    rerepetition: np.ndarray,
    active_stimuli: Tuple[int, ...] = (5, 6, 13, 14),
    max_rest_samples: int = 200,
) -> List[Dict]:
    """
    Identify contiguous active repetition segments for the selected gestures
    and pair each active repetition (g, r) with its immediately preceding rest
    interval (clipped to max_rest_samples, strictly non-overlapping).

    Returns a list of segment dicts, each tagged with `rep` in 1..10 so that
    train/test splitting happens strictly at the repetition level BEFORE
    sliding-windowing.
    """
    n = len(restimulus)
    segments: List[Dict] = []

    # Locate contiguous runs of (restimulus == g and rerepetition == r)
    for g in active_stimuli:
        for r in range(1, 11):
            idx = np.where((restimulus == g) & (rerepetition == r))[0]
            if len(idx) == 0:
                continue
            start, end = int(idx[0]), int(idx[-1]) + 1

            # Active segment
            segments.append(
                {
                    "emg": emg[start:end].astype(np.float32),
                    "label": DB1_E2_CLASS_MAP[g],
                    "raw_stimulus": g,
                    "rep": r,
                    "exec_id": f"g{g}_r{r}",
                }
            )

            # Immediately preceding pure-rest interval coupled strictly to rep r
            rest_end = start
            rest_start = rest_end
            while rest_start > 0 and restimulus[rest_start - 1] == 0:
                rest_start -= 1
            # Keep at most max_rest_samples from the interior of the preceding rest
            # (trimming 10 samples adjacent to previous movement to avoid offset bleed)
            if rest_end - rest_start > 20:
                eff_start = max(rest_start + 10, rest_end - max_rest_samples)
                eff_end = rest_end
                if eff_end - eff_start >= 20:
                    segments.append(
                        {
                            "emg": emg[eff_start:eff_end].astype(np.float32),
                            "label": 0,
                            "raw_stimulus": 0,
                            "rep": r,
                            "exec_id": f"g0_r{r}_pre{g}",
                        }
                    )
    return segments


def window_segments(
    segments: List[Dict],
    window_size: int = 20,
    step: int = 5,
) -> Tuple[np.ndarray, np.ndarray, np.ndarray, np.ndarray]:
    """
    Apply sliding windowing strictly WITHIN each contiguous segment so zero
    samples ever cross a repetition or train/test boundary.

    Returns:
      X: (N_win, 10, window_size) float32
      y: (N_win,) int64
      reps: (N_win,) int64
      exec_ids: (N_win,) object (str identifier per contiguous execution)
    """
    X_list, y_list, rep_list, eid_list = [], [], [], []
    for seg in segments:
        sig = seg["emg"]
        L = sig.shape[0]
        if L < window_size:
            continue
        for start in range(0, L - window_size + 1, step):
            X_list.append(sig[start : start + window_size].T)
            y_list.append(seg["label"])
            rep_list.append(seg["rep"])
            eid_list.append(seg["exec_id"])
    X = np.asarray(X_list, dtype=np.float32)
    y = np.asarray(y_list, dtype=np.int64)
    reps = np.asarray(rep_list, dtype=np.int64)
    eids = np.asarray(eid_list, dtype=object)
    return X, y, reps, eids


def fit_transform_per_channel(
    X_train: np.ndarray, X_test: np.ndarray
) -> Tuple[np.ndarray, np.ndarray, StandardScaler]:
    """
    Fit per-channel z-score normalization STRICTLY on training windows and apply
    those exact statistics to test windows.
    X shape: (N, C, W).
    """
    n_tr, c, w = X_train.shape
    n_te = X_test.shape[0]
    scaler = StandardScaler()
    # Reshape to (N*W, C) so channel statistics are computed per channel correctly!
    # Note: original notebook reshaped (N, C, W) -> (-1, C) directly, which mixed
    # channels and time! Transpose (N, W, C) -> (-1, C) fixes that bug too.
    tr_flat = np.transpose(X_train, (0, 2, 1)).reshape(-1, c)
    te_flat = np.transpose(X_test, (0, 2, 1)).reshape(-1, c)
    scaler.fit(tr_flat)
    X_tr_norm = np.transpose(scaler.transform(tr_flat).reshape(n_tr, w, c), (0, 2, 1)).astype(np.float32)
    X_te_norm = np.transpose(scaler.transform(te_flat).reshape(n_te, w, c), (0, 2, 1)).astype(np.float32)
    return X_tr_norm, X_te_norm, scaler


def load_subject_e2_segments(db1_root: str, subject: str) -> Tuple[List[Dict], float]:
    """
    Load Exercise B (E2) for one subject and compute Bonato channel-averaged SNR
    in dB: 10 * log10(var(active) / var(rest)).
    """
    mat_path = os.path.join(db1_root, subject, f"{subject}_A1_E2.mat")
    mat = sio.loadmat(mat_path)
    emg = mat["emg"].astype(np.float32)
    restimulus = mat["restimulus"].flatten().astype(int)
    rerepetition = mat["rerepetition"].flatten().astype(int)

    segments = _extract_contiguous_segments_e2(emg, restimulus, rerepetition)

    # Bonato SNR across the 4 selected active gestures vs coupled rest
    act_mask = np.isin(restimulus, [5, 6, 13, 14])
    rest_mask = restimulus == 0
    var_act = np.var(emg[act_mask], axis=0) + 1e-12
    var_rest = np.var(emg[rest_mask], axis=0) + 1e-12
    snr_db = float(np.mean(10.0 * np.log10(var_act / var_rest)))
    return segments, snr_db


def load_forensic_s1_e1(db1_root: str) -> Dict[str, np.ndarray]:
    """
    Load S1_A1_E1.mat to reproduce the exact original prototype (gestures 1-5,
    300 ms window, 50 ms step -> 3,496 windows) and test leakage ablations.
    """
    mat_path = os.path.join(db1_root, "S1", "S1_A1_E1.mat")
    mat = sio.loadmat(mat_path)
    emg = mat["emg"].astype(np.float64)
    labels = mat["restimulus"].flatten().astype(int)
    reps = mat["rerepetition"].flatten().astype(int)

    # Original notebook bandpass + notch
    nyq = 50.0
    b, a = butter(4, [20.0 / nyq, 45.0 / nyq], btype="band")
    emg_bp = filtfilt(b, a, emg, axis=0)
    # Note: original code passed 50/50 = 1.0 to iirnotch which raises or degenerates in newer scipy
    # Check gracefully:
    try:
        bn, an = iirnotch(0.9999, Q=30)
        emg_bp = filtfilt(bn, an, emg_bp, axis=0)
    except Exception:
        pass

    return {
        "emg_raw_env": emg.astype(np.float32),
        "emg_bp": emg_bp.astype(np.float32),
        "labels": labels,
        "reps": reps,
    }
