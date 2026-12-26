# Hardware-Aware Quantized 1D-CNN sEMG Decoder (Ninapro DB1)

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25658184.svg)](https://doi.org/10.5281/zenodo.25658184)

Reproducible code, statistical analysis, byte-level quantization storage audit, and per-layer microcontroller Roofline modeling for the IJORAS manuscript:

> **Hardware-Aware Quantized Convolutional Surface Electromyography Decoder with Byte-Level Storage Audit and Microcontroller Roofline Bounds**

- **Repository**: https://github.com/Evan-Lim/edge-semg-int8-decoder
- **Zenodo Archive**: https://doi.org/10.5281/zenodo.25658184

## Key Findings (All 27 Subjects, Ninapro DB1 Exercise B)

Five functional intent primitives from a single uninterrupted Exercise B (`E2`) session per subject (`1 KiB = 1,024 bytes`, `1 MiB = 1,024 KiB`):
- Class 0: `Rest` (local E2 `restimulus = 0`, global DB1 `0`)
- Class 1: `Hand Opening` — Abduction of all fingers (local `5`, global `17`)
- Class 2: `Closed Fist (Power Grasp)` — Fingers flexed together in fist (local `6`, global `18`)
- Class 3: `Wrist Flexion` (local `13`, global `25`)
- Class 4: `Wrist Extension` (local `14`, global `26`)

| Model Variant | Serialized / Raw Payload | Chrono. Window Bal. Acc. (95% BCa CI) | Chrono. Exec. Bal. Acc. | Active Macro-F1 | Rest FAR | 5-Fold Rep. CV Bal. Acc. |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| LDA (50 TD features) | 3.7 KiB / 1.0 KiB | 82.16 +/- 4.83% [80.4, 83.9] | 97.59% | 81.23% | 2.47% | 83.33 +/- 3.64% |
| Random Forest (200 trees) | 6.95 MiB / 6.79 MiB | 85.96 +/- 6.28% [83.5, 88.1] | 96.91% | 83.27% | 5.01% | 87.00 +/- 4.01% |
| 1D-CNN FP32 | 172.6 KiB / 164.1 KiB | 85.11 +/- 5.02% [83.2, 86.9] | 95.99% | 82.41% | 9.11% | 86.41 +/- 3.63% |
| 1D-CNN Dynamic INT8 (Linear only) | 149.2 KiB / 139.2 KiB | 85.10 +/- 5.04% [83.2, 86.9] | 96.23% | 82.40% | 9.08% | Omitted (FP32 Conv1d) |
| 1D-CNN Full Static INT8 PTQ | 56.2 KiB / 42.5 KiB | 84.63 +/- 5.37% [82.6, 86.6] | 95.37% | 82.16% | 11.35% | 86.20 +/- 3.74% |
| **1D-CNN Full INT8 QAT** | **56.2 KiB / 42.5 KiB** | **85.29 +/- 5.03% [83.4, 87.1]** | **96.17%** | **82.70%** | **8.65%** | **86.36 +/- 3.71%** |

- **Storage Audit**: Explains why PyTorch dynamic quantization yields only 13.57% savings (silently skipping `Conv1d`, which holds 79.15% of weights), whereas BatchNorm-folded full static INT8 QAT achieves **3.07x serialized** (56.2 KiB `.pth`) and **3.86x analytical raw INT8 payload** (42.5 KiB) compression with **1.69 KiB** INT8 peak live activation plus partial im2col scratch SRAM.
- **Statistical Equivalence**: Full INT8 QAT provides formal paired TOST evidence of equivalence to FP32 within +/-1.0% on both chronological splitting (`p = 0.00081`) and 5-fold repetition-grouped CV (`p < 0.0001`), avoiding the -13.44 pp PTQ clipping collapse observed on Subject S9.
- **Per-Layer MCU Roofline** (224,832 MACs / 0.450 MOPs for a 200 ms window, calibrated to CMSIS-NN for Cortex-M7 with conservative platform-specific efficiencies across the remaining cores): Projects **0.72 ms** (ESP32-S3) to **7.96 ms** (64 MHz Cortex-M4F) inference and **0.12 to 0.67 mJ** per frame within an average-case 200 ms closed-loop rehabilitation budget.

## Repository Structure

```text
├── src/
│   ├── dataset.py                   # Leakage-free DB1 loader, repetition splitter & TD features
│   ├── model.py                     # EMGDecoderCNN, PTQ/QAT wrappers, storage audit & Roofline model
│   ├── run_experiments.py           # Full 27-subject suite (Exp 1–6) with stage checkpointing
│   ├── generate_figures.py          # Generates 300-DPI Figures 1–4 from experiment_results.json
│   └── build_ijoras_manuscript.py   # Populates official IJORAS v14 .docx template directly
├── figures/                         # Publication-grade 300-DPI PNG figures
├── results/
│   ├── experiment_results.json      # Complete machine-verified 27-subject outputs & statistics
│   └── references_verified.json     # Live Crossref/arXiv verified reference metadata
├── requirements.txt
├── requirements-lock.txt            # Exact pinned environment (Python 3.14.4, PyTorch 2.16.0+cpu, scikit-learn 1.10.0)
└── LICENSE
```

## Reproducing All Results

1. Obtain Ninapro DB1 (`S1`–`S27`) from the official [Ninapro Repository](https://ninapro.hevs.ch/) and set `DB1_ROOT` in `src/run_experiments.py`.
2. Install dependencies (or use `requirements-lock.txt` for the exact pinned experiment environment: Python 3.14.4, PyTorch 2.16.0+cpu, scikit-learn 1.10.0, SciPy 1.18.1, NumPy 2.5.5):
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   pip install -r requirements-lock.txt
   ```
3. Run the complete 27-subject experimental suite, figure generator, and manuscript builder:
   ```bash
   python src/run_experiments.py
   python src/generate_figures.py
   python src/build_ijoras_manuscript.py
   ```

## License

Code is released under the MIT License. The Ninapro DB1 dataset remains governed by its original academic license (Atzori et al., *Scientific Data*, 2014).
