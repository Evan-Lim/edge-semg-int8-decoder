# Hardware-Aware Quantized 1D-CNN sEMG Decoder (Ninapro DB1)

Reproducible code, statistical analysis, byte-level quantization storage audit, and per-layer microcontroller Roofline modeling for the IJORAS manuscript:

> **Hardware-Aware Quantized Convolutional Surface Electromyography Decoder with Byte-Level Storage Audit and Microcontroller Roofline Bounds**

## Key Findings (All 27 Subjects, Ninapro DB1 Exercise B)

| Model Variant | Serialized / Raw Flash | Chrono. Window Bal. Acc. (95% BCa CI) | Chrono. Exec. Bal. Acc. | Active Macro-F1 | Rest FAR | 5-Fold Rep. CV Bal. Acc. |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| LDA (50 TD features) | 4.8 KB / 2.2 KB | 82.16 +/- 4.83% [80.4, 83.9] | 97.59% | 81.23% | 2.47% | 83.33 +/- 3.64% |
| Random Forest (200 trees) | >3.2 MB | 85.96 +/- 6.28% [83.5, 88.1] | 96.91% | 83.27% | 5.01% | 87.00 +/- 4.01% |
| 1D-CNN FP32 | 172.6 KB / 164.1 KB | 85.11 +/- 5.02% [83.2, 86.9] | 95.99% | 82.41% | 9.11% | 86.41 +/- 3.63% |
| 1D-CNN Dynamic INT8 (Linear only) | 149.2 KB / 139.2 KB | 85.10 +/- 5.04% [83.2, 86.9] | 96.23% | 82.40% | 9.08% | — |
| 1D-CNN Full Static INT8 PTQ | 56.2 KB / 42.5 KB | 84.63 +/- 5.37% [82.6, 86.6] | 95.37% | 82.16% | 11.35% | 86.20 +/- 3.74% |
| **1D-CNN Full INT8 QAT** | **56.2 KB / 42.5 KB** | **85.29 +/- 5.03% [83.4, 87.1]** | **96.17%** | **82.70%** | **8.65%** | **86.36 +/- 3.71%** |

- **Storage Audit**: Explains why PyTorch dynamic quantization yields only 13.57% savings (silently skipping `Conv1d`, which holds 79.15% of weights), whereas BatchNorm-folded full static INT8 QAT achieves **3.07x serialized** (56.2 KB `.pth`) and **3.86x raw binary Flash** (42.5 KB) compression.
- **Statistical Equivalence**: Full INT8 QAT passes formal paired TOST equivalence to FP32 within +/-1.0% on both chronological splitting (`p = 0.00081`) and 5-fold repetition-grouped CV (`p < 0.0001`), eliminating the -13.44 pp PTQ clipping failure observed on Subject S9.
- **Per-Layer MCU Roofline** (224,832 MACs / 0.450 MFLOPs for a 200 ms window, calibrated to CMSIS-NN): Projects **0.72 ms** (ESP32-S3) to **7.96 ms** (64 MHz Cortex-M4F) inference and **0.12 to 0.67 mJ** per frame within a 200 ms closed-loop rehabilitation budget.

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
├── IJORAS_Manuscript_sEMG_Decoder.docx
├── IJORAS_Manuscript_sEMG_Decoder_BLINDED.docx
├── requirements.txt
└── LICENSE
```

## Reproducing All Results

1. Obtain Ninapro DB1 (`S1`–`S27`) from the official [Ninapro Repository](https://ninapro.hevs.ch/) and set `DB1_ROOT` in `src/run_experiments.py`.
2. Install dependencies:
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   pip install -r requirements.txt
   ```
3. Run the complete 27-subject experimental suite, figure generator, and manuscript builder:
   ```bash
   python src/run_experiments.py
   python src/generate_figures.py
   python src/build_ijoras_manuscript.py
   ```

## License

Code is released under the MIT License. The Ninapro DB1 dataset remains governed by its original academic license (Atzori et al., *Scientific Data*, 2014).
