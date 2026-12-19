# Week 3 — Unsupervised Learning & Model Evaluation

**AI Pioneers Internship (YuvaIntern)**  
Comprehensive technical study covering EDA, multicollinearity, PCA & t-SNE dimensionality reduction, K-Means & Hierarchical Clustering (Ward, Complete, Average, Single), 5-Fold Stratified Cross-Validation, classification metrics, ROC-AUC, Precision-Recall, threshold optimization, hyperparameter tuning (`GridSearchCV`), learning curves, feature importance, and false-negative error analysis on the **Breast Cancer Wisconsin (Diagnostic)** dataset (`569 × 30`, 0 missing values).

## Deliverable
- **[Week3_Model_Evaluation_Report.docx](Week3_Model_Evaluation_Report.docx)** — **~23-page continuously formatted report** (**479.8 KB / 0.469 MB**, well under the 2 MB limit) with **14 figures**, **35 tables**, **10 chapters**, **Appendices A & B**, and proper Word pagination controls (`keepNext`, `cantSplit`, repeating `tblHeader`).

## Project Structure
```text
Week 3/
├── src/
│   ├── run_analysis.py          # Expanded ML pipeline, metrics, JSON/CSV & 14 PNG figures
│   └── build_report.py          # Dynamic continuous-flow OOXML DOCX generator
├── outputs/
│   ├── figures/                 # 14 optimized 145–150 DPI quantized PNGs (~399 KB total)
│   ├── results.json             # Complete structured metrics, loadings, sweeps & errors
│   ├── clustering_metrics.csv   # K-Means vs. Hierarchical Ward summary
│   └── model_evaluation.csv     # Extended CV, tuning & held-out test metrics
├── Week3_Model_Evaluation_Report.docx
├── .gitignore
├── requirements.txt
└── README.md
```

## Quick Run
```powershell
pip install -r requirements.txt
python src/run_analysis.py
python src/build_report.py
```

## Key Results Summary
- **EDA & Correlation**: 357 Benign (`62.7%`) / 212 Malignant (`37.3%`), 0 missing, 0 duplicates, **21 collinear pairs** with `|r| ≥ 0.90`.
- **PCA**: `PC1 + PC2 = 63.24%`; **`10 PCs = 95.16%`** (`−67%` dimensionality); `17 PCs = 99%`.
- **Clustering (`k = 2`, unsupervised)**:
  - **K-Means (30D)**: Silhouette `0.3450`, DB `1.3123`, CH `267.7`, ARI **`0.6707`**, Aligned Acc **`91.04%`**.
  - **Hierarchical Ward**: 30D ARI `0.5750` (`88.05%`) → 2D PCA ARI **`0.6594`** (`90.69%`). Complete/Average/Single linkage isolate outliers (`Silhouette 0.63–0.66`, `ARI ≈ 0.00`).
- **Supervised Evaluation (`1 = Malignant`, 5-Fold Stratified CV + `GridSearchCV`, Test `n = 114`)**:
  - **Logistic Regression** *(selected strictly by CV ROC-AUC `0.9959 ± 0.0046`)*: Test Acc `97.37%`, Prec `97.56%`, Recall `95.24%`, Spec `98.61%`, F1 `96.39%`, MCC `0.9433`, ROC-AUC **`0.9960`** (`TN=71, FP=1, FN=2, TP=40`). Threshold `0.30` lifts Recall to **`97.62%`** (`1 FP / 1 FN`).
  - **SVC (RBF)**: CV AUC `0.9957`, Test F1 `97.56%`, Test AUC `0.9974`.
  - **PCA (95%) + LogReg**: CV AUC `0.9945`, Test F1 `97.56%`, Test AUC `0.9977` (10 PCs only).
  - **Random Forest**: CV AUC `0.9890`, Test F1 `96.30%`, Test AUC `0.9929`.
