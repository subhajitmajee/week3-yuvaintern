"""
Week 3: Unsupervised Learning & Model Evaluation — Comprehensive Analysis Pipeline
Dataset: Breast Cancer Wisconsin (Diagnostic) — 569 samples, 30 numeric features.

Generates rich statistical tables, clustering comparisons, dimensionality reduction
experiments, leak-free cross-validation, hyperparameter tuning, threshold analysis,
learning curves, error profiles, and 14 optimized publication-grade PNG figures
sized cleanly so the full 20+ page DOCX report stays well under 2 MB.
"""

import json
import os
import tempfile
import warnings
from pathlib import Path

os.environ.setdefault("MPLCONFIGDIR", str(Path(tempfile.gettempdir()) / "mpl_cache"))
warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=UserWarning)

import matplotlib

matplotlib.use("Agg")
import matplotlib.colors as mcolors
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.gridspec import GridSpec
from PIL import Image
from scipy.cluster.hierarchy import dendrogram, linkage, set_link_color_palette
from sklearn.cluster import AgglomerativeClustering, KMeans
from sklearn.datasets import load_breast_cancer
from sklearn.decomposition import PCA
from sklearn.ensemble import RandomForestClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.manifold import TSNE
from sklearn.metrics import (
    accuracy_score,
    adjusted_rand_score,
    average_precision_score,
    balanced_accuracy_score,
    calinski_harabasz_score,
    cohen_kappa_score,
    confusion_matrix,
    davies_bouldin_score,
    f1_score,
    matthews_corrcoef,
    normalized_mutual_info_score,
    precision_recall_curve,
    precision_score,
    recall_score,
    roc_auc_score,
    roc_curve,
    silhouette_samples,
    silhouette_score,
)
from sklearn.model_selection import (
    GridSearchCV,
    StratifiedKFold,
    cross_validate,
    learning_curve,
    train_test_split,
)
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler
from sklearn.svm import SVC

# ---------------------------------------------------------------------------
# Config & Visual Theme
# ---------------------------------------------------------------------------
RANDOM_STATE = 42
ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "outputs"
FIG_DIR = OUT_DIR / "figures"

PALETTE = {
    "navy": "#1B365D",
    "teal": "#0D9488",
    "coral": "#DC4C64",
    "blue": "#2563EB",
    "amber": "#D97706",
    "purple": "#7C3AED",
    "slate": "#64748B",
    "light_gray": "#E2E8F0",
    "bg_tint": "#F8FAFC",
    "dark": "#1E293B",
}

plt.rcParams.update(
    {
        "font.family": "DejaVu Sans",
        "font.size": 8.8,
        "axes.titlesize": 10.2,
        "axes.titleweight": "bold",
        "axes.titlecolor": PALETTE["navy"],
        "axes.labelsize": 8.8,
        "axes.labelcolor": PALETTE["dark"],
        "axes.edgecolor": "#CBD5E1",
        "axes.linewidth": 0.8,
        "xtick.color": PALETTE["slate"],
        "ytick.color": PALETTE["slate"],
        "grid.color": "#E2E8F0",
        "grid.linewidth": 0.65,
        "figure.facecolor": "white",
        "axes.facecolor": "white",
        "legend.frameon": True,
        "legend.facecolor": "white",
        "legend.edgecolor": "#CBD5E1",
        "legend.fontsize": 7.6,
    }
)


def save_optimized_fig(fig: plt.Figure, filename: str, dpi: int = 150, colors: int = 128) -> str:
    """Save figure tightly and quantize PNG palette to stay crisp and tiny (< 2 MB DOCX)."""
    path = FIG_DIR / filename
    fig.savefig(path, dpi=dpi, bbox_inches="tight", facecolor="white", pad_inches=0.12)
    plt.close(fig)
    with Image.open(path) as img:
        quantized = img.convert("RGB").quantize(colors=colors, method=Image.Quantize.MEDIANCUT)
        quantized.save(path, format="PNG", optimize=True)
    return str(path)


def align_binary_labels(y_true: np.ndarray, clusters: np.ndarray) -> np.ndarray:
    """Align binary cluster IDs to true labels strictly post-hoc for visual comparison."""
    return clusters if accuracy_score(y_true, clusters) >= accuracy_score(y_true, 1 - clusters) else (1 - clusters)


def cluster_purity(y_true: np.ndarray, clusters: np.ndarray) -> float:
    cm = confusion_matrix(y_true, clusters)
    return float(np.sum(np.max(cm, axis=0)) / np.sum(cm))


def eval_clustering(X_space: np.ndarray, y_true: np.ndarray, labels: np.ndarray, name: str) -> dict:
    aligned = align_binary_labels(y_true, labels)
    return {
        "method": name,
        "silhouette": round(float(silhouette_score(X_space, labels)), 4),
        "davies_bouldin": round(float(davies_bouldin_score(X_space, labels)), 4),
        "calinski_harabasz": round(float(calinski_harabasz_score(X_space, labels)), 1),
        "ari": round(float(adjusted_rand_score(y_true, labels)), 4),
        "nmi": round(float(normalized_mutual_info_score(y_true, labels)), 4),
        "purity": round(cluster_purity(y_true, labels), 4),
        "aligned_accuracy": round(float(accuracy_score(y_true, aligned)), 4),
        "counts": {
            "benign_cluster": int(np.sum(aligned == 0)),
            "malignant_cluster": int(np.sum(aligned == 1)),
        },
    }


def main() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    figures = {}

    # -----------------------------------------------------------------------
    # 1. Load Dataset & Exploratory Data Analysis (EDA)
    # -----------------------------------------------------------------------
    raw = load_breast_cancer(as_frame=True)
    X: pd.DataFrame = raw.data.copy()
    # Clinically intuitive positive class: 1 = Malignant, 0 = Benign
    y: np.ndarray = (raw.target.to_numpy() == 0).astype(int)
    feature_names = list(X.columns)

    n_samples, n_features = X.shape
    n_missing = int(X.isna().sum().sum())
    n_duplicates = int(X.duplicated().sum())
    n_benign = int(np.sum(y == 0))
    n_malignant = int(np.sum(y == 1))

    # Mean-group features (10) + select Worst features for descriptive summary
    summary_cols = [
        "mean radius", "mean texture", "mean perimeter", "mean area",
        "mean smoothness", "mean compactness", "mean concavity",
        "mean concave points", "mean symmetry", "mean fractal dimension",
        "worst radius", "worst perimeter", "worst area", "worst concavity", "worst concave points",
    ]
    desc_rows = []
    for col in summary_cols:
        s = X[col]
        b_mean = float(s[y == 0].mean())
        m_mean = float(s[y == 1].mean())
        desc_rows.append(
            {
                "feature": col,
                "mean": round(float(s.mean()), 3),
                "std": round(float(s.std()), 3),
                "min": round(float(s.min()), 3),
                "median": round(float(s.median()), 3),
                "max": round(float(s.max()), 3),
                "benign_mean": round(b_mean, 3),
                "malignant_mean": round(m_mean, 3),
                "ratio_m_to_b": round(m_mean / b_mean, 2) if b_mean != 0 else 0.0,
            }
        )

    # Top IQR outlier counts
    outlier_summary = []
    for col in feature_names:
        q1, q3 = X[col].quantile(0.25), X[col].quantile(0.75)
        iqr = q3 - q1
        cnt = int(((X[col] < q1 - 1.5 * iqr) | (X[col] > q3 + 1.5 * iqr)).sum())
        outlier_summary.append({"feature": col, "outliers": cnt, "pct": round(100.0 * cnt / n_samples, 1)})
    outlier_summary.sort(key=lambda d: d["outliers"], reverse=True)

    # Pearson correlations (top correlated pairs)
    corr = X.corr()
    pairs = []
    for i in range(n_features):
        for j in range(i + 1, n_features):
            r_val = float(corr.iloc[i, j])
            pairs.append((feature_names[i], feature_names[j], r_val))
    pairs.sort(key=lambda x: abs(x[2]), reverse=True)
    top_corr_pairs = [
        {"f1": a, "f2": b, "r": round(r, 4)} for a, b, r in pairs[:10]
    ]
    n_high_corr_pairs = sum(1 for _, _, r in pairs if abs(r) >= 0.90)

    # Figure 1: EDA Overview (Class Distribution + 4 Key Feature Distributions)
    fig = plt.figure(figsize=(9.2, 3.6))
    gs = GridSpec(2, 3, width_ratios=[0.95, 1.0, 1.0], wspace=0.32, hspace=0.46)

    ax_cls = fig.add_subplot(gs[:, 0])
    cls_bars = ax_cls.bar(["Benign\n(Label 0)", "Malignant\n(Label 1)"], [n_benign, n_malignant], color=[PALETTE["teal"], PALETTE["coral"]], width=0.58, zorder=3)
    for bar, cnt, pct in zip(cls_bars, [n_benign, n_malignant], [n_benign / n_samples * 100, n_malignant / n_samples * 100]):
        ax_cls.text(bar.get_x() + bar.get_width() / 2, cnt + 10, f"n = {cnt}\n({pct:.1f}%)", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=PALETTE["dark"])
    ax_cls.set_ylim(0, 440)
    ax_cls.set_ylabel("Sample Count")
    ax_cls.set_title("A. Class Balance", fontsize=9.8)
    ax_cls.grid(True, axis="y", zorder=0)
    ax_cls.spines["top"].set_visible(False)
    ax_cls.spines["right"].set_visible(False)

    key_eda_feats = [
        ("mean radius", "B. Mean Radius (mm)"),
        ("mean concave points", "C. Mean Concave Points"),
        ("worst area", "D. Worst Area (mm²)"),
        ("mean texture", "E. Mean Texture"),
    ]
    positions = [(0, 1), (0, 2), (1, 1), (1, 2)]
    for (col, title), (ri, ci) in zip(key_eda_feats, positions):
        ax = fig.add_subplot(gs[ri, ci])
        ax.hist(X[col][y == 0], bins=22, alpha=0.68, color=PALETTE["teal"], density=True, label="Benign")
        ax.hist(X[col][y == 1], bins=22, alpha=0.68, color=PALETTE["coral"], density=True, label="Malignant")
        ax.set_title(title, fontsize=8.7, pad=4)
        ax.set_yticks([])
        ax.tick_params(axis="x", labelsize=7.4)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_visible(False)
        if ri == 0 and ci == 2:
            ax.legend(loc="upper right", fontsize=7.0)

    figures["eda_overview"] = save_optimized_fig(fig, "eda_overview.png", dpi=150, colors=64)

    # Figure 2: Correlation Heatmap (10 Mean Features + 5 Key Worst Features)
    hm_cols = [
        "mean radius", "mean texture", "mean perimeter", "mean area",
        "mean smoothness", "mean compactness", "mean concavity", "mean concave points",
        "mean symmetry", "mean fractal dimension", "worst radius", "worst area",
        "worst concavity", "worst concave points",
    ]
    short_hm = [c.replace("mean ", "M:").replace("worst ", "W:").replace("fractal dimension", "frac. dim").replace("concave points", "conc. pts") for c in hm_cols]
    corr_sub = X[hm_cols].corr().to_numpy()

    fig, ax = plt.subplots(figsize=(8.0, 5.2))
    cmap_div = mcolors.LinearSegmentedColormap.from_list("div", [PALETTE["coral"], "#FFFFFF", PALETTE["navy"]])
    im = ax.imshow(corr_sub, cmap=cmap_div, vmin=-1, vmax=1, aspect="auto")
    cbar = fig.colorbar(im, ax=ax, fraction=0.036, pad=0.025)
    cbar.set_label("Pearson Correlation (r)", fontsize=8.5)
    cbar.ax.tick_params(labelsize=7.5)
    ax.set_xticks(np.arange(len(short_hm)))
    ax.set_yticks(np.arange(len(short_hm)))
    ax.set_xticklabels(short_hm, rotation=42, ha="right", fontsize=7.3)
    ax.set_yticklabels(short_hm, fontsize=7.3)
    for i in range(len(short_hm)):
        for j in range(len(short_hm)):
            v = corr_sub[i, j]
            if abs(v) >= 0.70 or i == j:
                ax.text(j, i, f"{v:.2f}", ha="center", va="center", fontsize=5.8, color="white" if abs(v) > 0.62 else PALETTE["dark"], fontweight="bold")
    ax.set_title("Pearson Correlation Matrix (Selected Mean & Worst Features; r ≥ 0.70 Annotated)", pad=8, fontsize=9.8)
    figures["correlation_heatmap"] = save_optimized_fig(fig, "correlation_heatmap.png", dpi=145, colors=128)

    # -----------------------------------------------------------------------
    # 2. Standardization, PCA & t-SNE Dimensionality Reduction
    # -----------------------------------------------------------------------
    scaler_unsup = StandardScaler()
    X_scaled = scaler_unsup.fit_transform(X)

    pca_full = PCA(random_state=RANDOM_STATE)
    X_pca_full = pca_full.fit_transform(X_scaled)
    exp_var = pca_full.explained_variance_ratio_
    cum_var = np.cumsum(exp_var)
    eig_vals = pca_full.explained_variance_

    n_comp_90 = int(np.argmax(cum_var >= 0.90) + 1)
    n_comp_95 = int(np.argmax(cum_var >= 0.95) + 1)
    n_comp_99 = int(np.argmax(cum_var >= 0.99) + 1)
    X_pca_2d = X_pca_full[:, :2]

    pca_table_rows = [
        {
            "pc": f"PC{i+1}",
            "eigenvalue": round(float(eig_vals[i]), 3),
            "var_pct": round(float(exp_var[i] * 100), 2),
            "cum_var_pct": round(float(cum_var[i] * 100), 2),
        }
        for i in range(12)
    ]

    pc_loadings = {}
    for pc_i in range(3):
        idx_top = np.argsort(np.abs(pca_full.components_[pc_i]))[::-1][:6]
        pc_loadings[f"PC{pc_i+1}"] = [
            {"feature": feature_names[k], "loading": round(float(pca_full.components_[pc_i, k]), 3)}
            for k in idx_top
        ]

    # Figure 3: PCA Scree & Cumulative Variance
    fig, ax1 = plt.subplots(figsize=(7.6, 3.0))
    n_show = 15
    pcs = np.arange(1, n_show + 1)
    ax1.bar(pcs, exp_var[:n_show] * 100, color=[PALETTE["navy"] if i < 2 else "#94A3B8" for i in range(n_show)], width=0.66, alpha=0.92, label="Individual Variance (%)", zorder=3)
    ax1.set_xlabel("Principal Component")
    ax1.set_ylabel("Individual Variance (%)", color=PALETTE["navy"])
    ax1.set_xticks(pcs)
    ax1.set_ylim(0, 52)
    ax1.grid(axis="y", zorder=0)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(pcs, cum_var[:n_show] * 100, color=PALETTE["teal"], marker="o", markersize=4.2, linewidth=2.0, label="Cumulative Variance (%)", zorder=4)
    ax2.axhline(95, color=PALETTE["coral"], linestyle="--", linewidth=1.1, label="95% Threshold")
    ax2.axvline(n_comp_95, color=PALETTE["coral"], linestyle=":", linewidth=1.1, alpha=0.8)
    ax2.set_ylabel("Cumulative Variance (%)", color=PALETTE["teal"])
    ax2.set_ylim(0, 108)
    ax2.spines["top"].set_visible(False)
    ax1.text(1, exp_var[0] * 100 + 1.4, f"{exp_var[0]*100:.1f}%", ha="center", fontsize=7.6, fontweight="bold", color=PALETTE["navy"])
    ax1.text(2, exp_var[1] * 100 + 1.4, f"{exp_var[1]*100:.1f}%", ha="center", fontsize=7.6, fontweight="bold", color=PALETTE["navy"])
    ax2.annotate(f"PC1+PC2: {cum_var[1]*100:.1f}%", xy=(2, cum_var[1] * 100), xytext=(3.3, cum_var[1] * 100 - 11), fontsize=7.6, fontweight="bold", color=PALETTE["teal"], arrowprops=dict(arrowstyle="->", color=PALETTE["teal"], lw=0.9))
    ax2.annotate(f"{cum_var[n_comp_95-1]*100:.1f}% @ {n_comp_95} PCs", xy=(n_comp_95, cum_var[n_comp_95 - 1] * 100), xytext=(n_comp_95 - 4.4, 77), fontsize=7.6, fontweight="bold", color=PALETTE["coral"], arrowprops=dict(arrowstyle="->", color=PALETTE["coral"], lw=0.9))
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="center right", bbox_to_anchor=(0.98, 0.43), fontsize=7.4)
    ax1.set_title("PCA Scree Plot & Cumulative Explained Variance (First 15 of 30 PCs)", pad=8)
    figures["pca_variance"] = save_optimized_fig(fig, "pca_variance.png", dpi=150, colors=64)

    # Figure 4: Diverging Feature Loadings on PC1 & PC2
    fig, axes = plt.subplots(1, 2, figsize=(8.8, 3.2))
    for ax, pc_i, col_pos, col_neg, lbl in [
        (axes[0], 0, PALETTE["navy"], PALETTE["coral"], f"PC1 Top 10 Loadings ({exp_var[0]*100:.1f}% var)"),
        (axes[1], 1, PALETTE["teal"], PALETTE["amber"], f"PC2 Top 10 Loadings ({exp_var[1]*100:.1f}% var)"),
    ]:
        comp = pca_full.components_[pc_i]
        idx = np.argsort(np.abs(comp))[::-1][:10][::-1]
        vals = comp[idx]
        names = [feature_names[k] for k in idx]
        bar_c = [col_pos if v >= 0 else col_neg for v in vals]
        ax.barh(np.arange(len(vals)), vals, color=bar_c, height=0.65, zorder=3)
        ax.axvline(0, color=PALETTE["dark"], linewidth=0.8)
        ax.set_yticks(np.arange(len(vals)))
        ax.set_yticklabels(names, fontsize=7.2)
        ax.set_xlabel("Loading Weight")
        ax.set_title(lbl, fontsize=9.2)
        ax.grid(True, axis="x", zorder=0)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.tight_layout()
    figures["pca_loadings"] = save_optimized_fig(fig, "pca_loadings.png", dpi=150, colors=64)

    # t-SNE non-linear 2D manifold embedding (unsupervised!)
    tsne = TSNE(n_components=2, perplexity=30, learning_rate="auto", init="pca", random_state=RANDOM_STATE)
    X_tsne = tsne.fit_transform(X_scaled)

    # Figure 5: Linear PCA vs Non-Linear t-SNE Embedding
    fig, axes = plt.subplots(1, 2, figsize=(8.8, 3.2))
    for ax, emb, title, xl, yl in [
        (axes[0], X_pca_2d, f"A. Linear PCA (PC1 + PC2 = {cum_var[1]*100:.1f}% Variance)", f"PC1 ({exp_var[0]*100:.1f}%)", f"PC2 ({exp_var[1]*100:.1f}%)"),
        (axes[1], X_tsne, "B. Non-Linear t-SNE (perplexity = 30)", "t-SNE Dimension 1", "t-SNE Dimension 2"),
    ]:
        ax.scatter(emb[y == 0, 0], emb[y == 0, 1], c=PALETTE["teal"], s=13, alpha=0.75, edgecolors="none", label="Benign (n=357)")
        ax.scatter(emb[y == 1, 0], emb[y == 1, 1], c=PALETTE["coral"], s=13, alpha=0.78, edgecolors="none", label="Malignant (n=212)")
        ax.set_title(title, fontsize=9.2)
        ax.set_xlabel(xl)
        ax.set_ylabel(yl)
        ax.grid(True, alpha=0.45)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    axes[1].legend(loc="best", fontsize=7.5)
    fig.tight_layout()
    figures["tsne_pca_comparison"] = save_optimized_fig(fig, "tsne_pca_comparison.png", dpi=150, colors=128)

    # -----------------------------------------------------------------------
    # 3. Clustering: K-Means, Internal Metrics & Hierarchical Linkages
    # -----------------------------------------------------------------------
    k_range = list(range(2, 9))
    k_table = []
    inertias, silhouettes, dbs, chs = [], [], [], []
    km_labels_map = {}
    for k in k_range:
        km = KMeans(n_clusters=k, n_init=20, random_state=RANDOM_STATE)
        lbl = km.fit_predict(X_scaled)
        km_labels_map[k] = lbl
        ine = float(km.inertia_)
        sil = float(silhouette_score(X_scaled, lbl))
        db = float(davies_bouldin_score(X_scaled, lbl))
        ch = float(calinski_harabasz_score(X_scaled, lbl))
        inertias.append(ine)
        silhouettes.append(sil)
        dbs.append(db)
        chs.append(ch)
        k_table.append(
            {
                "k": k,
                "inertia": round(ine, 1),
                "silhouette": round(sil, 4),
                "davies_bouldin": round(db, 4),
                "calinski_harabasz": round(ch, 1),
            }
        )
    optimal_k_sil = k_range[int(np.argmax(silhouettes))]

    km_30d = km_labels_map[2]
    km_2d = KMeans(n_clusters=2, n_init=20, random_state=RANDOM_STATE).fit_predict(X_pca_2d)
    agg_30d = AgglomerativeClustering(n_clusters=2, linkage="ward").fit_predict(X_scaled)
    agg_2d = AgglomerativeClustering(n_clusters=2, linkage="ward").fit_predict(X_pca_2d)

    clustering_rows = [
        eval_clustering(X_scaled, y, km_30d, "K-Means (30D Scaled)"),
        eval_clustering(X_pca_2d, y, km_2d, "K-Means (2D PCA)"),
        eval_clustering(X_scaled, y, agg_30d, "Hierarchical Ward (30D)"),
        eval_clustering(X_pca_2d, y, agg_2d, "Hierarchical Ward (2D PCA)"),
    ]

    # Hierarchical linkage comparison (4 linkages in 30D)
    linkage_rows = []
    for link_name in ["ward", "complete", "average", "single"]:
        lbl_l = AgglomerativeClustering(n_clusters=2, linkage=link_name).fit_predict(X_scaled)
        r = eval_clustering(X_scaled, y, lbl_l, link_name.capitalize())
        linkage_rows.append(r)

    # K-Means 30D cluster profile (feature means in original scale)
    km_aligned = align_binary_labels(y, km_30d)
    profile_cols = [
        "mean radius", "mean perimeter", "mean area", "mean concavity",
        "mean concave points", "mean texture", "worst radius", "worst area",
        "worst concavity", "worst concave points",
    ]
    cluster_profile = []
    for col in profile_cols:
        c0_m = float(X[col][km_aligned == 0].mean())
        c1_m = float(X[col][km_aligned == 1].mean())
        cluster_profile.append(
            {
                "feature": col,
                "cluster0_benign": round(c0_m, 3),
                "cluster1_malignant": round(c1_m, 3),
                "fold_diff": round(c1_m / c0_m, 2) if c0_m != 0 else 0.0,
            }
        )

    # Ward dendrogram linkage
    Z = linkage(X_scaled, method="ward")
    cut_height = 0.5 * (Z[-1, 2] + Z[-2, 2])

    # Figure 6: Clustering Diagnostics (Elbow, Silhouette, Ward Dendrogram)
    fig = plt.figure(figsize=(9.6, 3.05))
    gs = GridSpec(1, 3, width_ratios=[1.0, 1.0, 1.35], wspace=0.30)

    ax_e = fig.add_subplot(gs[0])
    ax_e.plot(k_range, [v / 1000 for v in inertias], marker="o", color=PALETTE["navy"], linewidth=2.0, markersize=4.8)
    ax_e.scatter([2], [inertias[0] / 1000], color=PALETTE["coral"], s=60, zorder=5, label="k=2 Elbow")
    ax_e.set_title("A. K-Means Elbow Method", fontsize=9.6)
    ax_e.set_xlabel("Clusters (k)")
    ax_e.set_ylabel("Inertia (× 1,000)")
    ax_e.set_xticks(k_range)
    ax_e.grid(True, axis="y")
    ax_e.spines["top"].set_visible(False)
    ax_e.spines["right"].set_visible(False)
    ax_e.legend(loc="upper right", fontsize=7.5)

    ax_s = fig.add_subplot(gs[1])
    ax_s.bar(k_range, silhouettes, color=[PALETTE["teal"] if k == optimal_k_sil else "#94A3B8" for k in k_range], width=0.62, zorder=3)
    ax_s.text(optimal_k_sil, max(silhouettes) + 0.012, f"{max(silhouettes):.3f}", ha="center", fontsize=7.8, fontweight="bold", color=PALETTE["teal"])
    ax_s.set_title("B. Silhouette Score vs. k", fontsize=9.6)
    ax_s.set_xlabel("Clusters (k)")
    ax_s.set_ylabel("Silhouette Score")
    ax_s.set_xticks(k_range)
    ax_s.set_ylim(0, max(silhouettes) + 0.07)
    ax_s.grid(True, axis="y", zorder=0)
    ax_s.spines["top"].set_visible(False)
    ax_s.spines["right"].set_visible(False)

    ax_d = fig.add_subplot(gs[2])
    set_link_color_palette([PALETTE["teal"], PALETTE["coral"]])
    dendrogram(Z, truncate_mode="lastp", p=14, leaf_rotation=90, leaf_font_size=6.8, show_contracted=True, color_threshold=cut_height, above_threshold_color=PALETTE["slate"], ax=ax_d)
    set_link_color_palette(None)
    ax_d.axhline(cut_height, color=PALETTE["navy"], linestyle="--", linewidth=1.2, label=f"2-Cluster Cut ({cut_height:.0f})")
    ax_d.set_ylim(0, 118)
    ax_d.set_title("C. Ward Hierarchical Dendrogram", fontsize=9.6)
    ax_d.set_xlabel("Cluster Leaf (sample count)")
    ax_d.set_ylabel("Ward Distance")
    ax_d.spines["top"].set_visible(False)
    ax_d.spines["right"].set_visible(False)
    ax_d.legend(loc="upper right", fontsize=7.2)
    figures["clustering_diagnostics"] = save_optimized_fig(fig, "clustering_diagnostics.png", dpi=150, colors=64)

    # Figure 7: K-Means Internal Metrics + Per-Sample Silhouette Plot (k=2 vs k=3)
    fig = plt.figure(figsize=(9.6, 3.05))
    gs = GridSpec(1, 3, width_ratios=[1.0, 1.0, 1.15], wspace=0.33)

    ax_db = fig.add_subplot(gs[0])
    ax_db.plot(k_range, dbs, marker="s", color=PALETTE["coral"], linewidth=1.9, markersize=4.5)
    best_db_i = int(np.argmin(dbs))
    ax_db.scatter([k_range[best_db_i]], [dbs[best_db_i]], color=PALETTE["navy"], s=60, zorder=5, label=f"Best k={k_range[best_db_i]} ({dbs[best_db_i]:.2f})")
    ax_db.set_title("A. Davies-Bouldin (Lower=Better)", fontsize=8.9)
    ax_db.set_xlabel("Clusters (k)")
    ax_db.set_ylabel("DB Index")
    ax_db.set_xticks(k_range)
    ax_db.grid(True, axis="y")
    ax_db.spines["top"].set_visible(False)
    ax_db.spines["right"].set_visible(False)
    ax_db.legend(loc="lower right", fontsize=7.0)

    ax_ch = fig.add_subplot(gs[1])
    ax_ch.plot(k_range, chs, marker="^", color=PALETTE["blue"], linewidth=1.9, markersize=4.8)
    ax_ch.scatter([2], [chs[0]], color=PALETTE["teal"], s=62, zorder=5, label=f"Peak k=2 ({chs[0]:.1f})")
    ax_ch.set_title("B. Calinski-Harabasz (Higher=Better)", fontsize=8.9)
    ax_ch.set_xlabel("Clusters (k)")
    ax_ch.set_ylabel("CH Score")
    ax_ch.set_xticks(k_range)
    ax_ch.grid(True, axis="y")
    ax_ch.spines["top"].set_visible(False)
    ax_ch.spines["right"].set_visible(False)
    ax_ch.legend(loc="upper right", fontsize=7.0)

    ax_sp = fig.add_subplot(gs[2])
    s_vals = silhouette_samples(X_scaled, km_aligned)
    y_lower = 10
    for cl_id, col, lbl in [(0, PALETTE["teal"], "Cluster 0 (B)"), (1, PALETTE["coral"], "Cluster 1 (M)")]:
        ith = np.sort(s_vals[km_aligned == cl_id])
        y_upper = y_lower + len(ith)
        ax_sp.fill_betweenx(np.arange(y_lower, y_upper), 0, ith, facecolor=col, edgecolor=col, alpha=0.80, label=lbl)
        y_lower = y_upper + 20
    avg_sil = float(np.mean(s_vals))
    ax_sp.axvline(avg_sil, color=PALETTE["navy"], linestyle="--", linewidth=1.2, label=f"Mean = {avg_sil:.3f}")
    ax_sp.set_title("C. Silhouette Profile (K-Means, k=2)", fontsize=8.9)
    ax_sp.set_xlabel("Sample Silhouette Width")
    ax_sp.set_ylabel("Sorted Samples")
    ax_sp.set_yticks([])
    ax_sp.set_xlim(-0.22, 0.65)
    ax_sp.spines["top"].set_visible(False)
    ax_sp.spines["right"].set_visible(False)
    ax_sp.legend(loc="upper left", fontsize=6.7)
    figures["kmeans_internal_metrics"] = save_optimized_fig(fig, "kmeans_internal_metrics.png", dpi=150, colors=64)

    # Figure 8: Hierarchical Linkage Criteria Comparison
    fig, ax = plt.subplots(figsize=(7.6, 2.75))
    lnames = [r["method"] for r in linkage_rows]
    x_l = np.arange(len(lnames))
    w = 0.25
    ax.bar(x_l - w, [r["silhouette"] for r in linkage_rows], w, color=PALETTE["navy"], label="Silhouette", zorder=3)
    ax.bar(x_l, [r["ari"] for r in linkage_rows], w, color=PALETTE["teal"], label="ARI (vs. True)", zorder=3)
    ax.bar(x_l + w, [r["aligned_accuracy"] for r in linkage_rows], w, color=PALETTE["amber"], label="Aligned Accuracy", zorder=3)
    for i, r in enumerate(linkage_rows):
        ax.text(i - w, r["silhouette"] + 0.015, f"{r['silhouette']:.3f}", ha="center", fontsize=6.4, color=PALETTE["navy"])
        ax.text(i, r["ari"] + 0.015, f"{r['ari']:.3f}", ha="center", fontsize=6.4, color=PALETTE["teal"], fontweight="bold")
        ax.text(i + w, r["aligned_accuracy"] + 0.015, f"{r['aligned_accuracy']:.3f}", ha="center", fontsize=6.4, color=PALETTE["amber"])
    ax.set_xticks(x_l)
    ax.set_xticklabels(lnames, fontsize=8.8)
    ax.set_ylim(-0.02, 1.06)
    ax.set_ylabel("Metric Score")
    ax.set_title("Hierarchical Clustering Linkage Comparison (30D Scaled, k = 2)", fontsize=9.8)
    ax.grid(True, axis="y", zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper right", ncol=3, fontsize=7.4)
    figures["hierarchical_linkage_comparison"] = save_optimized_fig(fig, "hierarchical_linkage_comparison.png", dpi=150, colors=64)

    # Figure 9: 2D PCA Cluster Projection vs Ground Truth
    agg_aligned = align_binary_labels(y, agg_30d)
    fig, axes = plt.subplots(1, 3, figsize=(9.6, 2.95), sharex=True, sharey=True)
    for ax, (lbl, title) in zip(
        axes,
        [
            (km_aligned, f"K-Means (30D→PC1/2)\nARI = {clustering_rows[0]['ari']:.3f} | Sil = {clustering_rows[0]['silhouette']:.3f}"),
            (agg_aligned, f"Hierarchical Ward (30D→PC1/2)\nARI = {clustering_rows[2]['ari']:.3f} | Sil = {clustering_rows[2]['silhouette']:.3f}"),
            (y, "Ground-Truth Labels (Reference)\nBenign (357) vs Malignant (212)"),
        ],
    ):
        ax.scatter(X_pca_2d[lbl == 0, 0], X_pca_2d[lbl == 0, 1], c=PALETTE["teal"], s=12, alpha=0.72, edgecolors="none")
        ax.scatter(X_pca_2d[lbl == 1, 0], X_pca_2d[lbl == 1, 1], c=PALETTE["coral"], s=12, alpha=0.78, edgecolors="none")
        ax.set_title(title, fontsize=8.8, pad=6)
        ax.set_xlabel(f"PC1 ({exp_var[0]*100:.1f}% var)")
        ax.grid(True, alpha=0.45)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    axes[0].set_ylabel(f"PC2 ({exp_var[1]*100:.1f}% var)")
    fig.legend(
        handles=[mpatches.Patch(color=PALETTE["teal"], label="Benign (aligned Cluster 0)"), mpatches.Patch(color=PALETTE["coral"], label="Malignant (aligned Cluster 1)")],
        loc="lower center", ncol=2, bbox_to_anchor=(0.5, -0.06), frameon=False, fontsize=8.2,
    )
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    figures["clusters_pca_2d"] = save_optimized_fig(fig, "clusters_pca_2d.png", dpi=150, colors=128)

    # Save clustering CSV
    pd.DataFrame(
        [
            {
                "Method": r["method"],
                "Silhouette": r["silhouette"],
                "Davies_Bouldin": r["davies_bouldin"],
                "Calinski_Harabasz": r["calinski_harabasz"],
                "ARI": r["ari"],
                "NMI": r["nmi"],
                "Purity": r["purity"],
                "Aligned_Accuracy": r["aligned_accuracy"],
            }
            for r in clustering_rows
        ]
    ).to_csv(OUT_DIR / "clustering_metrics.csv", index=False)

    # -----------------------------------------------------------------------
    # 4. Supervised Evaluation, Cross-Validation & Hyperparameter Tuning
    # -----------------------------------------------------------------------
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.20, stratify=y, random_state=RANDOM_STATE
    )
    skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)

    model_specs = {
        "Logistic Regression": {
            "pipeline": Pipeline([("scaler", StandardScaler()), ("clf", LogisticRegression(max_iter=5000, random_state=RANDOM_STATE))]),
            "grid": {"clf__C": [0.01, 0.1, 0.5, 1.0, 5.0, 10.0], "clf__solver": ["lbfgs", "liblinear"]},
            "color": PALETTE["navy"],
        },
        "SVC (SVM)": {
            "pipeline": Pipeline([("scaler", StandardScaler()), ("clf", SVC(probability=True, random_state=RANDOM_STATE))]),
            "grid": {"clf__C": [0.1, 1.0, 5.0, 10.0, 50.0], "clf__gamma": ["scale", 0.01, 0.001], "clf__kernel": ["rbf", "linear"]},
            "color": PALETTE["blue"],
        },
        "Random Forest": {
            "pipeline": Pipeline([("clf", RandomForestClassifier(random_state=RANDOM_STATE))]),
            "grid": {"clf__n_estimators": [100, 200], "clf__max_depth": [None, 5, 10], "clf__min_samples_split": [2, 5]},
            "color": PALETTE["amber"],
        },
        "PCA (95%) + LogReg": {
            "pipeline": Pipeline([("scaler", StandardScaler()), ("pca", PCA(n_components=0.95, random_state=RANDOM_STATE)), ("clf", LogisticRegression(max_iter=5000, random_state=RANDOM_STATE))]),
            "grid": {"clf__C": [0.01, 0.1, 0.5, 1.0, 5.0, 10.0]},
            "color": PALETTE["teal"],
        },
    }

    scoring_dict = ["accuracy", "precision", "recall", "f1", "roc_auc"]
    model_results = []
    roc_data = {}
    pr_data = {}
    tuned_estimators = {}
    fold_aucs = {}
    test_preds = {}
    test_probs = {}

    for name, spec in model_specs.items():
        base_cv = cross_validate(spec["pipeline"], X_train, y_train, cv=skf, scoring=scoring_dict)
        base_auc = float(np.mean(base_cv["test_roc_auc"]))
        base_f1 = float(np.mean(base_cv["test_f1"]))

        n_combos = int(np.prod([len(v) for v in spec["grid"].values()]))
        gs_cv = GridSearchCV(spec["pipeline"], param_grid=spec["grid"], cv=skf, scoring="roc_auc", refit=True, n_jobs=-1)
        gs_cv.fit(X_train, y_train)
        best_est = gs_cv.best_estimator_
        tuned_estimators[name] = best_est

        tuned_cv = cross_validate(best_est, X_train, y_train, cv=skf, scoring=scoring_dict)
        fold_aucs[name] = [round(float(v), 4) for v in tuned_cv["test_roc_auc"]]

        y_pred = best_est.predict(X_test)
        y_prob = best_est.predict_proba(X_test)[:, 1]
        test_preds[name] = y_pred
        test_probs[name] = y_prob

        cm = confusion_matrix(y_test, y_pred)
        tn, fp, fn, tp = [int(v) for v in cm.ravel()]

        fpr, tpr, _ = roc_curve(y_test, y_prob)
        roc_data[name] = (fpr, tpr, float(roc_auc_score(y_test, y_prob)), spec["color"])

        prec_c, rec_c, _ = precision_recall_curve(y_test, y_prob)
        ap = float(average_precision_score(y_test, y_prob))
        pr_data[name] = (rec_c, prec_c, ap, spec["color"])

        clean_params = {k.replace("clf__", ""): v for k, v in gs_cv.best_params_.items()}

        model_results.append(
            {
                "model": name,
                "grid_combos": n_combos,
                "total_fits": n_combos * 5,
                "baseline_cv_roc_auc": round(base_auc, 4),
                "baseline_cv_f1": round(base_f1, 4),
                "tuned_cv_roc_auc": round(float(gs_cv.best_score_), 4),
                "tuned_cv_roc_auc_std": round(float(np.std(tuned_cv["test_roc_auc"])), 4),
                "tuned_cv_f1": round(float(np.mean(tuned_cv["test_f1"])), 4),
                "tuned_cv_acc": round(float(np.mean(tuned_cv["test_accuracy"])), 4),
                "cv_auc_delta": round(float(gs_cv.best_score_ - base_auc), 4),
                "fold_roc_aucs": fold_aucs[name],
                "best_params": clean_params,
                "test_accuracy": round(float(accuracy_score(y_test, y_pred)), 4),
                "test_balanced_accuracy": round(float(balanced_accuracy_score(y_test, y_pred)), 4),
                "test_precision": round(float(precision_score(y_test, y_pred)), 4),
                "test_recall": round(float(recall_score(y_test, y_pred)), 4),
                "test_specificity": round(float(tn / (tn + fp)), 4),
                "test_npv": round(float(tn / (tn + fn)), 4),
                "test_f1": round(float(f1_score(y_test, y_pred)), 4),
                "test_mcc": round(float(matthews_corrcoef(y_test, y_pred)), 4),
                "test_kappa": round(float(cohen_kappa_score(y_test, y_pred)), 4),
                "test_roc_auc": round(float(roc_auc_score(y_test, y_prob)), 4),
                "test_ap": round(ap, 4),
                "confusion_matrix": {"tn": tn, "fp": fp, "fn": fn, "tp": tp},
            }
        )

    best_model_entry = max(model_results, key=lambda r: (r["tuned_cv_roc_auc"], r["tuned_cv_f1"]))
    best_model_name = best_model_entry["model"]

    # Threshold sweep on selected best model (Logistic Regression)
    best_probs = test_probs[best_model_name]
    thresholds = [0.20, 0.30, 0.40, 0.50, 0.60, 0.70, 0.80]
    threshold_rows = []
    for th in thresholds:
        yp = (best_probs >= th).astype(int)
        tn, fp, fn, tp = [int(v) for v in confusion_matrix(y_test, yp).ravel()]
        threshold_rows.append(
            {
                "threshold": th,
                "precision": round(float(precision_score(y_test, yp, zero_division=0)), 4),
                "recall": round(float(recall_score(y_test, yp)), 4),
                "specificity": round(float(tn / (tn + fp)), 4),
                "f1": round(float(f1_score(y_test, yp)), 4),
                "fp": fp,
                "fn": fn,
            }
        )

    # Misclassified test samples analysis for best model
    best_pred_arr = test_preds[best_model_name]
    err_indices = np.where(best_pred_arr != y_test)[0]
    error_samples = []
    for loc_idx in err_indices:
        orig_row = X_test.iloc[loc_idx]
        error_samples.append(
            {
                "test_pos": int(loc_idx),
                "actual": "Malignant" if y_test[loc_idx] == 1 else "Benign",
                "predicted": "Malignant" if best_pred_arr[loc_idx] == 1 else "Benign",
                "prob_malignant": round(float(best_probs[loc_idx]), 3),
                "mean_radius": round(float(orig_row["mean radius"]), 2),
                "mean_texture": round(float(orig_row["mean texture"]), 2),
                "mean_concave_points": round(float(orig_row["mean concave points"]), 4),
                "worst_area": round(float(orig_row["worst area"]), 1),
            }
        )

    # Feature importance comparison: |LogReg coef| vs RF Gini importance
    lr_coefs = np.abs(tuned_estimators["Logistic Regression"].named_steps["clf"].coef_[0])
    rf_imps = tuned_estimators["Random Forest"].named_steps["clf"].feature_importances_
    fi_df = pd.DataFrame(
        {
            "feature": feature_names,
            "lr_abs_coef": lr_coefs,
            "rf_importance": rf_imps,
        }
    )
    fi_df["lr_norm"] = fi_df["lr_abs_coef"] / fi_df["lr_abs_coef"].max()
    fi_df["rf_norm"] = fi_df["rf_importance"] / fi_df["rf_importance"].max()
    fi_df["avg_rank_score"] = 0.5 * (fi_df["lr_norm"] + fi_df["rf_norm"])
    top_fi = fi_df.sort_values("avg_rank_score", ascending=False).head(12)
    feature_importance_rows = [
        {
            "feature": r["feature"],
            "lr_abs_coef": round(float(r["lr_abs_coef"]), 3),
            "rf_importance": round(float(r["rf_importance"]), 4),
        }
        for _, r in top_fi.iterrows()
    ]

    # Figure 10: 5-Fold Stratified CV Diagram + Per-Fold ROC-AUC Scores
    fig = plt.figure(figsize=(9.5, 3.05))
    gs = GridSpec(1, 2, width_ratios=[1.05, 1.15], wspace=0.28)

    ax_sch = fig.add_subplot(gs[0])
    for fold_i in range(5):
        for blk in range(5):
            color = PALETTE["coral"] if blk == fold_i else PALETTE["navy"]
            lbl = "Validation Fold (20%)" if (fold_i == 0 and blk == 0) else ("Training Folds (80%)" if (fold_i == 0 and blk == 1) else None)
            rect = mpatches.FancyBboxPatch((blk + 0.06, 4 - fold_i + 0.14), 0.88, 0.72, boxstyle="round,pad=0.02,rounding_size=0.08", facecolor=color, edgecolor="white", linewidth=0.8, label=lbl)
            ax_sch.add_patch(rect)
            ax_sch.text(blk + 0.5, 4 - fold_i + 0.5, "Val" if blk == fold_i else "Train", ha="center", va="center", color="white", fontsize=6.8, fontweight="bold")
    ax_sch.set_xlim(0, 5)
    ax_sch.set_ylim(-0.1, 5.2)
    ax_sch.set_xticks([0.5, 1.5, 2.5, 3.5, 4.5])
    ax_sch.set_xticklabels([f"Part {i}" for i in range(1, 6)], fontsize=7.8)
    ax_sch.set_yticks([0.5, 1.5, 2.5, 3.5, 4.5])
    ax_sch.set_yticklabels([f"Fold {i}" for i in range(5, 0, -1)], fontsize=7.8)
    ax_sch.set_title("A. 5-Fold Stratified CV Split Schematic", fontsize=9.6)
    ax_sch.legend(loc="upper center", bbox_to_anchor=(0.5, -0.13), ncol=2, frameon=False, fontsize=7.3)
    for sp in ax_sch.spines.values():
        sp.set_visible(False)

    ax_f = fig.add_subplot(gs[1])
    folds_x = np.arange(1, 6)
    for name, spec in model_specs.items():
        ax_f.plot(folds_x, fold_aucs[name], marker="o", linewidth=1.8, markersize=4.5, color=spec["color"], label=f"{name} (μ={np.mean(fold_aucs[name]):.4f})")
    ax_f.set_xticks(folds_x)
    ax_f.set_xticklabels([f"Fold {i}" for i in folds_x], fontsize=8.0)
    ax_f.set_ylim(0.974, 1.003)
    ax_f.set_ylabel("Fold ROC-AUC")
    ax_f.set_title("B. Per-Fold CV Stability (Tuned Models)", fontsize=9.6)
    ax_f.grid(True, axis="y")
    ax_f.spines["top"].set_visible(False)
    ax_f.spines["right"].set_visible(False)
    ax_f.legend(loc="lower right", fontsize=6.9)
    figures["cv_fold_breakdown"] = save_optimized_fig(fig, "cv_fold_breakdown.png", dpi=150, colors=64)

    # Figure 11: ROC Curves (with zoomed inset) + Baseline vs Tuned CV ROC-AUC
    fig = plt.figure(figsize=(9.5, 3.2))
    gs = GridSpec(1, 2, width_ratios=[1.12, 1.0], wspace=0.28)
    ax_roc = fig.add_subplot(gs[0])
    styles = ["-", "--", "-.", ":"]
    for idx, (name, (fpr, tpr, a_val, col)) in enumerate(roc_data.items()):
        ax_roc.plot(fpr, tpr, color=col, linestyle=styles[idx % len(styles)], linewidth=1.9, label=f"{name} (AUC = {a_val:.4f})")
    ax_roc.plot([0, 1], [0, 1], color="#94A3B8", linestyle="--", linewidth=1.0, label="Random (0.5000)")
    ax_roc.set_xlim(-0.015, 1.01)
    ax_roc.set_ylim(-0.01, 1.03)
    ax_roc.set_xlabel("False Positive Rate (1 − Specificity)")
    ax_roc.set_ylabel("True Positive Rate (Recall)")
    ax_roc.set_title("A. Test-Set ROC Curves (Tuned Models)", fontsize=9.8)
    ax_roc.grid(True, alpha=0.5)
    ax_roc.spines["top"].set_visible(False)
    ax_roc.spines["right"].set_visible(False)
    ax_roc.legend(loc="lower right", fontsize=7.0)

    ax_ins = ax_roc.inset_axes([0.34, 0.42, 0.42, 0.42])
    for idx, (name, (fpr, tpr, a_val, col)) in enumerate(roc_data.items()):
        ax_ins.plot(fpr, tpr, color=col, linestyle=styles[idx % len(styles)], linewidth=1.7)
    ax_ins.set_xlim(-0.005, 0.21)
    ax_ins.set_ylim(0.91, 1.008)
    ax_ins.set_xticks([0.0, 0.1, 0.2])
    ax_ins.set_yticks([0.92, 0.96, 1.00])
    ax_ins.tick_params(labelsize=6.4)
    ax_ins.set_title("Zoomed Top-Left", fontsize=6.9, fontweight="bold", color=PALETTE["navy"], pad=2.5)
    ax_ins.grid(True, alpha=0.45)
    ax_ins.set_facecolor("#F8FAFC")

    ax_bar = fig.add_subplot(gs[1])
    x_pos = np.arange(len(model_results))
    w = 0.35
    bvals = [r["baseline_cv_roc_auc"] for r in model_results]
    tvals = [r["tuned_cv_roc_auc"] for r in model_results]
    tstds = [r["tuned_cv_roc_auc_std"] for r in model_results]
    ax_bar.bar(x_pos - w / 2, bvals, w, color="#94A3B8", label="Baseline (5-Fold CV)", zorder=3)
    ax_bar.bar(x_pos + w / 2, tvals, w, color=PALETTE["teal"], label="Tuned (GridSearchCV ±1 SD)", zorder=3, yerr=tstds, capsize=3, error_kw=dict(ecolor=PALETTE["dark"], lw=0.85))
    for i, (b, t) in enumerate(zip(bvals, tvals)):
        ax_bar.text(i - w / 2, b + 0.0011, f"{b:.4f}", ha="center", va="bottom", fontsize=5.8, color=PALETTE["dark"], rotation=90)
        ax_bar.text(i + w / 2, t + tstds[i] + 0.0011, f"{t:.4f}", ha="center", va="bottom", fontsize=5.8, fontweight="bold", color=PALETTE["teal"], rotation=90)
    ax_bar.set_xticks(x_pos)
    ax_bar.set_xticklabels(["LogReg", "SVC", "Random\nForest", "PCA(95%)\n+ LogReg"], fontsize=8.0)
    ax_bar.set_ylim(0.975, 1.015)
    ax_bar.set_ylabel("Mean 5-Fold CV ROC-AUC")
    ax_bar.set_title("B. Baseline vs. Tuned CV ROC-AUC", fontsize=9.8)
    ax_bar.grid(True, axis="y", zorder=0)
    ax_bar.spines["top"].set_visible(False)
    ax_bar.spines["right"].set_visible(False)
    ax_bar.legend(loc="lower left", fontsize=7.0, framealpha=0.95)
    figures["model_comparison_roc"] = save_optimized_fig(fig, "model_comparison_roc.png", dpi=150, colors=64)

    # Figure 12: Precision-Recall Curves + Threshold Trade-off
    fig = plt.figure(figsize=(9.5, 3.05))
    gs = GridSpec(1, 2, width_ratios=[1.0, 1.05], wspace=0.28)
    ax_pr = fig.add_subplot(gs[0])
    for idx, (name, (rec_c, prec_c, ap_val, col)) in enumerate(pr_data.items()):
        ax_pr.plot(rec_c, prec_c, color=col, linestyle=styles[idx % len(styles)], linewidth=1.8, label=f"{name} (AP = {ap_val:.4f})")
    ax_pr.set_xlim(0.75, 1.01)
    ax_pr.set_ylim(0.84, 1.01)
    ax_pr.set_xlabel("Recall (Sensitivity)")
    ax_pr.set_ylabel("Precision")
    ax_pr.set_title("A. Precision-Recall Curves (Zoomed)", fontsize=9.6)
    ax_pr.grid(True, alpha=0.5)
    ax_pr.spines["top"].set_visible(False)
    ax_pr.spines["right"].set_visible(False)
    ax_pr.legend(loc="lower left", fontsize=6.9)

    th_grid = np.linspace(0.05, 0.95, 91)
    p_list, r_list, f_list, s_list = [], [], [], []
    for th in th_grid:
        yp = (best_probs >= th).astype(int)
        tn, fp, fn, tp = confusion_matrix(y_test, yp).ravel()
        p_list.append(precision_score(y_test, yp, zero_division=0))
        r_list.append(recall_score(y_test, yp))
        f_list.append(f1_score(y_test, yp))
        s_list.append(tn / (tn + fp))
    ax_th = fig.add_subplot(gs[1])
    ax_th.plot(th_grid, p_list, color=PALETTE["teal"], linewidth=1.8, label="Precision")
    ax_th.plot(th_grid, r_list, color=PALETTE["coral"], linewidth=1.8, label="Recall (Sensitivity)")
    ax_th.plot(th_grid, f_list, color=PALETTE["navy"], linewidth=1.8, linestyle="--", label="F1-Score")
    ax_th.plot(th_grid, s_list, color=PALETTE["slate"], linewidth=1.4, linestyle=":", label="Specificity")
    ax_th.axvline(0.50, color=PALETTE["amber"], linestyle="--", linewidth=1.2, label="Default Cutoff (0.50)")
    ax_th.set_xlim(0.05, 0.95)
    ax_th.set_ylim(0.75, 1.02)
    ax_th.set_xlabel("Decision Probability Threshold")
    ax_th.set_ylabel("Metric Score")
    ax_th.set_title(f"B. Threshold Trade-off ({best_model_name})", fontsize=9.6)
    ax_th.grid(True, alpha=0.5)
    ax_th.spines["top"].set_visible(False)
    ax_th.spines["right"].set_visible(False)
    ax_th.legend(loc="lower left", fontsize=6.8)
    figures["precision_recall_threshold"] = save_optimized_fig(fig, "precision_recall_threshold.png", dpi=150, colors=64)

    # Figure 13: Confusion Matrix & Metric Profile for Best Model
    cm_dict = best_model_entry["confusion_matrix"]
    cm_arr = np.array([[cm_dict["tn"], cm_dict["fp"]], [cm_dict["fn"], cm_dict["tp"]]])
    cm_pct = cm_arr / cm_arr.sum(axis=1, keepdims=True) * 100
    fig = plt.figure(figsize=(9.2, 2.9))
    gs = GridSpec(1, 2, width_ratios=[1.0, 1.25], wspace=0.35)
    ax_cm = fig.add_subplot(gs[0])
    cmap_cm = mcolors.LinearSegmentedColormap.from_list("navy_teal", ["#F1F5F9", "#0D9488", "#1B365D"])
    ax_cm.imshow(cm_pct, cmap=cmap_cm, vmin=0, vmax=100, aspect="auto")
    tags = [["TN", "FP"], ["FN", "TP"]]
    for ri in range(2):
        for ci in range(2):
            pct = cm_pct[ri, ci]
            ax_cm.text(ci, ri, f"{tags[ri][ci]}: {cm_arr[ri, ci]}\n({pct:.1f}%)", ha="center", va="center", fontsize=9.5, fontweight="bold", color="white" if pct > 52 else PALETTE["dark"])
    ax_cm.set_xticks([0, 1])
    ax_cm.set_yticks([0, 1])
    ax_cm.set_xticklabels(["Pred Benign", "Pred Malignant"], fontsize=8.4)
    ax_cm.set_yticklabels(["Actual Benign", "Actual Malignant"], fontsize=8.4)
    ax_cm.set_title(f"A. Confusion Matrix — {best_model_name} (n={len(y_test)})", fontsize=9.4, pad=7)

    ax_m = fig.add_subplot(gs[1])
    m_lbls = ["ROC-AUC", "Accuracy", "Precision", "Recall", "Specificity", "F1-Score", "MCC"]
    m_vals = [
        best_model_entry["test_roc_auc"], best_model_entry["test_accuracy"],
        best_model_entry["test_precision"], best_model_entry["test_recall"],
        best_model_entry["test_specificity"], best_model_entry["test_f1"],
        best_model_entry["test_mcc"],
    ]
    m_cols = [PALETTE["navy"], PALETTE["blue"], PALETTE["teal"], PALETTE["coral"], "#475569", PALETTE["amber"], PALETTE["purple"]]
    y_idx = np.arange(len(m_lbls))
    ax_m.barh(y_idx, m_vals, color=m_cols, height=0.60, zorder=3)
    for i, v in enumerate(m_vals):
        ax_m.text(v - 0.008, i, f"{v:.4f}", ha="right", va="center", color="white", fontsize=7.6, fontweight="bold")
    ax_m.set_yticks(y_idx)
    ax_m.set_yticklabels(m_lbls, fontsize=8.2)
    ax_m.invert_yaxis()
    ax_m.set_xlim(0.85, 1.01)
    ax_m.set_xlabel("Score (0.85 – 1.00 scale)")
    ax_m.set_title(f"B. Held-Out Test Profile — {best_model_name}", fontsize=9.4, pad=7)
    ax_m.grid(True, axis="x", zorder=0)
    ax_m.spines["top"].set_visible(False)
    ax_m.spines["right"].set_visible(False)
    figures["confusion_matrix"] = save_optimized_fig(fig, "confusion_matrix.png", dpi=150, colors=64)

    # Figure 14: Learning Curve + Top Feature Importance Comparison
    train_sizes, tr_scores, val_scores = learning_curve(
        tuned_estimators[best_model_name],
        X_train,
        y_train,
        cv=skf,
        scoring="roc_auc",
        train_sizes=np.linspace(0.15, 1.0, 8),
        n_jobs=-1,
    )
    tr_m, tr_s = tr_scores.mean(axis=1), tr_scores.std(axis=1)
    va_m, va_s = val_scores.mean(axis=1), val_scores.std(axis=1)

    fig = plt.figure(figsize=(9.5, 3.2))
    gs = GridSpec(1, 2, width_ratios=[1.0, 1.15], wspace=0.38)
    ax_lc = fig.add_subplot(gs[0])
    ax_lc.plot(train_sizes, tr_m, color=PALETTE["navy"], marker="o", markersize=4.2, linewidth=1.9, label="Train ROC-AUC")
    ax_lc.fill_between(train_sizes, tr_m - tr_s, np.minimum(tr_m + tr_s, 1.0), color=PALETTE["navy"], alpha=0.12)
    ax_lc.plot(train_sizes, va_m, color=PALETTE["teal"], marker="s", markersize=4.2, linewidth=1.9, label="5-Fold CV ROC-AUC")
    ax_lc.fill_between(train_sizes, va_m - va_s, np.minimum(va_m + va_s, 1.0), color=PALETTE["teal"], alpha=0.16)
    ax_lc.set_xlabel("Training Set Size (samples)")
    ax_lc.set_ylabel("ROC-AUC Score")
    ax_lc.set_ylim(0.965, 1.004)
    ax_lc.set_title(f"A. Learning Curve ({best_model_name})", fontsize=9.4)
    ax_lc.grid(True, alpha=0.5)
    ax_lc.spines["top"].set_visible(False)
    ax_lc.spines["right"].set_visible(False)
    ax_lc.legend(loc="lower right", fontsize=7.2)

    ax_fi = fig.add_subplot(gs[1])
    top10 = fi_df.sort_values("avg_rank_score", ascending=False).head(10).iloc[::-1]
    yy = np.arange(len(top10))
    bh = 0.36
    ax_fi.barh(yy + bh / 2, top10["lr_norm"], bh, color=PALETTE["navy"], label="LogReg |Coef| (norm.)", zorder=3)
    ax_fi.barh(yy - bh / 2, top10["rf_norm"], bh, color=PALETTE["amber"], label="Random Forest Gini (norm.)", zorder=3)
    ax_fi.set_yticks(yy)
    ax_fi.set_yticklabels(top10["feature"], fontsize=7.2)
    ax_fi.set_xlabel("Normalized Importance (0–1)")
    ax_fi.set_title("B. Top 10 Predictive Features", fontsize=9.4)
    ax_fi.grid(True, axis="x", zorder=0)
    ax_fi.spines["top"].set_visible(False)
    ax_fi.spines["right"].set_visible(False)
    ax_fi.legend(loc="upper center", bbox_to_anchor=(0.5, -0.17), ncol=2, frameon=False, fontsize=7.0)
    figures["feature_importance_learning_curve"] = save_optimized_fig(fig, "feature_importance_learning_curve.png", dpi=150, colors=64)

    # Save CSVs
    pd.DataFrame(
        [
            {
                "Model": r["model"],
                "Baseline_CV_ROC_AUC": r["baseline_cv_roc_auc"],
                "Tuned_CV_ROC_AUC": r["tuned_cv_roc_auc"],
                "CV_AUC_Delta": r["cv_auc_delta"],
                "Tuned_CV_F1": r["tuned_cv_f1"],
                "Test_Accuracy": r["test_accuracy"],
                "Test_Balanced_Acc": r["test_balanced_accuracy"],
                "Test_Precision": r["test_precision"],
                "Test_Recall": r["test_recall"],
                "Test_Specificity": r["test_specificity"],
                "Test_F1": r["test_f1"],
                "Test_MCC": r["test_mcc"],
                "Test_ROC_AUC": r["test_roc_auc"],
                "Test_AP": r["test_ap"],
                "Best_Params": json.dumps(r["best_params"]),
            }
            for r in model_results
        ]
    ).to_csv(OUT_DIR / "model_evaluation.csv", index=False)

    # -----------------------------------------------------------------------
    # 5. Save Comprehensive results.json
    # -----------------------------------------------------------------------
    results = {
        "random_state": RANDOM_STATE,
        "dataset": {
            "name": "Breast Cancer Wisconsin (Diagnostic)",
            "source": "scikit-learn load_breast_cancer (UCI ML Repository)",
            "n_samples": int(n_samples),
            "n_features": int(n_features),
            "n_missing": n_missing,
            "n_duplicates": n_duplicates,
            "positive_class": "Malignant (1)",
            "negative_class": "Benign (0)",
            "n_malignant": n_malignant,
            "n_benign": n_benign,
            "malignant_pct": round(100.0 * n_malignant / n_samples, 1),
            "benign_pct": round(100.0 * n_benign / n_samples, 1),
            "descriptive_stats": desc_rows,
            "top_outliers": outlier_summary[:8],
            "top_corr_pairs": top_corr_pairs,
            "n_high_corr_pairs_ge_090": n_high_corr_pairs,
        },
        "pca": {
            "pc1_variance_pct": round(float(exp_var[0] * 100), 2),
            "pc2_variance_pct": round(float(exp_var[1] * 100), 2),
            "pc12_variance_pct": round(float((exp_var[0] + exp_var[1]) * 100), 2),
            "n_components_90": n_comp_90,
            "n_components_95": n_comp_95,
            "n_components_99": n_comp_99,
            "var_at_90_pct": round(float(cum_var[n_comp_90 - 1] * 100), 2),
            "var_at_95_pct": round(float(cum_var[n_comp_95 - 1] * 100), 2),
            "var_at_99_pct": round(float(cum_var[n_comp_99 - 1] * 100), 2),
            "table_pc1_12": pca_table_rows,
            "top_loadings": pc_loadings,
        },
        "clustering": {
            "k_range": k_range,
            "optimal_k_silhouette": optimal_k_sil,
            "ward_cut_height": round(float(cut_height), 2),
            "k_sweep": k_table,
            "methods": clustering_rows,
            "linkage_comparison": linkage_rows,
            "cluster_profile": cluster_profile,
        },
        "supervised": {
            "train_size": int(len(X_train)),
            "test_size": int(len(X_test)),
            "test_malignant": int(np.sum(y_test == 1)),
            "test_benign": int(np.sum(y_test == 0)),
            "cv_folds": 5,
            "tuning_metric": "roc_auc",
            "best_model_name": best_model_name,
            "best_model": best_model_entry,
            "models": model_results,
            "threshold_sweep": threshold_rows,
            "error_samples": error_samples,
            "feature_importance": feature_importance_rows,
        },
        "figures": figures,
    }

    with open(OUT_DIR / "results.json", "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2)

    total_kb = 0.0
    print("=== EXPANDED PIPELINE COMPLETE ===")
    print(f"Dataset: {n_samples}x{n_features}, {n_missing} missing, {n_duplicates} dupes, {n_high_corr_pairs} feature pairs |r|>=0.90")
    print(f"PCA: PC1={results['pca']['pc1_variance_pct']}%, PC2={results['pca']['pc2_variance_pct']}%, 90%@{n_comp_90}, 95%@{n_comp_95}, 99%@{n_comp_99}")
    print(f"Best model (CV ROC-AUC): {best_model_name} (CV={best_model_entry['tuned_cv_roc_auc']:.4f}, Test={best_model_entry['test_roc_auc']:.4f})")
    print(f"Misclassified test samples ({best_model_name}): {len(error_samples)}")
    print("\n--- Figure Sizes (14 Optimized PNGs) ---")
    for k, path in figures.items():
        sz = Path(path).stat().st_size / 1024
        total_kb += sz
        print(f"  {k:34s}: {sz:6.1f} KB")
    print(f"TOTAL FIGURES SIZE: {total_kb:.1f} KB ({total_kb/1024:.3f} MB)")


if __name__ == "__main__":
    main()
