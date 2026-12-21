# -*- coding: utf-8 -*-
"""
Generate High-Resolution Publication-Grade Figures (300 DPI) for DT013 Final Report & Slides:
1. fig_data_eda_distributions.png: Real Dataset Exploratory Visualization (Amazon 32,769 Class Imbalance & Attribute Cardinalities + DVRA v2 Violation Breakdown & Telemetry Distributions)
2. fig_dual_branch_architecture.png: Schematic Diagram of the Proposed Dual-Branch Symbolic SCP-ABAC + Statistical ML/XAI Architecture & Fair Train/Val/Test Locking Protocol
3. fig_dvra_benchmark_comparison.png: DVRA v2.0 Benchmark Comparison (Accuracy, Macro-F1, Recall, AUROC, AUPRC across 5 models)
4. fig_amazon_roc_pr_curves.png: ROC (AUROC) and Precision-Recall (AUPRC) Curves on Kaggle Amazon Employee Access Blind Test Set (4,916 samples)
5. fig_calibration_and_bootstrap.png: Reliability Diagram (Probability Calibration Curve) & 1,000x Bootstrap 95% Confidence Intervals
6. fig_xai_shap_attributions.png: Global Shapley (XAI) Feature Attribution Bar Plots for both DVRA Internal API and Amazon Enterprise Benchmarks
"""

import sys
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
FIG_DIR = BASE_DIR / "report" / "evidence_images"
FIG_DIR.mkdir(parents=True, exist_ok=True)
DATA_FIG_DIR = DATA_DIR / "figures"
DATA_FIG_DIR.mkdir(parents=True, exist_ok=True)

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.edgecolor"] = "#334155"
plt.rcParams["axes.linewidth"] = 0.9


def save_both(fig, filename):
    p1 = FIG_DIR / filename
    p2 = DATA_FIG_DIR / filename
    fig.savefig(p1, dpi=300, bbox_inches="tight", facecolor="white")
    fig.savefig(p2, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"  [+] Saved figure: {p1.name}")


def plot_1_data_eda(manifest, dvra_train):
    fig, axes = plt.subplots(2, 2, figsize=(13, 9.2))
    fig.suptitle("Exploratory Data Analysis (EDA): Multi-Dataset Distributions & Telemetry Characteristics", fontsize=13.5, fontweight="bold", color="#0F172A", y=0.98)

    # Panel A: Amazon Attribute Cardinalities (Log Scale)
    ax = axes[0, 0]
    cards = manifest["amazon_dataset"]["attribute_cardinalities"]
    cols = list(cards.keys())
    vals = list(cards.values())
    y_pos = np.arange(len(cols))
    bars = ax.barh(y_pos, vals, color="#1D4ED8", alpha=0.88, edgecolor="#1E3A8A")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(cols, fontsize=8.5)
    ax.set_xscale("log")
    ax.set_xlabel("Unique Entity Cardinality (Log Scale)", fontsize=9)
    ax.set_title("(a) Amazon Kaggle Dataset: High-Cardinality Attributes (N=32,769)", fontsize=10, fontweight="bold")
    for b, v in zip(bars, vals):
        ax.text(v * 1.12, b.get_y() + b.get_height()/2, f"{v:,}", va="center", fontsize=8, fontweight="bold", color="#1E293B")
    ax.set_xlim(1, max(vals) * 4.5)
    ax.grid(axis="x", linestyle="--", alpha=0.4)

    # Panel B: Split & Class Imbalance Comparison (Train / Val / Test)
    ax = axes[0, 1]
    amz_sp = manifest["amazon_dataset"]["splits"]
    dv_sp = manifest["dvra_v2_dataset"]["splits"]
    categories = ["Amz Train\n(22,938)", "Amz Val\n(4,915)", "Amz Test\n(4,916)", "DVRA Train\n(627)", "DVRA Val\n(135)", "DVRA Test\n(135)"]
    allow_pcts = [
        amz_sp["train"]["allow"] / amz_sp["train"]["samples"] * 100,
        amz_sp["val"]["allow"] / amz_sp["val"]["samples"] * 100,
        amz_sp["test"]["allow"] / amz_sp["test"]["samples"] * 100,
        dv_sp["train"]["allow"] / dv_sp["train"]["samples"] * 100,
        dv_sp["val"]["allow"] / dv_sp["val"]["samples"] * 100,
        dv_sp["test"]["allow"] / dv_sp["test"]["samples"] * 100,
    ]
    deny_pcts = [100 - x for x in allow_pcts]
    x = np.arange(len(categories))
    ax.bar(x, allow_pcts, label="ALLOW (Legitimate)", color="#10B981", width=0.55)
    ax.bar(x, deny_pcts, bottom=allow_pcts, label="DENY (Unauthorized / Attack)", color="#EF4444", width=0.55)
    ax.set_xticks(x)
    ax.set_xticklabels(categories, fontsize=8)
    ax.set_ylabel("Class Proportion (%)", fontsize=9)
    ax.set_title("(b) Stratified 70/15/15 Split Preservation & Imbalance Ratio", fontsize=10, fontweight="bold")
    ax.legend(loc="lower right", fontsize=8)
    for i, (a_p, d_p) in enumerate(zip(allow_pcts, deny_pcts)):
        ax.text(i, a_p / 2, f"{a_p:.1f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        if d_p > 4:
            ax.text(i, a_p + d_p / 2, f"{d_p:.1f}%", ha="center", va="center", color="white", fontsize=7.5, fontweight="bold")

    # Panel C: DVRA v2 Violation Category Distribution
    ax = axes[1, 0]
    v_counts = {}
    for r in dvra_train:
        v = r["violation"]
        v_counts[v] = v_counts.get(v, 0) + 1
    v_items = sorted(v_counts.items(), key=lambda z: z[1])
    v_names = [k.replace("_", " ") for k, _ in v_items]
    v_vals = [v for _, v in v_items]
    colors_c = ["#10B981" if "NONE" in k else "#F97316" if "STEALTH" in k else "#DC2626" for k, _ in v_items]
    bars_c = ax.barh(np.arange(len(v_names)), v_vals, color=colors_c, alpha=0.9)
    ax.set_yticks(np.arange(len(v_names)))
    ax.set_yticklabels(v_names, fontsize=8)
    ax.set_xlabel("Sample Count (Training Split)", fontsize=9)
    ax.set_title("(c) DVRA v2.0 Threat & Legitimate Traffic Taxonomy", fontsize=10, fontweight="bold")
    for b, v in zip(bars_c, v_vals):
        ax.text(v + 4, b.get_y() + b.get_height()/2, str(v), va="center", fontsize=8, fontweight="bold")
    ax.set_xlim(0, max(v_vals) * 1.18)
    ax.grid(axis="x", linestyle="--", alpha=0.4)

    # Panel D: Behavioral Telemetry Request Rate Distribution (Allow vs Symbolic Attack vs Stealth Abuse)
    ax = axes[1, 1]
    allow_rates = [r["telemetry"]["req_rate_per_min"] for r in dvra_train if r["ground_truth"] == "ALLOW"]
    sym_atk_rates = [r["telemetry"]["req_rate_per_min"] for r in dvra_train if r["ground_truth"] == "DENY" and r["violation"] != "STEALTH_CREDENTIAL_ABUSE"]
    stealth_rates = [r["telemetry"]["req_rate_per_min"] for r in dvra_train if r["violation"] == "STEALTH_CREDENTIAL_ABUSE"]

    bins = np.linspace(0, 125, 26)
    ax.hist(allow_rates, bins=bins, alpha=0.65, label="Legitimate Traffic (ALLOW)", color="#10B981", density=True)
    ax.hist(sym_atk_rates, bins=bins, alpha=0.55, label="BOLA/BFLA Policy Attacks", color="#3B82F6", density=True)
    ax.hist(stealth_rates, bins=bins, alpha=0.65, label="Stealth Credential Scraping", color="#EF4444", density=True)
    ax.set_xlabel("API Request Velocity (requests / minute)", fontsize=9)
    ax.set_ylabel("Empirical Density", fontsize=9)
    ax.set_title("(d) Behavioral Telemetry Distribution Across Traffic Classes", fontsize=10, fontweight="bold")
    ax.legend(fontsize=8)
    ax.grid(linestyle="--", alpha=0.4)

    plt.tight_layout(rect=[0, 0, 1, 0.95])
    save_both(fig, "fig_data_eda_distributions.png")


def plot_2_architecture_diagram():
    fig, ax = plt.subplots(figsize=(13.5, 6.8))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 60)
    ax.axis("off")

    def draw_box(x, y, w, h, title, subtitle, bg="#EFF6FF", border="#1D4ED8", title_color="#1E3A8A"):
        rect = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.6,rounding_size=1.2", facecolor=bg, edgecolor=border, linewidth=1.6)
        ax.add_patch(rect)
        ax.text(x + w/2, y + h*0.66, title, ha="center", va="center", fontsize=9.5, fontweight="bold", color=title_color)
        ax.text(x + w/2, y + h*0.30, subtitle, ha="center", va="center", fontsize=8, color="#334155")

    ax.text(50, 57.5, "Proposed Dual-Branch Hybrid SCP-ABAC + Calibrated GBDT Architecture & Fair Validation Locking", ha="center", va="center", fontsize=12.5, fontweight="bold", color="#0F172A")

    # Input Request
    draw_box(2, 22, 16, 16, "API Access Request\n(PEP Middleware)", "Subject (S), Resource (R)\nAction (A), Context (C)\n+ Gateway Telemetry", bg="#F8FAFC", border="#475569", title_color="#0F172A")

    # Branch 1: Symbolic SCP-ABAC
    draw_box(24, 35, 25, 16, "Branch 1: Symbolic SCP-ABAC", "Tier-1 Hard Barriers (BOLA, Auth)\nTier-2 Context (Shift, Subnet)\nOutputs Vector z_sym", bg="#FEF2F2", border="#DC2626", title_color="#991B1B")

    # Branch 2: Statistical Relational ML
    draw_box(24, 9, 25, 16, "Branch 2: Relational & Telemetry", "M-Smoothed Affinity Encodings\n+ Continuous Rate/Entropy\nOutputs Vector z_stat", bg="#EFF6FF", border="#2563EB", title_color="#1E40AF")

    # Concat & Calibrated Classifier
    draw_box(55, 22, 21, 18, "Feature Concatenation\n[z_sym || z_stat]", "Isotonic Calibrated HistGBDT\n+ Hard Safety Max-Gate\nThreshold tau* Locked on Val", bg="#F0FDF4", border="#16A34A", title_color="#166534")

    # XAI & Enforcement Output
    draw_box(81, 34, 17, 16, "PEP Decision & Audit", "ALLOW (200) / DENY (403)\nX-ABAC-Audit-ID Header\nSub-ms Latency", bg="#FFFBEB", border="#D97706", title_color="#92400E")
    draw_box(81, 10, 17, 16, "Tree/Coalition SHAP", "Local Feature Attribution\n+ Triggered SCP Rule Tier\nSOC Explainable JSON", bg="#FAF5FF", border="#7C3AED", title_color="#5B21B6")

    # Fair Protocol Banner at bottom
    draw_box(24, 0.8, 52, 5.2, "Leakage-Free Protocol: Train (70% Fit) -> Validation (15% Lock tau*) -> Blind Test (15% Frozen Eval + 1000x Bootstrap)", "", bg="#F1F5F9", border="#64748B", title_color="#1E293B")

    # Arrows
    arrow_kw = dict(arrowstyle="->,head_width=0.35,head_length=0.45", lw=1.8, color="#334155")
    ax.annotate("", xy=(23.6, 43), xytext=(18.5, 32), arrowprops=arrow_kw)
    ax.annotate("", xy=(23.6, 17), xytext=(18.5, 28), arrowprops=arrow_kw)
    ax.annotate("", xy=(54.5, 34), xytext=(49.5, 43), arrowprops=arrow_kw)
    ax.annotate("", xy=(54.5, 28), xytext=(49.5, 17), arrowprops=arrow_kw)
    ax.annotate("", xy=(80.5, 42), xytext=(76.5, 33), arrowprops=arrow_kw)
    ax.annotate("", xy=(80.5, 18), xytext=(76.5, 27), arrowprops=arrow_kw)

    save_both(fig, "fig_dual_branch_architecture.png")


def plot_3_dvra_benchmark(bench):
    models_dict = bench["dvra_internal_api_benchmark"]["models"]
    labels = [
        "Baseline\nStatic RBAC",
        "Symbolic ABAC\n(Allow-Overrides)",
        "Symbolic ABAC\n(SCP Rules Only)",
        "Pure ML Neural\n(No SCP Branch)",
        "Proposed Hybrid\n(SCP-ABAC + ML)"
    ]
    keys = list(models_dict.keys())
    acc = [models_dict[k]["accuracy"] * 100 for k in keys]
    mf1 = [models_dict[k]["macro_f1"] * 100 for k in keys]
    rec = [models_dict[k]["recall_deny"] * 100 for k in keys]
    auroc = [models_dict[k]["auroc"] * 100 for k in keys]

    x = np.arange(len(labels))
    w = 0.19
    fig, ax = plt.subplots(figsize=(12.5, 5.8))
    b1 = ax.bar(x - 1.5*w, acc, w, label="Accuracy (%)", color="#3B82F6")
    b2 = ax.bar(x - 0.5*w, mf1, w, label="Macro-F1 (%)", color="#8B5CF6")
    b3 = ax.bar(x + 0.5*w, rec, w, label="Attack Recall / Deny (%)", color="#EF4444")
    b4 = ax.bar(x + 1.5*w, auroc, w, label="AUROC (%)", color="#10B981")

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Performance Score (%)", fontsize=10)
    ax.set_ylim(0, 114)
    ax.set_title("DVRA Internal API v2.0 Blind Test Benchmark: Symbolic Rules vs. Pure ML vs. Dual-Branch Hybrid", fontsize=12, fontweight="bold")
    ax.legend(ncol=4, loc="upper left", fontsize=9)
    ax.grid(axis="y", linestyle="--", alpha=0.4)

    for bars in [b1, b2, b3, b4]:
        for bar in bars:
            h = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2, h + 1.2, f"{h:.1f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold")

    plt.tight_layout()
    save_both(fig, "fig_dvra_benchmark_comparison.png")


def plot_4_amazon_roc_pr(bench):
    amz = bench["amazon_kaggle_enterprise_benchmark"]
    curves = amz["curves"]
    models = amz["models"]

    fig, axes = plt.subplots(1, 2, figsize=(13, 5.6))

    palette = [
        ("Static_RBAC", "1_Static_RBAC_RoleOnly", "Static RBAC (Role Only)", "#94A3B8", "--"),
        ("Logistic_OHE", "2_Logistic_Regression_OHE", "Logistic Regression (OHE)", "#F59E0B", "-."),
        ("DLBAC_MLP", "4_DLBAC_Deep_MLP", "DLBAC Deep MLP (CODASPY'22 Proxy)", "#8B5CF6", ":"),
        ("Random_Forest", "3_Random_Forest_ABAC", "Random Forest ABAC", "#3B82F6", "-"),
        ("Proposed_Hybrid", "5_Proposed_DualBranch_SCP_Hybrid", "Proposed Dual-Branch SCP Hybrid", "#DC2626", "-"),
    ]

    # ROC Curve
    ax = axes[0]
    for c_key, m_key, name, col, ls in palette:
        fpr, tpr = curves[c_key]["roc"]
        auc_v = models[m_key]["auroc"]
        lw = 2.6 if "Proposed" in name else 1.7
        ax.plot(fpr, tpr, label=f"{name} (AUROC = {auc_v:.4f})", color=col, linestyle=ls, linewidth=lw)
    ax.plot([0, 1], [0, 1], color="#CBD5E1", linestyle="--", linewidth=1)
    ax.set_xlabel("False Positive Rate (1 - Specificity)", fontsize=10)
    ax.set_ylabel("True Positive Rate (Unauthorized Access Recall)", fontsize=10)
    ax.set_title("(a) ROC Curves on Amazon Enterprise Blind Test (N=4,916)", fontsize=11, fontweight="bold")
    ax.legend(loc="lower right", fontsize=8.2)
    ax.grid(linestyle="--", alpha=0.4)

    # PR Curve
    ax = axes[1]
    for c_key, m_key, name, col, ls in palette:
        prec, rec = curves[c_key]["pr"]
        ap_v = models[m_key]["auprc"]
        lw = 2.6 if "Proposed" in name else 1.7
        ax.plot(rec, prec, label=f"{name} (AUPRC = {ap_v:.4f})", color=col, linestyle=ls, linewidth=lw)
    ax.axhline(0.0579, color="#64748B", linestyle="--", linewidth=1, label="Random Baseline Prior (5.79% Deny)")
    ax.set_xlabel("Recall (Unauthorized Request Detection Rate)", fontsize=10)
    ax.set_ylabel("Precision (Positive Predictive Value)", fontsize=10)
    ax.set_title("(b) Precision-Recall Curves under Severe Imbalance (5.79% Positive)", fontsize=11, fontweight="bold")
    ax.legend(loc="upper right", fontsize=8.2)
    ax.grid(linestyle="--", alpha=0.4)

    plt.tight_layout()
    save_both(fig, "fig_amazon_roc_pr_curves.png")


def plot_5_calibration_and_bootstrap(bench):
    amz = bench["amazon_kaggle_enterprise_benchmark"]
    cal = amz["curves"]["calibration"]
    models = amz["models"]

    fig, axes = plt.subplots(1, 2, figsize=(13, 5.4))

    # Left: Calibration Reliability Diagram
    ax = axes[0]
    ax.plot([0, 1], [0, 1], "--", color="#475569", label="Perfectly Calibrated Ideal")
    brier_ours = models["5_Proposed_DualBranch_SCP_Hybrid"]["brier_score"]
    brier_lr = models["2_Logistic_Regression_OHE"]["brier_score"]
    ax.plot(cal["lr_pred"], cal["lr_true"], "s-.", color="#F59E0B", linewidth=1.8, label=f"Uncalibrated Balanced LR (Brier = {brier_lr:.4f})")
    ax.plot(cal["ours_pred"], cal["ours_true"], "o-", color="#16A34A", linewidth=2.5, label=f"Proposed Calibrated Hybrid (Brier = {brier_ours:.4f})")
    ax.set_xlabel("Mean Predicted Unauthorized Risk Probability", fontsize=10)
    ax.set_ylabel("Empirical Fraction of Unauthorized Requests", fontsize=10)
    ax.set_title("(a) Probability Calibration Curve (Reliability Diagram)", fontsize=11, fontweight="bold")
    ax.legend(loc="upper left", fontsize=8.5)
    ax.grid(linestyle="--", alpha=0.4)

    # Right: 1000x Bootstrap 95% CI Forest Plot on Amazon AUROC & Macro-F1
    ax = axes[1]
    m_order = [
        ("1_Static_RBAC_RoleOnly", "Static RBAC"),
        ("2_Logistic_Regression_OHE", "Logistic (OHE)"),
        ("4_DLBAC_Deep_MLP", "DLBAC Deep MLP"),
        ("3_Random_Forest_ABAC", "Random Forest"),
        ("5_Proposed_DualBranch_SCP_Hybrid", "Proposed Hybrid")
    ]
    y_pos = np.arange(len(m_order))
    for i, (mk, label) in enumerate(m_order):
        au = models[mk]["auroc"]
        ci_lo, ci_hi = models[mk]["bootstrap_95ci"]["auroc_95ci"]
        col = "#DC2626" if "Proposed" in label else "#2563EB"
        ax.errorbar(au, i + 0.14, xerr=[[au - ci_lo], [ci_hi - au]], fmt="o", color=col, capsize=4, lw=2, label="AUROC (95% CI)" if i == 4 else "")
        ax.text(ci_hi + 0.008, i + 0.14, f"{au:.4f} [{ci_lo:.3f}, {ci_hi:.3f}]", va="center", fontsize=8, fontweight="bold", color=col)

        mf = models[mk]["macro_f1"]
        f_lo, f_hi = models[mk]["bootstrap_95ci"]["macro_f1_95ci"]
        col2 = "#16A34A" if "Proposed" in label else "#64748B"
        ax.errorbar(mf, i - 0.14, xerr=[[mf - f_lo], [f_hi - mf]], fmt="s", color=col2, capsize=4, lw=1.8, label="Macro-F1 (95% CI)" if i == 4 else "")
        ax.text(f_hi + 0.008, i - 0.14, f"{mf:.4f} [{f_lo:.3f}, {f_hi:.3f}]", va="center", fontsize=8, color=col2)

    ax.set_yticks(y_pos)
    ax.set_yticklabels([x[1] for x in m_order], fontsize=9.5, fontweight="bold")
    ax.set_xlim(0.45, 1.12)
    ax.set_xlabel("Score with 1,000x Bootstrap 95% Confidence Interval", fontsize=10)
    ax.set_title("(b) Non-Parametric Bootstrap 95% CIs on Blind Test Split", fontsize=11, fontweight="bold")
    ax.legend(loc="lower left", fontsize=8.5)
    ax.grid(axis="x", linestyle="--", alpha=0.4)

    plt.tight_layout()
    save_both(fig, "fig_calibration_and_bootstrap.png")


def plot_6_xai_shap(bench):
    dv_shap = bench["dvra_internal_api_benchmark"]["global_shap_importance"]
    amz_shap = bench["amazon_kaggle_enterprise_benchmark"]["global_shap_top12"]

    fig, axes = plt.subplots(1, 2, figsize=(13.5, 5.6))

    # Left: DVRA Top 10 Features
    ax = axes[0]
    items_d = list(dv_shap.items())[:10][::-1]
    names_d = [k for k, _ in items_d]
    vals_d = [v for _, v in items_d]
    cols_d = ["#DC2626" if k.startswith("sym_") else "#2563EB" for k in names_d]
    bars_d = ax.barh(np.arange(len(names_d)), vals_d, color=cols_d, alpha=0.9)
    ax.set_yticks(np.arange(len(names_d)))
    ax.set_yticklabels(names_d, fontsize=8.5)
    ax.set_xlabel("Mean |Shapley Value| Contribution to Risk Score", fontsize=9.5)
    ax.set_title("(a) DVRA v2.0 XAI Attribution (Red=Symbolic SCP, Blue=Telemetry)", fontsize=10.5, fontweight="bold")
    for b, v in zip(bars_d, vals_d):
        ax.text(v + max(vals_d)*0.02, b.get_y() + b.get_height()/2, f"{v:.4f}", va="center", fontsize=8)
    ax.set_xlim(0, max(vals_d) * 1.18)
    ax.grid(axis="x", linestyle="--", alpha=0.4)

    # Right: Amazon Top 10 Features
    ax = axes[1]
    items_a = list(amz_shap.items())[:10][::-1]
    names_a = [k for k, _ in items_a]
    vals_a = [v for _, v in items_a]
    cols_a = ["#7C3AED" if "_x_" in k else "#0D9488" for k in names_a]
    bars_a = ax.barh(np.arange(len(names_a)), vals_a, color=cols_a, alpha=0.9)
    ax.set_yticks(np.arange(len(names_a)))
    ax.set_yticklabels(names_a, fontsize=8.5)
    ax.set_xlabel("Mean |Shapley Value| Contribution to Deny Probability", fontsize=9.5)
    ax.set_title("(b) Amazon Enterprise XAI Attribution (Purple=Pairwise Affinity)", fontsize=10.5, fontweight="bold")
    for b, v in zip(bars_a, vals_a):
        ax.text(v + max(vals_a)*0.02, b.get_y() + b.get_height()/2, f"{v:.4f}", va="center", fontsize=8)
    ax.set_xlim(0, max(vals_a) * 1.18)
    ax.grid(axis="x", linestyle="--", alpha=0.4)

    plt.tight_layout()
    save_both(fig, "fig_xai_shap_attributions.png")


if __name__ == "__main__":
    with open(DATA_DIR / "multi_dataset_manifest.json", "r", encoding="utf-8") as f:
        manifest = json.load(f)
    with open(DATA_DIR / "dvra_v2_train.json", "r", encoding="utf-8") as f:
        dvra_train = json.load(f)
    with open(DATA_DIR / "comprehensive_final_benchmark.json", "r", encoding="utf-8") as f:
        bench = json.load(f)

    plot_1_data_eda(manifest, dvra_train)
    plot_2_architecture_diagram()
    plot_3_dvra_benchmark(bench)
    plot_4_amazon_roc_pr(bench)
    plot_5_calibration_and_bootstrap(bench)
    plot_6_xai_shap(bench)
    print("[SUCCESS] Generated all 6 high-resolution publication figures!")
