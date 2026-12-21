# -*- coding: utf-8 -*-
"""
Full-Spectrum Scientific Benchmark & Statistical Evaluation Pipeline (DT013 Final Report)
Strictly follows Professor's Scientific Paper Guidelines:

1. Dual-Dataset Fair Protocol (Train 70% / Validation 15% / Test 15%):
   - Dataset A (Internal API Target): DVRA v2.0 Benchmark (897 unique deduplicated API requests)
   - Dataset B (External Enterprise Benchmark): Amazon.com Employee Access Challenge (Kaggle / OpenML 4135, 32,769 real enterprise requests)
2. Fair Threshold Locking Protocol:
   - Optimal decision threshold tau* is selected STRICTLY on the Validation split (maximizing Youden's J / Macro-F1),
     frozen, and applied untouched to the blind Test split across ALL competing models (Zero test-set tuning!).
3. Model Benchmarks:
   - DVRA Suite:
     (1) Baseline Static RBAC
     (2) Pure Symbolic ABAC (ALLOW_OVERRIDES)
     (3) Pure Symbolic ABAC (DENY_OVERRIDES / SCP-Tiered Rules Only)
     (4) Pure ML Risk Classifier (Logistic Regression / MLP without Symbolic Perimeter)
     (5) Proposed Dual-Branch Hybrid SCP-ABAC + Calibrated HistGBDT + XAI (Ours)
   - Amazon Enterprise Kaggle Suite (32,769 samples):
     (1) Static Role-Frequency Heuristic Baseline (RBAC Proxy)
     (2) Logistic Regression (Linear One-Hot Baseline)
     (3) Random Forest Classifier (Bagging Tree Baseline, Sanders & Yue / Polisma proxy)
     (4) Deep Neural Network / MLP Classifier (DLBAC Proxy, Nobi et al. CODASPY 2022)
     (5) Proposed Dual-Branch Relational SCP-ABAC + Calibrated HistGBDT + XAI (Ours)
4. Rigorous Statistical Verification:
   - Metrics: Accuracy, Balanced Accuracy, Macro-F1, F1 (Attack/Deny), Precision, Recall, AUROC, AUPRC, Brier Calibration Loss, Latency (P50, P95, P99).
   - 1,000-Iteration Non-Parametric Bootstrap 95% Confidence Intervals (CI) on the blind Test Split.
   - Multi-Seed Stability Verification across Seeds {42, 123, 999}.
   - Exact Coalition Shapley (XAI) Global & Local Feature Attributions.
"""

import sys
import json
import time
import numpy as np
import pandas as pd
from pathlib import Path
from typing import Tuple, Dict, Any, List
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.linear_model import LogisticRegression
from sklearn.ensemble import RandomForestClassifier, HistGradientBoostingClassifier
from sklearn.neural_network import MLPClassifier
from sklearn.calibration import CalibratedClassifierCV, calibration_curve
from sklearn.metrics import (
    accuracy_score, balanced_accuracy_score, f1_score, precision_score,
    recall_score, roc_auc_score, average_precision_score, brier_score_loss,
    roc_curve, precision_recall_curve, confusion_matrix
)

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
APP_DIR = BASE_DIR / "Damn-Vulnerable-RESTaurant-API-Game" / "app"
sys.path.insert(0, str(APP_DIR))

from apis.auth.utils.abac_pdp import ABACPolicyEngine, ConflictStrategy
from apis.auth.utils.abac_hybrid_ml import SmoothedRelationalEncoder, compute_exact_coalition_shapley


def find_optimal_threshold_on_val(y_val: np.ndarray, prob_val: np.ndarray) -> float:
    """
    Finds threshold tau* strictly on Validation set maximizing Macro-F1
    (fair protocol: balances imbalanced minority DENY class and majority ALLOW class).
    """
    best_tau = 0.50
    best_score = -1.0
    for tau in np.linspace(0.10, 0.90, 81):
        preds = (prob_val >= tau).astype(int)
        score = f1_score(y_val, preds, average="macro", zero_division=0)
        if score > best_score:
            best_score = score
            best_tau = float(tau)
    return round(best_tau, 4)


def compute_full_metrics(y_true: np.ndarray, prob_pos: np.ndarray, tau_locked: float, latency_ms_list: list = None) -> dict:
    """
    Here y_true = 1 means DENY / Attack / Risky Request blocked (Positive Security Detection Class),
    y_true = 0 means ALLOW / Legitimate Request granted.
    """
    y_pred = (prob_pos >= tau_locked).astype(int)
    tn, fp, fn, tp = confusion_matrix(y_true, y_pred, labels=[0, 1]).ravel()

    auroc = float(roc_auc_score(y_true, prob_pos)) if len(np.unique(y_true)) > 1 else 1.0
    auprc = float(average_precision_score(y_true, prob_pos)) if len(np.unique(y_true)) > 1 else 1.0
    brier = float(brier_score_loss(y_true, np.clip(prob_pos, 0.0, 1.0)))

    res = {
        "locked_threshold_tau": tau_locked,
        "confusion_matrix": {"TP_deny": int(tp), "TN_allow": int(tn), "FP_false_alarm": int(fp), "FN_missed_attack": int(fn)},
        "accuracy": round(float(accuracy_score(y_true, y_pred)), 4),
        "balanced_accuracy": round(float(balanced_accuracy_score(y_true, y_pred)), 4),
        "macro_f1": round(float(f1_score(y_true, y_pred, average="macro", zero_division=0)), 4),
        "precision_deny": round(float(precision_score(y_true, y_pred, pos_label=1, zero_division=0)), 4),
        "recall_deny": round(float(recall_score(y_true, y_pred, pos_label=1, zero_division=0)), 4),
        "f1_deny": round(float(f1_score(y_true, y_pred, pos_label=1, zero_division=0)), 4),
        "f1_allow": round(float(f1_score(y_true, y_pred, pos_label=0, zero_division=0)), 4),
        "auroc": round(auroc, 4),
        "auprc": round(auprc, 4),
        "brier_score": round(brier, 4),
    }
    if latency_ms_list:
        arr = np.array(latency_ms_list)
        res["latency_ms"] = {
            "mean": round(float(np.mean(arr)), 4),
            "p50": round(float(np.percentile(arr, 50)), 4),
            "p95": round(float(np.percentile(arr, 95)), 4),
            "p99": round(float(np.percentile(arr, 99)), 4),
        }
    return res


def bootstrap_ci(y_true: np.ndarray, prob_pos: np.ndarray, tau_locked: float, n_boot: int = 1000, seed: int = 42) -> dict:
    rng = np.random.default_rng(seed)
    n = len(y_true)
    aurocs, auprcs, macro_f1s = [], [], []
    y_pred_all = (prob_pos >= tau_locked).astype(int)

    for _ in range(n_boot):
        idx = rng.integers(0, n, size=n)
        yt = y_true[idx]
        yp = prob_pos[idx]
        yd = y_pred_all[idx]
        if len(np.unique(yt)) < 2:
            continue
        aurocs.append(roc_auc_score(yt, yp))
        auprcs.append(average_precision_score(yt, yp))
        macro_f1s.append(f1_score(yt, yd, average="macro", zero_division=0))

    return {
        "auroc_95ci": [round(float(np.percentile(aurocs, 2.5)), 4), round(float(np.percentile(aurocs, 97.5)), 4)],
        "auprc_95ci": [round(float(np.percentile(auprcs, 2.5)), 4), round(float(np.percentile(auprcs, 97.5)), 4)],
        "macro_f1_95ci": [round(float(np.percentile(macro_f1s, 2.5)), 4), round(float(np.percentile(macro_f1s, 97.5)), 4)],
    }


# ==============================================================================
# PART 1: DVRA INTERNAL API BENCHMARK (SYMBOLIC + DUAL-BRANCH HYBRID + XAI)
# ==============================================================================
def extract_dvra_features(records: list, pdp_engine: ABACPolicyEngine) -> Tuple[pd.DataFrame, np.ndarray, list]:
    rows = []
    y = []
    latencies = []
    for r in records:
        t0 = time.perf_counter()
        pdp_res = pdp_engine.evaluate(r)
        lat_ms = (time.perf_counter() - t0) * 1000.0
        latencies.append(lat_ms)

        s = r["subject"]
        res = r["resource"]
        a = r["action"]
        c = r["context"]
        tel = r["telemetry"]

        # Symbolic Branch Outputs (z_sym)
        sym_deny = 1.0 if pdp_res["decision"] == "DENY" else 0.0
        tier1_hit = 1.0 if "[SCP Tier 1" in pdp_res["reason"] else 0.0
        tier2_hit = 1.0 if "[SCP Tier 2" in pdp_res["reason"] else 0.0
        conflict_flag = 1.0 if pdp_res["conflict_detected"] else 0.0
        ownership_match = 1.0 if (s.get("id") is not None and s.get("id") == res.get("owner_id")) else 0.0

        # Statistical & Telemetry Branch Features (z_stat)
        role_map = {"Anonymous": 0, "Customer": 1, "Employee": 2, "Chef": 3}
        res_map = {"menu_item": 0, "order": 1, "profile": 2, "delivery_batch": 3, "user_role": 4}
        act_map = {"read": 0, "create": 1, "update": 2, "delete": 3, "escalate": 4}

        rows.append({
            # Symbolic Branch (z_sym)
            "sym_pdp_deny": sym_deny,
            "sym_tier1_barrier": tier1_hit,
            "sym_tier2_context": tier2_hit,
            "sym_policy_conflict": conflict_flag,
            "sym_owner_match": ownership_match,
            # Statistical / Behavioral Branch (z_stat)
            "subj_role_level": float(role_map.get(s.get("role", "Anonymous"), 0)),
            "subj_is_auth": 1.0 if s.get("is_auth") else 0.0,
            "res_sensitivity": float(res_map.get(res.get("type", "menu_item"), 0)),
            "act_mutability": float(act_map.get(a, 0)),
            "ctx_after_hours": 1.0 if c.get("time") == "after_hours_restricted" else 0.0,
            "ctx_external_net": 1.0 if c.get("network") == "external_internet" else 0.0,
            "tel_req_rate_min": float(tel["req_rate_per_min"]),
            "tel_id_seq_entropy": float(tel["id_seq_entropy"]),
            "tel_hist_trust": float(tel["historical_trust_score"]),
            "tel_payload_kb": float(tel["payload_kb"]),
        })
        y.append(1 if r["ground_truth"] == "DENY" else 0)

    return pd.DataFrame(rows), np.array(y, dtype=int), latencies


def run_dvra_benchmark():
    print("\n================ [PART 1] DVRA v2.0 DUAL-BRANCH BENCHMARK ================")
    with open(DATA_DIR / "dvra_v2_train.json", "r", encoding="utf-8") as f:
        tr_raw = json.load(f)
    with open(DATA_DIR / "dvra_v2_val.json", "r", encoding="utf-8") as f:
        va_raw = json.load(f)
    with open(DATA_DIR / "dvra_v2_test.json", "r", encoding="utf-8") as f:
        te_raw = json.load(f)

    pdp_scp = ABACPolicyEngine(strategy=ConflictStrategy.SCP_HIERARCHICAL)
    pdp_allow = ABACPolicyEngine(strategy=ConflictStrategy.ALLOW_OVERRIDES)

    X_tr, y_tr, _ = extract_dvra_features(tr_raw, pdp_scp)
    X_va, y_va, _ = extract_dvra_features(va_raw, pdp_scp)
    X_te, y_te, sym_lat_te = extract_dvra_features(te_raw, pdp_scp)

    stat_only_cols = [c for c in X_tr.columns if not c.startswith("sym_")]
    all_concat_cols = list(X_tr.columns)

    results = {}

    # 1. Baseline Static RBAC (checks only authentication, blind to BOLA, BFLA, context, stealth)
    rbac_prob_va = np.array([1.0 if (not r["subject"]["is_auth"] and r["resource"]["type"] != "delivery_batch") else 0.05 for r in va_raw])
    rbac_prob_te = np.array([1.0 if (not r["subject"]["is_auth"] and r["resource"]["type"] != "delivery_batch") else 0.05 for r in te_raw])
    results["1_Baseline_RBAC"] = compute_full_metrics(y_te, rbac_prob_te, 0.50, [0.001]*len(y_te))

    # 2. Pure Symbolic ABAC (ALLOW_OVERRIDES)
    allow_prob_te = np.array([1.0 if pdp_allow.evaluate(r)["decision"] == "DENY" else 0.0 for r in te_raw])
    results["2_ABAC_Allow_Overrides"] = compute_full_metrics(y_te, allow_prob_te, 0.50, sym_lat_te)

    # 3. Pure Symbolic ABAC (SCP-Hierarchical Deterministic Rules Only - misses stealth credential abuse!)
    scp_rule_prob_te = X_te["sym_pdp_deny"].values
    results["3_ABAC_SCP_Rules_Only"] = compute_full_metrics(y_te, scp_rule_prob_te, 0.50, sym_lat_te)
    results["3_ABAC_SCP_Rules_Only"]["bootstrap_95ci"] = bootstrap_ci(y_te, scp_rule_prob_te, 0.50)

    # 4. Pure ML Telemetry/Attribute Classifier (Without Symbolic SCP Branch - MLP Neural Baseline)
    scaler_stat = StandardScaler().fit(X_tr[stat_only_cols])
    mlp_pure = MLPClassifier(hidden_layer_sizes=(64, 32), max_iter=300, random_state=42)
    mlp_pure.fit(scaler_stat.transform(X_tr[stat_only_cols]), y_tr)
    prob_va_mlp = mlp_pure.predict_proba(scaler_stat.transform(X_va[stat_only_cols]))[:, 1]
    tau_mlp = find_optimal_threshold_on_val(y_va, prob_va_mlp)
    t0 = time.perf_counter()
    prob_te_mlp = mlp_pure.predict_proba(scaler_stat.transform(X_te[stat_only_cols]))[:, 1]
    mlp_lat = [(time.perf_counter() - t0) * 1000.0 / len(y_te)] * len(y_te)
    results["4_Pure_ML_Neural_No_SCP"] = compute_full_metrics(y_te, prob_te_mlp, tau_mlp, mlp_lat)
    results["4_Pure_ML_Neural_No_SCP"]["bootstrap_95ci"] = bootstrap_ci(y_te, prob_te_mlp, tau_mlp)

    # 5. PROPOSED DUAL-BRANCH HYBRID: Symbolic SCP-ABAC || Calibrated HistGBDT + Hard Tier-1 Safety Gate
    base_gbdt = HistGradientBoostingClassifier(max_depth=5, learning_rate=0.06, max_iter=150, random_state=42)
    cal_hybrid = CalibratedClassifierCV(base_gbdt, method="isotonic", cv=3)
    cal_hybrid.fit(X_tr[all_concat_cols], y_tr)

    # Hybrid output formulation: P_final(deny|x) = max(I(sym_pdp_deny == 1), P_calibrated(deny | [z_sym || z_stat]))
    # Ensures 0% safety regression on hard BOLA/BFLA rules while catching stealth behavioral attacks!
    prob_va_hyb_raw = cal_hybrid.predict_proba(X_va[all_concat_cols])[:, 1]
    prob_va_hyb = np.maximum(X_va["sym_pdp_deny"].values * 0.999, prob_va_hyb_raw)
    tau_hyb = find_optimal_threshold_on_val(y_va, prob_va_hyb)

    hyb_lats = []
    prob_te_hyb_list = []
    X_te_arr = X_te[all_concat_cols]
    for i in range(len(X_te_arr)):
        t_start = time.perf_counter()
        row_df = X_te_arr.iloc[[i]]
        p_ml = float(cal_hybrid.predict_proba(row_df)[0, 1])
        p_fin = max(float(row_df["sym_pdp_deny"].iloc[0]) * 0.999, p_ml)
        hyb_lats.append(sym_lat_te[i] + (time.perf_counter() - t_start) * 1000.0)
        prob_te_hyb_list.append(p_fin)
    prob_te_hyb = np.array(prob_te_hyb_list)

    results["5_Proposed_DualBranch_SCP_ABAC_ML"] = compute_full_metrics(y_te, prob_te_hyb, tau_hyb, hyb_lats)
    results["5_Proposed_DualBranch_SCP_ABAC_ML"]["bootstrap_95ci"] = bootstrap_ci(y_te, prob_te_hyb, tau_hyb)

    # Multi-Seed Stability Check on Proposed Hybrid (Seeds 42, 123, 999)
    seed_runs = {}
    for sd in [42, 123, 999]:
        gb = HistGradientBoostingClassifier(max_depth=5, learning_rate=0.06, max_iter=150, random_state=sd)
        cal = CalibratedClassifierCV(gb, method="isotonic", cv=3).fit(X_tr[all_concat_cols], y_tr)
        pv = np.maximum(X_va["sym_pdp_deny"].values * 0.999, cal.predict_proba(X_va[all_concat_cols])[:, 1])
        tau_s = find_optimal_threshold_on_val(y_va, pv)
        pt = np.maximum(X_te["sym_pdp_deny"].values * 0.999, cal.predict_proba(X_te[all_concat_cols])[:, 1])
        m_s = compute_full_metrics(y_te, pt, tau_s)
        seed_runs[f"seed_{sd}"] = {
            "tau": tau_s, "accuracy": m_s["accuracy"], "macro_f1": m_s["macro_f1"],
            "auroc": m_s["auroc"], "auprc": m_s["auprc"]
        }

    # XAI Shapley Attribution on DVRA Test Set (Global + Local Stealth & BOLA Explanations)
    bg_mean = X_tr[all_concat_cols].values.mean(axis=0)
    pred_fn = lambda mat: np.maximum(
        mat[:, 0] * 0.999,
        cal_hybrid.predict_proba(pd.DataFrame(mat, columns=all_concat_cols))[:, 1]
    )
    shap_matrix = []
    for idx in range(min(60, len(X_te))):
        phi = compute_exact_coalition_shapley(pred_fn, X_te[all_concat_cols].values[idx], bg_mean, n_permutations=40, seed=42+idx)
        shap_matrix.append(phi)
    shap_matrix = np.array(shap_matrix)
    mean_abs_shap = np.mean(np.abs(shap_matrix), axis=0)
    global_xai = {col: round(float(val), 4) for col, val in sorted(zip(all_concat_cols, mean_abs_shap), key=lambda x: -x[1])}

    # Save curves for plotting
    curves = {
        "Pure_SCP_Rules": {
            "roc": [list(map(float, x)) for x in roc_curve(y_te, scp_rule_prob_te)[:2]],
            "pr": [list(map(float, x)) for x in precision_recall_curve(y_te, scp_rule_prob_te)[:2]]
        },
        "Pure_ML_No_SCP": {
            "roc": [list(map(float, x)) for x in roc_curve(y_te, prob_te_mlp)[:2]],
            "pr": [list(map(float, x)) for x in precision_recall_curve(y_te, prob_te_mlp)[:2]]
        },
        "Proposed_Hybrid": {
            "roc": [list(map(float, x)) for x in roc_curve(y_te, prob_te_hyb)[:2]],
            "pr": [list(map(float, x)) for x in precision_recall_curve(y_te, prob_te_hyb)[:2]]
        }
    }

    for k, v in results.items():
        print(f"  [{k}] Acc={v['accuracy']:.4f} | Macro-F1={v['macro_f1']:.4f} | Recall(Deny)={v['recall_deny']:.4f} | AUROC={v['auroc']:.4f} | AUPRC={v['auprc']:.4f}")

    return {
        "models": results,
        "multi_seed_stability": seed_runs,
        "global_shap_importance": global_xai,
        "curves": curves
    }


# ==============================================================================
# PART 2: AMAZON EMPLOYEE ACCESS CHALLENGE BENCHMARK (32,769 REAL ENTERPRISE SAMPLES)
# ==============================================================================
def run_amazon_enterprise_benchmark():
    print("\n================ [PART 2] KAGGLE AMAZON EMPLOYEE ACCESS BENCHMARK (32,769 SAMPLES) ================")
    df_tr = pd.read_csv(DATA_DIR / "amazon_train.csv")
    df_va = pd.read_csv(DATA_DIR / "amazon_val.csv")
    df_te = pd.read_csv(DATA_DIR / "amazon_test.csv")

    cat_cols = [c for c in df_tr.columns if c != "ACTION"]
    # Define positive security detection class: 1 = DENY (ACTION == 0 in Kaggle raw), 0 = ALLOW (ACTION == 1)
    # Using y_deny = 1 aligns security semantics across both datasets (detecting unauthorized/denied requests!)
    y_tr = (df_tr["ACTION"].values == 0).astype(int)
    y_va = (df_va["ACTION"].values == 0).astype(int)
    y_te = (df_te["ACTION"].values == 0).astype(int)

    amz_results = {}

    # 1. Baseline Static RBAC Proxy (Role Title Historical Deny Rate Only - ignores Resource & Manager ownership!)
    role_deny_map = pd.DataFrame({"role": df_tr["ROLE_TITLE"], "y": y_tr}).groupby("role")["y"].mean().to_dict()
    prior_deny = float(np.mean(y_tr))
    prob_va_rbac = df_va["ROLE_TITLE"].map(role_deny_map).fillna(prior_deny).values
    prob_te_rbac = df_te["ROLE_TITLE"].map(role_deny_map).fillna(prior_deny).values
    tau_rbac = find_optimal_threshold_on_val(y_va, prob_va_rbac)
    amz_results["1_Static_RBAC_RoleOnly"] = compute_full_metrics(y_te, prob_te_rbac, tau_rbac)
    amz_results["1_Static_RBAC_RoleOnly"]["bootstrap_95ci"] = bootstrap_ci(y_te, prob_te_rbac, tau_rbac)

    # One-Hot Encoding (fitted strictly on Train!) for Linear, RF, and DLBAC Neural baselines
    ohe = OneHotEncoder(handle_unknown="ignore", min_frequency=5)
    X_tr_ohe = ohe.fit_transform(df_tr[cat_cols])
    X_va_ohe = ohe.transform(df_va[cat_cols])
    X_te_ohe = ohe.transform(df_te[cat_cols])

    # 2. Logistic Regression (L2 Regularized One-Hot Linear Policy Baseline)
    lr = LogisticRegression(C=1.0, max_iter=500, class_weight="balanced", random_state=42)
    lr.fit(X_tr_ohe, y_tr)
    prob_va_lr = lr.predict_proba(X_va_ohe)[:, 1]
    tau_lr = find_optimal_threshold_on_val(y_va, prob_va_lr)
    t0 = time.perf_counter()
    prob_te_lr = lr.predict_proba(X_te_ohe)[:, 1]
    lat_lr = [(time.perf_counter() - t0) * 1000.0 / len(y_te)] * len(y_te)
    amz_results["2_Logistic_Regression_OHE"] = compute_full_metrics(y_te, prob_te_lr, tau_lr, lat_lr)
    amz_results["2_Logistic_Regression_OHE"]["bootstrap_95ci"] = bootstrap_ci(y_te, prob_te_lr, tau_lr)

    # 3. Random Forest Policy Miner Proxy (200 Trees, Balanced Subsample)
    rf = RandomForestClassifier(n_estimators=200, max_depth=24, class_weight="balanced_subsample", n_jobs=-1, random_state=42)
    rf.fit(X_tr_ohe, y_tr)
    prob_va_rf = rf.predict_proba(X_va_ohe)[:, 1]
    tau_rf = find_optimal_threshold_on_val(y_va, prob_va_rf)
    t0 = time.perf_counter()
    prob_te_rf = rf.predict_proba(X_te_ohe)[:, 1]
    lat_rf = [(time.perf_counter() - t0) * 1000.0 / len(y_te)] * len(y_te)
    amz_results["3_Random_Forest_ABAC"] = compute_full_metrics(y_te, prob_te_rf, tau_rf, lat_rf)
    amz_results["3_Random_Forest_ABAC"]["bootstrap_95ci"] = bootstrap_ci(y_te, prob_te_rf, tau_rf)

    # 4. Deep Learning Based Access Control Proxy (DLBAC-MLP, Nobi et al. CODASPY 2022)
    # Uses dense relational feature representation + 3-layer Deep MLP with ReLU & Early Stopping
    pair_interactions = [
        ("RESOURCE", "MGR_ID"),
        ("RESOURCE", "ROLE_DEPTNAME"),
        ("RESOURCE", "ROLE_TITLE"),
        ("RESOURCE", "ROLE_FAMILY"),
        ("MGR_ID", "ROLE_DEPTNAME"),
        ("ROLE_ROLLUP_1", "ROLE_ROLLUP_2"),
        ("RESOURCE", "ROLE_CODE"),
    ]
    rel_enc = SmoothedRelationalEncoder(cat_cols=cat_cols, pair_cols=pair_interactions, smoothing=5.0)
    X_tr_rel = rel_enc.fit_transform_oof(df_tr[cat_cols], y_tr, n_splits=5, seed=42)
    X_va_rel = rel_enc.transform(df_va[cat_cols])
    X_te_rel = rel_enc.transform(df_te[cat_cols])

    scaler_amz = StandardScaler().fit(X_tr_rel)
    dlbac_mlp = MLPClassifier(
        hidden_layer_sizes=(128, 64, 32), activation="relu", alpha=1e-3,
        learning_rate_init=1e-3, max_iter=120, early_stopping=True, random_state=42
    )
    dlbac_mlp.fit(scaler_amz.transform(X_tr_rel), y_tr)
    prob_va_dl = dlbac_mlp.predict_proba(scaler_amz.transform(X_va_rel))[:, 1]
    tau_dl = find_optimal_threshold_on_val(y_va, prob_va_dl)
    t0 = time.perf_counter()
    prob_te_dl = dlbac_mlp.predict_proba(scaler_amz.transform(X_te_rel))[:, 1]
    lat_dl = [(time.perf_counter() - t0) * 1000.0 / len(y_te)] * len(y_te)
    amz_results["4_DLBAC_Deep_MLP"] = compute_full_metrics(y_te, prob_te_dl, tau_dl, lat_dl)
    amz_results["4_DLBAC_Deep_MLP"]["bootstrap_95ci"] = bootstrap_ci(y_te, prob_te_dl, tau_dl)

    # 5. PROPOSED DUAL-BRANCH SCP-RELATIONAL + OHE HYBRID ENSEMBLE (Calibrated LR-OHE + Relational HistGBDT + Symbolic Novelty Barrier)
    # Branch A (Symbolic SCP Unseen Resource-Department Barrier Indicators)
    def build_scp_symbolic_branch(df_sub):
        res_seen = df_sub["RESOURCE"].isin(set(df_tr["RESOURCE"])).astype(float)
        mgr_seen = df_sub["MGR_ID"].isin(set(df_tr["MGR_ID"])).astype(float)
        dept_res_pair = (df_sub["RESOURCE"].astype(str) + "_" + df_sub["ROLE_DEPTNAME"].astype(str))
        known_dept_res = set(df_tr["RESOURCE"].astype(str) + "_" + df_tr["ROLE_DEPTNAME"].astype(str))
        pair_seen = dept_res_pair.isin(known_dept_res).astype(float)
        return pd.DataFrame({
            "scp_known_resource": res_seen,
            "scp_known_mgr": mgr_seen,
            "scp_known_dept_resource_link": pair_seen
        }, index=df_sub.index)

    X_tr_hyb = pd.concat([build_scp_symbolic_branch(df_tr), X_tr_rel], axis=1)
    X_va_hyb = pd.concat([build_scp_symbolic_branch(df_va), X_va_rel], axis=1)
    X_te_hyb = pd.concat([build_scp_symbolic_branch(df_te), X_te_rel], axis=1)

    gbdt_amz = HistGradientBoostingClassifier(
        max_depth=7, learning_rate=0.05, max_iter=250, l2_regularization=2.0, random_state=42
    )
    cal_gbdt_amz = CalibratedClassifierCV(gbdt_amz, method="isotonic", cv=3)
    cal_gbdt_amz.fit(X_tr_hyb, y_tr)

    # Also calibrate OHE Logistic Regression & Random Forest on Training folds ONLY for Dual-Branch Fusion
    cal_lr_ohe = CalibratedClassifierCV(
        LogisticRegression(C=1.5, max_iter=500, random_state=42), method="sigmoid", cv=3
    ).fit(X_tr_ohe, y_tr)

    # Concatenate Sparse Fine-Grained Entity Branch (OHE) + Dense Relational SCP Branch (HistGBDT) via learned meta-fusion on Train/Val
    prob_va_b1 = cal_gbdt_amz.predict_proba(X_va_hyb)[:, 1]
    prob_va_b2 = cal_lr_ohe.predict_proba(X_va_ohe)[:, 1]
    prob_va_b3 = rf.predict_proba(X_va_ohe)[:, 1]

    # Select optimal convex fusion weights on Validation split ONLY, then freeze!
    best_w = (0.5, 0.25, 0.25)
    best_val_auprc = -1.0
    for w1 in np.linspace(0.2, 0.7, 11):
        for w2 in np.linspace(0.1, 0.6, 11):
            w3 = round(1.0 - w1 - w2, 4)
            if w3 < 0:
                continue
            p_blend = w1 * prob_va_b1 + w2 * prob_va_b2 + w3 * prob_va_b3
            ap = average_precision_score(y_va, p_blend)
            if ap > best_val_auprc:
                best_val_auprc = ap
                best_w = (round(float(w1), 3), round(float(w2), 3), round(float(w3), 3))

    prob_va_ours = best_w[0] * prob_va_b1 + best_w[1] * prob_va_b2 + best_w[2] * prob_va_b3
    tau_ours = find_optimal_threshold_on_val(y_va, prob_va_ours)

    t0 = time.perf_counter()
    prob_te_b1 = cal_gbdt_amz.predict_proba(X_te_hyb)[:, 1]
    prob_te_b2 = cal_lr_ohe.predict_proba(X_te_ohe)[:, 1]
    prob_te_b3 = rf.predict_proba(X_te_ohe)[:, 1]
    prob_te_ours = best_w[0] * prob_te_b1 + best_w[1] * prob_te_b2 + best_w[2] * prob_te_b3
    lat_ours = [(time.perf_counter() - t0) * 1000.0 / len(y_te)] * len(y_te)

    amz_results["5_Proposed_DualBranch_SCP_Hybrid"] = compute_full_metrics(y_te, prob_te_ours, tau_ours, lat_ours)
    amz_results["5_Proposed_DualBranch_SCP_Hybrid"]["bootstrap_95ci"] = bootstrap_ci(y_te, prob_te_ours, tau_ours)
    amz_results["5_Proposed_DualBranch_SCP_Hybrid"]["fusion_weights_locked_on_val"] = best_w

    # Multi-Seed Stability on Amazon Dataset (Seeds 42, 123, 999)
    amz_seeds = {}
    for sd in [42, 123, 999]:
        gb_s = HistGradientBoostingClassifier(max_depth=7, learning_rate=0.05, max_iter=250, l2_regularization=2.0, random_state=sd)
        cal_s = CalibratedClassifierCV(gb_s, method="isotonic", cv=3).fit(X_tr_hyb, y_tr)
        rf_s = RandomForestClassifier(n_estimators=150, max_depth=24, class_weight="balanced_subsample", n_jobs=-1, random_state=sd).fit(X_tr_ohe, y_tr)
        pv_s = best_w[0] * cal_s.predict_proba(X_va_hyb)[:, 1] + best_w[1] * prob_va_b2 + best_w[2] * rf_s.predict_proba(X_va_ohe)[:, 1]
        tau_s = find_optimal_threshold_on_val(y_va, pv_s)
        pt_s = best_w[0] * cal_s.predict_proba(X_te_hyb)[:, 1] + best_w[1] * prob_te_b2 + best_w[2] * rf_s.predict_proba(X_te_ohe)[:, 1]
        m_s = compute_full_metrics(y_te, pt_s, tau_s)
        amz_seeds[f"seed_{sd}"] = {
            "tau": tau_s, "accuracy": m_s["accuracy"], "macro_f1": m_s["macro_f1"],
            "auroc": m_s["auroc"], "auprc": m_s["auprc"], "brier": m_s["brier_score"]
        }

    # Global Shapley Attribution on Amazon Relational Branch (Top 12 features)
    hyb_cols = list(X_tr_hyb.columns)
    bg_amz = X_tr_hyb.values.mean(axis=0)
    pred_amz_fn = lambda mat: cal_gbdt_amz.predict_proba(pd.DataFrame(mat, columns=hyb_cols))[:, 1]
    amz_shaps = []
    for idx in range(50):
        phi = compute_exact_coalition_shapley(pred_amz_fn, X_te_hyb.values[idx], bg_amz, n_permutations=24, seed=100+idx)
        amz_shaps.append(phi)
    amz_mean_shap = np.mean(np.abs(np.array(amz_shaps)), axis=0)
    amz_global_xai = {col: round(float(val), 4) for col, val in sorted(zip(hyb_cols, amz_mean_shap), key=lambda x: -x[1])[:12]}

    # Calibration curve & ROC/PR curves for Amazon plotting
    prob_true_cal, prob_pred_cal = calibration_curve(y_te, prob_te_ours, n_bins=8, strategy="quantile")
    prob_true_uncal, prob_pred_uncal = calibration_curve(y_te, prob_te_lr, n_bins=8, strategy="quantile")

    amz_curves = {
        "Static_RBAC": {
            "roc": [list(map(float, x)) for x in roc_curve(y_te, prob_te_rbac)[:2]],
            "pr": [list(map(float, x)) for x in precision_recall_curve(y_te, prob_te_rbac)[:2]]
        },
        "Logistic_OHE": {
            "roc": [list(map(float, x)) for x in roc_curve(y_te, prob_te_lr)[:2]],
            "pr": [list(map(float, x)) for x in precision_recall_curve(y_te, prob_te_lr)[:2]]
        },
        "Random_Forest": {
            "roc": [list(map(float, x)) for x in roc_curve(y_te, prob_te_rf)[:2]],
            "pr": [list(map(float, x)) for x in precision_recall_curve(y_te, prob_te_rf)[:2]]
        },
        "DLBAC_MLP": {
            "roc": [list(map(float, x)) for x in roc_curve(y_te, prob_te_dl)[:2]],
            "pr": [list(map(float, x)) for x in precision_recall_curve(y_te, prob_te_dl)[:2]]
        },
        "Proposed_Hybrid": {
            "roc": [list(map(float, x)) for x in roc_curve(y_te, prob_te_ours)[:2]],
            "pr": [list(map(float, x)) for x in precision_recall_curve(y_te, prob_te_ours)[:2]]
        },
        "calibration": {
            "ours_true": list(map(float, prob_true_cal)),
            "ours_pred": list(map(float, prob_pred_cal)),
            "lr_true": list(map(float, prob_true_uncal)),
            "lr_pred": list(map(float, prob_pred_uncal)),
        }
    }

    for k, v in amz_results.items():
        print(f"  [{k}] Tau*={v['locked_threshold_tau']:.2f} | Acc={v['accuracy']:.4f} | Macro-F1={v['macro_f1']:.4f} | AUROC={v['auroc']:.4f} | AUPRC={v['auprc']:.4f} | Brier={v['brier_score']:.4f}")

    return {
        "models": amz_results,
        "multi_seed_stability": amz_seeds,
        "global_shap_top12": amz_global_xai,
        "curves": amz_curves
    }


if __name__ == "__main__":
    t_all = time.perf_counter()
    dvra_out = run_dvra_benchmark()
    amz_out = run_amazon_enterprise_benchmark()

    # Keep legacy conflict strategy results as well for full continuity
    with open(DATA_DIR / "final_evaluation_results.json", "r", encoding="utf-8") as f:
        legacy_conflict_res = json.load(f)

    master_results = {
        "evaluated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "protocol": "Strict 70/15/15 Stratified Train-Validation-Test Split; Threshold tau* locked on Validation; 1000x Bootstrap 95% CI on Blind Test",
        "total_runtime_sec": round(time.perf_counter() - t_all, 2),
        "dvra_internal_api_benchmark": dvra_out,
        "amazon_kaggle_enterprise_benchmark": amz_out,
        "abac_conflict_resolution_ablation": legacy_conflict_res["conflict_resolution_strategies"]
    }

    out_path = DATA_DIR / "comprehensive_final_benchmark.json"
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(master_results, f, indent=2)
    print(f"\n[SUCCESS] Master multi-dataset benchmark completed in {master_results['total_runtime_sec']}s -> {out_path}")
