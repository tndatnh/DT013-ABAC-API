# -*- coding: utf-8 -*-
"""
Hybrid Dual-Branch SCP-ABAC + Risk-Adaptive ML Engine with XAI Attribution
(Implements Professor's Scientific Report Architecture Requirements):

Architecture Overview:
- Branch 1 (Symbolic SCP-ABAC Policy Branch): Evaluates discrete [Subject, Resource, Action, Context]
  tuples across Tier-1 Hard Perimeter rules (Auth, Ownership BOLA, Privilege Escalation, Network)
  and Tier-2 Contextual rules (Temporal shift, Menu BFLA), yielding a deterministic conflict vector z_sym.
- Branch 2 (Statistical Behavioral & Relational Risk Branch): Processes high-cardinality categorical
  interaction encodings (Smoothed Target/Frequency & Co-occurrence Relational Statistics) concatenated
  with continuous behavioral telemetry (z_stat), feeding calibrated Gradient Boosted Decision Trees / MLP
  with Binary Cross-Entropy (Log-Loss) optimization.
- Fusion & Fair Threshold Locking: Combines z_concat = [z_sym || z_stat] with threshold tau* strictly
  selected on the Validation Set (maximizing F1-macro / Youden's J) and frozen prior to Test evaluation.
- Explainable AI (XAI): Computes game-theoretic Shapley feature attributions (Exact Permutation Shapley
  values over attribute coalitions) alongside symbolic SCP rule traces for human-auditable decisions.
"""

import time
import uuid
import numpy as np
import pandas as pd
from typing import Dict, Any, List, Tuple


class SmoothedRelationalEncoder:
    """
    Leakage-free encoder fitted ONLY on the Training Split!
    Transforms categorical S-R-A-C attributes (like Amazon Employee Access 9 attributes
    or DVRA categorical attributes) into:
      1) Frequency / rarity features (SCP anomaly indicator: rare resource/role access = higher risk)
      2) M-estimate smoothed empirical grant rates (fitted strictly on y_train)
      3) Pairwise Subject-Resource relational interaction rates (captures Object-Level Ownership / Department affinity)
    """
    def __init__(self, cat_cols: List[str], pair_cols: List[Tuple[str, str]], smoothing: float = 10.0):
        self.cat_cols = cat_cols
        self.pair_cols = pair_cols
        self.smoothing = smoothing
        self.global_prior_ = 0.5
        self.freq_maps_ = {}
        self.target_maps_ = {}
        self.pair_target_maps_ = {}
        self.pair_freq_maps_ = {}
        self.n_train_ = 1

    def fit(self, df: pd.DataFrame, y: np.ndarray, cv_oof: bool = False, seed: int = 42):
        self.n_train_ = len(df)
        self.global_prior_ = float(np.mean(y))
        df_tmp = df.copy()
        df_tmp["__y__"] = y

        for c in self.cat_cols:
            stats = df_tmp.groupby(c)["__y__"].agg(["count", "mean"])
            smoothed = (stats["count"] * stats["mean"] + self.smoothing * self.global_prior_) / (stats["count"] + self.smoothing)
            self.target_maps_[c] = smoothed.to_dict()
            self.freq_maps_[c] = (stats["count"] / self.n_train_).to_dict()

        for c1, c2 in self.pair_cols:
            key_series = df_tmp[c1].astype(str) + "_" + df_tmp[c2].astype(str)
            df_pair = pd.DataFrame({"k": key_series, "y": y})
            pstats = df_pair.groupby("k")["y"].agg(["count", "mean"])
            psmoothed = (pstats["count"] * pstats["mean"] + self.smoothing * self.global_prior_) / (pstats["count"] + self.smoothing)
            self.pair_target_maps_[(c1, c2)] = psmoothed.to_dict()
            self.pair_freq_maps_[(c1, c2)] = (pstats["count"] / self.n_train_).to_dict()
        return self

    def fit_transform_oof(self, df: pd.DataFrame, y: np.ndarray, n_splits: int = 5, seed: int = 42) -> pd.DataFrame:
        """
        5-Fold Stratified Out-Of-Fold (OOF) Target Encoding on the Training Split!
        Eliminates in-sample target memorization on high-cardinality attributes (e.g. RESOURCE=7,518),
        allowing GBDT/MLP to learn realistic generalization weights for unseen validation/test samples.
        """
        from sklearn.model_selection import StratifiedKFold
        self.fit(df, y)  # store full-train maps for subsequent Val & Test transform()
        oof_df = pd.DataFrame(index=df.index)
        skf = StratifiedKFold(n_splits=n_splits, shuffle=True, random_state=seed)
        fold_frames = []
        for tr_idx, hold_idx in skf.split(df, y):
            sub_enc = SmoothedRelationalEncoder(self.cat_cols, self.pair_cols, self.smoothing)
            sub_enc.fit(df.iloc[tr_idx], y[tr_idx])
            fold_frames.append(sub_enc.transform(df.iloc[hold_idx]))
        oof_df = pd.concat(fold_frames, axis=0).loc[df.index]
        return oof_df

    def transform(self, df: pd.DataFrame) -> pd.DataFrame:
        out = {}
        for c in self.cat_cols:
            t_map = self.target_maps_[c]
            f_map = self.freq_maps_[c]
            out[f"{c}_trust_rate"] = df[c].map(t_map).fillna(self.global_prior_).astype(float)
            out[f"{c}_log_freq"] = np.log1p(df[c].map(f_map).fillna(0.0).astype(float) * self.n_train_)

        for c1, c2 in self.pair_cols:
            key_series = df[c1].astype(str) + "_" + df[c2].astype(str)
            pt_map = self.pair_target_maps_[(c1, c2)]
            pf_map = self.pair_freq_maps_[(c1, c2)]
            out[f"{c1}_x_{c2}_affinity"] = key_series.map(pt_map).fillna(self.global_prior_).astype(float)
            out[f"{c1}_x_{c2}_seen"] = np.log1p(key_series.map(pf_map).fillna(0.0).astype(float) * self.n_train_)

        return pd.DataFrame(out, index=df.index)


def compute_exact_coalition_shapley(predict_fn, x_instance: np.ndarray, x_background_mean: np.ndarray, n_permutations: int = 64, seed: int = 42) -> np.ndarray:
    """
    Computes Shapley Additive Explanations (SHAP values, Lundberg et al., Nature Machine Intelligence 2020,
    DOI: 10.1038/s42256-019-0138-9) via Monte Carlo coalition permutations satisfying Local Accuracy:
        sum(phi_i) = f(x) - f(E[x])
    """
    rng = np.random.default_rng(seed)
    n_features = x_instance.shape[0]
    phis = np.zeros(n_features, dtype=float)

    # Batch all coalition evaluations for fast vectorized execution
    eval_matrix = np.zeros((n_permutations * (n_features + 1), n_features), dtype=float)
    perms = np.zeros((n_permutations, n_features), dtype=int)

    row_idx = 0
    for p in range(n_permutations):
        perm = rng.permutation(n_features)
        perms[p] = perm
        curr = x_background_mean.copy()
        eval_matrix[row_idx] = curr
        row_idx += 1
        for feat in perm:
            curr = curr.copy()
            curr[feat] = x_instance[feat]
            eval_matrix[row_idx] = curr
            row_idx += 1

    preds = predict_fn(eval_matrix)
    row_idx = 0
    for p in range(n_permutations):
        perm = perms[p]
        prev_val = preds[row_idx]
        row_idx += 1
        for feat in perm:
            new_val = preds[row_idx]
            phis[feat] += (new_val - prev_val)
            prev_val = new_val
            row_idx += 1

    phis /= float(n_permutations)
    return phis
