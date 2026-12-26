"""Model training helpers."""

from __future__ import annotations

from dataclasses import dataclass
import os

import pandas as pd
from sklearn.ensemble import HistGradientBoostingClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.preprocessing import StandardScaler

os.environ.setdefault("LOKY_MAX_CPU_COUNT", "1")


@dataclass
class ModelResult:
    """Trained model metadata."""

    model: object
    features: list[str]


def train_score_blender(
    train_df: pd.DataFrame,
    feature_cols: list[str],
    label_col: str,
    params: dict | None = None,
) -> ModelResult:
    """Train an LGB-style tree model for benchmark + third-party score blending."""
    features = [col for col in feature_cols if col in train_df.columns]
    if not features:
        raise ValueError("No features available for score blending.")
    frame = train_df[features + [label_col]].copy()
    for col in features:
        frame[col] = pd.to_numeric(frame[col], errors="coerce")
    frame[label_col] = pd.to_numeric(frame[label_col], errors="coerce")
    frame = frame.dropna(subset=[label_col])
    if frame[label_col].nunique() < 2:
        raise ValueError("Training target must have both good and bad samples.")
    model = _train_lgb_booster_or_fallback(frame, features, label_col, params=params)
    return ModelResult(model=model, features=features)


def train_score_logistic_blender(
    train_df: pd.DataFrame,
    feature_cols: list[str],
    label_col: str,
    params: dict | None = None,
) -> ModelResult:
    """Train the LR score blender used by the standard third-party notebooks."""
    features = [col for col in feature_cols if col in train_df.columns]
    if not features:
        raise ValueError("No features available for LR score blending.")
    frame = train_df[features + [label_col]].copy()
    for col in features:
        frame[col] = pd.to_numeric(frame[col], errors="coerce")
    frame[label_col] = pd.to_numeric(frame[label_col], errors="coerce")
    frame = frame.dropna(subset=[label_col])
    if frame[label_col].nunique() < 2:
        raise ValueError("Training target must have both good and bad samples.")
    model = _LogisticScoreWrapper(params=params)
    model.fit(frame[features], frame[label_col].astype(int))
    return ModelResult(model=model, features=features)


def train_feature_score(
    train_df: pd.DataFrame, feature_cols: list[str], label_col: str
) -> ModelResult:
    """Train a tree model to convert third-party features into new_score."""
    features = [col for col in feature_cols if col in train_df.columns]
    if not features:
        raise ValueError("No features available for feature score training.")
    frame = train_df[features + [label_col]].copy()
    for col in features:
        frame[col] = pd.to_numeric(frame[col], errors="coerce")
    frame[label_col] = pd.to_numeric(frame[label_col], errors="coerce")
    frame = frame.dropna(subset=[label_col])
    if frame[label_col].nunique() < 2:
        raise ValueError("Training target must have both good and bad samples.")
    model = _train_lgb_booster_or_fallback(frame, features, label_col)
    return ModelResult(model=model, features=features)


def predict_proba(model_result: ModelResult, df: pd.DataFrame) -> pd.Series:
    """Predict bad probability."""
    features = model_result.features
    frame = df[features].copy()
    for col in features:
        frame[col] = pd.to_numeric(frame[col], errors="coerce")
    if hasattr(model_result.model, "feature_name"):
        probs = model_result.model.predict(frame[model_result.model.feature_name()])
    else:
        probs = model_result.model.predict_proba(frame)[:, 1]
    return pd.Series(probs, index=df.index)


def _train_lgb_booster_or_fallback(
    frame: pd.DataFrame,
    features: list[str],
    label_col: str,
    params: dict | None = None,
) -> object:
    """Train with lightgbm.train, matching report_generate_tools LGBReport."""
    model_params = _default_lgb_params()
    if params:
        model_params.update(params)
    num_boost_round = int(
        model_params.pop("num_boost_round", model_params.get("num_iterations", 100))
    )
    try:
        import lightgbm as lgb

        dataset = lgb.Dataset(frame[features], frame[label_col].astype(int))
        return lgb.train(model_params, dataset, num_boost_round=num_boost_round)
    except ImportError:
        model = _make_lgbm_like_classifier(model_params, num_boost_round=num_boost_round)
        model.fit(frame[features], frame[label_col].astype(int))
        return model


def _default_lgb_params() -> dict:
    return {
        "objective": "binary",
        "boosting_type": "gbdt",
        "metric": "binary_logloss",
        "max_depth": 3,
        "learning_rate": 0.01,
        "max_bin": 150,
        "num_leaves": 31,
        "min_data_in_leaf": 10,
        "min_sum_hessian_in_leaf": 0.1,
        "bagging_fraction": 0.8,
        "bagging_freq": 3,
        "feature_fraction": 0.8,
        "lambda_l1": 2,
        "lambda_l2": 2,
        "min_gain_to_split": 1,
        "verbose": -1,
        "random_state": 27,
    }


def _make_lgbm_like_classifier(
    params: dict | None = None,
    num_boost_round: int = 100,
) -> object:
    """Create LightGBM when available, otherwise use a close sklearn fallback."""
    params = params or _default_lgb_params()
    try:
        from lightgbm import LGBMClassifier

        return LGBMClassifier(
            objective=params.get("objective", "binary"),
            boosting_type=params.get("boosting_type", "gbdt"),
            metric=params.get("metric", "binary_logloss"),
            max_depth=params.get("max_depth", 3),
            learning_rate=params.get("learning_rate", 0.01),
            n_estimators=int(params.get("num_iterations", num_boost_round)),
            max_bin=params.get("max_bin", 150),
            num_leaves=params.get("num_leaves", 31),
            min_child_samples=params.get("min_data_in_leaf", 10),
            min_child_weight=params.get("min_sum_hessian_in_leaf", 0.1),
            subsample=params.get("bagging_fraction", 0.8),
            subsample_freq=params.get("bagging_freq", 3),
            colsample_bytree=params.get("feature_fraction", 0.8),
            reg_alpha=params.get("lambda_l1", 2),
            reg_lambda=params.get("lambda_l2", 2),
            min_split_gain=params.get("min_gain_to_split", 1),
            random_state=params.get("random_state", 27),
            n_jobs=params.get("num_threads", 1),
            verbose=params.get("verbose", -1),
        )
    except ImportError:
        return HistGradientBoostingClassifier(
            max_iter=300,
            learning_rate=0.01,
            max_leaf_nodes=31,
            max_bins=150,
            min_samples_leaf=10,
            l2_regularization=2,
            random_state=27,
        )


class _LogisticScoreWrapper:
    """Expose notebook-style LR preprocessing through a predict_proba interface."""

    def __init__(self, params: dict | None = None) -> None:
        model_params = {
            "random_state": 27,
            "max_iter": 1500,
            "C": 0.2,
            "solver": "lbfgs",
            "class_weight": "balanced",
            "penalty": "l2",
        }
        if params:
            model_params.update(params)
        self.params = model_params
        self.scaler = StandardScaler()
        self.model = LogisticRegression(**model_params)
        self.feature_names: list[str] = []

    def fit(self, x: pd.DataFrame, y: pd.Series) -> None:
        self.feature_names = list(x.columns)
        x_filled = x[self.feature_names].fillna(-1)
        self.model.fit(self.scaler.fit_transform(x_filled), y)

    def predict_proba(self, x: pd.DataFrame):
        x_filled = x[self.feature_names].fillna(-1)
        return self.model.predict_proba(self.scaler.transform(x_filled))
