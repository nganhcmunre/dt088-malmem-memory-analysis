"""Model definitions: one interpretable baseline + two stronger variants."""
from __future__ import annotations

from lightgbm import LGBMClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler

RANDOM_STATE = 42


def get_models() -> dict[str, Pipeline]:
    """Return name -> sklearn-compatible estimator.

    - logreg: baseline required by the assignment (simple, linear, scaled).
    - random_forest: variant #1 (matches the reference paper's own best
      model for its "summarised" feature strategy).
    - lightgbm: variant #2 / improved model, also used for SHAP TreeExplainer.
    """
    logreg = Pipeline(
        [
            ("scaler", StandardScaler()),
            (
                "clf",
                LogisticRegression(
                    max_iter=2000,
                    random_state=RANDOM_STATE,
                ),
            ),
        ]
    )

    random_forest = RandomForestClassifier(
        n_estimators=300,
        max_depth=None,
        min_samples_leaf=2,
        n_jobs=-1,
        random_state=RANDOM_STATE,
    )

    lightgbm = LGBMClassifier(
        n_estimators=400,
        num_leaves=31,
        learning_rate=0.05,
        subsample=0.8,
        colsample_bytree=0.8,
        random_state=RANDOM_STATE,
        verbosity=-1,
        n_jobs=-1,
    )

    return {
        "logreg": logreg,
        "random_forest": random_forest,
        "lightgbm": lightgbm,
    }
