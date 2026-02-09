from xgboost import XGBRegressor
from lightgbm import LGBMRegressor


def train_xgb(X, y):
    model = XGBRegressor(
        n_estimators=300,
        learning_rate=0.05,
        max_depth=8,
        subsample=0.8,
        colsample_bytree=0.8,
        random_state=42
    )
    model.fit(X, y)
    return model


def train_lgbm(X, y):
    model = LGBMRegressor(
        n_estimators=500,
        learning_rate=0.05,
        random_state=42
    )
    model.fit(X, y)
    return model
