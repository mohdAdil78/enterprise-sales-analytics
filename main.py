print("🚀 main.py started")

from sklearn.preprocessing import StandardScaler

from src.utils import load_data
from src.preprocess import preprocess
from src.features import add_time_features, add_lag_features, add_rolling_features
from src.models import train_xgb, train_lgbm
from src.ensemble import build_ensemble

# Load data
train, test, stores, oil, holidays = load_data()

# Preprocess
train, test = preprocess(train, test)

# Feature engineering
train = add_time_features(train)
test = add_time_features(test)

train = add_lag_features(train)
train = add_rolling_features(train)

train.fillna(0, inplace=True)
test.fillna(0, inplace=True)

# Select features
features = [c for c in train.columns if c not in ["sales", "date", "id", "family"] and c in test.columns]

X_train = train[features]
y_train = train["sales"]
X_test = test[features]

# Scale features
scaler = StandardScaler()
X_train = scaler.fit_transform(X_train)
X_test = scaler.transform(X_test)

# Train models
xgb_model = train_xgb(X_train, y_train)
lgb_model = train_lgbm(X_train, y_train)

# Ensemble
ensemble_model = build_ensemble(xgb_model, lgb_model, X_train, y_train)

# Predict
test["sales"] = ensemble_model.predict(X_test)

# Save submission
test[["id", "sales"]].to_csv("submission/submission.csv", index=False)

print("✅ Submission file created successfully!")
