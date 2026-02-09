from sklearn.ensemble import VotingRegressor

def build_ensemble(xgb_model, lgb_model, X, y):
    ensemble = VotingRegressor(
        estimators=[
            ("xgb", xgb_model),
            ("lgb", lgb_model)
        ]
    )
    ensemble.fit(X, y)
    return ensemble
