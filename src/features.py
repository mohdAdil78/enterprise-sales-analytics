def add_time_features(df):
    df["year"] = df["date"].dt.year
    df["month"] = df["date"].dt.month
    df["day"] = df["date"].dt.day
    df["dayofweek"] = df["date"].dt.dayofweek
    df["weekofyear"] = df["date"].dt.isocalendar().week.astype(int)
    return df


def add_lag_features(df, lags=[7, 14, 28]):
    df = df.sort_values("date")
    for lag in lags:
        df[f"lag_{lag}"] = (
            df.groupby(["store_nbr", "family"])["sales"]
            .shift(lag)
        )
    return df


def add_rolling_features(df):
    df["rolling_mean_7"] = (
        df.groupby(["store_nbr", "family"])["sales"]
        .shift(1)
        .rolling(7)
        .mean()
    )
    return df
