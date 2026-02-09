import pandas as pd

def load_data():
    train = pd.read_csv("data/raw/train.csv", parse_dates=["date"])
    test = pd.read_csv("data/raw/test.csv", parse_dates=["date"])
    stores = pd.read_csv("data/raw/stores.csv")
    oil = pd.read_csv("data/raw/oil.csv", parse_dates=["date"])
    holidays = pd.read_csv("data/raw/holidays_events.csv", parse_dates=["date"])
    return train, test, stores, oil, holidays
