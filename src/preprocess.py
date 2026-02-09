def preprocess(train, test):
    train = train.copy()
    test = test.copy()

    train["onpromotion"] = train["onpromotion"].fillna(0)
    test["onpromotion"] = test["onpromotion"].fillna(0)

    return train, test
