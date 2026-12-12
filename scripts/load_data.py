"""Download the UCI Adult (Census Income) data and write one clean CSV.

Source: UCI Machine Learning Repository, dataset 2, CC BY 4.0
https://archive.ics.uci.edu/dataset/2/adult
Becker, B. and Kohavi, R. (1996). Adult. UCI Machine Learning Repository.
"""
import io
import pathlib
import urllib.request
import zipfile

import pandas as pd

ROOT = pathlib.Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
URL = "https://archive.ics.uci.edu/static/public/2/adult.zip"

COLUMNS = ["age", "workclass", "fnlwgt", "education", "education_num",
           "marital_status", "occupation", "relationship", "race", "sex",
           "capital_gain", "capital_loss", "hours_per_week", "native_country",
           "income"]


def read_part(raw: bytes, skip_header: bool) -> pd.DataFrame:
    df = pd.read_csv(io.BytesIO(raw), header=None, names=COLUMNS,
                     skipinitialspace=True, na_values=["?"])
    if skip_header:                      # adult.test starts with a junk line
        df = df.iloc[1:].reset_index(drop=True)
    return df


def main() -> None:
    DATA.mkdir(exist_ok=True)
    zip_path = DATA / "adult.zip"
    if not zip_path.exists():
        print(f"downloading {URL}")
        urllib.request.urlretrieve(URL, zip_path)

    with zipfile.ZipFile(zip_path) as z:
        train = read_part(z.read("adult.data"), skip_header=False)
        test = read_part(z.read("adult.test"), skip_header=True)

    df = pd.concat([train, test], ignore_index=True)

    # tidy text: strip spaces, drop the trailing dot in the test labels
    for col in df.columns:
        if df[col].dtype == object:
            df[col] = df[col].astype(str).str.strip().str.rstrip(".")

    df["income"] = df["income"].replace({"<=50K": "50K or less", ">50K": "Over 50K"})
    df = df.dropna(subset=["age", "hours_per_week", "income"])
    df = df.drop(columns=["fnlwgt"])      # census weighting, not useful here

    df.to_csv(DATA / "adult_clean.csv", index=False)
    print(f"{len(df):,} rows -> {DATA / 'adult_clean.csv'}")
    print(df["income"].value_counts(normalize=True).round(4).to_string())


if __name__ == "__main__":
    main()
