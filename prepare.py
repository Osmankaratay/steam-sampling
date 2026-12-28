from pathlib import Path
import tempfile
import pandas as pd
import requests

DATASET_URL = (
    "https://huggingface.co/datasets/FronkonGames/"
    "steam-games-dataset/resolve/main/games.csv"
)
USE_COLS = [
    "AppID", "Name", "Release date", "Price",
    "Positive", "Negative", "Genres",
]
ALL_GENRES = {
    "Action", "Adventure", "Casual", "Indie", "RPG",
    "Simulation", "Strategy", "Sports", "Racing",
}
TARGET_MAP = {
    "Action": "Aksiyon", "Adventure": "Macera", "RPG": "Rol Yapma (RPG)",
}


def assign_primary_stratum(genres_val):
    if not isinstance(genres_val, str) or not genres_val.strip():
        return None
    for genre in (p.strip() for p in genres_val.split(",") if p.strip()):
        if genre in ALL_GENRES:
            return TARGET_MAP.get(genre)
    return None


# 1. Ham veriyi geçici klasöre indir, yalnızca 7 sütunu oku ve temizle
with tempfile.NamedTemporaryFile(delete=False) as tmp:
    tmp_path = Path(tmp.name)
try:
     with requests.get(DATASET_URL, stream=True, timeout=120) as resp:
         resp.raise_for_status()
         with open(tmp_path, "wb") as out_f:
             for chunk in resp.iter_content(chunk_size=1024 * 1024):
                 if chunk:
                     out_f.write(chunk)
     df = pd.read_csv(tmp_path, usecols=USE_COLS, low_memory=False)
finally:
     tmp_path.unlink(missing_ok=True)

# 2. Tekilleştirme, 2015–2025 yılı, ücretli (Price > 0) ve inceleme filtresi
df["AppID"] = pd.to_numeric(df["AppID"], errors="coerce")
df = df.dropna(subset=["AppID"]).drop_duplicates(subset=["AppID"]).copy()
df["AppID"] = df["AppID"].astype(int)
rel_dt = pd.to_datetime(df["Release date"], format="mixed", errors="coerce")
df["Release_Date"] = rel_dt.dt.strftime("%Y-%m-%d")
df["Release_Year"] = rel_dt.dt.year
for col in ("Price", "Positive", "Negative"):
    df[col] = pd.to_numeric(df[col], errors="coerce")
mask = (
    df["Release_Year"].between(2015, 2025)
    & (df["Price"] > 0.0)
    & ((df["Positive"] + df["Negative"]) >= 1)
)
df = df.loc[mask].copy()

# 3. Oran değişkeni (P: olumlu >= %80) ve 3 ayrık tabaka (Aksiyon, Macera, RPG)
total_rev = df["Positive"] + df["Negative"]
df["High_Rating"] = ((df["Positive"] / total_rev) >= 0.80).astype(int)
df["Stratum"] = df["Genres"].apply(assign_primary_stratum)
df = df.dropna(subset=["Stratum"]).sort_values(
    by=["Stratum", "Release_Date", "AppID"]
).reset_index(drop=True)

print(df.groupby("Stratum").agg({"Price":["size","mean","std"],"High_Rating":"sum"}))
