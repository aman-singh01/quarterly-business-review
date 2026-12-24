"""Download the yearly Iowa Liquor Sales files (about 2.6 GB in total) into data/<year>/."""
import shutil
import urllib.request
import zipfile
from pathlib import Path

DATA = Path(__file__).parent / "data"
YEARS = {2022: 1259, 2023: 1260, 2024: 1261, 2025: 1262, 2026: 1263}

for year, dataset in YEARS.items():
    folder = DATA / str(year)
    if any(folder.glob("*.csv")):
        print(year, "already here")
        continue
    folder.mkdir(parents=True, exist_ok=True)
    archive = DATA / f"{year}.zip"
    print("downloading", year)
    with urllib.request.urlopen(f"https://idh-be.iowa.gov/api/v1/datasets/{dataset}/rows.csv", timeout=120) as r, open(archive, "wb") as f:
        shutil.copyfileobj(r, f)
    with zipfile.ZipFile(archive) as z:
        for name in z.namelist():
            if name.endswith(".csv"):
                (folder / Path(name).name).write_bytes(z.read(name))
    archive.unlink()
