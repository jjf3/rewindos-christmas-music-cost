from __future__ import annotations

import re
import sys
import traceback
from datetime import datetime
from pathlib import Path
from typing import Optional, Tuple


# =============================================================================
# Paths that work no matter where you run the script from
# =============================================================================

BASE_DIR = Path(__file__).resolve().parents[1]   # project root (one level above /src)
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"

INPUT_EXCEL = DATA_DIR / "rewindOS_christmas_sitcom_music.xlsx"
SHEET_NAME = "Christmas Sitcom Music"

ERROR_LOG = OUTPUT_DIR / "error_log.txt"


def log(msg: str) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with ERROR_LOG.open("a", encoding="utf-8") as f:
        f.write(msg + "\n")


def log_header() -> None:
    log("\n" + "=" * 90)
    log(f"Run timestamp: {datetime.now().isoformat(timespec='seconds')}")
    log(f"Python exe: {sys.executable}")
    log(f"Python version: {sys.version}")
    log(f"CWD: {Path.cwd()}")
    log(f"BASE_DIR: {BASE_DIR}")
    log(f"INPUT_EXCEL: {INPUT_EXCEL}")
    log("=" * 90)


# =============================================================================
# Season -> Year mapping (season premiere year; good enough for trend analysis)
# =============================================================================

SHOW_SEASON_YEAR = {
    "Friends": {1: 1994, 2: 1995, 3: 1996, 4: 1997, 5: 1998, 6: 1999, 7: 2000, 8: 2001, 9: 2002, 10: 2003},
    "Frasier": {1: 1993, 2: 1994, 3: 1995, 4: 1996, 5: 1997, 6: 1998, 7: 1999, 8: 2000, 9: 2001, 10: 2002, 11: 2003},
    "How I Met Your Mother": {1: 2005, 2: 2006, 3: 2007, 4: 2008, 5: 2009, 6: 2010, 7: 2011, 8: 2012, 9: 2013},
    "The Office (US)": {1: 2005, 2: 2005, 3: 2006, 4: 2007, 5: 2008, 6: 2009, 7: 2010, 8: 2011, 9: 2012},
    "Modern Family": {1: 2009, 2: 2010, 3: 2011, 4: 2012, 5: 2013, 6: 2014, 7: 2015, 8: 2016, 9: 2017, 10: 2018, 11: 2019},
}

EP_RE = re.compile(r"^S(\d{2})E(\d{2})$", re.IGNORECASE)


def parse_episode_code(ep: str) -> Optional[Tuple[int, int]]:
    if not isinstance(ep, str):
        return None
    m = EP_RE.match(ep.strip())
    if not m:
        return None
    return int(m.group(1)), int(m.group(2))


def parse_pd_licensed(cell: str) -> Tuple[int, int]:
    """
    Parses strings like: '3 PD / 2 licensed'
    Returns (pd_count, licensed_count)
    """
    if not isinstance(cell, str):
        return (0, 0)
    nums = re.findall(r"(\d+)", cell)
    if len(nums) >= 2:
        return int(nums[0]), int(nums[1])
    return (0, 0)


def season_to_year(show: str, season: int) -> Optional[int]:
    return SHOW_SEASON_YEAR.get(show, {}).get(season)


def era_bucket(year: int) -> str:
    if year <= 1999:
        return "1990–1999"
    if year <= 2009:
        return "2000–2009"
    return "2010–2019"


def main() -> None:
    # Import inside main so missing packages get logged cleanly
    try:
        import pandas as pd
        import matplotlib.pyplot as plt
    except Exception as e:
        raise RuntimeError(
            "Missing dependencies. Install with:\n"
            "  pip install -r requirements.txt\n"
            f"Underlying import error: {e}"
        )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # Check Excel exists
    log(f"Looking for Excel file at: {INPUT_EXCEL}")
    if not INPUT_EXCEL.exists():
        files = [p.name for p in DATA_DIR.glob("*")] if DATA_DIR.exists() else []
        raise FileNotFoundError(
            f"Excel file not found: {INPUT_EXCEL}\n"
            f"Files seen in data/: {files}\n"
            "Fix: place the Excel file in the project-root /data folder and ensure the name matches exactly."
        )

    # Check sheet exists
    xls = pd.ExcelFile(INPUT_EXCEL)
    log(f"Sheets found in workbook: {xls.sheet_names}")
    if SHEET_NAME not in xls.sheet_names:
        raise ValueError(
            f"Sheet '{SHEET_NAME}' not found.\n"
            f"Available sheets: {xls.sheet_names}\n"
            "Fix: update SHEET_NAME to exactly match your Excel tab name."
        )

    df = pd.read_excel(INPUT_EXCEL, sheet_name=SHEET_NAME)
    log(f"Columns found: {list(df.columns)}")

    required = {
        "Show Title",
        "Episode",
        "Episode Name",
        "Songs Used",
        "Song Count",
        "Public Domain vs Licensed",
        "Diegetic (Yes/No)",
    }
    missing = required - set(df.columns)
    if missing:
        raise ValueError(
            f"Missing required columns: {missing}\n"
            "Fix: ensure the Excel header row matches exactly (spelling/case/spaces)."
        )

    # Parse season/year
    se = df["Episode"].apply(parse_episode_code)
    df["Season"] = se.apply(lambda x: x[0] if x else None)

    df["Year"] = df.apply(
        lambda r: season_to_year(r["Show Title"], int(r["Season"])) if r["Season"] is not None else None,
        axis=1,
    )

    bad = df[df["Year"].isna()][["Show Title", "Episode"]]
    if len(bad) > 0:
        log("WARNING: Could not derive Year for these rows (show title mismatch vs mapping?):")
        log(bad.to_string(index=False))

    df = df.dropna(subset=["Year"]).copy()
    df["Year"] = df["Year"].astype(int)

    # Parse PD / Licensed counts
    pd_lic = df["Public Domain vs Licensed"].apply(parse_pd_licensed)
    df["PublicDomainCount"] = pd_lic.apply(lambda x: x[0])
    df["LicensedCount"] = pd_lic.apply(lambda x: x[1])

    # Normalize diegetic
    df["Diegetic"] = (
        df["Diegetic (Yes/No)"]
        .astype(str)
        .str.strip()
        .str.lower()
        .map({"yes": True, "no": False})
        .fillna(False)
    )

    # -------------------------------------------------------------------------
    # Chart 1 (flagship): Avg Licensed Songs per episode by Year
    # -------------------------------------------------------------------------
    by_year = df.groupby("Year", as_index=False)["LicensedCount"].mean()

    plt.figure()
    plt.plot(by_year["Year"], by_year["LicensedCount"], marker="o")
    plt.title("Average Licensed Christmas Songs per Episode (by Year)")
    plt.xlabel("Year (season premiere year)")
    plt.ylabel("Avg licensed songs per Christmas episode")
    plt.grid(True, linewidth=0.3)
    out1 = OUTPUT_DIR / "01_avg_licensed_by_year.png"
    plt.tight_layout()
    plt.savefig(out1, dpi=200)
    plt.close()
    log(f"Saved: {out1}")

    # -------------------------------------------------------------------------
    # Chart 2: Stacked bars by era (PD vs Licensed)
    # -------------------------------------------------------------------------
    df["Era"] = df["Year"].apply(era_bucket)
    era = df.groupby("Era", as_index=False)[["PublicDomainCount", "LicensedCount"]].mean()

    era_order = ["1990–1999", "2000–2009", "2010–2019"]
    era["Era"] = pd.Categorical(era["Era"], categories=era_order, ordered=True)
    era = era.sort_values("Era")

    plt.figure()
    plt.bar(era["Era"], era["PublicDomainCount"], label="Public domain (avg)")
    plt.bar(era["Era"], era["LicensedCount"], bottom=era["PublicDomainCount"], label="Licensed (avg)")
    plt.title("Average Christmas Music Composition by Era")
    plt.xlabel("Era")
    plt.ylabel("Avg songs per Christmas episode")
    plt.grid(True, axis="y", linewidth=0.3)
    plt.legend()
    out2 = OUTPUT_DIR / "02_pd_vs_licensed_by_era.png"
    plt.tight_layout()
    plt.savefig(out2, dpi=200)
    plt.close()
    log(f"Saved: {out2}")

    # -------------------------------------------------------------------------
    # Chart 3: Diegetic share by year (behavioral substitution)
    # -------------------------------------------------------------------------
    diegetic_share = df.groupby("Year", as_index=False)["Diegetic"].mean()
    diegetic_share["DiegeticPercent"] = diegetic_share["Diegetic"] * 100.0

    plt.figure()
    plt.plot(diegetic_share["Year"], diegetic_share["DiegeticPercent"], marker="o")
    plt.title("Share of Christmas Episodes with Diegetic Music (by Year)")
    plt.xlabel("Year (season premiere year)")
    plt.ylabel("Diegetic music share (%)")
    plt.ylim(0, 100)
    plt.grid(True, linewidth=0.3)
    out3 = OUTPUT_DIR / "03_diegetic_share_by_year.png"
    plt.tight_layout()
    plt.savefig(out3, dpi=200)
    plt.close()
    log(f"Saved: {out3}")

    log("SUCCESS: Charts generated.")
    print("✅ Done. Charts are in:", OUTPUT_DIR)
    print("If anything failed, see:", ERROR_LOG)


if __name__ == "__main__":
    try:
        log_header()
        main()
    except Exception as e:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        log("ERROR: Script failed.")
        log(str(e))
        log("\nTRACEBACK:\n" + traceback.format_exc())
        print("❌ Error. See output/error_log.txt for details.")
        sys.exit(1)
