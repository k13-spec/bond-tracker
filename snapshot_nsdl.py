"""
Save a last-known-good copy of NSDL's active bond list into the repo, so the
dashboard keeps working when NSDL's server is down or refusing the app (it
answered 503 on 2026-12-02 and the whole bond tracker went blank).

  data/nsdl_active_snapshot.csv   — the raw NSDL columns the app uses, sorted
                                    by ISIN (small daily diffs)
  data/nsdl_snapshot_meta.json    — {"as_of": <ISO datetime +05:30>, "rows": N}

streamlit_app.py tries NSDL live first and falls back to this file, running
it through the same parser, so values are stored exactly as the live parser
would read them (str(cell).strip()).

Called from update_secondary.py at the end of the daily secondary-trades
workflow (the workflow file itself can't be edited from Claude sessions), and
only inside GitHub Actions. It stages its two files with `git add` so the
workflow's existing commit step picks them up. It never fails the parent
job and is time-boxed, because that job has a 15-minute limit.

Usage:  python snapshot_nsdl.py [repo_root]
"""
import csv
import io
import json
import subprocess
import sys
import time
import warnings
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests

IST = timezone(timedelta(hours=5, minutes=30))
BASE = "https://www.indiabondinfo.nsdl.com/bds-service/v1/public/bdsinfo"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Referer": "https://www.indiabondinfo.nsdl.com/CBDServices/",
    "Accept": "*/*",
}
# NSDL column names read by streamlit_app.py's _parse_nsdl_rows
COLUMNS = [
    "ISIN",
    "Name of Issuer",
    "Type of Instrument",
    "Series",
    "Security Description",
    "Mode of Issue",
    "Coupon Rate (%)",
    "Coupon Type",
    "Frequency of Interest Payment",
    "Date of Allotment",
    "Date of Redemption/Conversion",
    "Issue Size(in Rs.)",
    "Credit Rating",
    "Business Sector",
    "Type of Issuer-Ownership",
]
MIN_ROWS = 5000          # a shorter list is a broken download: keep the old copy
DOWNLOAD_BUDGET_S = 150  # hard cap on the download, across both attempts


def _ensure_openpyxl():
    """The secondary-trades workflow installs only requests + pandas."""
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        print("  installing openpyxl (runtime bootstrap)...", file=sys.stderr)
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q",
                               "openpyxl"])


def _download(deadline: float) -> bytes:
    last = None
    for attempt in range(2):
        try:
            s = requests.Session()
            s.headers.update(HEADERS)
            try:
                s.get("https://www.indiabondinfo.nsdl.com/CBDServices/", timeout=15)
            except requests.RequestException:
                pass
            time.sleep(0.3)
            r = s.get(f"{BASE}/listofsecurities?type=Active", timeout=(15, 60),
                      stream=True)
            r.raise_for_status()
            buf = io.BytesIO()
            for chunk in r.iter_content(chunk_size=1 << 16):
                buf.write(chunk)
                if time.time() > deadline:
                    raise TimeoutError("download exceeded its time budget")
            return buf.getvalue()
        except Exception as e:
            last = e
            print(f"  NSDL active-list download failed (attempt {attempt + 1}): {e}",
                  file=sys.stderr)
            if time.time() + 5 > deadline:
                break
            time.sleep(5)
    raise last


def main(root=".") -> int:
    root = Path(root)
    csv_path = root / "data" / "nsdl_active_snapshot.csv"
    meta_path = root / "data" / "nsdl_snapshot_meta.json"

    _ensure_openpyxl()
    import openpyxl

    data = _download(time.time() + DOWNLOAD_BUDGET_S)
    warnings.filterwarnings("ignore")
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    rows = list(wb.active.iter_rows(values_only=True))
    if len(rows) < 2:
        raise ValueError("NSDL returned an empty list")
    hdr = {h: i for i, h in enumerate(rows[0]) if h}
    missing = [c for c in COLUMNS if c not in hdr]
    if missing:
        print(f"  NSDL snapshot: columns absent from NSDL's file: {missing}")
    isin_idx = hdr.get("ISIN", 1)

    def cell(row, name):
        i = isin_idx if name == "ISIN" else hdr.get(name)
        v = row[i] if i is not None and i < len(row) else None
        return "" if v is None else str(v).strip()

    out = []
    for row in rows[1:]:
        if not row:
            continue
        if not cell(row, "ISIN").startswith("IN"):
            continue
        out.append([cell(row, c) for c in COLUMNS])
    out.sort(key=lambda r: r[0])       # stable: small day-to-day git diffs

    if len(out) < MIN_ROWS:
        raise ValueError(f"only {len(out)} ISINs in NSDL's list (< {MIN_ROWS}); "
                         "keeping the previous snapshot")

    csv_path.parent.mkdir(parents=True, exist_ok=True)
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(COLUMNS)
        w.writerows(out)
    meta = {
        "as_of": datetime.now(IST).isoformat(timespec="seconds"),
        "rows": len(out),
        "source": "NSDL listofsecurities?type=Active",
    }
    meta_path.write_text(json.dumps(meta, indent=1) + "\n")
    print(f"NSDL snapshot: {len(out)} ISINs -> {csv_path} "
          f"({csv_path.stat().st_size / 1e6:.1f} MB)")

    # Stage for the calling workflow's commit step (its own `git add` names
    # only the secondary-trades files).
    subprocess.run(["git", "add", "data/nsdl_active_snapshot.csv",
                    "data/nsdl_snapshot_meta.json"], cwd=root, check=False)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else "."))
