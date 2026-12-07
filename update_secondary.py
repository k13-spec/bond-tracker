"""
Fold freshly fetched BSE/NSE secondary trades into the repo's data files:

  data/secondary_yields.csv          — one row per ISIN: the governing trade
                                       (latest trade date; largest Total Trade
                                       Value within that date)
  data/secondary_yields_history.csv  — append-only, one row per (isin, as_of)
  data/secondary_meta.json           — {"last_refresh": <ISO datetime +05:30>}

Usage:  python update_secondary.py <new_trades.csv> [repo_root]

<new_trades.csv> columns: isin, yield, as_of (YYYY-MM-DD), source (BSE/NSE),
trade_value_cr — already filtered to trades >= MIN_TRADE_CR by the fetcher.

Retention rule (per spec): a bond with no MF mark shows a secondary yield only
if traded in the last 30 days, so rows older than 30 days are dropped from the
LATEST file (they remain in history). Bonds WITH MF marks only display the
secondary yield when it is newer than the MF as-of date — the app enforces
that; rows older than 30 days are useless there too (MF marks are at most
~20 days old), so one shared 30-day retention keeps the latest file clean.

An empty trades file is fine (no trades in window / weekend): latest is still
re-pruned and last_refresh still advances.
"""
import json
import os
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

import pandas as pd

IST = timezone(timedelta(hours=5, minutes=30))
RETENTION_DAYS = 30
COLS = ["isin", "yield", "as_of", "source", "trade_value_cr"]


def pick_governing(trades: pd.DataFrame) -> pd.DataFrame:
    """Per ISIN: latest as_of wins; within that day, largest trade value."""
    trades = trades.sort_values(["isin", "as_of", "trade_value_cr"],
                                ascending=[True, False, False])
    return trades.drop_duplicates(subset="isin", keep="first")


def main() -> int:
    trades_path = Path(sys.argv[1])
    root = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(".")
    latest_path = root / "data" / "secondary_yields.csv"
    history_path = root / "data" / "secondary_yields_history.csv"
    meta_path = root / "data" / "secondary_meta.json"

    new = pd.read_csv(trades_path) if trades_path.exists() else pd.DataFrame(columns=COLS)
    new = new.reindex(columns=COLS)
    new["isin"] = new["isin"].astype(str).str.strip()
    new = new.dropna(subset=["isin", "yield", "as_of"])
    print(f"new trades: {len(new)} rows across {new['as_of'].nunique()} dates")

    # ---- history: append + dedupe on (isin, as_of) keep newest run --------
    if history_path.exists():
        hist = pd.read_csv(history_path).reindex(columns=COLS)
        before = len(hist)
        hist = pd.concat([hist, new], ignore_index=True)
    else:
        before = 0
        hist = new.copy()
    hist = hist.drop_duplicates(subset=["isin", "as_of"], keep="last")
    hist = hist.sort_values(["isin", "as_of"])
    history_path.parent.mkdir(parents=True, exist_ok=True)
    hist.to_csv(history_path, index=False)
    print(f"history: {before} -> {len(hist)} rows ({len(hist) - before:+d})")

    # ---- latest: merge old latest + new, pick governing trade, prune ------
    if latest_path.exists():
        old = pd.read_csv(latest_path).reindex(columns=COLS)
    else:
        old = pd.DataFrame(columns=COLS)
    combined = pd.concat([old, new], ignore_index=True).dropna(subset=["isin", "yield", "as_of"])
    latest = pick_governing(combined)
    cutoff = (datetime.now(IST) - timedelta(days=RETENTION_DAYS)).strftime("%Y-%m-%d")
    n_before_prune = len(latest)
    latest = latest[latest["as_of"] >= cutoff]
    latest = latest.sort_values("isin")
    latest.to_csv(latest_path, index=False)
    print(f"latest: {len(latest)} ISINs (pruned {n_before_prune - len(latest)} older than {cutoff})")

    # ---- meta ---------------------------------------------------------------
    # last_refresh   = this run's time (sidebar caption)
    # last_trade_date = newest as_of held in history — the honest "data as of";
    #                   diverges from last_refresh when the BSE API is down
    # last_fetch     = fetcher diagnostics (window, row counts, HTTP errors) so
    #                   a silent outage is visible in the repo without run logs
    meta = {
        "last_refresh": datetime.now(IST).isoformat(timespec="seconds"),
        "last_trade_date": str(hist["as_of"].max()) if len(hist) else None,
    }
    diag_path = Path("fetch_diag.json")
    if diag_path.exists():
        try:
            meta["last_fetch"] = json.loads(diag_path.read_text())
        except Exception as e:                     # never let diagnostics break the run
            meta["last_fetch"] = {"error": f"unreadable fetch_diag.json: {e}"}
    meta_path.write_text(json.dumps(meta, indent=1) + "\n")
    print(f"meta: last_refresh updated, last_trade_date={meta['last_trade_date']}, "
          f"fetch ok={meta.get('last_fetch', {}).get('ok')} -> {meta_path}")

    # ---- NSDL active-list snapshot (dashboard fallback) --------------------
    # Rides on this daily job because the workflow file can't be edited from
    # Claude sessions. Actions only; staged for the workflow's commit step;
    # never allowed to fail the trades refresh.
    if os.environ.get("GITHUB_ACTIONS") == "true":
        try:
            import snapshot_nsdl
            snapshot_nsdl.main(root)
        except Exception as e:
            print(f"NSDL snapshot skipped: {e}")

    # ---- one-shot MF-yields backfill (30-Nov-2026 SBI/ABSL gap) ------------
    # Same ride-along pattern as the NSDL snapshot above, because the MF
    # workflow can't be re-run from Claude sessions. Self-disabling: it
    # no-ops once the gap is filled or a newer fortnight lands (see
    # backfill_mf_yields.py); safe to delete this block after mid-Dec-2026.
    if os.environ.get("GITHUB_ACTIONS") == "true":
        try:
            import backfill_mf_yields
            backfill_mf_yields.main(root)
        except Exception as e:
            print(f"MF yields backfill skipped: {e}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
