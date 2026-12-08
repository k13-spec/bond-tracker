"""
One-shot backfill of the 30-Nov-2026 MF yields snapshot, which shipped
without SBI and Aditya Birla (2,919 yields vs a healthy ~3,800+): fetch
just the missing AMCs' disclosures and fold them into
data/mf_yields.csv + data/mf_yields_history.csv.

Rides on the daily secondary-trades workflow via update_secondary.py,
the same pattern as snapshot_nsdl.py, because the MF-yields workflow
can't be re-run and workflow files can't be edited from Claude sessions.

Self-disabling: it runs only while data/mf_yields.csv's yield-bearing
as_of equals TARGET_AS_OF and at least one of TARGET_AMCS is absent from
the holders column. A successful backfill, or the next fortnight's
refresh, makes the guard false and this becomes a no-op. Safe to delete
after mid-Dec-2026.

Never fails the caller, time-boxed to fit the 15-minute job, and stages
what it writes with `git add` for the workflow's commit step. Every
attempt writes data/mf_backfill_log.txt (also staged), so the outcome —
including discovery candidates when an AMC still can't be fetched — is
readable from the repo without Actions access.
"""
import io
import re
import subprocess
import sys
import time
import zipfile
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

TARGET_AS_OF = "2026-11-30"
TARGET_D = date(2026, 11, 30)
TARGET_AMCS = ["SBI", "Aditya Birla"]
# Must mirror build_mf_yields.py's `files` dict order (yield priority).
PRIORITY = ["HDFC", "SBI", "ICICI Pru", "Aditya Birla", "Axis", "Nippon",
            "Kotak", "UTI", "Tata"]
HISTORY_COLS = ["isin", "as_of", "yield", "source", "holders"]
LATEST_COLS = ["isin", "yield", "as_of", "holders", "source",
               "mf_rating", "instrument_name"]
BUDGET_S = 420            # the parent job has a 15-minute limit
IST = timezone(timedelta(hours=5, minutes=30))

LOG = []


def log(msg):
    print(msg, flush=True)
    LOG.append(str(msg))


def _prio(name):
    return PRIORITY.index(name) if name in PRIORITY else len(PRIORITY)


def _ensure_parsers():
    """The secondary-trades workflow installs only requests + pandas."""
    for mod, pkg in (("openpyxl", "openpyxl"), ("xlrd", "xlrd")):
        try:
            __import__(mod)
        except ImportError:
            log(f"  installing {pkg} (runtime bootstrap)...")
            subprocess.check_call([sys.executable, "-m", "pip", "install",
                                   "-q", pkg], timeout=300)


def _ensure_playwright(deadline):
    """Pre-install Playwright within our own budget, so discover_links'
    internal install (with far longer timeouts) can't blow it."""
    try:
        import playwright  # noqa: F401
        return True
    except ImportError:
        pass
    if deadline - time.time() < 240:
        log("  not enough budget left to install playwright — skipping discovery")
        return False
    try:
        subprocess.run([sys.executable, "-m", "pip", "install", "-q",
                        "playwright"], check=True, timeout=180)
        subprocess.run([sys.executable, "-m", "playwright", "install",
                        "chromium"], check=True, timeout=max(60, int(deadline - time.time() - 60)))
        return True
    except Exception as e:
        log(f"  playwright install failed ({e}) — skipping discovery")
        return False


def _date_variants():
    d = TARGET_D
    day = d.day
    ordsfx = {1: "st", 2: "nd", 3: "rd", 21: "st", 22: "nd", 23: "rd",
              31: "st"}.get(day, "th")
    return (day, ordsfx, d.strftime("%B").lower(), d.strftime("%b").lower(),
            d.strftime("%Y"), f"{day:02d}", f"{d.month:02d}", d.strftime("%y"))


def fetch_sbi(fd, tmp, deadline):
    day, ordsfx, mon_full, mon_abbr, yyyy, dd, _mm, _yy = _date_variants()
    base = "https://www.sbimf.com/docs/default-source/scheme-portfolios/"
    names, seen = [], set()
    for m in (mon_full, mon_abbr):
        for daytok in (f"{day}{ordsfx}", str(day), dd):
            for n in (
                f"debt-schemes-fortnightly-portfolio---as-on-{daytok}-{m}-{yyyy}.xlsx",
                f"debt-schemes-fortnightly-portfolio-as-on-{daytok}-{m}-{yyyy}.xlsx",
                f"debt-schemes-fortnightly-portfolio---{daytok}-{m}-{yyyy}.xlsx",
                f"fortnightly-portfolio---debt-schemes---as-on-{daytok}-{m}-{yyyy}.xlsx",
            ):
                if n not in seen:
                    seen.add(n)
                    names.append(n)
    content, matched = fd.try_urls([base + n for n in names])
    if not content and _ensure_playwright(deadline) and deadline - time.time() > 150:
        log("  SBI probes missed — headless-browser discovery…")
        links = fd.discover_links(
            "https://www.sbimf.com/portfolios",
            re.compile(r"fortnight|portfolio", re.I),
            click_texts=("Fortnightly", "Debt"))
        cands = [u for u in links
                 if re.search(r"\.(zip|xlsx?)(\?|$)", u, re.I)
                 and re.search(r"fortnight", u, re.I)]
        toks = fd.date_tokens(TARGET_D)
        dated = [u for u in cands if any(t in u.lower() for t in toks)]
        for u in dated:
            try:
                r = fd.get(u)
                if len(r.content) > 5000:
                    content, matched = r.content, u
                    log(f"  SBI discovered via page: {u}")
                    break
            except Exception as e:
                log(f"  SBI discovered candidate failed ({u}): {e}")
        if not content:
            log(f"  SBI discovery candidates not matching {TARGET_AS_OF}:")
            for u in cands[:10]:
                log(f"    {u}")
    if not content:
        log("  SBI MISS — still unfetchable")
        return []
    p = tmp / "sbi" / "sbi.xlsx"
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(content)
    log(f"  SBI saved ({len(content):,} bytes) from {matched}")
    return [p]


def fetch_absl(fd, tmp, deadline):
    _day, _o, mon_full, mon_abbr, yyyy, dd, mm, yy = _date_variants()
    ddmmyy = f"{dd}{mm}{yy}"
    names = [
        # current convention (30-Sep-2026 onward, per ABSL's own file list
        # captured by discovery on 7-Dec-2026): hyphenated dd-mm-yyyy
        f"absl_fortnightly_portfolio_report-{dd}-{mm}-{yyyy}.zip",
        f"absl_fortnightly_portfolio_report_{ddmmyy}.zip",
        f"sebi_fortnightly_portfolio_report_{ddmmyy}.zip",
        f"sebifortnightlyportfolioreport{ddmmyy}.xls",
        f"sebifortnightlyportfolioreport{ddmmyy}.xlsx",
        f"sebi_fortnightly_portfolio_{dd}-{mon_full}-{yyyy}.zip",
        f"sebi_fortnightly_portfolio_{dd}-{mon_abbr}-{yyyy}.zip",
        f"sebi_fortnightly_portfolio-{dd}-{mon_full}-{yyyy}.zip",
        f"sebi_fortnightly_portfolio_{dd}_{mon_abbr}-{yyyy}.zip",
        f"abslmf_fortnightlydisclosure-{dd}-{mm}-{yy}.zip",
    ]
    urls = [f"https://mutualfund.adityabirlacapital.com/-/media/bsl/files/resources/"
            f"fortnightly-portfolio/{yyyy}/{n}" for n in names]
    content, matched = fd.try_urls(urls)
    if not content and _ensure_playwright(deadline) and deadline - time.time() > 150:
        log("  ABSL probes missed — headless-browser discovery…")
        links = fd.discover_links(
            "https://mutualfund.adityabirlacapital.com/forms-and-downloads/portfolio",
            re.compile(r"fortnight", re.I),
            click_texts=("Fortnightly Portfolio", "Fortnightly"))
        cands = [u for u in links if re.search(r"\.(zip|xlsx?)(\?|$)", u, re.I)]
        # ABSL's page links to a CDN host (abcscprod.azureedge.net) that does
        # not resolve from GitHub runners — the same /-/media/... path serves
        # from the main domain, so try that rewrite for every off-domain URL.
        from urllib.parse import urlsplit
        rewritten = []
        for u in cands:
            rewritten.append(u)
            try:
                parts = urlsplit(u)
                if parts.netloc and "adityabirlacapital.com" not in parts.netloc:
                    rewritten.append(
                        "https://mutualfund.adityabirlacapital.com" + parts.path
                        + (("?" + parts.query) if parts.query else ""))
            except Exception:
                pass
        cands = rewritten
        toks = fd.date_tokens(TARGET_D)
        dated = [u for u in cands if any(t in u.lower() for t in toks)]
        for u in dated:
            try:
                r = fd.get(u)
                if len(r.content) > 5000:
                    content, matched = r.content, u
                    log(f"  ABSL discovered via page: {u}")
                    break
            except Exception as e:
                log(f"  ABSL discovered candidate failed ({u}): {e}")
        if not content:
            log(f"  ABSL discovery candidates not matching {TARGET_AS_OF}:")
            for u in cands[:10]:
                log(f"    {u}")
    if not content:
        log("  ABSL MISS — still unfetchable")
        return []
    absl_dir = tmp / "absl"
    absl_dir.mkdir(parents=True, exist_ok=True)
    if content[:2] == b"PK" and ".zip" in str(matched).lower():
        zipfile.ZipFile(io.BytesIO(content)).extractall(absl_dir)
        log(f"  ABSL unzipped: {matched.rsplit('/', 1)[-1]}")
    else:
        ext = ".xlsx" if content[:2] == b"PK" else ".xls"
        (absl_dir / f"absl{ext}").write_bytes(content)
        log(f"  ABSL saved ({len(content):,} bytes) from {matched}")
    return sorted(absl_dir.glob("*.xls*"))


def aggregate(bmy, amc, paths):
    """Parse an AMC's workbook(s) into {isin: {y, rating, name, mv, has_mv}},
    mirroring build_mf_yields.build()'s per-AMC folding."""
    data = {}
    for p in paths:
        try:
            recs = bmy.parse_any(p)
        except Exception as e:
            log(f"  WARN {amc}: failed to parse {p}: {e}")
            continue
        for isin, y, rating, name, mv in recs:
            e = data.setdefault(isin, {"y": None, "rating": rating or "",
                                       "name": name or "", "mv": 0.0,
                                       "has_mv": False})
            if mv:
                e["mv"] += mv
                e["has_mv"] = True
            if e["y"] is None and y is not None:
                e["y"] = round(y, 4)
            if not e["rating"] and rating:
                e["rating"] = rating
            if not e["name"] and name:
                e["name"] = name
    log(f"  {amc}: parsed {len(data)} ISINs, "
        f"{sum(1 for v in data.values() if v['y'] is not None)} with yield")
    return data


def holders_parts(s):
    """'HDFC (2); Nippon (40)' -> [('HDFC', 'HDFC (2)'), ...] preserving the
    original text of each part so untouched holders round-trip unchanged."""
    out = []
    for p in str(s).split(";"):
        p = p.strip()
        if p:
            out.append((p.split("(")[0].strip(), p))
    return out


def holder_text(amc, rec):
    return f"{amc} ({round(rec['mv'] / 100):,})" if rec["has_mv"] else amc


def merge(pd, latest, fetched):
    """Fold fetched {amc: {isin: rec}} into the latest snapshot DataFrame,
    reproducing what a clean full build would have produced: holders in
    priority order, yield/source from the highest-priority discloser."""
    records = latest.to_dict("records")
    by_isin = {str(r["isin"]).strip(): r for r in records}
    added_rows, enriched, yield_fills, yield_upgrades = 0, 0, 0, 0

    for amc in sorted(fetched, key=_prio):
        for isin, rec in fetched[amc].items():
            row = by_isin.get(isin)
            if row is None:
                row = {
                    "isin": isin,
                    "yield": rec["y"] if rec["y"] is not None else None,
                    "as_of": TARGET_AS_OF if rec["y"] is not None else None,
                    "holders": holder_text(amc, rec),
                    "source": amc if rec["y"] is not None else None,
                    "mf_rating": rec["rating"] or None,
                    "instrument_name": rec["name"] or None,
                }
                by_isin[isin] = row
                records.append(row)
                added_rows += 1
                continue
            parts = holders_parts(row.get("holders", ""))
            if all(name != amc for name, _ in parts):
                pos = len(parts)
                for i, (name, _) in enumerate(parts):
                    if _prio(name) > _prio(amc):
                        pos = i
                        break
                parts.insert(pos, (amc, holder_text(amc, rec)))
                row["holders"] = "; ".join(t for _, t in parts)
                enriched += 1
            if rec["y"] is not None:
                cur_src = row.get("source")
                cur_src = cur_src if isinstance(cur_src, str) and cur_src else None
                if row.get("yield") is None or pd.isna(row.get("yield")):
                    row["yield"] = rec["y"]
                    row["as_of"] = TARGET_AS_OF
                    row["source"] = amc
                    yield_fills += 1
                elif cur_src is not None and _prio(amc) < _prio(cur_src):
                    row["yield"] = rec["y"]
                    row["as_of"] = TARGET_AS_OF
                    row["source"] = amc
                    yield_upgrades += 1
            if rec["rating"] and (row.get("mf_rating") is None
                                  or pd.isna(row.get("mf_rating"))
                                  or not str(row.get("mf_rating")).strip()):
                row["mf_rating"] = rec["rating"]
            if rec["name"] and (row.get("instrument_name") is None
                                or pd.isna(row.get("instrument_name"))
                                or not str(row.get("instrument_name")).strip()):
                row["instrument_name"] = rec["name"]

    log(f"merge: +{added_rows} new ISINs, {enriched} existing rows gained a "
        f"holder, {yield_fills} yields filled, {yield_upgrades} yields "
        f"re-sourced by priority")
    return pd.DataFrame(records).reindex(columns=LATEST_COLS)


def main(root=".") -> int:
    root = Path(root)
    deadline = time.time() + BUDGET_S
    latest_path = root / "data" / "mf_yields.csv"
    history_path = root / "data" / "mf_yields_history.csv"
    log_path = root / "data" / "mf_backfill_log.txt"

    import pandas as pd
    if not latest_path.exists():
        return 0
    latest = pd.read_csv(latest_path)

    # ---- self-disabling guard ------------------------------------------
    as_of_vals = set(latest.loc[latest["yield"].notna(), "as_of"].dropna())
    if as_of_vals != {TARGET_AS_OF}:
        return 0          # a newer fortnight has landed — never run again
    present = set()
    for h in latest["holders"].dropna().astype(str):
        for part in h.split(";"):
            present.add(part.split("(")[0].strip())
    absent = [a for a in TARGET_AMCS if a not in present]
    if not absent:
        return 0          # backfill already done

    log(f"MF yields backfill ({datetime.now(IST).isoformat(timespec='seconds')}): "
        f"as_of {TARGET_AS_OF} is missing {', '.join(absent)} — fetching")
    try:
        _ensure_parsers()
        import fetch_disclosures as fd
        import build_mf_yields as bmy

        tmp = Path("mf_backfill_tmp")
        fetched = {}
        if "SBI" in absent and time.time() < deadline:
            paths = fetch_sbi(fd, tmp, deadline)
            if paths:
                fetched["SBI"] = aggregate(bmy, "SBI", paths)
        if "Aditya Birla" in absent and time.time() < deadline:
            paths = fetch_absl(fd, tmp, deadline)
            if paths:
                fetched["Aditya Birla"] = aggregate(bmy, "Aditya Birla", paths)
        fetched = {k: v for k, v in fetched.items() if v}

        if not fetched:
            log("backfill: nothing fetched — repo data left untouched; "
                "will retry on the next daily run")
            _write_log(log_path, root)
            return 0

        merged = merge(pd, latest, fetched)

        # ---- sanity: never shrink or drop ------------------------------
        old_isins = set(latest["isin"].astype(str))
        new_isins = set(merged["isin"].astype(str))
        n_old = int(latest["yield"].notna().sum())
        n_new = int(merged["yield"].notna().sum())
        if not old_isins <= new_isins or n_new < n_old:
            log(f"ABORT: merged snapshot shrank ({n_old} -> {n_new} yields, "
                f"{len(old_isins - new_isins)} ISINs lost) — not writing")
            _write_log(log_path, root)
            return 0

        merged = merged.sort_values("isin")
        merged.to_csv(latest_path, index=False)
        log(f"latest: {n_old} -> {n_new} yields across {len(merged)} ISINs "
            f"-> {latest_path}")

        # ---- history: replace the TARGET_AS_OF rows with merged values --
        new_hist = merged[merged["yield"].notna()].reindex(
            columns=HISTORY_COLS).copy()
        new_hist["isin"] = new_hist["isin"].astype(str).str.strip()
        if history_path.exists():
            hist = pd.read_csv(history_path).reindex(columns=HISTORY_COLS)
            before = len(hist)
            hist = pd.concat([hist, new_hist], ignore_index=True)
        else:
            before = 0
            hist = new_hist
        hist = hist.drop_duplicates(subset=["isin", "as_of"], keep="last")
        hist = hist.sort_values(["isin", "as_of"])
        hist.to_csv(history_path, index=False)
        log(f"history: {before} -> {len(hist)} rows ({len(hist) - before:+d})")

        _write_log(log_path, root)
        subprocess.run(["git", "add", "data/mf_yields.csv",
                        "data/mf_yields_history.csv"], cwd=root, check=False)
        log("backfill: staged for the workflow's commit step")
    except Exception as e:
        import traceback
        log(f"backfill failed: {e}")
        log(traceback.format_exc())
        _write_log(log_path, root)
    return 0


def _write_log(log_path, root):
    try:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        log_path.write_text("\n".join(LOG) + "\n", encoding="utf-8")
        subprocess.run(["git", "add", str(log_path.relative_to(root))],
                       cwd=root, check=False)
    except Exception as e:
        print(f"  could not write backfill log: {e}", file=sys.stderr)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else "."))
