"""
Stockpile reconciliation check.

Compares successive Stockpile*.csv snapshots (this folder) against the
Consumption and Receiving tabs of ../Production.xlsx to explain day-over-day
changes in each pile's Total In / Total Out. What's left over after
Consumption + Receiving is the "unexplained" movement -- expected to be
material transfers between yard piles (same lot) and regrades (lot changes,
sometimes logged in the Breaking/Burning tabs, otherwise tracked elsewhere).

Usage:  py -I reconcile.py
Outputs (written next to this script):
  reconciliation_report.csv   - per pile, per snapshot window
  lot_level_imbalance.csv     - per lot, per snapshot window (net check)
Also prints a summary to stdout, including a full-period check (first
snapshot vs. most recent) and an attempt to pair opposite-signed lot
imbalances that look like the same cross-lot regrade.
"""
import csv
import datetime as dt
import glob
import os
import shutil
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
REPO_ROOT = os.path.dirname(HERE)
XLSX_PATH = os.path.join(REPO_ROOT, "Production.xlsx")

THRESH = 1000           # lb threshold for "significant" residual
PAIR_TOLERANCE = 0.05   # 5% relative tolerance when pairing opposite lot nets


def load_snapshot(path):
    piles = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        next(reader)  # header
        for row in reader:
            if len(row) < 10 or not row[0]:
                continue
            pile, desc, lot, yard, tin, tout, stock = row[0:7]
            try:
                tin_v, tout_v, stock_v = int(tin), int(tout), int(stock)
            except ValueError:
                continue
            piles[pile] = {"desc": desc, "lot": lot, "yard": yard,
                            "in": tin_v, "out": tout_v, "stock": stock_v}
    return piles


def discover_snapshots():
    paths = sorted(glob.glob(os.path.join(HERE, "Stockpile*.csv")))
    snaps = []
    for p in paths:
        ts = dt.datetime.fromtimestamp(os.path.getctime(p))
        snaps.append((p, ts, load_snapshot(p)))
    snaps.sort(key=lambda x: x[1])
    return snaps


def open_workbook_readonly(path):
    try:
        return openpyxl.load_workbook(path, data_only=True, read_only=True)
    except PermissionError:
        tmpdir = tempfile.mkdtemp(prefix="reconcile_xlsx_")
        tmp_path = os.path.join(tmpdir, os.path.basename(path))
        shutil.copy2(path, tmp_path)
        wb = openpyxl.load_workbook(tmp_path, data_only=True, read_only=True)
        wb._reconcile_tmpdir = tmpdir  # cleaned up by caller if desired
        return wb


def norm_pile(code):
    code = str(code).strip().upper()
    return str(int(code)) if code.isdigit() else code


def full_dt(d, t):
    if d is None:
        return None
    if isinstance(t, dt.time):
        return dt.datetime(d.year, d.month, d.day, t.hour, t.minute, t.second)
    if isinstance(d, dt.datetime):
        return d
    return None


def load_consumption(wb):
    ws = wb["Consumption"]
    recs = []
    for r in ws.iter_rows(min_row=1, values_only=True):
        if r[6] is None or r[7] is None or r[10] is None:
            continue
        recs.append({"pile": norm_pile(r[6]), "lot": str(r[7]).strip(),
                      "ts": full_dt(r[10], r[11]), "net": r[9]})
    return recs


def load_receiving(wb):
    ws = wb["Receiving"]
    recs = []
    for r in ws.iter_rows(min_row=1, values_only=True):
        if r[9] is None or r[8] is None:
            continue
        ts = full_dt(r[16], r[17]) or full_dt(r[13], r[14])
        recs.append({"pile": norm_pile(r[9]), "lot": str(r[8]).strip(),
                      "ts": ts, "net": r[22]})
    return recs


def load_date_rows(wb, sheet, date_col):
    ws = wb[sheet]
    return [r for r in ws.iter_rows(min_row=2, values_only=True) if r[date_col] is not None]


def build_pile_rows(piles_a, piles_b, ts_a, ts_b, consumption, receiving, breaking, burning):
    rows = []
    for pile in sorted(set(piles_a) | set(piles_b)):
        a, b = piles_a.get(pile), piles_b.get(pile)
        if a is None or b is None:
            continue  # pile added/removed between snapshots; not a reconciliation case
        delta_in, delta_out = b["in"] - a["in"], b["out"] - a["out"]
        if delta_in == 0 and delta_out == 0:
            continue

        lot = b["lot"]
        pile_norm = norm_pile(pile)
        cons = [c for c in consumption if c["pile"] == pile_norm and c["lot"] == lot
                and c["ts"] and ts_a < c["ts"] <= ts_b]
        recv = [r for r in receiving if r["pile"] == pile_norm and r["lot"] == lot
                and r["ts"] and ts_a < r["ts"] <= ts_b]
        explained_out, explained_in = sum(c["net"] for c in cons), sum(r["net"] for r in recv)
        residual_in, residual_out = delta_in - explained_in, delta_out - explained_out

        notes = []
        for brow in breaking:
            bdate = brow[0]
            if isinstance(bdate, dt.datetime) and ts_a.date() <= bdate.date() <= ts_b.date():
                fr, to = norm_pile(brow[4]) if brow[4] is not None else None, norm_pile(brow[5]) if brow[5] is not None else None
                if pile_norm in (fr, to):
                    notes.append(f"Breaking {bdate.date()} {brow[4]}->{brow[5]} {brow[2]}lb")
        for brow in burning:
            bdate = brow[0]
            if isinstance(bdate, dt.datetime) and ts_a.date() <= bdate.date() <= ts_b.date():
                fr, to = norm_pile(brow[2]) if brow[2] is not None else None, norm_pile(brow[3]) if brow[3] is not None else None
                if pile_norm in (fr, to):
                    notes.append(f"Burning {bdate.date()} {brow[2]}->{brow[3]} {brow[1]}lb")

        rows.append({
            "pile": pile, "lot": lot, "desc": a["desc"],
            "delta_in": delta_in, "delta_out": delta_out,
            "explained_in": explained_in, "explained_out": explained_out,
            "residual_in": residual_in, "residual_out": residual_out,
            "note": "; ".join(notes),
        })
    return rows


def pair_lot_imbalances(lot_summary):
    """Pair opposite-signed lot nets of similar magnitude, best (closest) match
    first -- these look like a single cross-lot regrade/transfer rather than two
    separate problems. This is a magnitude-only heuristic: it does not know
    which commodities can plausibly regrade into each other, so treat matches
    as candidates to verify, not confirmed explanations."""
    candidates = [(lot, desc, net) for lot, desc, _, _, net in lot_summary if abs(net) >= THRESH]
    positives = [c for c in candidates if c[2] > 0]
    negatives = [c for c in candidates if c[2] < 0]

    possible = []
    for plot, pdesc, pnet in positives:
        for nlot, ndesc, nnet in negatives:
            tol = PAIR_TOLERANCE * max(abs(nnet), pnet)
            diff = abs(abs(nnet) - pnet)
            if diff <= tol:
                possible.append((diff, plot, pdesc, pnet, nlot, ndesc, nnet))
    possible.sort(key=lambda x: x[0])  # best (smallest diff) matches first

    used_pos, used_neg, pairs = set(), set(), []
    for diff, plot, pdesc, pnet, nlot, ndesc, nnet in possible:
        if plot in used_pos or nlot in used_neg:
            continue
        used_pos.add(plot)
        used_neg.add(nlot)
        pairs.append((plot, pdesc, pnet, nlot, ndesc, nnet))

    paired_lots = used_pos | used_neg
    unmatched = [c for c in candidates if c[0] not in paired_lots]
    return pairs, unmatched


def main():
    snaps = discover_snapshots()
    if len(snaps) < 2:
        print("Need at least 2 snapshots; found", len(snaps))
        return

    wb = open_workbook_readonly(XLSX_PATH)
    consumption = load_consumption(wb)
    receiving = load_receiving(wb)
    breaking = load_date_rows(wb, "Breaking", 0)
    burning = load_date_rows(wb, "Burning", 0)

    windows = [(i, i + 1) for i in range(len(snaps) - 1)]
    if len(snaps) > 2:
        windows.append((0, len(snaps) - 1))  # full period, least sensitive to snapshot-timing noise

    all_rows = []        # (window_label, row)
    report_csv_rows = []

    for i, j in windows:
        path_a, ts_a, piles_a = snaps[i]
        path_b, ts_b, piles_b = snaps[j]
        label = f"{os.path.basename(path_a)} -> {os.path.basename(path_b)}"
        rows = build_pile_rows(piles_a, piles_b, ts_a, ts_b, consumption, receiving, breaking, burning)
        for r in rows:
            all_rows.append((label, r))
            report_csv_rows.append([label, r["pile"], r["lot"], r["desc"],
                                     r["delta_in"], r["delta_out"], r["explained_in"], r["explained_out"],
                                     r["residual_in"], r["residual_out"], r["note"]])

    report_path = os.path.join(HERE, "reconciliation_report.csv")
    with open(report_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Window", "Pile", "Lot", "Description", "DeltaIn", "DeltaOut",
                    "ExplainedIn(Receiving)", "ExplainedOut(Consumption)",
                    "ResidualIn", "ResidualOut", "Notes(Breaking/Burning)"])
        w.writerows(report_csv_rows)

    lot_path = os.path.join(HERE, "lot_level_imbalance.csv")
    lot_csv_rows = []

    print("=" * 70)
    print("STOCKPILE RECONCILIATION SUMMARY")
    print("Snapshots found:", ", ".join(os.path.basename(p) for p, _, _ in snaps))
    print("=" * 70)

    for i, j in windows:
        path_a, ts_a, _ = snaps[i]
        path_b, ts_b, _ = snaps[j]
        label = f"{os.path.basename(path_a)} -> {os.path.basename(path_b)}"
        rows = [r for (lbl, r) in all_rows if lbl == label]
        lots = sorted(set(r["lot"] for r in rows))
        lot_summary = []
        for lot in lots:
            lrows = [r for r in rows if r["lot"] == lot]
            sum_ri = sum(r["residual_in"] for r in lrows)
            sum_ro = sum(r["residual_out"] for r in lrows)
            lot_summary.append((lot, lrows[0]["desc"], sum_ri, sum_ro, sum_ri - sum_ro))
            lot_csv_rows.append([label, lot, lrows[0]["desc"], sum_ri, sum_ro, sum_ri - sum_ro])

        total_net = sum(x[4] for x in lot_summary)
        is_full_period = (i, j) == (0, len(snaps) - 1)
        tag = "  [FULL PERIOD]" if is_full_period else ""
        print(f"\nWindow: {label}{tag}")
        print(f"  Total net unexplained across all lots: {total_net:,.0f} lb")

        pairs, unmatched = pair_lot_imbalances(lot_summary)
        if pairs:
            print("  Likely cross-lot transfers/regrades (opposite, matching-magnitude nets):")
            for plot, pdesc, pnet, nlot, ndesc, nnet in pairs:
                print(f"    {ndesc} (lot {nlot}, {nnet:,.0f}) -> {pdesc} (lot {plot}, +{pnet:,.0f})")
        if unmatched:
            print("  UNEXPLAINED net lot imbalance (investigate):")
            for lot, desc, net in sorted(unmatched, key=lambda x: -abs(x[2])):
                print(f"    Lot {lot} ({desc}): NET {net:,.0f} lb")

    with open(lot_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Window", "Lot", "Description", "SumResidualIn", "SumResidualOut", "NetImbalance"])
        w.writerows(lot_csv_rows)

    print("\n" + "=" * 70)
    print("Detailed per-pile report:", report_path)
    print("Lot-level summary report:", lot_path)


if __name__ == "__main__":
    main()
