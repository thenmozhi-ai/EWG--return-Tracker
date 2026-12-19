#!/usr/bin/env python3
"""EWG (Omron SG) daily return tracker update.

Merges a daily marketplace return export (Graas "Returned" layout) into the master
tracker tab "OMRON Return report - New Format" and writes a daily summary workbook.

GRAAS-owned columns (B-L) may be filled/refreshed. MGL / OMRON columns (M-V) are NEVER touched.
"""
import argparse, os, re, sys, datetime as dt
import pandas as pd
import openpyxl
from copy import copy
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.utils import get_column_letter as L

DATE_FMT = "yyyy-mm-dd h:mm"
CANCEL_RE = re.compile(r"cancel|refund only", re.I)      # no physical return expected
RECEIVED_OK = {"yes", "refund received"}

# ---- helpers -------------------------------------------------------------------------
def nk(s):  # normalise a header name
    return re.sub(r"[^a-z0-9]", "", str(s).lower()) if s is not None else ""

def blank(v):
    return v is None or (isinstance(v, float) and v != v) or (isinstance(v, str) and not v.strip()) or v is pd.NaT

def clean_text(v):
    if blank(v): return None
    return re.sub(r"\s+", " ", str(v)).strip()

def norm_order(v):
    if blank(v): return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    s = re.sub(r"\s+", "", str(v)).upper()
    s = re.sub(r"_RETURN$", "", s)
    return re.sub(r"^(\d+)\.0$", r"\1", s)

def norm_sku(v):
    if blank(v): return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return re.sub(r"\s+", "", str(v)).upper()

NO_TRK = {"0", "NAN", "NONE", "-", "N/A", "NA", "NULL", "#N/A"}
def norm_trk(v):
    t = "" if blank(v) else re.sub(r"\s+", "", str(v)).upper()
    return "" if t in NO_TRK else t

def to_dt(v):
    if blank(v): return None
    if isinstance(v, pd.Timestamp): return v.to_pydatetime()
    if isinstance(v, dt.datetime): return v
    if isinstance(v, dt.date): return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        return dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v)) if 30000 < v < 80000 else None
    s = str(v).strip()
    for f in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y", "%d-%m-%Y %H:%M:%S", "%d-%m-%Y %H:%M",
              "%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%d %b %Y", "%d %b %Y %H:%M"):
        try: return dt.datetime.strptime(s, f)
        except ValueError: pass
    try:
        r = pd.to_datetime(s, dayfirst=True, errors="coerce")
        return None if pd.isna(r) else r.to_pydatetime()
    except Exception:
        return None

def canon_mp(v):
    s = str(v or "").lower()
    if "shopify" in s: return "SHOPIFY"
    if "shopee" in s:  return "Shopee-Omron SG"
    if "lazada" in s:  return "Lazada-Omron SG"
    if "amazon" in s:  return "Amazon-SG"
    return clean_text(v)

# ---- export reading ------------------------------------------------------------------
ALIASES = {
    "order":    ["orderid", "ordernumber", "ordersn", "ordernum"],
    "invoice":  ["invoicenumber", "invoiceno"],
    "mp":       ["marketplaces", "marketplace", "marketplaceplatform", "platform", "channel", "nickname"],
    "ret_id":   ["returnorderid", "returnid", "returnsn", "returnordersn"],
    "sku":      ["sellerskuid", "sku", "sellersku"],
    "ord_date": ["orderdate", "invoicedate"],
    "ret_date": ["returnorderdate", "returnrequestdate", "returndate", "returncreatedate"],
    "status":   ["logisticstatus", "trackingstatus", "returnstatus", "returnlogisticstatus"],
    "trk":      ["trackingnumber", "returnlogistictrackingnumber", "trackingno", "returntrackingnumber"],
    "reason":   ["reason", "returnreason", "grassreturnreason", "graasreturnreason"],
    "qty":      ["qty", "quantity", "returnqty", "returnquantity"],
}

def find_header(df_raw):
    for i in range(min(20, len(df_raw))):
        names = {nk(x) for x in df_raw.iloc[i].tolist()}
        if names & set(ALIASES["order"]) and (names & set(ALIASES["trk"]) or names & set(ALIASES["sku"])):
            return i
    return None

def read_export(path, sheet=None):
    if path.lower().endswith((".csv", ".txt")):
        frames = {"csv": pd.read_csv(path, header=None, dtype=object)}
    else:
        frames = pd.read_excel(path, sheet_name=sheet if sheet else None, header=None, dtype=object)
        if sheet: frames = {sheet: frames}
    for name, raw in frames.items():
        h = find_header(raw)
        if h is None: continue
        cols = [nk(c) for c in raw.iloc[h].tolist()]
        df = raw.iloc[h + 1:].reset_index(drop=True)
        df.columns = range(df.shape[1])
        mapping = {}
        for key, al in ALIASES.items():
            for i, c in enumerate(cols):
                if c in al and key not in mapping: mapping[key] = i; break
        return name, df, mapping
    raise ValueError(f"no sheet in {path} has an order-id + tracking/SKU header row. Check the file.")

# ---- main ----------------------------------------------------------------------------
def run_update(tracker, exports, out_dir, as_of=None, tracker_sheet="OMRON Return report",
               export_sheet=None, age_days=7, lookback_days=90, normalize_existing=False, dry_run=False):
    """Merge daily export(s) into the tracker. Returns a dict of results (see bottom of function).
    Raises ValueError with a readable message for known input problems."""
    import argparse as _ap
    if isinstance(exports, str): exports = [exports]
    if as_of is None: as_of = dt.date.today()
    if isinstance(as_of, (dt.date, dt.datetime)) and not isinstance(as_of, dt.datetime):
        as_of = dt.datetime(as_of.year, as_of.month, as_of.day)
    elif isinstance(as_of, str):
        as_of = dt.datetime.fromisoformat(as_of)
    a = _ap.Namespace(tracker=tracker, export=list(exports), export_sheet=export_sheet, tracker_sheet=tracker_sheet,
                      out_dir=out_dir, age_days=age_days, lookback_days=lookback_days,
                      normalize_existing=normalize_existing, dry_run=dry_run)
    os.makedirs(a.out_dir, exist_ok=True)

    wb = openpyxl.load_workbook(a.tracker)
    tab = next((n for n in wb.sheetnames if n.lower().startswith(a.tracker_sheet.lower())), None)
    if not tab: raise ValueError(f"tracker tab starting '{a.tracker_sheet}' not found: {wb.sheetnames}")
    ws = wb[tab]
    pre_formatted_max = ws.max_row

    # header row + columns by name
    hdr = next((r for r in range(1, 20) if nk(ws.cell(r, 4).value) == "ordernumber"), None)
    if hdr is None: raise ValueError("header row (col D 'Order Number') not found in tracker tab.")
    col = {nk(ws.cell(hdr, c).value): c for c in range(1, 30) if ws.cell(hdr, c).value}
    need = dict(mp="marketplaceplatform", req="returnrequestdate", order="ordernumber", invdate="invoicedate",
                invno="invoicenumber", trk="returnlogistictrackingnumber", status="trackingstatus", sku="sku",
                model="productmodeljdemodel", qty="qty", reason="grassreturnreason", mgl="returnconfirmationbymgl",
                recv="returnreceivingdate", action="actiontobetakenpriority")
    C = {}
    for k, v in need.items():
        if v not in col: raise ValueError(f"tracker header '{v}' missing; found {list(col)}")
        C[k] = col[v]
    GRAAS_FILL = ["mp", "req", "invdate", "invno", "trk", "sku", "reason"]   # fill only when blank

    # SKU -> JDE map (Sheet15)
    sku_map = {}
    s15 = next((wb[n] for n in wb.sheetnames if wb[n]["A1"].value and "dont delete" in str(wb[n]["A1"].value).lower()), None)
    if s15:
        for r in range(3, s15.max_row + 1):
            k = norm_sku(s15.cell(r, 1).value)
            if k: sku_map[k] = s15.cell(r, 2).value
    s15name = s15.title if s15 else "Sheet15"

    # index existing rows
    last = hdr
    by_key, by_order = {}, {}
    for r in range(hdr + 1, ws.max_row + 1):
        o = norm_order(ws.cell(r, C["order"]).value)
        if not o or str(ws.cell(r, 1).value).strip().upper() == "SAMPLE": continue
        last = r
        by_key.setdefault((o, norm_sku(ws.cell(r, C["sku"]).value)), []).append(r)
        by_order.setdefault(o, []).append(r)

    if a.normalize_existing:
        for r in range(hdr + 1, last + 1):
            m = canon_mp(ws.cell(r, C["mp"]).value)
            if m and m != "SHOPIFY": ws.cell(r, C["mp"]).value = m

    new_rows, changes, review, skipped = [], [], [], []
    stats = dict(export_rows=0, matched=0, new=0, status_changed=0, filled=0, dup_in_export=0)
    seen = set()
    qty_defaulted = []

    for path in a.export:
        sname, df, m = read_export(path, a.export_sheet)
        miss = [k for k in ("order",) if k not in m]
        if miss: raise ValueError(f"export {path} lacks columns {miss}; mapped {m}")
        get = lambda row, k: row[m[k]] if k in m else None
        for _, row in df.iterrows():
            order = norm_order(get(row, "order"))
            if not order: continue
            stats["export_rows"] += 1
            sku, trk = norm_sku(get(row, "sku")), norm_trk(get(row, "trk"))
            sig = (order, sku, trk)
            if sig in seen: stats["dup_in_export"] += 1; continue
            seen.add(sig)
            mp = canon_mp(get(row, "mp"))
            if mp == "SHOPIFY":
                skipped.append((order, "Shopify return - belongs on the 'Shopify-Return report' tab; not processed")); continue
            status = clean_text(get(row, "status"))

            # ---- match --------------------------------------------------------------
            target, why, tk_noted = None, "", False
            rows = by_key.get((order, sku), [])
            if not rows and not sku: rows = by_order.get(order, [])
            if rows:
                hit = [r for r in rows if trk and norm_trk(ws.cell(r, C["trk"]).value) == trk]
                blank_t = [r for r in rows if not norm_trk(ws.cell(r, C["trk"]).value)]
                if hit: target = hit[0]
                elif blank_t: target = blank_t[0]
                elif not trk: target = rows[-1]
                else:
                    rq = to_dt(get(row, "ret_date"))
                    same = [r for r in rows if rq and to_dt(ws.cell(r, C["req"]).value)
                            and abs((to_dt(ws.cell(r, C["req"]).value) - rq).total_seconds()) < 120]
                    if same:
                        target = same[0]; tk_noted = True
                        review.append((order, f"Row {target}: tracking no. differs (tracker {ws.cell(target, C['trk']).value} vs export {trk}) but order, SKU and request time match - treated as the same return, tracker tracking no. kept"))
                if not target and not why: why = "Same order + SKU already tracked under a different return tracking no. - added as a NEW row, please confirm it is a 2nd return and not a re-issued tracking no."
            else:
                cand = [r for r in by_order.get(order, []) if trk and norm_trk(ws.cell(r, C["trk"]).value) == trk]
                if cand:
                    target = cand[0]; review.append((order, f"Matched row {target} on order + tracking no. but SKU differs (export {sku or 'blank'} vs tracker {ws.cell(target, C['sku']).value})"))

            if target:
                stats["matched"] += 1
                old = clean_text(ws.cell(target, C["status"]).value)
                if status and (old is None or status.lower() != old.lower()):
                    ws.cell(target, C["status"]).value = status
                    changes.append((target, order, sku, "TRACKING STATUS", old, status)); stats["status_changed"] += 1
                newvals = dict(mp=mp, req=to_dt(get(row, "ret_date")), invdate=to_dt(get(row, "ord_date")),
                               invno=clean_text(get(row, "invoice")), trk=clean_text(get(row, "trk")) if trk else None,
                               sku=None, reason=clean_text(get(row, "reason")))
                for k in GRAAS_FILL:
                    v = newvals.get(k)
                    cell = ws.cell(target, C[k])
                    if v is not None and blank(cell.value) and not (k == "trk" and not norm_trk(v)):
                        cell.value = v
                        if k in ("req", "invdate"): cell.number_format = DATE_FMT
                        changes.append((target, order, sku, f"filled blank {ws.cell(hdr, C[k]).value}", None, v)); stats["filled"] += 1
                    elif k == "trk" and v and not tk_noted and not blank(cell.value) and norm_trk(cell.value) != trk:
                        review.append((order, f"Row {target}: tracker tracking no. {cell.value} differs from export {v}; tracker value kept"))
                continue

            # ---- new row ------------------------------------------------------------
            if why: review.append((order, why))
            req, od = to_dt(get(row, "ret_date")), to_dt(get(row, "ord_date"))
            if not req: review.append((order, f"Return request date missing/unreadable ({get(row,'ret_date')!r}) - left blank"))
            if not sku: review.append((order, "SKU missing in export - model lookup will not work"))
            elif sku not in sku_map: review.append((order, f"SKU {sku} not found in {s15name} - add it so the JDE model fills in"))
            if mp not in ("Shopee-Omron SG", "Lazada-Omron SG", "Amazon-SG"):
                review.append((order, f"Unrecognised marketplace {get(row,'mp')!r} written as-is"))
            qty = get(row, "qty")
            try: qty = int(float(qty)) if not blank(qty) else None
            except (ValueError, TypeError): qty = None
            if qty is None:
                qty = 1; qty_defaulted.append(order)
            r = last + 1; last = r
            order_val = (int(order) if (mp or "").startswith("Lazada") and order.isdigit()
                         else clean_text(get(row, "order")) if not isinstance(get(row, "order"), float) else int(get(row, "order")))
            sku_val = int(sku) if sku.isdigit() and len(sku) >= 12 else (clean_text(get(row, "sku")) if sku else None)
            if r > pre_formatted_max:
                for c in range(1, ws.max_column + 1):
                    ws.cell(r, c)._style = copy(ws.cell(r - 1, c)._style)
            vals = {"mp": mp, "req": req, "order": order_val, "invdate": od, "invno": clean_text(get(row, "invoice")),
                    "trk": clean_text(get(row, "trk")) if trk else None, "status": status, "sku": sku_val, "qty": qty,
                    "reason": clean_text(get(row, "reason"))}
            for k, v in vals.items(): ws.cell(r, C[k]).value = v
            ws.cell(r, C["req"]).number_format = ws.cell(r, C["invdate"]).number_format = DATE_FMT
            ws.cell(r, C["model"]).value = f'=IFERROR(VLOOKUP({L(C["sku"])}{r},{s15name}!A:B,2,0),"SKU not in {s15name}")'
            by_key.setdefault((order, sku), []).append(r); by_order.setdefault(order, []).append(r)
            new_rows.append((r, vals["mp"], req, order, sku, trk, status, vals["reason"], sku_map.get(sku)))
            stats["new"] += 1

    if qty_defaulted:
        review.append((f"{len(qty_defaulted)} new rows", "Qty is not in the export - defaulted to 1. Check multi-unit parcels: " + ", ".join(qty_defaulted[:20]) + (" ..." if len(qty_defaulted) > 20 else "")))

    # extend dropdowns + filter to cover appended rows
    if new_rows:
        r1, r2 = new_rows[0][0], new_rows[-1][0]
        for dv in ws.data_validations.dataValidation:
            f = str(dv.formula1 or "")
            if "Put back to shelf" in f: dv.sqref = MultiCellRange(f"{dv.sqref} R{r1}:R{r2}")
            elif "Refund received" in f and r2 > 1759: dv.sqref = MultiCellRange(f"{dv.sqref} M{max(r1,1760)}:M{r2}")
        if ws.auto_filter.ref:
            m_ = re.match(r"(\$?[A-Z]+\$?\d+):(\$?[A-Z]+\$?)(\d+)", ws.auto_filter.ref)
            if m_ and int(m_.group(3)) < r2: ws.auto_filter.ref = f"{m_.group(1)}:{m_.group(2)}{r2}"
    wb.calculation.fullCalcOnLoad = True

    # ---- summary data ---------------------------------------------------------------
    pending, noaction, total_open = [], [], 0
    for r in range(hdr + 1, last + 1):
        o = ws.cell(r, C["order"]).value
        if blank(o): continue
        st = clean_text(ws.cell(r, C["status"]).value) or ""
        req = to_dt(ws.cell(r, C["req"]).value)
        mgl = (clean_text(ws.cell(r, C["mgl"]).value) or "")
        recv = to_dt(ws.cell(r, C["recv"]).value)
        sku = norm_sku(ws.cell(r, C["sku"]).value)
        rec = (r, ws.cell(r, C["mp"]).value, req, o, sku, sku_map.get(sku), ws.cell(r, C["trk"]).value, st)
        if not mgl and not CANCEL_RE.search(st) and req and (as_of - req).days <= a.lookback_days:
            total_open += 1
            age = (as_of - req).days
            if age >= a.age_days: pending.append(rec + (age,))
        if mgl.lower() in RECEIVED_OK and blank(ws.cell(r, C["action"]).value) and recv and (as_of - recv).days <= a.lookback_days:
            noaction.append(rec + ((as_of - recv).days,))
    pending.sort(key=lambda x: -x[-1])

    stem = os.path.splitext(os.path.basename(a.tracker))[0]
    tag = as_of.strftime("%Y%m%d")
    out_tracker = os.path.join(a.out_dir, f"{stem}_updated_{tag}.xlsx")
    out_sum = os.path.join(a.out_dir, f"EWG_return_daily_summary_{tag}.xlsx")
    if not a.dry_run: wb.save(out_tracker)

    # ---- summary workbook -------------------------------------------------------------
    sw = openpyxl.Workbook(); hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="1F4E78")
    def sheet(title, header, rows, first=False):
        s = sw.active if first else sw.create_sheet()
        s.title = title; s.append(header)
        for c in s[1]: c.font, c.fill = hf, hfill
        for row in rows: s.append(list(row))
        for i, h in enumerate(header, 1):
            s.column_dimensions[L(i)].width = min(60, max(12, len(str(h)) + 2, *(len(str(x[i-1])) + 2 for x in rows[:200] if len(x) >= i and x[i-1] is not None)))
        s.freeze_panes = "A2"; return s
    by_mp = {}
    for n in new_rows: by_mp[n[1]] = by_mp.get(n[1], 0) + 1
    srows = [("As-of date", as_of.date().isoformat()), ("Export rows read", stats["export_rows"]),
             ("Duplicate rows inside export (ignored)", stats["dup_in_export"]),
             ("Matched to existing tracker rows", stats["matched"]), ("NEW returns appended", stats["new"]),
             ("Tracking status changed", stats["status_changed"]), ("Blank Graas fields filled", stats["filled"]),
             ("Skipped (e.g. Shopify)", len(skipped)), ("Items needing review", len(review)),
             ("", ""), (f"Open returns, last {a.lookback_days}d, MGL not confirmed", total_open),
             (f"...of which open >= {a.age_days} days", len(pending)),
             (f"Received by MGL but Action blank, last {a.lookback_days}d", len(noaction))]
    srows += [("", "")] + [(f"New - {k}", v) for k, v in sorted(by_mp.items())]
    sheet("Summary", ["Item", "Value"], srows, first=True)
    sheet("New returns", ["Tracker row", "Marketplace", "Return request date", "Order number", "SKU", "Tracking no.", "Tracking status", "Reason", "JDE model"], new_rows)
    sheet("Changes", ["Tracker row", "Order", "SKU", "Field", "Old", "New"], changes)
    sheet("Needs review", ["Order", "Issue"], review + skipped)
    hdrs = ["Tracker row", "Marketplace", "Return request date", "Order number", "SKU", "JDE model", "Tracking no.", "Tracking status"]
    sheet(f"Open >= {a.age_days}d (no MGL)", hdrs + ["Days open"], pending)
    sheet("Received - no action", hdrs + ["Days since received"], noaction)
    if not a.dry_run: sw.save(out_sum)

    return dict(
        stats=stats, new_rows=new_rows, changes=changes, review=review, skipped=skipped,
        pending=pending, noaction=noaction, total_open=total_open, by_mp=by_mp,
        out_tracker=None if a.dry_run else out_tracker, out_summary=None if a.dry_run else out_sum,
        as_of=as_of, age_days=a.age_days, lookback_days=a.lookback_days, dry_run=a.dry_run)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tracker", required=True)
    ap.add_argument("--export", required=True, nargs="+")
    ap.add_argument("--export-sheet")
    ap.add_argument("--tracker-sheet", default="OMRON Return report")
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--as-of", default=dt.date.today().isoformat())
    ap.add_argument("--age-days", type=int, default=7)
    ap.add_argument("--lookback-days", type=int, default=90)
    ap.add_argument("--normalize-existing", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()
    try:
        r = run_update(a.tracker, a.export, a.out_dir, a.as_of, a.tracker_sheet, a.export_sheet,
                       a.age_days, a.lookback_days, a.normalize_existing, a.dry_run)
    except ValueError as e:
        sys.exit(f"ERROR: {e}")
    st = r["stats"]
    print(f"{'DRY RUN - nothing saved' if r['dry_run'] else 'Saved'}: {r['out_tracker']}\n       {r['out_summary']}")
    print(f"export rows {st['export_rows']} | matched {st['matched']} | NEW {st['new']} | status changed {st['status_changed']} | blanks filled {st['filled']} | skipped {len(r['skipped'])} | review {len(r['review'])}")
    print(f"open (no MGL) last {r['lookback_days']}d: {r['total_open']}; >= {r['age_days']}d: {len(r['pending'])}; received-no-action: {len(r['noaction'])}")
    for o, msg in (r["review"] + r["skipped"])[:15]: print(f"  ! {o}: {msg}")

if __name__ == "__main__":
    main()
