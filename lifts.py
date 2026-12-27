"""The lift rules. No web calls here."""
import datetime as dt
import io
import re
import warnings
from zoneinfo import ZoneInfo

import openpyxl
import pandas as pd

UK = ZoneInfo("Europe/London")
CODE_ALIASES = {"UK0001": "DM0707"}        # same customer, use the new code
PLACEHOLDER_CODES = {"FM2010", "000013"}   # not real customers
NEIGHBOUR_MINUTES = 3                      # "nearby lift" window, same vehicle
NUMBERS = ["gross", "tare", "net", "lat", "lon"]
HISTORY_COLUMNS = ["record_id", "vehicle", "time_utc", "lift_type", "vws_tag", "tag",
                   *NUMBERS, "code", "category", "status", "exported"]


def reverse_tag(raw):
    """004000001555561E -> 1E56551500004000 (pairs written last to first)."""
    raw = str(raw or "").strip().upper()
    if not re.fullmatch(r"[0-9A-F]{16}", raw):
        return ""
    return "".join(raw[i:i + 2] for i in range(14, -1, -2))


def empty_history():
    return pd.DataFrame(columns=HISTORY_COLUMNS)


def read_history(text_or_file):
    df = pd.read_csv(text_or_file, dtype=str, keep_default_na=False)
    missing = set(HISTORY_COLUMNS) - set(df.columns)
    if missing:
        raise ValueError(f"This is not a history file. Missing columns: {', '.join(sorted(missing))}")
    for c in NUMBERS:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    return df[HISTORY_COLUMNS]


def read_vws(file):
    # index_col=False: VWS ends each row with a spare comma
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", pd.errors.ParserWarning)
        df = pd.read_csv(file, dtype=str, index_col=False, encoding="utf-8-sig", keep_default_na=False)
    need = ["RecordID", "Vehicle", "GPSTime", "LiftType", "RFIDTag", "Gross", "Tare", "Net", "Latitude", "Longitude"]
    missing = [c for c in need if c not in df.columns]
    if missing:
        raise ValueError(f"This is not a VWS export. Missing columns: {', '.join(missing)}")
    # GPSTime, not WeighTime: the weighing clock on some vehicles runs slow
    gps = df["GPSTime"].where(df["GPSTime"].str.strip() != "", df.get("WeighTime", ""))
    times = pd.to_datetime(gps, format="%d/%m/%Y %H:%M:%S")
    out = pd.DataFrame({
        "record_id": df["RecordID"].str.strip(),
        "vehicle": df["Vehicle"].str.strip(),
        "time_utc": [t.to_pydatetime().replace(tzinfo=UK).astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")
                     for t in times],
        "lift_type": df["LiftType"],
        "vws_tag": df["RFIDTag"].str.strip().str.upper(),
    })
    out["tag"] = out["vws_tag"].map(reverse_tag)
    for new, old in zip(NUMBERS, ["Gross", "Tare", "Net", "Latitude", "Longitude"]):
        out[new] = pd.to_numeric(df[old], errors="coerce").fillna(0)
    return out


def match(new, bins):
    """Add Moba customer code and bin type to each lift, with a reason if it can't."""
    lookup = {}
    for b in bins.to_dict("records"):
        if b["tag"]:
            lookup.setdefault(b["tag"], []).append(b)

    def one(lift):
        if not lift["vws_tag"]:
            return "", "", "No transponder"
        if not lift["tag"]:
            return "", "", "Tag unreadable"
        found = lookup.get(lift["tag"])
        if not found:
            return "", "", "Tag not in Moba"
        active = [b for b in found if b["code"]] or found   # ignore spare copies with no site
        if len({(b["code"], b["category"]) for b in active}) > 1:
            return "", "", "Tag on more than one bin"
        b = active[0]
        code = CODE_ALIASES.get(b["code"], b["code"])
        if not code:
            return "", b["category"], "Tag has no site"
        if code in PLACEHOLDER_CODES:
            return "", b["category"], "Placeholder site"
        if not b["category"]:
            return code, "", "Bin has no type"
        if b["changed_utc"] and b["changed_utc"] > lift["time_utc"]:
            return code, b["category"], "Tag changed site after lift"
        return code, b["category"], "Matched"

    result = [one(r) for r in new.to_dict("records")]
    new = new.copy()
    new["code"], new["category"], new["status"] = zip(*result) if result else ([], [], [])
    new["exported"] = ""
    return new[HISTORY_COLUMNS]


def merge(history, new):
    """Each RecordID is kept once. An earlier good match is not overwritten."""
    old = {r["record_id"]: r for r in history.to_dict("records")}
    added = 0
    for r in new.to_dict("records"):
        before = old.get(r["record_id"])
        if before is None:
            added += 1
        elif before["exported"] == "yes" or before["status"] == "Matched":
            r.update({k: before[k] for k in ("code", "category", "status", "exported")})
        old[r["record_id"]] = r
    return pd.DataFrame(list(old.values()), columns=HISTORY_COLUMNS), added


def split_upload(history, ids, include_moved=False, include_exported=False):
    """Lifts from this file split into (go in the upload, left out with a reason)."""
    df = history[history["record_id"].isin(set(ids))].copy()
    ok = ["Matched"] + (["Tag changed site after lift"] if include_moved else [])

    def reason(r):
        if r["net"] <= 0:
            return "0 kg"
        if r["status"] not in ok:
            return r["status"]
        if r["exported"] == "yes" and not include_exported:
            return "Already in an earlier upload file"
        return ""

    df["reason"] = [reason(r) for r in df.to_dict("records")]
    df = df.sort_values("time_utc")
    return df[df["reason"] == ""], df[df["reason"] != ""]


def build_upload(rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["ExternalId__c", "TransponderCode__c", "CollectedAt__c", "VehicleRegistration__c",
               "LocationCode__c", "WasteCategoryCode__c", "Kilogram__c", "CoordinateX__c", "CoordinateY__c"])
    for r in rows.to_dict("records"):
        kg = float(r["net"])
        ws.append([r["record_id"], r["tag"], r["time_utc"] + ".000+0000", r["vehicle"], r["code"],
                   r["category"], int(kg) if kg.is_integer() else kg, float(r["lat"]), float(r["lon"])])
        for cell in ws[ws.max_row][:6]:
            cell.number_format = "@"
    for letter, width in zip("ABCDEFGHI", [14, 22, 30, 24, 18, 24, 12, 16, 16]):
        ws.column_dimensions[letter].width = width
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def month_of(history):
    times = pd.to_datetime(history["time_utc"]).dt.tz_localize("UTC").dt.tz_convert(UK)
    return times.dt.strftime("%Y-%m")


def monthly_stats(history):
    df = history.assign(month=month_of(history), zero=history["net"] <= 0,
                        notag=history["vws_tag"] == "")
    df["both"] = df["zero"] & df["notag"]
    df["either"] = df["zero"] | df["notag"]
    g = df.groupby("month")
    out = pd.DataFrame({"Lifts": g.size(), "0 kg": g["zero"].sum(), "No transponder": g["notag"].sum(),
                        "Both missing": g["both"].sum(), "Either problem": g["either"].sum()})
    for name in ["0 kg", "No transponder", "Both missing", "Either problem"]:
        out[name + " %"] = (100 * out[name] / out["Lifts"]).round(1)
    cols = ["Lifts", "0 kg", "0 kg %", "No transponder", "No transponder %",
            "Both missing", "Both missing %", "Either problem", "Either problem %"]
    return out[cols].reset_index().rename(columns={"month": "Month"})


def scale_check(history):
    """0 kg by vehicle and lifter. 'Read nothing' = gross and tare both 0."""
    df = history.assign(month=month_of(history), zero=history["net"] <= 0,
                        nothing=(history["gross"] <= 0) & (history["tare"] <= 0))
    g = df.groupby(["month", "vehicle", "lift_type"])
    out = pd.DataFrame({"Lifts": g.size(), "0 kg": g["zero"].sum(), "Scale read nothing": g["nothing"].sum()})
    out["0 kg %"] = (100 * out["0 kg"] / out["Lifts"]).round(1)
    return out.reset_index().rename(columns={"month": "Month", "vehicle": "Vehicle", "lift_type": "Lifter"})


def read_rates(path):
    r = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    rates = {}
    for row in r.to_dict("records"):
        if not row["allowance_kg"].strip():
            continue
        price = float(row["price_per_extra_kg"].replace("£", "") or 0)
        fee = float(row["fee_per_overweight_lift"].replace("£", "") or 0)
        if price or fee:
            rates[(row["location_code"].strip(), row["category"].strip())] = (float(row["allowance_kg"]), price, fee)
    return rates


def rate_for(rates, code, category):
    return rates.get((code, category)) or rates.get(("", category))


def charge(kg, rate):
    allowance, price, fee = rate
    return (kg - allowance) * price + fee if kg > allowance else 0.0


def analyse(history, rates):
    """Returns (billable lifts with charges, lifts that lose revenue with estimates)."""
    df = history.copy()
    df["month"] = month_of(df)
    df["time"] = pd.to_datetime(df["time_utc"])
    known = (df["status"] == "Matched") | (df["exported"] == "yes")

    billable = df[known & (df["net"] > 0)].copy()
    found = [rate_for(rates, c, k) for c, k in zip(billable["code"], billable["category"])]
    billable["has_rate"] = pd.Series([r is not None for r in found], index=billable.index, dtype=bool)
    billable["excess_kg"] = [max(0.0, kg - r[0]) if r else 0.0 for kg, r in zip(billable["net"], found)]
    billable["charge"] = [charge(kg, r) if r else float("nan") for kg, r in zip(billable["net"], found)]
    priced = billable[billable["has_rate"]]

    def groups(frame, column):
        out = {}
        for keys in (["tag"], ["code", "category"], ["category"]):
            g = frame.groupby(keys)[column].agg(["mean", "median", "size"])
            out[keys[0]] = {(k if isinstance(k, tuple) else (k,)): v for k, v in g.to_dict("index").items()}
        return out

    weights, charges = groups(billable, "net"), groups(priced, "charge")

    def history_of(r, table, stat):
        for level, key, least, label in (("tag", (r["tag"],), 3, "this bin's past lifts"),
                                         ("code", (r["code"], r["category"]), 3, "same site and bin type"),
                                         ("category", (r["category"],), 1, "same bin type")):
            hit = table[level].get(key)
            if all(key) and hit and hit["size"] >= least:
                return hit[stat], label
        return None, ""

    fleet_charge = priced["charge"].mean() if len(priced) else None
    sited = {v: g for v, g in df[known].groupby("vehicle")}

    def nearby(r):
        g = sited.get(r["vehicle"])
        if g is None:
            return "", ""
        gap = (g["time"] - r["time"]).abs()
        close = g[gap <= pd.Timedelta(minutes=NEIGHBOUR_MINUTES)]
        if close["code"].nunique() != 1:
            return "", ""
        return close["code"].iloc[0], close.loc[gap[close.index].idxmin(), "category"]

    rows = []
    for r in df[(df["net"] <= 0) | (df["vws_tag"] == "")].to_dict("records"):
        zero, notag = r["net"] <= 0, r["vws_tag"] == ""
        likely_code, likely_cat = nearby(r) if notag else ("", "")
        est_kg, est, basis = None, None, ""
        if zero and not notag:
            kind = "0 kg"
            est_kg, basis = history_of(r, weights, "median")
            est, charge_basis = history_of(r, charges, "mean")
            basis = charge_basis or basis
            if est is None and fleet_charge is not None:
                est, basis = fleet_charge, "average of all lifts"
        elif notag and not zero:
            kind = "No transponder"
            rate = rate_for(rates, likely_code, likely_cat) if likely_code else None
            if rate:
                est, basis = charge(r["net"], rate), "weight and likely site"
            elif fleet_charge is not None:
                est, basis = fleet_charge, "average of all lifts"
        else:
            kind = "Both missing"
            at_site = priced[priced["code"] == likely_code]
            if likely_code and len(at_site):
                est, basis = at_site["charge"].mean(), "likely site average"
        rows.append({"month": r["month"], "type": kind, "record_id": r["record_id"], "vehicle": r["vehicle"],
                     "time_utc": r["time_utc"], "site": r["code"] or likely_code,
                     "site_is_a_guess": bool(notag and likely_code),
                     "kg_recorded": r["net"], "kg_estimated": est_kg if zero else None,
                     "lost_estimate": est, "basis": basis})
    columns = ["month", "type", "record_id", "vehicle", "time_utc", "site", "site_is_a_guess",
               "kg_recorded", "kg_estimated", "lost_estimate", "basis"]
    lost = pd.DataFrame(rows, columns=columns)
    for c in ["kg_recorded", "kg_estimated", "lost_estimate"]:
        lost[c] = pd.to_numeric(lost[c], errors="coerce")
    return billable, lost
