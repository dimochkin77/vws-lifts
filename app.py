import hmac
import io
from pathlib import Path

import pandas as pd
import streamlit as st

import connections
import lifts

HERE = Path(__file__).parent

st.set_page_config(page_title="VWS lifts", layout="wide")
st.title("VWS lifts")


def secret(section):
    try:
        return dict(st.secrets[section])
    except Exception:
        return {}


# Nothing is shown without the password, even if the app link gets out.
password = str(secret("app").get("password", ""))
if not password:
    st.error('Set a password first. In the app\'s Secrets add: [app] and password = "your own password"')
    st.stop()
if not st.session_state.get("unlocked"):
    entered = st.text_input("App password", type="password")
    if not hmac.compare_digest(entered.encode(), password.encode()):
        if entered:
            st.error("Wrong password")
        st.stop()
    st.session_state.unlocked = True
    st.rerun()

github = secret("github")
auto_save = bool(github.get("token") and github.get("repo"))

files = st.file_uploader("VWS transaction export (CSV, as downloaded)", type="csv", accept_multiple_files=True)
old_file = None
if auto_save:
    st.caption("History is saved automatically to your private repository.")
else:
    old_file = st.file_uploader("History file from last time (leave empty the first time)", type="csv")
include_moved = st.checkbox("Also include lifts whose tag changed site after the lift")
include_old = st.checkbox("Also include lifts already put in an earlier upload file")


def load_history():
    """Returns (history, version). The version is only used for GitHub saving."""
    if auto_save:
        text, version = connections.github_load(github["token"], github["repo"])
        return (lifts.read_history(io.StringIO(text)) if text else lifts.empty_history()), version
    if old_file:
        old_file.seek(0)
        return lifts.read_history(old_file), None
    return lifts.empty_history(), None


def save_history(history, version):
    if auto_save:
        connections.github_save(github["token"], github["repo"], history.to_csv(index=False), version)


def mark_exported(ids):
    """Runs when the upload file is downloaded, so those lifts are not put in a second file."""
    shown = st.session_state.result["history"]
    shown.loc[shown["record_id"].isin(ids), "exported"] = "yes"
    if auto_save:
        try:
            saved, version = load_history()
            saved.loc[saved["record_id"].isin(ids), "exported"] = "yes"
            save_history(saved, version)
        except Exception as error:
            st.session_state.save_error = str(error)


if st.button("Process", type="primary", disabled=not files):
    st.session_state.pop("result", None)
    try:
        with st.spinner("Reading files and Moba..."):
            frames = []
            for f in files:
                f.seek(0)
                frames.append(lifts.read_vws(f))
            new = pd.concat(frames).drop_duplicates("record_id", keep="last")
            history, version = load_history()
            moba = secret("moba")
            if not moba:
                raise RuntimeError("Add your [moba] details in the app's Secrets.")
            bins = connections.moba_bins(moba["MOBA_API_URL"], moba["MOBA_API_LOGIN"], moba["MOBA_API_PASSWORD"])
            history, added = lifts.merge(history, lifts.match(new, bins))
            upload, left_out = lifts.split_upload(history, new["record_id"], include_moved, include_old)
            save_history(history, version)
            st.session_state.result = {"history": history, "upload": upload, "left_out": left_out,
                                       "read": len(new), "added": added}
    except Exception as error:
        st.error(str(error))

result = st.session_state.get("result")
try:
    history = result["history"] if result else load_history()[0]
except Exception as error:
    st.error(str(error))
    history = lifts.empty_history()

tab_file, tab_stats, tab_over, tab_lost, tab_sf = st.tabs(
    ["Upload file", "Monthly statistics", "Overweight charges", "Lost revenue", "Salesforce fields"])

with tab_file:
    if not result:
        st.info("Add a VWS export and click Process.")
    else:
        upload, left_out = result["upload"], result["left_out"]
        a, b, c, d = st.columns(4)
        a.metric("Lifts in file", result["read"])
        b.metric("Not seen before", result["added"])
        c.metric("In upload file", len(upload))
        d.metric("Left out", len(left_out))
        if len(upload):
            first, last = [pd.to_datetime(upload["time_utc"]).agg(f) for f in ("min", "max")]
            name = f"MOBA_Bin_Lift_Upload_{first:%d.%m}-{last:%d.%m.%Y}.xlsx"
            st.download_button("Download MOBA upload file", lifts.build_upload(upload), name, type="primary",
                               on_click=mark_exported, args=(list(upload["record_id"]),))
        if "save_error" in st.session_state:
            st.error(st.session_state.pop("save_error"))
        if not auto_save:
            st.warning("Then download the history file and add it next time. Without it lifts are not remembered.")
            st.download_button("Download history file", history.to_csv(index=False), "history.csv")
        if len(left_out):
            st.subheader("Left out, and why")
            st.dataframe(left_out["reason"].value_counts().rename_axis("Reason").reset_index(name="Lifts"),
                         hide_index=True)
            view = ["reason", "record_id", "vehicle", "time_utc", "lift_type", "tag", "code", "category", "net"]
            st.dataframe(left_out[view], hide_index=True)
            st.download_button("Download left-out lifts", left_out[view].to_csv(index=False), "left_out.csv")

with tab_stats:
    if history.empty:
        st.info("No lifts yet.")
    else:
        if not auto_save and not old_file:
            st.caption("No history file added, so this covers the files processed now.")
        st.subheader("Each lift counted once")
        st.dataframe(lifts.monthly_stats(history), hide_index=True)
        st.subheader("0 kg by vehicle and lifter")
        st.dataframe(lifts.scale_check(history), hide_index=True)

try:
    rates = lifts.read_rates(HERE / "rates.csv")
except Exception as error:
    st.error(f"Could not read rates.csv: {error}")
    rates = {}
billable, lost = lifts.analyse(history, rates) if not history.empty else (None, None)

with tab_over:
    if not rates:
        st.info("No prices yet. Fill in rates.csv in GitHub to see money figures.")
    elif billable is not None:
        g = billable.assign(over=billable["excess_kg"] > 0).groupby("month")
        table = pd.DataFrame({"Weighed lifts": g.size(), "Lifts with a price": g["has_rate"].sum(),
                              "Overweight lifts": g["over"].sum(), "Extra kg": g["excess_kg"].sum(),
                              "Overweight charges £": g["charge"].sum().round(2)})
        cost = st.number_input("What a tonne costs you to tip, £ (optional, to see profit)", min_value=0.0, step=5.0)
        if cost:
            table["Profit £"] = (table["Overweight charges £"] - table["Extra kg"] * cost / 1000).round(2)
        st.caption("Lifts without a price are not included.")
        st.dataframe(table.reset_index(), hide_index=True)

with tab_lost:
    if lost is None or lost.empty:
        st.info("Nothing to show yet.")
    else:
        g = lost.groupby(["month", "type"])
        table = pd.DataFrame({"Lifts": g.size(), "kg weighed, no transponder": g["kg_recorded"].sum(),
                              "kg probably missed on 0 kg lifts": g["kg_estimated"].sum(min_count=1).round(0)})
        if rates:
            table["Lifts priced"] = g["lost_estimate"].count()
            table["Lost charges £ (estimate)"] = g["lost_estimate"].sum(min_count=1).round(2)
        else:
            st.info("Fill in prices in rates.csv to see this in £.")
        st.dataframe(table.reset_index().rename(columns={"month": "Month", "type": "Problem"}), hide_index=True)
        guess = lost[lost["site_is_a_guess"]]
        if len(guess):
            st.subheader("Sites that probably have untagged bins")
            st.caption("Guessed from lifts by the same vehicle within 3 minutes. Check before acting.")
            st.dataframe(guess.groupby(["month", "site"]).size().rename("Untagged lifts").reset_index()
                         .sort_values("Untagged lifts", ascending=False), hide_index=True)
        st.download_button("Download the detail", lost.to_csv(index=False), "lost_revenue.csv")

with tab_sf:
    st.write("Finds the Salesforce fields that hold weight charges. It reads field names only. "
             "Use your own Salesforce login for this, not a colleague's.")
    with st.form("salesforce"):
        st.caption("Used once and not saved.")
        user = st.text_input("Salesforce username")
        word = st.text_input("Salesforce password", type="password")
        token = st.text_input("Security token", type="password")
        go = st.form_submit_button("Find weight fields")
    if go:
        try:
            st.dataframe(connections.salesforce_weight_fields(user, word, token), hide_index=True)
        except Exception as error:
            st.error(str(error))
