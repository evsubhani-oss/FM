"""Penalty Entry Helper — streamlit run app.py"""
from __future__ import annotations

import calendar
import io
import shutil
import uuid
import zipfile
from datetime import date, datetime

import openpyxl
import pandas as pd
import streamlit as st
from PIL import Image

import core

try:
    from streamlit_paste_button import paste_image_button
except ImportError:  # paste is optional; upload still works
    paste_image_button = None

st.set_page_config(page_title="Penalty Entry Helper", page_icon="🚌", layout="wide")
NEW_PROBLEM = "✏️ New problem statement…"
ss = st.session_state


# ------------------------------------------------------------------ helpers
def month_options() -> list[str]:
    today = date.today()
    out = []
    y, m = today.year, today.month
    for _ in range(18):
        out.append(f"{y:04d}-{m:02d}")
        m -= 1
        if m == 0:
            y, m = y - 1, 12
    for d in sorted(core.DATA_ROOT.glob("????-??")) if core.DATA_ROOT.exists() else []:
        if d.name not in out:
            out.append(d.name)
    return sorted(out, reverse=True)


def month_label(m: str) -> str:
    y, mm = map(int, m.split("-"))
    return date(y, mm, 1).strftime("%B %Y")


def month_bounds(m: str) -> tuple[date, date]:
    y, mm = map(int, m.split("-"))
    return date(y, mm, 1), date(y, mm, calendar.monthrange(y, mm)[1])


def numbered(entries: list[dict], category: str) -> list[dict]:
    """Entries of one category in sheet order, with Sr # and picture numbers worked out."""
    rows = sorted([e for e in entries if e["category"] == category], key=core.sort_key)
    pic = 0
    out = []
    for i, e in enumerate(rows, start=1):
        nums = list(range(pic + 1, pic + 1 + len(e.get("images", []))))
        pic += len(nums)
        out.append({**e, "_sr": i, "_pics": nums})
    return out


def pkr(e: dict, rate: float) -> float:
    try:
        return float(e.get("incidents") or 0) * float(e.get("fine_km") or 0) * rate
    except (TypeError, ValueError):
        return 0.0


def stage_image(bucket: str, pil: Image.Image, all_hashes: dict[str, str]) -> None:
    h = core.image_hash(pil)
    staged = ss.setdefault(bucket, [])
    if any(x["hash"] == h for x in staged):
        st.toast("That screenshot is already attached.", icon="⚠️")
        return
    staged.append({"pil": pil.copy(), "hash": h, "dup_of": all_hashes.get(h)})


def image_inputs(bucket: str, key: str, all_hashes: dict[str, str]) -> None:
    """Paste button + file uploader feeding a staging list in session state."""
    c1, c2 = st.columns([1, 2])
    with c1:
        if paste_image_button:
            res = paste_image_button("📋 Paste screenshot", key=f"paste_{key}_{ss.get(f'pc_{key}', 0)}")
            if res.image_data is not None:
                h = core.image_hash(res.image_data)
                if ss.get(f"lastpaste_{key}") != h:
                    ss[f"lastpaste_{key}"] = h
                    stage_image(bucket, res.image_data, all_hashes)
                    # new key so the button is ready for the next paste
                    ss[f"pc_{key}"] = ss.get(f"pc_{key}", 0) + 1
                    st.rerun()
        else:
            st.caption("Install streamlit-paste-button to paste from clipboard.")
    with c2:
        up_key = f"up_{key}_{ss.get(f'uc_{key}', 0)}"
        files = st.file_uploader("…or drop / browse image files", type=["png", "jpg", "jpeg", "webp"],
                                 accept_multiple_files=True, key=up_key, label_visibility="collapsed")
        if files:
            for f in files:
                stage_image(bucket, Image.open(f), all_hashes)
            ss[f"uc_{key}"] = ss.get(f"uc_{key}", 0) + 1
            st.rerun()

    staged = ss.get(bucket, [])
    if staged:
        cols = st.columns(min(len(staged), 4))
        for i, x in enumerate(staged):
            with cols[i % 4]:
                st.image(x["pil"], width="stretch")
                if x["dup_of"]:
                    st.warning(f"Already used in: {x['dup_of']}")
                if st.button("✕ Remove", key=f"rm_{key}_{i}_{x['hash'][:6]}"):
                    staged.pop(i)
                    st.rerun()


def hash_owner_map(entries: list[dict], skip_id: str | None = None) -> dict[str, str]:
    out = {}
    for e in entries:
        if e["id"] == skip_id:
            continue
        for im in e.get("images", []):
            out[im["hash"]] = f"{e['category']} · {e.get('date')} · {e.get('problem', '')[:40]}"
    return out


def save_staged(store: core.Store, staged: list[dict]) -> list[dict]:
    out = []
    for x in staged:
        name, h = store.add_image(x["pil"])
        out.append({"file": name, "hash": h})
    return out


# ------------------------------------------------------------------ sidebar
with st.sidebar:
    st.header("🚌 Penalty Entry Helper")
    months = month_options()
    default_month = ss.get("month") or months[1 if date.today().day < 10 else 0]
    month = st.selectbox("Report month", months, index=months.index(default_month) if default_month in months else 0,
                         format_func=month_label)
    ss["month"] = month
    store = core.Store(month)
    settings = store.settings()

    # template: carry forward from the latest earlier month if this month has none
    if not store.template_path.exists():
        earlier = sorted([d for d in core.DATA_ROOT.glob("????-??") if d.name < month and (d / "template.xlsx").exists()])
        if earlier:
            shutil.copy(earlier[-1] / "template.xlsx", store.template_path)
            st.info(f"Using the {month_label(earlier[-1].name)} workbook as the layout for this month.")

    with st.expander("Workbook layout (template)", expanded=not store.template_path.exists()):
        st.caption("Any month's report works — the app only takes the layout, headings and Summary from it. "
                   "Rows and pictures are rebuilt from your entries.")
        tpl = st.file_uploader("Upload template .xlsx", type=["xlsx"], key="tpl")
        if tpl is not None and ss.get("tpl_done") != tpl.file_id:
            store.template_path.write_bytes(tpl.getvalue())
            ss["tpl_done"] = tpl.file_id
            st.success("Template saved.")
        if store.template_path.exists():
            st.caption("✅ Template is set.")

    with st.expander("Import entries from a workbook"):
        st.caption("Pulls the rows and their screenshots out of a filled report, e.g. to continue a half-done month.")
        imp = st.file_uploader("Workbook to import", type=["xlsx"], key="imp")
        replace = st.checkbox("Replace current entries (otherwise add to them)", value=False)
        if imp is not None and st.button("Import"):
            new, warns = core.import_workbook(store, imp.getvalue())
            cur = [] if replace else store.load()
            store.save(cur + new, f"import {len(new)} entries")
            if not store.template_path.exists():
                store.template_path.write_bytes(imp.getvalue())
            st.success(f"Imported {len(new)} entries.")
            for w in warns:
                st.warning(w)

    with st.expander("Import OBU anomalies (Missed Trips file)"):
        st.caption("Reads the Daily Summary sheet and adds one penalty per day, with the same "
                   "Date / Total Anomalies picture the macro makes. Importing again updates those days "
                   "instead of adding them twice.")
        obu = st.file_uploader("Missed Trips workbook, or any sheet with Date in column A and Total Anomalies in column B",
                               type=["xlsx", "csv"], key="obu")
        if obu is not None:
            try:
                import warnings
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    obu_rows, hdr_a, hdr_b = core.read_obu_summary(obu.getvalue(), obu.name)
            except ValueError as err:
                st.error(str(err))
                obu_rows = []
            in_month = [(d, t) for d, t in obu_rows if d.strftime("%Y-%m") == month]
            if obu_rows and not in_month:
                st.warning(f"None of the dates in this file are in {month_label(month)}. "
                           "Pick the right month at the top of the sidebar.")
            if in_month:
                st.dataframe(pd.DataFrame([{"Date": d.strftime("%d %b"), hdr_b: t} for d, t in in_month]),
                             hide_index=True, height=200)
                cats_now = list(core.category_pairs(openpyxl.load_workbook(store.template_path)).keys()) \
                    if store.template_path.exists() else []
                if not cats_now:
                    st.info("Set the workbook layout first.")
                else:
                    drv = next((c for c in cats_now if "driver" in c.lower()), cats_now[0])
                    o_cat = st.selectbox("Add to sheet", cats_now, index=cats_now.index(drv), key="obu_cat")
                    o_prob = st.text_input("Problem statement", value=core.OBU_PROBLEM, key="obu_prob")
                    cat_now = core.build_catalogue(store.template_path, store.load())
                    known_fine = cat_now.get(o_cat, {}).get(core._clean(o_prob))
                    o_fine = st.number_input("Fine (KM) per anomaly", min_value=0.0, step=1.0,
                                             value=float(known_fine) if known_fine not in (None, "") else None,
                                             placeholder="enter KM", key="obu_fine")
                    if st.button("Add / update OBU days", disabled=o_fine is None or not o_prob.strip()):
                        cur = store.load()
                        fine_v = int(o_fine) if float(o_fine).is_integer() else o_fine
                        res = core.merge_obu(store, cur, in_month, month, o_cat, o_prob, fine_v, hdr_a, hdr_b)
                        store.save(cur, f"OBU import {res['added']} new {res['updated']} updated")
                        st.success(f"Added {res['added']}, updated {res['updated']}, "
                                   f"unchanged {res['unchanged']}"
                                   + (f", skipped {res['skipped_zero']} day(s) with 0" if res["skipped_zero"] else "")
                                   + ".")

    st.divider()
    rate_default = settings.get("rate") or core.template_rate(store.template_path) or 0.0
    rate = st.number_input("Adjusted rate (PKR per KM)", value=float(rate_default), format="%.6f",
                           help="Written into Summary → Adjusted Rate when you export.")
    if rate != settings.get("rate"):
        settings["rate"] = rate
        store.save_settings(settings)

    st.divider()
    snaps = store.history()
    if snaps:
        last = snaps[0].stem.split("__", 1)[-1].replace("-", " ")
        if st.button(f"↩️ Undo last change ({last})", width="stretch"):
            what = store.undo()
            st.toast(f"Undid: {what}")
            st.rerun()

if not store.template_path.exists():
    st.title("Set up")
    st.write("Upload any month's penalty report in the sidebar (**Workbook layout**). "
             "If you want to keep the entries already in it, use **Import entries** instead — that sets the template too.")
    st.stop()

entries = store.load()
catalogue = core.build_catalogue(store.template_path, entries)


categories = list(core.category_pairs(openpyxl.load_workbook(store.template_path)).keys())
first_day, last_day = month_bounds(month)

tab_add, tab_review, tab_export = st.tabs(["➕ Add penalty", "📋 Review & fix", "⬇️ Export workbook"])

# ------------------------------------------------------------------ add
with tab_add:
    left, right = st.columns([3, 2])
    with left:
        cat = st.selectbox("Sheet / category", categories,
                           index=categories.index(ss["last_cat"]) if ss.get("last_cat") in categories else 0)
        ss["last_cat"] = cat
        d_default = ss.get("last_date") or min(max(date.today(), first_day), last_day)
        d_default = min(max(d_default, first_day), last_day)
        the_date = st.date_input("Date", value=d_default, min_value=first_day, max_value=last_day, format="DD/MM/YYYY")
        ss["last_date"] = the_date

        known = catalogue.get(cat, {})
        probs = sorted(known) + [NEW_PROBLEM]
        n_form = ss.get("form_n", 0)
        choice = st.selectbox("Problem statement", probs, key=f"prob_{cat}_{n_form}",
                              index=None, placeholder="Choose… (type to search)")
        if choice == NEW_PROBLEM:
            problem = st.text_input("New problem statement (as per contract clause)", key=f"newprob_{n_form}")
            fine_default = None
        else:
            problem = choice or ""
            fine_default = known.get(choice) if choice else None

        st.markdown("**Screenshots** — paste straight after taking the WhatsApp screenshot, one per incident.")
        all_hashes = hash_owner_map(entries)
        image_inputs("stage_new", "new", all_hashes)
        staged = ss.get("stage_new", [])

        c1, c2 = st.columns(2)
        with c1:
            incidents = st.number_input("No. of incidents", min_value=1, step=1,
                                        value=max(len(staged), 1), key=f"inc_{n_form}_{len(staged)}",
                                        help="Follows the number of screenshots; change it if they differ.")
        with c2:
            fine = st.number_input("Fine (KM) per incident", min_value=0.0, step=1.0,
                                   value=float(fine_default) if fine_default not in (None, "") else None,
                                   key=f"fine_{n_form}_{choice}", placeholder="enter KM")
        remarks = st.text_input("Remarks (optional)", key=f"rem_{n_form}",
                                placeholder="e.g. ladies door not opened")

        problems = []
        if not problem.strip():
            problems.append("Choose or type a problem statement.")
        if fine is None:
            problems.append("Enter the fine in KM.")
        if not staged:
            st.warning("No screenshot attached yet. You can still save and add it later in **Review & fix**.")
        if staged and incidents != len(staged):
            st.info(f"{len(staged)} screenshot(s) for {incidents} incident(s). Fine if that's intended.")

        if st.button("💾 Save entry", type="primary", disabled=bool(problems), width="stretch"):
            entry = {
                "id": uuid.uuid4().hex[:10],
                "category": cat,
                "date": the_date.isoformat(),
                "problem": core._clean(problem),
                "incidents": int(incidents),
                "fine_km": int(fine) if float(fine).is_integer() else fine,
                "remarks": remarks.strip(),
                "images": save_staged(store, staged),
                "created": datetime.now().isoformat(timespec="seconds"),
            }
            entries.append(entry)
            store.save(entries, f"add {cat} {the_date:%d %b}")
            ss["stage_new"] = []
            ss["form_n"] = n_form + 1
            rows = numbered(entries, cat)
            me = next(r for r in rows if r["id"] == entry["id"])
            ss["flash"] = (f"Saved to **{cat}** as Sr. # {me['_sr']}"
                           + (f", picture(s) {', '.join(map(str, me['_pics']))}" if me["_pics"] else "")
                           + ". Rows after it were renumbered automatically.")
            st.rerun()
        for p in problems:
            st.caption(f"• {p}")
        if ss.get("flash"):
            st.success(ss.pop("flash"))

    with right:
        st.subheader(f"{cat} — {month_label(month)}")
        rows = numbered(entries, cat)
        if rows:
            df = pd.DataFrame([{
                "Sr": r["_sr"], "Date": date.fromisoformat(r["date"]).strftime("%d %b") if r.get("date") else "",
                "Problem": r["problem"], "Pics": ",".join(map(str, r["_pics"])),
                "Inc": r.get("incidents"), "KM": r.get("fine_km"), "PKR": round(pkr(r, rate)),
            } for r in rows])
            st.dataframe(df, hide_index=True, width="stretch", height=min(38 * (len(df) + 1), 600))
            st.metric("Sheet total (PKR)", f"{df['PKR'].sum():,.0f}", help="Incidents × KM × adjusted rate")
        else:
            st.caption("Nothing in this sheet yet.")

# ------------------------------------------------------------------ review
with tab_review:
    issues = core.check_entries(entries, month)
    by_id = {e["id"]: e for e in entries}
    if issues:
        with st.expander(f"⚠️ {len(issues)} thing(s) to check", expanded=True):
            for eid, msg in issues:
                e = by_id[eid]
                st.markdown(f"- **{e['category']}** · {e.get('date') or 'no date'} · {e.get('problem') or '—'} → {msg}")
    else:
        st.success("No problems found.")

    totals = []
    for c in categories:
        rows = numbered(entries, c)
        totals.append({"Sheet": c, "Rows": len(rows), "Incidents": sum(int(r.get("incidents") or 0) for r in rows),
                       "Pictures": sum(len(r["_pics"]) for r in rows), "PKR": round(sum(pkr(r, rate) for r in rows))})
    tdf = pd.DataFrame(totals)
    st.dataframe(tdf, hide_index=True, width="stretch")
    st.metric("Month total (PKR)", f"{tdf['PKR'].sum():,.0f}")

    st.divider()
    rcat = st.selectbox("Fix entries in", categories, key="rcat")
    rows = numbered(entries, rcat)
    if not rows:
        st.caption("No entries in this sheet.")
    else:
        labels = {r["id"]: f"#{r['_sr']} · {r.get('date')} · {r['problem']} · pics {','.join(map(str, r['_pics'])) or '—'}"
                  for r in rows}
        eid = st.selectbox("Entry", list(labels), format_func=labels.get, key=f"edit_pick_{rcat}")
        e = by_id[eid]
        bucket = f"stage_edit_{eid}"
        if f"loaded_{eid}" not in ss:  # load current images into the edit staging list
            ss[bucket] = [{"pil": Image.open(store.image_path(im["file"])).copy(), "hash": im["hash"],
                           "dup_of": None, "file": im["file"]} for im in e.get("images", [])]
            ss[f"loaded_{eid}"] = True

        c1, c2 = st.columns(2)
        with c1:
            new_cat = st.selectbox("Move to sheet", categories, index=categories.index(e["category"]), key=f"ecat_{eid}")
            new_date = st.date_input("Date", value=date.fromisoformat(e["date"]) if e.get("date") else first_day,
                                     min_value=first_day, max_value=last_day, format="DD/MM/YYYY", key=f"edate_{eid}")
            new_prob = st.text_input("Problem statement", value=e.get("problem", ""), key=f"eprob_{eid}")
        with c2:
            new_inc = st.number_input("No. of incidents", min_value=1, step=1, value=int(e.get("incidents") or 1), key=f"einc_{eid}")
            new_fine = st.number_input("Fine (KM)", min_value=0.0, step=1.0,
                                       value=float(e["fine_km"]) if e.get("fine_km") not in (None, "") else None,
                                       key=f"efine_{eid}")
            new_rem = st.text_input("Remarks", value=e.get("remarks", ""), key=f"erem_{eid}")
        st.markdown("**Screenshots** (remove, or paste/drop more)")
        image_inputs(bucket, f"edit_{eid}", hash_owner_map(entries, skip_id=eid))

        b1, b2, _ = st.columns([1, 1, 2])
        with b1:
            if st.button("💾 Save changes", type="primary", key=f"esave_{eid}"):
                imgs = []
                for x in ss.get(bucket, []):
                    if x.get("file"):
                        imgs.append({"file": x["file"], "hash": x["hash"]})
                    else:
                        imgs += save_staged(store, [x])
                e.update({"category": new_cat, "date": new_date.isoformat(), "problem": core._clean(new_prob),
                          "incidents": int(new_inc),
                          "fine_km": (int(new_fine) if new_fine is not None and float(new_fine).is_integer() else new_fine),
                          "remarks": new_rem.strip(), "images": imgs})
                store.save(entries, f"edit {e['category']} {new_date:%d %b}")
                for k in [k for k in ss.keys() if k.endswith(eid)]:
                    del ss[k]
                st.toast("Saved. Numbers will update everywhere.")
                st.rerun()
        with b2:
            sure = st.checkbox("Yes, delete", key=f"esure_{eid}")
            if st.button("🗑️ Delete entry", disabled=not sure, key=f"edel_{eid}"):
                entries = [x for x in entries if x["id"] != eid]
                store.save(entries, f"delete {e['category']} {e.get('date')}")
                st.toast("Deleted. Use Undo in the sidebar if that was a mistake.")
                st.rerun()

# ------------------------------------------------------------------ export
with tab_export:
    st.write(f"Builds the full report for **{month_label(month)}** from your {len(entries)} entries: "
             "every category sheet, every Pics sheet (numbered in date order), the Summary month titles and the adjusted rate.")
    blocking = [i for i in core.check_entries(entries, month) if "fine if intended" not in i[1]]
    if blocking:
        st.warning(f"{len(blocking)} entry problem(s) are listed in **Review & fix**. You can still export.")
    if st.button("🛠️ Build workbook", type="primary"):
        with st.spinner("Building…"):
            ss["built"] = core.export_workbook(store, entries, month, rate or None)
            ss["built_month"] = month
    if ss.get("built") and ss.get("built_month") == month:
        y, mm = map(int, month.split("-"))
        mon = date(y, mm, 1).strftime("%B").upper()
        fname = (f"NRTC-HIT Bus Ops Feeder Routes Daily Report {mon} {str(y)[2:]} "
                 f"01 TO {calendar.monthrange(y, mm)[1]:02d}.xlsx")
        st.download_button("⬇️ Download workbook", ss["built"], file_name=fname,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.divider()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for p in store.dir.rglob("*"):
            if p.is_file() and "history" not in p.parts:
                z.write(p, p.relative_to(core.DATA_ROOT))
    st.download_button("🗄️ Download backup of this month (entries + screenshots)", buf.getvalue(),
                       file_name=f"penalty-backup-{month}.zip", mime="application/zip")
