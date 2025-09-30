# streamlit_mobile_app_graph.py
import io
import streamlit as st
from openpyxl import load_workbook
from graph_auth import build_auth_url, ensure_token, sign_out
from onedrive_io import GraphClient

st.set_page_config(page_title="RP Logger (Mobile + OneDrive/SharePoint)", page_icon="📱", layout="centered")

st.title("📱 RP Set Logger — Mobile + OneDrive/SharePoint")

# --- Auth ---
with st.expander("Authentication", expanded=True):
    token = ensure_token()
    if not token:
        # Show login button
        state = "login"
        auth_url = build_auth_url(state)
        st.markdown(f"[🔐 Sign in with Microsoft]({auth_url})")
        st.stop()
    else:
        acct = token.get("id_token_claims", {}).get("name") or "Signed in"
        col1, col2 = st.columns([3,1])
        col1.success(f"Signed in as: {acct}")
        if col2.button("Sign out"):
            sign_out()
            st.rerun()

# Graph client
client = GraphClient(token["access_token"])

# Storage mode
mode = st.radio("Storage", ["OneDrive (My files)", "SharePoint"], horizontal=True)

# Path inputs
if mode.startswith("OneDrive"):
    my_drive = client.me_drive()
    drive_id = my_drive["id"]
    st.caption("Target path is relative to your OneDrive root (e.g., 'Documents/RP_Hypertrophy_Tracker_With_Nutrition.xlsx')")
    path = st.text_input("OneDrive file path", value="Documents/RP_Hypertrophy_Tracker_With_Nutrition.xlsx")
else:
    hostname = st.text_input("SharePoint hostname", value="yourtenant.sharepoint.com")
    site_path = st.text_input("Site path (after /sites/)", value="YourSiteName")
    site = None
    if hostname and site_path:
        try:
            site = client.get_site_by_path(hostname, site_path)
            drives = client.list_site_drives(site["id"])  # choose Documents library by name
            doc_drive = next((d for d in drives if d.get("driveType") == "documentLibrary" and d.get("name") in ("Documents","Shared Documents")), None)
            if not doc_drive and drives:
                doc_drive = drives[0]
            if doc_drive:
                drive_id = doc_drive["id"]
                st.success(f"Connected to library: {doc_drive['name']}")
            else:
                st.warning("No document libraries found on this site.")
        except Exception as e:
            st.error(f"Site lookup failed: {e}")
            st.stop()
    path = st.text_input("Library file path (relative to library root)", value="Documents/RP_Hypertrophy_Tracker_With_Nutrition.xlsx")

st.divider()

# Load workbook from cloud
if st.button("📥 Open from Cloud"):
    try:
        content = client.download_by_path(drive_id, path)
        st.session_state["wb_bytes"] = content
        st.success("Workbook loaded from cloud. You can now log sets below and then save back.")
    except Exception as e:
        st.error(f"Download failed: {e}")

# If we have a workbook loaded, enable the logging UI (reuse from earlier minimal)
if "wb_bytes" in st.session_state:
    wb_bytes = st.session_state["wb_bytes"]
    wb = load_workbook(io.BytesIO(wb_bytes))

    DEFAULT_WEEKS = ["Week 1", "Week 2", "Week 3", "Week 4", "Deload"]
    DEFAULT_DAYS = ["Push A", "Pull A", "Legs A", "Push B", "Pull B", "Legs B"]

    weeks = [s for s in DEFAULT_WEEKS if s in wb.sheetnames] or [s for s in wb.sheetnames if s.lower().startswith("week") or s.lower()=="deload"]
    week = st.selectbox("Week", weeks, index=0)
    ws = wb[week]

    rows = list(ws.iter_rows(min_row=2, values_only=True))
    all_days = [r[0] for r in rows if r and r[0]]
    ordered_days = [d for d in DEFAULT_DAYS if d in all_days] + [d for d in all_days if d not in DEFAULT_DAYS]
    if not ordered_days:
        ordered_days = DEFAULT_DAYS

    if 'sel_day' not in st.session_state:
        st.session_state.sel_day = ordered_days[0]
    if 'ex_idx' not in st.session_state:
        st.session_state.ex_idx = 0

    sel_day = st.selectbox("Day", ordered_days, index=ordered_days.index(st.session_state.sel_day))
    st.session_state.sel_day = sel_day

    ex_list = [(i+2, r[1]) for i, r in enumerate(rows) if r and r[0]==sel_day and r[1]]
    ex_names = [ex for (_row, ex) in ex_list]

    if ex_names:
        st.write(f"**{sel_day}**: {', '.join(ex_names)}", unsafe_allow_html=True)
        st.session_state.ex_idx = st.number_input("Exercise #", min_value=0, max_value=max(0, len(ex_names)-1), value=st.session_state.ex_idx, step=1)
        row_idx, ex_name = ex_list[st.session_state.ex_idx]
    else:
        ex_name = st.text_input("Exercise (custom)")
        row_idx = None

    if ex_name:
        # Targets
        from openpyxl.utils import get_column_letter
        if row_idx:
            planned_sets = int(ws.cell(row=row_idx, column=4).value or 3)
            reps_target = ws.cell(row=row_idx, column=5).value or ""
            rir_target = ws.cell(row=row_idx, column=6).value or ""
            st.caption(f"Planned Sets: {planned_sets} · Reps: {reps_target} · RIR: {rir_target}")
        else:
            planned_sets = st.number_input("Planned Sets", 1, 5, value=3)

        # Inputs
        weights, reps = [], []
        for i in range(1, 6):
            c1, c2 = st.columns(2)
            with c1:
                w = st.number_input(f"Set {i} — Weight", min_value=0.0, value=0.0, step=2.5, format="%.2f")
            with c2:
                r = st.number_input(f"Set {i} — Reps", min_value=0, value=0, step=1)
            weights.append(None if w==0 else w)
            reps.append(None if r==0 else r)

        colA, colB = st.columns(2)
        with colA:
            top_wt = st.number_input("Top Weight", min_value=0.0, value=0.0, step=2.5, format="%.2f")
        with colB:
            top_reps = st.number_input("Top Reps", min_value=0, value=0, step=1)
        if top_wt == 0: top_wt = None
        if top_reps == 0: top_reps = None

        def write_sets(target_row: int):
            for i in range(5):
                if weights[i] is not None:
                    ws.cell(row=target_row, column=7 + i*2).value = weights[i]
                if reps[i] is not None:
                    ws.cell(row=target_row, column=8 + i*2).value = reps[i]
            if top_wt is not None:
                ws.cell(row=target_row, column=17).value = top_wt
            if top_reps is not None:
                ws.cell(row=target_row, column=18).value = top_reps

        if st.button("Write sets to workbook"):
            if row_idx is None:
                new_row = ws.max_row + 1
                ws.cell(row=new_row, column=1).value = sel_day
                ws.cell(row=new_row, column=2).value = ex_name
                ws.cell(row=new_row, column=4).value = planned_sets
                ws.cell(row=new_row, column=19).value = f"=IFERROR(Q{new_row}*(1+R{new_row}/30),\"\")"
                ws.cell(row=new_row, column=20).value = f"=IFERROR(G{new_row}*H{new_row}+I{new_row}*J{new_row}+K{new_row}*L{new_row}+M{new_row}*N{new_row}+O{new_row}*P{new_row},\"\")"
                write_sets(new_row)
            else:
                write_sets(row_idx)
            # store back to session bytes
            out = io.BytesIO()
            wb.save(out)
            st.session_state["wb_bytes"] = out.getvalue()
            st.success("Sets written in memory. Use 'Save back to Cloud' to upload.")

        st.divider()
        if st.button("☁️ Save back to Cloud"):
            try:
                client.upload_small_by_path(drive_id, path, st.session_state["wb_bytes"])
                st.success("Uploaded successfully to OneDrive/SharePoint.")
            except Exception as e:
                st.error(f"Upload failed: {e}")

else:
    st.info("Open your workbook from cloud to start logging.")
