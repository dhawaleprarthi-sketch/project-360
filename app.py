import os, io, re, zipfile
from datetime import date, datetime
import pandas as pd
import streamlit as st

# ============================================================
# PROJECT NAME (per your instruction)
# ============================================================
APP_TITLE = "Project 360"

# ============================================================
# CONFIG / PATHS
# ============================================================
DATA_DIR = "data"
os.makedirs(DATA_DIR, exist_ok=True)

BOQ_MASTER_PATH = os.path.join(DATA_DIR, "boq_master.xlsx")

MRV_HDR_PATH = os.path.join(DATA_DIR, "mrv_header.csv")
MRV_ITM_PATH = os.path.join(DATA_DIR, "mrv_items.csv")

MOV_HDR_PATH = os.path.join(DATA_DIR, "mov_header.csv")
MOV_ITM_PATH = os.path.join(DATA_DIR, "mov_items.csv")

HOTO_HDR_PATH = os.path.join(DATA_DIR, "hoto_header.csv")

DOC_ROOT = os.path.join(DATA_DIR, "docs")
os.makedirs(DOC_ROOT, exist_ok=True)

LOCATION_CODE = "PL"
SERIES_DIGITS = 2
MIN_VEHICLE_PHOTOS = 2

WAREHOUSES = [
    "WH1 – Main Godown",
    "WH2 – Site Store A",
    "WH3 – Site Store B",
    "WH4 – Spare Store",
    "WH5 – Transit Store",
]

# BOQ expected columns
BOQ_RM_COL = "Raw material code"
BOQ_RATE_COL = "Per unit cost"
BOQ_MVS_COL = "Name of MVS"

# ============================================================
# INDIA FORMATTERS (DATES + COMMA SEPARATOR)
# ============================================================
def indian_date_str(d: date) -> str:
    return d.strftime("%d/%m/%Y")

def parse_indian_date(s: str):
    try:
        return datetime.strptime(str(s).strip(), "%d/%m/%Y")
    except Exception:
        return None

def indian_number_format(x) -> str:
    try:
        n = float(x)
    except Exception:
        return "" if x is None else str(x)

    neg = n < 0
    n = abs(n)

    s = f"{n:.2f}"
    ip, dp = s.split(".")
    if len(ip) <= 3:
        out = ip
    else:
        last3 = ip[-3:]
        rest = ip[:-3]
        parts = []
        while len(rest) > 2:
            parts.insert(0, rest[-2:])
            rest = rest[:-2]
        if rest:
            parts.insert(0, rest)
        out = ",".join(parts + [last3])
    out = f"{out}.{dp}"
    return f"-{out}" if neg else out

def trim_qty(v):
    """For quantities: show as integer if whole, else minimal decimals; keep Indian commas."""
    try:
        f = float(v)
    except Exception:
        return "" if v is None else str(v)
    if abs(f - int(f)) < 1e-9:
        return indian_number_format(int(f)).replace(".00", "")
    s = indian_number_format(f).rstrip("0").rstrip(".")
    return s

# ============================================================
# FY / SERIES
# ============================================================
def fy_from_date(d: date) -> str:
    if d.month >= 4:
        start, end = d.year, d.year + 1
    else:
        start, end = d.year - 1, d.year
    return f"{str(start)[-2:]}-{str(end)[-2:]}"

def next_series_no(existing: pd.Series, prefix: str, fy: str) -> str:
    pat = re.compile(rf"^{re.escape(prefix)}/{re.escape(fy)}/(\d+)$")
    mx = 0
    for v in existing.astype(str).fillna("").tolist():
        m = pat.match(v.strip())
        if m:
            try:
                mx = max(mx, int(m.group(1)))
            except Exception:
                pass
    return f"{prefix}/{fy}/{str(mx+1).zfill(SERIES_DIGITS)}"

# ============================================================
# IO HELPERS
# ============================================================
def load_csv(path: str, cols: list) -> pd.DataFrame:
    if not os.path.exists(path):
        return pd.DataFrame(columns=cols)
    df = pd.read_csv(path, dtype=str).fillna("")
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    return df[cols]

def save_csv(path: str, df: pd.DataFrame):
    df.to_csv(path, index=False)

def df_to_csv_bytes(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False).encode("utf-8")

def sanitize(s: str) -> str:
    return re.sub(r"[^A-Za-z0-9._\-]+", "_", (s or "").strip())

def ensure_dir(p: str):
    os.makedirs(p, exist_ok=True)

def save_uploaded_files(folder: str, files, prefix: str):
    ensure_dir(folder)
    for i, f in enumerate(files, start=1):
        name = f.name.replace("/", "_").replace("\\", "_")
        out_path = os.path.join(folder, f"{prefix}_{i:02d}_{name}")
        with open(out_path, "wb") as out:
            out.write(f.getbuffer())

def doc_count(folder: str) -> int:
    if not os.path.exists(folder):
        return 0
    total = 0
    for _, _, files in os.walk(folder):
        total += len(files)
    return total

def list_images(folder: str):
    if not os.path.exists(folder):
        return []
    out = []
    for fn in sorted(os.listdir(folder)):
        if fn.lower().endswith((".png", ".jpg", ".jpeg", ".webp")):
            out.append(os.path.join(folder, fn))
    return out

def zip_folder_to_bytes(folder: str) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        if os.path.exists(folder):
            for root, _, files in os.walk(folder):
                for fn in files:
                    full = os.path.join(root, fn)
                    arc = os.path.relpath(full, folder)
                    z.write(full, arcname=arc)
    return buf.getvalue()

def apply_filters(df: pd.DataFrame, key_prefix: str) -> pd.DataFrame:
    if df.empty:
        return df
    with st.expander("🔎 Search / Filter (any column)", expanded=False):
        out = df.copy()
        for c in df.columns:
            q = st.text_input(f"{c} contains", value="", key=f"{key_prefix}_flt_{c}")
            if q.strip():
                out = out[out[c].astype(str).str.contains(q.strip(), case=False, na=False)]
        return out

def get_doc_folder(kind: str, doc_no: str) -> str:
    safe = sanitize(str(doc_no).replace("/", "_"))
    return os.path.join(DOC_ROOT, kind.upper(), safe)

def render_file_browser(folder: str, key_prefix: str, show_images: bool = True):
    """List files with download buttons + optional image previews."""
    if not os.path.exists(folder):
        st.info("No attachments folder found.")
        return

    all_files = []
    for root, _, files in os.walk(folder):
        for fn in files:
            all_files.append(os.path.join(root, fn))
    all_files = sorted(all_files)

    if not all_files:
        st.info("No files uploaded.")
        return

    if show_images:
        imgs = [p for p in all_files if p.lower().endswith((".png", ".jpg", ".jpeg", ".webp"))]
        if imgs:
            with st.expander("Preview images", expanded=False):
                st.image(imgs[:30], width=220)

    st.markdown("#### Files")
    for i, p in enumerate(all_files, start=1):
        rel = os.path.relpath(p, folder)
        try:
            with open(p, "rb") as f:
                b = f.read()
        except Exception:
            continue
        st.download_button(
            f"⬇️ {rel}",
            data=b,
            file_name=os.path.basename(p),
            key=f"{key_prefix}_dl_{i}",
        )

# ============================================================
# BOQ (Persistent)
# ============================================================
def load_boq() -> pd.DataFrame:
    if os.path.exists(BOQ_MASTER_PATH):
        try:
            return pd.read_excel(BOQ_MASTER_PATH)
        except Exception:
            return pd.DataFrame()
    return pd.DataFrame()

def boq_dropdowns(boq_df: pd.DataFrame):
    rm_codes, project_codes, rate_map = [], [], {}
    if boq_df.empty:
        return rm_codes, project_codes, rate_map
    if {BOQ_RM_COL, BOQ_RATE_COL}.issubset(set(boq_df.columns)):
        rm_codes = boq_df[BOQ_RM_COL].dropna().astype(str).unique().tolist()
        all_cols = list(boq_df.columns)
        project_codes = all_cols[3:] if len(all_cols) >= 4 else []
        tmp = boq_df[[BOQ_RM_COL, BOQ_RATE_COL]].copy()
        tmp[BOQ_RM_COL] = tmp[BOQ_RM_COL].astype(str)
        tmp[BOQ_RATE_COL] = pd.to_numeric(tmp[BOQ_RATE_COL], errors="coerce")
        for _, r in tmp.dropna().iterrows():
            if r[BOQ_RM_COL] not in rate_map:
                rate_map[r[BOQ_RM_COL]] = float(r[BOQ_RATE_COL])
    return rm_codes, project_codes, rate_map

def boq_total_table(boq_df: pd.DataFrame):
    if boq_df.empty:
        return pd.DataFrame()
    all_cols = list(boq_df.columns)
    project_cols = all_cols[3:] if len(all_cols) >= 4 else []
    if not project_cols or not {BOQ_RM_COL, BOQ_RATE_COL}.issubset(set(boq_df.columns)):
        return pd.DataFrame()

    base_cols = [c for c in [BOQ_MVS_COL, BOQ_RM_COL, BOQ_RATE_COL] if c in boq_df.columns]
    t = boq_df[base_cols + project_cols].copy()
    for c in project_cols:
        t[c] = pd.to_numeric(t[c], errors="coerce").fillna(0.0)
    t[BOQ_RATE_COL] = pd.to_numeric(t[BOQ_RATE_COL], errors="coerce").fillna(0.0)
    t["Total Qty (All Projects)"] = t[project_cols].sum(axis=1)
    t["Total Value (All Projects)"] = t["Total Qty (All Projects)"] * t[BOQ_RATE_COL]

    out_cols = []
    if BOQ_MVS_COL in t.columns:
        out_cols.append(BOQ_MVS_COL)
    out_cols += [BOQ_RM_COL, "Total Qty (All Projects)", "Total Value (All Projects)"]
    out = t[out_cols].copy()
    out["Total Qty (All Projects)"] = out["Total Qty (All Projects)"].apply(trim_qty)
    out["Total Value (All Projects)"] = out["Total Value (All Projects)"].apply(indian_number_format)
    return out

# ============================================================
# DATA STRUCTURES
# ============================================================
MRV_HDR_COLS = [
    "mrv_date","mrv_no","warehouse","supplier","project_code","invoice_no",
    "docs_status","accounts_status","accounts_comments","accounts_actioned_on","total_amount"
]
MRV_ITM_COLS = ["mrv_no","raw_material_code","qty","rate_incl_gst","line_amount"]

MOV_HDR_COLS = [
    "mov_date","mov_no","warehouse","project_code","project_name","purpose","destination",
    "docs_status","accounts_status","accounts_comments","accounts_actioned_on","total_amount"
]
MOV_ITM_COLS = ["mov_no","raw_material_code","qty","rate_incl_gst","line_amount"]

HOTO_HDR_COLS = [
    "hoto_date","hoto_no","warehouse","linked_mov_no","project_code","project_name",
    "client_name","receiver_name","receiver_mobile",
    "docs_status","accounts_status","accounts_comments","accounts_actioned_on","remarks"
]

# ============================================================
# COMMON: UPLOAD SECTIONS
# ============================================================
def render_upload_sections(doc_folder: str, sections: list, key_prefix: str, vehicle_section_code: str | None):
    ensure_dir(doc_folder)
    upload_summary = []
    vehicle_photos_count = 0

    for code, label, show_thumbs in sections:
        sec_path = os.path.join(doc_folder, code)
        ensure_dir(sec_path)

        st.markdown(f"**{label}**")
        notes = st.text_input("Notes / Value inputs (optional)", value="", key=f"{key_prefix}_note_{code}")
        files = st.file_uploader("Upload files (photo/pdf)", accept_multiple_files=True, key=f"{key_prefix}_up_{code}")
        if files:
            save_uploaded_files(sec_path, files, code)

        cnt = doc_count(sec_path)

        if vehicle_section_code and code == vehicle_section_code:
            vehicle_photos_count = cnt
            imgs = list_images(sec_path)
            if imgs and show_thumbs:
                st.caption("Preview thumbnails:")
                st.image(imgs[:12], width=180)

        upload_summary.append({"Section": label, "Files": cnt, "Notes": notes})
        st.divider()

    return upload_summary, vehicle_photos_count

# ============================================================
# REPORT HELPERS
# ============================================================
def build_transactions(mrv_hdr, mrv_itm, mov_hdr, mov_itm):
    """Unified transactions table for pivot/ledger: includes header + item attributes."""
    rows = []

    # MRV (Inward)
    if not mrv_itm.empty and not mrv_hdr.empty:
        hmap = mrv_hdr.set_index("mrv_no").to_dict("index")
        for _, r in mrv_itm.iterrows():
            mrv_no = str(r.get("mrv_no", "")).strip()
            h = hmap.get(mrv_no, {})
            rows.append({
                "type": "INWARD",
                "date": h.get("mrv_date", ""),
                "warehouse": h.get("warehouse", ""),
                "doc_no": mrv_no,
                "project_code": h.get("project_code", ""),
                "supplier": h.get("supplier", ""),
                "purpose": "",
                "destination": "",
                "rm": str(r.get("raw_material_code", "")).strip(),
                "qty_in": float(r.get("qty") or 0),
                "qty_out": 0.0,
                "amount": float(r.get("line_amount") or 0),
                "docs_status": h.get("docs_status", ""),
                "accounts_status": h.get("accounts_status", ""),
            })

    # MOV (Outward)
    if not mov_itm.empty and not mov_hdr.empty:
        hmap = mov_hdr.set_index("mov_no").to_dict("index")
        for _, r in mov_itm.iterrows():
            mov_no = str(r.get("mov_no", "")).strip()
            h = hmap.get(mov_no, {})
            rows.append({
                "type": "OUTWARD",
                "date": h.get("mov_date", ""),
                "warehouse": h.get("warehouse", ""),
                "doc_no": mov_no,
                "project_code": h.get("project_code", ""),
                "supplier": "",
                "purpose": h.get("purpose", ""),
                "destination": h.get("destination", ""),
                "rm": str(r.get("raw_material_code", "")).strip(),
                "qty_in": 0.0,
                "qty_out": float(r.get("qty") or 0),
                "amount": float(r.get("line_amount") or 0),
                "docs_status": h.get("docs_status", ""),
                "accounts_status": h.get("accounts_status", ""),
            })

    if not rows:
        return pd.DataFrame(columns=[
            "type","date","warehouse","doc_no","project_code","supplier","purpose","destination",
            "rm","qty_in","qty_out","amount","docs_status","accounts_status"
        ])

    df = pd.DataFrame(rows)
    # Parse dates for sorting
    df["date_dt"] = df["date"].apply(parse_indian_date)
    return df

def fifo_ageing(transactions: pd.DataFrame, wh_filter: str, as_on: date):
    """
    FIFO ageing on remaining stock lots (approx):
    - Build inward lots by RM (and warehouse if filtered)
    - Subtract outward in date order
    - Remaining lots get age = as_on - inward_date
    """
    if transactions.empty:
        return pd.DataFrame()

    df = transactions.copy()
    if wh_filter != "(All)":
        df = df[df["warehouse"] == wh_filter]

    df = df[df["rm"].astype(str).str.strip() != ""].copy()
    df = df.sort_values(["rm", "date_dt", "type", "doc_no"], na_position="last")

    results = []
    bucket_rows = []

    for rm, g in df.groupby("rm"):
        # Build lots for inward
        lots = []  # list of dict(date_dt, qty_remaining)
        for _, r in g.iterrows():
            dt = r["date_dt"]
            if dt is None:
                continue
            if r["type"] == "INWARD":
                q = float(r["qty_in"] or 0)
                if q > 0:
                    lots.append({"dt": dt, "qty": q})
            else:
                q_out = float(r["qty_out"] or 0)
                # FIFO consume
                while q_out > 1e-9 and lots:
                    if lots[0]["qty"] > q_out:
                        lots[0]["qty"] -= q_out
                        q_out = 0
                    else:
                        q_out -= lots[0]["qty"]
                        lots.pop(0)

        # Remaining lots -> ageing
        for lot in lots:
            age_days = (datetime.combine(as_on, datetime.min.time()) - lot["dt"]).days
            qty = lot["qty"]
            results.append({
                "rm": rm,
                "inward_date": lot["dt"].strftime("%d/%m/%Y"),
                "age_days": age_days,
                "qty_remaining": qty,
            })

        # Bucket summary by RM
        buckets = {"0-30":0.0, "31-60":0.0, "61-90":0.0, "90+":0.0}
        for lot in lots:
            age_days = (datetime.combine(as_on, datetime.min.time()) - lot["dt"]).days
            qty = lot["qty"]
            if age_days <= 30: buckets["0-30"] += qty
            elif age_days <= 60: buckets["31-60"] += qty
            elif age_days <= 90: buckets["61-90"] += qty
            else: buckets["90+"] += qty
        bucket_rows.append({
            "rm": rm,
            "0-30": buckets["0-30"],
            "31-60": buckets["31-60"],
            "61-90": buckets["61-90"],
            "90+": buckets["90+"],
            "total_remaining": sum(buckets.values())
        })

    detail = pd.DataFrame(results)
    buckets = pd.DataFrame(bucket_rows)

    if not detail.empty:
        detail["qty_remaining"] = detail["qty_remaining"].apply(trim_qty)
    if not buckets.empty:
        for c in ["0-30","31-60","61-90","90+","total_remaining"]:
            buckets[c] = buckets[c].apply(trim_qty)
    return detail, buckets

# ============================================================
# UI: SIDEBAR NAVIGATION (per your instruction)
# ============================================================
st.set_page_config(page_title=APP_TITLE, layout="wide")
st.title(APP_TITLE)

page = st.sidebar.radio(
    "Navigator",
    ["BOQ", "MRV Inward", "MOV Outward", "HOTO", "Accounts – Approvals", "Reports"],
    key="nav_page"
)

# Load BOQ master once per run
boq = load_boq()
material_codes, project_codes, rate_map = boq_dropdowns(boq)

# ============================================================
# PAGE: BOQ
# ============================================================
if page == "BOQ":
    st.subheader("BOQ Upload (saved permanently)")

    up = st.file_uploader("Upload BOQ Excel", type=["xlsx","xls"], key="boq_upload_sidebar")
    if up:
        try:
            df = pd.read_excel(up)
            df.to_excel(BOQ_MASTER_PATH, index=False)
            st.success("BOQ saved to data/boq_master.xlsx (persistent).")
            boq = load_boq()
            material_codes, project_codes, rate_map = boq_dropdowns(boq)
        except Exception as e:
            st.error(f"Could not read BOQ: {e}")

    boq = load_boq()
    if boq.empty:
        st.info("Upload BOQ once. It remains saved after restart.")
    else:
        st.caption("Loaded BOQ master")
        st.dataframe(boq, use_container_width=True)

        st.markdown("### BOQ Totals (Totals visible for professional control)")
        tot = boq_total_table(boq)
        if tot.empty:
            st.info("BOQ totals could not be computed (check columns layout).")
        else:
            st.dataframe(tot, use_container_width=True)
            st.download_button(
                "⬇️ Download BOQ Totals CSV",
                data=df_to_csv_bytes(tot),
                file_name="boq_totals.csv",
                mime="text/csv",
                key="boq_totals_dl"
            )

# ============================================================
# PAGE: MRV INWARD
# ============================================================
elif page == "MRV Inward":
    st.subheader("MRV – Material Inward (Multi-item + SOP attachments + totals)")

    mrv_hdr = load_csv(MRV_HDR_PATH, MRV_HDR_COLS)
    mrv_itm = load_csv(MRV_ITM_PATH, MRV_ITM_COLS)

    c1,c2,c3,c4 = st.columns(4)
    with c1:
        mrv_date = st.date_input("MRV Date", value=date.today(), key="mrv_date_pg")
    with c2:
        fy = fy_from_date(mrv_date)
        suggested = next_series_no(
            mrv_hdr["mrv_no"] if not mrv_hdr.empty else pd.Series([],dtype=str),
            f"{LOCATION_CODE}/IN", fy
        )
        mrv_no = st.text_input("MRV No (auto)", value=suggested, key="mrv_no_pg")
    with c3:
        warehouse = st.selectbox("Warehouse", options=WAREHOUSES, key="mrv_wh_pg")
    with c4:
        project_code = st.selectbox(
            "Project code (optional)",
            options=[""] + project_codes if project_codes else [""],
            key="mrv_proj_pg"
        )

    c5,c6 = st.columns(2)
    with c5:
        supplier = st.text_input("Supplier", key="mrv_supplier_pg")
    with c6:
        invoice_no = st.text_input("Invoice No (same for all items)", key="mrv_invoice_pg")

    # Multi-item buffer
    st.markdown("### MRV Items (multiple RM codes under same MRV)")
    if "mrv_items_buffer" not in st.session_state:
        st.session_state["mrv_items_buffer"] = []

    ic1,ic2,ic3,ic4,ic5 = st.columns([2,1,1,1,1])
    with ic1:
        if material_codes:
            rm = st.selectbox("Raw material code", options=material_codes, key="mrv_item_rm_pg")
        else:
            rm = st.text_input("Raw material code (manual)", key="mrv_item_rm_manual_pg")
    with ic2:
        qty = st.number_input("Qty", min_value=0.0, step=1.0, key="mrv_item_qty_pg")
    with ic3:
        default_rate = float(rate_map.get(str(rm), 0.0))
        rate = st.number_input("Rate incl. GST", min_value=0.0, step=1.0, value=default_rate, key="mrv_item_rate_pg")

    line_amount = float(qty) * float(rate)

    with ic4:
        st.markdown("**Line Amount**")
        st.write(indian_number_format(line_amount))
    with ic5:
        if st.button("➕ Add Item", key="mrv_add_item_pg"):
            if str(rm).strip() == "":
                st.error("Raw material code required.")
            elif float(qty) <= 0:
                st.error("Qty must be > 0.")
            else:
                st.session_state["mrv_items_buffer"].append({
                    "raw_material_code": str(rm).strip(),
                    "qty": float(qty),
                    "rate_incl_gst": float(rate),
                    "line_amount": float(line_amount),
                })

    total_amount = 0.0
    if st.session_state["mrv_items_buffer"]:
        items_df = pd.DataFrame(st.session_state["mrv_items_buffer"])
        total_amount = float(items_df["line_amount"].sum())

        display_df = items_df[["raw_material_code","line_amount"]].copy()
        display_df["line_amount"] = display_df["line_amount"].apply(indian_number_format)
        st.dataframe(display_df, use_container_width=True)
        st.success(f"MRV Total Amount: {indian_number_format(total_amount)}")

        if st.button("🧹 Clear Items", key="mrv_clear_items_pg"):
            st.session_state["mrv_items_buffer"] = []
            st.rerun()
    else:
        st.warning("Add at least 1 item before saving MRV.")

    # SOP uploads (exact sequence)
    st.markdown("### MRV1 Attachments (SOP sequence – notes + photo/pdf uploads)")
    mrv_doc_folder = get_doc_folder("MRV", mrv_no)

    MRV_SECTIONS = [
        ("01_MRV1_COPY", "1) MRV1 Copy", False),
        ("02_PO", "2) Purchase Order", False),
        ("03_SUPPLIER_INVOICE", "3) Invoice from Supplier", False),
        ("04_SUPPORTING_DOCS", "4) Supporting documents sent by supplier with invoice", False),
        ("05_TEST_CERT", "5) Material Testing Certificate (where applicable)", False),
        ("06_GATE_ENTRY", "6) Gate entry copy (watchman) – highlight properly", False),
        ("07A_VEHICLE_PHOTOS", "7a) Vehicle photos (min 2 front+back; geotag expectation)", True),
        ("07B_RC_BOOK", "7b) RC book copy", False),
        ("07C_DRIVER_LIC", "7c) Driver Licence", False),
        ("07D_DRIVER_AADHAAR", "7d) Driver Aadhaar", False),
        ("07E_TOLL_RECEIPTS", "7e) Toll receipts (digital)", False),
    ]

    upload_summary, vehicle_count = render_upload_sections(
        mrv_doc_folder,
        MRV_SECTIONS,
        key_prefix="mrv_up_pg",
        vehicle_section_code="07A_VEHICLE_PHOTOS"
    )

    def cnt(code): return doc_count(os.path.join(mrv_doc_folder, code))
    missing = []
    if cnt("01_MRV1_COPY") < 1: missing.append("MRV1 Copy")
    if cnt("03_SUPPLIER_INVOICE") < 1: missing.append("Supplier Invoice")
    if vehicle_count < MIN_VEHICLE_PHOTOS: missing.append(f"Vehicle Photos min {MIN_VEHICLE_PHOTOS}")
    docs_status = "Complete" if not missing else "Docs Pending"

    st.write(f"**Docs Status:** {docs_status}" + ("" if not missing else f" | Missing: {', '.join(missing)}"))

    st.markdown("### Upload Summary (MRV) – bottom table")
    st.dataframe(pd.DataFrame(upload_summary), use_container_width=True)

    if st.button("💾 Save MRV (Header + Items)", key="mrv_save_pg"):
        if not st.session_state["mrv_items_buffer"]:
            st.error("Add at least 1 item before saving.")
        elif not str(mrv_no).strip():
            st.error("MRV No required.")
        else:
            hdr_row = {
                "mrv_date": indian_date_str(mrv_date),
                "mrv_no": mrv_no.strip(),
                "warehouse": warehouse,
                "supplier": supplier.strip() if supplier else "",
                "project_code": str(project_code).strip(),
                "invoice_no": invoice_no.strip(),
                "docs_status": docs_status,
                "accounts_status": "Pending",
                "accounts_comments": "",
                "accounts_actioned_on": "",
                "total_amount": str(float(total_amount)),
            }
            mrv_hdr = pd.concat([mrv_hdr, pd.DataFrame([hdr_row])], ignore_index=True)
            save_csv(MRV_HDR_PATH, mrv_hdr)

            rows = []
            for it in st.session_state["mrv_items_buffer"]:
                rows.append({
                    "mrv_no": mrv_no.strip(),
                    "raw_material_code": it["raw_material_code"],
                    "qty": str(float(it["qty"])),
                    "rate_incl_gst": str(float(it["rate_incl_gst"])),
                    "line_amount": str(float(it["line_amount"])),
                })
            mrv_itm = pd.concat([mrv_itm, pd.DataFrame(rows)], ignore_index=True)
            save_csv(MRV_ITM_PATH, mrv_itm)

            st.session_state["mrv_items_buffer"] = []
            st.success("MRV saved. Sent to Accounts for approval.")

    st.markdown("### MRV Register (Header) – amounts formatted (Indian commas)")
    mrv_hdr_view = mrv_hdr.copy()
    mrv_hdr_view["total_amount"] = mrv_hdr_view["total_amount"].apply(lambda v: indian_number_format(v) if str(v).strip() else "")
    mrv_hdr_view = apply_filters(mrv_hdr_view, "mrv_hdr_reg_pg")
    st.dataframe(mrv_hdr_view, use_container_width=True)
    st.download_button("⬇️ Download MRV Header CSV", data=df_to_csv_bytes(mrv_hdr), file_name="mrv_header.csv", mime="text/csv", key="mrv_hdr_dl_pg")

# ============================================================
# PAGE: MOV OUTWARD
# ============================================================
elif page == "MOV Outward":
    st.subheader("MOV – Material Outward (Multi-item + uploads + totals)")

    mov_hdr = load_csv(MOV_HDR_PATH, MOV_HDR_COLS)
    mov_itm = load_csv(MOV_ITM_PATH, MOV_ITM_COLS)

    c1,c2,c3,c4 = st.columns(4)
    with c1:
        mov_date = st.date_input("MOV Date", value=date.today(), key="mov_date_pg")
    with c2:
        fy = fy_from_date(mov_date)
        suggested = next_series_no(
            mov_hdr["mov_no"] if not mov_hdr.empty else pd.Series([],dtype=str),
            f"{LOCATION_CODE}/OU", fy
        )
        mov_no = st.text_input("MOV No (auto)", value=suggested, key="mov_no_pg")
    with c3:
        warehouse = st.selectbox("Warehouse", options=WAREHOUSES, key="mov_wh_pg")
    with c4:
        project_code = st.selectbox("Project code", options=project_codes if project_codes else ["(Upload BOQ)"], key="mov_proj_pg")

    c5,c6,c7 = st.columns(3)
    with c5:
        project_name = st.text_input("Project name", key="mov_project_name_pg")
    with c6:
        purpose = st.selectbox("Purpose", ["Issue to site","Sale","Scrap","Return to vendor"], key="mov_purpose_pg")
    with c7:
        destination = st.text_input("Destination / Delivery address", key="mov_destination_pg")

    st.markdown("### MOV Items (multiple RM codes under same MOV)")
    if "mov_items_buffer" not in st.session_state:
        st.session_state["mov_items_buffer"] = []

    ic1,ic2,ic3,ic4,ic5 = st.columns([2,1,1,1,1])
    with ic1:
        if material_codes:
            rm = st.selectbox("Raw material code", options=material_codes, key="mov_item_rm_pg")
        else:
            rm = st.text_input("Raw material code (manual)", key="mov_item_rm_manual_pg")
    with ic2:
        qty = st.number_input("Qty", min_value=0.0, step=1.0, key="mov_item_qty_pg")
    with ic3:
        default_rate = float(rate_map.get(str(rm), 0.0))
        rate = st.number_input("Rate incl. GST", min_value=0.0, step=1.0, value=default_rate, key="mov_item_rate_pg")

    line_amount = float(qty) * float(rate)

    with ic4:
        st.markdown("**Line Amount**")
        st.write(indian_number_format(line_amount))
    with ic5:
        if st.button("➕ Add Item", key="mov_add_item_pg"):
            if str(rm).strip() == "":
                st.error("Raw material code required.")
            elif float(qty) <= 0:
                st.error("Qty must be > 0.")
            else:
                st.session_state["mov_items_buffer"].append({
                    "raw_material_code": str(rm).strip(),
                    "qty": float(qty),
                    "rate_incl_gst": float(rate),
                    "line_amount": float(line_amount),
                })

    total_amount = 0.0
    if st.session_state["mov_items_buffer"]:
        items_df = pd.DataFrame(st.session_state["mov_items_buffer"])
        total_amount = float(items_df["line_amount"].sum())

        display_df = items_df[["raw_material_code","line_amount"]].copy()
        display_df["line_amount"] = display_df["line_amount"].apply(indian_number_format)
        st.dataframe(display_df, use_container_width=True)
        st.success(f"MOV Total Amount: {indian_number_format(total_amount)}")

        if st.button("🧹 Clear Items", key="mov_clear_items_pg"):
            st.session_state["mov_items_buffer"] = []
            st.rerun()
    else:
        st.warning("Add at least 1 item before saving MOV.")

    st.markdown("### MOV Uploads (with summary at bottom)")
    mov_doc_folder = get_doc_folder("MOV", mov_no)

    MOV_SECTIONS = [
        ("01_MOV1_COPY", "1) MOV1 Copy / Voucher", False),
        ("02_INDENT_PO", "2) Indent / WO / Customer PO", False),
        ("03_DC_INVOICE", "3) Delivery Challan / Tax Invoice", False),
        ("04_EWAYBILL", "4) E-way bill (where applicable)", False),
        ("05_GATE_EXIT", "5) Gate exit / watchman slip", False),
        ("06_VEHICLE_PHOTOS", "6) Vehicle photos (min 2 front+back)", True),
        ("07_RC_BOOK", "7) RC book copy", False),
        ("08_DRIVER_LIC", "8) Driver licence", False),
        ("09_DRIVER_AADHAAR", "9) Driver Aadhaar", False),
        ("10_TOLL", "10) Toll receipts (digital)", False),
    ]
    upload_summary, vehicle_count = render_upload_sections(
        mov_doc_folder,
        MOV_SECTIONS,
        key_prefix="mov_up_pg",
        vehicle_section_code="06_VEHICLE_PHOTOS"
    )

    def cnt(code): return doc_count(os.path.join(mov_doc_folder, code))
    missing = []
    if cnt("01_MOV1_COPY") < 1: missing.append("MOV Copy")
    if cnt("03_DC_INVOICE") < 1: missing.append("DC/Invoice")
    if vehicle_count < MIN_VEHICLE_PHOTOS: missing.append(f"Vehicle Photos min {MIN_VEHICLE_PHOTOS}")
    docs_status = "Complete" if not missing else "Docs Pending"
    st.write(f"**Docs Status:** {docs_status}" + ("" if not missing else f" | Missing: {', '.join(missing)}"))

    st.markdown("### Upload Summary (MOV) – bottom table")
    st.dataframe(pd.DataFrame(upload_summary), use_container_width=True)

    if st.button("💾 Save MOV (Header + Items)", key="mov_save_pg"):
        if not st.session_state["mov_items_buffer"]:
            st.error("Add at least 1 item before saving.")
        elif not str(mov_no).strip():
            st.error("MOV No required.")
        else:
            hdr_row = {
                "mov_date": indian_date_str(mov_date),
                "mov_no": mov_no.strip(),
                "warehouse": warehouse,
                "project_code": str(project_code).strip(),
                "project_name": project_name.strip(),
                "purpose": purpose,
                "destination": destination.strip(),
                "docs_status": docs_status,
                "accounts_status": "Pending",
                "accounts_comments": "",
                "accounts_actioned_on": "",
                "total_amount": str(float(total_amount)),
            }
            mov_hdr = pd.concat([mov_hdr, pd.DataFrame([hdr_row])], ignore_index=True)
            save_csv(MOV_HDR_PATH, mov_hdr)

            rows = []
            for it in st.session_state["mov_items_buffer"]:
                rows.append({
                    "mov_no": mov_no.strip(),
                    "raw_material_code": it["raw_material_code"],
                    "qty": str(float(it["qty"])),
                    "rate_incl_gst": str(float(it["rate_incl_gst"])),
                    "line_amount": str(float(it["line_amount"])),
                })
            mov_itm = pd.concat([mov_itm, pd.DataFrame(rows)], ignore_index=True)
            save_csv(MOV_ITM_PATH, mov_itm)

            st.session_state["mov_items_buffer"] = []
            st.success("MOV saved. Sent to Accounts for approval.")

    st.markdown("### MOV Register (Header) – amounts formatted (Indian commas)")
    mov_hdr_view = mov_hdr.copy()
    mov_hdr_view["total_amount"] = mov_hdr_view["total_amount"].apply(lambda v: indian_number_format(v) if str(v).strip() else "")
    mov_hdr_view = apply_filters(mov_hdr_view, "mov_hdr_reg_pg")
    st.dataframe(mov_hdr_view, use_container_width=True)
    st.download_button("⬇️ Download MOV Header CSV", data=df_to_csv_bytes(mov_hdr), file_name="mov_header.csv", mime="text/csv", key="mov_hdr_dl_pg")

# ============================================================
# PAGE: HOTO
# ============================================================
elif page == "HOTO":
    st.subheader("HOTO (uploads + summary + warehouse + accounts)")

    hoto_hdr = load_csv(HOTO_HDR_PATH, HOTO_HDR_COLS)

    c1,c2,c3 = st.columns(3)
    with c1:
        hoto_date = st.date_input("HOTO Date", value=date.today(), key="hoto_date_pg")
    with c2:
        hoto_no = st.text_input("HOTO No", key="hoto_no_pg")
    with c3:
        warehouse = st.selectbox("Warehouse", options=WAREHOUSES, key="hoto_wh_pg")

    c4,c5,c6 = st.columns(3)
    with c4:
        linked_mov_no = st.text_input("Linked MOV No", key="hoto_mov_pg")
    with c5:
        project_code = st.selectbox("Project code (optional)", options=[""] + project_codes if project_codes else [""], key="hoto_proj_pg")
    with c6:
        project_name = st.text_input("Project name", key="hoto_project_name_pg")

    c7,c8,c9 = st.columns(3)
    with c7:
        client_name = st.text_input("Client name", key="hoto_client_pg")
    with c8:
        receiver_name = st.text_input("Receiver name", key="hoto_receiver_pg")
    with c9:
        receiver_mobile = st.text_input("Receiver mobile", key="hoto_mobile_pg")

    remarks = st.text_area("Remarks", height=80, key="hoto_remarks_pg")

    st.markdown("### HOTO Uploads (with summary at bottom)")
    hoto_doc_folder = get_doc_folder("HOTO", hoto_no or "TEMP")

    HOTO_SECTIONS = [
        ("01_SIGNED_HOTO", "1) Signed / stamped HOTO", False),
        ("02_SITE_PHOTOS", "2) Geo-tagged site photos", True),
        ("03_UNLOADING_PHOTOS", "3) Unloading photos (min 2 front+back)", True),
        ("04_MATERIAL_PHOTOS", "4) Material photos at destination", True),
        ("05_OTHER", "5) Other supporting docs", False),
    ]
    upload_summary, unloading_count = render_upload_sections(
        hoto_doc_folder,
        HOTO_SECTIONS,
        key_prefix="hoto_up_pg",
        vehicle_section_code="03_UNLOADING_PHOTOS"
    )

    def cnt(code): return doc_count(os.path.join(hoto_doc_folder, code))
    missing = []
    if cnt("01_SIGNED_HOTO") < 1: missing.append("Signed HOTO")
    if unloading_count < MIN_VEHICLE_PHOTOS: missing.append(f"Unloading photos min {MIN_VEHICLE_PHOTOS}")
    docs_status = "Complete" if not missing else "Docs Pending"
    st.write(f"**Docs Status:** {docs_status}" + ("" if not missing else f" | Missing: {', '.join(missing)}"))

    st.markdown("### Upload Summary (HOTO) – bottom table")
    st.dataframe(pd.DataFrame(upload_summary), use_container_width=True)

    if st.button("💾 Save HOTO", key="hoto_save_pg"):
        if not (hoto_no or "").strip():
            st.error("HOTO No required.")
        else:
            hdr_row = {
                "hoto_date": indian_date_str(hoto_date),
                "hoto_no": hoto_no.strip(),
                "warehouse": warehouse,
                "linked_mov_no": linked_mov_no.strip(),
                "project_code": str(project_code).strip(),
                "project_name": project_name.strip(),
                "client_name": client_name.strip(),
                "receiver_name": receiver_name.strip(),
                "receiver_mobile": receiver_mobile.strip(),
                "docs_status": docs_status,
                "accounts_status": "Pending",
                "accounts_comments": "",
                "accounts_actioned_on": "",
                "remarks": remarks.strip(),
            }
            hoto_hdr = pd.concat([hoto_hdr, pd.DataFrame([hdr_row])], ignore_index=True)
            save_csv(HOTO_HDR_PATH, hoto_hdr)
            st.success("HOTO saved. Sent to Accounts for approval.")

    st.markdown("### HOTO Register (Header)")
    hoto_view = apply_filters(hoto_hdr, "hoto_hdr_reg_pg")
    st.dataframe(hoto_view, use_container_width=True)
    st.download_button("⬇️ Download HOTO Header CSV", data=df_to_csv_bytes(hoto_hdr), file_name="hoto_header.csv", mime="text/csv", key="hoto_hdr_dl_pg")

# ============================================================
# PAGE: ACCOUNTS – APPROVALS + OPEN DETAILS + OPEN ATTACHMENTS
# ============================================================
elif page == "Accounts – Approvals":
    st.subheader("Accounts – Approvals (Open record + view particulars + view attachments)")

    sub = st.tabs(["MRV", "MOV", "HOTO"])

    # ---------------- MRV
    with sub[0]:
        mrv_hdr = load_csv(MRV_HDR_PATH, MRV_HDR_COLS)
        mrv_itm = load_csv(MRV_ITM_PATH, MRV_ITM_COLS)

        if mrv_hdr.empty:
            st.info("No MRV records.")
        else:
            view = mrv_hdr.copy()
            view["total_amount"] = view["total_amount"].apply(lambda v: indian_number_format(v) if str(v).strip() else "")
            view = apply_filters(view, "acc_mrv_pg")
            st.dataframe(view, use_container_width=True)

            pick = st.selectbox("Select MRV No to open", options=mrv_hdr["mrv_no"].tolist(), key="acc_mrv_pick_pg")
            rec = mrv_hdr[mrv_hdr["mrv_no"] == pick].iloc[0].to_dict()

            st.markdown("### MRV Details (Header)")
            st.json({
                "MRV Date": rec.get("mrv_date",""),
                "MRV No": rec.get("mrv_no",""),
                "Warehouse": rec.get("warehouse",""),
                "Supplier": rec.get("supplier",""),
                "Project Code": rec.get("project_code",""),
                "Invoice No": rec.get("invoice_no",""),
                "Docs Status": rec.get("docs_status",""),
                "Accounts Status": rec.get("accounts_status",""),
                "Accounts Comments": rec.get("accounts_comments",""),
                "Accounts Actioned On": rec.get("accounts_actioned_on",""),
                "Total Amount": indian_number_format(rec.get("total_amount") or 0),
            })

            st.markdown("### MRV Items (Particulars)")
            items = mrv_itm[mrv_itm["mrv_no"] == pick].copy()
            if items.empty:
                st.info("No items found.")
            else:
                items["qty"] = items["qty"].apply(trim_qty)
                items["rate_incl_gst"] = items["rate_incl_gst"].apply(indian_number_format)
                items["line_amount"] = items["line_amount"].apply(indian_number_format)
                st.dataframe(items, use_container_width=True)

            st.markdown("### MRV Attachments (Open / Download)")
            folder = get_doc_folder("MRV", pick)
            zbytes = zip_folder_to_bytes(folder)
            st.download_button(
                "⬇️ Download MRV Document Bunch (ZIP)",
                data=zbytes,
                file_name=f"{sanitize(pick)}_MRV_BUNCH.zip",
                mime="application/zip",
                key="acc_mrv_zip_pg",
            )
            render_file_browser(folder, key_prefix="acc_mrv_files_pg", show_images=True)

            st.markdown("### Accounts Action")
            action = st.radio("Action", ["Approve","Send Back"], horizontal=True, key="acc_mrv_action_pg")
            comments = st.text_area("Comments (mandatory for Send Back)", key="acc_mrv_comments_pg", height=90)

            if st.button("Submit MRV Action", key="acc_mrv_submit_pg"):
                idx = mrv_hdr.index[mrv_hdr["mrv_no"] == pick].tolist()
                if not idx:
                    st.error("MRV not found.")
                else:
                    i = idx[0]
                    if action == "Send Back" and not comments.strip():
                        st.error("Comments are mandatory for Send Back.")
                    else:
                        mrv_hdr.at[i, "accounts_status"] = "Approved" if action == "Approve" else "Sent Back"
                        mrv_hdr.at[i, "accounts_comments"] = comments.strip()
                        mrv_hdr.at[i, "accounts_actioned_on"] = indian_date_str(date.today())
                        save_csv(MRV_HDR_PATH, mrv_hdr)
                        st.success("MRV updated.")

    # ---------------- MOV
    with sub[1]:
        mov_hdr = load_csv(MOV_HDR_PATH, MOV_HDR_COLS)
        mov_itm = load_csv(MOV_ITM_PATH, MOV_ITM_COLS)

        if mov_hdr.empty:
            st.info("No MOV records.")
        else:
            view = mov_hdr.copy()
            view["total_amount"] = view["total_amount"].apply(lambda v: indian_number_format(v) if str(v).strip() else "")
            view = apply_filters(view, "acc_mov_pg")
            st.dataframe(view, use_container_width=True)

            pick = st.selectbox("Select MOV No to open", options=mov_hdr["mov_no"].tolist(), key="acc_mov_pick_pg")
            rec = mov_hdr[mov_hdr["mov_no"] == pick].iloc[0].to_dict()

            st.markdown("### MOV Details (Header)")
            st.json({
                "MOV Date": rec.get("mov_date",""),
                "MOV No": rec.get("mov_no",""),
                "Warehouse": rec.get("warehouse",""),
                "Project Code": rec.get("project_code",""),
                "Project Name": rec.get("project_name",""),
                "Purpose": rec.get("purpose",""),
                "Destination": rec.get("destination",""),
                "Docs Status": rec.get("docs_status",""),
                "Accounts Status": rec.get("accounts_status",""),
                "Accounts Comments": rec.get("accounts_comments",""),
                "Accounts Actioned On": rec.get("accounts_actioned_on",""),
                "Total Amount": indian_number_format(rec.get("total_amount") or 0),
            })

            st.markdown("### MOV Items (Particulars)")
            items = mov_itm[mov_itm["mov_no"] == pick].copy()
            if items.empty:
                st.info("No items found.")
            else:
                items["qty"] = items["qty"].apply(trim_qty)
                items["rate_incl_gst"] = items["rate_incl_gst"].apply(indian_number_format)
                items["line_amount"] = items["line_amount"].apply(indian_number_format)
                st.dataframe(items, use_container_width=True)

            st.markdown("### MOV Attachments (Open / Download)")
            folder = get_doc_folder("MOV", pick)
            zbytes = zip_folder_to_bytes(folder)
            st.download_button(
                "⬇️ Download MOV Document Bunch (ZIP)",
                data=zbytes,
                file_name=f"{sanitize(pick)}_MOV_BUNCH.zip",
                mime="application/zip",
                key="acc_mov_zip_pg",
            )
            render_file_browser(folder, key_prefix="acc_mov_files_pg", show_images=True)

            st.markdown("### Accounts Action")
            action = st.radio("Action", ["Approve","Send Back"], horizontal=True, key="acc_mov_action_pg")
            comments = st.text_area("Comments (mandatory for Send Back)", key="acc_mov_comments_pg", height=90)

            if st.button("Submit MOV Action", key="acc_mov_submit_pg"):
                idx = mov_hdr.index[mov_hdr["mov_no"] == pick].tolist()
                if not idx:
                    st.error("MOV not found.")
                else:
                    i = idx[0]
                    if action == "Send Back" and not comments.strip():
                        st.error("Comments are mandatory for Send Back.")
                    else:
                        mov_hdr.at[i, "accounts_status"] = "Approved" if action == "Approve" else "Sent Back"
                        mov_hdr.at[i, "accounts_comments"] = comments.strip()
                        mov_hdr.at[i, "accounts_actioned_on"] = indian_date_str(date.today())
                        save_csv(MOV_HDR_PATH, mov_hdr)
                        st.success("MOV updated.")

    # ---------------- HOTO
    with sub[2]:
        hoto_hdr = load_csv(HOTO_HDR_PATH, HOTO_HDR_COLS)
        if hoto_hdr.empty:
            st.info("No HOTO records.")
        else:
            view = apply_filters(hoto_hdr, "acc_hoto_pg")
            st.dataframe(view, use_container_width=True)

            pick = st.selectbox("Select HOTO No to open", options=hoto_hdr["hoto_no"].tolist(), key="acc_hoto_pick_pg")
            rec = hoto_hdr[hoto_hdr["hoto_no"] == pick].iloc[0].to_dict()

            st.markdown("### HOTO Details (Header)")
            st.json({
                "HOTO Date": rec.get("hoto_date",""),
                "HOTO No": rec.get("hoto_no",""),
                "Warehouse": rec.get("warehouse",""),
                "Linked MOV No": rec.get("linked_mov_no",""),
                "Project Code": rec.get("project_code",""),
                "Project Name": rec.get("project_name",""),
                "Client Name": rec.get("client_name",""),
                "Receiver Name": rec.get("receiver_name",""),
                "Receiver Mobile": rec.get("receiver_mobile",""),
                "Docs Status": rec.get("docs_status",""),
                "Accounts Status": rec.get("accounts_status",""),
                "Accounts Comments": rec.get("accounts_comments",""),
                "Accounts Actioned On": rec.get("accounts_actioned_on",""),
                "Remarks": rec.get("remarks",""),
            })

            st.markdown("### HOTO Attachments (Open / Download)")
            folder = get_doc_folder("HOTO", pick)
            zbytes = zip_folder_to_bytes(folder)
            st.download_button(
                "⬇️ Download HOTO Document Bunch (ZIP)",
                data=zbytes,
                file_name=f"{sanitize(pick)}_HOTO_BUNCH.zip",
                mime="application/zip",
                key="acc_hoto_zip_pg",
            )
            render_file_browser(folder, key_prefix="acc_hoto_files_pg", show_images=True)

            st.markdown("### Accounts Action")
            action = st.radio("Action", ["Approve","Send Back"], horizontal=True, key="acc_hoto_action_pg")
            comments = st.text_area("Comments (mandatory for Send Back)", key="acc_hoto_comments_pg", height=90)

            if st.button("Submit HOTO Action", key="acc_hoto_submit_pg"):
                idx = hoto_hdr.index[hoto_hdr["hoto_no"] == pick].tolist()
                if not idx:
                    st.error("HOTO not found.")
                else:
                    i = idx[0]
                    if action == "Send Back" and not comments.strip():
                        st.error("Comments are mandatory for Send Back.")
                    else:
                        hoto_hdr.at[i, "accounts_status"] = "Approved" if action == "Approve" else "Sent Back"
                        hoto_hdr.at[i, "accounts_comments"] = comments.strip()
                        hoto_hdr.at[i, "accounts_actioned_on"] = indian_date_str(date.today())
                        save_csv(HOTO_HDR_PATH, hoto_hdr)
                        st.success("HOTO updated.")

# ============================================================
# PAGE: REPORTS (Closing + Ledger + Ageing + Pivot Builder)
# ============================================================
elif page == "Reports":
    st.subheader("Reports (pivot-like crunch + ageing + ledger + closing stock)")

    mrv_hdr = load_csv(MRV_HDR_PATH, MRV_HDR_COLS)
    mrv_itm = load_csv(MRV_ITM_PATH, MRV_ITM_COLS)
    mov_hdr = load_csv(MOV_HDR_PATH, MOV_HDR_COLS)
    mov_itm = load_csv(MOV_ITM_PATH, MOV_ITM_COLS)

    # numeric conversions for calculations
    if not mrv_itm.empty:
        mrv_itm["qty"] = pd.to_numeric(mrv_itm["qty"], errors="coerce").fillna(0.0)
        mrv_itm["line_amount"] = pd.to_numeric(mrv_itm["line_amount"], errors="coerce").fillna(0.0)
    if not mov_itm.empty:
        mov_itm["qty"] = pd.to_numeric(mov_itm["qty"], errors="coerce").fillna(0.0)
        mov_itm["line_amount"] = pd.to_numeric(mov_itm["line_amount"], errors="coerce").fillna(0.0)

    wh = st.selectbox("Warehouse filter", options=["(All)"] + WAREHOUSES, key="rpt_wh_pg")

    # ---------------- A) Closing Stock
    st.markdown("## A) Closing Stock (RM-wise) = Inward − Outward")

    if wh != "(All)":
        mrv_hdr_f = mrv_hdr[mrv_hdr["warehouse"] == wh].copy()
        mov_hdr_f = mov_hdr[mov_hdr["warehouse"] == wh].copy()
    else:
        mrv_hdr_f = mrv_hdr.copy()
        mov_hdr_f = mov_hdr.copy()

    mrv_valid = set(mrv_hdr_f["mrv_no"].astype(str).tolist())
    mov_valid = set(mov_hdr_f["mov_no"].astype(str).tolist())

    mrv_itm_f = mrv_itm[mrv_itm["mrv_no"].astype(str).isin(mrv_valid)].copy()
    mov_itm_f = mov_itm[mov_itm["mov_no"].astype(str).isin(mov_valid)].copy()

    if not mrv_itm_f.empty:
        inw = mrv_itm_f.groupby("raw_material_code")["qty"].sum().reset_index().rename(columns={"qty":"inward_qty"})
    else:
        inw = pd.DataFrame(columns=["raw_material_code","inward_qty"])
    if not mov_itm_f.empty:
        outw = mov_itm_f.groupby("raw_material_code")["qty"].sum().reset_index().rename(columns={"qty":"outward_qty"})
    else:
        outw = pd.DataFrame(columns=["raw_material_code","outward_qty"])

    stock = pd.merge(inw, outw, on="raw_material_code", how="outer").fillna(0.0)
    stock["closing_qty"] = stock["inward_qty"] - stock["outward_qty"]

    stock_disp = stock.copy()
    stock_disp["inward_qty"] = stock_disp["inward_qty"].apply(trim_qty)
    stock_disp["outward_qty"] = stock_disp["outward_qty"].apply(trim_qty)
    stock_disp["closing_qty"] = stock_disp["closing_qty"].apply(trim_qty)

    stock_disp = apply_filters(stock_disp, "rpt_stock_pg")
    st.dataframe(stock_disp, use_container_width=True)
    st.download_button("⬇️ Download Closing Stock CSV", data=df_to_csv_bytes(stock), file_name="closing_stock.csv", mime="text/csv", key="dl_closing_stock_pg")

    # Exceptions
    st.markdown("### Exceptions (Negative closing)")
    neg = stock[stock["closing_qty"] < 0].copy()
    if neg.empty:
        st.info("No negative stock exceptions.")
    else:
        neg_disp = neg.copy()
        neg_disp["inward_qty"] = neg_disp["inward_qty"].apply(trim_qty)
        neg_disp["outward_qty"] = neg_disp["outward_qty"].apply(trim_qty)
        neg_disp["closing_qty"] = neg_disp["closing_qty"].apply(trim_qty)
        st.dataframe(neg_disp, use_container_width=True)
        st.download_button("⬇️ Download Negative Stock CSV", data=df_to_csv_bytes(neg), file_name="negative_stock.csv", mime="text/csv", key="dl_neg_stock_pg")

    # ---------------- B) MOV Dispatch (Project-wise)
    st.markdown("## B) MOV Dispatch Report (Project-wise)")
    mov_view = mov_hdr_f.copy()
    if mov_view.empty:
        st.info("No MOV data.")
    else:
        mov_view["total_amount"] = mov_view["total_amount"].apply(lambda v: indian_number_format(v) if str(v).strip() else "")
        mov_view = apply_filters(mov_view, "rpt_mov_proj_pg")
        st.dataframe(mov_view, use_container_width=True)
        st.download_button("⬇️ Download MOV Project Report CSV", data=df_to_csv_bytes(mov_hdr_f), file_name="mov_project_dispatch.csv", mime="text/csv", key="dl_mov_proj_pg")

    # ---------------- C) Stock Ledger (Running)
    st.markdown("## C) Stock Ledger (Running balance)")
    tx = build_transactions(mrv_hdr, mrv_itm, mov_hdr, mov_itm)
    if tx.empty:
        st.info("No transactions found.")
    else:
        if wh != "(All)":
            tx_f = tx[tx["warehouse"] == wh].copy()
        else:
            tx_f = tx.copy()

        rm_list = sorted([r for r in tx_f["rm"].dropna().astype(str).unique().tolist() if r.strip()])
        rm_pick = st.selectbox("RM Code", options=["(All)"] + rm_list, key="ledger_rm_pg")

        tx_f = tx_f.sort_values(["date_dt","type","doc_no"], na_position="last")
        if rm_pick != "(All)":
            tx_f = tx_f[tx_f["rm"] == rm_pick].copy()

        # Running balance per RM
        led_rows = []
        for rm, g in tx_f.groupby("rm"):
            bal = 0.0
            for _, r in g.iterrows():
                bal += float(r["qty_in"] or 0) - float(r["qty_out"] or 0)
                led_rows.append({
                    "rm": rm,
                    "date": r["date"],
                    "type": r["type"],
                    "doc_no": r["doc_no"],
                    "warehouse": r["warehouse"],
                    "project_code": r["project_code"],
                    "supplier": r["supplier"],
                    "purpose": r["purpose"],
                    "qty_in": r["qty_in"],
                    "qty_out": r["qty_out"],
                    "running_balance": bal,
                })
        ledger = pd.DataFrame(led_rows)
        if ledger.empty:
            st.info("No ledger rows for selection.")
        else:
            disp = ledger.copy()
            disp["qty_in"] = disp["qty_in"].apply(trim_qty)
            disp["qty_out"] = disp["qty_out"].apply(trim_qty)
            disp["running_balance"] = disp["running_balance"].apply(trim_qty)
            disp = apply_filters(disp, "rpt_ledger_pg")
            st.dataframe(disp, use_container_width=True)
            st.download_button("⬇️ Download Stock Ledger CSV", data=df_to_csv_bytes(ledger), file_name="stock_ledger.csv", mime="text/csv", key="dl_ledger_pg")

    # ---------------- D) Ageing (FIFO approx)
    st.markdown("## D) Inventory Ageing (FIFO approx on remaining stock)")
    as_on = st.date_input("Ageing as on date", value=date.today(), key="age_as_on_pg")
    if tx.empty:
        st.info("No transactions for ageing.")
    else:
        detail, buckets = fifo_ageing(tx, wh_filter=wh, as_on=as_on)
        if buckets is None or (isinstance(buckets, pd.DataFrame) and buckets.empty):
            st.info("No remaining lots found for ageing.")
        else:
            st.markdown("### Age Buckets (RM-wise)")
            buckets = apply_filters(buckets, "rpt_age_bucket_pg")
            st.dataframe(buckets, use_container_width=True)
            st.download_button("⬇️ Download Age Buckets CSV", data=df_to_csv_bytes(buckets), file_name="age_buckets.csv", mime="text/csv", key="dl_age_bucket_pg")

            st.markdown("### Lot Detail (Remaining lots)")
            if detail.empty:
                st.info("No lot detail.")
            else:
                detail2 = apply_filters(detail, "rpt_age_detail_pg")
                st.dataframe(detail2, use_container_width=True)
                st.download_button("⬇️ Download Age Detail CSV", data=df_to_csv_bytes(detail), file_name="age_detail.csv", mime="text/csv", key="dl_age_detail_pg")

    # ---------------- E) Pivot Builder (Excel-like crunch)
    st.markdown("## E) Pivot Builder (Excel-like crunch)")
    if tx.empty:
        st.info("No transactions for pivot.")
    else:
        base = tx.copy()
        if wh != "(All)":
            base = base[base["warehouse"] == wh].copy()

        # Add month for pivoting
        base["month"] = base["date_dt"].apply(lambda d: d.strftime("%b-%Y") if d else "")
        base["qty_net"] = base["qty_in"] - base["qty_out"]

        cols = ["type","date","month","warehouse","doc_no","project_code","supplier","purpose","destination","rm","qty_in","qty_out","qty_net","amount","docs_status","accounts_status"]
        base = base[cols].copy()

        st.caption("Choose Rows / Columns / Values like a pivot table. Export the result.")

        row_opts = ["warehouse","project_code","rm","type","purpose","supplier","month","docs_status","accounts_status"]
        col_opts = ["(None)"] + ["type","purpose","month","warehouse","docs_status","accounts_status"]
        val_opts = ["qty_in","qty_out","qty_net","amount"]

        rows_sel = st.multiselect("Rows", options=row_opts, default=["rm"], key="pv_rows_pg")
        col_sel = st.selectbox("Columns", options=col_opts, index=0, key="pv_cols_pg")
        val_sel = st.selectbox("Values", options=val_opts, index=2, key="pv_vals_pg")
        agg_sel = st.selectbox("Aggregation", options=["sum","count"], index=0, key="pv_agg_pg")

        if not rows_sel:
            st.warning("Select at least one Row field.")
        else:
            index = rows_sel
            columns = None if col_sel == "(None)" else col_sel
            values = val_sel

            try:
                pv = pd.pivot_table(
                    base,
                    index=index,
                    columns=columns,
                    values=values,
                    aggfunc="sum" if agg_sel == "sum" else "count",
                    fill_value=0,
                    margins=True,
                    margins_name="Grand Total",
                )
                pv_out = pv.reset_index()
                # Format numeric for display
                disp = pv_out.copy()
                for c in disp.columns:
                    if c in index:
                        continue
                    # format numeric columns
                    try:
                        disp[c] = disp[c].apply(lambda x: indian_number_format(x) if agg_sel=="sum" and values=="amount" else trim_qty(x))
                    except Exception:
                        pass

                disp = apply_filters(disp, "pv_out_pg")
                st.dataframe(disp, use_container_width=True)
                st.download_button("⬇️ Download Pivot CSV", data=df_to_csv_bytes(pv_out), file_name="pivot_report.csv", mime="text/csv", key="dl_pivot_pg")
            except Exception as e:
                st.error(f"Pivot error: {e}")

# ============================================================
# HOW TO RUN (for completeness)
# ============================================================
st.sidebar.markdown("---")
with st.sidebar.expander("Run Commands (CMD)", expanded=False):
    st.code(
        "cd C:\\Users\\Admin\\Desktop\\project_360_app\n"
        "python -m streamlit run app.py",
        language="bat"
    )
