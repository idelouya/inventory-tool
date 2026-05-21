import streamlit as st
import pandas as pd
import io
import re
import datetime
import warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

try:
    from rapidfuzz import fuzz
    HAS_RAPIDFUZZ = True
except Exception:
    HAS_RAPIDFUZZ = False

# ── Constants ──────────────────────────────────────────────────────────────────
TEMPLATE_SHEET   = "R-Series Inventory Template"
SKIP             = "-- Skip --"
FIXED            = "-- Type fixed value --"
YES_NO_FIELDS    = {"Discountable", "Taxable", "Serialized", "Archive"}
YES_NO_DEFAULTS  = {"Discountable": "Yes", "Taxable": "Yes", "Serialized": "No", "Archive": "No"}
SYSTEM_ID_FIELDS = {"System ID"}
ITEM_TYPE_FIELD  = "Item Type"
ITEM_TYPE_VALUES = ["Single", "Non-Inventory", "Box", "Assembly"]
PRICE_FIELDS     = {"Default Cost", "Default - Price", "MSRP", "Vendor Cost"}
QUANTITY_FIELDS  = {"Store 1 - Quantity on Hand", "Store 1 - Reorder Point", "Store 1 - Reorder Level"}
FIELD_NOTES      = {"Tax Class": "(blank = 'Item')"}


# ── Helpers ────────────────────────────────────────────────────────────────────
def make_timestamp():
    return datetime.datetime.now().strftime("%Y%m%d_%H%M")

def norm(s):
    return str(s).strip().lower()

def get_template_headers(file):
    df = pd.read_excel(file, sheet_name=TEMPLATE_SHEET, nrows=0)
    return list(df.columns.astype(str))

def get_sheet_names(file):
    try:
        return pd.ExcelFile(file).sheet_names
    except Exception:
        return []

def read_source(file, sheet_name=None):
    name = getattr(file, "name", "")
    if name.lower().endswith(".csv"):
        return pd.read_csv(file)
    return pd.read_excel(file, sheet_name=sheet_name if sheet_name is not None else 0)

def auto_match(template_headers, source_headers):
    lookup = {norm(h): h for h in source_headers}
    out = {}
    for th in template_headers:
        if th in SYSTEM_ID_FIELDS:
            out[th] = SKIP; continue
        if th in YES_NO_FIELDS:
            out[th] = YES_NO_DEFAULTS.get(th, SKIP); continue
        if th == ITEM_TYPE_FIELD:
            out[th] = "Single"; continue
        key = norm(th)
        if key in lookup:
            out[th] = lookup[key]; continue
        if HAS_RAPIDFUZZ and source_headers:
            best, score = None, -1
            for sh in source_headers:
                s = fuzz.token_sort_ratio(norm(th), norm(sh))
                if s > score: score, best = s, sh
            out[th] = best if score >= 80 else SKIP
        else:
            out[th] = SKIP
    return out

def clean_upc(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if isinstance(val, (int, float)):
        return str(int(val))
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s

def check_duplicates(df):
    upc_col = next((c for c in df.columns if norm(c) == "upc"), None)
    if upc_col is None:
        return False, 0
    count = int(df.duplicated(subset=[upc_col], keep="first").sum())
    return count > 0, count

def remove_duplicates(df):
    upc_col = next((c for c in df.columns if norm(c) == "upc"), None)
    if upc_col is None:
        return df
    return df.drop_duplicates(subset=[upc_col], keep="first").reset_index(drop=True)

def resolve(mapping, df, template_headers):
    n, out = len(df), {}
    for th in template_headers:
        if th not in mapping:
            continue
        mode, fixed = mapping[th]
        if th in SYSTEM_ID_FIELDS:
            out[th] = [None] * n; continue
        if mode == SKIP:
            continue
        if th in YES_NO_FIELDS or th == ITEM_TYPE_FIELD:
            out[th] = [mode] * n
        elif mode == FIXED:
            out[th] = [fixed] * n
        elif mode in df.columns:
            vals = list(df[mode].values)
            if th in {"UPC", "EAN"}:
                vals = [clean_upc(v) for v in vals]
            out[th] = vals
    return out

def apply_cost(df, pct):
    if pct and pct > 0 and "Default - Price" in df.columns:
        price = pd.to_numeric(df["Default - Price"], errors="coerce")
        df["Default Cost"] = (price * pct / 100).round(2)

def clean_price_fields(df):
    cleaned = []
    for col in PRICE_FIELDS:
        if col not in df.columns:
            continue
        def _strip(v):
            if v is None or (isinstance(v, float) and pd.isna(v)):
                return v
            return re.sub(r"[$€£¥,]", "", str(v)).strip()
        new_col = df[col].apply(_strip)
        if not new_col.astype(str).equals(df[col].astype(str)):
            df[col] = new_col
            cleaned.append(col)
    return cleaned

def validate_numeric_code(df, col, min_len, max_len):
    if col not in df.columns:
        return []
    issues = []
    for i, val in enumerate(df[col]):
        if val is None or (isinstance(val, float) and pd.isna(val)) or str(val).strip() == "":
            continue
        s = clean_upc(val) or ""
        if not s.isdigit():
            issues.append(f"Row {i+2}: '{s}' — non-numeric characters")
        elif min_len == max_len and len(s) != min_len:
            issues.append(f"Row {i+2}: '{s}' — must be exactly {min_len} digits (got {len(s)})")
        elif not (min_len <= len(s) <= max_len):
            issues.append(f"Row {i+2}: '{s}' — must be {min_len}-{max_len} digits (got {len(s)})")
    return issues

def validate_price_fields(df):
    issues = []
    for col in PRICE_FIELDS:
        if col not in df.columns:
            continue
        for i, val in enumerate(df[col]):
            if val is None or (isinstance(val, float) and pd.isna(val)) or str(val).strip() == "":
                continue
            s = str(val).strip()
            try:
                float(s)
                if "." in s and len(s.split(".")[1]) > 2:
                    issues.append(f"{col} Row {i+2}: '{s}' — more than 2 decimal places")
            except ValueError:
                issues.append(f"{col} Row {i+2}: '{s}' — not a valid number")
    return issues

def validate_quantity_fields(df):
    issues = []
    for col in QUANTITY_FIELDS:
        if col not in df.columns:
            continue
        for i, val in enumerate(df[col]):
            if val is None or (isinstance(val, float) and pd.isna(val)) or str(val).strip() == "":
                continue
            try:
                v = float(str(val).strip())
                if v < 0:
                    issues.append(f"{col} Row {i+2}: '{val}' — must be positive")
                elif v != int(v):
                    issues.append(f"{col} Row {i+2}: '{val}' — must be a whole number")
            except ValueError:
                issues.append(f"{col} Row {i+2}: '{val}' — not a valid number")
    return issues

def format_code_columns(ws):
    for cell in ws[1]:
        if cell.value in {"UPC", "EAN"}:
            col = cell.column
            for row in ws.iter_rows(min_row=2, min_col=col, max_col=col):
                for c in row:
                    if c.value is not None:
                        c.value = clean_upc(c.value) or c.value
                    c.number_format = "@"

def generate_excel(out_df, audit_df=None):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        out_df.to_excel(w, index=False, sheet_name=TEMPLATE_SHEET)
        format_code_columns(w.sheets[TEMPLATE_SHEET])
        if audit_df is not None:
            audit_df.to_excel(w, index=False, sheet_name="Mapping_Audit")
    return buf.getvalue()

def run_validations(df):
    all_issues = []
    for issues, label in [
        (validate_numeric_code(df, "UPC", 11, 18), "UPC"),
        (validate_numeric_code(df, "EAN", 13, 13), "EAN"),
        (validate_price_fields(df),                "Price / Cost"),
        (validate_quantity_fields(df),             "Quantities"),
    ]:
        if issues:
            all_issues.append((label, issues))
    return all_issues


# ── Mapping UI ─────────────────────────────────────────────────────────────────
def render_mapping(tab_key, template_headers, source_headers, auto):
    """Render the header mapping grid. Returns {th: (mode, fixed_value)}."""
    mapping = {}

    # Header bar
    st.markdown("""
    <div style="display:grid;grid-template-columns:2fr 2fr 2fr;gap:0;
        background:#1a3a6e;color:#fff;padding:8px 14px;
        border-radius:6px 6px 0 0;font-weight:700;font-size:13px;
        margin-bottom:0;">
        <div>Template Column</div>
        <div>Source / Option</div>
        <div>Fixed Value</div>
    </div>
    """, unsafe_allow_html=True)

    mstore = st.session_state.setdefault("mst", {})
    dirty  = st.session_state.setdefault("mst_dirty", set())
    is_dirty = tab_key in dirty   # copy was just applied to this tab

    for i, th in enumerate(template_headers):
        note = FIELD_NOTES.get(th, "")

        if th in SYSTEM_ID_FIELDS:
            current = "__system__"
        else:
            if th in YES_NO_FIELDS:
                options = [SKIP, "Yes", "No"]
            elif th == ITEM_TYPE_FIELD:
                options = [SKIP] + ITEM_TYPE_VALUES
            else:
                options = [SKIP, FIXED] + source_headers

            sk = f"{tab_key}_{th}"
            if sk not in mstore:
                default = auto.get(th, SKIP)
                mstore[sk] = default if default in options else SKIP
            current = mstore[sk]
            if current not in options:
                current = SKIP
                mstore[sk] = SKIP

        # Color scheme
        if th in SYSTEM_ID_FIELDS:
            bg, border, badge, badge_color = "#f3f4f6", "#9ca3af", "SYSTEM", "#6b7280"
        elif current == SKIP:
            bg  = "#ffffff" if i % 2 == 0 else "#f8fafc"
            border, badge, badge_color = "#e5e7eb", "SKIP", "#9ca3af"
        elif current == FIXED:
            bg, border, badge, badge_color = "#fff7ed", "#f97316", "FIXED", "#c2410c"
        else:
            bg, border, badge, badge_color = "#f0fdf4", "#22c55e", "✓ MAPPED", "#166534"

        note_html = f'<div style="font-size:11px;color:#888;font-style:italic;">{note}</div>' if note else ""
        label_html = (
            f'<div style="background:{bg};border-left:5px solid {border};'
            f'padding:8px 10px;min-height:42px;display:flex;flex-direction:column;justify-content:center;">'
            f'<div style="font-weight:600;font-size:13px;color:#1f2937;">{th}</div>'
            f'{note_html}'
            f'<div style="font-size:10px;font-weight:700;color:{badge_color};'
            f'margin-top:2px;letter-spacing:0.5px;">{badge}</div>'
            f'</div>'
        )

        c0, c1, c2 = st.columns([2, 2, 2])
        c0.markdown(label_html, unsafe_allow_html=True)

        if th in SYSTEM_ID_FIELDS:
            c1.markdown(
                '<div style="padding:10px 6px;color:#9ca3af;font-style:italic;font-size:13px;">'
                'Always blank — system-generated</div>',
                unsafe_allow_html=True
            )
            mapping[th] = ("__system__", "")
            st.markdown('<div style="border-bottom:1px solid #e5e7eb;margin:0;"></div>',
                        unsafe_allow_html=True)
            continue

        wid_key = f"wid_{tab_key}_{th}"
        # Push mstore → widget ONLY on first render or right after a copy
        if wid_key not in st.session_state or is_dirty:
            st.session_state[wid_key] = current

        mode = c1.selectbox(
            label=th, options=options,
            key=wid_key, label_visibility="collapsed"
        )

        # Sync widget → mstore so future reads see the user's choice
        mstore[f"{tab_key}_{th}"] = mode

        fixed = ""
        fix_sk = f"fix_{tab_key}_{th}"
        if mode == FIXED:
            fix_wid = f"fixwid_{tab_key}_{th}"
            if fix_wid not in st.session_state:
                st.session_state[fix_wid] = mstore.get(fix_sk, "")
            fixed = c2.text_input(
                label=f"fixed_{th}",
                key=fix_wid,
                label_visibility="collapsed",
                placeholder="type fixed value…"
            )
            mstore[fix_sk] = fixed

        mapping[th] = (mode, fixed)
        st.markdown('<div style="border-bottom:1px solid #e5e7eb;margin:0;"></div>',
                    unsafe_allow_html=True)

    dirty.discard(tab_key)   # copy sync done for this tab
    return mapping


def copy_mapping_from_first(tab_key, loaded, template_headers):
    """Copy mapping from source 0 to all others using mstore."""
    mstore = st.session_state.setdefault("mst", {})
    dirty  = st.session_state.setdefault("mst_dirty", set())
    copied, skipped = 0, 0
    for th in template_headers:
        if th in SYSTEM_ID_FIELDS:
            continue
        src_mode = mstore.get(f"{tab_key}_0_{th}", SKIP)
        src_fix  = mstore.get(f"fix_{tab_key}_0_{th}", "")
        for i in range(1, len(loaded)):
            other_cols = set(loaded[i]["df"].columns.astype(str))
            sk = f"{tab_key}_{i}_{th}"
            if th in YES_NO_FIELDS or th == ITEM_TYPE_FIELD:
                mstore[sk] = src_mode;  copied += 1
            elif src_mode in (SKIP, FIXED):
                mstore[sk] = src_mode
                mstore[f"fix_{tab_key}_{i}_{th}"] = src_fix
                if src_mode == FIXED: copied += 1
            elif src_mode in other_cols:
                mstore[sk] = src_mode;  copied += 1
            else:
                mstore[sk] = SKIP;  skipped += 1
            dirty.add(f"{tab_key}_{i}")   # mark this tab as needing a widget sync
    return copied, skipped


def show_validations(out_df):
    issues_found = run_validations(out_df)
    for label, issues in issues_found:
        with st.expander(f"⚠️ {label} — {len(issues)} issue(s)", expanded=True):
            for iss in issues[:10]:
                st.write(f"- {iss}")
            if len(issues) > 10:
                st.write(f"… and {len(issues)-10} more")


def download_button(out_df, audit_df, filename, fmt="XLSX"):
    base = re.sub(r"\.(xlsx|csv)$", "", filename, flags=re.IGNORECASE)
    if fmt == "CSV":
        fname = base + ".csv"
        data  = out_df.to_csv(index=False).encode("utf-8")
        mime  = "text/csv"
    else:
        fname = base + ".xlsx"
        data  = generate_excel(out_df, audit_df)
        mime  = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    st.download_button(
        label=f"⬇️ Download {fname}",
        data=data, file_name=fname, mime=mime, type="primary",
    )
    st.success(f"Ready — {len(out_df):,} rows.")
    if fmt == "CSV":
        has_upc = "UPC" in out_df.columns
        has_ean = "EAN" in out_df.columns
        if has_upc or has_ean:
            cols = " and ".join([c for c in ["UPC", "EAN"] if c in out_df.columns])
            st.warning(
                f"⚠️ CSV saved. The **{cols}** column(s) may appear in scientific notation "
                f"when opened in Excel. To fix: select the column(s) in Excel, "
                f"format them as **Text**, then re-enter the values."
            )


# ── Page setup ─────────────────────────────────────────────────────────────────
st.set_page_config(page_title="Inventory & Data Tools", layout="wide", page_icon="📦")

st.markdown("""
<style>
/* Bigger, bolder tabs */
.stTabs [data-baseweb="tab-list"] {
    gap: 6px;
    margin-bottom: 8px;
}
.stTabs [data-baseweb="tab"] {
    font-size: 17px !important;
    font-weight: 700 !important;
    padding: 18px 36px !important;
    border-radius: 10px 10px 0 0 !important;
    background-color: #e8edf5 !important;
    color: #333 !important;
    border: 1px solid #cdd4e0 !important;
    border-bottom: none !important;
}
.stTabs [aria-selected="true"] {
    background-color: #1a3a6e !important;
    color: #ffffff !important;
    border-color: #1a3a6e !important;
}
.stTabs [data-baseweb="tab"]:hover {
    background-color: #c8d4ea !important;
    color: #1a3a6e !important;
}
</style>
""", unsafe_allow_html=True)

st.title("📦 Inventory & Data Tools")

# ── Shared header ──────────────────────────────────────────────────────────────
with st.container(border=True):
    col1, col2, col3 = st.columns([3, 1, 2])
    with col1:
        tpl_file = st.file_uploader(
            "Template File  *(must contain sheet: R-Series Inventory Template)*",
            type=["xlsx", "xls"], key="tpl"
        )
    with col2:
        cost_pct = st.number_input(
            "Default Cost %", min_value=0.0, max_value=100.0, value=0.0, step=1.0,
            help="Default Cost = Price × %. Enter 0 to skip."
        )
    with col3:
        out_filename = st.text_input("Output filename",
                                     value=f"Inventory_Import_{make_timestamp()}")

template_headers = []
if tpl_file:
    try:
        template_headers = get_template_headers(tpl_file)
        st.success(f"Template loaded — {len(template_headers)} columns.")
    except Exception as e:
        st.error(f"Could not read template: {e}")

st.divider()

# ── Tabs ───────────────────────────────────────────────────────────────────────
tab_single, tab_files, tab_tabs, tab_splitter = st.tabs([
    "📄  Single File → Template",
    "📁  Multiple Source Files",
    "📑  Multiple Tabs (One Workbook)",
    "✂️  Column Splitter",
])


# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 — Single File → Template
# ══════════════════════════════════════════════════════════════════════════════
with tab_single:
    if not template_headers:
        st.warning("Upload a template file above to get started.")
        st.stop()

    src_file = st.file_uploader("Source file (Excel or CSV)",
                                type=["xlsx", "xls", "csv"], key="single_src")

    if src_file:
        sheet = None
        if not src_file.name.lower().endswith(".csv"):
            src_file.seek(0)
            sheets = get_sheet_names(src_file)
            if sheets:
                sheet = st.selectbox("Sheet", sheets, key="single_sheet")

        # Load / cache df
        cache_key = f"{src_file.name}_{sheet}"
        if st.session_state.get("single_cache_key") != cache_key:
            src_file.seek(0)
            try:
                df = read_source(src_file, sheet_name=sheet)
                has_dupes, dupe_count = check_duplicates(df)
                st.session_state["single_df"]        = df
                st.session_state["single_dupes"]     = (has_dupes, dupe_count)
                st.session_state["single_cache_key"] = cache_key
            except Exception as e:
                st.error(f"Could not load file: {e}")
                st.stop()

        df          = st.session_state["single_df"]
        has_dupes, dupe_count = st.session_state.get("single_dupes", (False, 0))

        if has_dupes:
            st.warning(f"⚠️ {dupe_count} duplicate UPC row(s) detected.")
            if st.button("Remove Duplicates (keep first occurrence)", key="single_rm"):
                st.session_state["single_df"]    = remove_duplicates(df)
                st.session_state["single_dupes"] = (False, 0)
                st.rerun()

        src_headers = list(df.columns.astype(str))
        st.info(f"Loaded: **{len(df):,} rows** | **{len(src_headers)} columns**")

        st.markdown("### Map Headers")
        auto    = auto_match(template_headers, src_headers)
        mapping = render_mapping("single", template_headers, src_headers, auto)

        st.divider()
        gcol1, gcol2 = st.columns([2, 1])
        single_fmt = gcol2.radio("Output format", ["XLSX", "CSV"],
                                 horizontal=True, key="single_fmt")
        if gcol1.button("⚡ Generate Import File", type="primary", key="single_gen"):
            out_df = pd.DataFrame(resolve(mapping, df, template_headers))
            apply_cost(out_df, cost_pct)
            cleaned = clean_price_fields(out_df)
            if cleaned:
                st.info(f"Currency symbols auto-stripped from: {', '.join(cleaned)}")
            show_validations(out_df)
            download_button(out_df, None, out_filename, single_fmt)


# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 — Multiple Source Files
# ══════════════════════════════════════════════════════════════════════════════
with tab_files:
    if not template_headers:
        st.warning("Upload a template file above to get started.")
        st.stop()

    src_files = st.file_uploader(
        "Source files — select multiple with Ctrl/Cmd+click",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True, key="multi_src"
    )

    if src_files:
        sheet_selections = {}
        for f in src_files:
            if not f.name.lower().endswith(".csv"):
                f.seek(0)
                sheets = get_sheet_names(f)
                if sheets:
                    sheet_selections[f.name] = st.selectbox(
                        f"Sheet — {f.name}", sheets, key=f"msheet_{f.name}"
                    )

        if st.button("Load Files + Build Mapping", key="files_load"):
            loaded = []
            for f in src_files:
                sheet = sheet_selections.get(f.name)
                try:
                    f.seek(0)
                    df = read_source(f, sheet_name=sheet)
                    has_dupes, dupe_count = check_duplicates(df)
                    if has_dupes:
                        st.warning(f"⚠️ {f.name}: {dupe_count} duplicate UPC row(s) — removed.")
                        df = remove_duplicates(df)
                    label = f.name if not sheet else f"{f.name} [{sheet}]"
                    loaded.append({"label": label, "df": df,
                                   "file": f.name, "sheet": sheet or ""})
                except Exception as e:
                    st.error(f"Error loading {f.name}: {e}")
            st.session_state["files_loaded"] = loaded

        if "files_loaded" in st.session_state:
            loaded = st.session_state["files_loaded"]

            # Apply copy BEFORE widgets are rendered
            if st.session_state.pop("files_do_copy", False):
                copied, skipped = copy_mapping_from_first("files", loaded, template_headers)
                st.session_state["files_copy_msg"] = f"✅ Copied: {copied} applied, {skipped} missing → Skip."
            if "files_copy_msg" in st.session_state:
                st.success(st.session_state.pop("files_copy_msg"))

            # Copy button — just sets flag and reruns
            if len(loaded) > 1:
                if st.button("📋 Copy mapping from 1st → all", key="files_copy"):
                    st.session_state["files_do_copy"] = True
                    st.rerun()

            file_tabs    = st.tabs([s["label"] for s in loaded])
            all_mappings = []

            for i, (ftab, src) in enumerate(zip(file_tabs, loaded)):
                with ftab:
                    src_headers = list(src["df"].columns.astype(str))
                    st.info(f"**{len(src['df']):,} rows** | **{len(src_headers)} columns**")
                    auto    = auto_match(template_headers, src_headers)
                    mapping = render_mapping(f"files_{i}", template_headers, src_headers, auto)
                    all_mappings.append(mapping)

            st.divider()
            gcol1, gcol2 = st.columns([2, 1])
            files_fmt = gcol2.radio("Output format", ["XLSX", "CSV"],
                                    horizontal=True, key="files_fmt")
            if gcol1.button("⚡ Generate Import File (from files)", type="primary", key="files_gen"):
                frames, audit = [], []
                for src, mapping in zip(loaded, all_mappings):
                    df     = src["df"]
                    out_df = pd.DataFrame(resolve(mapping, df, template_headers))
                    apply_cost(out_df, cost_pct)
                    out_df["__source_file"]  = src["file"]
                    out_df["__source_sheet"] = src["sheet"]
                    for th in template_headers:
                        mode, fixed = mapping.get(th, (SKIP, ""))
                        audit.append({"source": src["label"], "template_header": th,
                                      "mapped_to": mode, "fixed_value": fixed})
                    frames.append(out_df)

                final   = pd.concat(frames, ignore_index=True)
                cleaned = clean_price_fields(final)
                if cleaned:
                    st.info(f"Currency symbols auto-stripped from: {', '.join(cleaned)}")
                show_validations(final)
                download_button(final, pd.DataFrame(audit), out_filename, files_fmt)


# ══════════════════════════════════════════════════════════════════════════════
# TAB 3 — Multiple Tabs (One Workbook)
# ══════════════════════════════════════════════════════════════════════════════
with tab_tabs:
    if not template_headers:
        st.warning("Upload a template file above to get started.")
        st.stop()

    wb_file = st.file_uploader("Excel workbook", type=["xlsx", "xls"], key="tabs_wb")

    if wb_file:
        wb_file.seek(0)
        all_sheets = get_sheet_names(wb_file)

        if not all_sheets:
            st.error("No sheets found in this workbook.")
        else:
            selected = st.multiselect("Select sheets (2 or more)",
                                      all_sheets, default=all_sheets)

            if len(selected) < 2:
                st.warning("Select at least 2 sheets.")
            else:
                if st.button("Load Selected Tabs + Build Mapping", key="tabs_load"):
                    loaded = []
                    for sheet in selected:
                        try:
                            wb_file.seek(0)
                            df = read_source(wb_file, sheet_name=sheet)
                            has_dupes, dupe_count = check_duplicates(df)
                            if has_dupes:
                                st.warning(f"⚠️ Sheet '{sheet}': {dupe_count} duplicate(s) — removed.")
                                df = remove_duplicates(df)
                            loaded.append({
                                "label": f"{wb_file.name} [{sheet}]",
                                "df": df, "file": wb_file.name, "sheet": sheet
                            })
                        except Exception as e:
                            st.error(f"Error loading '{sheet}': {e}")
                    st.session_state["tabs_loaded"] = loaded

                if "tabs_loaded" in st.session_state:
                    loaded = st.session_state["tabs_loaded"]

                    # Apply copy BEFORE widgets are rendered
                    if st.session_state.pop("tabs_do_copy", False):
                        copied, skipped = copy_mapping_from_first("tabs", loaded, template_headers)
                        st.session_state["tabs_copy_msg"] = f"✅ Copied: {copied} applied, {skipped} missing → Skip."
                    if "tabs_copy_msg" in st.session_state:
                        st.success(st.session_state.pop("tabs_copy_msg"))

                    # Copy button — just sets flag and reruns
                    if len(loaded) > 1:
                        if st.button("📋 Copy mapping from 1st tab → all", key="tabs_copy"):
                            st.session_state["tabs_do_copy"] = True
                            st.rerun()

                    sheet_tabs   = st.tabs([s["label"] for s in loaded])
                    all_mappings = []

                    for i, (stab, src) in enumerate(zip(sheet_tabs, loaded)):
                        with stab:
                            src_headers = list(src["df"].columns.astype(str))
                            st.info(f"**{len(src['df']):,} rows** | **{len(src_headers)} columns**")
                            auto    = auto_match(template_headers, src_headers)
                            mapping = render_mapping(f"tabs_{i}", template_headers, src_headers, auto)
                            all_mappings.append(mapping)

                    st.divider()
                    gcol1, gcol2 = st.columns([2, 1])
                    tabs_fmt = gcol2.radio("Output format", ["XLSX", "CSV"],
                                          horizontal=True, key="tabs_fmt")
                    if gcol1.button("⚡ Generate Import File (from tabs)",
                                 type="primary", key="tabs_gen"):
                        frames, audit = [], []
                        for src, mapping in zip(loaded, all_mappings):
                            df     = src["df"]
                            out_df = pd.DataFrame(resolve(mapping, df, template_headers))
                            apply_cost(out_df, cost_pct)
                            out_df["__source_file"]  = src["file"]
                            out_df["__source_sheet"] = src["sheet"]
                            for th in template_headers:
                                mode, fixed = mapping.get(th, (SKIP, ""))
                                audit.append({"source": src["label"], "template_header": th,
                                              "mapped_to": mode, "fixed_value": fixed})
                            frames.append(out_df)

                        final   = pd.concat(frames, ignore_index=True)
                        cleaned = clean_price_fields(final)
                        if cleaned:
                            st.info(f"Currency symbols auto-stripped from: {', '.join(cleaned)}")
                        show_validations(final)
                        download_button(final, pd.DataFrame(audit), out_filename, tabs_fmt)


# ══════════════════════════════════════════════════════════════════════════════
# TAB 4 — Column Splitter
# ══════════════════════════════════════════════════════════════════════════════
with tab_splitter:
    st.caption("Split any column into multiple columns by a delimiter.")

    split_file = st.file_uploader("File (Excel or CSV)",
                                  type=["xlsx", "xls", "csv"], key="split_src")

    if split_file:
        split_sheet = None
        if not split_file.name.lower().endswith(".csv"):
            split_file.seek(0)
            sp_sheets = get_sheet_names(split_file)
            if sp_sheets:
                split_sheet = st.selectbox("Sheet", sp_sheets, key="split_sheet")

        try:
            split_file.seek(0)
            split_df = read_source(split_file, sheet_name=split_sheet)

            c1, c2 = st.columns([2, 1])
            split_col = c1.selectbox("Column to split",
                                     list(split_df.columns.astype(str)))
            delimiter = c2.text_input("Delimiter", value="/", max_chars=10)

            if split_col and delimiter:
                sdf = split_df[split_col].astype(str).str.split(delimiter, expand=True)
                sdf.columns = [f"{split_col}_part{i+1}" for i in range(sdf.shape[1])]

                st.markdown(
                    f"**Preview** — {sdf.shape[1]} new column(s): "
                    f"`{split_col}_part1` … `{split_col}_part{sdf.shape[1]}`"
                )
                preview = pd.concat([
                    split_df[[split_col]].head(10).reset_index(drop=True),
                    sdf.head(10).reset_index(drop=True)
                ], axis=1)
                st.dataframe(preview, use_container_width=True)

                if st.button("⚡ Generate Split File", type="primary", key="split_gen"):
                    col_idx = split_df.columns.get_loc(split_col)
                    result  = split_df.copy()
                    for c in reversed(list(sdf.columns)):
                        result.insert(col_idx + 1, c, sdf[c])

                    buf = io.BytesIO()
                    result.to_excel(buf, index=False)
                    fname = f"Split_Output_{make_timestamp()}.xlsx"
                    st.download_button(
                        label=f"⬇️ Download {fname}",
                        data=buf.getvalue(),
                        file_name=fname,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )
                    st.success(f"Ready — {len(result):,} rows, {sdf.shape[1]} new column(s).")

        except Exception as e:
            st.error(f"Error: {e}")
