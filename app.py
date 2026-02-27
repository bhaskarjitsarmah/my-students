"""
My Students — Search & Directory App
======================================
Place your zip file at  data/students.zip  (or configure the path in the sidebar).
The app reads every Excel file (all sheets) inside the zip and merges them
into one searchable table.
"""

import pathlib
import sys

import pandas as pd
import streamlit as st

sys.path.insert(0, str(pathlib.Path(__file__).parent))
from utils.data_loader import (
    load_zip,
    get_text_columns,
    get_numeric_columns,
    search_dataframe,
)

# ── page config ────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="My Students",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    .title { font-size:2rem; font-weight:700; color:#1E3A5F; }
    .subtitle { color:#555; font-size:0.95rem; margin-top:-10px; margin-bottom:20px; }
    .stat-card {
        background: white;
        border-radius: 10px;
        padding: 16px 20px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.08);
        border-left: 5px solid;
        text-align: center;
    }
    .stat-number { font-size: 2rem; font-weight: 700; }
    .stat-label  { font-size: 0.85rem; color: #666; margin-top: 2px; }
    .profile-card {
        background: #f8f9fa;
        border-radius: 10px;
        padding: 20px;
        border: 1px solid #dee2e6;
    }
    .field-label { font-size:0.8rem; color:#888; text-transform:uppercase; letter-spacing:0.05em; }
    .field-value { font-size:1rem; color:#222; font-weight:500; margin-bottom:12px; }
    .badge {
        display:inline-block; padding:3px 10px; border-radius:12px;
        font-size:0.8rem; font-weight:600; margin:2px;
    }
    div[data-testid="stSidebarContent"] { background:#f4f6f8; }
</style>
""", unsafe_allow_html=True)


# ── sidebar — configuration ────────────────────────────────────────────────

st.sidebar.markdown("## 🎓 My Students")
st.sidebar.markdown("---")

# Auto-detect the zip file in the data/ folder
_data_dir = pathlib.Path(__file__).parent / "data"
_zips = sorted(_data_dir.glob("*.zip")) if _data_dir.exists() else []
DEFAULT_ZIP = _zips[0] if _zips else _data_dir / "students.zip"
zip_path_input = st.sidebar.text_input(
    "Zip file path",
    value=str(DEFAULT_ZIP),
    help="Absolute or relative path to your zip file containing Excel sheets.",
)
zip_path = pathlib.Path(zip_path_input)

st.sidebar.markdown("---")
st.sidebar.markdown("### 🔍 Search Settings")

search_scope_all = st.sidebar.checkbox("Search across ALL columns", value=True)

st.sidebar.markdown("---")
st.sidebar.markdown("### 📊 Display")
rows_per_page = st.sidebar.select_slider("Rows per page", options=[10, 25, 50, 100], value=25)


# ── load data ──────────────────────────────────────────────────────────────

@st.cache_data(show_spinner="Reading Excel files from zip…")
def get_data(path: str) -> pd.DataFrame:
    return load_zip(path)


if not zip_path.exists():
    st.markdown('<div class="title">🎓 My Students</div>', unsafe_allow_html=True)
    st.warning(
        f"**No zip file found at:** `{zip_path}`\n\n"
        "Place your zip file there or update the path in the sidebar.\n\n"
        "**Expected zip structure:**\n"
        "```\n"
        "students.zip\n"
        "├── Batch_2020/\n"
        "│   ├── ClassA.xlsx\n"
        "│   └── ClassB.xlsx\n"
        "├── Batch_2021/\n"
        "│   └── ...\n"
        "```\n"
        "Each Excel file can have multiple sheets — all will be merged automatically."
    )
    st.stop()

df_all = get_data(str(zip_path))

if "_error" in df_all.columns:
    st.error(df_all["_error"].iloc[0])
    st.stop()

text_cols    = get_text_columns(df_all)
numeric_cols = get_numeric_columns(df_all)


# ── header ─────────────────────────────────────────────────────────────────

st.markdown('<div class="title">🎓 My Students</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle">Search, filter and browse your student directory</div>',
            unsafe_allow_html=True)


# ── stats row ─────────────────────────────────────────────────────────────

c1, c2, c3, c4 = st.columns(4)
stats = [
    (c1, len(df_all), "Total Learners", "#2196F3"),
    (c2, df_all["_program"].nunique(), "Programs", "#4CAF50"),
    (c3, df_all["_source_file"].nunique(), "Excel Files", "#FF9800"),
    (c4, len(df_all.columns) - 3, "Data Columns", "#9C27B0"),
]
for col, num, label, color in stats:
    with col:
        st.markdown(f"""
        <div class="stat-card" style="border-color:{color}">
            <div class="stat-number" style="color:{color}">{num:,}</div>
            <div class="stat-label">{label}</div>
        </div>
        """, unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)


# ── search & filter bar ────────────────────────────────────────────────────

st.markdown("### 🔍 Search & Filter")

search_col, *filter_cols_ui = st.columns([2, 1, 1, 1])

with search_col:
    query = st.text_input(
        "Search students",
        placeholder="Type a name, roll number, company…",
        label_visibility="collapsed",
    )

# Detect useful filter columns — prefer ones with reasonable cardinality
def good_filter_col(col: str) -> bool:
    n_unique = df_all[col].nunique()
    return 1 < n_unique <= 80

filter_candidates = [c for c in text_cols if good_filter_col(c)]

# pick up to 3 filter columns for the UI
active_filters: dict[str, str] = {}
for i, fc in enumerate(filter_candidates[:3]):
    with filter_cols_ui[i] if i < len(filter_cols_ui) else st.columns(1)[0]:
        options = ["All"] + sorted(df_all[fc].dropna().astype(str).unique().tolist())
        chosen = st.selectbox(fc, options, label_visibility="visible")
        if chosen != "All":
            active_filters[fc] = chosen

# source file / sheet quick-filter in sidebar
st.sidebar.markdown("### 📁 Filter by Source")
all_programs = sorted(df_all["_program"].unique())
selected_programs = st.sidebar.multiselect("Program(s)", all_programs, default=all_programs)

all_files = sorted(df_all["_source_file"].unique())
selected_files = st.sidebar.multiselect("Excel file(s)", all_files, default=all_files)

all_sheets = sorted(df_all["_sheet"].unique())
selected_sheets = st.sidebar.multiselect("Sheet(s)", all_sheets, default=all_sheets)


# ── apply search + filters ─────────────────────────────────────────────────

df = df_all.copy()

# program / source file / sheet filter
df = df[
    df["_program"].isin(selected_programs) &
    df["_source_file"].isin(selected_files) &
    df["_sheet"].isin(selected_sheets)
]

# dropdown filters
for col, val in active_filters.items():
    df = df[df[col].astype(str) == val]

# text search
search_cols = None if search_scope_all else text_cols
df = search_dataframe(df, query, columns=search_cols)


# ── results count ──────────────────────────────────────────────────────────

total_results = len(df)
result_label = (
    f"**{total_results:,}** student{'s' if total_results != 1 else ''} found"
    + (f" for **\"{query}\"**" if query.strip() else "")
)
st.markdown(result_label)

if total_results == 0:
    st.info("No students match your search. Try a different query or adjust the filters.")
    st.stop()


# ── paginated results table ────────────────────────────────────────────────

# hide internal metadata columns in the main table
display_cols = [c for c in df.columns if c not in {"_source_file", "_sheet"}]
df_display = df[display_cols].reset_index(drop=True)

total_pages = max(1, (total_results + rows_per_page - 1) // rows_per_page)

col_pg_left, col_pg_mid, col_pg_right = st.columns([1, 2, 1])
with col_pg_mid:
    page = st.number_input("Page", min_value=1, max_value=total_pages,
                           value=1, step=1, label_visibility="collapsed")

start = (page - 1) * rows_per_page
end   = start + rows_per_page
page_df = df_display.iloc[start:end]

st.dataframe(page_df, use_container_width=True, hide_index=True)
st.caption(f"Page {page} of {total_pages} · showing rows {start+1}–{min(end, total_results)} of {total_results:,}")


# ── student profile viewer ────────────────────────────────────────────────

st.markdown("---")
st.markdown("### 👤 Student Profile Viewer")

# build a display name for the selectbox
def make_label(row: pd.Series) -> str:
    parts = []
    # try common name columns
    for c in ["Name", "name", "Student Name", "Full Name", "STUDENT NAME"]:
        if c in row and pd.notna(row[c]):
            parts.append(str(row[c]))
            break
    # try roll/ID columns
    for c in ["Roll No", "Roll Number", "ID", "Student ID", "Roll", "ROLL NO"]:
        if c in row and pd.notna(row[c]):
            parts.append(f"[{row[c]}]")
            break
    if not parts:
        # fallback: first non-null text value
        for c in display_cols:
            if pd.notna(row[c]):
                parts.append(str(row[c]))
                break
    return " — ".join(parts) if parts else f"Row {row.name}"


labels = df.reset_index(drop=True).apply(make_label, axis=1).tolist()
selected_label = st.selectbox(
    "Select a student to view full profile",
    options=labels,
    label_visibility="collapsed",
)

selected_idx = labels.index(selected_label)
student = df.reset_index(drop=True).iloc[selected_idx]

# render profile card
with st.container():
    st.markdown('<div class="profile-card">', unsafe_allow_html=True)

    # source badge
    src_file  = student.get("_source_file", "")
    src_sheet = student.get("_sheet", "")
    st.markdown(
        f'<span class="badge" style="background:#E3F2FD;color:#1565C0;">📁 {src_file}</span>'
        f'<span class="badge" style="background:#E8F5E9;color:#2E7D32;">📋 {src_sheet}</span>',
        unsafe_allow_html=True,
    )
    st.markdown("<br>", unsafe_allow_html=True)

    # render fields in a 3-column grid
    field_cols = [c for c in display_cols if pd.notna(student.get(c))]
    col_chunks = [field_cols[i::3] for i in range(3)]
    cols = st.columns(3)
    for col, chunk in zip(cols, col_chunks):
        with col:
            for field in chunk:
                val = student[field]
                st.markdown(
                    f'<div class="field-label">{field}</div>'
                    f'<div class="field-value">{val}</div>',
                    unsafe_allow_html=True,
                )

    st.markdown("</div>", unsafe_allow_html=True)

# download filtered results
st.markdown("---")
csv = df[display_cols].to_csv(index=False).encode("utf-8")
st.download_button(
    label="⬇️ Download filtered results as CSV",
    data=csv,
    file_name="students_filtered.csv",
    mime="text/csv",
)
