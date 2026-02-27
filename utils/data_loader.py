"""
Loads all student/learner data from a zip file.

Handles:
- Any folder nesting depth inside the zip
- Multiple Excel files per folder, multiple sheets per file
- Variable header row positions (scans first 10 rows)
- Poll/report sheets (skipped automatically)
- Inconsistent column names across files (normalised to canonical names)
- LIF question-response pivot format
- Program name extracted from the zip folder path
"""

import io
import re
import zipfile
import pathlib

import pandas as pd

# ── canonical column name mapping ──────────────────────────────────────────
# Keys are lowercase stripped versions of what might appear in the files.
COLUMN_MAP: dict[str, str] = {
    # Name
    "candidate name": "Name",
    "name": "Name",
    "student": "Name",
    "candidate": "Name",
    "user_name": "Name",
    "full name": "Name",
    "learner name": "Name",
    "participant name": "Name",
    # Company / Employer
    "company": "Company",
    "company name": "Company",
    "current employer": "Company",
    "employer": "Company",
    "organization": "Company",
    "organisation": "Company",
    # Industry
    "industry": "Industry",
    "sector": "Industry",
    # Designation / Role
    "designation": "Designation",
    "job title": "Designation",
    "role": "Designation",
    "title": "Designation",
    # Work experience
    "work exp": "Work Experience",
    "work ex": "Work Experience",
    "work x": "Work Experience",
    "wx": "Work Experience",
    "total years": "Work Experience",
    "lif work exp": "Work Experience",
    "lif wx": "Work Experience",
    "lif work exp.": "Work Experience",
    "work exp (in range)": "Work Experience",
    "work range": "Work Experience",
    "work\nexperience": "Work Experience",
    "work exp.1": "Work Experience (raw)",
    # Programming experience
    "prog exp": "Programming Experience",
    "prog ex": "Programming Experience",
    "programming exp": "Programming Experience",
    "programming experience": "Programming Experience",
    "programming x": "Programming Experience",
    "px": "Programming Experience",
    "python exp": "Programming Experience",
    "lif px": "Programming Experience",
    "program range": "Programming Experience",
    "prog x": "Programming Experience",
    "programming \nexperience": "Programming Experience",
    "programming exp.1": "Programming Experience (raw)",
    # Country / Geography
    "country": "Country",
    "geography": "Country",
    "geograpy": "Country",
    # Contact
    "email": "Email",
    "email id": "Email",
    "phone": "Phone",
    # Other useful fields
    "essay response": "Essay / Motivation",
    "what is your core motivation behind joining this program?": "Essay / Motivation",
    "programming languages": "Programming Languages",
    "please select the programming languages that you have prior working experience of": "Programming Languages",
    "rigour": "Rigour",
    "code/nocode": "Code/NoCode",
    "group": "Group",
    "time zone": "Time Zone",
    "years company": "Years at Company",
    "cohort": "Cohort",
    "batch_start_date": "Batch Start",
    "batch_end_date": "Batch End",
}

# ── columns that, when present, indicate it's a poll/report sheet (skip) ──
SKIP_INDICATORS = {"overview", "launched polls", "poll id"}

# ── keywords to detect a valid learner header row ─────────────────────────
NAME_KEYWORDS = {"candidate name", "name", "student", "candidate", "user_name",
                 "full name", "learner name", "participant name"}


def _normalise_col(col: str) -> str:
    """Lowercase + strip + collapse whitespace for matching."""
    return re.sub(r"\s+", " ", str(col).strip().lower())


def _map_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Rename columns to canonical names where a mapping exists."""
    rename = {}
    for col in df.columns:
        key = _normalise_col(col)
        if key in COLUMN_MAP:
            rename[col] = COLUMN_MAP[key]
    df = df.rename(columns=rename)
    # de-duplicate renamed columns by keeping the first occurrence
    seen: dict[str, int] = {}
    new_cols = []
    for c in df.columns:
        if c in seen:
            seen[c] += 1
            new_cols.append(f"{c}.{seen[c]}")
        else:
            seen[c] = 0
            new_cols.append(c)
    df.columns = new_cols
    return df


def _should_skip_sheet(df_raw: pd.DataFrame) -> bool:
    """Return True if this sheet looks like a poll report rather than learner data."""
    # check the top-left cell
    for r in range(min(3, len(df_raw))):
        for c in range(min(3, len(df_raw.columns))):
            val = _normalise_col(str(df_raw.iloc[r, c]))
            if val in SKIP_INDICATORS:
                return True
    return False


def _detect_header_row(df_raw: pd.DataFrame) -> int | None:
    """
    Scan the first 10 rows to find which one contains a name-like column.
    Returns the row index (0-based), or None if not found.
    """
    for i in range(min(10, len(df_raw))):
        row_vals = {_normalise_col(str(v)) for v in df_raw.iloc[i] if pd.notna(v)}
        if row_vals & NAME_KEYWORDS:
            return i
    return None


def _is_lif_format(cols: list[str]) -> bool:
    """Detect the wide LIF format: user_name + question_X / response_X columns."""
    norm = [_normalise_col(c) for c in cols]
    return "user_name" in norm and any("response_" in c for c in norm)


def _parse_lif(df: pd.DataFrame) -> pd.DataFrame:
    """
    Pivot the wide LIF question/response format into key→value rows.
    Extracts name, designation, company, country, and essay fields.
    """
    rows = []
    for _, row in df.iterrows():
        record: dict = {}
        # Collect question→response pairs
        qa: dict[str, str] = {}
        cols = list(df.columns)
        for i, col in enumerate(cols):
            nc = _normalise_col(col)
            if nc.startswith("question_"):
                # next column should be the response
                resp_col = cols[i + 1] if i + 1 < len(cols) else None
                if resp_col and pd.notna(row.get(col)):
                    qa[str(row[col]).strip().lower()] = str(row.get(resp_col, ""))
            elif nc not in {"user_name", "program", "cohort", "batch_start_date", "batch_end_date"}:
                pass

        # Direct fields
        record["Name"] = row.get("user_name", "")
        record["Cohort"] = row.get("cohort", "")
        record["Batch Start"] = str(row.get("batch_start_date", ""))[:10]

        # Map known questions to canonical fields
        for q_text, field in [
            ("job title", "Designation"),
            ("current employer", "Company"),
            ("employer city", "City"),
            ("employer country", "Country"),
            ("gender", "Gender"),
            ("what is your core motivation", "Essay / Motivation"),
            ("please select the programming languages", "Programming Languages"),
            ("your overall programming", "Programming Experience"),
            ("your cumulative hands-on experience in python", "Python Experience"),
        ]:
            for q, v in qa.items():
                if q_text in q:
                    record[field] = v
                    break

        rows.append(record)
    return pd.DataFrame(rows)


def _read_excel_bytes(raw: bytes, filename: str, program: str) -> list[pd.DataFrame]:
    """Return a list of clean DataFrames (one per valid sheet)."""
    frames: list[pd.DataFrame] = []
    try:
        xl = pd.ExcelFile(io.BytesIO(raw))
    except Exception:
        return frames

    for sheet in xl.sheet_names:
        try:
            # Read raw without assuming header position
            df_raw = xl.parse(sheet, header=None, dtype=str)
            df_raw = df_raw.dropna(how="all").reset_index(drop=True)

            if df_raw.empty:
                continue
            if _should_skip_sheet(df_raw):
                continue

            # Find the actual header row
            header_row = _detect_header_row(df_raw)
            if header_row is None:
                continue  # no recognisable learner data

            # Re-read with the correct header row
            df = xl.parse(sheet, header=header_row, dtype=str)
            df = df.dropna(how="all").reset_index(drop=True)
            # drop rows where ALL non-hidden cols are NaN
            df = df.dropna(subset=[c for c in df.columns if not str(c).startswith("Unnamed")],
                           how="all")
            if df.empty:
                continue

            # Drop fully-unnamed columns (e.g. Unnamed: 5, Unnamed: 6…)
            df = df[[c for c in df.columns if not re.match(r"^Unnamed: \d+$", str(c))]]

            # Handle wide LIF format
            if _is_lif_format(list(df.columns)):
                df = _parse_lif(df)
            else:
                df = _map_columns(df)

            # Drop rows with no name
            if "Name" in df.columns:
                df = df[df["Name"].notna() & (df["Name"].str.strip() != "")]
            if df.empty:
                continue

            # Attach metadata
            df["_program"] = program
            df["_source_file"] = pathlib.Path(filename).stem
            df["_sheet"] = str(sheet)
            frames.append(df)

        except Exception:
            continue

    return frames


def _extract_program(zip_entry_name: str) -> str:
    """
    Extract program name from zip path.
    e.g. 'Learner_s Profile/GenAI JHU/file.xlsx' → 'GenAI JHU'
    """
    parts = pathlib.PurePosixPath(zip_entry_name).parts
    # skip the first part (root folder), take the second if it exists
    if len(parts) >= 3:
        return parts[-2]  # immediate parent folder = program name
    if len(parts) == 2:
        return parts[0]
    return "Unknown"


# ── public API ─────────────────────────────────────────────────────────────

def load_zip(zip_path: str | pathlib.Path) -> pd.DataFrame:
    """
    Open *zip_path*, find every Excel file, read all valid learner sheets,
    normalise column names, and return one combined DataFrame.
    """
    zip_path = pathlib.Path(zip_path)
    if not zip_path.exists():
        return pd.DataFrame({"_error": [f"Zip file not found: {zip_path}"]})

    all_frames: list[pd.DataFrame] = []

    with zipfile.ZipFile(zip_path, "r") as zf:
        excel_entries = [
            n for n in zf.namelist()
            if pathlib.Path(n).suffix.lower() in {".xlsx", ".xls", ".xlsm"}
            and not pathlib.Path(n).name.startswith("~$")
            and "__MACOSX" not in n
        ]
        for name in excel_entries:
            try:
                raw = zf.read(name)
                program = _extract_program(name)
                frames = _read_excel_bytes(raw, pathlib.Path(name).name, program)
                all_frames.extend(frames)
            except Exception:
                continue

    if not all_frames:
        return pd.DataFrame({"_error": ["No readable learner sheets found in the zip."]})

    combined = pd.concat(all_frames, ignore_index=True)

    # Drop rows with no Name
    if "Name" in combined.columns:
        combined = combined[combined["Name"].notna() & (combined["Name"].str.strip() != "")]

    # Clean column names — strip newlines and collapse whitespace
    combined.columns = [re.sub(r"[\n\t\r]+", " ", str(c)).strip() for c in combined.columns]

    # Drop columns where >90% values are NaN (likely artifact columns)
    thresh = len(combined) * 0.10
    combined = combined.dropna(axis=1, thresh=max(1, int(thresh)))

    # Drop obviously junk columns (purely numeric unnamed, single-char, etc.)
    good_cols = []
    for c in combined.columns:
        if c.startswith("_"):
            good_cols.append(c)
            continue
        if re.match(r"^\d+(\.\d+)?$", str(c)):  # purely numeric column name
            continue
        if len(str(c).strip()) <= 1:             # single char
            continue
        good_cols.append(c)
    combined = combined[good_cols]

    # Move metadata to the end
    meta = [c for c in ["_program", "_source_file", "_sheet"] if c in combined.columns]
    other = [c for c in combined.columns if c not in meta]
    combined = combined[other + meta]

    # Convert numeric-looking columns where majority of values are numbers
    for col in combined.columns:
        if col.startswith("_"):
            continue
        try:
            converted = pd.to_numeric(combined[col], errors="coerce")
            if converted.notna().sum() > combined[col].notna().sum() * 0.5:
                combined[col] = converted
        except Exception:
            pass

    combined = combined.reset_index(drop=True)
    return combined


def get_text_columns(df: pd.DataFrame) -> list[str]:
    skip = {"_program", "_source_file", "_sheet"}
    return [c for c in df.columns if c not in skip and df[c].dtype == object]


def get_numeric_columns(df: pd.DataFrame) -> list[str]:
    skip = {"_program", "_source_file", "_sheet"}
    return [c for c in df.columns if c not in skip
            and pd.api.types.is_numeric_dtype(df[c])]


def search_dataframe(df: pd.DataFrame, query: str,
                     columns: list[str] | None = None) -> pd.DataFrame:
    if not query.strip():
        return df
    if columns is None:
        columns = get_text_columns(df)
    q = query.strip().lower()
    mask = pd.Series(False, index=df.index)
    for col in columns:
        if col in df.columns:
            mask |= df[col].astype(str).str.lower().str.contains(
                re.escape(q), na=False
            )
    return df[mask]
