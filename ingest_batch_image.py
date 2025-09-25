import streamlit as st
import pandas as pd
import re, os, io, tempfile
from pathlib import Path
from openpyxl import load_workbook

# ========= EDIT THIS ONE LINE =========
EXCEL_PATH = r"D:\Pharma V0\Data\Blank Sheet Data.xlsx"   # fixed workbook with headers only
# =====================================

OCR_BACKEND = "easyocr"   # or "tesseract"

# Columns you DON'T want to show in UI (kept blank for Excel if present)
DROP_HEADERS = {"Impurity (%)", "Time Point", "Study Type", "Condition"}

st.set_page_config(page_title="OCR → Excel Ingestion", layout="wide")
st.title("OCR → Append Rows to Fixed Excel (Batches Manufactured)")

# ---------------- OCR helpers ----------------
def ocr_text_from_bytes(img_bytes: bytes) -> str:
    """OCR the uploaded image bytes and return raw text."""
    if OCR_BACKEND.lower() == "easyocr":
        import easyocr
        with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
            tmp.write(img_bytes); path = tmp.name
        reader = easyocr.Reader(['en'], gpu=False)
        try:
            text = "\n".join(reader.readtext(path, detail=0, paragraph=True))
        finally:
            try: os.unlink(path)
            except: pass
        return text
    else:
        from PIL import Image
        import pytesseract
        return pytesseract.image_to_string(Image.open(io.BytesIO(img_bytes)))

# ---------------- Canonical headers & aliases ----------------
KEY_ALIASES = {
    "Batch No.":              [r"Batch\s*No\.?"],
    "Material Name":          [r"Material\s*Name"],
    "Material No.":           [r"Material\s*No\.?", r"MAT(?:erial)?\s*No\.?"],
    "Batches Released":       [r"Batches\s*Released", r"\bReleased\b"],
    "Batches Pending Release":[r"Batches\s*Pending\s*Release", r"\bPending\s*Release\b"],
    "ASSAY (%)":              [r"\bASSAY\b", r"Assay(?:\s*\(\%\))?"],
    "LOD":                    [r"\bLOD\b", r"Loss\s*on\s*Drying", r"L\.?O\.?D\.?"],
    "BD":                     [r"\bBD\b", r"Blend\s*Uniformity", r"\bBlend\b"],
    "DR":                     [r"\bDR\b", r"Dissolution(?:\s*\(\%\))?"],
    "HARDNESS":               [r"\bHARDNESS\b", r"\bHardness\b"],
    "THICKNESS":              [r"\bTHICKNESS\b", r"\bThickness\b"],
}

NUMERIC_HEADERS = {
    "assay (%)", "lod", "bd", "dr", "hardness", "thickness",
    "batches released", "batches pending release"
}

# tokens that indicate the captured "value" is actually another key → treat as empty
VALUE_STARTS_WITH_KEY = re.compile(
    r"^\s*(ASSAY|LOD|BD|DR|HARDNESS|THICKNESS|Batches|Batch|Material|Impurity|Time\s*Point|Study\s*Type|Condition)\b",
    re.IGNORECASE
)

def norm_num(v):
    if v in (None, ""): return ""
    s = str(v).replace(",", ".").replace("%", "")
    s = re.sub(r"[^0-9.\-]", "", s)
    return s

def first_int(s: str) -> str:
    """Return the first integer-like token in s, or ''."""
    if not s: return ""
    m = re.search(r"[-+]?\d+", str(s))
    return m.group(0) if m else ""

def _preclean_text(t: str) -> str:
    t = t.replace(" _ ", " ").replace("  _  ", " ").replace("—", "-")
    t = re.sub(r"[ \t]{2,}", " ", t)
    return t

def clean_material_name(name: str) -> str:
    """Remove 'Material No ...' phrase from material name if glued."""
    if not name: return ""
    name = re.sub(r"Material\s*No\.?\s*[_:\-]?\s*MAT[_\-\s]?\d+\b", "", name, flags=re.IGNORECASE)
    name = re.sub(r"\bMaterial\s*No\.?\b", "", name, flags=re.IGNORECASE)
    return re.sub(r"\s{2,}", " ", name).strip(" :-_")

# -------- Line-wise parser that supports "value on next line" and glue-splits --------
def extract_fields_linewise(text: str) -> dict:
    """
    Parse the OCR text line by line.
    - If a key is on a line and value is empty on the same line, take the next non-empty line.
    - If a 'value' starts with another key token (e.g., 'ASSAY:'), treat it as empty.
    - If 'Material Name ... Material No _ MAT_xx' are glued, split them apart.
    """
    text = _preclean_text(text)
    lines = [l.strip() for l in text.splitlines()]

    compiled = []
    for canon, aliases in KEY_ALIASES.items():
        pattern = r"^(?:{})(?:\s*[:\-]?\s*)(.*)$".format("|".join(aliases))
        compiled.append((canon, re.compile(pattern, flags=re.IGNORECASE)))

    out = {}

    i = 0
    while i < len(lines):
        line = lines[i]
        matched_key = None
        for canon, rx in compiled:
            m = rx.match(line)
            if m:
                matched_key = canon
                value_here = m.group(1).strip()
                if not re.search(r"[A-Za-z0-9]", value_here):
                    j = i + 1
                    while j < len(lines) and not lines[j].strip():
                        j += 1
                    if j < len(lines):
                        value_here = lines[j].strip()
                        i = j
                if VALUE_STARTS_WITH_KEY.match(value_here):
                    value_here = ""
                out[matched_key] = value_here
                break
        i += 1

    # Glue split: MAT_xx anywhere
    flat = " ".join(lines)
    if "Material No." not in out or not out["Material No."]:
        m = re.search(r"\bMAT[_\-\s]?\d+\b", flat, flags=re.IGNORECASE)
        if m:
            out["Material No."] = m.group(0).upper().replace("-", "_").replace(" ", "_")

    if "Material Name" in out:
        out["Material Name"] = clean_material_name(out["Material Name"])

    # Batch No
    bn = (out.get("Batch No.", "") or "").strip()
    if not re.search(r"[A-Za-z0-9]", bn):
        bn = ""
    if not bn:
        m = re.search(r"\bBATCH[-_\s]?\d{2,4}\b", flat, flags=re.IGNORECASE)
        if m:
            bn = m.group(0).upper().replace("_", "-").replace(" ", "")
    if bn and re.fullmatch(r"\d{2,4}", bn):
        bn = f"BATCH-{bn}"
    out["Batch No."] = bn

    # Released / Pending
    rel  = first_int(out.get("Batches Released", ""))
    pend = first_int(out.get("Batches Pending Release", ""))

    if rel:
        pend = ""
    elif pend:
        rel = ""

    out["Batches Released"] = rel
    out["Batches Pending Release"] = pend

    # ASSAY rescue
    if not str(out.get("ASSAY (%)", "")).strip():
        m = re.search(r"ASSAY[:\s]*([0-9.]+)", flat, flags=re.IGNORECASE)
        if m:
            out["ASSAY (%)"] = m.group(1)

    # Final numeric normalization
    cleaned = {}
    for k, v in out.items():
        if k.strip().lower() in NUMERIC_HEADERS:
            cleaned[k] = norm_num(v)
        else:
            cleaned[k] = (v or "").strip()
    return cleaned

# ------------- Excel helpers -------------
def get_sheet_names_and_headers(excel_path: str):
    if not os.path.exists(excel_path):
        st.error(f"Excel not found at: {excel_path}")
        return {}, []
    xls = pd.ExcelFile(excel_path)
    headers_by_sheet = {}
    for sheet in xls.sheet_names:
        df = pd.read_excel(excel_path, sheet_name=sheet, nrows=0)
        headers_by_sheet[sheet] = list(df.columns)
    return headers_by_sheet, xls.sheet_names

def ensure_sheet_exists(excel_path: str, sheet_name: str, headers: list[str]):
    if not os.path.exists(excel_path):
        with pd.ExcelWriter(excel_path, engine="openpyxl") as w:
            pd.DataFrame(columns=headers).to_excel(w, sheet_name=sheet_name, index=False)
        return
    book = load_workbook(excel_path)
    if sheet_name not in book.sheetnames:
        with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="overlay") as w:
            pd.DataFrame(columns=headers).to_excel(w, sheet_name=sheet_name, index=False)

def append_row(excel_path: str, sheet_name: str, headers: list[str], row_dict: dict):
    ensure_sheet_exists(excel_path, sheet_name, headers)
    book = load_workbook(excel_path)
    startrow = book[sheet_name].max_row
    with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="overlay") as w:
        pd.DataFrame([{h: row_dict.get(h, "") for h in headers}]).to_excel(
            w, sheet_name=sheet_name, index=False, header=False, startrow=startrow
        )

# ------- small helper: apply business rules after user edits -------
def enforce_release_rules(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for i in df.index:
        r = first_int(str(df.at[i, "Batches Released"]) if "Batches Released" in df.columns else "")
        p = first_int(str(df.at[i, "Batches Pending Release"]) if "Batches Pending Release" in df.columns else "")
        if r:
            df.at[i, "Batches Released"] = r
            if "Batches Pending Release" in df.columns:
                df.at[i, "Batches Pending Release"] = ""
        elif p:
            df.at[i, "Batches Released"] = ""
            df.at[i, "Batches Pending Release"] = p
        # normalize numeric columns
        for c in df.columns:
            if c.strip().lower() in NUMERIC_HEADERS:
                df.at[i, c] = norm_num(df.at[i, c])
    return df

# ---------------- UI ----------------
st.info(f"Using fixed Excel: **{EXCEL_PATH}**  (keep headers only)")

headers_by_sheet, sheet_names = get_sheet_names_and_headers(EXCEL_PATH)
if not sheet_names:
    st.stop()

sheet = st.selectbox(
    "Choose sheet to append into",
    sheet_names,
    index=(sheet_names.index("Batches Manufactured") if "Batches Manufactured" in sheet_names else 0),
)
sheet_headers = headers_by_sheet.get(sheet, [])

# Display (hide columns you don’t need on screen)
display_headers = [h for h in sheet_headers if h not in DROP_HEADERS]
st.caption("Detected headers (displayed): " + ", ".join(display_headers))

uploaded = st.file_uploader(
    "Upload one or more images (handwritten/photo)",
    type=["jpg","jpeg","png","tif","tiff"],
    accept_multiple_files=True
)

# Buffer for rows (persist across reruns)
if "buffer_full" not in st.session_state:
    st.session_state.buffer_full = pd.DataFrame(columns=sheet_headers)

if uploaded:
    new_rows = []
    for i, file in enumerate(uploaded, start=1):
        st.markdown(f"### Image {i}: {file.name}")
        raw_bytes = file.read()
        text = ocr_text_from_bytes(raw_bytes)

        st.write("**OCR Text**")
        st.code(text or "(no text detected)")

        # Parse
        raw_map = extract_fields_linewise(text)
        aligned_full = {h: raw_map.get(h, "") for h in sheet_headers}  # full schema for writing
        # Keep the 4 unwanted columns blank
        for h in DROP_HEADERS:
            if h in aligned_full:
                aligned_full[h] = ""

        # preview table (read-only for each image)
        preview_display = {h: aligned_full.get(h, "") for h in display_headers}
        st.write("**Mapped Row (preview)**")
        st.dataframe(pd.DataFrame([preview_display], columns=display_headers), use_container_width=True)

        # accumulate for editor buffer
        new_rows.append(aligned_full)
        st.divider()

    if new_rows:
        st.session_state.buffer_full = pd.concat(
            [st.session_state.buffer_full, pd.DataFrame(new_rows, columns=sheet_headers)],
            ignore_index=True
        )

st.subheader("📝 Edit rows before saving")
if st.session_state.buffer_full.empty:
    st.info("No rows in buffer yet. Upload images to add rows.")
else:
    # Editor shows only the display headers (but we keep full columns under the hood)
    df_for_editor = st.session_state.buffer_full[display_headers].copy()

    # Column configs (optional: formats & types)
    cfg = {
        "Batches Released": st.column_config.NumberColumn("Batches Released", min_value=0, step=1),
        "Batches Pending Release": st.column_config.NumberColumn("Batches Pending Release", min_value=0, step=1),
        "ASSAY (%)": st.column_config.NumberColumn("ASSAY (%)", format="%.2f"),
        "LOD": st.column_config.NumberColumn("LOD", format="%.2f"),
        "BD": st.column_config.NumberColumn("BD", format="%.2f"),
        "DR": st.column_config.NumberColumn("DR", format="%.2f"),
        "HARDNESS": st.column_config.NumberColumn("HARDNESS", format="%.2f"),
        "THICKNESS": st.column_config.NumberColumn("THICKNESS", format="%.2f"),
    }

    edited_view = st.data_editor(
        df_for_editor,
        num_rows="dynamic",              # allow add/delete rows
        use_container_width=True,
        column_config=cfg,
        key="edit_table"
    )

    colA, colB, colC = st.columns(3)
    with colA:
        if st.button("Validate (apply rules)"):
            # push the edited values back into the full buffer
            for col in display_headers:
                st.session_state.buffer_full[col] = edited_view[col].astype(str)

            # enforce rules on the full buffer (all columns, invisible still in DROP_HEADERS)
            st.session_state.buffer_full = enforce_release_rules(st.session_state.buffer_full)
            st.success("Validation applied. Released/Pending rule enforced and numbers normalized.")

    with colB:
        if st.button("Clear Buffer"):
            st.session_state.buffer_full = pd.DataFrame(columns=sheet_headers)
            st.success("Buffer cleared.")

    with colC:
        if st.button("Save to Excel"):
            if not st.session_state.buffer_full.empty:
                # ensure DROP_HEADERS remain blank
                for h in DROP_HEADERS:
                    if h in st.session_state.buffer_full.columns:
                        st.session_state.buffer_full[h] = ""

                # Validate before save
                final_df = enforce_release_rules(st.session_state.buffer_full)

                # Check required fields
                req = {"Batch No.", "Material Name", "Material No."}
                missing_rows = []
                for idx, row in final_df.iterrows():
                    if any(not str(row.get(h, "")).strip() for h in req):
                        missing_rows.append(int(idx) + 1)
                if missing_rows:
                    st.error(f"Cannot save. Missing required values in rows: {missing_rows}")
                else:
                    # Append each row to Excel
                    for _, row in final_df.iterrows():
                        append_row(EXCEL_PATH, sheet, sheet_headers, row.to_dict())
                    st.success(f"Saved {len(final_df)} row(s) to **{sheet}**.")
                    # Clear buffer after save
                    st.session_state.buffer_full = pd.DataFrame(columns=sheet_headers)
            else:
                st.info("Nothing to save.")
