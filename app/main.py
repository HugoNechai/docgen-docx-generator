import io
import re
import zipfile
from pathlib import Path
from typing import List

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from docx import Document


# ----------------------------
# Google Analytics (GA4)
# ----------------------------

def inject_google_analytics():
    """
    Injects GA4 tracking script into the Streamlit app.
    Measurement ID is taken from:
    .streamlit/secrets.toml  -> GA_MEASUREMENT_ID = "G-XXXXXXX"
    or Streamlit Cloud Secrets.
    """
    ga_id = st.secrets.get("GA_MEASUREMENT_ID", "").strip()
    if not ga_id:
        return

    components.html(
        f"""
        <!-- Google tag (gtag.js) -->
        <script async src="https://www.googletagmanager.com/gtag/js?id={ga_id}"></script>
        <script>
          window.dataLayer = window.dataLayer || [];
          function gtag(){{dataLayer.push(arguments);}}
          gtag('js', new Date());
          gtag('config', '{ga_id}');
        </script>
        """,
        height=0,
    )


# ----------------------------
# Core logic (doc generation)
# ----------------------------

PLACEHOLDER_RE = re.compile(r"\{\{([a-zA-Z0-9_\- ]+)\}\}")


def normalize_key(s: str) -> str:
    s = str(s).strip().lower()
    s = s.replace(" ", "_")
    return s


def extract_placeholders_ordered_from_docx(template_bytes: bytes) -> List[str]:
    """
    Extract placeholders in the ORDER they appear in the template.
    This feels most logical for the user when mapping fields.
    """
    doc = Document(io.BytesIO(template_bytes))

    ordered: List[str] = []
    seen = set()

    def scan_text(text: str):
        for m in PLACEHOLDER_RE.finditer(text):
            key = m.group(1).strip()
            if key and key not in seen:
                ordered.append(key)
                seen.add(key)

    # Scan paragraphs first (top -> bottom)
    for p in doc.paragraphs:
        scan_text(p.text)

    # Then scan tables (top -> bottom)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                scan_text(cell.text)

    return ordered


def replace_placeholders(doc: Document, mapping: dict[str, str]) -> None:
    # paragraphs
    for p in doc.paragraphs:
        for key, value in mapping.items():
            placeholder = "{{" + key + "}}"
            if placeholder in p.text:
                for run in p.runs:
                    run.text = run.text.replace(placeholder, value)

    # tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for key, value in mapping.items():
                    placeholder = "{{" + key + "}}"
                    if placeholder in cell.text:
                        for p in cell.paragraphs:
                            for run in p.runs:
                                run.text = run.text.replace(placeholder, value)


def remove_hyperlinks(doc: Document) -> None:
    """
    Removes <w:hyperlink> nodes while keeping visible text.
    """
    body = doc._element.body
    hyperlinks = body.xpath(".//w:hyperlink")

    for hl in hyperlinks:
        parent = hl.getparent()
        idx = parent.index(hl)

        for child in list(hl):
            parent.insert(idx, child)
            idx += 1

        parent.remove(hl)


def remove_hyperlink_fields(doc: Document) -> None:
    """
    Removes Word field hyperlinks:
    - <w:fldSimple ... HYPERLINK ...>
    - complex fields with <w:instrText> containing HYPERLINK
    Keeps visible text.
    """
    body = doc._element.body

    fld_simple_nodes = body.xpath(".//w:fldSimple")
    for fld in fld_simple_nodes:
        if "HYPERLINK" in fld.xml:
            parent = fld.getparent()
            idx = parent.index(fld)

            for child in list(fld):
                parent.insert(idx, child)
                idx += 1

            parent.remove(fld)

    instr_text_nodes = body.xpath(".//w:instrText")
    for instr_node in instr_text_nodes:
        if instr_node.text and "HYPERLINK" in instr_node.text:
            instr_node.text = ""


def safe_filename(name: str) -> str:
    name = str(name).strip()
    name = re.sub(r"[^\w\- ]+", "", name, flags=re.UNICODE)
    name = name.replace(" ", "_")
    name = name[:80]
    return name if name else "document"


def generate_docx_bytes(template_bytes: bytes, placeholder_to_value: dict[str, str]) -> bytes:
    doc = Document(io.BytesIO(template_bytes))
    replace_placeholders(doc, placeholder_to_value)

    # Remove hyperlinks
    remove_hyperlinks(doc)
    remove_hyperlink_fields(doc)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


# ----------------------------
# UI
# ----------------------------

st.set_page_config(page_title="DocGen", layout="wide")

# ✅ Inject GA right after page config
inject_google_analytics()

st.title("DocGen")
st.caption("Generate clean editable .docx documents from CSV/XLSX using a Word template.")

left, right = st.columns([1, 2], gap="large")


# ----------------------------
# LEFT: Uploads + Generate
# ----------------------------
with left:
    st.subheader("1) Upload files")

    data_file = st.file_uploader("Data file (CSV or XLSX)", type=["csv", "xlsx"])
    template_file = st.file_uploader("Template (.docx)", type=["docx"])

    # Quick start only if nothing uploaded
    if not data_file and not template_file:
        st.info("No files yet. You can start with sample files.")

        sample_csv_path = Path("assets/sample.csv")
        if sample_csv_path.exists():
            st.download_button(
                "Download sample CSV",
                data=sample_csv_path.read_bytes(),
                file_name="sample.csv",
                mime="text/csv",
                width="stretch",
            )

        st.download_button(
            "Template instructions (copy into Word)",
            data=(
                "Create a Word file (.docx) and paste this text:\n\n"
                "Hello {{name}}\n\n"
                "Your email: {{email}}\n"
                "Your address: {{address}}\n\n"
                "Example link (should become plain text): https://example.com\n"
            ).encode("utf-8"),
            file_name="sample_template_instructions.txt",
            mime="text/plain",
            width="stretch",
        )
        st.stop()

    st.divider()

    # Data must exist
    if not data_file:
        st.stop()

    # Load CSV/XLSX safely
    try:
        if data_file.name.endswith(".csv"):
            df = pd.read_csv(data_file)
        else:
            df = pd.read_excel(data_file)
    except Exception as e:
        st.error(f"Failed to read input file: {e}")
        st.stop()

    if df.empty:
        st.error("Input file contains 0 rows.")
        st.stop()

    df_cols = list(df.columns)
    st.success(f"✅ Data loaded: {len(df)} rows × {len(df.columns)} columns")

    # Template must exist
    if not template_file:
        st.info("Upload a Word template to continue.")
        st.stop()

    template_bytes = template_file.read()
    if not template_bytes:
        st.error("Template file is empty or could not be read.")
        st.stop()

    # Extract placeholders in order from the template
    try:
        placeholders = extract_placeholders_ordered_from_docx(template_bytes)
    except Exception as e:
        st.error(f"Failed to read template docx: {e}")
        st.stop()

    if not placeholders:
        st.error("No placeholders like {{field}} were found in the template.")
        st.stop()

    # ----------------------------
    # Auto-mapping (stored in session)
    # ----------------------------
    norm_to_real_col = {normalize_key(c): c for c in df_cols}

    if "mapping_ui" not in st.session_state:
        st.session_state.mapping_ui = {}

    # Fill defaults only once per placeholder
    for ph in placeholders:
        if ph not in st.session_state.mapping_ui:
            ph_norm = normalize_key(ph)
            st.session_state.mapping_ui[ph] = norm_to_real_col.get(ph_norm, "(empty)")

    def all_mapped_ok() -> bool:
        return all(st.session_state.mapping_ui.get(ph, "(empty)") != "(empty)" for ph in placeholders)

    # ----------------------------
    # Record selection (simple)
    # ----------------------------
    st.subheader("2) Choose a record")

    preferred_cols = [
        "name",
        "full_name",
        "fullname",
        "title",
        "email",
        "email_address",
        "id",
    ]

    record_col = None
    for p in preferred_cols:
        for c in df_cols:
            if normalize_key(c) == p:
                record_col = c
                break
        if record_col:
            break

    if record_col is None:
        record_col = df_cols[0]

    st.caption(f"Record column: **{record_col}**")

    record_values = df[record_col].astype(str).fillna("").tolist()
    selected_value = st.selectbox("Select a record", options=record_values, index=0)

    matched_indexes = df.index[df[record_col].astype(str) == str(selected_value)].tolist()
    if not matched_indexes:
        st.error("No matching row found for selected value.")
        st.stop()

    selected_row_index = int(matched_indexes[0])

    # ----------------------------
    # Output options
    # ----------------------------
    st.subheader("3) Output options")

    name_col = st.selectbox(
        "ZIP file naming (optional)",
        options=["(use row index)"] + df_cols,
        index=0,
    )

    def build_placeholder_values(row_dict: dict) -> dict[str, str]:
        out = {}
        for ph in placeholders:
            chosen_col = st.session_state.mapping_ui.get(ph, "(empty)")
            if chosen_col == "(empty)":
                out[ph] = ""
            else:
                val = row_dict.get(chosen_col, "")
                out[ph] = "" if pd.isna(val) else str(val)
        return out

    # ----------------------------
    # Generate (buttons)
    # ----------------------------
    st.subheader("4) Generate")

    # store generated results
    if "one_doc_bytes" not in st.session_state:
        st.session_state.one_doc_bytes = None
    if "one_doc_name" not in st.session_state:
        st.session_state.one_doc_name = None

    if "zip_bytes" not in st.session_state:
        st.session_state.zip_bytes = None
    if "zip_name" not in st.session_state:
        st.session_state.zip_name = "generated_docs.zip"

    # better filename for ONE doc
    record_filename = safe_filename(selected_value)
    one_doc_filename = f"{record_filename}.docx" if record_filename else "generated.docx"

    # --- top row: two generate buttons (same line)
    g1, g2 = st.columns(2, gap="medium")

    with g1:
        if st.button("Generate ONE (.docx)", width="stretch"):
            try:
                row = df.loc[selected_row_index].to_dict()
                ph_values = build_placeholder_values(row)
                doc_bytes = generate_docx_bytes(template_bytes, ph_values)

                st.session_state.one_doc_bytes = doc_bytes
                st.session_state.one_doc_name = one_doc_filename
                st.success("✅ ONE document ready to download below.")
            except Exception as e:
                st.error(f"Failed to generate ONE document: {e}")

    with g2:
        if st.button("Generate ALL (ZIP)", width="stretch"):
            try:
                zip_buffer = io.BytesIO()

                with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                    for i in range(len(df)):
                        row = df.iloc[i].to_dict()
                        ph_values = build_placeholder_values(row)
                        doc_bytes = generate_docx_bytes(template_bytes, ph_values)

                        if name_col != "(use row index)":
                            raw_name = str(row.get(name_col, "")).strip()
                            fname = safe_filename(raw_name) if raw_name else f"row_{i}"
                        else:
                            fname = f"row_{i}"

                        zf.writestr(f"{fname}.docx", doc_bytes)

                zip_buffer.seek(0)

                st.session_state.zip_bytes = zip_buffer.getvalue()
                st.session_state.zip_name = f"generated_docs_{len(df)}.zip"
                st.success("✅ ZIP ready to download below.")
            except Exception as e:
                st.error(f"Failed to generate ZIP: {e}")

    # --- download row (appears only when ready)
    d1, d2 = st.columns(2, gap="medium")

    with d1:
        if st.session_state.one_doc_bytes:
            downloaded = st.download_button(
                "Download ONE (.docx)",
                data=st.session_state.one_doc_bytes,
                file_name=st.session_state.one_doc_name or "generated.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                width="stretch",
            )
            # After click -> hide button
            if downloaded:
                st.session_state.one_doc_bytes = None
                st.session_state.one_doc_name = None
                st.rerun()

    with d2:
        if st.session_state.zip_bytes:
            downloaded_zip = st.download_button(
                "Download ALL (ZIP)",
                data=st.session_state.zip_bytes,
                file_name=st.session_state.zip_name,
                mime="application/zip",
                width="stretch",
            )
            if downloaded_zip:
                st.session_state.zip_bytes = None
                st.session_state.zip_name = "generated_docs.zip"
                st.rerun()


# ----------------------------
# RIGHT: Preview + Mapping
# ----------------------------
with right:
    st.subheader("Preview")

    if "df" in locals():
        with st.expander("Show data preview", expanded=True):
            st.dataframe(df.head(10), width="stretch")

    # Mapping in TEMPLATE ORDER (most logical)
    if "placeholders" in locals():
        mapping_default_open = not all_mapped_ok()
        label = "Mapping (change only if needed)" if all_mapped_ok() else "Mapping (required)"

        with st.expander(label, expanded=mapping_default_open):
            st.caption("Auto-mapping is applied when possible. Adjust only if needed.")

            options = ["(empty)"] + list(df.columns)

            for ph in placeholders:  # TEMPLATE ORDER ✅
                current = st.session_state.mapping_ui.get(ph, "(empty)")

                st.session_state.mapping_ui[ph] = st.selectbox(
                    f"{{{{{ph}}}}} →",
                    options=options,
                    index=options.index(current) if current in options else 0,
                    key=f"map_{ph}",
                )