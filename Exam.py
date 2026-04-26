import copy
import io
import os
import random
import re
import tempfile
import zipfile

import streamlit as st
from docx import Document
from lxml import etree


SET_LABELS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _deep_copy_row(row):
    return copy.deepcopy(row._tr)


def _get_cell_text(row, col_idx):
    return row.cells[col_idx].text.strip() if col_idx < len(row.cells) else ""


def _clean_preview_text(text):
    return re.sub(r"^\s*\d+\s*[\.\)]\s*", "", text.strip())


def _replace_cell_text(tr_el, col_idx, new_text):
    cells = tr_el.findall(f"{{{W_NS}}}tc")

    if col_idx >= len(cells):
        return

    tc = cells[col_idx]

    tc_pr = tc.find(f"{{{W_NS}}}tcPr")
    tc_pr_copy = copy.deepcopy(tc_pr) if tc_pr is not None else None

    for child in list(tc):
        tc.remove(child)

    if tc_pr_copy is not None:
        tc.append(tc_pr_copy)

    p = etree.SubElement(tc, f"{{{W_NS}}}p")
    r = etree.SubElement(p, f"{{{W_NS}}}r")
    t = etree.SubElement(r, f"{{{W_NS}}}t")
    t.text = str(new_text)
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _remove_only_first_leading_number(tr_el, col_idx):
    cells = tr_el.findall(f"{{{W_NS}}}tc")

    if col_idx >= len(cells):
        return

    tc = cells[col_idx]
    text_nodes = tc.findall(f".//{{{W_NS}}}t")

    if not text_nodes:
        return

    pattern = re.compile(r"^\s*\d+\s*[\.\)]\s*")

    for t in text_nodes:
        current = t.text or ""

        if not current.strip():
            continue

        new_text = pattern.sub("", current, count=1)

        if new_text != current:
            t.text = new_text
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

        break


def _paragraph_text(p):
    return "".join(t.text or "" for t in p.findall(f".//{{{W_NS}}}t"))


def _set_paragraph_text_keep_style(p, new_text):
    text_nodes = p.findall(f".//{{{W_NS}}}t")

    if text_nodes:
        text_nodes[0].text = new_text
        text_nodes[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

        for t in text_nodes[1:]:
            t.text = ""
        return

    r = etree.SubElement(p, f"{{{W_NS}}}r")
    t = etree.SubElement(r, f"{{{W_NS}}}t")
    t.text = new_text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _shuffle_options_in_question_cell(tr_el, col_idx, seed):
    """
    Shuffles only answer-option contents inside the question body cell.

    It supports option labels like:
    a. W 14 x 30
    b. W 21 x 44
    c. W 18 x 40
    d. W 16 x 57

    It keeps labels in order:
    a.
    b.
    c.
    d.

    But shuffles the option text after the labels.
    """
    cells = tr_el.findall(f"{{{W_NS}}}tc")

    if col_idx >= len(cells):
        return

    tc = cells[col_idx]
    paragraphs = tc.findall(f".//{{{W_NS}}}p")

    option_items = []

    option_pattern = re.compile(r"^\s*([a-hA-H])\s*[\.\)]\s*(.+?)\s*$")

    for p in paragraphs:
        text = _paragraph_text(p).strip()
        match = option_pattern.match(text)

        if match:
            label = match.group(1).lower()
            option_value = match.group(2).strip()

            option_items.append(
                {
                    "paragraph": p,
                    "label": label,
                    "value": option_value,
                }
            )

    if len(option_items) < 2:
        return

    values = [item["value"] for item in option_items]
    random.Random(seed).shuffle(values)

    for item, shuffled_value in zip(option_items, values):
        new_text = f"{item['label']}. {shuffled_value}"
        _set_paragraph_text_keep_style(item["paragraph"], new_text)


def _add_text_run(parent, text):
    r = etree.SubElement(parent, f"{{{W_NS}}}r")
    t = etree.SubElement(r, f"{{{W_NS}}}t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _add_page_number_field(parent):
    fld_simple = etree.SubElement(parent, f"{{{W_NS}}}fldSimple")
    fld_simple.set(f"{{{W_NS}}}instr", "PAGE \\* MERGEFORMAT")

    r = etree.SubElement(fld_simple, f"{{{W_NS}}}r")
    t = etree.SubElement(r, f"{{{W_NS}}}t")
    t.text = "1"


def _patch_set_label(docx_bytes, label):
    input_buffer = io.BytesIO(docx_bytes)
    output_buffer = io.BytesIO()

    parser = etree.XMLParser(remove_blank_text=False, recover=True)

    with zipfile.ZipFile(input_buffer, "r") as zin, zipfile.ZipFile(
        output_buffer, "w", zipfile.ZIP_DEFLATED
    ) as zout:

        for file_name in zin.namelist():
            data = zin.read(file_name)

            if file_name.startswith("word/footer") or file_name.startswith("word/header"):
                try:
                    root = etree.fromstring(data, parser)
                    paragraphs = root.findall(f".//{{{W_NS}}}p")

                    for p in paragraphs:
                        text_nodes = p.findall(f".//{{{W_NS}}}t")
                        full_text = "".join(t.text or "" for t in text_nodes)

                        if "Set" not in full_text:
                            continue

                        match = re.search(
                            r"^(.*?)-?\s*Set\s*-?\s*[A-Z]\s*-\s*\d*",
                            full_text,
                        )

                        if match:
                            prefix = match.group(1).strip()
                            new_prefix = f"{prefix} - " if prefix else ""

                            p_pr = p.find(f"{{{W_NS}}}pPr")
                            p_pr_copy = copy.deepcopy(p_pr) if p_pr is not None else None

                            for child in list(p):
                                p.remove(child)

                            if p_pr_copy is not None:
                                p.append(p_pr_copy)

                            _add_text_run(p, f"{new_prefix}Set-{label}-")
                            _add_page_number_field(p)

                    data = etree.tostring(
                        root,
                        xml_declaration=True,
                        encoding="UTF-8",
                        standalone=False,
                    )

                except Exception:
                    pass

            zout.writestr(file_name, data)

    return output_buffer.getvalue()


def collect_questions(src_bytes):
    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        tmp.write(src_bytes)
        path = tmp.name

    try:
        doc = Document(path)
        questions = []

        for table in doc.tables:
            for row in table.rows:
                questions.append(
                    {
                        "tr": _deep_copy_row(row),
                        "pts": _get_cell_text(row, 2),
                        "preview": _clean_preview_text(_get_cell_text(row, 1)[:180]),
                    }
                )

        return questions

    finally:
        os.unlink(path)


def generate_set(src_bytes, questions, seed, label, shuffle_mode):
    shuffled = questions[:]

    if shuffle_mode in ["Shuffle questions only", "Shuffle questions and options"]:
        random.Random(seed).shuffle(shuffled)

    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        tmp.write(src_bytes)
        path = tmp.name

    try:
        doc = Document(path)
        rows = [row._tr for table in doc.tables for row in table.rows]

        if len(rows) != len(shuffled):
            raise ValueError(
                f"Row mismatch: source has {len(rows)} rows but extracted {len(shuffled)} questions."
            )

        for i, (old_row, q) in enumerate(zip(rows, shuffled)):
            parent = old_row.getparent()
            pos = list(parent).index(old_row)

            new_row = copy.deepcopy(q["tr"])

            _replace_cell_text(new_row, 0, str(i + 1))
            _remove_only_first_leading_number(new_row, 1)

            if shuffle_mode == "Shuffle questions and options":
                _shuffle_options_in_question_cell(new_row, 1, seed + i * 137)

            parent.remove(old_row)
            parent.insert(pos, new_row)

        buffer = io.BytesIO()
        doc.save(buffer)
        raw_docx = buffer.getvalue()

        return _patch_set_label(raw_docx, label)

    finally:
        os.unlink(path)


def build_zip(files):
    buffer = io.BytesIO()

    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
        for filename, file_data in files.items():
            zip_file.writestr(filename, file_data)

    return buffer.getvalue()


st.set_page_config(
    page_title="Exam Set Generator",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)


st.markdown(
    """
<style>
[data-testid="stHeader"] {
    background: transparent !important;
}

header[data-testid="stHeader"] {
    height: 0rem !important;
}

.block-container {
    padding-top: 2rem !important;
}

.stApp {
    background-color: #0b1624;
    color: #f5efe3;
}

[data-testid="stSidebar"] {
    background-color: #0f1b2d;
}

[data-testid="stSidebar"] * {
    color: #f5efe3 !important;
}

[data-testid="stNumberInput"] input {
    background-color: #ffffff !important;
    color: #000000 !important;
    font-weight: 900 !important;
    border: 2px solid #d4a23a !important;
    border-radius: 8px 0 0 8px !important;
}

[data-testid="stNumberInput"] button {
    background-color: #d4a23a !important;
    color: #0d1b2a !important;
    border: 1px solid #d4a23a !important;
    font-weight: 900 !important;
}

[data-testid="stNumberInput"] button svg {
    fill: #0d1b2a !important;
    color: #0d1b2a !important;
    stroke: #0d1b2a !important;
}

[data-testid="stNumberInput"] button:hover {
    background-color: #f0c96a !important;
    color: #0d1b2a !important;
    border: 1px solid #f0c96a !important;
}

[data-testid="stNumberInput"] button:hover svg {
    fill: #0d1b2a !important;
    color: #0d1b2a !important;
    stroke: #0d1b2a !important;
}

[data-testid="stFileUploader"] {
    border: 2px dashed #d4a23a !important;
    border-radius: 14px !important;
    background: #f4f6fa !important;
    padding: 10px !important;
}

[data-testid="stFileUploader"] * {
    color: #111827 !important;
}

.hero-card {
    background: linear-gradient(135deg, #1b314d 0%, #0d1b2a 100%);
    border: 1px solid rgba(212,162,58,.35);
    border-left: 6px solid #d4a23a;
    border-radius: 18px;
    padding: 42px 50px;
    margin-bottom: 34px;
}

.hero-title {
    font-size: 2.4rem;
    font-weight: 900;
    margin-bottom: 14px;
    color: #f5efe3;
}

.hero-sub {
    color: #8da4c0;
    font-size: 1.05rem;
    line-height: 1.8;
}

.sidebar-box {
    background: #132f4d;
    border-radius: 10px;
    padding: 18px;
    margin-top: 18px;
    margin-bottom: 18px;
}

.q-card {
    display: grid;
    grid-template-columns: 44px 1fr auto;
    gap: 14px;
    align-items: start;
    background: rgba(255,255,255,.04);
    border-left: 4px solid #d4a23a;
    border-radius: 10px;
    padding: 14px 16px;
    margin-bottom: 10px;
}

.q-num {
    background: #d4a23a;
    color: #0d1b2a;
    width: 36px;
    height: 36px;
    border-radius: 9px;
    display: flex;
    align-items: center;
    justify-content: center;
    font-weight: 900;
}

.q-body {
    color: #f5efe3;
    line-height: 1.65;
}

.q-pts {
    color: #f0c96a;
    font-weight: 800;
    white-space: nowrap;
}

.stDownloadButton button {
    background: linear-gradient(135deg, #d4a23a, #f0c96a) !important;
    color: #0d1b2a !important;
    font-weight: 900 !important;
    border-radius: 10px !important;
    width: 100%;
}
</style>
""",
    unsafe_allow_html=True,
)


with st.sidebar:
    st.title("⚙️ Configuration")

    st.markdown("### How many question sets do you want?")

    num_sets = st.number_input(
        "Enter number of sets",
        min_value=1,
        max_value=10,
        value=3,
        step=1,
    )

    st.markdown("### Shuffle option")

    shuffle_mode = st.radio(
        "Choose shuffle type",
        [
            "Shuffle questions only",
            "Shuffle questions and options",
        ],
        index=0,
    )

    download_mode = st.radio(
        "Download option",
        ["Download all sets together", "Download single set"],
        index=0,
    )

    st.markdown(
        f"""
        <div class="sidebar-box">
            <b>Generating {num_sets} sets:</b><br><br>
            {' · '.join(SET_LABELS[:num_sets])}<br><br>
            <b>Mode:</b><br>
            {shuffle_mode}
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("---")

    st.markdown(
        """
        <div style="line-height:1.8;">
            <b>Expected Word file format</b><br><br>
            Your docx file should contain questions inside a table:<br><br>
            • Column 0 = question number<br>
            • Column 1 = question body and choices<br>
            • Column 2 = point value<br><br>
            Option shuffling works best when options are written as a., b., c., d. on separate lines.
        </div>
        """,
        unsafe_allow_html=True,
    )


st.markdown(
    """
    <div class="hero-card">
        <div class="hero-title">🎓 Exam Set Generator</div>
        <div class="hero-sub">
            Upload a Word exam document and generate multiple uniquely shuffled,
            print-ready sets with corrected serial numbers, updated set labels,
            and optional answer-option shuffling.
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)


st.markdown("## 📂 Upload Exam Document")

uploaded_file = st.file_uploader(
    "Upload your docx exam file",
    type=["docx"],
    label_visibility="collapsed",
)


if uploaded_file is None:
    st.info("Upload a .docx file to start generating exam sets.")
    st.stop()


src_bytes = uploaded_file.read()

with st.spinner("Parsing document..."):
    try:
        questions = collect_questions(src_bytes)
    except Exception as exc:
        st.error(f"Could not parse file: {exc}")
        st.stop()


if not questions:
    st.warning("No table rows found. Make sure questions are inside a Word table.")
    st.stop()


total_pts = sum(int(q["pts"]) for q in questions if q["pts"].isdigit())

st.success(f"{uploaded_file.name} loaded successfully. {len(questions)} questions detected.")

c1, c2, c3, c4 = st.columns(4)
c1.metric("Questions", len(questions))
c2.metric("Total Points", total_pts)
c3.metric("Sets", num_sets)
c4.metric("Mode", "Q + Opt" if shuffle_mode == "Shuffle questions and options" else "Questions")


base_name = os.path.splitext(uploaded_file.name)[0]

generated_files = {}
previews = {}

with st.spinner("Generating exam sets..."):
    for i in range(num_sets):
        label = SET_LABELS[i]
        seed = 1000 + i * 97

        shuffled_preview = questions[:]
        random.Random(seed).shuffle(shuffled_preview)
        previews[label] = shuffled_preview

        generated_files[f"{base_name}_Set_{label}.docx"] = generate_set(
            src_bytes,
            questions,
            seed,
            label,
            shuffle_mode,
        )


st.markdown("## ⬇️ Download Options")

if download_mode == "Download all sets together":
    zip_bytes = build_zip(generated_files)

    st.download_button(
        label="Download All Sets Together (.zip)",
        data=zip_bytes,
        file_name=f"{base_name}_All_Sets.zip",
        mime="application/zip",
    )


st.markdown("## 📋 Preview Generated Sets")

tabs = st.tabs([f"Set {SET_LABELS[i]}" for i in range(num_sets)])

for i, tab in enumerate(tabs):
    label = SET_LABELS[i]
    file_name = f"{base_name}_Set_{label}.docx"

    with tab:
        for idx, q in enumerate(previews[label], 1):
            st.markdown(
                f"""
                <div class="q-card">
                    <div class="q-num">{idx}</div>
                    <div class="q-body">{q['preview']}...</div>
                    <div class="q-pts">{q['pts']} pts</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        if download_mode == "Download single set":
            st.download_button(
                label=f"Download Set {label} Only (.docx)",
                data=generated_files[file_name],
                file_name=file_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key=f"download_{label}",
            )