import streamlit as st
import pandas as pd
import json
import os
import time
import math

from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment

st.set_page_config(
    page_title="Feluda Annotator",
    layout="wide"
)

# ==================================================
# FILES
# ==================================================

JSON_FILE = "ফেলুদা_সমগ্র.json"

DATA_DIR = "data"

EXCEL_FILE = os.path.join(DATA_DIR, "annotations.xlsx")

ROWS_PER_PAGE = 50

AUTOSAVE_SECONDS = 60

# ==================================================
# TAGS
# ==================================================

TAGS = [
    "",
    "Dialogue",
    "Character Introduction",
    "Character Description",
    "Detective Reasoning / Deduction",
    "Clue / Evidence",
    "Crime / Threat / Violence",
    "Suspense / Tension",
    "Setting / Scene Description",
    "Travel / Movement",
    "Humour / Wit",
    "Backstory / Exposition",
    "Emotional Reaction",
    "Investigation Action",
    "Narration / Observation",
    "Cultural / Historical Reference",
    "Mystery / Unexplained Event",
]

# ==================================================
# TAG COLORS (for Excel only)
# ==================================================

TAG_COLORS = {
    "Dialogue":                       "BDD7EE",
    "Character Introduction":         "E2CFEF",
    "Character Description":          "D5B6E8",
    "Detective Reasoning / Deduction":"FDE9BE",
    "Clue / Evidence":                "FAD4A0",
    "Crime / Threat / Violence":      "FFBDBD",
    "Suspense / Tension":             "F4CCCC",
    "Setting / Scene Description":    "D9EAD3",
    "Travel / Movement":              "B6D7A8",
    "Humour / Wit":                   "FFF2CC",
    "Backstory / Exposition":         "D9EAD3",
    "Emotional Reaction":             "F4CCCC",
    "Investigation Action":           "FCE5CD",
    "Narration / Observation":        "E6E6E6",
    "Cultural / Historical Reference":"D9D2E9",
    "Mystery / Unexplained Event":    "D9B8FF",
}

# ==================================================
# JSON LOADING
# ==================================================

@st.cache_data
def load_json():
    with open(JSON_FILE, "r", encoding="utf-8") as f:
        return json.load(f)

# ==================================================
# TEXT CLEANING
# ==================================================

def clean_line(line):
    if not isinstance(line, str):
        return ""
    return line.replace("<start>", "").replace("<end>", "").strip()

# ==================================================
# BUILD CORPUS
# ==================================================

@st.cache_data
def build_texts(raw):
    texts = {}
    for story_name, lines in raw["stories"].items():
        cleaned = [clean_line(l) for l in lines if clean_line(l)]
        texts[story_name] = cleaned
    for novel_name, chapters in raw["novels"].items():
        merged = []
        for chapter_no, chapter_lines in chapters.items():
            for line in chapter_lines:
                c = clean_line(line)
                if c:
                    merged.append(f"[Chapter {chapter_no}] {c}")
        texts[novel_name] = merged
    return texts

# ==================================================
# EXCEL STYLING HELPERS
# ==================================================

TITLE_FILL  = PatternFill("solid", fgColor="1F4E79")
HEADER_FILL = PatternFill("solid", fgColor="2F75B6")
WHITE_FONT  = Font(color="FFFFFF", bold=True)
TITLE_FONT  = Font(color="FFFFFF", bold=True, size=13)

# ==================================================
# FORMAT SHEET  (#, Sentence, Annotator Tag)
# ==================================================

def format_sheet(ws, title):
    ws.merge_cells("A1:C1")
    cell = ws["A1"]
    cell.value = title
    cell.fill  = TITLE_FILL
    cell.font  = TITLE_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center")

    for col_num, header in enumerate(["#", "Sentence", "Annotator Tag"], start=1):
        c = ws.cell(row=2, column=col_num)
        c.value = header
        c.fill  = HEADER_FILL
        c.font  = WHITE_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 30
    ws.freeze_panes = "B3"

# ==================================================
# ROW HEIGHT
# ==================================================

def apply_sentence_formatting(ws, row_num, sentence):
    cell = ws.cell(row=row_num, column=2)
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    estimated_lines = max(1, math.ceil(len(str(sentence)) / 80))
    ws.row_dimensions[row_num].height = max(20, estimated_lines * 18)

# ==================================================
# TAG CELL COLOR
# ==================================================

def apply_tag_color(cell, tag):
    if tag and tag in TAG_COLORS:
        cell.fill = PatternFill("solid", fgColor=TAG_COLORS[tag])

# ==================================================
# CREATE WORKBOOK (first run — blank tags)
# ==================================================

def create_workbook(texts):
    os.makedirs(DATA_DIR, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    for title, lines in texts.items():
        ws = wb.create_sheet(title[:31])
        format_sheet(ws, title)
        for idx, sentence in enumerate(lines, start=1):
            row_num = idx + 2
            ws.cell(row_num, 1).value = idx
            ws.cell(row_num, 2).value = sentence
            ws.cell(row_num, 3).value = ""
            apply_sentence_formatting(ws, row_num, sentence)
    wb.save(EXCEL_FILE)

# ==================================================
# MIGRATE EXISTING WORKBOOK
# Only reads existing tags. Does NOT rewrite the whole
# file on every run. Only adds sheets that are missing
# (rare — only if corpus JSON changes).
# ==================================================

def migrate_workbook(texts):
    # Read existing tags without acquiring a write lock
    old_wb   = load_workbook(EXCEL_FILE, read_only=True, data_only=True)
    old_data = {}
    for sheet in old_wb.sheetnames:
        ws = old_wb[sheet]
        sheet_data = {}
        for row in ws.iter_rows(min_row=3, values_only=True):
            if not row or row[0] is None:
                continue
            tag = row[2] if len(row) > 2 else ""
            sheet_data[row[0]] = tag if tag else ""
        old_data[sheet] = sheet_data
    existing_sheets = set(old_wb.sheetnames)
    old_wb.close()

    # Nothing to do if all works already have sheets
    missing = [t for t in texts if t[:31] not in existing_sheets]
    if not missing:
        return

    # Only open for writing if new sheets need to be added
    new_wb = load_workbook(EXCEL_FILE)
    for title in missing:
        lines      = texts[title]
        sheet_name = title[:31]
        ws = new_wb.create_sheet(sheet_name)
        format_sheet(ws, title)
        saved = old_data.get(sheet_name, {})
        for idx, sentence in enumerate(lines, start=1):
            row_num = idx + 2
            tag = saved.get(idx, "")
            ws.cell(row_num, 1).value = idx
            ws.cell(row_num, 2).value = sentence
            c = ws.cell(row_num, 3)
            c.value = tag
            apply_tag_color(c, tag)
            apply_sentence_formatting(ws, row_num, sentence)
    # Atomic write: save to .tmp then replace original
    tmp = EXCEL_FILE + ".tmp"
    new_wb.save(tmp)
    new_wb.close()
    os.replace(tmp, EXCEL_FILE)

# ==================================================
# LOAD SHEET INTO DATAFRAME
# ==================================================

def load_sheet(sheet_name):
    wb = load_workbook(EXCEL_FILE, read_only=True, data_only=True)
    ws = wb[sheet_name]
    records = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[0] is None:
            continue
        tag = str(row[2]) if len(row) > 2 and row[2] else ""
        records.append({
            "#":             row[0],
            "Sentence":      row[1] or "",
            "Annotator Tag": tag if tag in TAGS else "",
        })
    wb.close()
    return pd.DataFrame(records)

# ==================================================
# SAVE CURRENT SHEET ONLY
# Atomic write: save to .tmp then replace original
# so a crash mid-write never corrupts the file.
# ==================================================

def save_sheet(sheet_name, df):
    wb = load_workbook(EXCEL_FILE)
    ws = wb[sheet_name]
    for _, row in df.iterrows():
        row_num = int(row["#"]) + 2
        tag = row["Annotator Tag"]
        c = ws.cell(row=row_num, column=3)
        c.value = tag if tag else ""
        apply_tag_color(c, tag)
    tmp = EXCEL_FILE + ".tmp"
    wb.save(tmp)
    wb.close()
    os.replace(tmp, EXCEL_FILE)

raw   = load_json()
texts = build_texts(raw)

# ==================================================
# SESSION STATE
# ==================================================

for key, default in [
    ("cache",              {}),
    ("dirty",              False),
    ("last_autosave",      time.time()),
    ("current_story",      None),
    ("pending_story",      None),
    ("show_switch_dialog", False),
    ("workbook_ready",     False),
]:
    if key not in st.session_state:
        st.session_state[key] = default

# ==================================================
# BOOT — runs ONCE per session, not on every rerun
# ==================================================

if not st.session_state.workbook_ready:
    os.makedirs(DATA_DIR, exist_ok=True)
    if not os.path.exists(EXCEL_FILE):
        create_workbook(texts)
    else:
        migrate_workbook(texts)
    st.session_state.workbook_ready = True

# ==================================================
# SIDEBAR — story selector
# ==================================================

st.sidebar.title("Feluda Annotator")

if st.session_state.dirty:
    st.sidebar.warning("⚠ Unsaved changes")
else:
    st.sidebar.success("✓ Saved")

story_names    = list(texts.keys())
selected_story = st.sidebar.selectbox("Story / Novel", story_names, key="story_selector")

# ==================================================
# NAVIGATION GUARD
# ==================================================

if st.session_state.current_story is None:
    st.session_state.current_story = selected_story

elif selected_story != st.session_state.current_story:
    if st.session_state.dirty:
        st.session_state.pending_story      = selected_story
        st.session_state.show_switch_dialog = True
        selected_story = st.session_state.current_story
    else:
        st.session_state.current_story = selected_story

# ==================================================
# SWITCH DIALOG
# ==================================================

if st.session_state.show_switch_dialog:
    st.warning("You have unsaved changes. What would you like to do?")
    c1, c2, c3 = st.columns(3)

    if c1.button("Save and Continue"):
        sheet = st.session_state.current_story[:31]
        save_sheet(sheet, st.session_state.cache[sheet])
        st.session_state.dirty              = False
        st.session_state.current_story      = st.session_state.pending_story
        st.session_state.pending_story      = None
        st.session_state.show_switch_dialog = False
        st.rerun()

    if c2.button("Discard"):
        st.session_state.dirty              = False
        st.session_state.current_story      = st.session_state.pending_story
        st.session_state.pending_story      = None
        st.session_state.show_switch_dialog = False
        st.rerun()

    if c3.button("Cancel"):
        st.session_state.pending_story      = None
        st.session_state.show_switch_dialog = False
        st.rerun()

# ==================================================
# ACTIVE STORY
# ==================================================

selected_story = st.session_state.current_story
sheet_name     = selected_story[:31]

# ==================================================
# LOAD SHEET (cached in session)
# ==================================================

if sheet_name not in st.session_state.cache:
    st.session_state.cache[sheet_name] = load_sheet(sheet_name)

df = st.session_state.cache[sheet_name]

# ==================================================
# AUTOSAVE (current sheet only)
# ==================================================

if (
    st.session_state.dirty
    and (time.time() - st.session_state.last_autosave) > AUTOSAVE_SECONDS
):
    save_sheet(sheet_name, df)
    st.session_state.dirty        = False
    st.session_state.last_autosave = time.time()

# ==================================================
# SIDEBAR — filters
# ==================================================

st.sidebar.markdown("---")

search_text      = st.sidebar.text_input("Search sentence")
show_unannotated = st.sidebar.checkbox("Show only unannotated")
jump_to_line     = st.sidebar.number_input("Jump to line", min_value=1, value=1, step=1)

# ==================================================
# FILTER VISIBLE ROWS
# ==================================================

visible_indices = list(df.index)

if search_text:
    s = search_text.lower()
    visible_indices = [i for i in visible_indices
                       if s in str(df.loc[i, "Sentence"]).lower()]

if show_unannotated:
    visible_indices = [i for i in visible_indices
                       if not str(df.loc[i, "Annotator Tag"]).strip()]

# ==================================================
# PAGINATION
# ==================================================

default_page = max(1, (jump_to_line - 1) // ROWS_PER_PAGE + 1)
max_page     = max(1, (len(visible_indices) - 1) // ROWS_PER_PAGE + 1)

page = st.sidebar.number_input(
    "Page",
    min_value=1,
    max_value=max_page,
    value=min(default_page, max_page),
    step=1
)

start_idx    = (page - 1) * ROWS_PER_PAGE
end_idx      = min(start_idx + ROWS_PER_PAGE, len(visible_indices))
page_indices = visible_indices[start_idx:end_idx]

# ==================================================
# PROGRESS STATS
# ==================================================

total_lines  = len(df)
tagged_lines = int(df["Annotator Tag"].astype(bool).sum())

# ==================================================
# MAIN HEADER
# ==================================================

st.title(selected_story)

m1, m2 = st.columns(2)
m1.metric("Total Lines",  total_lines)
m2.metric("Tagged Lines", tagged_lines)

st.progress(tagged_lines / total_lines if total_lines else 0)
st.caption(f"Page {page} of {max_page}")

# ==================================================
# TABLE HEADER
# ==================================================

h1, h2 = st.columns([9, 3])
h1.markdown("**Sentence**")
h2.markdown("**Annotator Tag**")

# ==================================================
# ANNOTATION ROWS
# ==================================================

for idx in page_indices:
    row = df.loc[idx]
    c1, c2 = st.columns([9, 3])

    c1.write(f"{row['#']}. {row['Sentence']}")

    current_tag = str(row["Annotator Tag"])
    if current_tag not in TAGS:
        current_tag = ""

    new_tag = c2.selectbox(
        "Tag",
        TAGS,
        index=TAGS.index(current_tag),
        key=f"tag_{sheet_name}_{idx}",
        label_visibility="collapsed"
    )

    if new_tag != current_tag:
        st.session_state.dirty = True

    df.at[idx, "Annotator Tag"] = new_tag

    st.divider()

# ==================================================
# SIDEBAR — save + download
# ==================================================

st.sidebar.markdown("---")

if st.sidebar.button("💾 Save", use_container_width=True):
    save_sheet(sheet_name, df)
    st.session_state.dirty        = False
    st.session_state.last_autosave = time.time()
    st.sidebar.success("Saved")

with open(EXCEL_FILE, "rb") as f:
    st.sidebar.download_button(
        "⬇ Download Excel",
        data=f,
        file_name="annotations.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )