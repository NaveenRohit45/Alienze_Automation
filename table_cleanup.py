import re
from copy import deepcopy
from docx.oxml import OxmlElement
from docx.table import Table
from docx.oxml.ns import qn

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}

# =====================================================
# TEXT HELPERS
# =====================================================
def clean_text(s: str) -> str:
    if not s:
        return ""
    s = s.replace("\u00A0", " ")
    s = s.replace("\r", " ").replace("\n", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip().lower()


def extract_row_text(tr) -> str:
    parts = []
    for tag in ("t", "instrText", "delText"):
        for node in tr.findall(f".//w:{tag}", NS):
            if node.text:
                parts.append(node.text)

    txt = clean_text(" ".join(parts))
    txt = re.sub(r"[^a-z0-9 ]+", " ", txt)
    txt = re.sub(r"\s+", " ", txt).strip()
    return txt


def row_text_all(tr) -> str:
    texts = []
    for t in tr.findall(".//w:t", NS):
        if t.text:
            texts.append(t.text)
    return " ".join(texts).strip()


# =====================================================
# ROW DETECTION
# =====================================================
def row_is_principal(tr) -> bool:
    return bool(re.search(r"\bprincipal\b", extract_row_text(tr)))


def row_has_bold(tr) -> bool:
    return tr.find(".//w:rPr/w:b", NS) is not None


def row_is_call_put_options_written(tr) -> bool:
    txt_raw = row_text_all(tr)
    txt_norm = re.sub(r"\s+", " ", txt_raw).strip()

    if "CALL OPTIONS WRITTEN" in txt_norm:
        target = "CALL OPTIONS WRITTEN"
    elif "PUT OPTIONS WRITTEN" in txt_norm:
        target = "PUT OPTIONS WRITTEN"
    else:
        return False

    return row_has_bold(tr) and (target in txt_norm)


def row_is_schedule_written_options(tr) -> bool:
    txt_raw = row_text_all(tr)
    txt_norm = re.sub(r"\s+", " ", txt_raw).strip()
    if not txt_norm.startswith("SCHEDULE OF WRITTEN OPTIONS"):
        return False
    return row_has_bold(tr)


# =====================================================
# PARAGRAPH HELPERS
# =====================================================
def _make_paragraph_from_row(tr) -> OxmlElement:
    p = OxmlElement("w:p")

    runs = tr.findall(".//w:r", NS)
    if not runs:
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = row_text_all(tr)
        r.append(t)
        p.append(r)
        return p

    for r_xml in runs:
        p.append(deepcopy(r_xml))

    return p


def _is_blank_paragraph(el) -> bool:
    if el is None:
        return False
    if not el.tag.endswith("}p"):
        return False
    return not "".join(el.itertext()).strip()


def _insert_blank_paragraph_if_missing(after_el):
    nxt = after_el.getnext()
    if _is_blank_paragraph(nxt):
        return nxt
    p = OxmlElement("w:p")
    after_el.addnext(p)
    return p


# =====================================================
# CORE SPLIT (FORMAT SAFE)
# =====================================================
def _do_split(tbl, split_idx):
    rows = list(tbl.tr_lst)
    if split_idx <= 0 or split_idx >= len(rows):
        return None

    new_tbl = deepcopy(tbl)

    for tr in list(new_tbl.tr_lst[:split_idx]):
        new_tbl.remove(tr)

    for _ in range(len(rows) - split_idx):
        tbl.remove(tbl.tr_lst[split_idx])

    tbl.addnext(new_tbl)
    return new_tbl


# =====================================================
# MAIN TABLE PROCESSOR
# =====================================================
def split_table_like_word(table, table_no=None, debug=False) -> bool:
    tbl = table._tbl
    rows = list(tbl.tr_lst)
    if not rows:
        return False

    # 1) SCHEDULE -> MOVE OUT as PARA
    for i, tr in enumerate(list(tbl.tr_lst)):
        if row_is_schedule_written_options(tr):
            if debug:
                print(f"✅ SCHEDULE moved to paragraph | Table {table_no} Row {i}")

            schedule_p = _make_paragraph_from_row(tr)
            tbl.addprevious(schedule_p)
            _insert_blank_paragraph_if_missing(schedule_p)

            tbl.remove(tr)
            return True

    # 2) PRINCIPAL -> SPLIT BEFORE
    rows = list(tbl.tr_lst)
    for i, tr in enumerate(rows):
        if row_is_principal(tr) and i != 0:
            if debug:
                print(f"✅ PRINCIPAL split BEFORE | Table {table_no} Row {i}")
            new_tbl = _do_split(tbl, i)
            if new_tbl is None:
                return False
            _insert_blank_paragraph_if_missing(tbl)
            return True

    # 3) CALL/PUT -> ROW TO PARA + SPLIT
    rows = list(tbl.tr_lst)
    for i, tr in enumerate(rows):
        if row_is_call_put_options_written(tr):
            if debug:
                print(f"✅ CALL/PUT convert to paragraph | Table {table_no} Row {i}")

            new_p = _make_paragraph_from_row(tr)
            tbl.remove(tr)

            rows2 = list(tbl.tr_lst)
            if i >= len(rows2):
                tbl.addnext(new_p)
                _insert_blank_paragraph_if_missing(new_p)
                return True

            new_tbl = _do_split(tbl, i)
            if new_tbl is None:
                tbl.addnext(new_p)
                _insert_blank_paragraph_if_missing(new_p)
                return True

            blank1 = _insert_blank_paragraph_if_missing(tbl)
            blank1.addnext(new_p)

            blank2 = _insert_blank_paragraph_if_missing(new_p)
            blank2.addnext(new_tbl)

            return True

    return False


# =====================================================
# TABLE FETCH (XML ORDER)
# =====================================================
def get_all_tables_from_body(doc):
    tables = []
    body = doc._body._element
    for child in body.iterchildren():
        if child.tag.endswith("}tbl"):
            tables.append(Table(child, doc))
    return tables


# =====================================================
# EMPTY COLUMN DETECTION
# =====================================================
def _is_effectively_empty_text(text: str) -> bool:
    if text is None:
        return True
    cleaned = re.sub(r"[\s\u00A0]+", "", text)
    return cleaned == ""


def _get_tbl_col_count(tbl) -> int:
    grid = tbl.find("w:tblGrid", NS)
    if grid is not None:
        return len(grid.findall("w:gridCol", NS))

    max_cols = 0
    for tr in tbl.findall("w:tr", NS):
        tc_count = len(tr.findall("w:tc", NS))
        max_cols = max(max_cols, tc_count)
    return max_cols


def _get_grid_span_from_tc(tc) -> int:
    tcPr = tc.find("w:tcPr", NS)
    if tcPr is None:
        return 1
    gs = tcPr.find("w:gridSpan", NS)
    if gs is None:
        return 1

    val = gs.get(qn("w:val"))
    try:
        return int(val)
    except Exception:
        return 1


def _is_vmerge_continue_tc(tc) -> bool:
    tcPr = tc.find("w:tcPr", NS)
    if tcPr is None:
        return False
    vMerge = tcPr.find("w:vMerge", NS)
    if vMerge is None:
        return False
    return vMerge.get(qn("w:val")) == "continue"


def _get_cell_visible_text_tc(tc) -> str:
    parts = []
    for t in tc.findall(".//w:t", NS):
        if t.text:
            parts.append(t.text)
    return "".join(parts)


def detect_empty_columns_from_tbl(tbl) -> list[int]:
    col_count = _get_tbl_col_count(tbl)
    if col_count == 0:
        return []

    used = [False] * col_count

    for tr in tbl.findall("w:tr", NS):
        col_pos = 0
        for tc in tr.findall("w:tc", NS):
            span = _get_grid_span_from_tc(tc)

            if not _is_vmerge_continue_tc(tc):
                cell_txt = _get_cell_visible_text_tc(tc)
                if not _is_effectively_empty_text(cell_txt):
                    for c in range(col_pos, min(col_pos + span, col_count)):
                        used[c] = True

            col_pos += span
            if col_pos >= col_count:
                break

    return [i for i, flag in enumerate(used) if not flag]


# =====================================================
# COLUMN DELETE HELPERS
# =====================================================
def _set_grid_span(tc, span: int):
    tcPr = tc.find("w:tcPr", NS)
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)

    gridSpan = tcPr.find("w:gridSpan", NS)
    if span <= 1:
        if gridSpan is not None:
            tcPr.remove(gridSpan)
        return

    if gridSpan is None:
        gridSpan = OxmlElement("w:gridSpan")
        tcPr.append(gridSpan)

    gridSpan.set(f"{{{W_NS}}}val", str(span))


def delete_columns_by_index(tbl, remove_cols: list[int], debug=False):
    if not remove_cols:
        return

    remove_cols = sorted(set(remove_cols))
    remove_set = set(remove_cols)

    # 1) delete tblGrid columns
    grid = tbl.find("w:tblGrid", NS)
    if grid is not None:
        gridCols = grid.findall("w:gridCol", NS)
        for idx in sorted(remove_cols, reverse=True):
            if 0 <= idx < len(gridCols):
                grid.remove(gridCols[idx])

    # 2) delete/shrink cells row-wise
    for tr in tbl.findall("w:tr", NS):
        col_pos = 0
        tcs = list(tr.findall("w:tc", NS))

        for tc in tcs:
            span = _get_grid_span_from_tc(tc)
            covered_cols = list(range(col_pos, col_pos + span))

            keep_cols = [c for c in covered_cols if c not in remove_set]

            if len(keep_cols) == 0:
                tr.remove(tc)
            elif len(keep_cols) != len(covered_cols):
                _set_grid_span(tc, len(keep_cols))

            col_pos += span


def delete_entire_table(tbl):
    parent = tbl.getparent()
    if parent is not None:
        parent.remove(tbl)


def process_empty_columns_delete(doc, debug=True):
    """
    Rule:
      1) if ALL columns empty -> delete entire table
      2) else delete only the empty columns
    """
    tables = get_all_tables_from_body(doc)

    for t_idx, table in enumerate(tables, start=1):
        tbl = table._tbl
        col_count = _get_tbl_col_count(tbl)
        empty_cols = detect_empty_columns_from_tbl(tbl)

        if not empty_cols:
            if debug:
                print(f"❌ Table {t_idx}: No empty columns")
            continue

        empty_cols_1 = [c + 1 for c in empty_cols]
        print(f"✅ Table {t_idx}: Empty columns (0-based) = {empty_cols}")
        print(f"   Table {t_idx}: Empty columns (1-based) = {empty_cols_1}")

        # CASE 1: ALL empty -> delete table
        if col_count > 0 and len(empty_cols) == col_count:
            print(f"🗑️ Table {t_idx}: ALL columns empty -> deleting entire table")
            delete_entire_table(tbl)
            continue

        # CASE 2: delete only empty columns
        print(f"🧹 Table {t_idx}: deleting empty columns {empty_cols}")
        delete_columns_by_index(tbl, empty_cols, debug=debug)

from copy import deepcopy

def _find_first_text_run(paragraph):
    """
    Return first run element <w:r> that contains <w:t> text.
    """
    for r in paragraph._p.findall(".//w:r", NS):
        t = r.find(".//w:t", NS)
        if t is not None and t.text and t.text.strip():
            return r
    return None


def _insert_dollar_like_number(cell):
    """
    Insert '$' at start of cell with SAME formatting as first number run.
    100% format safe.
    """
    # Ensure a paragraph exists
    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]

    # Find first existing formatted run
    ref_run = _find_first_text_run(p)

    # Create a new run xml
    new_r = OxmlElement("w:r")

    # Copy formatting from ref_run if exists
    if ref_run is not None:
        rPr = ref_run.find("w:rPr", NS)
        if rPr is not None:
            new_r.append(deepcopy(rPr))

    # Add text
    t = OxmlElement("w:t")
    t.text = "$"
    new_r.append(t)

    # Insert at beginning of paragraph
    p._p.insert(0, new_r)


def _norm(s: str) -> str:
    if not s:
        return ""
    s = s.replace("\u00A0", " ")
    s = s.replace("\r", " ").replace("\n", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip()

def _cell_text(cell) -> str:
    return _norm(cell.text or "")

def _is_only_dollar(cell) -> bool:
    # ✅ Only "$" and nothing else
    return _cell_text(cell) == "$"

def _looks_like_number(text: str) -> bool:
    # matches 290,798 or (3,807,841) etc
    t = text.replace(",", "")
    return bool(re.search(r"\d", t))

def _clear_cell_text_only(cell):
    """
    Clear only visible text runs inside the cell (keeps cell formatting).
    """
    for t in cell._tc.findall(".//w:t", NS):
        t.text = ""


def _insert_run_at_cell_start(cell, txt="$"):
    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]

    run = p.add_run(txt)
    r = run._r
    p._p.insert(0, r)

def _row_contains_principal(row) -> bool:
    """
    True if row has the word Principal and other cells are empty-ish.
    """
    texts = [_cell_text(c) for c in row.cells]
    joined = " ".join([t for t in texts if t]).strip().lower()

    if "principal" not in joined:
        return False

    # if row is basically only principal
    non_empty = [t for t in texts if t]
    if len(non_empty) == 1 and non_empty[0].lower() == "principal":
        return True

    # allow Principal with empty others
    if joined.strip() == "principal":
        return True

    return False

def move_dollar_in_principal_sections(doc, debug=False) -> int:
    """
    ✅ Fix ONLY inside Principal sections.
    Moves '$' (alone) into next cell.
    """
    total_moved = 0

    for t_idx, table in enumerate(doc.tables, start=1):
        rows = table.rows
        if not rows:
            continue

        in_principal_section = False

        for r_idx, row in enumerate(rows):
            # Detect start of Principal section
            if _row_contains_principal(row):
                in_principal_section = True
                if debug:
                    print(f"📌 Table {t_idx} Row {r_idx+1}: Principal section detected")
                continue

            # If we hit another big header later, stop (optional safety)
            # You can extend this if needed.
            # Example: schedule starts again -> stop principal scan
            row_join = " ".join([_cell_text(c) for c in row.cells]).lower()
            if in_principal_section and row_join.startswith("schedule of written options"):
                in_principal_section = False

            if not in_principal_section:
                continue

            # Now inside Principal section -> search for '$' alone
            for c in range(len(row.cells) - 1):
                left = row.cells[c]
                right = row.cells[c + 1]

                if _is_only_dollar(left):
                    right_text = _cell_text(right)

                    if _looks_like_number(right_text):
                        # ✅ MOVE
                        _clear_cell_text_only(left)

                        if not right_text.startswith("$"):
                            _insert_dollar_like_number(right)

                        total_moved += 1

                        if debug:
                            print(
                                f"✅ Moved $ | Table {t_idx} Row {r_idx+1} Col {c+1} -> Col {c+2}"
                            )

    if debug:
        print(f"✅ Total $ moved in Principal sections: {total_moved}")

    return total_moved

# =====================================================
# SPLIT ALL TABLES (exported function)
# =====================================================
def split_tables_only(doc, debug=False) -> int:
    split_count = 0
    safety = 0

    while True:
        did_split = False
        tables = get_all_tables_from_body(doc)

        for idx, table in enumerate(tables, start=1):
            if split_table_like_word(table, table_no=idx, debug=debug):
                split_count += 1
                did_split = True
                break

        if not did_split:
            break

        safety += 1
        if safety > 3000:
            print("⚠ Safety stop: too many splits")
            break

    # ✅ after split -> remove empty columns / delete empty tables
    process_empty_columns_delete(doc, debug=True)

    if debug:
        print(f"✅ Total splits: {split_count}")

    return split_count