import os
import re
import zipfile
import shutil
import xml.etree.ElementTree as ET
from copy import deepcopy
from tkinter import Tk, filedialog, messagebox
from docx import Document
from docx.enum.section import WD_SECTION
from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from table_cleanup import split_tables_only, move_dollar_in_principal_sections

# =========================
# Namespaces
# =========================
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"w": W_NS, "r": R_NS}


# =========================
# HEADER HELPERS
# =========================
def extract_header_lines(header_xml_path):
    """
    Extract header text PRESERVING line structure
    """
    lines = []
    tree = ET.parse(header_xml_path)
    root = tree.getroot()

    for p in root.findall(".//w:p", NS):
        parts = []
        for t in p.findall(".//w:t", NS):
            if t.text:
                parts.append(t.text.strip())
        line = " ".join(parts).strip()
        if line:
            lines.append(line)

    return lines

def ensure_custom_styles(doc):
    """
    Ensure Notestitle and Notesdate styles exist in the document.
    If not, create them.
    """

    styles = doc.styles

    # ---------- Notestitle ----------
    if "Notestitle" not in [s.name for s in styles]:
        style = styles.add_style("Notestitle", WD_STYLE_TYPE.PARAGRAPH)
        style.font.name = "Times New Roman"
        style.font.size = Pt(12)
        style.font.bold = True
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        style.paragraph_format.space_after = Pt(6)

    # ---------- Notesdate ----------
    if "Notesdate" not in [s.name for s in styles]:
        style = styles.add_style("Notesdates", WD_STYLE_TYPE.PARAGRAPH)
        style.font.name = "Times New Roman"
        style.font.size = Pt(10)
        style.font.bold = False
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        style.paragraph_format.space_after = Pt(12)

def add_body_title(body, lines):
    """
    Insert header text into BODY with styles for all 4 lines:
      0 - Trust Name        -> Title
      1 - Fund Name         -> Heading1
      2 - Schedule Title    -> Notestitle
      3 - Date              -> Notesdate
    """
    if not lines:
        return

    insert_pos = 0

    for idx, line in enumerate(lines):
        p = ET.Element(f"{{{W_NS}}}p")
        pPr = ET.SubElement(p, f"{{{W_NS}}}pPr")

        # Center alignment
        jc = ET.SubElement(pPr, f"{{{W_NS}}}jc")
        jc.set(f"{{{W_NS}}}val", "center")

        r = ET.SubElement(p, f"{{{W_NS}}}r")
        t = ET.SubElement(r, f"{{{W_NS}}}t")
        t.text = line

        # ✅ Apply styles per line
        if idx == 0:
            set_paragraph_style(p, "Title")        # Trust name
        elif idx == 1:
            set_paragraph_style(p, "Heading1")     # Fund name
        elif idx == 2:
            set_paragraph_style(p, "Notestitle")     # Schedule of Investments
        elif idx == 3:
            set_paragraph_style(p, "Notesdates")     # Date
        else:
            set_paragraph_style(p, "Heading2")

        body.insert(insert_pos, p)
        insert_pos += 1



def remove_repeated_common_header_lines(body):
    """
    Generic deduplication:
    - Any paragraph text that appears more than once
      is considered 'common'
    - Keep only its FIRST occurrence
    """

    paragraphs = list(body.findall("w:p", NS))

    # ---- PASS 1: count paragraph texts ----
    text_counts = {}

    def get_para_text(p):
        texts = [t.text.strip() for t in p.findall(".//w:t", NS) if t.text]
        return " ".join(texts).strip()

    for p in paragraphs:
        text = get_para_text(p)
        if not text:
            continue
        key = text.lower()
        text_counts[key] = text_counts.get(key, 0) + 1

    # ---- PASS 2: remove duplicates ----
    seen = set()

    for p in paragraphs:
        text = get_para_text(p)
        if not text:
            continue
        key = text.lower()

        # only deduplicate if it appears multiple times
        if text_counts.get(key, 0) > 1:
            if key in seen:
                body.remove(p)   # ❌ remove duplicate
            else:
                seen.add(key)    # ✅ keep first



# =========================
# MAIN PIPELINE
# =========================
def split_and_merge_docx(docx_path):
    base = os.path.splitext(os.path.basename(docx_path))[0]
    parent = os.path.dirname(docx_path)
    split_dir = os.path.join(parent, f"{base}_split")
    os.makedirs(split_dir, exist_ok=True)

    # ---------- Extract DOCX ----------
    with zipfile.ZipFile(docx_path, "r") as zin:
        zin.extractall("_tmp_docx")

    # Load document.xml
    doc_xml = "_tmp_docx/word/document.xml"
    tree = ET.parse(doc_xml)
    root = tree.getroot()
    body = root.find("w:body", NS)

    # Load relationships
    rels_tree = ET.parse("_tmp_docx/word/_rels/document.xml.rels")
    rels_root = rels_tree.getroot()

    # ---------- Split sections ----------
    sections = []
    current = []

    for el in list(body):
        current.append(el)
        if el.find(".//w:sectPr", NS) is not None:
            sections.append(current)
            current = []

    if current:
        sections.append(current)

    split_files = []

    # ---------- Create split files ----------
    for idx, elements in enumerate(sections, start=1):
        sec_tmp = os.path.join(split_dir, f"_tmp_section_{idx}")
        shutil.copytree("_tmp_docx", sec_tmp)

        sec_doc_xml = os.path.join(sec_tmp, "word/document.xml")
        sec_tree = ET.parse(sec_doc_xml)
        sec_root = sec_tree.getroot()
        sec_body = sec_root.find("w:body", NS)

        # Clear body
        for child in list(sec_body):
            sec_body.remove(child)

        # Append section content
        for el in elements:
            sec_body.append(deepcopy(el))

        # ---- Extract header lines ----
        header_lines = []
        sectPr = sec_body.find(".//w:sectPr", NS)
        if sectPr is not None:
            hdr_ref = sectPr.find("w:headerReference", NS)
            if hdr_ref is not None:
                rId = hdr_ref.attrib.get(f"{{{R_NS}}}id")
                rel = rels_root.find(f".//*[@Id='{rId}']")
                if rel is not None:
                    header_file = rel.attrib["Target"].replace("/", "")
                    src_header = os.path.join("_tmp_docx", "word", header_file)
                    dst_header = os.path.join(sec_tmp, "word", header_file)
                    shutil.copy(src_header, dst_header)
                    header_lines = extract_header_lines(src_header)

        # ---- Insert header lines into BODY ----
        add_body_title(sec_body, header_lines)

        sec_tree.write(sec_doc_xml, encoding="utf-8", xml_declaration=True)

        # Zip split docx
        out_docx = os.path.join(split_dir, f"{base}_section_{idx}.docx")
        with zipfile.ZipFile(out_docx, "w", zipfile.ZIP_DEFLATED) as zout:
            for foldername, _, filenames in os.walk(sec_tmp):
                for filename in filenames:
                    fpath = os.path.join(foldername, filename)
                    arcname = os.path.relpath(fpath, sec_tmp)
                    zout.write(fpath, arcname)

        shutil.rmtree(sec_tmp)
        split_files.append(out_docx)

    shutil.rmtree("_tmp_docx")

    # =========================
    # MERGE BACK (BODY-ONLY, STABLE)
    # =========================
    merged_doc = Document()
    ensure_custom_styles(merged_doc)
    merged_body = merged_doc._body._element

    for child in list(merged_body):
        merged_body.remove(child)

    def natural_key(s):
        return [int(t) if t.isdigit() else t for t in re.findall(r"\d+|\D+", s)]

    split_files.sort(key=natural_key)

    for i, f in enumerate(split_files):
        d = Document(f)
        # if i > 0:
        #     merged_doc.add_section(WD_SECTION.NEW_PAGE)
        for el in d._body._element:
            merged_body.append(deepcopy(el))


    # 🔥 REMOVE REPEATED COMMON HEADER LINES (GENERIC)
    remove_repeated_common_header_lines(merged_body)

    # Save merged
    merged_path = os.path.join(parent, f"{base}_merged.docx")
    merged_doc.save(merged_path)

    # ✅ split tables in-memory
    splits = split_tables_only(merged_doc, debug=False)
    move_dollar_in_principal_sections(merged_doc, debug=True)
    print(f"\n✅ Split done: {splits}")

    # ✅ save final
    final_path = os.path.join(parent, f"{base}_final.docx")
    merged_doc.save(final_path)

    messagebox.showinfo(
        "Done",
        f"✅ Full pipeline completed\n\n"
        f"Final output file:\n{final_path}"
    )


def set_paragraph_style(p, style_name):
    """
    Assign a Word paragraph style to a paragraph element
    """
    pPr = p.find("w:pPr", NS)
    if pPr is None:
        pPr = ET.SubElement(p, f"{{{W_NS}}}pPr")

    pStyle = pPr.find("w:pStyle", NS)
    if pStyle is None:
        pStyle = ET.SubElement(pPr, f"{{{W_NS}}}pStyle")

    pStyle.set(f"{{{W_NS}}}val", style_name)

# =========================
# UI
# =========================
def choose_file():
    root = Tk()
    root.withdraw()
    fp = filedialog.askopenfilename(
        title="Select DOCX file",
        filetypes=[("Word Documents", "*.docx")]
    )
    if fp:
        split_and_merge_docx(fp)


if __name__ == "__main__":
    choose_file()
