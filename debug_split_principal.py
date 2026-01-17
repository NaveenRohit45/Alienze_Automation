import os
from tkinter import Tk, filedialog, messagebox
from docx import Document
from table_cleanup import split_tables_only

def run_debug():
    root = Tk()
    root.withdraw()

    fp = filedialog.askopenfilename(
        title="Select DOCX",
        filetypes=[("Word Documents", "*.docx")]
    )
    if not fp:
        return

    doc = Document(fp)
    count = split_tables_only(doc, debug=True)

    out_path = os.path.splitext(fp)[0] + "_final.docx"
    doc.save(out_path)

    messagebox.showinfo("Done", f"✅ Splits: {count}\nSaved:\n{out_path}")

if __name__ == "__main__":
    run_debug()
