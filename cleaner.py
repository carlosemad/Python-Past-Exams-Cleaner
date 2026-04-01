"""
remove_solutions.py
--------------------
Removes "Solution:" blocks from GIU exam DOCX files.

Install dependency (one time only):
    pip install python-docx

── FOLDER MODE (recommended) ───────────────────────────────────────────────
Process every .docx in a folder automatically:

    python remove_solutions.py --folder path/to/folder [--blank-lines N]

    • Skips files whose name already ends with "-cleaned.docx"
    • Saves each result as:  <original-name>-cleaned.docx  in the same folder
    • Example:
        Exam-CSEN401-SS08.docx  →  Exam-CSEN401-SS08-cleaned.docx

── SINGLE FILE MODE ────────────────────────────────────────────────────────
Process one file:

    python remove_solutions.py input.docx output.docx [--blank-lines N]

── OPTION ──────────────────────────────────────────────────────────────────
    --blank-lines N   Blank lines inserted after each question as answer
                      space, in place of the deleted solution. Default: 8.

── SUPPORTED FORMATS ───────────────────────────────────────────────────────
Format A (SS08, SS09 …):
  • Solution: paragraph has style "Heading 1"
  • Questions use style "List Paragraph"

Format B (SS10, SS11 …):
  • Solution: paragraph has style "Normal" (no explicit style), text = "Solution:"
  • Questions use style "Body Text" or "Normal", starting with a letter + ")"
  • Some questions end with "…Solution:" inline — the "Solution:" suffix and
    everything after it is removed; the question text itself is kept.
"""

import argparse
import os
import re
import subprocess
import sys
import sys

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from lxml import etree
except ImportError:
    print("[ERROR] python-docx is not installed.")
    print("        Run:  pip install python-docx")
    sys.exit(1)


# ── Helpers ──────────────────────────────────────────────────────────────────

def elem_text(el):
    """Return concatenated text of all w:t descendants."""
    return "".join(t.text or "" for t in el.findall(".//" + qn("w:t")))


def elem_style(el):
    """Return the pStyle value of a <w:p>, or None."""
    s = el.find(qn("w:pPr") + "/" + qn("w:pStyle"))
    return s.get(qn("w:val")) if s is not None else None


def is_bold(el):
    return any(
        r.find(qn("w:rPr") + "/" + qn("w:b")) is not None
        for r in el.findall(qn("w:r"))
    )


def make_blank_para():
    """Return a new empty paragraph element to use as answer space."""
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "400")
    pPr.append(spacing)
    p.append(pPr)
    return p


# ── Italic pre-processing ─────────────────────────────────────────────────────

def is_fully_italic(children):
    """
    Return True if the document appears to have been accidentally italicised
    (i.e. the vast majority of non-empty text runs carry the w:i flag).
    We sample up to 100 non-empty runs and check if >= 80% are italic.
    """
    italic = total = 0
    for el in children:
        tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
        if tag != "p":
            continue
        for r in el.findall(qn("w:r")):
            t_el = r.find(qn("w:t"))
            if t_el is None or not (t_el.text or "").strip():
                continue
            rpr  = r.find(qn("w:rPr"))
            total += 1
            if rpr is not None and rpr.find(qn("w:i")) is not None:
                italic += 1
            if total >= 100:
                break
        if total >= 100:
            break
    return total > 0 and (italic / total) >= 0.80


def strip_italic(children):
    """
    Remove the w:i element from every run in the document.
    Mirrors the 'select all then remove italic' step done manually in Word.
    """
    for el in children:
        tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
        if tag != "p":
            continue
        for r in el.findall(qn("w:r")):
            rpr = r.find(qn("w:rPr"))
            if rpr is None:
                continue
            for tag_name in (qn("w:i"), qn("w:iCs")):
                i_el = rpr.find(tag_name)
                if i_el is not None:
                    rpr.remove(i_el)


# ── Format detection ──────────────────────────────────────────────────────────

def detect_format(children):
    """
    Return 'A' or 'B' depending on how Solution: is marked in the document.

    Format A: Solution: paragraph has style Heading1  (SS08, SS09 …)
    Format B: Solution: paragraph has style None/Normal (SS10, SS11 …)
    """
    for el in children:
        tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
        if tag != "p":
            continue
        txt = elem_text(el).strip()
        if txt != "Solution:":
            continue
        st = elem_style(el)
        if st == "Heading1":
            return "A"
        if st is None:
            return "B"
    return "A"  # default


# ── Format A logic (SS08/SS09) ────────────────────────────────────────────────

def is_solution_A(el):
    tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
    return tag == "p" and elem_style(el) == "Heading1" and elem_text(el).strip() == "Solution:"


def is_exercise_heading_A(el):
    tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
    if tag != "p":
        return False
    txt = elem_text(el).strip()
    return txt.startswith("Exercise") and is_bold(el)


def find_question_indices_A(children):
    """
    Pre-compute real question indices for Format A documents.
    (See full explanation in original comments.)
    """
    question_idxs = set()

    # Pass 1
    for i, el in enumerate(children):
        tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
        if tag != "p":
            continue
        if elem_style(el) != "ListParagraph" or not elem_text(el).strip():
            continue
        j = i + 1
        while j < len(children):
            ctag   = children[j].tag.split("}")[1] if "}" in children[j].tag else children[j].tag
            if ctag != "p":
                break
            ctxt   = elem_text(children[j]).strip()
            cstyle = elem_style(children[j])
            if not ctxt:
                j += 1; continue
            if is_solution_A(children[j]):
                question_idxs.add(i); break
            if cstyle == "ListParagraph":
                break
            if is_exercise_heading_A(children[j]):
                break
            j += 1

    # Pass 2 — propagate backwards through Body Text gaps only
    changed = True
    while changed:
        changed = False
        for i, el in enumerate(children):
            if i in question_idxs:
                continue
            tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
            if tag != "p":
                continue
            if elem_style(el) != "ListParagraph" or not elem_text(el).strip():
                continue
            j = i + 1
            has_bodytext_gap = False
            while j < len(children):
                ctag   = children[j].tag.split("}")[1] if "}" in children[j].tag else children[j].tag
                if ctag != "p":
                    break
                ctxt   = elem_text(children[j]).strip()
                cstyle = elem_style(children[j])
                if not ctxt:
                    j += 1; continue
                if cstyle == "Body Text":
                    has_bodytext_gap = True
                    j += 1; continue
                if cstyle == "ListParagraph":
                    if has_bodytext_gap and j in question_idxs:
                        question_idxs.add(i)
                        changed = True
                    break
                break
    return question_idxs


def remove_solutions_A(body, children, blank_lines):
    """Remove solution blocks from a Format A document."""
    question_idxs = find_question_indices_A(children)
    to_remove     = []
    insert_before = {}

    i = 0
    while i < len(children):
        el = children[i]
        if is_solution_A(el):
            sol_start = i
            i += 1
            while i < len(children):
                c   = children[i]
                tag = c.tag.split("}")[1] if "}" in c.tag else c.tag
                if tag == "sectPr":
                    break
                if is_exercise_heading_A(c):
                    break
                if i in question_idxs:
                    break
                i += 1
            to_remove.extend(range(sol_start, i))
            insert_before[sol_start] = [make_blank_para() for _ in range(blank_lines)]
            continue
        i += 1

    _apply_changes(body, children, to_remove, insert_before)
    return len(insert_before)


# ── Format B logic (SS10/SS11) ────────────────────────────────────────────────

def is_solution_standalone_B(el):
    """True for a paragraph whose sole content is 'Solution:' (style=None)."""
    tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
    return (
        tag == "p"
        and elem_style(el) is None
        and elem_text(el).strip() == "Solution:"
    )


def is_exercise_heading_B(el):
    """True for Exercise N(...) paragraphs in Format B."""
    tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
    if tag != "p":
        return False
    return elem_text(el).strip().startswith("Exercise")


def is_question_start_B(el):
    """
    True if this paragraph starts a new question in Format B.
    Questions start with a lowercase letter followed by ')'.
    """
    tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
    if tag != "p":
        return False
    txt = elem_text(el).strip()
    return bool(re.match(r"^[a-z]\)", txt))


def strip_inline_solution(el):
    """
    If a paragraph ends with '…Solution:' inline, remove the 'Solution:'
    suffix from its XML runs, keeping the question text intact.
    Returns True if a suffix was removed.
    """
    txt = elem_text(el).strip()
    if not txt.endswith("Solution:"):
        return False

    # Walk runs in reverse, removing text that forms the ' Solution:' suffix
    to_strip = " Solution:"
    runs = el.findall(".//" + qn("w:r"))
    remaining = to_strip
    for run in reversed(runs):
        t_el = run.find(qn("w:t"))
        if t_el is None or not t_el.text:
            continue
        t = t_el.text
        if remaining and t.endswith(remaining):
            t_el.text = t[: -len(remaining)].rstrip()
            if not t_el.text:
                run.getparent().remove(run)
            remaining = ""
            break
        elif remaining and remaining.endswith(t):
            remaining = remaining[: -len(t)]
            run.getparent().remove(run)
        else:
            # partial overlap — just clear the whole run text
            t_el.text = t[: t.rfind("Solution:")].rstrip()
            if not t_el.text:
                run.getparent().remove(run)
            remaining = ""
            break
    return True


def remove_solutions_B(body, children, blank_lines):
    """Remove solution blocks from a Format B document."""
    to_remove     = []
    insert_before = {}

    i = 0
    while i < len(children):
        el  = children[i]
        tag = el.tag.split("}")[1] if "}" in el.tag else el.tag
        txt = elem_text(el).strip() if tag == "p" else ""

        # ── Case 1: standalone 'Solution:' paragraph ─────────────────────────
        if is_solution_standalone_B(el):
            sol_start = i
            i += 1
            while i < len(children):
                c   = children[i]
                ctag = c.tag.split("}")[1] if "}" in c.tag else c.tag
                if ctag == "sectPr":
                    break
                if is_exercise_heading_B(c):
                    break
                if is_question_start_B(c):
                    break
                if is_solution_standalone_B(c):
                    break
                i += 1
            to_remove.extend(range(sol_start, i))
            insert_before[sol_start] = [make_blank_para() for _ in range(blank_lines)]
            continue

        # ── Case 2: paragraph ending with inline '…Solution:' ────────────────
        if tag == "p" and txt.endswith("Solution:") and txt != "Solution:":
            # Strip the 'Solution:' suffix from the paragraph (keep question)
            strip_inline_solution(el)
            # Delete everything after this paragraph until next question/exercise
            sol_start = i + 1
            i += 1
            while i < len(children):
                c    = children[i]
                ctag = c.tag.split("}")[1] if "}" in c.tag else c.tag
                if ctag == "sectPr":
                    break
                if is_exercise_heading_B(c):
                    break
                if is_question_start_B(c):
                    break
                if is_solution_standalone_B(c):
                    break
                i += 1
            to_remove.extend(range(sol_start, i))
            insert_before[sol_start] = [make_blank_para() for _ in range(blank_lines)]
            continue

        i += 1

    _apply_changes(body, children, to_remove, insert_before)
    return len(insert_before)


# ── Shared apply step ─────────────────────────────────────────────────────────

def _apply_changes(body, children, to_remove, insert_before):
    to_remove_set = set(to_remove)
    new_children  = []
    for idx, el in enumerate(children):
        if idx in insert_before:
            new_children.extend(insert_before[idx])
        if idx not in to_remove_set:
            new_children.append(el)
    for el in list(body):
        body.remove(el)
    for el in new_children:
        body.append(el)



# ── PDF conversion ────────────────────────────────────────────────────────────

def find_libreoffice():
    """Return the path to LibreOffice, or None if not found."""
    for cmd in ("libreoffice", "soffice", "libreoffice7"):
        result = subprocess.run(
            ["where" if sys.platform == "win32" else "which", cmd],
            capture_output=True, text=True
        )
        if result.returncode == 0:
            return result.stdout.strip().splitlines()[0]
    return None


def docx_to_pdf(docx_path: str) -> str:
    """
    Convert a .docx file to PDF using LibreOffice.
    Returns the path to the created PDF.
    Raises RuntimeError if LibreOffice is not found or conversion fails.
    """
    lo = find_libreoffice()
    if lo is None:
        raise RuntimeError(
            "LibreOffice not found. Install it from https://www.libreoffice.org/\n"
            "         On Windows: make sure to tick 'Add to PATH' during install,\n"
            "         or restart your terminal after installing."
        )

    out_dir = os.path.dirname(os.path.abspath(docx_path))
    result  = subprocess.run(
        [lo, "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
        capture_output=True, text=True
    )
    if result.returncode != 0:
        raise RuntimeError(f"LibreOffice conversion failed:\n{result.stderr.strip()}")

    pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
    if not os.path.isfile(pdf_path):
        raise RuntimeError(f"Expected PDF not found at: {pdf_path}")

    return pdf_path


# ── File pipeline ─────────────────────────────────────────────────────────────

def process(input_path: str, output_path: str, blank_lines: int, export_pdf: bool = False):
    print(f"  Reading : {input_path}")
    doc      = Document(input_path)
    body     = doc.element.body
    children = list(body)

    # Auto-fix: if the whole document is italic, strip it before processing
    if is_fully_italic(children):
        strip_italic(children)
        print(f"  Fixed   : document-wide italic removed automatically")

    fmt = detect_format(children)
    print(f"  Format  : {'A (Heading1 style)' if fmt == 'A' else 'B (Normal style)'}")

    if fmt == "A":
        n = remove_solutions_A(body, children, blank_lines)
    else:
        n = remove_solutions_B(body, children, blank_lines)

    doc.save(output_path)
    print(f"  Removed : {n} solution block(s)  ({blank_lines} blank lines each)")
    print(f"  Saved   : {output_path}")

    if export_pdf:
        pdf_path = docx_to_pdf(output_path)
        print(f"  PDF     : {pdf_path}")


# ── Entry point ───────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Remove Solution: blocks from GIU exam DOCX files.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--folder", metavar="DIR",
        help="Process every .docx in this folder. "
             "Output saved as <n>-cleaned.docx (and .pdf if --pdf) in the same folder."
    )
    parser.add_argument("input",  nargs="?", help="Input DOCX  (single-file mode)")
    parser.add_argument("output", nargs="?", help="Output DOCX (single-file mode)")
    parser.add_argument(
        "--blank-lines", type=int, default=8, metavar="N",
        help="Blank lines inserted per solution as answer space (default: 8)"
    )
    parser.add_argument(
        "--pdf", action="store_true",
        help="Also export each cleaned DOCX as a PDF (requires LibreOffice)"
    )
    args = parser.parse_args()

    # ── Folder mode ──────────────────────────────────────────────────────────
    if args.folder:
        folder = args.folder
        if not os.path.isdir(folder):
            print(f"[ERROR] Folder not found: {folder}", file=sys.stderr)
            sys.exit(1)

        docx_files = sorted(
            f for f in os.listdir(folder)
            if f.lower().endswith(".docx")
            and not f.lower().endswith("-cleaned.docx")
        )

        if not docx_files:
            print(f"No .docx files found in: {folder}")
            sys.exit(0)

        print(f"Found {len(docx_files)} file(s) in: {folder}")
        if args.pdf:
            print("PDF export enabled — each cleaned file will also be saved as .pdf")
        print()

        ok, failed = 0, []
        for fname in docx_files:
            input_path  = os.path.join(folder, fname)
            stem        = fname[:-5]
            output_path = os.path.join(folder, f"{stem}-cleaned.docx")

            print(f"{'─' * 55}")
            print(f"  File    : {fname}")
            try:
                process(input_path, output_path, args.blank_lines, args.pdf)
                ok += 1
            except Exception as e:
                print(f"  [ERROR] {e}", file=sys.stderr)
                failed.append(fname)
            print()

        print(f"{'═' * 55}")
        print(f"Done: {ok} succeeded, {len(failed)} failed.")
        if failed:
            print("Failed files:")
            for f in failed:
                print(f"  • {f}")
        return

    # ── Single-file mode ─────────────────────────────────────────────────────
    if not args.input or not args.output:
        parser.print_help()
        print("\n[ERROR] Provide either --folder DIR  or  input.docx output.docx",
              file=sys.stderr)
        sys.exit(1)

    if not os.path.isfile(args.input):
        print(f"[ERROR] Input file not found: {args.input}", file=sys.stderr)
        sys.exit(1)

    print(f"{'─' * 55}")
    process(args.input, args.output, args.blank_lines, args.pdf)


if __name__ == "__main__":
    main()