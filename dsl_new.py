import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
import json


# ---- VARIANT MARKER LISTS ----
ROW_MARKERS = [
    "rows:", "row:", "items in rows:", "items in row:", "item in row:", "item row", "items row",
    "rows, randomise:", "row, randomise:", "rows,randomise:", "row,randomise:"
]
COL_MARKERS = [
    "columns:", "col:", "cols:", "column:", "item in col:", "item in cols:", "item in column:",
    "item in columns:", "items in col:", "items in cols:", "items in column:", "items in columns:",
    "items col:", "items cols:", "items column:", "items columns:",
    "answer in columns:", "answers in columns:", "answer in column:", "answers in column:",
    "answer in cols:", "answers in cols:", "answer in col:", "answers in col:"
]
ROW_MARKERS = [rm.lower() for rm in ROW_MARKERS]
COL_MARKERS = [cm.lower() for cm in COL_MARKERS]


def is_row_marker(t):
    t = t.lower().strip()
    return any(t.startswith(marker) for marker in ROW_MARKERS)


def is_col_marker(t):
    t = t.lower().strip()
    return any(t.startswith(marker) for marker in COL_MARKERS)


# ---- CODES ----
CODES = [
    "[S]", "[M]", "[Open]", "[Txt]", "[S in row]", "[M in row]",
    "[Sgrid]", "[Mgrid]", "[S randomize]", "[M randomize]",
    "[S, randomize]", "[M, randomize]", "[Numeric]", "[Hidden]",
    "[OE]", "[T]"
]
CODES_SET = set(code.lower() for code in CODES)
S_VARIANTS = {'s', 'sf', 'sfixed', 's,f', 's fixed'}
O_VARIANTS = {'o', 'of', 'ofixed', 'o,f', 'o fixed'}
GRID_CODES = {"[s in row]", "[m in row]", "[sgrid]", "[mgrid]"}


# Stateful flags for skipping logic (reset per file)
skip_block = False
scripter_paren_block = False
missing_q_counter = 1
seen_question_ids = dict()


def is_coded_question(line):
    if not line:
        return False
    return any(code.lower() in line.lower() for code in CODES)


def is_section_header(line):
    line = line.strip()
    if is_coded_question(line):
        return False
    if re.match(r"^[IVXLCDM]+\.\s", line):
        return True
    if re.match(r"^[A-Z]{1,2}\.\s", line):
        return True
    if re.match(r"^[A-Z]\s{1,3}[A-Z]", line):
        return True
    return False


def is_numbered_option(line):
    return bool(re.match(r"^\d+\.\s+", line.strip()))


def clean_option_text(line):
    # Remove trailing (scripter:...) parentheticals at the end of a line
    line = re.sub(r'\(\s*scripter:.*\)$', '', line, flags=re.IGNORECASE)

    def norm(match):
        tag_inner = match.group(1).strip().lower().replace(',', '').replace(' ', '')
        bracketed_str = f"[{match.group(1).strip()}]"
        if bracketed_str.lower() in CODES_SET:
            return bracketed_str  # preserve as-is
        elif tag_inner in S_VARIANTS:
            return "[SF]"
        elif tag_inner in O_VARIANTS:
            return "[OF]"
        else:
            return f"[[{match.group(1).strip()}]]"

    line = re.sub(r"\[([^\[\]]+)\]", norm, line)
    line = re.sub(r"\[\[.*?\]\]", "", line)
    line = re.sub(r"<[^<>]*>", "", line)
    return line.strip()


def should_skip_line(cleaned_line):
    global skip_block, scripter_paren_block
    lower = cleaned_line.lower().strip()
    if not cleaned_line:
        return True

    # Scripter: ... Base: block skipping
    if "scripter:" in lower:
        skip_block = True
        return True
    if skip_block:
        if "base:" in lower or "selection:" in lower:
            skip_block = False
        return True

    # SKIP blocks in parentheses starting with (scripter:
    if lower.startswith("(scripter:") or lower.startswith("( scripter:"):
        scripter_paren_block = True
        return True
    if scripter_paren_block:
        if lower == ")":
            scripter_paren_block = False
        return True

    if "base:" in lower or "selection:" in lower:
        return True
    if is_section_header(cleaned_line):
        return True
    return False


def extract_question_fields(header_text):
    global missing_q_counter, seen_question_ids
    orig_text = header_text.strip()
    code_match = None
    matches = list(re.finditer(r'\[([^\[\]]+)\]', orig_text))
    if matches:
        code_match = matches[-1]
    if code_match:
        code_full = f"[{code_match.group(1).strip()}]"
        code_clean = code_full
    else:
        code_full, code_clean = '[Unknown]', '[Unknown]'
    pre_code = orig_text
    if code_match:
        pre_code = orig_text[:code_match.start()].strip()
    id_match = re.match(r'^([\w\d]+)\.\s*(.*)', pre_code)
    if id_match:
        question_id = id_match.group(1)
        marker_text = id_match.group(2).strip()
    else:
        m = re.match(r'^([\w\d_]+)\s+(.*)', pre_code)
        if m and not m.group(2).strip().startswith('['):
            question_id = m.group(1)
            marker_text = m.group(2).strip()
        elif pre_code:
            question_id = pre_code
            marker_text = pre_code
        else:
            question_id = f"_Mrk_Q{missing_q_counter}_"
            missing_q_counter += 1
            marker_text = question_id
    if not question_id:
        question_id = f"_Mrk_Q{missing_q_counter}_"
        missing_q_counter += 1
    if not marker_text:
        marker_text = question_id
    qid_base = question_id.strip()
    if qid_base not in seen_question_ids:
        seen_question_ids[qid_base] = 1
        qid_final = qid_base
    else:
        seen_question_ids[qid_base] += 1
        qid_final = f"{qid_base}_{seen_question_ids[qid_base]}"
    return (qid_final, marker_text.strip(), code_clean)


def parse_grid_block(lines):
    in_rows = False
    in_cols = False
    row_opts = []
    col_opts = []
    for line in lines:
        t = line.strip()
        if not t:
            continue
        if is_row_marker(t):
            in_rows = True
            in_cols = False
            continue
        if is_col_marker(t):
            in_cols = True
            in_rows = False
            continue
        if in_rows or (not in_rows and not in_cols):
            if not is_row_marker(t) and not is_col_marker(t):
                row_opts.append(t)
        elif in_cols:
            t = re.sub(r"^\d+\.*\s*", "", t)
            col_opts.append(t)
    return row_opts, col_opts


def extract_paragraphs_from_table(table):
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                yield para
    yield None


# ------------- Formatting-preserving helpers -------------


def flatten_para_runs(para):
    chars = []
    styles = []
    for run in para.runs:
        txt = run.text or ""
        if not txt:
            continue
        st = {
            'bold': True if run.bold else False,
            'italic': True if run.italic else False,
            'underline': True if (run.underline is True) else False,
            'font_name': run.font.name if run.font else None,
            'font_size': run.font.size if run.font else None,
            'color_rgb': run.font.color.rgb if (run.font and run.font.color and hasattr(run.font.color, "rgb")) else None,
        }
        for ch in txt:
            chars.append(ch)
            styles.append(dict(st))
    return ''.join(chars), styles


def map_cleaned_to_styles(original_text, cleaned_text, styles):
    oi = 0
    ci = 0
    out_chars = []
    out_styles = []
    while oi < len(original_text) and ci < len(cleaned_text):
        if original_text[oi] == cleaned_text[ci]:
            out_chars.append(original_text[oi])
            out_styles.append(styles[oi])
            oi += 1
            ci += 1
        else:
            oi += 1
    while ci < len(cleaned_text):
        out_chars.append(cleaned_text[ci])
        out_styles.append({
            'bold': False,
            'italic': False,
            'underline': False,
            'font_name': None,
            'font_size': None,
            'color_rgb': None
        })
        ci += 1
    return out_chars, out_styles


def group_runs(chars, styles):
    runs = []
    if not chars:
        return runs
    buf = [chars[0]]
    curr = styles[0]
    for ch, st in zip(chars[1:], styles[1:]):
        if all([
            st.get('bold') == curr.get('bold'),
            st.get('italic') == curr.get('italic'),
            st.get('underline') == curr.get('underline'),
            st.get('font_name') == curr.get('font_name'),
            st.get('font_size') == curr.get('font_size'),
            st.get('color_rgb') == curr.get('color_rgb'),
        ]):
            buf.append(ch)
        else:
            runs.append((''.join(buf), curr))
            buf = [ch]
            curr = st
    runs.append((''.join(buf), curr))
    return runs


def write_runs_to_paragraph(para, runs):
    for txt, st in runs:
        if not txt:
            continue
        r = para.add_run(txt)
        if st.get('bold'):
            r.bold = True
        if st.get('italic'):
            r.italic = True
        if st.get('underline'):
            r.underline = True
        if st.get('font_name'):
            r.font.name = st.get('font_name')
        if st.get('font_size'):
            r.font.size = st.get('font_size')
        if st.get('color_rgb'):
            r.font.color.rgb = st.get('color_rgb')


# ---------------------------------------------------------


def process_file_content(input_file, output_file_name):
    print(f"DEBUG: process_file_content called with:")
    print(f"  input_file (type): {type(input_file)}, value: {input_file}")
    print(f"  output_file_name (type): {type(output_file_name)}, value: {output_file_name}")

    global missing_q_counter, seen_question_ids
    missing_q_counter = 1
    seen_question_ids = dict()

    doc = Document(input_file)
    new_doc = Document()
    questions_metadata = []

    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P

    elements = list(doc.element.body.iterchildren())
    paragraph_list = []
    for elem in elements:
        if isinstance(elem, CT_P):
            from docx.text.paragraph import Paragraph
            para = Paragraph(elem, doc)
            paragraph_list.append(para)
        elif isinstance(elem, CT_Tbl):
            from docx.table import Table
            table = Table(elem, doc)
            for para in extract_paragraphs_from_table(table):
                if para is not None:
                    paragraph_list.append(para)

    N = len(paragraph_list)
    idx = 0

    while idx < N:
        para = paragraph_list[idx]
        text = para.text.strip() if para else ""
        if para is None or is_section_header(text):
            idx += 1
            continue
        if not is_coded_question(text):
            idx += 1
            continue

        # Copy header with formatting preserved
        header_p = new_doc.add_paragraph()
        for run in para.runs:
            frag = header_p.add_run(run.text or "")
            frag.bold = run.bold
            frag.italic = run.italic
            frag.underline = run.underline
            if run.font:
                if run.font.name:
                    frag.font.name = run.font.name
                if run.font.size:
                    frag.font.size = run.font.size
                if run.font.color and hasattr(run.font.color, "rgb") and run.font.color.rgb:
                    frag.font.color.rgb = run.font.color.rgb

        qid, marker, qtype = extract_question_fields(text)
        new_doc.add_paragraph(f"Question_ID: {qid}")
        new_doc.add_paragraph(f"Question_ID_marker_text: {marker}")
        new_doc.add_paragraph(f"Question_ID_type: {qtype}")

        idx += 1
        is_hidden = "[hidden]" in text.lower()

        block_paras = []
        while idx < N:
            next_para = paragraph_list[idx]
            if next_para is None:
                idx += 1
                break
            next_text = next_para.text.strip()
            if is_coded_question(next_text) or is_section_header(next_text):
                break

            cleaned = clean_option_text(next_text)
            if should_skip_line(cleaned):
                idx += 1
                continue

            block_paras.append((next_para, cleaned))
            idx += 1

        question_text = None
        option_lines = []
        cleaned_lines_only = [cl for _, cl in block_paras if cl]

        if is_hidden:
            if cleaned_lines_only and (cleaned_lines_only[0].endswith("?") or len(cleaned_lines_only) == 1):
                question_text = cleaned_lines_only[0]
                option_lines = cleaned_lines_only[1:]
            else:
                question_text = None
                option_lines = cleaned_lines_only
        else:
            if cleaned_lines_only:
                question_text = cleaned_lines_only[0]
                option_lines = cleaned_lines_only[1:]

        json_question = {
            "Question_ID": qid,
            "Question_ID_marker_text": marker,
            "Question_ID_type": qtype,
            "Header": text
        }

        def write_cleaned_line_from_para(cleaned_str, orig_para, add_suffix_QE=False):
            orig_text, styles = flatten_para_runs(orig_para)
            out_chars, out_styles = map_cleaned_to_styles(orig_text, cleaned_str, styles)
            runs = group_runs(out_chars, out_styles)
            p = new_doc.add_paragraph()
            write_runs_to_paragraph(p, runs)
            if add_suffix_QE:
                p.add_run(" [QE]")

        # Write question with formatting
        if is_hidden:
            if question_text and question_text.strip():
                if block_paras:
                    write_cleaned_line_from_para(question_text.strip(), block_paras[0][0], add_suffix_QE=False)
                json_question["Question"] = question_text.strip()
        else:
            if question_text:
                if block_paras:
                    write_cleaned_line_from_para(question_text.strip(), block_paras[0][0], add_suffix_QE=True)
                json_question["Question"] = question_text.strip() + " [QE]"

        # Grids and options
        if qtype.lower() in GRID_CODES:
            row_opt, col_opt = parse_grid_block(option_lines)
            json_question["row_options"] = row_opt
            json_question["col_options"] = col_opt

            if row_opt:
                new_doc.add_paragraph("ROW OPTIONS:")
                ro_i = 0
                for orig_para, cleaned in block_paras:
                    if ro_i >= len(row_opt):
                        break
                    if cleaned == row_opt[ro_i]:
                        p = new_doc.add_paragraph()
                        o_text, o_styles = flatten_para_runs(orig_para)
                        oc, os = map_cleaned_to_styles(o_text, cleaned, o_styles)
                        runs = group_runs(oc, os)
                        write_runs_to_paragraph(p, runs)
                        ro_i += 1
                while ro_i < len(row_opt):
                    new_doc.add_paragraph(row_opt[ro_i])
                    ro_i += 1

            if col_opt:
                new_doc.add_paragraph("COLUMN OPTIONS:")
                co_i = 0
                for orig_para, cleaned in block_paras:
                    if co_i >= len(col_opt):
                        break
                    if cleaned == col_opt[co_i]:
                        p = new_doc.add_paragraph()
                        o_text, o_styles = flatten_para_runs(orig_para)
                        oc, os = map_cleaned_to_styles(o_text, cleaned, o_styles)
                        runs = group_runs(oc, os)
                        write_runs_to_paragraph(p, runs)
                        co_i += 1
                while co_i < len(col_opt):
                    new_doc.add_paragraph(col_opt[co_i])
                    co_i += 1

        else:
            if option_lines:
                json_question["Options"] = option_lines
                oi = 0
                for orig_para, cleaned in block_paras:
                    if oi >= len(option_lines):
                        break
                    if cleaned == option_lines[oi]:
                        p = new_doc.add_paragraph()
                        o_text, o_styles = flatten_para_runs(orig_para)
                        oc, os = map_cleaned_to_styles(o_text, cleaned, o_styles)
                        runs = group_runs(oc, os)
                        write_runs_to_paragraph(p, runs)
                        oi += 1
                while oi < len(option_lines):
                    new_doc.add_paragraph(option_lines[oi])
                    oi += 1

        questions_metadata.append(json_question)

    new_doc.save(output_file_name)

    # Ensure output_file_name is still a string before saving JSON
    if not isinstance(output_file_name, str):
        raise TypeError(f"output_file_name expected to be str but got {type(output_file_name)}")

    json_outfile = os.path.splitext(output_file_name)[0] + ".json"
    try:
        with open(json_outfile, 'w', encoding='utf-8') as f:
            json.dump(questions_metadata, f, indent=2, ensure_ascii=False)
    except Exception as json_e:
        print(f"Error saving JSON file '{json_outfile}': {json_e}")


def process_file():
    file_paths = filedialog.askopenfilenames(
        title="Select Word Document(s)",
        filetypes=[("Word Documents", "*.docx")]
    )
    print("DEBUG: Selected file_paths from dialog:", file_paths)

    if not file_paths:
        print("DEBUG: No files selected.")
        return

    def flatten_file_paths(paths):
        flat = []
        for p in paths:
            if isinstance(p, (list, tuple)):
                flat.extend(flatten_file_paths(p))
            else:
                flat.append(p)
        return flat

    file_paths = flatten_file_paths(file_paths)
    print("DEBUG: Flattened file_paths:", file_paths)

    for file_path in file_paths:
        print(f"DEBUG: Processing file_path: {file_path} - type: {type(file_path)}")

        if not isinstance(file_path, str):
            print(f"DEBUG: Skipping invalid file_path: {file_path}")
            continue

        output_path = os.path.splitext(file_path)[0] + "_final_question_blocks.docx"

        try:
            process_file_content(file_path, output_path)
            messagebox.showinfo(
                "Done",
                f"Processed:\n{file_path}\n\n"
                f"Output saved as:\n{output_path}\n\n"
                "✔️ (scripter: ...) blocks skipped\n"
                "✔️ [Hidden]: prompt only if first line is a question\n"
                "✔️ Option parenthetical (scripter:...) cleaned\n"
                "✔️ JSON export + Word block logic as required\n"
                "✔️ Bold/Italic/Underline preserved"
            )
        except Exception as e:
            print(f"ERROR: Exception occurred while processing {file_path}:\n{e}")
            import traceback
            traceback.print_exc()
            messagebox.showerror("Error", f"Error processing {file_path}:\n{str(e)}")


def create_gui():
    root = tk.Tk()
    root.title("Extract Coded Questions Only (Word + JSON)")
    root.geometry("960x360")
    label = tk.Label(
        root,
        text=(
            "This tool extracts coded question blocks to a new Word file AND saves metadata as JSON.\n\n"
            "- [Hidden]: prompt only if first line is a question (ends with ?) or only line.\n"
            "- Skips (scripter:...) and Scripter:...Base: blocks.\n"
            "- Cleans parenthetical scripter: text at end of options.\n"
            "- Grids output as row_options/col_options in JSON.\n"
            "- Preserves bold/italic/underline formatting."
        ),
        pady=15, wraplength=900, justify="left"
    )
    label.pack()
    btn = tk.Button(root, text="Select DOCX File(s)...", command=process_file, padx=18, pady=7)
    btn.pack()
    root.mainloop()


if __name__ == "__main__":
    create_gui()
