#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
BlastHierMatrixApp_v9.pyw

Fixes requested:
1) MERGES (like your template):
   - Merge B2:C2 for "Accession Number"
   - Merge each query ID cell in column B across its 2 rows (cover+identity)

2) MAJOR: AXES MUST BE SYMMETRICAL
   - The X-axis (subjects across row 2) and Y-axis (queries down column B) will contain
     the EXACT SAME ordered list of accessions ("universe"), so the matrix is square.
   - The universe order is:
        a) existing matrix header order (if provided), then
        b) MEGABLAST query order (as primary), then
        c) any remaining query IDs found in DC-MEGABLAST/BLASTN

   - BLAST hits are only used to fill pairs where BOTH query and subject are in the universe.
     (This matches the usual all-vs-all matrix expectation.)

Behavior:
- Inputs: MEGABLAST/DC-MEGABLAST/BLASTN .txt or .zip
- Hierarchical merge per query: MEGA > DC > BLASTN (unique subject accessions)
- Existing matrix optional:
    * If provided: values are preserved (never overwritten) but the sheet is REBUILT
      into the baked layout, with symmetric axes + merges + styles.
    * If not provided: creates a new matrix.
- Fill rules:
    diagonal -> "-"
    no hit in any algorithm -> "NSS"
    hit -> numeric Query Cover and DNA identity
- No auto-mirroring of values: only fills based on BLAST for each direction (query->subject).
  (Matrix is square in labels, not forcibly symmetric in values.)

Requires: openpyxl only.
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import Border, Side, Alignment, Font
from openpyxl.utils import get_column_letter


# =========================
# BAKED-IN MATRIX LAYOUT
# =========================
SUBJECT_HEADER_ROW = 2
SUBJECT_FIRST_COL = 4          # D
QUERY_FIRST_COVER_ROW = 3
QUERY_ID_COL = 2               # B
LABEL_COL = 3                  # C
ROWS_PER_QUERY = 2             # cover + identity

EMPTY_ONLY = {None, ""}        # only these are considered empty


# =========================
# BLAST SUMMARY PARSING
# =========================

@dataclass
class Hit:
    accession: str
    query_cover: str
    perc_ident: str


def detect_algo_from_filename(path: Path) -> str:
    name = path.name.upper()
    if "DC-MEGABLAST" in name:
        return "dc-megablast"
    if "MEGABLAST" in name:
        return "megablast"
    if "BLASTN" in name:
        return "blastn"
    raise ValueError(
        f"Cannot detect algorithm from filename: {path.name} "
        f"(must contain MEGABLAST / DC-MEGABLAST / BLASTN)"
    )


def read_text_or_zip(path: Path) -> str:
    if path.suffix.lower() == ".zip":
        with zipfile.ZipFile(path, "r") as z:
            names = z.namelist()
            txts = [n for n in names if n.lower().endswith(".txt")]
            chosen = txts[0] if txts else names[0]
            with z.open(chosen, "r") as f:
                data = f.read()
        return data.decode(errors="replace")
    return path.read_text(errors="replace")


def parse_percent(val: str) -> float:
    s = str(val).strip()
    if s.endswith("%"):
        s = s[:-1].strip()
    return float(s)


def is_accession_version(s: str) -> bool:
    s = s.strip()
    return bool(
        re.fullmatch(r"[A-Z]{1,4}\d+\.\d+", s) or
        re.fullmatch(r"[A-Z]{1,3}_\d+\.\d+", s) or
        re.fullmatch(r"NZ_[A-Z]{1,4}\d+\.\d+", s) or
        re.fullmatch(r"[A-Z]{2}\d{6}\.\d+", s)
    )


def normalize_query_id(raw: str) -> str:
    raw = raw.strip().strip("|")
    if "|" not in raw:
        return raw
    parts = [p for p in raw.split("|") if p]
    for p in reversed(parts):
        if "." in p and re.search(r"\.\d+$", p):
            return p
    return parts[-1]


def extract_query_id_from_line(line: str) -> Optional[str]:
    s = line.strip()

    # Multi-query format:
    # Query #1: ... Query ID: ref|NC_023009.1 Length: ...
    m = re.match(r"^Query\s+#\d+:\s.*?\bQuery\s+ID:\s*([^\s]+)", s)
    if m:
        return normalize_query_id(m.group(1))

    if s.startswith("Query:"):
        m2 = re.search(r"\bID:\s*([^\s]+)", s)
        if m2:
            return normalize_query_id(m2.group(1))
        rem = s.replace("Query:", "").strip()
        return rem or None

    if s.startswith("Query="):
        rem = s.replace("Query=", "").strip()
        return normalize_query_id(rem.split()[0]) if rem else None

    return None


def find_summary_header_idx(lines: List[str], start_idx: int) -> Optional[int]:
    for i in range(start_idx, len(lines)):
        t = lines[i].strip()
        if t.startswith("Description") and "Accession" in t:
            return i
    return None


def parse_hit_row_from_right(line: str) -> Optional[Hit]:
    tokens = line.strip().split()
    if len(tokens) < 6:
        return None

    accession = tokens[-1].strip()
    if not is_accession_version(accession):
        return None

    qcov = tokens[-5].strip()
    pident = tokens[-3].strip()
    return Hit(accession=accession, query_cover=qcov, perc_ident=pident)


def parse_all_queries_from_report(text: str) -> Tuple[Dict[str, List[Hit]], List[str]]:
    """
    Returns:
      - mapping query_id -> list[Hit]
      - query_order list (in appearance order)
    """
    lines = text.splitlines()
    out: Dict[str, List[Hit]] = {}
    order: List[str] = []

    current_qid: Optional[str] = None
    synthetic_counter = 0

    def ensure_qid() -> str:
        nonlocal synthetic_counter, current_qid
        if current_qid and current_qid.strip():
            if current_qid not in out:
                out[current_qid] = []
                order.append(current_qid)
            return current_qid
        synthetic_counter += 1
        current_qid = f"Query_{synthetic_counter}"
        if current_qid not in out:
            out[current_qid] = []
            order.append(current_qid)
        return current_qid

    i = 0
    while i < len(lines):
        s = lines[i].strip()

        q = extract_query_id_from_line(s)
        if q:
            current_qid = q
            if current_qid not in out:
                out[current_qid] = []
                order.append(current_qid)

        if s.startswith("Sequences producing significant alignments"):
            header_idx = find_summary_header_idx(lines, i)
            if header_idx is None:
                i += 1
                continue

            qid = ensure_qid()

            j = header_idx + 1
            saw_data = False
            while j < len(lines):
                ln = lines[j].rstrip("\n")
                st = ln.strip()

                if st.startswith("Alignments:"):
                    break
                if st == "":
                    if saw_data:
                        break
                    j += 1
                    continue

                hit = parse_hit_row_from_right(ln)
                if hit:
                    out[qid].append(hit)
                    saw_data = True

                j += 1

            i = j
            continue

        i += 1

    return out, order


def hierarchical_merge_per_query(
    mega: Dict[str, List[Hit]],
    dcmega: Dict[str, List[Hit]],
    blastn: Dict[str, List[Hit]],
) -> Dict[str, List[Hit]]:
    qids = set(mega.keys()) | set(dcmega.keys()) | set(blastn.keys())
    merged: Dict[str, List[Hit]] = {}

    for qid in qids:
        seen = set()
        hits: List[Hit] = []
        for src in (mega.get(qid, []), dcmega.get(qid, []), blastn.get(qid, [])):
            for h in src:
                if h.accession in seen:
                    continue
                seen.add(h.accession)
                hits.append(h)
        merged[qid] = hits

    return merged


# =========================
# EXISTING MATRIX READ (PRESERVE VALUES)
# =========================

def read_existing_matrix(ws: Worksheet) -> Tuple[List[str], List[str], Dict[Tuple[str, str, str], object]]:
    """
    Reads an existing matrix in our baked layout:
      - subjects: row 2 from col D onward until blank
      - queries:  col B from row 3 stepping by 2 until blank
      - values: for each (q,s) store cover and identity.

    Returns (subjects_order, queries_order, values_dict)
      values_dict key: (q, s, "cov"|"id")
    """
    subjects: List[str] = []
    col = SUBJECT_FIRST_COL
    while True:
        v = ws.cell(row=SUBJECT_HEADER_ROW, column=col).value
        if v in EMPTY_ONLY:
            break
        subjects.append(str(v).strip())
        col += 1

    queries: List[str] = []
    row = QUERY_FIRST_COVER_ROW
    while True:
        v = ws.cell(row=row, column=QUERY_ID_COL).value
        if v in EMPTY_ONLY:
            break
        queries.append(str(v).strip())
        row += ROWS_PER_QUERY

    values: Dict[Tuple[str, str, str], object] = {}
    subj_to_col = {s: SUBJECT_FIRST_COL + i for i, s in enumerate(subjects)}
    q_to_rows = {q: (QUERY_FIRST_COVER_ROW + i * 2, QUERY_FIRST_COVER_ROW + i * 2 + 1) for i, q in enumerate(queries)}

    for q in queries:
        r_cov, r_id = q_to_rows[q]
        for s in subjects:
            c = subj_to_col[s]
            cov_val = ws.cell(row=r_cov, column=c).value
            id_val = ws.cell(row=r_id, column=c).value
            if cov_val not in EMPTY_ONLY:
                values[(q, s, "cov")] = cov_val
            if id_val not in EMPTY_ONLY:
                values[(q, s, "id")] = id_val

    return subjects, queries, values


# =========================
# REBUILD MATRIX (SYMMETRIC AXES)
# =========================

def build_universe(existing_order: List[str], mega_order: List[str], extra_orders: List[List[str]]) -> List[str]:
    """
    Universe is the ordered list used for BOTH axes.
    """
    seen = set()
    out: List[str] = []

    for x in existing_order:
        if x and x not in seen:
            seen.add(x)
            out.append(x)

    for x in mega_order:
        if x and x not in seen:
            seen.add(x)
            out.append(x)

    for order in extra_orders:
        for x in order:
            if x and x not in seen:
                seen.add(x)
                out.append(x)

    return out


def rebuild_sheet(wb: Workbook, title: str = "Matrix") -> Worksheet:
    """
    Create a fresh sheet (replace existing active).
    """
    if wb.worksheets:
        old = wb.active
        idx = wb.worksheets.index(old)
        wb.remove(old)
        ws = wb.create_sheet(title=title, index=idx)
    else:
        ws = wb.create_sheet(title=title)
    return ws


# =========================
# VISUAL STYLES + MERGES
# =========================

THIN = Side(style="thin")
MED = Side(style="medium")
BORDER_THIN = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_LEFT_MED = Border(left=MED, right=THIN, top=THIN, bottom=THIN)
BORDER_BOTTOM_MED = Border(left=THIN, right=THIN, top=THIN, bottom=MED)
BORDER_LEFT_BOTTOM_MED = Border(left=MED, right=THIN, top=THIN, bottom=MED)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=False)
ALIGN_LEFT_CENTER = Alignment(horizontal="left", vertical="center", wrap_text=False)
FONT_BOLD = Font(bold=True)

def apply_visual_layout_and_merges(ws: Worksheet, universe: List[str]) -> None:
    """
    Applies widths/heights/freeze panes/borders/alignments + required merges.
    universe defines matrix size.
    """
    n = len(universe)
    max_col = SUBJECT_FIRST_COL + n - 1
    max_row = QUERY_FIRST_COVER_ROW + (n * 2) - 1

    # Freeze panes: keep header row and left labels visible
    ws.freeze_panes = "D3"

    # Column widths (close to your template)
    ws.column_dimensions["A"].width = 13.0
    ws.column_dimensions["B"].width = 21.57
    ws.column_dimensions["C"].width = 24.0
    for col in range(SUBJECT_FIRST_COL, max_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 13.0

    # Row heights
    for r in range(1, max_row + 1):
        ws.row_dimensions[r].height = 15.75

    # Merge "Accession Number" B2 with C2
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=3)

    # Merge each query id cell across its two rows (col B)
    for i in range(n):
        r_cov = QUERY_FIRST_COVER_ROW + i * 2
        r_id = r_cov + 1
        ws.merge_cells(start_row=r_cov, start_column=QUERY_ID_COL, end_row=r_id, end_column=QUERY_ID_COL)

    # Header styling
    for c in range(QUERY_ID_COL, max_col + 1):
        cell = ws.cell(row=SUBJECT_HEADER_ROW, column=c)
        cell.alignment = ALIGN_CENTER
        cell.font = FONT_BOLD if c <= LABEL_COL else Font(bold=False)

    # Borders + alignment for grid
    # Header row (row 2)
    for col in range(QUERY_ID_COL, max_col + 1):
        cell = ws.cell(row=2, column=col)
        # medium top and bottom; medium left at D
        left_med = (col == SUBJECT_FIRST_COL) or (col == QUERY_ID_COL)
        if left_med:
            cell.border = Border(left=MED, right=THIN, top=MED, bottom=MED)
        else:
            cell.border = Border(left=THIN, right=THIN, top=MED, bottom=MED)

    # Data rows
    for i in range(n):
        r_cov = QUERY_FIRST_COVER_ROW + i * 2
        r_id = r_cov + 1

        # Col B merged cell (query id)
        qcell = ws.cell(row=r_cov, column=QUERY_ID_COL)
        qcell.alignment = ALIGN_CENTER
        qcell.border = Border(left=MED, right=THIN, top=THIN, bottom=MED)

        # Col C labels
        cov_label = ws.cell(row=r_cov, column=LABEL_COL)
        id_label = ws.cell(row=r_id, column=LABEL_COL)
        cov_label.alignment = ALIGN_LEFT_CENTER
        id_label.alignment = ALIGN_LEFT_CENTER
        cov_label.font = FONT_BOLD
        id_label.font = FONT_BOLD
        cov_label.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
        id_label.border = Border(left=THIN, right=THIN, top=THIN, bottom=MED)

        # Grid cells
        for col in range(SUBJECT_FIRST_COL, max_col + 1):
            # cover row
            c1 = ws.cell(row=r_cov, column=col)
            c1.alignment = ALIGN_CENTER
            c1.border = BORDER_LEFT_MED if col == SUBJECT_FIRST_COL else BORDER_THIN
            # identity row
            c2 = ws.cell(row=r_id, column=col)
            c2.alignment = ALIGN_CENTER
            c2.border = BORDER_LEFT_BOTTOM_MED if col == SUBJECT_FIRST_COL else BORDER_BOTTOM_MED


# =========================
# MATRIX WRITE (DATA)
# =========================

def write_matrix(
    ws: Worksheet,
    universe: List[str],
    preserved: Dict[Tuple[str, str, str], object],
    blast_pairs: Dict[Tuple[str, str, str], float],
) -> Tuple[int, int]:
    """
    Writes a full square matrix using universe for both axes.

    Precedence:
      1) preserved values (existing matrix) if present
      2) blast_pairs values if present
      3) diagonal -> "-"
      4) else -> "NSS"

    Returns (written_from_blast, written_total_cells_numeric)
    """
    # headers
    ws.cell(row=2, column=2).value = "Accession Number"  # merged with C2 later
    # Put subjects (top headers)
    for j, subj in enumerate(universe):
        ws.cell(row=2, column=SUBJECT_FIRST_COL + j).value = subj

    written_from_blast = 0
    written_numeric = 0

    for i, q in enumerate(universe):
        r_cov = QUERY_FIRST_COVER_ROW + i * 2
        r_id = r_cov + 1

        # Query id and labels
        ws.cell(row=r_cov, column=QUERY_ID_COL).value = q  # merged with r_id later
        ws.cell(row=r_cov, column=LABEL_COL).value = "Query Cover (%)"
        ws.cell(row=r_id, column=LABEL_COL).value = "DNA identity (%)"

        for j, s in enumerate(universe):
            c = SUBJECT_FIRST_COL + j

            cov_key = (q, s, "cov")
            id_key = (q, s, "id")

            # Diagonal
            if q == s:
                cov_val = preserved.get(cov_key, "-")
                id_val = preserved.get(id_key, "-")
                ws.cell(row=r_cov, column=c).value = cov_val
                ws.cell(row=r_id, column=c).value = id_val
                continue

            # Coverage
            if cov_key in preserved:
                ws.cell(row=r_cov, column=c).value = preserved[cov_key]
            elif cov_key in blast_pairs:
                ws.cell(row=r_cov, column=c).value = blast_pairs[cov_key]
                written_from_blast += 1
                written_numeric += 1
            else:
                ws.cell(row=r_cov, column=c).value = "NSS"

            # Identity
            if id_key in preserved:
                ws.cell(row=r_id, column=c).value = preserved[id_key]
            elif id_key in blast_pairs:
                ws.cell(row=r_id, column=c).value = blast_pairs[id_key]
                written_from_blast += 1
                written_numeric += 1
            else:
                ws.cell(row=r_id, column=c).value = "NSS"

    return written_from_blast, written_numeric


# =========================
# GUI APP
# =========================

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("HERMES - Hierarchal Evaluation & Ranked Matrix Extraction System")
        self.geometry("1020x680")

        self.in_mega = tk.StringVar()
        self.in_dc = tk.StringVar()
        self.in_blastn = tk.StringVar()

        self.in_existing_xlsx = tk.StringVar()  # OPTIONAL
        self.out_folder = tk.StringVar()
        self.out_name = tk.StringVar(value=" ")

        self._build()

    def _build(self):
        pad = 6

        def add_file_row(r, label, var, browse):
            tk.Label(self, text=label).grid(row=r, column=0, sticky="w", padx=pad, pady=pad)
            tk.Entry(self, textvariable=var, width=86).grid(row=r, column=1, padx=pad, pady=pad)
            tk.Button(self, text="Browse", command=browse).grid(row=r, column=2, padx=pad, pady=pad)

        add_file_row(0, "MEGABLAST (.txt or .zip):", self.in_mega, self.browse_mega)
        add_file_row(1, "DC-MEGABLAST (.txt or .zip):", self.in_dc, self.browse_dc)
        add_file_row(2, "BLASTN (.txt or .zip):", self.in_blastn, self.browse_blastn)
        add_file_row(3, "Existing matrix (.xlsx) [optional]:", self.in_existing_xlsx, self.browse_xlsx)

        tk.Label(self, text="Output folder:").grid(row=4, column=0, sticky="w", padx=pad, pady=pad)
        tk.Entry(self, textvariable=self.out_folder, width=86).grid(row=4, column=1, padx=pad, pady=pad)
        tk.Button(self, text="Browse", command=self.browse_out_folder).grid(row=4, column=2, padx=pad, pady=pad)

        tk.Label(self, text="Output filename:").grid(row=5, column=0, sticky="w", padx=pad, pady=pad)
        tk.Entry(self, textvariable=self.out_name, width=86).grid(row=5, column=1, padx=pad, pady=pad)

        tk.Button(self, text="Run", command=self.run, height=2).grid(row=6, column=1, sticky="ew", padx=pad, pady=pad)

        self.log_box = ScrolledText(self, width=125, height=26)
        self.log_box.grid(row=7, column=0, columnspan=3, padx=pad, pady=pad, sticky="nsew")

        self.grid_rowconfigure(7, weight=1)
        self.grid_columnconfigure(1, weight=1)

    def log(self, msg: str):
        self.log_box.insert(tk.END, msg + "\n")
        self.log_box.see(tk.END)
        self.update_idletasks()

    def browse_mega(self):
        p = filedialog.askopenfilename(title="Select MEGABLAST", filetypes=[("BLAST", "*.txt *.zip"), ("All", "*.*")])
        if p:
            self.in_mega.set(p)

    def browse_dc(self):
        p = filedialog.askopenfilename(title="Select DC-MEGABLAST", filetypes=[("BLAST", "*.txt *.zip"), ("All", "*.*")])
        if p:
            self.in_dc.set(p)

    def browse_blastn(self):
        p = filedialog.askopenfilename(title="Select BLASTN", filetypes=[("BLAST", "*.txt *.zip"), ("All", "*.*")])
        if p:
            self.in_blastn.set(p)

    def browse_xlsx(self):
        p = filedialog.askopenfilename(title="Select existing matrix (optional)", filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
        if p:
            self.in_existing_xlsx.set(p)

    def browse_out_folder(self):
        p = filedialog.askdirectory(title="Select output folder")
        if p:
            self.out_folder.set(p)

    def run(self):
        try:
            p1 = Path(self.in_mega.get().strip())
            p2 = Path(self.in_dc.get().strip())
            p3 = Path(self.in_blastn.get().strip())

            if not p1.exists() or not p2.exists() or not p3.exists():
                messagebox.showerror("Error", "Please select all three BLAST inputs (MEGABLAST, DC-MEGABLAST, BLASTN).")
                return

            algo_map = {}
            for p in (p1, p2, p3):
                algo = detect_algo_from_filename(p)
                if algo in algo_map:
                    raise ValueError(f"Two inputs detected as {algo}. Filenames must include MEGABLAST / DC-MEGABLAST / BLASTN.")
                algo_map[algo] = p

            self.log("=== Step 1: Parsing BLAST reports (all queries) ===")
            mega_map, mega_order = parse_all_queries_from_report(read_text_or_zip(algo_map["megablast"]))
            dc_map, dc_order = parse_all_queries_from_report(read_text_or_zip(algo_map["dc-megablast"]))
            bl_map, bl_order = parse_all_queries_from_report(read_text_or_zip(algo_map["blastn"]))

            self.log(f"Parsed {algo_map['megablast'].name}: {len(mega_map)} queries")
            self.log(f"Parsed {algo_map['dc-megablast'].name}: {len(dc_map)} queries")
            self.log(f"Parsed {algo_map['blastn'].name}: {len(bl_map)} queries")

            self.log("=== Step 2: Hierarchical merge (MEGA > DC-MEGA > BLASTN) ===")
            merged = hierarchical_merge_per_query(mega_map, dc_map, bl_map)

            # Existing matrix (optional) read + preserve
            existing_path = self.in_existing_xlsx.get().strip()
            preserved_values: Dict[Tuple[str, str, str], object] = {}
            existing_order: List[str] = []
            if existing_path:
                self.log("=== Step 3a: Reading existing matrix (preserve values) ===")
                old_wb = load_workbook(existing_path)
                old_ws = old_wb.active
                ex_subjects, ex_queries, ex_vals = read_existing_matrix(old_ws)
                preserved_values = ex_vals
                # Use existing header order as primary
                existing_order = ex_subjects[:] if ex_subjects else ex_queries[:]
                self.log(f"Existing headers: {len(ex_subjects)} subjects; {len(ex_queries)} queries; preserved cells: {len(ex_vals)}")

            # Universe must be symmetric axes
            universe = build_universe(existing_order, mega_order, [dc_order, bl_order])
            if not universe:
                raise ValueError("Could not determine any query IDs for the matrix universe.")

            self.log(f"Universe size (axes): {len(universe)}")
            self.log(f"Universe (first 10): {universe[:10]}")

            # Build BLAST pairs dict ONLY within universe
            universe_set = set(universe)
            blast_pairs: Dict[Tuple[str, str, str], float] = {}

            # Fill from merged hits; keep directional; ignore subjects not in universe
            for qid, hits in merged.items():
                if qid not in universe_set:
                    continue
                for h in hits:
                    s = h.accession
                    if s not in universe_set:
                        continue
                    if s == qid:
                        continue
                    try:
                        qcov = round(parse_percent(h.query_cover), 2)
                        pid = round(float(str(h.perc_ident).strip()), 2)
                    except Exception:
                        continue
                    blast_pairs[(qid, s, "cov")] = qcov
                    blast_pairs[(qid, s, "id")] = pid

            self.log(f"BLAST-derived pairs within universe: {len(set((k[0], k[1]) for k in blast_pairs.keys()))}")

            self.log("=== Step 3b: Creating/rebuilding output workbook ===")
            wb = Workbook()
            ws = rebuild_sheet(wb, title="Matrix")

            # Write matrix with precedence rules
            self.log("=== Step 4: Writing matrix values (preserved > BLAST > NSS) ===")
            written_from_blast, written_numeric = write_matrix(ws, universe, preserved_values, blast_pairs)

            # Styles + merges
            self.log("=== Step 5: Applying visual layout (borders/widths/freeze/merges) ===")
            apply_visual_layout_and_merges(ws, universe)

            self.log(f"Numeric cells written from BLAST (cov+id counts): {written_from_blast}")
            self.log(f"Total numeric cells written (cov+id counts): {written_numeric}")
            self.log(f"Preserved cell entries carried over: {len(preserved_values)}")

            self.log("=== Step 6: Saving workbook ===")
            out_dir = Path(self.out_folder.get().strip())
            if not out_dir.exists():
                messagebox.showerror("Error", "Please select a valid output folder.")
                return
            out_name = self.out_name.get().strip()
            if not out_name.lower().endswith(".xlsx"):
                out_name += ".xlsx"
            out_path = out_dir / out_name
            wb.save(out_path)
            self.log(f"Saved updated matrix to: {out_path}")
            messagebox.showinfo("Done", f"Saved:\n{out_path}")

        except Exception as e:
            self.log(f"ERROR: {e}")
            messagebox.showerror("Error", str(e))


if __name__ == "__main__":
    App().mainloop()
