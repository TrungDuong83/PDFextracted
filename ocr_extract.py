#!/usr/bin/env python3
"""
OCR extraction of table data from image-based PDF.
Columns: Dept | Dept Name | Sub-Dept | Sub-Dept Name | Class | Class Name | Sub-Class | Sub-Class Name
"""

from pdf2image import convert_from_path
import pytesseract
from pytesseract import Output
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import re
import sys
from collections import Counter

PDF_PATH = "CAU_TRUC_PH.pdf"
OUTPUT_PATH = "CAU_TRUC_PH.xlsx"
DPI = 250

HEADERS = ["Dept", "Dept Name", "Sub-Dept", "Sub-Dept Name",
           "Class", "Class Name", "Sub-Class", "Sub-Class Name"]

# NOTE: Col0 (Dept code) and Col1 (Dept Name) are handled specially:
# All words at x < B1 go into a combined "dept region", then split by regex.
# B1 separates the Dept columns from Sub-Dept code.
# Col2 through Col7 use per-page detected boundaries.

# Expected x-range for the 6 remaining | separators (B1..B6)
# B1: DeptName | SubDept
# B2: SubDept | SubDeptName
# B3: SubDeptName | Class
# B4: Class | ClassName
# B5: ClassName | SubClass
# B6: SubClass | SubClassName
BOUNDARY_SEARCH_RANGES = [
    (780, 1020),  # B1
    (1040, 1340), # B2
    (1730, 2010), # B3
    (2060, 2360), # B4
    (2610, 2920), # B5
    (3100, 3380), # B6
]

# Fallback midpoints for each range
FALLBACK_BOUNDS = [(lo + hi) // 2 for lo, hi in BOUNDARY_SEARCH_RANGES]

# Header patterns to skip
HEADER_RE = re.compile(
    r'^\s*(dept\.?|sub[-\s]?dept\.?|class\.?|sub[-\s]?class\.?|name|'
    r'department|tên|mã|phân\s*nhóm|nhóm|suh[-\s]?class\.?)\s*$',
    re.IGNORECASE
)
NOISE_RE = re.compile(r'^[|Í\[\]{}@#\$%\^&\*<>~`_=¦]+$')

CODE_PATTERNS = [
    re.compile(r'^\d{3}$'),
    re.compile(r'^\d{3}-\d{3}$'),
    re.compile(r'^\d{3}-\d{3}-\d{3}$'),
    re.compile(r'^\d{3}-\d{3}-\d{3}-\d{3}$'),
]


def normalize_code(s):
    """Fix common OCR substitutions in numeric codes."""
    s = str(s).strip(' |Í"\'""''.,‡')
    s = re.sub(r'(?<=\d)[Oo](?=\d|$)', '0', s)
    s = re.sub(r'D(?=\d{2})', '0', s)
    s = re.sub(r'(?<=\d)\.(?=\d)', '-', s)
    return s


def detect_col_boundaries(df_words):
    """
    Detect 6 column boundaries (B1..B6) per page.
    For each expected range, pick the highest-frequency pipe cluster.
    """
    pipes = df_words[
        df_words['text'].str.strip().isin(['|', 'Í', '¦']) &
        (df_words['width'] <= 12)
    ]
    if len(pipes) < 12:
        return FALLBACK_BOUNDS

    xs = pipes['left'].values
    xs_r = [int(round(x / 15) * 15) for x in xs]
    counts = Counter(xs_r)

    boundaries = []
    for i, (lo, hi) in enumerate(BOUNDARY_SEARCH_RANGES):
        candidates = [(x, c) for x, c in counts.items() if lo <= x <= hi]
        if candidates:
            best_x = max(candidates, key=lambda t: t[1])[0]
            boundaries.append(best_x)
        else:
            boundaries.append(FALLBACK_BOUNDS[i])

    return boundaries  # [B1, B2, B3, B4, B5, B6]


def assign_col(x, b1, boundaries):
    """
    Assign x-coordinate to column index 0-6.
    col 0: x < B1 (Dept region - code+name combined, split later by regex)
    col 1: B1 ≤ x < B2  (Sub-Dept code)
    col 2: B2 ≤ x < B3  (Sub-Dept name)
    col 3: B3 ≤ x < B4  (Class code)
    col 4: B4 ≤ x < B5  (Class name)
    col 5: B5 ≤ x < B6  (Sub-Class code)
    col 6: x ≥ B6       (Sub-Class name)
    boundaries parameter = [B2, B3, B4, B5, B6]
    """
    if x < b1:
        return 0
    for i, b in enumerate(boundaries):
        if x < b:
            return i + 1
    return 6  # Sub-Class name


def is_header_row(cells):
    non_empty = [c for c in cells if c.strip()]
    if not non_empty:
        return True
    return all(bool(HEADER_RE.match(c)) for c in non_empty)


def split_code_name_cell(text):
    """
    If text = 'CODE name...', return (code, name). Else return (text, '').
    Only for code columns (Sub-Dept, Class, Sub-Class).
    """
    text = text.strip()
    m = re.match(r'^([0-9lIOD]{3}(?:[-.]?[0-9lIOD]{3}){1,3})\s+(.+)$', text)
    if m:
        c = normalize_code(m.group(1))
        n = m.group(2).strip(' |Í"\'')
        if any(p.match(c) for p in CODE_PATTERNS[1:]):
            return c, n
    return normalize_code(text), ''


def parse_dept_region(text):
    """
    Split 'dept-region' text into (dept_code, dept_name).
    Dept code = leading 3-digit number; rest = name.
    """
    text = text.strip()
    m = re.match(r'^[^0-9]*(\d{2,4})\b\s*(.*)', text, re.DOTALL)
    if m:
        code = m.group(1)
        name = m.group(2).strip(' |Í"\'""\u2018\u2019\u201c\u201d')
        # Clean up common prefix noise
        name = re.sub(r'^[.,:;\-\'"]+\s*', '', name)
        return code, name
    return '', text.strip(' |Í"\'\u2018\u2019\u201c\u201d')


def extract_rows_from_page(img):
    """Extract table rows from a single page image."""
    df = pytesseract.image_to_data(
        img, lang='vie', config='--psm 6 --oem 3',
        output_type=Output.DATAFRAME
    )
    df = df[df['conf'] > 0].copy()
    df['text'] = df['text'].astype(str)
    df = df[df['text'].str.strip() != ''].copy()
    if df.empty:
        return []

    # Detect boundaries (need pipe chars for this, before noise filtering)
    boundaries = detect_col_boundaries(df)   # [B1..B6]
    b1 = boundaries[0]

    # Remove noise tokens
    df = df[~df['text'].str.strip().apply(lambda t: bool(NOISE_RE.match(t)))].copy()
    df = df[df['text'].str.strip() != ''].copy()
    if df.empty:
        return []

    df['col_idx'] = df['left'].apply(lambda x: assign_col(x, b1, boundaries[1:]))

    # Group words into rows: cluster by top-y with gap > 30px
    all_tops = sorted(df['top'].unique())
    if not all_tops:
        return []

    row_groups = []
    current = [all_tops[0]]
    for t in all_tops[1:]:
        if t - max(current) <= 30:
            current.append(t)
        else:
            row_groups.append(current)
            current = [t]
    row_groups.append(current)

    results = []
    for group in row_groups:
        y_min = min(group)
        y_max = max(group) + 5
        row_df = df[(df['top'] >= y_min) & (df['top'] <= y_max)].sort_values('left')

        # Collect words per column (0 = dept region, 1-7 = other cols)
        cells = {i: [] for i in range(8)}
        for _, w in row_df.iterrows():
            t = str(w['text']).strip()
            if t and not NOISE_RE.match(t):
                cells[w['col_idx']].append(t)

        # Col 0 = dept region (code + name merged, 8 slots minus col0 and col1)
        # Build an 8-element list where slots 0..7 map to our 8 output columns
        dept_region = ' '.join(cells[0]).strip()

        # Parse dept region into code + name
        dept_code, dept_name = parse_dept_region(dept_region)

        if not re.match(r'^\d{2,4}$', dept_code):
            continue  # not a data row

        # Cells 1..7 map to output columns 2..7 + Sub-Dept name is col 2 (output col 3)
        # Mapping: col_idx 1=SubDept(output 2), 2=SubDeptName(output 3),
        #          3=Class(output 4), 4=ClassName(output 5),
        #          5=SubClass(output 6), 6=SubClassName(output 7)
        # Wait - let me re-check the assign_col mapping:
        #   x < B1 → col_idx=0 (dept region)
        #   B1 ≤ x < B2 → col_idx=1 (Sub-Dept code)
        #   B2 ≤ x < B3 → col_idx=2 (Sub-Dept name)
        #   B3 ≤ x < B4 → col_idx=3 (Class code)
        #   B4 ≤ x < B5 → col_idx=4 (Class name)
        #   B5 ≤ x < B6 → col_idx=5 (Sub-Class code)
        #   x ≥ B6 → col_idx=6...
        # Hmm wait - I have 6 ranges (B1..B6) but need 6 more column groups (cols 1-7, 7 groups)
        # The assign_col function returns 0 for x<B1, then 1..6 for the 6 boundaries
        # But I need 7 output columns (1-7). Let me fix the mapping.

        # The boundaries list has 6 elements [B1,B2,B3,B4,B5,B6]
        # assign_col:
        #   x < B1 → 0 (dept region)
        #   x >= B1 and x < boundaries[1] (B2) → 1
        #   x >= B2 and x < B3 → 2
        #   ...
        #   x >= B6 → col_idx = 6 (the return 7 is wrong, needs fixing)

        # Let me verify: in assign_col, for i,b in enumerate(boundaries):
        #   boundaries[1:] = [B2, B3, B4, B5, B6]
        #   i=0: x < B2 → return 0+1=1
        #   i=1: x < B3 → return 1+1=2
        #   i=2: x < B4 → return 2+1=3
        #   i=3: x < B5 → return 3+1=4
        #   i=4: x < B6 → return 4+1=5
        #   else → return 7
        # So col_idx goes: 0, 1, 2, 3, 4, 5, 7 (missing 6!)
        # That's a bug! Fix: return len(boundaries)+1 at the end

        raw = [' '.join(cells[i]).strip(' |Í"\'""''') for i in range(8)]

        # Skip header rows
        all_cells = [dept_code, dept_name] + raw[1:8]
        if is_header_row(all_cells):
            continue
        if all(c == '' for c in all_cells):
            continue

        # Build final output
        final = [''] * 8
        final[0] = dept_code
        final[1] = dept_name

        # Cols 2,4,6: code columns (sub-dept, class, sub-class) → raw[1,3,5]
        # Cols 3,5,7: name columns → raw[2,4,6]
        # But wait, the mapping col_idx → output col:
        # col_idx=1 → Sub-Dept code (output col 2, index 2)
        # col_idx=2 → Sub-Dept name (output col 3, index 3)
        # col_idx=3 → Class code (output col 4, index 4)
        # col_idx=4 → Class name (output col 5, index 5)
        # col_idx=5 → Sub-Class code (output col 6, index 6)
        # col_idx=6 (should be 7) → Sub-Class name (output col 7, index 7)

        for out_idx, cell_idx in [(2, 1), (3, 2), (4, 3), (5, 4), (6, 5), (7, 6)]:
            final[out_idx] = raw[cell_idx]

        # Post-process code columns: if code+name merged in code col, split them
        for code_out, name_out in [(2, 3), (4, 5), (6, 7)]:
            if final[code_out]:
                code_str, overflow = split_code_name_cell(final[code_out])
                final[code_out] = code_str
                if not final[name_out] and overflow:
                    final[name_out] = overflow

        results.append(final)

    return results


def process_pdf(pdf_path, test_pages=None):
    """Run OCR on all (or first N) pages and return extracted rows."""
    print(f"Converting PDF to images (DPI={DPI})...")
    if test_pages:
        imgs = convert_from_path(pdf_path, dpi=DPI, first_page=1, last_page=test_pages)
    else:
        imgs = convert_from_path(pdf_path, dpi=DPI)

    total = len(imgs)
    print(f"Pages: {total}")

    all_rows = []
    for i, img in enumerate(imgs, 1):
        print(f"  Page {i}/{total}...", end=' ', flush=True)
        rows = extract_rows_from_page(img)
        print(f"{len(rows)} rows")
        all_rows.extend(rows)

    return all_rows


def save_excel(rows, output_path):
    """Write data to Excel with formatted headers."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CAU_TRUC_PH"

    h_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    h_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    h_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx, header in enumerate(HEADERS, 1):
        c = ws.cell(row=1, column=col_idx, value=header)
        c.fill = h_fill
        c.font = h_font
        c.alignment = h_align
    ws.row_dimensions[1].height = 30

    d_font = Font(name="Arial", size=10)
    for row_idx, row_data in enumerate(rows, 2):
        for col_idx, value in enumerate(row_data, 1):
            c = ws.cell(row=row_idx, column=col_idx, value=value)
            c.font = d_font
            c.alignment = Alignment(vertical="center")

    col_widths = [8, 32, 12, 32, 15, 32, 18, 35]
    for col_idx, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    ws.freeze_panes = "A2"
    wb.save(output_path)
    print(f"\nSaved {len(rows)} rows → {output_path}")


if __name__ == "__main__":
    mode = sys.argv[1] if len(sys.argv) > 1 else "test"
    if mode == "test":
        print("=== TEST: first 3 pages ===\n")
        rows = process_pdf(PDF_PATH, test_pages=3)
    else:
        print("=== FULL: all 70 pages ===\n")
        rows = process_pdf(PDF_PATH)

    print(f"\nTotal rows: {len(rows)}")
    print("\n--- Sample (first 15) ---")
    for r in rows[:15]:
        print(r)

    if rows:
        save_excel(rows, OUTPUT_PATH)
