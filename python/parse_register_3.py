"""
STEP 1 — Parse Marked Register PDF into Excel
═══════════════════════════════════════════════
Extracts elector data from a two-column scanned polling station register PDF
and writes it to a structured .xlsx spreadsheet.

Usage:
    python step1_parse_register_pdf.py

Configuration:
    Edit PDF_PATH, OUT_PATH, POLLING_DISTRICT, and KNOWN_ROADS below
    before running on a new ward/polling district file.

Dependencies:
    pip install pdfplumber openpyxl

Background:
    The KNC-61 register PDFs are scanned two-column pages. pdfplumber's
    text extraction merges columns by default, so each page is cropped
    into left and right halves before extracting text. Road headers are
    detected using a known-roads list from the street index on page 2.

Outputs:
    An .xlsx file with two tabs:
      - Eligibility Key  : official letter code table + row colour key + canvassing guide
      - Register Data    : one row per elector with all extracted fields
"""

import pdfplumber
import argparse
import re
import difflib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


#Arg parsing
def make_arg_parser():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "-pd",
        "--polling-district",
        type=str
    )

    parser.add_argument(
        "-y",
        "--year",
        type=int,
    )

    parser.add_argument(
        "-t",
        "--election-type",
        type=str
    )

    parser.add_argument(
        "-w",
        "--ward",
        type=str,
    )

    parser.add_argument(
        "-s",
        "--section",
        type=int,
    )

    parser.add_argument(
        "-p",
        "--page",
        type=int,
    )

    parser.add_argument(
        "-c",
        "--constituency",
        type=str,
    )

    parser.add_argument(
         "-mp",
         "--max-page",
         type=int,
    )

    parser.add_argument(
       "-kr",
       "--known-roads",
       type=str,
    )

    return parser


arg_parser = make_arg_parser()
args = arg_parser.parse_args()

# ─────────────────────────────────────────────
# CONFIGURATION — edit these for each new file
# ─────────────────────────────────────────────

PDF_PATH         = f'/home/nathaniel/marked/{args.constituency}/raw/{args.ward}/{args.year}/{args.polling_district.lower()}/{args.polling_district}-{args.section}-{args.page}.pdf'
XLSX_PATH         = f'/home/nathaniel/marked/{args.constituency}/{args.ward}/{args.year}/{args.polling_district.lower()}-{args.section}-{args.page}.xlsx'
POLLING_DISTRICT = args.polling_district   # From title page, e.g. "Polling District – KNC"
YEAR             = args.year
ELECTION_TYPE    = args.election_type

# Road names from the street index on page 2 of the PDF.
# Add / remove roads to match each ward's street index.
KNOWN_ROADS = args.known_roads.split(',')
print(f"PDF: {PDF_PATH}")
print(f"Roads: {KNOWN_ROADS}")
print(f"Roads: {args.known_roads}")


# ─────────────────────────────────────────────
# SKIP PATTERNS — lines to ignore in the PDF
# ─────────────────────────────────────────────

SKIP_PATTERNS = [
    r'Leicester\s+(City\s+)?Council',
    r'Register of Electors',
    r'Mayoral',
    r'City Council Elections',
    r'Polling Station Register',
    r'Station No\.',
    rf'{POLLING_DISTRICT}-\d+\s*/\s*{POLLING_DISTRICT}',
    r'^Page\s+\d+$',
]

print("Parsing function")


# ─────────────────────────────────────────────
# PARSING FUNCTIONS
# ─────────────────────────────────────────────

def should_skip(line):
    for pat in SKIP_PATTERNS:
        if re.search(pat, line, re.IGNORECASE):
            return True
    return False


def detect_road(text_chunk):
    """
    Return the road name if this line is a road header, else None.
    Strips spaces and uses fuzzy matching to tolerate OCR spelling
    mistakes (e.g. 'Hoimfield Road' or 'Holrnfield Road').
    """
    clean_no_spaces = re.sub(r'\W+', '', text_chunk).lower()

    # Ignore tiny strings that might falsely trigger the fuzzy matcher
    if len(clean_no_spaces) < 8:
        return None

    for road in sorted(KNOWN_ROADS, key=len, reverse=True):
        road_no_spaces = re.sub(r'\W+', '', road).lower()

        # 1. Direct match without spaces
        if road_no_spaces in clean_no_spaces:
            return road

        # 2. Flexible match (handling single vs double letter OCR glitches)
        road_flex = re.sub(r'([a-z])\1', r'\1', road_no_spaces)
        clean_flex = re.sub(r'([a-z])\1', r'\1', clean_no_spaces)
        if road_flex in clean_flex:
            return road

        # 3. Fuzzy match (sliding window to catch 1-2 letter typos)
        if len(clean_no_spaces) >= len(road_no_spaces):
            for i in range(len(clean_no_spaces) - len(road_no_spaces) + 1):
                window = clean_no_spaces[i:i+len(road_no_spaces)]
                window_ratio = difflib.SequenceMatcher(None, road_no_spaces, window).ratio()

                # An 85% match safely tolerates ~2 misspelled characters
                if window_ratio > 0.85:
                    return road

    return None

FLAT_PATTERN = re.compile(
    r'(?P<flat>(?:(?:Ground|First|Second|Third|Half|Attic|Basement)\s+(?:Floor|Room)?\s*|'
    r'Basement\s+)?'
    r'(?:Flat|Apartment)\b[^\w]*(?:[\w\d/]+)?)',
    re.IGNORECASE
)

# Elector line pattern:
#   [up to 3 noise chars][optional quote][elector number][optional vote marks][space or letter][rest]
ELECTOR_LINE = re.compile(
    r'^'
    r'(?:[^0-9]{0,3})?'
    r"'?"
    r'(\d{1,6}(?:[/\.]\d+)?)'       # INCREASED from 4 to 6 to catch glued bleeds (e.g. '411562')
    r'([^\w\s]{0,6})'
    r'(?:\s+|(?=[a-zA-Z\[]))'
    r'(.*)',
    re.DOTALL
)
def parse_line(line, current_road):
    """
    Parse one line of register text into an elector record dict.
    Returns None if line is not a valid elector entry.

    Key behaviours:
    - Handles column bleed: a 1-2 digit prefix from the opposite column
      is detected and stripped when followed by a real 3-4 digit elector number.
    - Vote marks can be glued directly to the elector number (e.g. '1892—Reynolds')
      or appear as a leading dash/tilde before the name.
    - Letter code is extracted BEFORE name readability is assessed, so 'A' is always
      captured even when the name is fully struck through.
    - When rest is just a single letter code (fully struck-through entry), that is
      handled by the elif branch below.
    - Names with alpha_ratio < 0.35 are marked as '[Name not readable - crossed out]'.
    """
    line = line.strip()
    if not line or should_skip(line):
        return None

    m = ELECTOR_LINE.match(line)
    if not m:
        return None

    elector_no  = m.group(1)
    glued_marks = m.group(2)
    rest        = m.group(3).strip()

    # ── Column bleed correction ──────────────────────────────────────────────
    # If elector_no is only 1-2 digits, it's likely bleed from the other column.
    # Check if rest starts with a proper 3-4 digit elector number.
    # ── Column bleed correction ──────────────────────────────────────────────
    # ── Column bleed correction ──────────────────────────────────────────────
    if re.match(r'^\d{1,2}$', elector_no):
        # Existing logic for when bleed is separated by a space (e.g., '41 1562')
        bleed_m = re.match(r"'?(\d{3,4}(?:[/\.]\d+)?)([^\w\s]{0,6})\s*(.*)", rest)
        if bleed_m:
            elector_no  = bleed_m.group(1)
            glued_marks = bleed_m.group(2)
            rest        = bleed_m.group(3).strip()

    elif len(elector_no) > 4:
        # NEW: Fix for when bleed is glued directly to elector number (e.g., '411562')
        # Since polling district numbers are up to 4 digits long, we just keep the last 4.
        elector_no = elector_no[-4:]
    # ── Voted detection ──────────────────────────────────────────────────────
    # A small mark to the left of the name = voted in person.
    # Marks can be glued to the elector number or lead the rest string.
    voted = 'N'
    if re.search(r'[~\-\u2014=]', glued_marks):
        voted = 'Y'
    else:
        vm = re.match(r'^([~\-\u2014=\.]{1,6})\s*(.*)', rest)
        if vm:
            voted = 'Y'
            rest = vm.group(2).strip()

    # ── Letter code extraction ───────────────────────────────────────────────
    # IMPORTANT: extract letter BEFORE assessing name readability.
    # This ensures the code is captured even when the name is fully struck out.
    letter = ''
    lm = re.match(r'^([AEFGLNDP])\s+(.*)', rest)
    if lm and lm.group(1) in {'A', 'E', 'F', 'G', 'L', 'N', 'D', 'P'}:
        letter = lm.group(1)
        rest   = lm.group(2).strip()
        if letter == 'A':
            voted = 'N'
    elif rest.strip() in {'A', 'E', 'F', 'G', 'L', 'N', 'D', 'P'}:
        # Entire rest is just the letter — name fully struck through
        letter = rest.strip()
        rest   = ''
        if letter == 'A':
            voted = 'N'

    # ── Date prefix (notes) ──────────────────────────────────────────────────
    notes = ''
    dm = re.match(r'^(\d{2}/\d{2}/\d{4})\s+(.*)', rest)
    if dm:
        notes = dm.group(1)
        rest  = dm.group(2).strip()

    # ── Flat/floor and house number ──────────────────────────────────────────
    # Updated parsing logic for Flat/Floor and House Number
    name, flat_floor, house_no = parse_address_and_name(rest)

    # Match Flat/Floor pattern anywhere in rest
    flat_m = re.search(
        r'((?:Ground\s+Floor\s+)?(?:First\s+Floor\s+)?(?:Second\s+Floor\s+)?'
        r'(?:Flat|Apartment)\s+[\w]+)',
        rest, re.IGNORECASE)

    if flat_m:
        flat_floor = flat_m.group(1).strip()
        # Remove the flat/floor portion from rest to isolate name and house number
        rest_clean = (rest[:flat_m.start()] + " " + rest[flat_m.end():]).strip()

        # Extract trailing house number if present
        hn_m = re.search(r'\s+(\d+[A-Z]?)$', rest_clean)
        if hn_m:
            house_no = hn_m.group(1).strip()
            name = rest_clean[:hn_m.start()].strip()
        else:
            name = rest_clean
    else:
        hn_m = re.search(r'\s+(\d+[A-Z]?)$', rest)
        if hn_m:
            house_no = hn_m.group(1).strip()
            name = rest[:hn_m.start()].strip()
    # ── Name cleaning ────────────────────────────────────────────────────────
    name = re.sub(r'[~`@#\u00a3\u20ac\u00ac|\\<>{}\'\"]+', '', name).strip()
    name = re.sub(r'\s+', ' ', name).strip()

    alpha_ratio = sum(c.isalpha() for c in name) / max(len(name), 1)
    if alpha_ratio < 0.35 or len(name) < 2:
        name = '[Name not readable - crossed out]'

    if house_no and not re.match(r'^\d+[A-Z]?$', house_no):
        house_no = ''

    # ── House/Flat classification ────────────────────────────────────────────
    house_flat = 'Flat' if flat_floor else 'House'

    return {
        'Elector No':        elector_no,
        'Road':              current_road,
        'Flat / Floor Detail': flat_floor,
        'House No':          house_no,
        'Name':              name,
        'Letter Code':       letter,
        'Voted (Y/N)':       voted,
        'Notes':             notes,
        'Year':              YEAR,
        'Election':          ELECTION_TYPE,
        'Likelihood to Vote GP (1-5)': '',
        'House/Flat':        house_flat,
        'Polling District':  POLLING_DISTRICT,
        'Usual Vote (Party)': '',
    }

def parse_address_and_name(rest):
    """
    Differentiates name, flat/floor detail, and house number cleanly from 'rest'.
    """
    rest = rest.strip()
    flat_floor = ''
    house_no = ''
    name = rest

    # 1. Check for Flat/Apartment designation
    m_flat = FLAT_PATTERN.search(rest)
    if m_flat:
        raw_flat = m_flat.group(0).strip()
        name = rest[:m_flat.start()].strip()
        after_flat = rest[m_flat.end():].strip()

        # Parse raw_flat into flat identifier vs house number
        # Example 1: 'Flat 2252' -> Flat: 'Flat 2', House No: '252'
        # Example 2: 'First Floor Flat17' -> Flat: 'First Floor Flat', House No: '17'
        # Example 3: 'Ground Floor Flat1A' -> Flat: 'Ground Floor Flat 1A', House No: ''
        m_combined = re.search(r'^(.*?Flat\s*\.?\s*)([A-Z0-9]+)$', raw_flat, re.IGNORECASE)
        if m_combined:
            prefix = m_combined.group(1).strip()
            code_part = m_combined.group(2).strip()

            # Case A: Combined digits like '2252' (Flat 2, House 252) or '6252' (Flat 6, House 252)
            if len(code_part) >= 3 and code_part.isdigit():
                flat_id = code_part[0]
                house_no = code_part[1:]
                flat_floor = f"{prefix} {flat_id}".strip()
            # Case B: Floor specified + house number glued at end (e.g. 'First Floor Flat17')
            elif code_part.isdigit() and any(fl in prefix.lower() for fl in ['ground', 'first', 'second', 'third', 'basement']):
                flat_floor = re.sub(r'[\.\s]+$', '', prefix).strip()
                house_no = code_part
            # Case C: Unit number like '1A', '3B', '.1'
            else:
                flat_floor = f"{prefix} {code_part}".strip()
                if after_flat and re.match(r'^\d+[A-Z]?$', after_flat):
                    house_no = after_flat
        else:
            flat_floor = raw_flat
            if after_flat and re.match(r'^\d+[A-Z]?$', after_flat):
                house_no = after_flat

        # Normalize trailing dots or extra spaces in flat detail
        flat_floor = re.sub(r'\.+', '', flat_floor).strip()
        return name, flat_floor, house_no

    # 2. Standard House entry (House number at end of string, e.g. 'Sheth, Ila3' or 'Kumar, Farzana22')
    rest_clean = re.sub(r"['\"\.]+$", "", rest).strip()
    hn_match = re.search(r'(\d+[A-Z]?)$', rest_clean)
    if hn_match:
        house_no = hn_match.group(1)
        name = rest_clean[:hn_match.start()].strip()
    else:
        name = rest_clean

    return name, flat_floor, house_no
# ─────────────────────────────────────────────
# EXTRACT RECORDS FROM PDF
# ─────────────────────────────────────────────

print("Flower dower tolerance Steve Cropper")

records = []
with pdfplumber.open(PDF_PATH) as pdf:
    current_road = ''
    # Pages 0-1 are title/key pages; data starts from page index 2
    for page in pdf.pages[2:]:
        w, h = page.width, page.height
        # Crop each half separately to avoid column merging
        # Crop each half separately to avoid column merging
        for col_crop in [
            page.crop((0,     60, w / 2, h - 30)),
            page.crop((w / 2, 60, w,     h - 30)),
        ]:
            col_text = col_crop.extract_text(layout=True)
            if not col_text:
                continue

            raw_lines = col_text.split('\n')
            i = 0
            while i < len(raw_lines):
                # 1. Collapse the wide layout spaces
                line = re.sub(r'\s{2,}', ' ', raw_lines[i]).strip()
                i += 1

                if not line or should_skip(line):
                    continue

                # --- UPGRADED: Aggressive OCR Typo Fixer ---
                # Scanners often misread digits as lookalike letters (e.g., '156Z', '1S62', 'l562').
                # This intercepts the elector string, ignores leading house numbers/spaces,
                # and forces lookalikes into digits BEFORE checking for spaces.
                def fix_ocr_typo(m):
                    prefix = m.group(1) or ""
                    num = m.group(2).translate(str.maketrans('lIi!|SsGgZzOoBb', '111115566220088'))
                    return f"{prefix}{num}"

                # Match optional bleed digits/symbols, then 2-6 word chars that might contain typos
                line = re.sub(r'^(\s*(?:\d{1,2}[^\w]*)?[^a-zA-Z0-9\|!]*)?([a-zA-Z0-9\|!]{2,6})(?=\s|[^a-zA-Z0-9]|$)', fix_ocr_typo, line)

                # --- UPGRADED: Horizontal Glue ---
                # Fix numbers shattered by spaces (e.g., '156 2' -> '1562')
                def glue_shattered(m):
                    prefix = m.group(1) or ""
                    p1 = m.group(2)
                    p2 = m.group(3)
                    if len(p1) + len(p2) <= 4:
                        return f"{prefix}{p1}{p2}"
                    return m.group(0)

                prev = ""
                while line != prev:
                    prev = line
                    # Upgraded to allow underscores or glued text between house number and elector
                    line = re.sub(r'^([^\d]*(?:\d{1,2}[^\w\d]*)?)?(\d{1,3})\s+(\d{1,3})\b', glue_shattered, line)

                # 3. Vertical Stitcher: If the line is ONLY a number/punctuation, glue the next line to it
                # UPGRADED: Prevents 3-4 digit bleed numbers (like '1606') from eating adjacent records,
                # while still allowing house numbers ('41') and marked electors ('1562-') to stitch.
                if re.match(r'^([^\d]{0,3})\d{1,4}(?:[/\.]\d+)?([^\w\s]{1,6})$', line) or re.match(r'^\d{1,2}$', line):
                    if i < len(raw_lines):
                        next_line = re.sub(r'\s{2,}', ' ', raw_lines[i]).strip()
                        if next_line and not should_skip(next_line):
                            line = f"{line} {next_line}"
                            i += 1  # Consume the line so it isn't parsed twice

                detected_road = detect_road(line)
                if detected_road:
                    current_road = detected_road
                    remainder = re.sub(re.escape(detected_road), '', line, flags=re.IGNORECASE).strip()
                    remainder = re.sub(r'\(co+nt\.?\)', '', remainder, flags=re.IGNORECASE).strip()
                    if remainder and re.search(r'\d{2}', remainder):
                        entry = parse_line(remainder, current_road)
                        if entry:
                            records.append(entry)
                    continue

                entry = parse_line(line, current_road)
                if entry:
                    records.append(entry)
# Deduplicate by elector number (first occurrence wins)
# seen, deduped = set(), []
# for r in records:
#     if r['Elector No'] not in seen:
#         seen.add(r['Elector No'])
#         deduped.append(r)

print(f"Raw records: {len(records)}")
#print(f"Clean records: {len(deduped)}")
#records = deduped

print(f"Total unique records parsed: {len(records)}")
roads_found = sorted(set(r['Road'] for r in records))
print(f"Roads ({len(roads_found)}): {roads_found}")


# ─────────────────────────────────────────────
# BUILD EXCEL WORKBOOK
# ─────────────────────────────────────────────

wb = Workbook()

thin       = Side(style='thin',   color='CCCCCC')
thick      = Side(style='medium', color='1F4E79')
bdr        = Border(left=thin, right=thin, top=thin, bottom=thin)
hdr_fill   = PatternFill('solid', start_color='1F4E79')
hdr_font   = Font(name='Arial', bold=True, color='FFFFFF', size=11)
yes_fill   = PatternFill('solid', start_color='E2EFDA')
no_fill    = PatternFill('solid', start_color='FCE4D6')
body_font  = Font(name='Arial', size=10)
note_font  = Font(name='Arial', italic=True, size=9, color='595959')
blue_fill  = PatternFill('solid', start_color='E3F0FB')
green_fill = PatternFill('solid', start_color='E8F5E9')

# ── Tab 1: Eligibility Key ───────────────────────────────────────────────────

ws1 = wb.active
ws1.title = 'Eligibility Key'

ws1.merge_cells('A1:C1')
ws1['A1'] = f'{POLLING_DISTRICT} – Polling Station Register Eligibility Key'
ws1['A1'].font = Font(name='Arial', bold=True, size=13, color='1F4E79')
ws1['A1'].alignment = Alignment(horizontal='left', vertical='center')
ws1.row_dimensions[1].height = 24

ws1.merge_cells('A2:C2')
ws1['A2'] = f'Source: Official Register Key – Mayoral & City Council Elections 04-May-{YEAR}'
ws1['A2'].font = Font(name='Arial', italic=True, size=9, color='595959')
ws1.row_dimensions[2].height = 16
ws1.row_dimensions[3].height = 8

for col, val in enumerate(['Letter Code', 'Eligible for Ballot Paper?', 'Description'], start=1):
    cell = ws1.cell(row=4, column=col, value=val)
    cell.font = hdr_font; cell.fill = hdr_fill
    cell.alignment = Alignment(horizontal='center', vertical='center'); cell.border = bdr
ws1.row_dimensions[4].height = 20

eligibility_data = [
    ('No Letter', 'YES ✓', 'Standard elector – eligible to receive a ballot paper at the polling station'),
    ('A', 'NO ✗',  'Not eligible to receive a ballot paper at the polling station. Name appears crossed out in the register.'),
    ('E', 'NO ✗',  'Not eligible to receive a ballot paper at this election. (Reason not stated in source document.)'),
    ('F', 'NO ✗',  'Not eligible to receive a ballot paper at this election. (Reason not stated in source document.)'),
    ('G', 'YES ✓', 'Eligible to receive a ballot paper at the polling station'),
    ('L', 'YES ✓', 'Eligible to receive a ballot paper at the polling station'),
    ('N', 'YES (with ID) ✓', 'Anonymously registered elector – eligible but must produce poll card to prove identity'),
    ('P', 'YES (conditions apply) ✓', 'Has appointed a Proxy; may vote in person if they do so before the proxy has voted'),
]

for i, (code, eligible, desc) in enumerate(eligibility_data):
    row  = 5 + i
    fill = yes_fill if 'YES' in eligible else no_fill
    for col, val in enumerate([code, eligible, desc], start=1):
        cell = ws1.cell(row=row, column=col, value=val)
        cell.font = Font(name='Arial', size=10)
        cell.fill = fill
        cell.alignment = Alignment(horizontal='center' if col < 3 else 'left', vertical='center', wrap_text=True)
        cell.border = bdr
    ws1.row_dimensions[row].height = 32

nr = 5 + len(eligibility_data) + 1
ws1.merge_cells(f'A{nr}:C{nr}')
ws1[f'A{nr}'] = 'Note: The source document does not state the reason why A, E and F make an elector ineligible. No assumption has been made.'
ws1[f'A{nr}'].font = note_font
ws1[f'A{nr}'].alignment = Alignment(wrap_text=True)
ws1.row_dimensions[nr].height = 28

ws1.column_dimensions['A'].width = 14
ws1.column_dimensions['B'].width = 22
ws1.column_dimensions['C'].width = 70

# ── Row Colour Key ───────────────────────────────────────────────────────────

def mw(ws, row, col, end_col, value, font=None, fill=None, halign='left', wrap=False, height=None, border_=None):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
    cell = ws.cell(row=row, column=col, value=value)
    if font:    cell.font = font
    if fill:    cell.fill = fill
    if border_: cell.border = border_
    cell.alignment = Alignment(horizontal=halign, vertical='center', wrap_text=wrap)
    if height:  ws.row_dimensions[row].height = height
    return cell

def w(ws, row, col, value, font=None, fill=None, halign='left', wrap=False, height=None, border_=None):
    cell = ws.cell(row=row, column=col, value=value)
    if font:    cell.font = font
    if fill:    cell.fill = fill
    if border_: cell.border = border_
    cell.alignment = Alignment(horizontal=halign, vertical='center', wrap_text=wrap)
    if height:  ws.row_dimensions[row].height = height
    return cell

r = nr + 2
ws1.row_dimensions[r].height = 10
r += 1

mw(ws1, r, 1, 3, 'Register Data – Row Colour Key',
   font=Font(name='Arial', bold=True, size=12, color='1F4E79'), height=22)
r += 1

for col, val in enumerate(['Row Colour', 'Meaning', 'Condition'], start=1):
    w(ws1, r, col, val, font=hdr_font, fill=hdr_fill,
      halign='center', border_=bdr, height=20)
r += 1

key_rows = [
    (no_fill,  'Red',                   'Elector is NOT eligible for a ballot paper', 'Letter Code is A, E, or F'),
    (yes_fill, 'Green',                 'Elector voted in person at the polling station', 'Voted (Y/N) = Y, not ineligible'),
    (PatternFill('solid', start_color='F9F9F9'), 'Light grey / White (alt)', 'Elector is eligible but did not vote', 'Voted (Y/N) = N, no ineligibility code'),
]
for fill, label, meaning, condition in key_rows:
    w(ws1, r, 1, label,     font=Font(name='Arial', bold=True, size=10), fill=fill, halign='center', border_=bdr, height=28)
    w(ws1, r, 2, meaning,   font=body_font, fill=fill, halign='left', border_=bdr)
    w(ws1, r, 3, condition, font=note_font, fill=fill, halign='left', border_=bdr)
    r += 1

# ── Canvassing Guide ─────────────────────────────────────────────────────────

r += 2
ws1.row_dimensions[r].height = 10
r += 1

mw(ws1, r, 1, 5, 'Canvassing Guide – Recording Voter Preference',
   font=Font(name='Arial', bold=True, size=12, color='1F4E79'), height=24)
r += 1
mw(ws1, r, 1, 5,
   'Ask two questions when canvassing and record the result as a letter + number, e.g. "L2" or "DS3".',
   font=note_font, height=16, wrap=True)
r += 2

mw(ws1, r, 1, 5, 'Q1   "Is there a party you usually vote for in elections?"',
   font=Font(name='Arial', bold=True, size=11, color='1F4E79'), fill=blue_fill, height=22,
   border_=Border(left=thick, right=thick, top=thick, bottom=thin))
r += 1

for col, val in enumerate(['Code', 'Party', 'Notes'], start=1):
    w(ws1, r, col, val, font=hdr_font, fill=hdr_fill, halign='center', border_=bdr, height=18)
r += 1

party_rows = [
    ('L',  'Labour', ''), ('C', 'Conservative', ''), ('LD', 'Liberal Democrat', ''),
    ('G',  'Green',  ''), ('R', 'Reform', ''),        ('I',  'Independent', ''),
    ('DK', "Don't know", ''), ('DS', "Didn't Say", 'Any variation of "not telling you"'),
]
alts = [PatternFill('solid', start_color='F5F9FF'), PatternFill('solid', start_color='FFFFFF')]
for i, (code, party, note) in enumerate(party_rows):
    f = alts[i % 2]
    w(ws1, r, 1, code,  font=Font(name='Arial', bold=True, size=10), fill=f, halign='center', border_=bdr, height=18)
    w(ws1, r, 2, party, font=body_font, fill=f, halign='left', border_=bdr)
    w(ws1, r, 3, note,  font=note_font, fill=f, halign='left', border_=bdr)
    r += 1

mw(ws1, r, 1, 5, "NB: Don't guess – record exactly what they told you.",
   font=Font(name='Arial', bold=True, italic=True, size=9, color='333333'), height=16,
   border_=Border(left=thick, right=thick, top=thin, bottom=thick))
r += 2

mw(ws1, r, 1, 5, 'Q2   "How likely is it that you will vote Green in this election?"',
   font=Font(name='Arial', bold=True, size=11, color='1F4E79'), fill=green_fill, height=22,
   border_=Border(left=thick, right=thick, top=thick, bottom=thin))
r += 1

for col, val in enumerate(['Score', 'What they say', 'Meaning'], start=1):
    w(ws1, r, col, val, font=hdr_font, fill=hdr_fill, halign='center', border_=bdr, height=18)
r += 1

score_rows = [
    ('1', '"Yes, definitely I will vote for you"', 'Definite Green voter'),
    ('2', '"I\'ll probably vote for you, yes"', 'Likely Green voter'),
    ('3', '"I might / I\'m not sure / I\'d need persuading / possibly"', 'Undecided – worth canvassing again'),
    ('4', '"No, I\'m going to stick with <another party> in this election"', 'Unlikely – committed elsewhere'),
    ('5', '"I hate the Green Party and I always will"', 'Hostile – do not pursue'),
]
score_fills = [
    PatternFill('solid', start_color='C8E6C9'), PatternFill('solid', start_color='DCEDC8'),
    PatternFill('solid', start_color='FFF9C4'), PatternFill('solid', start_color='FFE0B2'),
    PatternFill('solid', start_color='FFCDD2'),
]
for (score, quote, meaning), fill in zip(score_rows, score_fills):
    w(ws1, r, 1, score,   font=Font(name='Arial', bold=True, size=11), fill=fill, halign='center', border_=bdr, height=24)
    w(ws1, r, 2, quote,   font=body_font, fill=fill, halign='left', wrap=True, border_=bdr)
    w(ws1, r, 3, meaning, font=Font(name='Arial', italic=True, size=10), fill=fill, halign='left', border_=bdr)
    r += 1

mw(ws1, r, 1, 5,
   'NB: If in doubt, be pessimistic. The task is to find likelihoods and preferences – not to maximise 1s and 2s.',
   font=Font(name='Arial', bold=True, italic=True, size=9, color='333333'), height=20, wrap=True,
   border_=Border(left=thick, right=thick, top=thin, bottom=thick))
r += 2

mw(ws1, r, 1, 5, 'Result format:  letter + number,  e.g.  "L2"   "DS3"   "G1"',
   font=Font(name='Arial', bold=True, size=10, color='1F4E79'),
   fill=PatternFill('solid', start_color='EEF4FB'), height=20,
   border_=Border(left=thick, right=thick, top=thick, bottom=thin))
r += 1
mw(ws1, r, 1, 5,
   'Enter the number in "Likelihood to Vote GP (1–5)" and the party letter in "Usual Vote (Party)" in the Register Data tab.',
   font=note_font, height=16, wrap=True,
   border_=Border(left=thick, right=thick, top=thin, bottom=thick))

ws1.column_dimensions['A'].width = 14
ws1.column_dimensions['B'].width = 22
ws1.column_dimensions['C'].width = 55

# ── Tab 2: Register Data ─────────────────────────────────────────────────────

ws2 = wb.create_sheet('Register Data')
col_headers = [
    'electoral_roll_number', 'road', 'flat_floor_detail', 'house_number', 'name',
    'letter_code', 'voted', 'eligible',  'notes',
    'year', 'election', 'likelihood_of_voting_green', 'house_or_flat',
    'polling_district', 'usual_vote_party',
]
col_widths = [12, 30, 25, 10, 38, 13, 14, 13, 18, 8, 10, 22, 11, 16, 16]

for col, (hdr, cw) in enumerate(zip(col_headers, col_widths), start=1):
    cell = ws2.cell(row=1, column=col, value=hdr)
    cell.font = hdr_font; cell.fill = hdr_fill
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = bdr
    ws2.column_dimensions[get_column_letter(col)].width = cw
ws2.row_dimensions[1].height = 22

red_fill   = PatternFill('solid', start_color='FCE4D6')
grn_fill   = PatternFill('solid', start_color='E2EFDA')
gry_fill   = PatternFill('solid', start_color='F9F9F9')
wht_fill   = PatternFill('solid', start_color='FFFFFF')

for i, rec in enumerate(records):
    row = i + 2
    if rec['Letter Code'] in ('A', 'E', 'F'):
        rf = red_fill
    elif rec['Voted (Y/N)'] == 'Y':
        rf = grn_fill
    else:
        rf = gry_fill if i % 2 == 0 else wht_fill

    eligible_voter = rec['Letter Code'] == 'A' or rec['Letter Code'] == 'E' or rec['Letter Code'] == 'F'
    eligible = False if eligible_voter else True

    voted = True if rec['Voted (Y/N)'] == 'Y' else False

    vals = [
        rec['Elector No'], rec['Road'], rec['Flat / Floor Detail'], rec['House No'],
        rec['Name'], rec['Letter Code'], voted, eligible, rec['Notes'], rec['Year'], rec['Election'], rec['Likelihood to Vote GP (1-5)'],
        rec['House/Flat'], rec['Polling District'], rec['Usual Vote (Party)'],
    ]
    for col, val in enumerate(vals, start=1):
        cell = ws2.cell(row=row, column=col, value=val)
        cell.font = body_font; cell.fill = rf
        cell.alignment = Alignment(horizontal='left', vertical='center')
        cell.border = bdr

# Dropdown for Likelihood to Vote GP (column K)
dv = DataValidation(
    type='list',
    formula1='"1 - Definitely,2 - Likely,3 - Undecided,4 - Unlikely,5 - Hostile"',
    allow_blank=True,
    showDropDown=False
)
dv.sqref    = f'K2:K{len(records) + 1}'
dv.prompt   = 'Select likelihood of voting Green'
dv.promptTitle = 'Likelihood to Vote GP'
ws2.add_data_validation(dv)

ws2.freeze_panes = 'A2'
ws2.auto_filter.ref = f'A1:{get_column_letter(len(col_headers))}1'

wb.save(XLSX_PATH)
print(f"\nSaved: {XLSX_PATH}")
print(f"Records: {len(records)}")