"""
STEP 1 (Final) — Robust Continuous-String PDF Parser
════════════════════════════════════════════════════
Extracts elector data from a two-column scanned polling station register PDF
and writes it to a structured .xlsx spreadsheet.

Uses continuous string flattening to bypass OCR shattering, vertical alignment
issues, and lookalike characters (e.g. l562 -> 1562).
"""

import pdfplumber
import argparse
import re
import difflib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ─────────────────────────────────────────────
# ARG PARSING & CONFIGURATION
# ─────────────────────────────────────────────

def make_arg_parser():
    parser = argparse.ArgumentParser()
    parser.add_argument("-pd", "--polling-district", type=str)
    parser.add_argument("-y", "--year", type=int)
    parser.add_argument("-t", "--election-type", type=str)
    parser.add_argument("-w", "--ward", type=str)
    parser.add_argument("-s", "--section", type=int)
    parser.add_argument("-p", "--page", type=int)
    parser.add_argument("-c", "--constituency", type=str)
    parser.add_argument("-mp", "--max-page", type=int)
    parser.add_argument("-kr", "--known-roads", type=str)
    return parser

args, _ = make_arg_parser().parse_known_args()

# Fallback values if run without terminal arguments
POLLING_DISTRICT = args.polling_district if args.polling_district else "STB"
YEAR             = args.year if args.year else 2023
ELECTION_TYPE    = args.election_type if args.election_type else "Local"
CONSTITUENCY     = args.constituency if args.constituency else "Leicester"
WARD             = args.ward if args.ward else "Stoneygate"
SECTION          = args.section if args.section else 1
PAGE             = args.page if args.page else 1

PDF_PATH         = f'/home/nathaniel/marked/{args.constituency}/raw/{args.ward}/{args.year}/{args.polling_district.lower()}/{args.polling_district}-{args.section}-{args.page}.pdf'
XLSX_PATH         = f'/home/nathaniel/marked/{args.constituency}/{args.ward}/{args.year}/{args.polling_district.lower()}-{args.section}-{args.page}_parsed.xlsx'


if args.known_roads:
    KNOWN_ROADS = [r.strip() for r in args.known_roads.split(',')]
else:
    KNOWN_ROADS = ['Herschell Street', 'Holmfield Road', 'Kimberley Road', 'Kingston Road']

SKIP_PATTERNS = [
    r'Leicester\s+(City\s+)?Council', r'Register of Electors', r'Mayoral',
    r'City Council Elections', r'Polling Station Register', r'Station No\.',
    rf'{POLLING_DISTRICT}-\d+\s*/\s*{POLLING_DISTRICT}', r'^Page\s+\d+$'
]

print(f"PDF: {PDF_PATH}")
print(f"Roads: {KNOWN_ROADS}")

# ─────────────────────────────────────────────
# PARSING LOGIC
# ─────────────────────────────────────────────

def clean_ocr_and_flatten(text):
    """Removes junk headers and fixes common OCR letter-to-number typos."""
    for pat in SKIP_PATTERNS:
        text = re.sub(pat, ' ', text, flags=re.IGNORECASE)

    text = re.sub(r'\s+', ' ', text).strip()

    # Fix lookalike OCR errors (e.g. 'l562' -> '1562')
    def fix_typos(m):
        num = m.group(1).translate(str.maketrans('lIi!|SsGgZzOoBb', '111115566220088'))
        return f" {num}{m.group(2)}"

    text = re.sub(r'\s([a-zA-Z0-9\|!]{3,5})([^\w\s]{0,3}\s+[A-Z])', fix_typos, text)
    return text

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
    r'(?P<flat>(?:(?:Ground|First|Second|Third|Half|Attic|Basement)\s+(?:Floor|Room)?\s*|Basement\s+)?'
    r'(?:Flat|Apartment)\b[^\w]*(?:[\w\d/]+)?)', re.IGNORECASE
)

def parse_address_and_name(rest):
    rest = rest.strip()
    flat_floor = ''
    house_no = ''
    name = rest

    m_flat = FLAT_PATTERN.search(rest)
    if m_flat:
        raw_flat = m_flat.group(0).strip()
        name = rest[:m_flat.start()].strip()
        after_flat = rest[m_flat.end():].strip()

        m_combined = re.search(r'^(.*?Flat\s*\.?\s*)([A-Z0-9]+)$', raw_flat, re.IGNORECASE)
        if m_combined:
            prefix = m_combined.group(1).strip()
            code_part = m_combined.group(2).strip()
            if len(code_part) >= 3 and code_part.isdigit():
                flat_id = code_part[0]
                house_no = code_part[1:]
                flat_floor = f"{prefix} {flat_id}".strip()
            elif code_part.isdigit() and any(fl in prefix.lower() for fl in ['ground', 'first', 'second', 'third', 'basement']):
                flat_floor = re.sub(r'[\.\s]+$', '', prefix).strip()
                house_no = code_part
            else:
                flat_floor = f"{prefix} {code_part}".strip()
                if after_flat and re.match(r'^\d+[A-Z]?$', after_flat):
                    house_no = after_flat
        else:
            flat_floor = raw_flat
            if after_flat and re.match(r'^\d+[A-Z]?$', after_flat):
                house_no = after_flat

        flat_floor = re.sub(r'\.+', '', flat_floor).strip()
        return name, flat_floor, house_no

    rest_clean = re.sub(r"['\"\.]+$", "", rest).strip()
    hn_match = re.search(r'(\d+[A-Z]?)$', rest_clean)
    if hn_match:
        house_no = hn_match.group(1)
        name = rest_clean[:hn_match.start()].strip()
    else:
        name = rest_clean

    return name, flat_floor, house_no


# Regex to capture a full elector record out of the continuous string
RECORD_REGEX = re.compile(
    r'(?<!\d)'                                # Ensure we don't start mid-number
    r'(?P<number>\d{1,4}(?:[/\.]\d+)?)'       # Elector Number (e.g., 1562, 94/1)
    r'(?P<marks>[^\w\s]{0,6})'                # Glued punctuation (-, _, etc)
    r'\s*'
    r'(?P<letter>[AEFGLNDP]\b)?'              # Optional eligibility letter
    r'\s*'
    r'(?P<name>[A-Z][a-zA-Z0-9\s\-\'/,]+?)'   # Name/Rest string
    r'(?=\s+\d{1,4}(?:[/\.]\d+)?\b(?:[^\w\s]{0,6})\s*(?:[AEFGLNDP]\b)?\s*[A-Z]|\s*$)'
)

# ─────────────────────────────────────────────
# EXTRACT RECORDS
# ─────────────────────────────────────────────

records = []
current_road = ""

# ─────────────────────────────────────────────
# EXTRACT RECORDS
# ─────────────────────────────────────────────

records = []
current_road = ""

try:
# ─────────────────────────────────────────────
# EXTRACT RECORDS FROM PDF
# ─────────────────────────────────────────────

print("Extracting records from PDF...")
records = []

with pdfplumber.open(PDF_PATH) as pdf:
    current_road = ''
    # Pages 0-1 are title/key pages; data starts from page index 2
    for page in pdf.pages[2:]:
        w, h = page.width, page.height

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

                # 2. UPGRADED OCR TYPO FIXER
                # Searches the string for a standalone typo (like 'l562' or '1S62')
                # and forces the first character to '1' and 'S' to '5'.
                def fix_ocr_typo(m):
                    num = m.group(1).translate(str.maketrans('lIi!|SsGgZzOoBb', '111115566220088'))
                    return f"{num}{m.group(2)}"

                line = re.sub(r'\b([a-zA-Z0-9\|!]{2,6})([^\w\s])', fix_ocr_typo, line)

                # 3. HORIZONTAL GLUE
                # Fixes numbers shattered by spaces (e.g., '211 4' -> '2114')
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
                    line = re.sub(r'^([^\d]*(?:\d{1,2}[^\w\d]*)?)?(\d{1,3})\s+(\d{1,3})\b', glue_shattered, line)

                # 4. VERTICAL STITCHER
                # If the line is ONLY a 1-4 digit number + punctuation, glue next line
                if re.match(r'^([^\d]{0,3})\d{1,4}(?:[/\.]\d+)?([^\w\s]{1,6})$', line) or re.match(r'^\d{1,2}$', line):
                    if i < len(raw_lines):
                        next_line = re.sub(r'\s{2,}', ' ', raw_lines[i]).strip()
                        if next_line and not should_skip(next_line):
                            line = f"{line} {next_line}"
                            i += 1

                # 5. ROAD DETECTION (Must line up with the 'if' above, NOT inside it!)
                detected_road = detect_road(line)
                if detected_road:
                    current_road = detected_road

                    # Sometimes an elector is on the exact same line as the road header.
                    # We strip the road name and parse whatever is left.
                    remainder = re.sub(re.escape(detected_road), '', line, flags=re.IGNORECASE).strip()
                    remainder = re.sub(r'\(co+nt\.?\)', '', remainder, flags=re.IGNORECASE).strip()

                    if remainder and re.search(r'\d{2}', remainder):
                        entry = parse_line(remainder, current_road)
                        if entry:
                            records.append(entry)
                    continue

                # 6. FINAL PARSING
                entry = parse_line(line, current_road)
                if entry:
                    records.append(entry)

# Deduplicate by elector number (first occurrence wins)

except Exception as e:
    print(f"Error opening {PDF_PATH}: {e}")

# Deduplicate
deduped = {}
for r in records:
    num = r['Elector No']
    if num not in deduped or len(r['Name']) > len(deduped[num]['Name']):
        deduped[num] = r
records = list(deduped.values())

print(f"Total unique records parsed: {len(records)}")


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

# Row Color Key & Canvassing Guide Formatting
def w(ws, row, col, value, font=None, fill=None, halign='left', wrap=False, height=None, border_=None):
    cell = ws.cell(row=row, column=col, value=value)
    if font:    cell.font = font
    if fill:    cell.fill = fill
    if border_: cell.border = border_
    cell.alignment = Alignment(horizontal=halign, vertical='center', wrap_text=wrap)
    if height:  ws.row_dimensions[row].height = height
    return cell

def mw(ws, row, col, end_col, value, font=None, fill=None, halign='left', wrap=False, height=None, border_=None):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
    return w(ws, row, col, value, font, fill, halign, wrap, height, border_)

r = nr + 3
mw(ws1, r, 1, 3, 'Register Data – Row Colour Key', font=Font(name='Arial', bold=True, size=12, color='1F4E79'), height=22)
r += 1
for col, val in enumerate(['Row Colour', 'Meaning', 'Condition'], start=1):
    w(ws1, r, col, val, font=hdr_font, fill=hdr_fill, halign='center', border_=bdr, height=20)
r += 1
key_rows = [
    (no_fill,  'Red',                   'Elector is NOT eligible for a ballot paper', 'Letter Code is A, E, or F'),
    (yes_fill, 'Green',                 'Elector voted in person at the polling station', 'Voted (Y/N) = Y, not ineligible'),
    (PatternFill('solid', start_color='F9F9F9'), 'Light grey / White (alt)', 'Elector is eligible but did not vote', 'Voted (Y/N) = N, no ineligibility code'),
]
for fill, label, meaning, condition in key_rows:
    w(ws1, r, 1, label, font=Font(name='Arial', bold=True, size=10), fill=fill, halign='center', border_=bdr, height=28)
    w(ws1, r, 2, meaning, font=body_font, fill=fill, halign='left', border_=bdr)
    w(ws1, r, 3, condition, font=note_font, fill=fill, halign='left', border_=bdr)
    r += 1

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

    eligible_voter = rec['Letter Code'] in ('A', 'E', 'F')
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
dv.sqref    = f'L2:L{len(records) + 1}'
dv.prompt   = 'Select likelihood of voting Green'
dv.promptTitle = 'Likelihood to Vote GP'
ws2.add_data_validation(dv)

ws2.freeze_panes = 'A2'
ws2.auto_filter.ref = f'A1:{get_column_letter(len(col_headers))}1'

wb.save(XLSX_PATH)
print(f"\nSaved: {XLSX_PATH}")