"""
STEP 2 — OCR Name Recovery, Letter Code Patch & AV Name Cross-reference
════════════════════════════════════════════════════════════════════════
Run this AFTER step1_parse_register_pdf.py.

Three things this script does, in order:

  1. Re-parses the PDF text to ensure Letter Codes are always populated,
     even when the name is fully struck through (rest = 'A' with nothing after).
     This fixes a known gap in the text parser where entries like elector 116/117
     had Letter Code blank because the name was unreadable.

  2. Runs full-page OCR (pytesseract) on every page at 250 DPI and attempts
     to recover the names of electors marked '[Name not readable - crossed out]'.
     OCR can read through light strikethrough lines better than pdfplumber text
     extraction alone.

  3. AV Register Name Cross-reference (IMPORTANT — runs after OCR):
     The Absent Voter7(postal/proxy) register contains the full, clean, typed name
     of every postal voter. Where a name in the main spreadsheet is gibberish or
     unreadable, this step cross-references the AV file by:
       a) Elector number match (most reliable — e.g. KNC-116 -> elector 116)
       b) House number + road match (used where elector number doesn't match)
     Where a house has multiple AV voters and the match is ambiguous, the name is
     NOT changed — instead a note '[AV ambiguous: multiple residents]' is added.
     Recovered names are noted as '[Name from AV register]' in the Notes column
     so the source is always transparent.

     WHY THIS MATTERS: Postal voters are a key direct mail target for the campaign.
     Having correct, legible names is essential for writing to them. The AV register
     is the most reliable source of clean name data for these electors.

Usage:
    python step2_ocr_name_recovery.py

Configuration:
    Edit PDF_PATH, XLSX_PATH, AV_PATH, and PAGES below to match your file.
    AV_PATH should point to the ward's absent voter .xls file.
    The ward prefix (e.g. 'KNC') in AV_WARD_PREFIX must match the elector
    number format in the AV file (e.g. 'KNC-116').

Dependencies:
    pip install pdfplumber openpyxl pdf2image pytesseract pillow xlrd
    sudo apt install tesseract-ocr poppler-utils   (Linux)
    brew install tesseract poppler                 (macOS)

Notes on OCR quality:
    - Heavy strikethroughs reduce OCR accuracy. Names with very dense crossing
      lines may still be unreadable after OCR — this is a scan quality limitation.
    - The parse_ocr_line function requires: elector number, name fragment, house number.
      Lines that don't match this pattern are skipped rather than guessed.
    - Alpha ratio threshold (0.6) filters out garbled OCR output.
"""

import pdfplumber
import argparse

import re
import xlrd
from pdf2image import convert_from_path
import pytesseract
from openpyxl import load_workbook
from openpyxl.styles import Font

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────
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
        "-kr",
        "--known-roads",
        type=str,
    )

    return parser

arg_parser = make_arg_parser()
args = arg_parser.parse_args()

PDF_PATH         = f'/home/nathaniel/marked/{args.constituency}/raw/{args.ward}/{args.year}/{args.polling_district.lower()}/{args.polling_district}-{args.section}-{args.page}.pdf'
XLSX_PATH         = f'/home/nathaniel/marked/{args.constituency}/{args.ward}/{args.year}/{args.polling_district.lower()}-{args.section}-{args.page}.xlsx'

# Absent Voter register for this ward (the .xls file from "All Absent Voter Marked Register")
# Set to None to skip the AV name cross-reference step.
AV_PATH = None

# The ward prefix used in the AV file elector numbers, e.g. 'KNC' for 'KNC-116'
AV_WARD_PREFIX = args.polling_district

# Page range: data starts from page 3 (1-indexed); adjust last page to match PDF length.
# Run `pdfplumber.open(PDF_PATH).pages` and check len() if unsure.
FIRST_PAGE = 3
LAST_PAGE  = args.max_page   # inclusive

OCR_DPI = 300  # 250 is a good balance of speed vs accuracy; increase to 300 for better results

# ─────────────────────────────────────────────
# STEP 1: RE-PARSE PDF FOR LETTER CODES
# ─────────────────────────────────────────────
# (Copy of the parser from step1 — kept here so this script is self-contained)

SKIP_PATTERNS = [
    r'Leicester\s+(City\s+)?Council', r'Register of Electors', r'Mayoral',
    r'City Council Elections', r'Polling Station Register', r'Station No\.',
    rf'{args.polling_district}-\d+\s*/\s*{args.polling_district}', r'^Page\s+\d+$',
]

KNOWN_ROADS = args.known_roads.split(',')
print(f"PDF: {PDF_PATH}")
print(f"Roads: {KNOWN_ROADS}")
print(f"Roads: {args.known_roads}")

def should_skip(line):
    for pat in SKIP_PATTERNS:
        if re.search(pat, line, re.IGNORECASE): return True
    return False

def detect_road(line):
    clean = re.sub(r'\(co+nt\.?\)', '', line, flags=re.IGNORECASE).strip()
    for road in sorted(KNOWN_ROADS, key=len, reverse=True):
        if re.search(r'\b' + re.escape(road) + r'\b', clean, re.IGNORECASE): return road
    return None

ELECTOR_LINE = re.compile(
    r'^(?:[^0-9]{0,3})?' r"'?" r'(\d{1,4}(?:[/\.]\d+)?)' r'([~\-\u2014=\.]{0,6})'
    r'(?:\s+|(?=[A-Z\[]))' r'(.*)', re.DOTALL)

def parse_letter_code(line, current_road):
    """
    Lightweight parse — returns (elector_no, letter_code) only.
    Used to build the ground-truth letter code lookup from PDF text.
    """
    line = line.strip()
    if not line or should_skip(line): return None, None
    m = ELECTOR_LINE.match(line)
    if not m: return None, None

    elector_no  = m.group(1)
    glued_marks = m.group(2)
    rest        = m.group(3).strip()

    # Column bleed correction
    if re.match(r'^\d{1,2}$', elector_no):
        bleed_m = re.match(r"'?(\d{3,4}(?:[/\.]\d+)?)([~\-\u2014=\.]{0,6})\s*(.*)", rest)
        if bleed_m:
            elector_no = bleed_m.group(1)
            rest       = bleed_m.group(3).strip()

    # Vote marks
    vm = re.match(r'^([~\-\u2014=\.]{1,6})\s*(.*)', rest)
    if vm: rest = vm.group(2).strip()

    # Letter code extraction
    lm = re.match(r'^([AEFGLNDP])\s+(.*)', rest)
    if lm and lm.group(1) in {'A', 'E', 'F', 'G', 'L', 'N', 'D', 'P'}:
        return elector_no, lm.group(1)
    elif rest.strip() in {'A', 'E', 'F', 'G', 'L', 'N', 'D', 'P'}:
        # KEY FIX: rest is ONLY the letter — name fully struck through
        return elector_no, rest.strip()

    return elector_no, ''


print("Step 1: Building letter code lookup from PDF text...")
letter_lookup = {}
with pdfplumber.open(PDF_PATH) as pdf:
    current_road = ''
    for page in pdf.pages[2:]:
        w, h = page.width, page.height
        for col_text in [
            page.crop((0,     60, w / 2, h - 30)).extract_text(),
            page.crop((w / 2, 60, w,     h - 30)).extract_text(),
        ]:
            if not col_text: continue
            for line in col_text.split('\n'):
                line = line.strip()
                if not line or should_skip(line): continue
                detected_road = detect_road(line)
                if detected_road:
                    current_road = detected_road
                    remainder = re.sub(re.escape(detected_road), '', line, flags=re.IGNORECASE).strip()
                    remainder = re.sub(r'\(co+nt\.?\)', '', remainder, flags=re.IGNORECASE).strip()
                    if remainder:
                        eno, lc = parse_letter_code(remainder, current_road)
                        if eno and eno not in letter_lookup:
                            letter_lookup[eno] = lc
                    continue
                eno, lc = parse_letter_code(line, current_road)
                if eno and eno not in letter_lookup:
                    letter_lookup[eno] = lc

print(f"  Letter codes found for {sum(1 for v in letter_lookup.values() if v)} electors")


# ─────────────────────────────────────────────
# STEP 2: BUILD OCR NAME LOOKUP
# ─────────────────────────────────────────────

def parse_ocr_line(line):
    line = re.sub(r'^[^0-9]*', '', line.strip()).strip()

    # UPGRADE 1: Grab the elector number, the marks, and ALL remaining text together
    m = re.match(
        r'(\d{1,4}(?:[/\.]\d+)?)'
        r'[~\-\u2014=\. ]{0,6}'
        r'(?:[AEFGLNDP]\s+)?'
        r'(?:\d{2}/\d{2}/\d{4}\s+)?'
        r'(.*)',
        line
    )
    if not m: return None, None, None

    eno = m.group(1)
    rest = m.group(2).strip()

    # UPGRADE 2: Isolate the last 1-5 characters on the line as the house candidate
    hm = re.search(r'\s+([^\s]{1,5})\s*[:\.\|]*$', rest)
    house = ''
    name = rest

    if hm:
        token = hm.group(1)
        has_digit = any(c.isdigit() for c in token)
        has_symbol = any(c in '#§+&eSsGgZzOoBb' for c in token)
        is_all_letters = token.isalpha()

        # UPGRADE 3: Protect real names.
        # Only translate if it contains digits/symbols AND is NOT a purely alphabetical word like "Ali"
        if (has_digit or has_symbol) and not (is_all_letters and len(token) > 1):
            trans = str.maketrans('lIi!|SsGgZzOoBb#§+&e', '11111556622008845785')
            cleaned = token.translate(trans)
            candidate_house = re.sub(r'[^0-9A-Z]', '', cleaned.upper())

            # If the translation successfully yielded digits, slice it out of the name
            if any(c.isdigit() for c in candidate_house):
                house = candidate_house
                name = rest[:hm.start()].strip()

    # Name cleaning
    name = re.sub(r'[-\u2014]+', ', ', name)
    name = re.sub(r'([a-z])([A-Z])$',  r'\1 \2',   name)
    name = re.sub(r'([a-z])([A-Z]) ',  r'\1 \2 ',  name)
    name = re.sub(r'[~_|\\]', '', name)
    name = re.sub(r'\s+', ' ', name).strip()

    # UPGRADE 4: Relax the alpha ratio check.
    # Calculate ratio while ignoring spaces and commas so garbled names aren't falsely rejected.
    alpha_chars = sum(c.isalpha() for c in name)
    total_chars = len(re.sub(r'[\s,]', '', name))

    if total_chars > 2 and (alpha_chars / max(total_chars, 1)) > 0.4:
        return eno, name, house
    return None, None, None

print(f"\nStep 2: Building OCR name lookup (pages {FIRST_PAGE}–{LAST_PAGE}, {OCR_DPI} DPI)...")
ocr_lookup = {}
for page_num in range(FIRST_PAGE, LAST_PAGE + 1):
    images = convert_from_path(PDF_PATH, first_page=page_num, last_page=page_num, dpi=OCR_DPI)
    page_img = images[0]
    pw, ph = page_img.size
    for col_x in [0, pw // 2]:
        crop = page_img.crop((col_x, int(ph * 0.07), col_x + pw // 2, int(ph * 0.96)))
        text = pytesseract.image_to_string(crop, config='--psm 6')
        for line in text.split('\n'):
            eno, name, house = parse_ocr_line(line)
            if eno and eno not in ocr_lookup:
                ocr_lookup[eno] = {'name': name, 'house': house}
    print(f"  Page {page_num}: {len(ocr_lookup)} entries in OCR lookup", flush=True)

print(f"\n  OCR lookup complete: {len(ocr_lookup)} unique entries")


# ─────────────────────────────────────────────
# STEP 3: APPLY OCR & LETTER CODE FIXES
# ─────────────────────────────────────────────

print("\nStep 3: Applying OCR and letter code fixes to spreadsheet...")
wb = load_workbook(XLSX_PATH)
ws = wb['Register Data']

# Column indices (0-based from row tuple):
# 0=Elector No, 1=Road, 2=Flat, 3=House No, 4=Name, 5=Letter Code, 6=Voted, 7=Notes
# 8=Year, 9=Election, 10=Likelihood, 11=House/Flat, 12=Polling District, 13=Usual Vote
# 14=Postal/Proxy Vote, 15=Voted Stoneygate By-election

fixed_letters    = 0
fixed_names_ocr  = 0
fixed_houses     = 0
still_unreadable = 0

for row in ws.iter_rows(min_row=2):
    eno = str(row[0].value) if row[0].value else ''
    if not eno: continue

    # Fix 1: populate missing Letter Codes from the text parser lookup
    current_letter = row[5].value
    if (current_letter is None or current_letter == '') and eno in letter_lookup:
        new_letter = letter_lookup[eno]
        if new_letter:
            row[5].value = new_letter
            fixed_letters += 1

    # Fix 2: recover unreadable names via OCR
    if eno in ocr_lookup:
        if row[4].value == '[Name not readable - crossed out]':
            row[4].value = ocr_lookup[eno]['name']
            fixed_names_ocr += 1
        else:
            still_unreadable += 1
        if not row[3].value and ocr_lookup[eno]['house']:
            row[3].value = ocr_lookup[eno]['house']
            fixed_houses += 1

wb.save(XLSX_PATH)

print(f"\n  Letter Codes fixed:      {fixed_letters}")
print(f"  Names recovered via OCR: {fixed_names_ocr}")
print(f"  Houses recovered via OCR: {fixed_houses}")
print(f"  Still unreadable:        {still_unreadable}")


# ─────────────────────────────────────────────
# STEP 4: AV REGISTER NAME CROSS-REFERENCE
# ─────────────────────────────────────────────
# Where a name in the spreadsheet is gibberish or unreadable, cross-reference
# the Absent Voter register to recover the correct typed name.
#
# Matching strategy (in priority order):
#   1. Elector number match — e.g. AV file 'KNC-116' matches elector '116'
#   2. Unique house number + road match — used where elector number isn't in AV file
#   3. Ambiguous address (multiple AV voters at same address) — skip, add note
#
# Names are only replaced if the current name is gibberish (alpha ratio < 0.6
# or contains OCR noise characters). Clean names are never overwritten.
# All AV-sourced names are noted in the Notes column for transparency.

def is_gibberish(name):
    """Return True if a name string looks like OCR garbage rather than a real name."""
    if not name or name == '[Name not readable - crossed out]':
        return False
    alpha = sum(c.isalpha() for c in str(name)) / max(len(str(name)), 1)
    has_noise = bool(re.search(
        r'[~`\+\*\^@\u00ac|]{1,}|\.{3,}|~{2,}|\-{3,}|,{2,}|[^\x00-\x7F]{2,}',
        str(name)
    ))
    return alpha < 0.6 or has_noise

def parse_av_address(addr):
    """
    Extract (house_no, road) from an AV file address string.
    Handles formats:
      '33,  Carisbrooke Gardens, LE2 3PR'
      'Flat 3, 75,  Knighton Drive, LE2 3HD'
      'South Lodge, 307,  London Road, LE2 3ND'
    """
    addr = re.sub(r',?\s*[A-Z]{1,2}\d{1,2}\s+\d[A-Z]{2}\s*$', '', str(addr)).strip()
    # Flat format: "Flat X ..., house_no, road"
    flat_m = re.match(r'^(Flat\s+\S+.*?),\s*(\d+[A-Z]?),\s*(.+)$', addr, re.IGNORECASE)
    if flat_m:
        return flat_m.group(2).strip(), flat_m.group(3).strip().rstrip(',')
    # Standard: "house_no, road"
    std_m = re.match(r'^(\d+[A-Z]?),\s*(.+)$', addr)
    if std_m:
        return std_m.group(1).strip(), std_m.group(2).strip().rstrip(',')
    # Named building: "Building Name, house_no, road"
    named_m = re.match(r'^.+?,\s*(\d+[A-Z]?),\s*(.+)$', addr)
    if named_m:
        return named_m.group(1).strip(), named_m.group(2).strip().rstrip(',')
    return None, None

if AV_PATH:
    print(f"\nStep 4: AV register name cross-reference ({AV_PATH})...")

    # Build two lookups from the AV file:
    #   av_by_eno  : elector_no (string) -> clean name
    #   av_by_addr : (house_upper, road_upper) -> list of {'eno', 'name'}
    av_by_eno[eno] = {'name': name_clean, 'house': house}
    av_by_addr = {}

    av_wb = xlrd.open_workbook(AV_PATH)
    av_ws = av_wb.sheet_by_index(0)
    prefix_pattern = re.compile(rf'^{re.escape(AV_WARD_PREFIX)}-(.+)$')

    for r in range(av_ws.nrows):
        eno_raw  = str(av_ws.cell_value(r, 0)).strip()
        pm = prefix_pattern.match(eno_raw)
        if not pm: continue
        eno      = pm.group(1)
        name_raw = str(av_ws.cell_value(r, 1)).strip()
        # Strip honorific title — we only want the actual name
        name_clean = re.sub(
            r'^(Mr|Mrs|Ms|Miss|Dr|Prof|Rev|Revd|Sir)\s+', '',
            name_raw, flags=re.IGNORECASE
        ).strip().replace('`', "'")
        addr_raw = av_ws.cell_value(r, 2)
        house, road = parse_av_address(addr_raw)

        av_by_eno[eno] = name_clean
        if house and road:
            key = (house.upper(), road.upper())
            av_by_addr.setdefault(key, []).append({'eno': eno, 'name': name_clean})

    print(f"  AV register loaded: {len(av_by_eno)} electors")

    # Apply to spreadsheet
    wb2 = load_workbook(XLSX_PATH)
    ws2 = wb2['Register Data']

    fixed_names_av   = 0
    fixed_houses_av   = 0
    ambiguous_noted  = 0

    for row in ws2.iter_rows(min_row=2):
        eno   = str(row[0].value) if row[0].value else ''
        road  = str(row[1].value).upper() if row[1].value else ''
        house = str(row[3].value).upper() if row[3].value else ''
        name  = row[4].value

        needs_name_fix = is_gibberish(name) or name == '[Name not readable - crossed out]'
        needs_house_fix = not row[3].value

        # Only attempt recovery if either the name is broken OR the house number is missing
        if not (needs_name_fix or needs_house_fix):
            continue

        new_name = None
        new_house = None

        # Priority 1: direct elector number match
        if eno in av_by_eno:
            new_name = av_by_eno[eno]['name']
            new_house = av_by_eno[eno]['house']

        # Priority 2: unique house + road match
        elif house and road:
            matches = av_by_addr.get((house, road), [])
            if len(matches) == 1:
                new_name = matches[0]['name']
            elif len(matches) > 1:
                # Ambiguous — multiple AV voters at this address, can't safely assign
                existing_note = str(row[7].value or '').strip()
                row[7].value  = (existing_note + ' [AV ambiguous: multiple residents]').strip()
                row[7].font   = Font(name='Arial', size=9, italic=True, color='cc4400')
                ambiguous_noted += 1
                continue

        # --- Apply House Number Fix Independently ---
        if needs_house_fix and new_house:
            row[3].value = new_house
            row[3].font = Font(name='Arial', size=10)

            existing_note = str(row[7].value or '').strip()
            if '[House from AV register]' not in existing_note:
                row[7].value = (existing_note + ' [House from AV register]').strip() \
                    if existing_note else '[House from AV register]'
                row[7].font = Font(name='Arial', size=9, italic=True, color='1a56a0')
            fixed_houses_av += 1

        # --- Apply Name Fix Independently ---
        if needs_name_fix and new_name:
            row[4].value = new_name
            row[4].font  = Font(name='Arial', size=10)

            existing_note = str(row[7].value or '').strip()
            if '[Name from AV register]' not in existing_note:
                row[7].value = (existing_note + ' [Name from AV register]').strip() \
                    if existing_note else '[Name from AV register]'
                row[7].font  = Font(name='Arial', size=9, italic=True, color='1a56a0')
            fixed_names_av += 1

        wb2.save(XLSX_PATH)
        print(f"  Names recovered from AV register: {fixed_names_av}")
        print(f"  Houses recovered from AV register: {fixed_houses_av}")
        print(f"  Ambiguous addresses (noted, not changed): {ambiguous_noted}")

else:
    print("\nStep 4: Skipped (AV_PATH not set).")

# ─────────────────────────────────────────────
# STEP 5: SAFE ADDRESS INTERPOLATION
# ─────────────────────────────────────────────
# If an elector's house number is missing, but the elector immediately
# above and below them share the exact same house number and road,
# we can safely infer they live at the same address.

print("\nStep 5: Safe address interpolation...")
wb_final = load_workbook(XLSX_PATH)
ws_final = wb_final['Register Data']

interpolated_houses = 0
ws_rows = list(ws_final.iter_rows(min_row=2))

for idx, row in enumerate(ws_rows):
    if not row[3].value and row[1].value:  # If House is empty but Road exists
        # Ensure we aren't at the very top or bottom of the sheet
        if idx > 0 and idx < len(ws_rows) - 1:
            prev_row = ws_rows[idx - 1]
            next_row = ws_rows[idx + 1]

            # Check if the row above and below are on the same road with the same house number
            if (prev_row[1].value == row[1].value == next_row[1].value):
                if (prev_row[3].value and prev_row[3].value == next_row[3].value):
                    row[3].value = prev_row[3].value
                    interpolated_houses += 1

print(f"  Houses recovered via Interpolation: {interpolated_houses}")

print(f"\nAll steps complete. Saved: {XLSX_PATH}")
print(f"\nFull summary:")
print(f"  Letter Codes fixed:               {fixed_letters}")
print(f"  Names recovered via OCR:          {fixed_names_ocr}")
print(f"  Names recovered from AV register: {fixed_names_av if AV_PATH else 'N/A'}")
print(f"  Ambiguous AV addresses (noted):   {ambiguous_noted if AV_PATH else 'N/A'}")
print(f"  Houses fixed via interpolation:   {interpolated_houses}")
print(f"  Still unreadable after all steps: {still_unreadable}")
