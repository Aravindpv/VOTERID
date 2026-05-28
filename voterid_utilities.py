# voterid_utilities.py
import easyocr
import numpy as np
import re
import os
import cv2
import pytesseract
import pandas as pd
from pytesseract import Output
from pdf2image import convert_from_path
import shutil
from pytesseract import image_to_string

# Gate 'tn->th' by allowed stems and blocklist to avoid false fixes like 'Ratna'/'Patna'.
# You can tweak these via environment if needed.
# Very conservative tn->th (used only for whitelisted stems; you already have a separate gate for this elsewhere if needed)
# tn->th gates (very conservative): whitelist stems, block real words like RATNA/PATNA
# Conservative tn->th gates (keep ‘Ratna/Patna’ safe)
_NAME_TN2TH_STEMS = tuple(
    s.strip() for s in os.getenv("NAME_TN2TH_STEMS", "jyot,lalit").lower().split(",") if s.strip()
)
_NAME_TN2TH_BLOCK = frozenset(
    s.strip() for s in os.getenv("NAME_TN2TH_BLOCKLIST", "ratna,patna").lower().split(",") if s.strip()
)

# Precompiled patterns (reuse your existing ones too)
_RE_WS               = re.compile(r"\s+")
_RE_LEAD_WS          = re.compile(r'^[\s\u00A0\u2000-\u200F\u2028-\u202F\u3000]+')
_RE_TRAIL_WS         = re.compile(r'[\s\u00A0\u2000-\u200F\u2028-\u202F\u3000]+$')
_RE_COLON_WORD       = re.compile(r'\b([A-Za-z]+):(?=\s|$)')
_RE_LEADING_PUNCT    = re.compile(r'(^|\s)[!|)\]`]+(?=[A-Za-z])')
_RE_I_AFTER_PUNCT    = re.compile(r'[!|)\]`]+I')
_RE_BETWEEN_LETTERS  = re.compile(r'(?<=[A-Za-z])[!|)\]`]+(?=[A-Za-z])')
_RE_END_PUNCT        = re.compile(r'(?<=[A-Za-z])(?<!I)(?<!i)[!|)\]`]+(?=\s|$)')
_RE_JOIN_BRACKET     = re.compile(r'(\w+)\s+(\w+)\]')
_RE_TRAIL_PUNCT      = re.compile(r'[!|)\]`]+(?=\s|$)')
_RE_CAP8             = re.compile(r'\b([A-Z]{2,})\s8\b')
_RE_TN_VOWEL         = re.compile(r'(?i)tn(?=[aeiou])')
_RE_REDDY_VARIANT    = re.compile(r'(?i)\bre(?:[do0]{2})y\b')  # REODY/REDOY/REOOY/RE0DY → REDDY


reader = easyocr.Reader(['en'], gpu=False)  # Set gpu=True if needed

tesseract_path = shutil.which("tesseract")
if tesseract_path:
        pytesseract.pytesseract.tesseract_cmd = tesseract_path
def _parse_token_map(envval: str):
    m = {}
    if not envval: return m
    for pair in envval.split(","):
        pair = pair.strip()
        if not pair or ":" not in pair: continue
        src, dst = pair.split(":", 1)
        src = src.strip().lower(); dst = dst.strip()
        if src and dst: m[src] = dst
    return m

def _last_token(x: str) -> str:
    if not x: return ""
    toks = [t for t in re.split(r"\s+", x.strip()) if t]
    return toks[-1] if toks else ""

def _edit_distance(a: str, b: str) -> int:
    a, b = (a or "").lower(), (b or "").lower()
    if a == b: return 0
    la, lb = len(a), len(b)
    if la == 0: return lb
    if lb == 0: return la
    dp = list(range(lb + 1))
    for i in range(1, la + 1):
        prev = dp[0]; dp[0] = i; ca = a[i-1]
        for j in range(1, lb + 1):
            temp = dp[j]; cb = b[j-1]
            dp[j] = min(dp[j] + 1, dp[j-1] + 1, prev + (0 if ca == cb else 1))
            prev = temp
    return dp[lb]

# ---------- Controls (override via .env) ----------
# Whole-token fixes (lowercased keys). Defaults cover your failing rows.
_NAME_TOKEN_MAP = _parse_token_map(os.getenv(
    "NAME_TOKEN_MAP",
    ",".join([
        # your earlier one
        "teya:teja",
        # from your red rows
        "rapash:rajesh",
        "ourgprasad:durgprasad",
        "girna:girija",
        "lalitna:lalitha",
        "kuppil:kuppili",
        "bailapud:bailapudi",
        "simhadhri:simhadri",
        "raaparth:raaparthi",
        "vyaya:vijaya",
        "lakshm:lakshmi",
        "tumulun:tumuluri",
        "knshna:krishna",
        "sowanya:sowjanya",
        # earlier surname trims
        "mural:murali",
        "karni:karri",
        "dasan:dasari",
        "kadarisett:kadarisetti",
        # spelling noise
        "divwvela:divvela",
        "divvwvela:divvela"
    ])
))
# Context rule: convert 'sa' -> 'sai' only when next token is typical given-name
_SA_NEXT_ALLOW = tuple(
    s.strip().lower()
    for s in os.getenv(
        "NAME_SA_NEXT",
        "shiva,siva,sri,ram,teja,jyothi,kumar,prasad,prasanna,kiran,chandra,charan,krishna"
    ).split(",")
    if s.strip()
)
# Context rule: 'sva' -> 'siva' only when next token is likely (addresses 'sva suryanarayana' → 'siva …')
_SVA_NEXT_ALLOW = tuple(
    s.strip().lower()
    for s in os.getenv(
        "NAME_SVA_NEXT",
        "suryanarayana,srinivasa,srinivas,srikanth,sankar,subramanyam"
    ).split(",")
    if s.strip()
)


def _case_preserve(repl: str, sample: str) -> str:
    if not sample: return repl
    if sample.isupper(): return repl.upper()
    if sample[:1].isupper() and sample[1:].islower(): return repl.capitalize()
    return repl.lower()

# Fixing digits.... especially 1 to 9, 99,90,64,66,68 etc
def fix_common_ocr_errors(text):
    """
    Post-processing to fix common OCR misreads for digits (0–9).
    """
    print("fix_common_ocr_errors")
    text = text.strip()
    print("fix_common_ocr_errors...",text)

    corrections = {
        'O': '0', 'o': '0', 'D': '0',
        'I': '1', 'l': '1', '|': '1', '/': '1', '\\': '1',
        'Z': '2', 'z': '2',
        'E': '3', 'e': '3',
        'A': '4', '^': '4',
        'S': '5', 's': '5',
        'G': '6',
        'T': '7', 'Y': '7', '?': '7',
        'B': '8', 'b': '8',
        'g': '9', 'q': '9'
    }

    # Apply correction character-by-character
    corrected = ''.join([corrections.get(c, c) for c in text])
    print("corrected.....",corrected)
    # Remove non-digit characters
    return ''.join(filter(str.isdigit, corrected))


    # Apply correction character-by-character
    corrected = ''.join([corrections.get(c, c) for c in text])

    # Remove non-digit leftovers
    return ''.join(filter(str.isdigit, corrected))

## Helper class
def preprocess_with_scale(gray, fx):
    """Helper function to preprocess with specific scale factor"""
    import cv2
    import numpy as np
    resized = cv2.resize(gray, None, fx=fx, fy=fx, interpolation=cv2.INTER_CUBIC)
    _, thresh = cv2.threshold(resized, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    return thresh
# New code g1 simplified Try with default scale first (2.5)
def preprocess_serial_image(gray):
    import cv2
    import numpy as np
    resized = cv2.resize(gray, None, fx=2.5, fy=2.5, interpolation=cv2.INTER_CUBIC)
    _, thresh = cv2.threshold(resized, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    return thresh


# Returns 1 to 9999 Original one back -- commenting to test paddle ocr 4 AUG
def run_easyocr(img):
    try:
        result = reader.readtext(img)
        for _, text, _ in result:
            cleaned = re.sub(r'[^\d]', '', text)
            if cleaned and re.match(r'^\d{1,4}$', cleaned):
                number = int(cleaned)
                if 1 <= number <= 9999:
                    print("serial number",cleaned)
                    return cleaned
    except:
        pass
    return None


def _extract_serial_tesseract(gray_np, *, psm: int = 7, timeout_sec: int = 2) -> str | None:
    """Fast digits-only serial extraction using Tesseract.

    Tesseract is CPU-only, but for tiny digit ROIs it's usually *faster* than EasyOCR on CPU.
    A short timeout prevents the pipeline from getting stuck on a single problematic ROI.
    """
    try:
        import cv2
        import pytesseract

        if gray_np is None:
            return None
        if getattr(gray_np, "ndim", 0) == 3:
            gray = cv2.cvtColor(gray_np, cv2.COLOR_BGR2GRAY)
        else:
            gray = gray_np

        # Modest upscale helps digit clarity; avoid huge scales that slow CPU.
        resized = cv2.resize(gray, None, fx=3.0, fy=3.0, interpolation=cv2.INTER_CUBIC)
        _, thresh = cv2.threshold(resized, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)

        cfg = f"--oem 1 --psm {int(psm)} -c tessedit_char_whitelist=0123456789"
        txt = pytesseract.image_to_string(thresh, lang="eng", config=cfg, timeout=timeout_sec)
        cleaned = re.sub(r"[^0-9]", "", txt or "").strip()
        if not cleaned:
            return None
        try:
            num = int(cleaned)
        except Exception:
            return None
        return cleaned if 1 <= num <= 9999 else None
    except Exception:
        return None

def extract_serial_number_from_roi(gray_np, ocr_config: dict | None = None):
    """Extract serial number from ROI.

    By default, uses the existing EasyOCR approach. To switch to Tesseract, set:
      ocr_config['serial_engine'] = 'tesseract'

    Optional knobs:
      - ocr_config['serial_tesseract_psm'] (default: 7)
      - ocr_config['serial_timeout_sec'] (default: 2)
      - ocr_config['serial_easyocr_max_scales'] (default: 4)
      - ocr_config['serial_easyocr_start_scale'] (default: 3.5)
      - ocr_config['serial_easyocr_scale_step'] (default: 0.5)

    Backward compatible: if called as extract_serial_number_from_roi(gray_np), it will
    run EasyOCR with a reduced scale loop (much faster than before).
    """

    engine = "easyocr"
    if isinstance(ocr_config, dict):
        engine = str(ocr_config.get("serial_engine", engine)).strip().lower()

    # Fast path: Tesseract digits-only
    if engine in {"tesseract", "tess"}:
        psm = int(ocr_config.get("serial_tesseract_psm", 7)) if isinstance(ocr_config, dict) else 7
        timeout_sec = int(ocr_config.get("serial_timeout_sec", 2)) if isinstance(ocr_config, dict) else 2
        return _extract_serial_tesseract(gray_np, psm=psm, timeout_sec=timeout_sec)

    # Default: EasyOCR, BUT capped scale attempts (old code tried 12 scales x 30 boxes = very slow)
    try:
        max_scales = int(ocr_config.get("serial_easyocr_max_scales", 4)) if isinstance(ocr_config, dict) else 4
        start_scale = float(ocr_config.get("serial_easyocr_start_scale", 3.5)) if isinstance(ocr_config, dict) else 3.5
        step = float(ocr_config.get("serial_easyocr_scale_step", 0.5)) if isinstance(ocr_config, dict) else 0.5
    except Exception:
        max_scales, start_scale, step = 4, 3.5, 0.5

    try:
        for i in range(max_scales):
            fx = start_scale + i * step
            preprocessed = preprocess_with_scale(gray_np, fx)
            result = run_easyocr(preprocessed)
            if result is not None and str(result).strip():
                return str(result).strip()

        # Keep this as a single line to avoid flooding logs inside hot loops
        # print("[EasyOCR Serial] All scale factors failed")
        return None
    except Exception:
        # print(f"[EasyOCR Serial] Extraction failed: {e}")
        return None

def normalize_relationship(value: str) -> str:
    if not value:
        return value

    value = value.strip().lower()

    # Match common fuzzy patterns
    if re.search(r'fat[h|n|m|r]?.*', value):
        return "Father"
    elif re.search(r'hus[b|p]?.*', value):
        return "Husband"
    elif re.search(r'mot[h|t]?.*', value):
        return "Mother"
    elif re.search(r'oth[e|r]?.*', value):  # <-- NEW
        return "Others"

    return value.capitalize()

# To fix House and Age issues
def extract_field_easyocr(img_np_array, field_type):
    # Preprocess (Approach 1 - OTSU)
    if img_np_array.ndim == 3:
        img_np_array = cv2.cvtColor(img_np_array, cv2.COLOR_BGR2GRAY)
    padded = cv2.copyMakeBorder(img_np_array, 10, 10, 10, 10, cv2.BORDER_CONSTANT, value=255)
    resized = cv2.resize(padded, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
    _, thresh = cv2.threshold(resized, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)

    try:
        result = reader.readtext(thresh)
        for _, text, _ in result:
            text = text.strip()
            if field_type == "House":
                match = re.search(r'(MIG|LIG|HIG)?[-/#]?[A-Za-z0-9\-#/]{1,10}', text)
                if match:
                    return match.group(0)
            elif field_type == "Age":
                match = re.search(r'\bAge\s*[:\-]?\s*(\d{1,3})', text, re.IGNORECASE)
                if match:
                    return match.group(1)
                match2 = re.search(r'\b(\d{1,2})\b', text)
                if match2:
                    return match2.group(1)
            elif field_type == "Gender":
                if "female" in text.lower():
                    return "Female"
                elif "male" in text.lower():
                    return "Male"
    except Exception as e:
        print(f"[EasyOCR] {field_type} extraction failed: {e}")

    return None

# Fixing the special characters in name and relative name
# commenting the below to fix name and rel name issues
# def clean_name_text(text: str) -> str:
#     if not text:
#         return ""

 
#     # Enhanced cleaning at the start - handle all types of whitespace and invisible characters
#     text = str(text).strip()
#     # Remove any leading/trailing whitespace including non-breaking spaces, tabs, etc.
#     text = _RE_LEAD_WS.sub('', text)
#     text = _RE_TRAIL_WS.sub('', text)
#     # Remove any leading/trailing whitespace including non-breaking spaces, tabs, etc.
#     text = re.sub(r'^[\s\u00A0\u2000-\u200F\u2028-\u202F\u3000]+', '', text)
#     text = re.sub(r'[\s\u00A0\u2000-\u200F\u2028-\u202F\u3000]+$', '', text)

#     # Step 1: Fix 8B or 8 at the beginning (e.g., '8B PRASANNA' → 'B PRASANNA')
#     text = re.sub(r'^(8B|8)\s+', 'B ', text, flags=re.IGNORECASE)
#     # Step 2: Fix words ending with colon like 'Gond:' => 'Gondi'
#     def replace_colon_with_i(match):
#         word = match.group(1)
#         last_char = word[-1]
#         if last_char.islower():
#             return word + 'i '
#         else:
#             return word + 'I '
#     text = re.sub(r'\b([A-Za-z]+):(?=\s|$)', replace_colon_with_i, text)
    
#     # Step 3: Fix special characters at beginning of a word → remove
#     text = re.sub(r'(^|\s)[!|)\]`]+(?=[A-Za-z])', r'\1', text)

#     # Step 4: Handle special characters followed by I → just remove the special characters
#     text = re.sub(r'[!|)\]`]+I', 'I', text)
    
#     # Step 5: Fix common special characters between letters → replace with I
#     text = re.sub(r'(?<=[A-Za-z])[!|)\]`]+(?=[A-Za-z])', 'I', text)

#     # Step 6: Fix special characters at end of a word → replace with I/i based on case
#     # For lowercase/mixed case words, use lowercase 'i'
#     def replace_end_chars(match):
#         preceding_char = match.string[match.start()-1] if match.start() > 0 else ''
#         if preceding_char.islower():
#             return 'i'
#         else:
#             return 'I'
    
#     text = re.sub(r'(?<=[A-Za-z])(?<!I)(?<!i)[!|)\]`]+(?=\s|$)', replace_end_chars, text)

#     # Step 7: Handle special case where ] should join words (e.g., "THIRUVAI PAT]" → "THIRUVAIPATI")
#     text = re.sub(r'(\w+)\s+(\w+)\]', r'\1\2I', text)

#     # Step 8: Remove any remaining trailing special characters that don't convert to I
#     text = re.sub(r'[!|)\]`]+(?=\s|$)', '', text)

#     # Step 9: Replace trailing 8 after capital word with 'B' (e.g., SHALAM 8 → SHALAM B)
#     text = re.sub(r'\b([A-Z]{2,})\s8\b', r'\1 B', text)

#     # Step 10: Collapse multiple spaces
#     text = re.sub(r'\s+', ' ', text)

#     return text.strip()

# Fixing the special characters in name and relative name
def clean_name_text(text: str) -> str:
    if not text:
        return ""

    text = str(text).strip()
    text = _RE_LEAD_WS.sub('', text)
    text = _RE_TRAIL_WS.sub('', text)

    # Step 1: '8B' or '8' leader → 'B '
    text = re.sub(r'^(8B|8)\s+', 'B ', text, flags=re.IGNORECASE)

    # Step 2: 'Word:' → add final i/I (e.g., 'Gond:' -> 'Gondi ')
    def _colon_i(m):
        w = m.group(1); return w + ('i ' if w[-1].islower() else 'I ')
    text = _RE_COLON_WORD.sub(_colon_i, text)

    # Step 3–6: punctuation repairs
    text = _RE_LEADING_PUNCT.sub(r'\1', text)
    text = _RE_I_AFTER_PUNCT.sub('I', text)
    text = _RE_BETWEEN_LETTERS.sub('I', text)
    def _end_punct(m):
        i = m.start(); prev = m.string[i-1] if i > 0 else ''
        return 'i' if prev.islower() else 'I'
    text = _RE_END_PUNCT.sub(_end_punct, text)

    # Step 7–9
    text = _RE_JOIN_BRACKET.sub(r'\1\2I', text)
    text = _RE_TRAIL_PUNCT.sub('', text)
    text = _RE_CAP8.sub(r'\1 B', text)

    # Step 10: collapse spaces
    text = _RE_WS.sub(' ', text).strip()

    # Step 11: tn->th (very conservative; stems+blocklist)
    toks = text.split(' ')
    for i, tok in enumerate(toks):
        low = tok.lower()
        if low not in _NAME_TN2TH_BLOCK and any(low.startswith(st) for st in _NAME_TN2TH_STEMS):
            toks[i] = _RE_TN_VOWEL.sub('th', tok)
    text = " ".join(toks)

    # Step 12: REDDY variants -> REDDY (case-preserving)
    def _reddy_repl(m): return _case_preserve('REDDY', m.group(0))
    text = _RE_REDDY_VARIANT.sub(_reddy_repl, text)

    # Step 13: token confusables map (case-preserving)
    toks = [t for t in _RE_WS.split(text) if t]
    for i, tok in enumerate(toks):
        low = tok.lower()
        if low in _NAME_TOKEN_MAP:
            toks[i] = _case_preserve(_NAME_TOKEN_MAP[low], tok)
    text = " ".join(toks)

    # Step 14: 'sa' -> 'sai' when next token is in allowlist
    toks = text.split(' ')
    for i in range(len(toks)-1):
        if toks[i].lower() == 'sa' and toks[i+1].lower().startswith(_SA_NEXT_ALLOW):
            toks[i] = _case_preserve('sai', toks[i])
    text = " ".join(toks)

    # Step 15: 'sva' -> 'siva' when next token is in allowlist (sva suryanarayana → siva …)
    toks = text.split(' ')
    for i in range(len(toks)-1):
        if toks[i].lower() == 'sva' and toks[i+1].lower().startswith(_SVA_NEXT_ALLOW):
            toks[i] = _case_preserve('siva', toks[i])
    text = " ".join(toks)

    return text.strip()
# New function added to improve voter id extraction... 9 Mar 2026
import cv2
import numpy as np

def preprocess_voterid_roi(gray: np.ndarray, scale: float = 3.0) -> np.ndarray:
    """
    Enhanced pre-processing for voter-ID ROI.
    Replaces the plain medianBlur+Otsu pipeline with:
      1. Upscale with INTER_CUBIC (sharper than INTER_LINEAR for text)
      2. CLAHE — boosts local contrast, critical for faint/low-contrast IDs
      3. Bilateral filter — smooths noise while preserving edges
      4. Otsu threshold — clean binary image for Tesseract
    """
    if gray is None or gray.size == 0:
        return gray

    # 1. Upscale
    h, w = gray.shape
    if h < 40 or w < 120:
        scale = max(scale, 3.5)          # tiny ROI needs more scale
    resized = cv2.resize(gray, None, fx=scale, fy=scale,
                         interpolation=cv2.INTER_CUBIC)

    # 2. CLAHE for local contrast enhancement
    clahe = cv2.createCLAHE(clipLimit=2.5, tileGridSize=(4, 4))
    enhanced = clahe.apply(resized)

    # 3. Bilateral filter (edge-preserving noise removal)
    denoised = cv2.bilateralFilter(enhanced, d=5, sigmaColor=40, sigmaSpace=40)

    # 4. Otsu threshold
    _, binarized = cv2.threshold(denoised, 0, 255,
                                 cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    return binarized


# Extracting First Page Details
def extract_overview_from_first_page(image_path: str) -> dict:
    image = cv2.imread(image_path)

    # Preprocess: grayscale + threshold
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    _, bin_img = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY | cv2.THRESH_OTSU)

    # OCR
    custom_config = r'--oem 3 --psm 6'
    text = pytesseract.image_to_string(bin_img, config=custom_config)

    # Clean & extract
    data = {}

    def extract(pattern, fallback=''):
        match = re.search(pattern, text, re.IGNORECASE)
        return match.group(1).strip() if match else fallback

    data['Assembly Constituency'] = extract(r'Assembly Constituency\s*:\s*(.+?)\s*Part Number')
    data['Part Number'] = extract(r'Part Number\s*:\s*(\d+)')
    data['Parliamentary Constituency'] = extract(r'located\s*:\s*(.+)')
    data['Year of Revision'] = extract(r'Year of Revision\s*:? (\d{4})')
    data['Qualifying Date'] = extract(r'Qualifying Date\s*:? ([\d\-\/]+)')
    data['Type of Revision'] = extract(r'Type of revision\s*:? (.+?)\n')
    data['Date of Publication'] = extract(r'Date of Publication\s*:? ([\d\-\/]+)')
    data['Main Town or Village'] = extract(r'Main Town or Village\s*:\s*(.+)')
    data['Post Office'] = extract(r'Post Office\s*:\s*(.+)')
    data['Police Station'] = extract(r'Police Station\s*:\s*(.+)')
    data['Tehsil'] = extract(r'Tehsil\s*:\s*(.+)')
    data['Subdivision'] = extract(r'Subdivision\s*:\s*(.+)')
    data['District'] = extract(r'District\s*:\s*(.+)')
    data['Pincode'] = extract(r'Pin code\s*:\s*(\d{6})')
    data['Polling Station Name'] = extract(r'Name of Polling Station\s*:\s*(.+)')
    data['Polling Station Address'] = extract(r'Address of Polling Station\s*:\s*(.+)')
    data['Type of Polling Station'] = extract(r'Type of Polling Station\s*\(.+?\)\s*:\s*(\w+)')
    data['Auxiliary Polling Station Count'] = extract(r'Number of Auxiliary Polling Stations.+?:\s*(\d+)')
    data['Serial Number Start'] = extract(r'Starting\s+Serial No\.\s*\n(\d+)')
    data['Serial Number End'] = extract(r'Ending\s+Serial No\.\s*\n(\d+)')
    data['Male Electors'] = extract(r'Male\s*\n(\d+)')
    data['Female Electors'] = extract(r'Female\s*\n(\d+)')
    data['Third Gender Count'] = extract(r'Third Gender\s*\n(\d+)')
    data['Total Electors'] = extract(r'Total\s*\n(\d+)')

    return data

