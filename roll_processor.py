
# Optimized Electoral Roll Processor with significant performance improvements 
# Added voter deleted logic and populating the data 17 APR 2026
# Added voter deleted logic and populating the data to improve the performance 19 APR 2026
import os
import datetime
from dotenv import load_dotenv

load_dotenv()

# Force thread limits early
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")
os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("NUMEXPR_NUM_THREADS", "1")

from electoral_roll_extractor_base import ElectoralRollProcessorBase
import pandas as pd
import re
import shutil
import pytesseract
import cv2
import numpy as np
from PIL import Image
from concurrent.futures import ThreadPoolExecutor, as_completed
from pytesseract import image_to_string as _IMAGE_TO_STRING_ORIG
#import os
from voterid_utilities import extract_serial_number_from_roi, normalize_relationship, clean_name_text, extract_field_easyocr
from voterid_utilities import preprocess_voterid_roi
from openpyxl import load_workbook
import uuid
import tempfile
from pdf2image import convert_from_path
import gc

# ======= Optimized OCR Configuration =======
try:
    _OCR_WORKERS = min(int(os.getenv("OCR_THREADS", str(max(4, os.cpu_count() or 8)))), 8)  # Cap at 8
except Exception:
    _OCR_WORKERS = min(max(4, os.cpu_count() or 8), 8)

_TESS_POOL = ThreadPoolExecutor(max_workers=_OCR_WORKERS)

# Pre-compiled regex patterns for better performance
VOTER_ID_PATTERN = re.compile(r'\b([A-Z]{3}\d{7})\b')
# Strict = valid EPIC only
VOTER_ID_PATTERN_STRICT = re.compile(r'\b([A-Z]{3}\d{7})\b')
# 4 Mar 2026 Fix
# Lenient = 9–10 alnum token (lets sanitizer fix 1SH…, WD#######, …)
VOTER_ID_PATTERN_LENIENT = re.compile(r'\b([A-Z0-9]{9,10})\b')
# AFTER — remove \b boundaries, use lookahead/lookbehind instead
# \b fails when token is adjacent to other alnum chars (OCR often has no spaces)
# VOTER_ID_PATTERN_STRICT  = re.compile(r'(?<![A-Z0-9])([A-Z]{3}\d{7})(?![A-Z0-9])')
# VOTER_ID_PATTERN_LENIENT = re.compile(r'(?<![A-Z0-9])([A-Z0-9]{9,10})(?![A-Z0-9])')

NAME_PATTERN = re.compile(r'Name\s*[:;>\-=]*\s*(.*)', re.IGNORECASE)
RELATION_PATTERN = re.compile(r'\b(Fat\w*|Husb\w*|Wif\w*|Moth\w*|Oth\w*)\b\s*[:\-]?\s*(.*)', re.IGNORECASE)
HOUSE_PATTERN = re.compile(r'(House\s*(No\.?|Number)?[:\-]?\s*)(.*)', re.IGNORECASE)
AGE_PATTERN = re.compile(r'Age\s*[:\-]?\s*(\d{2,3})', re.IGNORECASE)
GENDER_PATTERN = re.compile(r'Gender\s*:\s*(\w+)', re.IGNORECASE)
AGE_EXTRACT_RE = re.compile(r'\b(?:age|ge|agc|ago)\b\s*[:\-]?\s*(\d{2,3})', re.IGNORECASE)

# Put this near your other regex constants
STOP_FIELDS_RE = re.compile(
    r'(?im)^\s*(?:Name\s*:|House\s*Number|Age\b|Gender\b|Photo\b|Available\b|Elector\b|EPIC\b|Serial\b|S\.?No\.?|SNO\b)'
)

OTHERS_RE = re.compile(r'(?is)\bothers(?:\s*name)?\b')                 # 'Others' or 'Others Name'
REL_FHM_RE = re.compile(r'(?is)\b(father|husband|mother)s?\s*name\b')  # Father/Husband/Mother Name


# maps used when a digit appears in the first 3 positions (should be letters)
NUM_TO_LET = {'0':'O','1':'I','2':'Z','5':'S','6':'G','8':'B','4':'A'}
LET_TO_NUM = {'O':'0','Q':'0','I':'1','L':'1','Z':'2','S':'5','B':'8','G':'6','T':'7'}

# Optional: common prefixes you see in your data; used when a leading letter is missing (9-char case)
EPIC_PREFIX_GUESSES = os.getenv("EPIC_PREFIX_GUESSES", "DWD,XBO,ISH").split(",")

# Noise translation table
_NOISE_TRANS = str.maketrans({'|': ' ', '_': ' '})

# Reuse the reader already loaded by voterid_utilities — avoids a second ~1-2 GB model load per process
from voterid_utilities import reader

def _cut_at_next_field(tail: str) -> str:
    """Return tail text up to (but not including) the next field header on any later line."""
    m = STOP_FIELDS_RE.search(tail)
    frag = tail[:m.start()] if m else tail
    return frag.strip()

def _final_clean(name_text: str) -> str:
    # Remove any stray prefixes and tidy up
    s = re.sub(r'(?i)^(?:husbands?|fathers?|mothers?|others)\s*name\s*[:=\-]*', '', name_text).strip()
    s = re.sub(r'(?i)^name\s*[:=\-]*', '', s).strip()
    s = clean_name_text(s)
    s = re.sub(r"[^A-Za-z\s\.'-]+$", '', s).strip()
    return s


def _batch_process_rois(roi_data_list, config_str):
    """
    Batch process multiple ROIs in parallel
    roi_data_list: [(roi_image, roi_type, index), ...]
    """
    results = {}
    futures = []
    
    for roi_data in roi_data_list:
        roi_img, roi_type, idx = roi_data
        if roi_img is None:
            results[idx] = ""
            continue
            
        # Ensure grayscale
        if roi_img.ndim == 3:
            roi_img = cv2.cvtColor(roi_img, cv2.COLOR_BGR2GRAY)
        
        pil_img = Image.fromarray(roi_img)
        future = _TESS_POOL.submit(_IMAGE_TO_STRING_ORIG, pil_img, 'eng', config_str)
        futures.append((future, idx))
    
    for future, idx in futures:
        try:
            results[idx] = future.result() or ""
        except Exception:
            results[idx] = ""
    
    return results


def _unverified(page_num, box_num):
    return f"UNVERIFIED_P{page_num}_{box_num}" if page_num is not None and box_num is not None else "UNVERIFIED"

def sanitize_voter_id(voter_id_raw: str, enable: bool = True,
                      page_num: int | None = None, box_num: int | None = None) -> str:
    """
    Enforce EPIC format (AAA9999999) with OCR-friendly repairs:
      - Fix digits in the 3-letter prefix (e.g., 1→I, 0→O, 2→Z, 5→S, 8→B, 6→G, 4→A)
      - Fix letters in the 7-digit suffix (e.g., B→8, O/Q→0, I/L→1, Z→2, S→5, G→6, T→7)
      - Restore missing first letter when length==9 (e.g., WD####### → DWD#######)
      - Normalize ?WD####### (I/1/2/9WD → DWD) BEFORE other prefix mapping
      - FIX A: Drop fake '0' at position 3 when OCR gives 11 chars (e.g. TMO02573392 → TMO2573392)
      - FIX B: Restore missing middle letter in prefix (e.g. TO3238227 → TMO3238227)
    Returns UNVERIFIED_P{page_num}_{box_num} if it can't repair.
    """
    if not enable:
        return str(voter_id_raw).strip()

    # Clean and uppercase
    s = re.sub(r'[^A-Za-z0-9]', '', str(voter_id_raw or '')).upper()

    # Accept 9-11 chars: 11 needed for FIX A (fake-zero insertion case)
    m = re.search(r'[A-Z0-9]{9,11}', s)
    if not m:
        return _unverified(page_num, box_num)
    s = m.group(0)
    if len(s) > 11:
        s = s[:11]

    # --- FIX A: 11-char token — OCR inserted fake '0' after the 3-letter prefix ---
    # e.g. OCR gives 'TMO02573392' (11 chars) → drop the '0' at pos 3 → 'TMO2573392'
    # Pattern: exactly 3 letters + '0' + 7 digits = 11 chars
    if len(s) == 11:
        if re.match(r'^[A-Z]{3}0\d{7}$', s):
            print(f"[fake0_fix] '{s}' → dropping fake 0 → '{s[:3] + s[4:]}'")
            s = s[:3] + s[4:]   # TMO02573392 → TMO2573392
        else:
            s = s[:10]          # fallback: take first 10

    # --- FIX B: 9-char token where middle letter of prefix is missing ---
    # e.g. OCR gives 'TO3238227' (T and O are first+last of TMO, M is missing)
    # Check known prefixes where pref[0]==s[0] and pref[2]==s[1]
    if len(s) == 9 and re.match(r'^[A-Z]{2}\d{7}$', s):
        _known_b = [p.strip().upper() for p in EPIC_PREFIX_GUESSES if len(p.strip()) == 3]
        _fixed_b = False
        for pref in _known_b:
            if pref[0] == s[0] and pref[2] == s[1]:
                print(f"[missing_mid_fix] '{s}' → inserting middle '{pref[1]}' → '{pref + s[2:]}'")
                s = pref + s[2:]   # 'TO3238227' → 'TMO' + '3238227' = 'TMO3238227'
                _fixed_b = True
                break
        # If FIX B did not fire, fall through to existing 9-char first-letter inference below
        if _fixed_b and len(s) == 10:
            pass  # already repaired, skip the 9-char block below

    # --- Existing: 9-char = missing FIRST letter (e.g. WD####### → DWD#######) ---
    if len(s) == 9 and re.match(r'^[A-Z]{2}\d{7}$', s):
        two = s[:2]
        lead = {'WD': 'D', 'SH': 'I', 'BO': 'X'}.get(two)
        if not lead:
            for pref in (p.strip().upper() for p in EPIC_PREFIX_GUESSES if p.strip()):
                if len(pref) == 3 and pref[1:] == two:
                    lead = pref[0]; break
        if lead:
            s = lead + s
        else:
            return _unverified(page_num, box_num)

    if len(s) < 10:
        return _unverified(page_num, box_num)

    # --- Repair prefix (first 3 should be letters) ---
    raw_prefix = s[:3]
    prefix_mapped = ''.join(NUM_TO_LET.get(ch, ch) for ch in raw_prefix)
    if raw_prefix in ("OWD", "IWD", "1WD", "2WD", "3WD", "9WD"):
        prefix_str = "DWD"
    else:
        prefix_str = prefix_mapped

    if not re.fullmatch(r'[A-Z]{3}', prefix_str):
        return _unverified(page_num, box_num)

    # --- Programmatic prefix recovery using edit distance ---
    # Driven purely by EPIC_PREFIX_GUESSES in .env e.g. EPIC_PREFIX_GUESSES=TMO,GVE,FTG,DWD,XBO,ISH
    # Strategy:
    #   edit_dist == 0  → already a known prefix, leave it alone
    #   edit_dist == 1  → single char OCR noise → safe to autocorrect
    #   edit_dist == 2  → only correct if exactly ONE known prefix at distance 2
    #   edit_dist >= 3  → leave as-is (may be a valid unknown prefix)
    # Fixing Voter Id issues
    # _known = [p.strip().upper() for p in EPIC_PREFIX_GUESSES if len(p.strip()) == 3]
    # if _known and prefix_str not in _known:
    #     def _edit_dist(a, b):
    #         return sum(ca != cb for ca, cb in zip(a, b)) + abs(len(a) - len(b))
    #     ranked = sorted(_known, key=lambda p: _edit_dist(prefix_str, p))
    #     best   = ranked[0]
    #     best_d = _edit_dist(prefix_str, best)
    #     if best_d == 1:
    #         print(f"[prefix_fix] '{prefix_str}' → '{best}' (edit_dist=1)")
    #         prefix_str = best
    #     elif best_d == 2:
    #         at_dist2 = [p for p in _known if _edit_dist(prefix_str, p) == 2]
    #         if len(at_dist2) == 1:
    #             print(f"[prefix_fix] '{prefix_str}' → '{best}' (edit_dist=2, unambiguous)")
    #             prefix_str = best
    #         else:
    #             print(f"[prefix_fix] '{prefix_str}' ambiguous at edit_dist=2, leaving as-is")
    _known = [p.strip().upper() for p in EPIC_PREFIX_GUESSES if len(p.strip()) == 3]
    if _known and prefix_str not in _known:
        def _edit_dist(a, b):
            return sum(ca != cb for ca, cb in zip(a, b)) + abs(len(a) - len(b))
        ranked = sorted(_known, key=lambda p: _edit_dist(prefix_str, p))
        best   = ranked[0]
        best_d = _edit_dist(prefix_str, best)
        if best_d == 1:
            # Single-char OCR noise: safe to autocorrect
            print(f"[prefix_fix] '{prefix_str}' → '{best}' (edit_dist=1)")
            prefix_str = best
        elif best_d == 2:
            # *** CHANGED: NEVER auto-correct at distance 2 ***
            # Two-char diffs are too ambiguous (e.g. FNF vs FTG = dist 2).
            # Log a WARNING and leave the prefix as-is. If this is a real
            # series, add it to EPIC_PREFIX_GUESSES; if it's noise, it will
            # fail the fullmatch check and become UNVERIFIED.
            print(f"[prefix_fix WARNING] '{prefix_str}' is dist-2 from '{best}'. "
                f"If this is a valid series, add it to EPIC_PREFIX_GUESSES.")
            # prefix_str = best  <-- REMOVED
        # edit_dist >= 3: leave as-is (unchanged)

    # --- Repair suffix (last 7 should be digits) ---
    digits = list(s[3:10])
    for i, ch in enumerate(digits):
        if not ch.isdigit():
            mapped = LET_TO_NUM.get(ch)
            if not mapped:
                return _unverified(page_num, box_num)
            digits[i] = mapped
    suffix_str = ''.join(digits)

    candidate = prefix_str + suffix_str
    return candidate if re.fullmatch(r'[A-Z]{3}\d{7}', candidate) else _unverified(page_num, box_num)

def _detect_deletion_prefix(gray):
    """
    Returns the deletion letter ('S', 'D', …) or '' if no deletion marker found.
    Never produces false positives on normal voters because OCR is only attempted
    when TWO nested rectangular frames are detected in the serial ROI.
    Module-level for thread-pool submission.
    """
    if gray is None or gray.size == 0:
        return ''

    h, w = gray.shape[:2]
    full_area = h * w

    _, bw = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    contours, _ = cv2.findContours(bw, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)

    frame_boxes = []
    for cnt in contours:
        cx, cy, cw, ch = cv2.boundingRect(cnt)
        bbox_area = cw * ch
        if bbox_area == 0:
            continue
        solidity = cv2.contourArea(cnt) / bbox_area
        pct      = bbox_area / full_area
        if 0.04 < pct < 0.90 and solidity < 0.30 and cw > 12 and ch > 12:
            frame_boxes.append((bbox_area, cx, cy, cw, ch))

    if len(frame_boxes) < 2:
        return ''

    frame_boxes.sort()
    _, cx, cy, cw, ch = frame_boxes[0]
    print(f"[deletion_prefix] {len(frame_boxes)} frames, "
          f"innermost ({cx},{cy}) {cw}×{ch}")

    margin = max(3, int(min(cw, ch) * 0.12))
    x1 = min(cx + margin, w - 1);  y1 = min(cy + margin, h - 1)
    x2 = max(cx + cw - margin, x1 + 1)
    y2 = max(cy + ch - margin, y1 + 1)
    inner = gray[y1:y2, x1:x2]
    if inner.size == 0:
        return ''

    inner_up  = cv2.resize(inner, None, fx=4, fy=4, interpolation=cv2.INTER_CUBIC)
    padded    = cv2.copyMakeBorder(inner_up, 20, 20, 20, 20,
                                   cv2.BORDER_CONSTANT, value=255)
    _, bw_char = cv2.threshold(padded, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)

    def _letter(s):
        s = (s or '').strip()
        m = re.match(r'^([A-Za-z]+)', s)
        if not m:
            return ''
        r = m.group(1).upper()
        if len(r) > 1 and len(set(r)) == 1:
            r = r[0]
        return r

    cfg10 = ('--oem 1 --psm 10 '
             '-c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ '
             '-c load_system_dawg=0 -c load_freq_dawg=0')
    cfg7  = ('--oem 1 --psm 7  '
             '-c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ '
             '-c load_system_dawg=0 -c load_freq_dawg=0')
    for cfg in (cfg10, cfg7):
        r = _letter(pytesseract.image_to_string(
                Image.fromarray(bw_char), lang='eng', config=cfg))
        if r:
            print(f"[deletion_prefix] OCR → '{r}'")
            return r

    try:
        easy_res = reader.readtext(bw_char, detail=0,
                                   allowlist='ABCDEFGHIJKLMNOPQRSTUVWXYZ')
        for tok in easy_res:
            r = _letter(str(tok))
            if r:
                print(f"[deletion_prefix] EasyOCR → '{r}'")
                return r
    except Exception:
        pass

    return ''


def _deletion_letter(s) -> str:
    """Extract deletion code from OCR string.
    'S'→'S', 'SSS'→'S' (all-same), 'LS'→'S' (border artefact adds a prefix letter).
    When OCR reads the S-box border as an extra letter (e.g. 'LS', 'IS'),
    the real deletion code is the LAST character of the leading alpha run.
    """
    _VALID = {'E', 'S', 'M', 'Q', 'R'}
    s = (s or '').strip()
    m = re.match(r'^([A-Za-z]+)', s)
    if not m:
        return ''
    r = m.group(1).upper()
    if len(r) > 1 and len(set(r)) == 1:   # SS→S, RR→R
        return r[0]
    if len(r) == 1:
        return r
    # Multiple different chars (e.g. 'LS'): real code is the last char
    if r[-1] in _VALID:
        return r[-1]
    return r


def _detect_deletion_frames(gray):
    """Pure cv2 only — zero OCR. Returns bw_char if deletion frames confirmed, else None.
    Three filters eliminate all known false-positive classes without any OCR cost:
      1. solidity < 0.30        — only hollow rectangular outlines
      2. area ratio 12-88%      — digit-hole-in-serial-border pairs have ratio <5%, rejected
      3. outer < 85%% of ROI    — voter-box border spans ~90%% of serial ROI, rejected here
    """
    if gray is None or gray.size == 0:
        return None
    h, w = gray.shape[:2]
    full_area = h * w
    _, bw = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    cnts, _ = cv2.findContours(bw, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
    frames = []
    for cnt in cnts:
        cx, cy, cw, ch = cv2.boundingRect(cnt)
        ba = cw * ch
        if ba == 0:
            continue
        sol = cv2.contourArea(cnt) / ba
        pct = ba / full_area
        if 0.04 < pct < 0.90 and sol < 0.30 and cw > 12 and ch > 12:
            frames.append((ba, cx, cy, cw, ch))
    if len(frames) < 2:
        return None
    tol = 4
    for i, (ai, xi, yi, wi, hi) in enumerate(frames):
        for j, (aj, xj, yj, wj, hj) in enumerate(frames):
            if i == j or aj == 0 or ai >= aj:
                continue
            if wj > 0.85 * w:  # voter-box border spans ~91% of ROI width; deletion stamps are narrower
                continue
            if not (xj-tol <= xi and yj-tol <= yi and
                    xj+wj+tol >= xi+wi and yj+hj+tol >= yi+hi):
                continue
            frames.sort()
            _, cx2, cy2, cw2, ch2 = frames[0]
            mg = max(3, int(min(cw2, ch2) * 0.12))
            x1 = min(cx2+mg, w-1);  y1 = min(cy2+mg, h-1)
            x2 = max(cx2+cw2-mg, x1+1);  y2 = max(cy2+ch2-mg, y1+1)
            inner = gray[y1:y2, x1:x2]
            if inner.size == 0:
                return None
            inner_up = cv2.resize(inner, None, fx=4, fy=4, interpolation=cv2.INTER_CUBIC)
            padded = cv2.copyMakeBorder(inner_up, 20, 20, 20, 20, cv2.BORDER_CONSTANT, value=255)
            _, bw_char = cv2.threshold(padded, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            return bw_char
    return None


class ElectoralRollProcessor(ElectoralRollProcessorBase):
    def __init__(self, pdf_path, dpi=300, ocr_config=None, part_number=None,
                 assembly_constituency=None, polling_station_info=None, constituency=None,
                 output_excel_path=None):
        super().__init__(pdf_path, dpi=dpi)
        self.ocr_config = ocr_config or {}
        self.sanitize_voterid = self.ocr_config.get("sanitize_voter_id", True)  # default TRUE for robust EPIC repair
        self.part_number = part_number
        self.assembly_constituency = assembly_constituency
        self.polling_station_info = polling_station_info
        self.constituency = constituency
        self.output_path = output_excel_path
        self.log_to_console = os.getenv("LOG_TO_CONSOLE", "False").lower() == "true"
        self.log_every_box = os.getenv("LOG_EVERY_BOX", "False").lower() == "true"
        self.voter_data = []
        
        # --- Voter-ID ROI fallback tunables (env overrides) ---
        self.vid_gutter_pct  = float(os.getenv("VID_GUTTER_PCT",  "0.36"))  # rightmost % of box width
        self.vid_gutter_min  = int(os.getenv("VID_GUTTER_MIN",    "170"))   # min px of gutter (at target DPI)
        self.vid_top_pad     = int(os.getenv("VID_TOP_PAD",       "10"))    # pixels above box top
        self.vid_bottom_pad  = int(os.getenv("VID_BOTTOM_PAD",    "78"))    # pixels below box top
        self.vid_trim        = int(os.getenv("VID_TRIM",          "4"))     # trim to avoid the border
        self.vid_second_fallback = os.getenv("VID_SECOND_FALLBACK", "true").lower() == "true"
        self.global_serial = None  # persists across all pages in this file
        self.last_assigned_serial = None   # <-- authoritative tracker across pages
        
        print(f"Console log: {self.log_to_console}")
        print(f"Voter ID Sanitization Enabled: {self.sanitize_voterid}")
        print("OCR Config:", self.ocr_config)
        
        # Pre-load OCR configuration
        self.resize_factor = self.ocr_config.get("resize_factor", 2)
        self.psm = self.ocr_config.get("psm", 6)
        self.oem = self.ocr_config.get("oem", 1)
        self.min_w = self.ocr_config.get("min_box_width", 100)
        self.min_h = self.ocr_config.get("min_box_height", 100)
        self.voterid_dpi = self.ocr_config.get("voterid_dpi", self.dpi)

         # NEW: Add page caching configuration
        self.enable_page_cache = ocr_config.get("enable_page_cache", False)
        self.page_cache = {} if self.enable_page_cache else None
        
        # NEW: Batch loading configuration  
        self.page_batch_size = int(os.getenv("PAGE_BATCH", "3"))  # Load 3 pages at once
        self.preload_pages = ocr_config.get("preload_pages", False)
        
        # NEW: Memory management
        self.force_gc_every = ocr_config.get("force_gc_every", 5)  # Force GC every 5 pages

        
        # Pre-configure tesseract
        tesseract_path = shutil.which("tesseract")
        if tesseract_path:
            pytesseract.pytesseract.tesseract_cmd = tesseract_path


    def _dbg_dump(self, stage: str, roi_bgr=None, text: str = "", extra: dict = None,
                  page_num: int = 0, serial_no: int = 0):
        """Debug dump helper for voter-id OCR. Never raises.

        File naming: p###_s####_<stage>.<ext>
        Same base name for all artifacts of that record; only extension differs.
        """
        debug_voterid = os.getenv("DEBUG_VOTERID", "0").strip().lower() in ("1", "true", "yes")
        if not debug_voterid:
            return
        debug_only_first_box = os.getenv("DEBUG_VOTERID_ONLY_FIRST_BOX", "0").strip().lower() in ("1", "true", "yes")
        # If caller passes serial_no=0 but stage includes first-box etc, we won't filter here
        if debug_only_first_box and int(serial_no or 0) not in (1,):
            # NOTE: for serial_no-based naming, "first box" means serial 1 (or pass serial explicitly)
            return
        debug_dir = os.getenv("DEBUG_VOTERID_DIR", "./debug_voterid")
        os.makedirs(debug_dir, exist_ok=True)
        try:
            try:
                p = int(page_num)
            except Exception:
                p = 0
            try:
                s = int(serial_no)
                s_part = f"s{s:04d}"
            except Exception:
                s_part = "sNA"
            base = f"p{p:03d}_{s_part}_{stage}"
            if roi_bgr is not None and getattr(roi_bgr, "size", 0) > 0:
                import cv2
                cv2.imwrite(os.path.join(debug_dir, base + ".roi.png"), roi_bgr)
            if text:
                with open(os.path.join(debug_dir, base + ".tess.txt"), "w", encoding="utf-8") as f:
                    f.write(text)
            if extra:
                import json
                with open(os.path.join(debug_dir, base + ".meta.json"), "w", encoding="utf-8") as f:
                    json.dump(extra, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    def _voterid_roi(self, page_img, x, y, w, h, scale=1.0):
        """Robust top-right voter-ID ROI anchored to the box, scale-aware. Returns binarized ROI."""
        import cv2
        vx, vy = int(x * scale), int(y * scale)
        vw, vh = int(w * scale), int(h * scale)

        gutter = max(int(vw * self.vid_gutter_pct), int(self.vid_gutter_min * scale))
        x1 = max(0, vx + vw - gutter)
        x2 = min(page_img.shape[1], vx + vw)
        y1 = max(0, vy - int(self.vid_top_pad * scale))
        y2 = min(page_img.shape[0], vy + int(self.vid_bottom_pad * scale))

        roi = page_img[y1:y2, x1:x2]
        if roi.size == 0:
            return roi

        t = max(1, int(self.vid_trim * scale))
        if roi.shape[0] > 2 * t and roi.shape[1] > 2 * t:
            roi = roi[t:-t, t:-t]

        if roi.ndim == 3:
            roi = cv2.cvtColor(roi, cv2.COLOR_BGR2GRAY)

        h0, w0 = roi.shape
        if h0 < 40 or w0 < 160:
            roi = cv2.resize(roi, None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)

        roi = cv2.medianBlur(roi, 3)
        _, roi = cv2.threshold(roi, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        return roi

    def process(self, output_path):
        self.output_path = output_path
        print(" Starting process with output_path:", output_path)
        self.optimized_extraction_using_ocr()
        self.append_to_excel_pagewise()
        return True
    # issue in unix env fix
    def append_to_excel_pagewise(self):
        """Write complete voter_details and preserve overview - Unix compatible version"""
        if not self.output_path or not self.voter_data:
            print("No data to write or output path not set")
            return

        import pandas as pd
        import os
        from openpyxl import load_workbook
        
        voter_df = pd.DataFrame(self.voter_data)
        print(f"Final write: {len(voter_df)} records to 'voter_details'")
        print(f"Writing to Excel Before export_to_excel...")
        print(f"output_excel_path... {self.output_path}")

        # Enforce column order so 'Vote Deleted' always appears right after 'Gender'
        preferred_order = [
            'constituency', 'AC Name', 'Part Number', 'Polling Station',
            'Serial Number', 'Voter ID', 'Name', 'Relationship', 'Relative Name',
            'House Number', 'Age', 'Gender', 'Vote Deleted', 'File Name', 'Source DPI'
        ]
        existing_cols = list(voter_df.columns)
        ordered = [c for c in preferred_order if c in existing_cols]
        remaining = [c for c in existing_cols if c not in preferred_order]
        voter_df = voter_df[ordered + remaining]

        # Load existing overview if present
        overview_df = None
        if os.path.exists(self.output_path):
            try:
                xl = pd.ExcelFile(self.output_path, engine='openpyxl')
                if 'overview' in xl.sheet_names:
                    overview_df = xl.parse('overview')
                xl.close()  # Explicitly close the file
            except Exception as e:
                print(f"Error reading 'overview': {e}")

        # Write both sheets with better error handling
        try:
            # If file exists, remove it first to avoid lock issues on Unix
            if os.path.exists(self.output_path):
                print(f"Removing existing file before writing: {self.output_path}")
                os.remove(self.output_path)
            
            # Create parent directory if it doesn't exist
            output_dir = os.path.dirname(self.output_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir, exist_ok=True)
            
            # Write the Excel file
            with pd.ExcelWriter(self.output_path, engine='openpyxl', mode='w') as writer:
                if overview_df is not None:
                    print(f"Writing overview sheet with {len(overview_df)} rows")
                    overview_df.to_excel(writer, sheet_name='overview', index=False)
                print(f"Writing voter_details sheet with {len(voter_df)} rows")
                voter_df.to_excel(writer, sheet_name='voter_details', index=False)
            
            print(f"Successfully wrote Excel file: {self.output_path}")
            
            # Verify file was created
            if os.path.exists(self.output_path):
                file_size = os.path.getsize(self.output_path)
                print(f"File created successfully. Size: {file_size} bytes")
            else:
                print(f"WARNING: File was not created: {self.output_path}")
                
        except PermissionError as e:
            print(f"Permission error writing Excel file: {e}")
            print(f"Check folder permissions: ls -la {os.path.dirname(self.output_path)}")
            raise
        except Exception as e:
            print(f"Error writing Excel file: {e}")
            import traceback
            traceback.print_exc()
            raise
        
        self.voter_data.clear()
    
    def optimized_extraction_using_ocr(self, start_page=2):
        """Updated extraction method with batch loading"""
        
        # Pre-compile tesseract configs
        tess_config_main = f'--oem {self.oem} --psm {self.psm}'
        #tess_config_voterid = '--oem 1 --psm 7'  # tuned for single-line EPIC
        #FIX 4 Mar 2026
        tess_config_voterid = (
            f"--oem {int(os.getenv('VOTERID_OEM', '1'))} "
            f"--psm {int(os.getenv('VOTERID_PSM', '7'))} "
            f"-c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 "
            f"-c load_system_dawg=0 "
            f"-c load_freq_dawg=0"
        )
        
        # whitelist = self.ocr_config.get("tessedit_char_whitelist_voterid", "")
        # if whitelist:
        #     tess_config_voterid += f' -c tessedit_char_whitelist={whitelist}'

        # Preload first batch if enabled
        if self.preload_pages and start_page < len(self.doc_images) - 1:
            end_page = min(start_page + self.page_batch_size - 1, len(self.doc_images) - 2)
            self._load_pages_batch(start_page, end_page)

        for page_num in range(start_page, len(self.doc_images) - 1):
            if self.log_to_console:
                print(f"Processing Page {page_num + 1}...", flush=True)

            # Use optimized page loading - calls your existing method name
            page_main, page_vid = self._load_single_page_dual(page_num)
            if page_main is None:
                continue
                
            page_cv = cv2.cvtColor(np.array(page_main), cv2.COLOR_RGB2BGR)
            page_cv_vid = cv2.cvtColor(np.array(page_vid if page_vid is not None else page_main), cv2.COLOR_RGB2BGR)
            
            # Find voter boxes efficiently
            voter_boxes = self._find_voter_boxes_optimized(page_cv)
            print(f"Detected {len(voter_boxes)} boxes on Page {page_num + 1}")

            if not voter_boxes:
                continue

            # Batch process all ROIs for this page
            self._batch_process_page(page_cv, page_cv_vid, voter_boxes, page_num, 
                                   tess_config_main, tess_config_voterid)

            # Memory management
            if (page_num - start_page + 1) % self.force_gc_every == 0:
                self._cleanup_page_cache()
                gc.collect()

            if self.log_to_console:
                print(f"Completed Page {page_num + 1}, total voters: {len(self.voter_data)}", flush=True)

        # Final cleanup
        if self.page_cache:
            self.page_cache.clear()
        gc.collect()
        
        print("Optimized extraction completed")

    # END

    def _load_single_page_optimized(self, page_num):
        """Load a single page with proper cleanup"""
        tmp_dir = None
        try:
            tmp_dir = os.path.join(tempfile.gettempdir(), f"roll_tmp_{uuid.uuid4().hex[:8]}")
            os.makedirs(tmp_dir, exist_ok=True)
            
            page_imgs = convert_from_path(
                self.pdf_path,
                dpi=self.dpi,
                first_page=page_num + 1,
                last_page=page_num + 1,
                output_folder=tmp_dir
            )
            
            if not page_imgs:
                return None
                
            return page_imgs[0].copy()
            
        except Exception as e:
            print(f"Error loading page {page_num + 1}: {e}")
            return None
        finally:
            if tmp_dir and os.path.exists(tmp_dir):
                try:
                    for f in os.listdir(tmp_dir):
                        os.remove(os.path.join(tmp_dir, f))
                    os.rmdir(tmp_dir)
                except Exception:
                    pass
    # New logic for performance improvement
    def _load_pages_batch(self, start_page, end_page):
        """Load multiple pages in one pdf2image call - much more efficient"""
        tmp_dir_main = tmp_dir_vid = None
        try:
            # Main pages batch
            tmp_dir_main = os.path.join(tempfile.gettempdir(), f"roll_batch_main_{uuid.uuid4().hex[:8]}")
            os.makedirs(tmp_dir_main, exist_ok=True)
            
            imgs_main = convert_from_path(
                self.pdf_path, 
                dpi=int(self.dpi),
                first_page=start_page + 1, 
                last_page=end_page + 1,
                output_folder=tmp_dir_main,
                thread_count=1  # Single thread for pdf2image, we parallelize elsewhere
            )
            
            # Voter ID pages batch (if different DPI)
            imgs_vid = None
            if int(self.voterid_dpi) != int(self.dpi):
                tmp_dir_vid = os.path.join(tempfile.gettempdir(), f"roll_batch_vid_{uuid.uuid4().hex[:8]}")
                os.makedirs(tmp_dir_vid, exist_ok=True)
                
                imgs_vid = convert_from_path(
                    self.pdf_path, 
                    dpi=int(self.voterid_dpi),
                    first_page=start_page + 1, 
                    last_page=end_page + 1,
                    output_folder=tmp_dir_vid,
                    thread_count=1
                )
            
            # Store in cache
            if self.enable_page_cache:
                for i, img_main in enumerate(imgs_main):
                    page_idx = start_page + i
                    img_vid = imgs_vid[i] if imgs_vid else None
                    self.page_cache[page_idx] = (img_main.copy(), img_vid.copy() if img_vid else None)
            
            return True
            
        except Exception as e:
            print(f"Error batch loading pages {start_page}-{end_page}: {e}")
            return False
        finally:
            # Cleanup temp directories
            for tmp_dir in [tmp_dir_main, tmp_dir_vid]:
                if tmp_dir and os.path.exists(tmp_dir):
                    try:
                        for f in os.listdir(tmp_dir):
                            os.remove(os.path.join(tmp_dir, f))
                        os.rmdir(tmp_dir)
                    except Exception:
                        pass

    # New logic for dual method
    def _load_single_page_dual(self, page_num):
        """Enhanced method: Check cache first, then fallback to original loading logic"""
        
        # NEW: Check cache first
        if self.enable_page_cache and page_num in self.page_cache:
            return self.page_cache[page_num]
        
        # NEW: If not in cache, try to load batch containing this page
        if self.enable_page_cache:
            batch_start = (page_num // self.page_batch_size) * self.page_batch_size
            batch_end = min(batch_start + self.page_batch_size - 1, len(self.doc_images) - 2)
            
            if self._load_pages_batch(batch_start, batch_end):
                return self.page_cache.get(page_num, (None, None))
        
        # EXISTING: Original single page loading logic (unchanged)
        tmp_dir_main = tmp_dir_vid = None
        try:
            import uuid, os, tempfile
            from pdf2image import convert_from_path

            # Main page at self.dpi (e.g., 307)
            tmp_dir_main = os.path.join(tempfile.gettempdir(), f"roll_main_{uuid.uuid4().hex[:8]}")
            os.makedirs(tmp_dir_main, exist_ok=True)
            imgs_main = convert_from_path(
                self.pdf_path, dpi=int(self.dpi),
                first_page=page_num + 1, last_page=page_num + 1,
                output_folder=tmp_dir_main
            )
            page_main = imgs_main[0].copy() if imgs_main else None

            # Voter-ID page at self.voterid_dpi (e.g., 275)
            if int(self.voterid_dpi) == int(self.dpi):
                return page_main, None

            tmp_dir_vid = os.path.join(tempfile.gettempdir(), f"roll_vid_{uuid.uuid4().hex[:8]}")
            os.makedirs(tmp_dir_vid, exist_ok=True)
            imgs_vid = convert_from_path(
                self.pdf_path, dpi=int(self.voterid_dpi),
                first_page=page_num + 1, last_page=page_num + 1,
                output_folder=tmp_dir_vid
            )
            page_vid = imgs_vid[0].copy() if imgs_vid else None
            return page_main, page_vid
        except Exception as e:
            print(f"Error dual-loading page {page_num + 1}: {e}")
            return None, None
        finally:
            import shutil, os
            for d in (tmp_dir_main, tmp_dir_vid):
                if d and os.path.exists(d):
                    try:
                        for f in os.listdir(d):
                            os.remove(os.path.join(d, f))
                        os.rmdir(d)
                    except Exception:
                        pass
    #  New method for cache cleanup
    def _cleanup_page_cache(self, keep_last_n=2):
        """Clean up old pages from cache to manage memory"""
        if not self.page_cache or len(self.page_cache) <= keep_last_n:
            return
            
        # Keep only the last N pages
        sorted_pages = sorted(self.page_cache.keys())
        pages_to_remove = sorted_pages[:-keep_last_n]
        
        for page_num in pages_to_remove:
            del self.page_cache[page_num]
        
        # Force garbage collection
        gc.collect()
    # END New logic for
     # Issue with below code is... D is reading as I, 2 or 9                    
    def _find_voter_boxes_optimized(self, page_cv):
        """Optimized voter box detection with cached parameters"""
        gray = cv2.cvtColor(page_cv, cv2.COLOR_BGR2GRAY)
        
        # Use faster binary threshold instead of adaptive when possible
        use_adaptive = self.ocr_config.get("adaptive_threshold", True)
        
        if use_adaptive:
            block_size = self.ocr_config.get("threshold_block_size", 15)
            thresh_c = self.ocr_config.get("threshold_c", 8)
            thresh = cv2.adaptiveThreshold(
                gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C,
                cv2.THRESH_BINARY_INV, block_size, thresh_c
            )
        else:
            _, thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)

        contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        
        voter_boxes = []
        for cnt in contours:
            x, y, w, h = cv2.boundingRect(cnt)
            if w > self.min_w and h > self.min_h:
                voter_boxes.append((x, y, w, h))

        return sorted(voter_boxes, key=lambda b: (b[1], b[0]))
    ## Global serial implementation.

    def _batch_process_page(self, page_cv, page_cv_vid, voter_boxes, page_num, 
                        tess_config_main, tess_config_voterid):
        """Process all boxes on a page (dual-DPI) and normalize serials monotonically."""
        import re as _re
        main_rois, voterid_rois, serial_rois = [], [], []

        s = float(self.voterid_dpi) / float(self.dpi) if int(self.voterid_dpi) != int(self.dpi) else 1.0

        for i, (x, y, w, h) in enumerate(voter_boxes):
            roi = page_cv[y:y+h, x:x+w]
            roi_resized = cv2.resize(roi, None, fx=self.resize_factor, fy=self.resize_factor, interpolation=cv2.INTER_LINEAR)
            roi_gray = cv2.cvtColor(roi_resized, cv2.COLOR_BGR2GRAY)
            _, roi_thresh = cv2.threshold(roi_gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            main_rois.append((roi_thresh, 'main', i))

            vx, vy, vw, vh = int(x * s), int(y * s), int(w * s), int(h * s)
            roi_x1 = max(0, vx + vw - int(220 * s))
            roi_x2 = min(page_cv_vid.shape[1], vx + vw)
            roi_y1 = max(0, int(vy - 12 * s))
            roi_y2 = min(page_cv_vid.shape[0], int(vy + 68 * s))
            vid_roi = page_cv_vid[roi_y1:roi_y2, roi_x1:roi_x2]
            if vid_roi.size == 0:
                rx1 = max(0, x + w - 220); rx2 = x + w
                ry1 = max(0, y - 12);      ry2 = min(page_cv.shape[0], y + 68)
                vid_roi = page_cv[ry1:ry2, rx1:rx2]
                self._dbg_dump('roi_raw', roi_bgr=roi, extra={'rx1':rx1,'rx2':rx2,'ry1':ry1,'ry2':ry2,'x':x,'y':y,'w':w,'h':h})
            vid_gray = cv2.cvtColor(vid_roi, cv2.COLOR_BGR2GRAY)
            voterid_rois.append((vid_gray, 'voterid', i))

            # Serial ROI: start from x-10 (clamped) to catch "S" at the left border
            # Narrow right side to x+100 — only need the small serial box area
            serial_x1 = max(0, x - 10); serial_x2 = x + 100
            serial_y1 = max(0, y - 5);  serial_y2 = y + 80
            serial_roi = page_cv[serial_y1:serial_y2, serial_x1:serial_x2]
            serial_rois.append(cv2.cvtColor(serial_roi, cv2.COLOR_BGR2GRAY))

        main_results = _batch_process_rois(main_rois, tess_config_main)

        # Submit voterid OCR to pool, then IMMEDIATELY run deletion detection on the
        # main thread concurrently. For 99%+ of voters deletion detection is pure cv2
        # (~1 ms/box) and finishes well within the pool's voterid OCR time — zero
        # extra wall-clock cost on the critical path.
        _vid_futures = []
        for roi_img, _, idx in voterid_rois:
            if roi_img is None:
                _vid_futures.append((None, idx))
                continue
            if roi_img.ndim == 3:
                roi_img = cv2.cvtColor(roi_img, cv2.COLOR_BGR2GRAY)
            _vid_futures.append(
                (_TESS_POOL.submit(_IMAGE_TO_STRING_ORIG, Image.fromarray(roi_img), 'eng', tess_config_voterid), idx)
            )

        # Main thread: pure cv2 frame detection only — zero OCR, zero blocking.
        # _detect_deletion_frames returns the prepared bw_char image when it finds
        # confirmed nested deletion frames; None for all normal voters (~1 ms each).
        serial_prefix_raws = [''] * len(serial_rois)
        _pending = []
        for _i, _sr in enumerate(serial_rois):
            _bw = _detect_deletion_frames(_sr)
            if _bw is not None:
                _pending.append((_i, _bw, _sr))

        # Collect voterid results (pool is done or nearly done by now)
        voterid_results = {}
        for f, idx in _vid_futures:
            try:
                voterid_results[idx] = (f.result() if f is not None else "") or ""
            except Exception:
                voterid_results[idx] = ""

        # Pool idle -- run deletion OCR with no CPU contention.
        # Two strategies cover all deletion types:
        #   1. Full serial ROI 3x + PSM7  (debug proves: 3x_OTSU=>S for serial 48)
        #   2. Inner frame crop PSM10/7   (standard path)
        #   3. EasyOCR on inner crop      (serial 494 type where Tesseract fails)
        _VALID_DEL = {'E', 'S', 'M', 'Q', 'R'}
        _WL7  = ('--oem 1 --psm 7  -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ '
                 '-c load_system_dawg=0 -c load_freq_dawg=0')
        _WL10 = _WL7.replace('psm 7 ', 'psm 10')
        _NOWL = '--oem 1 --psm 10 -c load_system_dawg=0 -c load_freq_dawg=0'
        for _ei, _eimg, _gray in _pending:
            found = ''
            _sr3 = cv2.resize(_gray, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
            _, _bw_full = cv2.threshold(_sr3, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            _, _eimg_inv = cv2.threshold(_eimg, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
            for _img, _cfg in ((_bw_full, _WL7),
                                (_eimg,    _WL10),
                                (_eimg,    _WL7),
                                (_eimg_inv, _WL10),
                                (_eimg_inv, _WL7)):
                try:
                    r = _deletion_letter(pytesseract.image_to_string(
                            Image.fromarray(_img), lang='eng', config=_cfg))
                    if not r or r not in _VALID_DEL:
                        continue
                    if r == 'R':
                        raw = pytesseract.image_to_string(
                                Image.fromarray(_img), lang='eng', config=_NOWL).strip()
                        if '#' in raw or (raw and not raw[0].isalpha()):
                            continue
                    found = r
                    break
                except Exception:
                    continue
            if not found:
                try:
                    easy_res = reader.readtext(_eimg, detail=0,
                                               allowlist='ABCDEFGHIJKLMNOPQRSTUVWXYZ')
                    for tok in easy_res:
                        r = _deletion_letter(str(tok))
                        if r and r in _VALID_DEL:
                            found = r
                            break
                except Exception:
                    pass
            if found:
                print(f'[delete] serial idx {_ei} -> {found!r}')
                serial_prefix_raws[_ei] = found

        def _to_int(val):
            if val is None:
                return None
            m = _re.search(r'\d+', str(val))
            return int(m.group(0)) if m else None

        if self.last_assigned_serial is None:
            self.last_assigned_serial = 0

        # Serial extraction on main thread (pool is idle here)
        serial_numbers_raw = [extract_serial_number_from_roi(sr, self.ocr_config) for sr in serial_rois]

        # Fallback — two passes, each with its own tight gate.
        # Normal voters get ZERO Tesseract calls from either pass.
        #
        # Pass 1 — original gate (digit unreadable = stamp covers serial, like serial 48)
        #   Gate:   no digit found in serial OCR  →  enters
        #   Action: 3x_OTSU PSM7  (proven by debug: '3x_OTSU => S' for serial 48)
        #   Cost:   1 call only for stamp-covered boxes (~1–2 boxes per file)
        #
        # Pass 2 — frame gate (serial readable but deletion box OCR failed, like 316/317)
        #   Gate:   _detect_deletion_frames confirms nested frames (pure cv2, ~0.05ms)
        #           AND box not yet detected (serial_prefix_raws still empty)
        #   Action: 3x_OTSU PSM7 → on fail: 1x_OTSU PSM7 → on fail: 1x_OTSU PSM10
        #           Stops at first hit.  316 hits on 1x_OTSU; 317 hits on 3x_OTSU.
        #   Cost:   1–2 calls only for confirmed-frame boxes (the ~13 deleted voters)
        _WL10f = _WL7.replace('psm 7', 'psm 10')

        # Pass 1: stamp-covered boxes (digit unreadable)
        for _fi, _fsr in enumerate(serial_rois):
            if serial_prefix_raws[_fi]:
                continue
            _si_str = str(serial_numbers_raw[_fi] if _fi < len(serial_numbers_raw) else '')
            if _re.search(r'\d+', _si_str):
                continue   # digit readable → not a stamp-covered box → skip
            _sr3f = cv2.resize(_fsr, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
            _, _bwf = cv2.threshold(_sr3f, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            try:
                r = _deletion_letter(pytesseract.image_to_string(
                        Image.fromarray(_bwf), lang='eng', config=_WL7))
                if r and r in _VALID_DEL:
                    if r == 'R':
                        _raw_nowl = pytesseract.image_to_string(
                                Image.fromarray(_bwf), lang='eng', config=_NOWL).strip()
                        if '#' in _raw_nowl or (_raw_nowl and not _raw_nowl[0].isalpha()):
                            continue
                    serial_prefix_raws[_fi] = r
                    print(f'[delete fallback p1] serial idx {_fi} -> {r!r}')
            except Exception:
                pass

        # Pass 2: boxes where primary OCR failed but a deletion frame exists (316/317 style)
        # WHY _detect_deletion_frames fails for 316/317:
        #   Their outer voter-box is 100px wide in a 110px ROI = 90.9% > 85% limit.
        #   The nesting check rejects pairs where the outer frame exceeds 85% of ROI width.
        #   So _detect_deletion_frames returns None → those boxes never enter _pending
        #   → primary loop skips them → they are missed entirely.
        # FIX: use a simpler check that only needs ONE hollow frame (the inner S-box
        #   at ~50% of ROI area) without requiring a confirmed nesting pair.
        #   Normal voters have no hollow frame (their text rows have sol > 0.90) → safe.
        def _has_deletion_frame_simple(gray):
            """True if any hollow frame (4–88% ROI area, solidity<0.30) exists."""
            if gray is None or gray.size == 0:
                return False
            h2, w2 = gray.shape[:2]
            fa2 = h2 * w2
            _, bw2 = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
            c2, _ = cv2.findContours(bw2, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
            for cnt2 in c2:
                bx, by, bw3, bh = cv2.boundingRect(cnt2)
                ba2 = bw3 * bh
                if ba2 == 0:
                    continue
                if (0.04 < ba2/fa2 < 0.88 and
                        cv2.contourArea(cnt2)/ba2 < 0.30 and bw3 > 12 and bh > 12):
                    return True
            return False

        for _fi, _fsr in enumerate(serial_rois):
            if serial_prefix_raws[_fi]:
                continue   # already detected — skip
            if not _has_deletion_frame_simple(_fsr):
                continue   # no hollow frame → normal voter → skip
            # Frames confirmed: try 3x then 1x (stops at first hit)
            _sr3f = cv2.resize(_fsr, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
            _, _bwf_3x = cv2.threshold(_sr3f, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            _, _bwf_1x = cv2.threshold(_fsr,  0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            try:
                for _bwf, _cfg in ((_bwf_3x, _WL7),     # 3x PSM7  — catches 317
                                   (_bwf_1x, _WL7),     # 1x PSM7  — catches 316
                                   (_bwf_1x, _WL10f)):  # 1x PSM10 — safety net
                    r = _deletion_letter(pytesseract.image_to_string(
                            Image.fromarray(_bwf), lang='eng', config=_cfg))
                    if r and r in _VALID_DEL:
                        if r == 'R':
                            _raw_nowl = pytesseract.image_to_string(
                                    Image.fromarray(_bwf), lang='eng', config=_NOWL).strip()
                            if '#' in _raw_nowl or (_raw_nowl and not _raw_nowl[0].isalpha()):
                                continue
                        serial_prefix_raws[_fi] = r
                        print(f'[delete fallback p2] serial idx {_fi} -> {r!r}')
                        break
            except Exception:
                pass

        normalized_serials = []
        serial_prefixes = []   # parallel list: letter prefix per box, or None

        # Valid deletion codes — only E/S/M/Q/R accepted;  X, C, EZ etc. are rejected
        _VALID_DELETION_CODES = {'E', 'S', 'M', 'Q', 'R'}  # Added 'R' as a valid deletion code based on observed OCR results

        # ── DELETION DEBUG BLOCK ─────────────────────────────────────────────────
        # Controlled entirely by two .env variables — zero cost when disabled:
        #
        #   DEBUG_DELETE=True          → enable this block
        #   DEBUG_VOTERID_DIR=/path    → folder where debug files are saved
        #   DEBUG_DELETE_SERIALS=48,494,867   → comma-separated serials to capture
        #                               (defaults to built-in set when not set)
        #
        # When enabled, for each matched serial it saves:
        #   serial_NNNN_roi_orig.png            original grayscale ROI
        #   serial_NNNN_preprocess_3x_OTSU.png  … and 4 more preprocessing images
        #   serial_NNNN_ocr_debug.txt           full log in the format you know
        # ─────────────────────────────────────────────────────────────────────────
        _debug_delete = os.getenv("DEBUG_DELETE", "False").strip().lower() == "true"
        if _debug_delete:
            _debug_folder = os.getenv("DEBUG_VOTERID_DIR", "./debug_delete").strip()
            os.makedirs(_debug_folder, exist_ok=True)
            _raw_serials_env = os.getenv("DEBUG_DELETE_SERIALS", "").strip()
            if _raw_serials_env:
                _DEBUG_SERIALS = {int(s) for s in _raw_serials_env.split(",") if s.strip().isdigit()}
            else:
                _DEBUG_SERIALS = {48, 492, 494,758,759, 866, 867}  # default set
        # ─────────────────────────────────────────────────────────────────────────

        for idx, s_raw in enumerate(serial_numbers_raw):
            tess_raw = serial_prefix_raws[idx] if idx < len(serial_prefix_raws) else ""
            raw_str  = str(s_raw).strip() if s_raw is not None else ""

            # Accept prefix only when it is a known deletion code
            prefix = None
            for candidate in (tess_raw, raw_str):
                candidate = str(candidate or '').strip()
                if not candidate:
                    continue
                m = re.match(r'^([A-Za-z]+)(?=\s*\d|$)', candidate)
                if m:
                    code = m.group(1).upper()
                    if code in _VALID_DELETION_CODES:
                        prefix = code
                    break
            serial_prefixes.append(prefix)

            si = _to_int(s_raw)
            expected = self.last_assigned_serial + 1
            assigned = si if (si is not None and abs(si - expected) <= 1) else expected
            normalized_serials.append(assigned)
            self.last_assigned_serial = assigned

            # Deletion debug — only runs when DEBUG_DELETE=True in .env
            if _debug_delete and assigned in _DEBUG_SERIALS:
                try:
                    sr_orig = serial_rois[idx] if idx < len(serial_rois) else None
                    if sr_orig is not None:
                        roi_min, roi_max = sr_orig.min(), sr_orig.max()
                        roi_mean = sr_orig.mean()
                        roi_h, roi_w = sr_orig.shape[:2]

                        _prefix_tess_cfg = ('--oem 1 --psm 7 '
                                            '-c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ '
                                            '-c load_system_dawg=0 -c load_freq_dawg=0')

                        sr_up = cv2.resize(sr_orig, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
                        _, sr_bw_otsu = cv2.threshold(sr_up, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                        sr_up2 = cv2.resize(sr_orig, None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
                        _, sr_bw2 = cv2.threshold(sr_up2, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                        _, sr_bw_1x = cv2.threshold(sr_orig, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                        sr_adap = cv2.adaptiveThreshold(sr_up, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY, 5, 2)
                        _, sr_bw_fixed = cv2.threshold(sr_up, 127, 255, cv2.THRESH_BINARY)

                        attempts = [
                            ("3x_OTSU",     sr_bw_otsu,
                             pytesseract.image_to_string(Image.fromarray(sr_bw_otsu),  lang='eng', config=_prefix_tess_cfg).strip()),
                            ("2x_OTSU",     sr_bw2,
                             pytesseract.image_to_string(Image.fromarray(sr_bw2),      lang='eng', config=_prefix_tess_cfg).strip()),
                            ("1x_OTSU",     sr_bw_1x,
                             pytesseract.image_to_string(Image.fromarray(sr_bw_1x),    lang='eng', config=_prefix_tess_cfg).strip()),
                            ("3x_Adaptive", sr_adap,
                             pytesseract.image_to_string(Image.fromarray(sr_adap),     lang='eng', config=_prefix_tess_cfg).strip()),
                            ("3x_Fixed127", sr_bw_fixed,
                             pytesseract.image_to_string(Image.fromarray(sr_bw_fixed), lang='eng', config=_prefix_tess_cfg).strip()),
                        ]

                        cv2.imwrite(os.path.join(_debug_folder, f"serial_{assigned:04d}_roi_orig.png"), sr_orig)
                        for method_name, img_data, _ in attempts:
                            cv2.imwrite(os.path.join(_debug_folder, f"serial_{assigned:04d}_preprocess_{method_name}.png"), img_data)

                        debug_log_file = os.path.join(_debug_folder, f"serial_{assigned:04d}_ocr_debug.txt")
                        with open(debug_log_file, 'w', encoding='utf-8') as f:
                            f.write(f"Serial Number: {assigned}\n")
                            f.write(f"Page: {page_num + 1}\n")
                            f.write(f"Box Index: {idx}\n")
                            f.write("=" * 60 + "\n")
                            f.write(f"ROI Dimensions: {roi_h}x{roi_w}\n")
                            f.write(f"ROI Pixel Stats - Min: {roi_min}, Max: {roi_max}, Mean: {roi_mean:.1f}\n")
                            f.write("=" * 60 + "\n")
                            f.write(f"EasyOCR raw result: '{raw_str}'\n")
                            f.write(f"Tesseract final result (multi-approach): '{tess_raw}'\n")
                            f.write("=" * 60 + "\n")
                            f.write("PREPROCESSING ATTEMPTS:\n")
                            for method_name, _, tess_out in attempts:
                                f.write(f"  {method_name:20s} => '{tess_out}'\n")
                            f.write("=" * 60 + "\n")
                            f.write(f"Final extracted prefix: {prefix}\n")
                            f.write(f"Vote Deleted value: {prefix if prefix else 'None'}\n")

                        print(f"[DEBUG_DELETE] Saved diagnostic files for serial {assigned}")
                except Exception as e:
                    print(f"[DEBUG_DELETE ERROR] serial {assigned}: {e}")


        for i, (x, y, w, h) in enumerate(voter_boxes):
            voter = self._process_single_voter(
                main_results.get(i, ""),
                voterid_results.get(i, ""),
                normalized_serials[i] if i < len(normalized_serials) else None,
                page_num, i, x, y, w, h, page_cv,
                serial_prefix=serial_prefixes[i] if i < len(serial_prefixes) else None
            )
            self.voter_data.append(voter)

    
    def _process_single_voter(self, main_ocr_text, voterid_ocr_text, serial_number,
                            page_num, box_idx, x, y, w, h, page_cv,
                            serial_prefix=None):
        """Process a single voter's data efficiently"""

        # Populate Vote Deleted from serial prefix letter (e.g. "S", "D", "R")
        # None means normal (not deleted) record - zero performance cost
        vote_deleted = serial_prefix if serial_prefix else None

        voter = {
            'constituency': self.constituency,
            'AC Name': self.assembly_constituency,
            'Part Number': self.part_number,
            'Polling Station': self.polling_station_info,
            'Serial Number': serial_number or (box_idx + 1),
            'Voter ID': None, 'Name': None, 'Relationship': None,
            'Relative Name': None, 'House Number': None,
            'Age': None, 'Gender': None, 'Vote Deleted': vote_deleted,
            'File Name': os.path.basename(self.pdf_path),
            'Source DPI': str(self.dpi)
        }

        # Clean OCR text once
        clean_text = re.sub(r'\b(?:Photo|Available|Phot|Pnoto|Availa)\b', '', 
                           main_ocr_text, flags=re.IGNORECASE).strip()
        print("clean_text",clean_text)
        # Extract Voter ID
        # ======= TARGETED DEBUG FOR SERIAL 72 and 344 =======
        # _TARGET_SERIALS = (44,200,249,398,428,445,545,685,717,747,841,923,956,1066,1144,1167,1182)
        # if serial_number in _TARGET_SERIALS:
        #     print(f"\n{'='*60}")
        #     print(f"[TARGET DEBUG] Serial={serial_number}  Page={page_num+1}  Box={box_idx+1}")
        #     print(f"[TARGET DEBUG] RAW voterid_ocr_text repr : {repr(voterid_ocr_text)}")
        #     print(f"[TARGET DEBUG] RAW voterid_ocr_text value: {voterid_ocr_text}")
        #     print(f"[TARGET DEBUG] RAW clean_text repr        : {repr(clean_text)}")
        #     print(f"[TARGET DEBUG] RAW clean_text value       : {clean_text}")
        #     print(f"{'='*60}\n")
        # ======= END TARGETED DEBUG =======

        # Extract Voter ID
        self._extract_voter_id(voter, voterid_ocr_text, clean_text, page_num, box_idx, x, y, w, h, page_cv)
                
        # Extract other fields using pre-compiled patterns
        # Extract voter crop image for OCR enhancement
        #voter_crop = page_cv[y:y+h, x:x+w]
        self._extract_name(voter, clean_text)
        self._extract_relationship(voter, clean_text)
        # self._extract_name(voter, clean_text, image=voter_crop)
        # self._extract_relationship(voter, clean_text, image=voter_crop)
        self._extract_house_number(voter, clean_text, x, y, w, h, page_cv)
        self._extract_age_and_gender(voter, clean_text, x, y, w, h, page_cv, page_num)

        return voter
    
    def _extract_voter_id(self, voter, voterid_text, main_text, page_num, box_idx, x, y, w, h, page_cv):
        """
        Robust EPIC extraction:
        - harvest tokens from voterid_text and main_text
        - ALWAYS sanitize first, then accept
        - focused re-OCR fallback on the right gutter if needed
        """
        # --- DEBUG (optional) ---
        # Enable with .env: DEBUG_VOTERID=1
        # Dumps voter-id ROI images + OCR text for troubleshooting (especially box 1 / top row).
        debug_voterid = os.getenv("DEBUG_VOTERID", "0").strip() in ("1", "true", "True", "YES", "yes")
        debug_only_first_box = os.getenv("DEBUG_VOTERID_ONLY_FIRST_BOX", "0").strip() in ("1", "true", "True", "YES", "yes")
        debug_dir = os.getenv("DEBUG_VOTERID_DIR", "").strip() or os.path.join(os.getcwd(), "debug_voterid")
        if debug_voterid:
            os.makedirs(debug_dir, exist_ok=True)
        
        
        def _tokens_from_text(t: str):
            if not t:
                return []
            upper_t = t.upper()
            toks = []

            # --- Pass 0 (NEW): Stitch split tokens ---
            # Handles OCR splitting "TMO 2573392" where space/newline sits between
            # the 3-letter prefix and the 7-digit suffix.
            # Pattern: exactly 3 uppercase letters, 1-2 whitespace/noise chars, exactly 7 digits
            for m in re.finditer(r'([A-Z]{3})[\s\|\-]{1,2}(\d{7})', upper_t):
                stitched = m.group(1) + m.group(2)   # e.g. "TMO" + "2573392" = "TMO2573392"
                print(f"[stitch] '{m.group(0).strip()}' → '{stitched}'")
                toks.append(stitched)

            # --- Pass 1: Original gutter sweep (unchanged from working version) ---
            raw_toks = re.findall(r'[A-Z0-9][A-Z0-9\s\|\-]{7,12}', upper_t)
            toks += [re.sub(r'[^A-Z0-9]', '', k) for k in raw_toks]

            # --- Pass 2: Strict exact EPIC match ---
            toks += [m.group(1) for m in VOTER_ID_PATTERN_STRICT.finditer(upper_t)]

            # --- Pass 3: Lenient 9-10 alnum match ---
            toks += [m.group(1) for m in VOTER_ID_PATTERN_LENIENT.finditer(upper_t)]

            # Deduplicate preserving order
            out, seen = [], set()
            for tok in toks:
                tok = tok.strip()
                if tok and tok not in seen:
                    seen.add(tok); out.append(tok)
            return out

        def _accept(cand):
            if re.fullmatch(r'[A-Z]{3}\d{7}', cand):
                voter['Voter ID'] = cand
                return True
            return False

        # 1) Try all candidates – sanitize FIRST, then accept
        candidates = _tokens_from_text(voterid_text) + _tokens_from_text(main_text)
        self._dbg_dump('candidates', text=str(candidates), extra={'voterid_text': (voterid_text or '')[:500], 'main_text': (main_text or '')[:500]})
        for tok in candidates:
            fixed = sanitize_voter_id(tok, enable=True, page_num=page_num, box_num=box_idx)
            if _accept(fixed):
                break
        else:
            # 2) Focused re-OCR on right-hand EPIC gutter
            try:
                rx1 = max(0, x + w - 220); rx2 = x + w
                ry1 = max(0, y - 12);      ry2 = min(page_cv.shape[0], y + 68)
                roi = page_cv[ry1:ry2, rx1:rx2]
                self._dbg_dump('roi_raw', roi_bgr=roi, extra={'rx1':rx1,'rx2':rx2,'ry1':ry1,'ry2':ry2,'x':x,'y':y,'w':w,'h':h})
                if roi.size > 0:
                    gray = cv2.cvtColor(roi, cv2.COLOR_BGR2GRAY)
                    h0, w0 = gray.shape
                    scale = 3.0 if h0 < 40 or w0 < 160 else 2.0
                    gray = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
                    # gray = cv2.medianBlur(gray, 3)
                    # _, bw = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                    bw = preprocess_voterid_roi(gray, scale=scale)
                    pil = Image.fromarray(bw)
                    cfg = f"--oem {int(os.getenv('VOTERID_OEM', '1'))} --psm {int(os.getenv('VOTERID_PSM', '7'))} -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789" + (" -c load_system_dawg=0 -c load_freq_dawg=0" if os.getenv("VOTERID_DISABLE_DAWGS","1").strip() in ("1","true","True","YES","yes") else "")
                    txt = pytesseract.image_to_string(pil, lang='eng', config=cfg) or ''
                    self._dbg_dump('tess_txt', text=txt)
                    for tok in _tokens_from_text(txt):
                        fixed = sanitize_voter_id(tok, enable=True, page_num=page_num, box_num=box_idx)
                        if _accept(fixed):
                            break
            except Exception:
                pass


            # 2b) Secondary fallback with adaptive gutter (percentage/min-px)
            if not voter.get('Voter ID') and self.vid_second_fallback:
                try:
                    roi2 = self._voterid_roi(page_cv, x, y, w, h, scale=1.0)
                    if roi2.size > 0:
                        pil2 = Image.fromarray(roi2)
                        txt2 = pytesseract.image_to_string(
                            pil2, lang='eng',
                            config="--oem 1 --psm 7 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 -c load_system_dawg=0 -c load_freq_dawg=0"
                        ) or ''
                        for tok in _tokens_from_text(txt2):
                            fixed = sanitize_voter_id(tok, enable=True, page_num=page_num, box_num=box_idx)
                            if _accept(fixed):
                                break
                        if not voter.get('Voter ID'):
                            txt3 = pytesseract.image_to_string(
                                pil2, lang='eng',
                                config="--oem 1 --psm 6 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 -c load_system_dawg=0 -c load_freq_dawg=0"
                            ) or ''
                            for tok in _tokens_from_text(txt3):
                                fixed = sanitize_voter_id(tok, enable=True, page_num=page_num, box_num=box_idx)
                                if _accept(fixed):
                                    break
                except Exception:
                    pass

        # 3) Final enforce: if we set a Voter ID, sanitize once more; else UNVERIFIED
        if voter.get('Voter ID'):
            voter['Voter ID'] = sanitize_voter_id(voter['Voter ID'], enable=True, page_num=page_num, box_num=box_idx)
        else:
            voter['Voter ID'] = f"UNVERIFIED_P{(page_num or 0)+1}_{(box_idx or 0)+1}"

        if not voter.get('Voter ID'):
            self._dbg_dump('fail', text=(voterid_text or '') + '\n---\n' + (main_text or ''), extra={'final_candidates': candidates})

    def _extract_name(self, voter, text):
            """Extract name efficiently with multi-line support (strip relationship tails)."""
            match = NAME_PATTERN.search(text)
            if not match:
                return

            raw_name = match.group(1).strip()

            # --- Trim relationship markers on the SAME line (handles OCR variants) ---
            REL_MARK = re.compile(
                r"""
                \b(
                    father'?s?|fathers|
                    husband'?s?|husbands|
                    mother'?s?|mothers|
                    others'?s?|others|
                    wife|guardian|relative|relation|
                    s\/o|d\/o|w\/o|c\/o|
                    son\s*of|daughter\s*of|wife\s*of
                )\b
                """,
                re.IGNORECASE | re.VERBOSE
            )
            raw_name = REL_MARK.split(raw_name)[0].strip(" :,-–—|")

            # --- If name spills to next line, append only when it's truly a continuation ---
            ocr_lines = text.splitlines()
            line_idx = -1
            base_span = match.group(0).strip()
            for idx, line in enumerate(ocr_lines):
                if base_span in line.strip():
                    line_idx = idx
                    break

            if line_idx != -1 and line_idx + 1 < len(ocr_lines):
                next_line = ocr_lines[line_idx + 1].strip()
                # Only append if next line doesn't look like relationship/age/gender/house info
                if not re.search(r'\b(?:Father|Husband|Mother|Wife|Age|Gender|House|No)\b', next_line, re.IGNORECASE):
                    # trim stray trailing punctuation before append
                    raw_name = raw_name.rstrip(" :,-–—|")
                    raw_name = f"{raw_name} {next_line}"
                    # Safety: if appended line still contains a relationship marker later, cut again
                    raw_name = REL_MARK.split(raw_name)[0].strip(" :,-–—|")

            # --- Cleanup and final normalization ---
            cleaned_name = clean_name_text(raw_name)
            # Remove a trailing "Name" label if any (rare OCR artifact)
            cleaned_name = re.sub(r'\bname\b$', '', cleaned_name, flags=re.IGNORECASE).strip()
            # Allow letters, spaces, dots, apostrophes, and hyphens; drop other junk/digits
            cleaned_name = re.sub(r"[^\w\s\.\'-]+", "", cleaned_name, flags=re.UNICODE)
            cleaned_name = re.sub(r"\d+", "", cleaned_name)
            cleaned_name = cleaned_name.replace("_", "").strip()
            # Collapse multiple spaces
            cleaned_name = re.sub(r"\s{2,}", " ", cleaned_name)

            voter['Name'] = cleaned_name


    def _extract_relationship(self, voter, text):
        """
        Robust extractor for Relationship + Relative Name.
        Fixes 'Others' capturing House/Age/Gender and also handles multi-line names.
        """
        block = text.replace('\r', '')  # preserve newlines; do NOT collapse whitespace

        # 1) Father/Husband/Mother (works as before, but stops at next field anywhere below)
        m = REL_FHM_RE.search(block)
        if m:
            voter['Relationship'] = normalize_relationship(m.group(1))
            tail = block[m.end():]                         # everything after the label
            tail = re.sub(r'^[\s:=\-]+', '', tail)        # trim separators right after label
            relative = _cut_at_next_field(tail)
            voter['Relative Name'] = _final_clean(relative)
            return

        # 2) OTHERS (this is where pollution used to happen)
        mo = OTHERS_RE.search(block)
        if mo:
            voter['Relationship'] = normalize_relationship('Others')
            tail = block[mo.end():]                       # text right after "Others" (with/without 'name')
            tail = re.sub(r'^[\s:=\-]+', '', tail)
            relative = _cut_at_next_field(tail)           # stop before House Number / Age / Gender / etc.
            voter['Relative Name'] = _final_clean(relative)
            return

        # 3) Fallback to legacy pattern if nothing matched (kept minimal)
        legacy = RELATION_PATTERN.search(block)
        if legacy:
            voter['Relationship'] = normalize_relationship(legacy.group(1))
            voter['Relative Name'] = _final_clean(legacy.group(2) or "")
    
    def _extract_house_number(self, voter, text, x, y, w, h, page_cv):
        """Extract house number with EasyOCR fallback"""
        # Try main OCR first
        match = HOUSE_PATTERN.search(text)
        if match:
            house = match.group(3).strip()
            house = re.split(r'\b(?:Age|Gender)\b', house)[0].strip()
            house = re.sub(r'[^\w\s\-#/,]', '', house)
            voter['House Number'] = house
            return
        
        # EasyOCR fallback (simplified)
        if not voter['House Number']:
            try:
                house_y1 = y + int(h * 0.40)
                house_y2 = y + int(h * 0.75)
                house_x1 = x + int(w * 0.03)
                house_x2 = x + int(w * 0.99)
                
                house_roi = page_cv[house_y1:house_y2, house_x1:house_x2]
                if house_roi.size > 0:
                    results = reader.readtext(house_roi, detail=1)
                    for (bbox, text, prob) in results:
                        if prob > 0.5:  # Confidence threshold
                            match = re.search(r'(M[I1]G[\s\-]?[A-Z]?[ -]?\d{1,4})', text.upper())
                            if match:
                                raw_house = match.group(1).replace('M1G', 'MIG').replace('MlG', 'MIG')
                                voter['House Number'] = re.sub(r'[^\w\-]', '', raw_house)
                                break
            except Exception:
                pass

    def _extract_age_and_gender(self, voter, text, x, y, w, h, page_cv, page_num):
        """Extract age and gender with fallbacks"""
        # Age extraction
        age_match = AGE_PATTERN.search(text)
        if age_match:
            age_val = age_match.group(1)
            if len(age_val) >= 2:
                voter['Age'] = age_val

        # Gender extraction
        gender_match = GENDER_PATTERN.search(text)
        if gender_match:
            g = gender_match.group(1).lower()
            voter['Gender'] = 'Female' if g == 'female' else 'Male' if g == 'male' else None
        else:
            # Direct keyword search
            if re.search(r'\bFemale\b', text, re.IGNORECASE):
                voter['Gender'] = 'Female'
            elif re.search(r'\bMale\b', text, re.IGNORECASE):
                voter['Gender'] = 'Male'

        # Fallback for missing age/gender using targeted ROI
        if not voter['Age'] or not voter['Gender']:
            self._fallback_age_gender_extraction(voter, x, y, w, h, page_cv)

    def _fallback_age_gender_extraction(self, voter, x, y, w, h, page_cv):
        """Fallback extraction for age and gender using EasyOCR"""
        try:
            # Target age/gender region
            ag_y1 = y + int(h * 0.40)
            ag_y2 = y + int(h * 0.75)
            ag_x1 = x + int(w * 0.02)
            ag_x2 = x + int(w * 0.99)
            
            ag_roi = page_cv[ag_y1:ag_y2, ag_x1:ag_x2]
            if ag_roi.size > 50:  # Minimum size check
                results = reader.readtext(ag_roi, detail=0)  # Text only, faster
                
                for text in results:
                    text_clean = str(text).translate(_NOISE_TRANS).lower()
                    
                    # Age extraction
                    if not voter['Age']:
                        age_match = AGE_EXTRACT_RE.search(text_clean)
                        if age_match and len(age_match.group(1)) >= 2:
                            voter['Age'] = age_match.group(1)
                    
                    # Gender extraction
                    if not voter['Gender']:
                        if 'female' in text_clean:
                            voter['Gender'] = 'Female'
                        elif 'male' in text_clean:
                            voter['Gender'] = 'Male'
                            
        except Exception:
            pass

def extract_electoral_roll(pdf_path, output_path='electoral_roll_data.xlsx', dpi=300, ocr_config=None):
    processor = ElectoralRollProcessor(pdf_path, dpi=dpi, ocr_config=ocr_config)
    return processor.process(output_path)
