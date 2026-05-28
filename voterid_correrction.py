import re

# Maps for typical OCR confusions
# 1) In the FIRST 3 characters (must be letters), convert any digits -> most likely letters.
_PREFIX_DIGIT_TO_LETTER = {
    '0': 'D',  # many fonts/scan styles misread D↔0; matches your "DW0..." -> "DWD..."
    '1': 'I',
    '2': 'Z',
    '3': 'B',
    '4': 'A',
    '5': 'S',
    '6': 'G',
    '7': 'T',
    '8': 'B',
    '9': 'G',
}
# 2) In the LAST 7 characters (must be digits), convert any stray letters -> most likely digits.
_SUFFIX_LETTER_TO_DIGIT = {
    'O': '0', 'Q': '0', 'D': '0', 'U': '0',
    'I': '1', 'L': '1', 'T': '1',
    'Z': '2',
    'E': '3',
    'A': '4',
    'S': '5',
    'G': '6', 'b': '6',  # lower 'b' sometimes appears
    'Y': '7',
    'B': '8',
    'g': '9', 'q': '9'   # rare, but seen
}

# Optional extra noise cleanup before normalization
def _preclean(s: str) -> str:
    s = s.strip().upper()
    # strip common OCR artifacts/spacers
    s = s.replace('|', '').replace(' ', '').replace(':', '').replace('.', '').replace('-', '')
    # keep only A–Z, 0–9
    s = re.sub(r'[^A-Z0-9]', '', s)
    return s

def _fix_prefix_letters(prefix: str) -> str:
    out = []
    for ch in prefix:
        if ch.isdigit():
            out.append(_PREFIX_DIGIT_TO_LETTER.get(ch, 'A'))
        else:
            out.append(ch)
    # If anything still not A–Z (shouldn't happen), fallback to first valid letter or 'A'
    for i, ch in enumerate(out):
        if not ('A' <= ch <= 'Z'):
            out[i] = next((c for c in out if 'A' <= c <= 'Z'), 'A')
    return ''.join(out)

def _fix_suffix_digits(suffix: str) -> str:
    out = []
    for ch in suffix:
        if ch.isdigit():
            out.append(ch)
        else:
            out.append(_SUFFIX_LETTER_TO_DIGIT.get(ch, '0'))  # fallback to '0' if unknown letter
    return ''.join(out)

def _select_10_alnum_window(cleaned: str) -> str:
    """
    If OCR produced extra junk, pick a plausible 10-char window.
    Prefer windows that already look like 3 letters + 7 digits.
    """
    if len(cleaned) == 10:
        return cleaned
    # Try all windows of length 10 and score them
    best = None
    best_score = -1
    for i in range(0, max(0, len(cleaned) - 9)):
        w = cleaned[i:i+10]
        # score: letters in first 3 + digits in last 7
        score = sum(1 for c in w[:3] if 'A' <= c <= 'Z') + sum(1 for c in w[3:] if c.isdigit())
        if score > best_score:
            best, best_score = w, score
    return best or cleaned  # fall back

def sanitize_voter_id(voter_id_raw: str, enable=True, page_num=None, box_num=None) -> str:
    """Normalize EPIC Voter ID to AAA9999999 (3 letters + 7 digits) with OCR-aware corrections."""
    print(f"voter_id_raw {voter_id_raw}...", flush=True)
    if not enable:
        return voter_id_raw.strip()

    cleaned = _preclean(voter_id_raw)
    # Try to find a 10-long candidate window if OCR left extras/missing
    candidate = _select_10_alnum_window(cleaned)
    print(f"candidate {candidate}...", flush=True)

    # Early return if it’s already valid
    if re.fullmatch(r'[A-Z]{3}\d{7}', candidate):
        print(f"voter_id {candidate}...", flush=True)
        return candidate

    # Normalize prefix (first 3 must be letters) and suffix (last 7 must be digits)
    prefix_raw, suffix_raw = candidate[:3], candidate[3:]
    prefix = _fix_prefix_letters(prefix_raw)
    suffix = _fix_suffix_digits(suffix_raw)

    voter_id = prefix + suffix
    print(f"voter_id {voter_id}...", flush=True)

    # Final check
    if re.fullmatch(r'[A-Z]{3}\d{7}', voter_id):
        return voter_id

    # One last conservative pass: if somehow digits remain in prefix, map them; if letters in suffix, map them.
    prefix = _fix_prefix_letters(prefix)
    suffix = _fix_suffix_digits(suffix)
    voter_id = prefix + suffix
    if re.fullmatch(r'[A-Z]{3}\d{7}', voter_id):
        print(f"voter_id {voter_id}...", flush=True)
        return voter_id

    # Give up: mark unverified with context if provided
    if page_num is not None and box_num is not None:
        print(f"Before unverified {voter_id}...", flush=True)
        return f"UNVERIFIED_P{page_num}_{box_num}"
    return "UNVERIFIED"


# --- add/replace these helpers ---

# Generic digit->letter guess for prefix (positions 1 and 2, 0-indexed)
_GENERIC_DIGIT_TO_LETTER = {
    '0': 'O', '1': 'I', '2': 'Z', '3': 'B', '4': 'A',
    '5': 'S', '6': 'G', '7': 'T', '8': 'B', '9': 'G'
}

# SPECIAL: for the very first character only (position 0)
# Many scans misread a leading 'D' as 2 or 9 (sometimes 0)
_POS0_DIGIT_TO_LETTER = {
    '0': 'D',  # prefer D for leading 0
    '2': 'D',  # SPECIAL fix: 2WD... -> DWD...
    '9': 'D',  # SPECIAL fix: 9WD... -> DWD...
    '1': 'I', '3': 'B', '4': 'A', '5': 'S', '6': 'G', '7': 'T', '8': 'B'
}

def _fix_prefix_letters(prefix: str) -> str:
    """Make first 3 chars letters with position-aware OCR fixes."""
    out = []
    for i, ch in enumerate(prefix[:3]):
        if ch.isalpha():
            out.append(ch)
        elif ch.isdigit():
            if i == 0:
                out.append(_POS0_DIGIT_TO_LETTER.get(ch, 'D'))  # prefer 'D' if unknown at pos0
            else:
                out.append(_GENERIC_DIGIT_TO_LETTER.get(ch, 'A'))
        else:
            out.append('A')  # extreme fallback
    return ''.join(out)
def _fix_prefix_letters(prefix: str) -> str:
    out = []
    for ch in prefix:
        if ch.isdigit():
            out.append(_PREFIX_DIGIT_TO_LETTER.get(ch, 'A'))
        else:
            out.append(ch)
    # If anything still not A–Z (shouldn't happen), fallback to first valid letter or 'A'
    for i, ch in enumerate(out):
        if not ('A' <= ch <= 'Z'):
            out[i] = next((c for c in out if 'A' <= c <= 'Z'), 'A')
    return ''.join(out)

#===========================

import re

# --- OCR confusion maps ---

# For prefix positions 1-3 (0-indexed), must become letters A–Z.
# Special handling for the very first character (pos 0):
# Many scans misread leading 'D' as '2' or '9' (sometimes '0').
_POS0_DIGIT_TO_LETTER = {
    '0': 'D',  # prefer 'D' for DW0... -> DWD...
    '2': 'D',  # 2WD... -> DWD...
    '9': 'D',  # 9WD... -> DWD...
    '1': 'I', '3': 'B', '4': 'A', '5': 'S', '6': 'G', '7': 'T', '8': 'B'
}

# For prefix positions 1-2 (not pos0), a generic digit->letter guess
_GENERIC_DIGIT_TO_LETTER = {
    '0': 'D',  # choose 'D' per your sample DW0 -> DWD
    '1': 'I',
    '2': 'Z',
    '3': 'B',
    '4': 'A',
    '5': 'S',
    '6': 'G',
    '7': 'T',
    '8': 'B',
    '9': 'G',
}

# For the numeric suffix (last 7), map stray letters to digits
_SUFFIX_LETTER_TO_DIGIT = {
    'O': '0', 'Q': '0', 'D': '0', 'U': '0',
    'I': '1', 'L': '1', 'T': '1',
    'Z': '2',
    'E': '3',
    'A': '4',
    'S': '5',
    'G': '6',
    'Y': '7',
    'B': '8',
    'G': '6',  # keep after 'B': 8, 'G': 6
    'Q': '0'
}

# --- helpers ---

def _preclean(s: str) -> str:
    """Uppercase, drop common OCR separators, keep only A–Z0–9."""
    s = s.strip().upper()
    s = s.replace('|', '').replace(':', '').replace('.', '').replace('-', '').replace('_', '').replace('/', '')
    s = s.replace(' ', '')
    s = re.sub(r'[^A-Z0-9]', '', s)
    return s

def _select_10_alnum_window(cleaned: str) -> str:
    """
    If OCR left extras, pick a plausible 10-char window that best fits 3 letters + 7 digits.
    If shorter than 10, we'll pad later and still try to normalize.
    """
    if len(cleaned) <= 10:
        return cleaned
    best, best_score = cleaned[:10], -1
    for i in range(0, len(cleaned) - 9):
        w = cleaned[i:i+10]
        score = sum(1 for c in w[:3] if 'A' <= c <= 'Z') + sum(1 for c in w[3:] if c.isdigit())
        if score > best_score:
            best, best_score = w, score
    return best

def _fix_prefix_letters(prefix3: str) -> str:
    """Ensure first 3 become letters using position-aware digit->letter fixes."""
    out = []
    for i, ch in enumerate(prefix3[:3]):
        if 'A' <= ch <= 'Z':
            out.append(ch)
        elif ch.isdigit():
            if i == 0:
                out.append(_POS0_DIGIT_TO_LETTER.get(ch, 'D'))  # strong bias to 'D' at pos0 for 0/2/9 cases
            else:
                out.append(_GENERIC_DIGIT_TO_LETTER.get(ch, 'A'))
        else:
            out.append('A')  # extreme fallback
    return ''.join(out)

def _fix_suffix_digits(suffix7: str) -> str:
    """Ensure last 7 become digits using letter->digit fixes."""
    out = []
    for ch in suffix7[:7]:
        if ch.isdigit():
            out.append(ch)
        else:
            out.append(_SUFFIX_LETTER_TO_DIGIT.get(ch, '0'))  # fallback '0'
    return ''.join(out)

# --- main ---

def sanitize_voter_id(voter_id_raw: str, enable=True, page_num=None, box_num=None) -> str:
    """Normalize to AAA9999999 (3 letters + 7 digits) with OCR-aware corrections."""
    print(f"voter_id_raw {voter_id_raw}...", flush=True)
    if not enable:
        return voter_id_raw.strip()

    cleaned = _preclean(voter_id_raw)
    candidate = _select_10_alnum_window(cleaned)
    # If shorter than 10, optimistically pad; normalization still must pass strict regex.
    if len(candidate) < 10:
        candidate = candidate.ljust(10, '0')
    elif len(candidate) > 10:
        candidate = candidate[:10]

    print(f"candidate {candidate}...", flush=True)

    # Early accept if already valid
    if re.fullmatch(r'[A-Z]{3}\d{7}', candidate):
        print(f"voter_id {candidate}...", flush=True)
        return candidate

    # Normalize prefix/suffix
    prefix = _fix_prefix_letters(candidate[:3])
    suffix = _fix_suffix_digits(candidate[3:])
    voter_id = prefix + suffix
    print(f"voter_id {voter_id}...", flush=True)

    # Final strict check
    if re.fullmatch(r'[A-Z]{3}\d{7}', voter_id):
        return voter_id

    # Give up: mark unverified with context if provided
    if page_num is not None and box_num is not None:
        print(f"Before unverified {voter_id}...", flush=True)
        return f"UNVERIFIED_P{page_num}_{box_num}"
    return "UNVERIFIED"
===================

import re

# --- OCR confusion maps ---
_POS0_DIGIT_TO_LETTER = {
    '0': 'D', '2': 'D', '9': 'D',   # leading D often misread as 0/2/9
    '1': 'I', '3': 'B', '4': 'A', '5': 'S', '6': 'G', '7': 'T', '8': 'B'
}
_GENERIC_DIGIT_TO_LETTER = {
    '0': 'D', '1': 'I', '2': 'Z', '3': 'B', '4': 'A', '5': 'S', '6': 'G', '7': 'T', '8': 'B', '9': 'G'
}
_SUFFIX_LETTER_TO_DIGIT = {
    'O': '0', 'Q': '0', 'D': '0', 'U': '0',
    'I': '1', 'L': '1', 'T': '1',
    'Z': '2',
    'E': '3',
    'A': '4',
    'S': '5',
    'G': '6',
    'Y': '7',
    'B': '8'
}
# chars that commonly replace leading D visually
_CONFUSABLE_D_HEAD = set(list('I1l|!029'))

def _preclean(s: str) -> str:
    s = s.strip().upper()
    s = s.replace('|', '').replace(':', '').replace('.', '').replace('-', '').replace('_', '').replace('/', '')
    s = s.replace(' ', '')
    return re.sub(r'[^A-Z0-9]', '', s)

def _select_10_alnum_window(cleaned: str) -> str:
    if len(cleaned) <= 10:
        return cleaned
    best, best_score = cleaned[:10], -1
    for i in range(len(cleaned) - 9):
        w = cleaned[i:i+10]
        score = sum(1 for c in w[:3] if 'A' <= c <= 'Z') + sum(1 for c in w[3:] if c.isdigit())
        if score > best_score:
            best, best_score = w, score
    return best

def _fix_prefix_letters(prefix3: str) -> str:
    p = list(prefix3[:3].ljust(3, 'A'))

    # --- SPECIAL HEURISTIC ---
    # If it looks like ?WD... and first char is a common D-confusable, force DWD
    if len(p) >= 3 and p[1] == 'W' and p[2] == 'D' and p[0] in _CONFUSABLE_D_HEAD:
        p[0] = 'D'
    else:
        # Otherwise, normalize each position normally
        for i in range(3):
            ch = p[i]
            if 'A' <= ch <= 'Z':
                continue
            if ch.isdigit():
                p[i] = _POS0_DIGIT_TO_LETTER.get(ch, 'D') if i == 0 else _GENERIC_DIGIT_TO_LETTER.get(ch, 'A')
            else:
                p[i] = 'A'

    return ''.join(p)

def _fix_suffix_digits(suffix7: str) -> str:
    out = []
    for ch in suffix7[:7].ljust(7, '0'):
        out.append(ch if ch.isdigit() else _SUFFIX_LETTER_TO_DIGIT.get(ch, '0'))
    return ''.join(out)

def sanitize_voter_id(voter_id_raw: str, enable=True, page_num=None, box_num=None) -> str:
    """Normalize to AAA9999999 (3 letters + 7 digits) with OCR-aware corrections."""
    print(f"voter_id_raw {voter_id_raw}...", flush=True)
    if not enable:
        return voter_id_raw.strip()

    cleaned = _preclean(voter_id_raw)
    candidate = _select_10_alnum_window(cleaned)
    if len(candidate) < 10:
        candidate = candidate.ljust(10, '0')
    elif len(candidate) > 10:
        candidate = candidate[:10]
    print(f"candidate {candidate}...", flush=True)

    # Early accept
    if re.fullmatch(r'[A-Z]{3}\d{7}', candidate):
        print(f"voter_id {candidate}...", flush=True)
        return candidate

    prefix = _fix_prefix_letters(candidate[:3])
    suffix = _fix_suffix_digits(candidate[3:])
    voter_id = prefix + suffix
    print(f"voter_id {voter_id}...", flush=True)

    if re.fullmatch(r'[A-Z]{3}\d{7}', voter_id):
        return voter_id

    if page_num is not None and box_num is not None:
        print(f"Before unverified {voter_id}...", flush=True)
        return f"UNVERIFIED_P{page_num}_{box_num}"
    return "UNVERIFIED"
