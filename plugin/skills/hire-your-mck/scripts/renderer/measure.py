"""Text measurement with real font metrics, so layout never guesses how a line wraps.

PowerPoint wraps on word boundaries inside the text box width; this module does the same with the
actual font files (Pillow). If a font file is missing it falls back to a metric-compatible font
(Liberation Sans for Arial, etc.) and, as a last resort, to an average-width estimate.

Chinese (and other CJK) text has no spaces between words. Runs that contain CJK characters wrap
between those characters and keep Latin words whole. CJK glyphs are measured with Noto Serif CJK SC
(serif faces) or Noto Sans CJK SC (sans faces); Latin glyphs in the same run stay on the requested
face, which is how PowerPoint draws a Latin typeface plus an East Asian typeface.
"""
import functools
import glob
import os
import re

try:
    from PIL import ImageFont
except ImportError:  # measurement falls back to estimates
    ImageFont = None

LINE = 1.2  # PowerPoint line pitch for single spacing, as a multiple of the font size

# One English word is about three Han characters wide at the same point size (A-03).
CJK_PER_WORD = 3.0

_DIRS = ["/System/Library/Fonts/Supplemental", "/System/Library/Fonts", "/Library/Fonts",
         os.path.expanduser("~/Library/Fonts"), "/usr/share/fonts", "/usr/local/share/fonts",
         os.path.expanduser("~/.fonts"), "C:/Windows/Fonts",
         # Office for Mac keeps Calibri and Aptos inside the app bundles
         "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts",
         "/Applications/Microsoft Word.app/Contents/Resources/DFonts"]

# family -> candidate file names (regular, bold). First match wins; later entries are metric-compatible stand-ins.
_FILES = {
    "arial": (["Arial.ttf", "arial.ttf", "LiberationSans-Regular.ttf", "Arimo-Regular.ttf"],
              ["Arial Bold.ttf", "arialbd.ttf", "LiberationSans-Bold.ttf", "Arimo-Bold.ttf"]),
    "georgia": (["Georgia.ttf", "georgia.ttf", "Gelasio-Regular.ttf", "DejaVuSerif.ttf"],
                ["Georgia Bold.ttf", "georgiab.ttf", "Gelasio-Bold.ttf", "DejaVuSerif-Bold.ttf"]),
    "calibri": (["Calibri.ttf", "calibri.ttf", "Carlito-Regular.ttf", "LiberationSans-Regular.ttf"],
                ["Calibri Bold.ttf", "calibrib.ttf", "Calibrib.ttf", "Carlito-Bold.ttf", "LiberationSans-Bold.ttf"]),
    "aptos": (["Aptos.ttf", "aptos.ttf", "LiberationSans-Regular.ttf"],
              ["Aptos-Bold.ttf", "Aptos Bold.ttf", "aptos-bold.ttf", "LiberationSans-Bold.ttf"]),
    "aptos serif": (["Aptos Serif.ttf", "AptosSerif.ttf", "Georgia.ttf", "Gelasio-Regular.ttf"],
                    ["Aptos Serif Bold.ttf", "AptosSerif-Bold.ttf", "Georgia Bold.ttf", "Gelasio-Bold.ttf"]),
    # Simplified Chinese. Variable fonts (Noto Sans SC / Noto Serif SC) are metric-compatible stand-ins
    # for Noto Sans CJK SC / Noto Serif CJK SC: a Han glyph is one em wide either way.
    "noto sans cjk sc": (
        ["NotoSansCJKsc-Regular.otf", "NotoSansCJK-Regular.ttc", "NotoSansCJKsc-VF.ttf", "NotoSansSC-VF.ttf"],
        ["NotoSansCJKsc-Bold.otf", "NotoSansCJK-Bold.ttc", "NotoSansCJKsc-VF.ttf", "NotoSansSC-VF.ttf"]),
    "noto serif cjk sc": (
        ["NotoSerifCJKsc-Regular.otf", "NotoSerifCJK-Regular.ttc", "NotoSerifCJKsc-VF.ttf", "NotoSerifSC-VF.ttf"],
        ["NotoSerifCJKsc-Bold.otf", "NotoSerifCJK-Bold.ttc", "NotoSerifCJKsc-VF.ttf", "NotoSerifSC-VF.ttf"]),
}

_LATIN_WORD = re.compile(r"[A-Za-z0-9]+(?:[.,][A-Za-z0-9]+)*%?")


def _is_cjk_char(ch):
    o = ord(ch)
    return (
        0x1100 <= o <= 0x11FF or 0x2E80 <= o <= 0x2FFF or 0x3000 <= o <= 0x303F
        or 0x3040 <= o <= 0x30FF or 0x31C0 <= o <= 0x31EF or 0x3400 <= o <= 0x4DBF
        or 0x4E00 <= o <= 0x9FFF or 0xAC00 <= o <= 0xD7AF or 0xF900 <= o <= 0xFAFF
        or 0xFF00 <= o <= 0xFFEF or 0x20000 <= o <= 0x2EBEF
    )


def has_cjk(text):
    return any(_is_cjk_char(ch) for ch in (text or ""))


def cjk_family(family):
    """Measurement face for CJK glyphs sitting on this Latin family."""
    fam = (family or "arial").lower()
    if fam in ("georgia", "aptos serif", "noto serif cjk sc") or "serif" in fam:
        return "noto serif cjk sc"
    return "noto sans cjk sc"


def word_equivalents(text, language="en-US"):
    """Title-length count. English is whitespace words. Chinese counts about 3 characters per word,
    the width of one English word at the same size, plus each Latin word still in the text.
    A pure count of spaces calls a Chinese sentence one word."""
    text = text or ""
    if language != "zh-CN" or not has_cjk(text):
        return float(len(text.split()))
    n = sum(1 for ch in text if _is_cjk_char(ch))
    rest = "".join(" " if _is_cjk_char(ch) else ch for ch in text)
    return n / CJK_PER_WORD + len(_LATIN_WORD.findall(rest))


def tokens(text):
    """Pieces that must not break: whitespace-separated words, or one CJK character at a time."""
    text = "" if text is None else str(text)
    if not has_cjk(text):
        return text.split()
    return [frag for frag, kind in _pieces(text) if kind != "space"]


def _pieces(text):
    """(fragment, kind) with kind in word, cjk, space. Spaces collapse to one."""
    out, buf = [], []

    def flush():
        if buf:
            out.append(("".join(buf), "word"))
            buf.clear()

    for ch in text.replace("\t", " "):
        if ch == " ":
            flush()
            if not out or out[-1][1] != "space":
                out.append((" ", "space"))
        elif _is_cjk_char(ch):
            flush()
            out.append((ch, "cjk"))
        else:
            buf.append(ch)
    flush()
    return out


@functools.lru_cache(maxsize=None)
def _find(name):
    for d in _DIRS:
        if not os.path.isdir(d):
            continue
        p = os.path.join(d, name)
        if os.path.exists(p):
            return p
        hits = glob.glob(os.path.join(d, "**", name), recursive=True)
        if hits:
            return hits[0]
    return None


def _set_weight(font, bold):
    """Variable CJK fonts default to the lightest master. Pin Regular or Bold."""
    try:
        axes = font.get_variation_axes() or []
    except Exception:
        return font
    if not axes:
        return font
    ax = axes[0]
    target = 700 if bold else 400
    target = min(ax["maximum"], max(ax["minimum"], target))
    try:
        font.set_variation_by_axes([target])
    except Exception:
        pass
    return font


def _from_file(path, bold):
    if path.lower().endswith(".ttc"):
        chosen = None
        for i in range(8):
            try:
                font = ImageFont.truetype(path, 200, index=i)
            except Exception:
                break
            name = " ".join(str(x) for x in (font.getname() or ()))
            if "SC" in name or "Simplified" in name:
                chosen = font
                break
            chosen = chosen or font
        font = chosen or ImageFont.truetype(path, 200, index=0)
    else:
        font = ImageFont.truetype(path, 200)
    return _set_weight(font, bold)


@functools.lru_cache(maxsize=None)
def _font(family, bold):
    if ImageFont is None:
        return None
    names = _FILES.get((family or "arial").lower(), _FILES["arial"])[1 if bold else 0]
    for n in names:
        p = _find(n)
        if p:
            return _from_file(p, bold)
    return None


def _width_latin(text, family, size, bold):
    f = _font(family, bold)
    if f is None:
        return len(text) * size * (0.52 if bold else 0.48) * (1.08 if (family or "").lower() == "georgia" else 1.0)
    return f.getlength(text) * size / 200.0


def _width_cjk_char(ch, family, size, bold):
    f = _font(cjk_family(family), bold)
    if f is None:
        return float(size)  # a Han glyph is one em wide
    return f.getlength(ch) * size / 200.0


def width_pt(text, family, size, bold=False):
    """Width of a run in points. CJK characters use the CJK face; the rest use `family`."""
    if not text or not has_cjk(text):
        return _width_latin(text or "", family, size, bold)
    total, buf = 0.0, []

    def flush():
        nonlocal total
        if buf:
            total += _width_latin("".join(buf), family, size, bold)
            buf.clear()

    for ch in text:
        if _is_cjk_char(ch):
            flush()
            total += _width_cjk_char(ch, family, size, bold)
        else:
            buf.append(ch)
    flush()
    return total


def _trim_space(cur):
    if cur and cur[-1][0] == " ":
        cur = cur[:-1]
    return cur


def _wrap_words(runs, width_in):
    """Greedy word wrap. Used when the text has no CJK characters, so English layout stays as it was."""
    width = width_in * 72.0
    tokens_ = []
    for text, fam, size, bold in runs:
        parts = text.replace("\t", " ").split(" ")
        for k, part in enumerate(parts):
            tokens_.append([part, fam, size, bold, k < len(parts) - 1])  # last flag: a space follows
    lines, cur, cur_w = [], [], 0.0
    for word, fam, size, bold, space in tokens_:
        w = width_pt(word, fam, size, bold)
        sp = width_pt(" ", fam, size, bold) if space else 0.0
        if cur and cur_w + w > width + 0.01:
            lines.append(cur)
            cur, cur_w = [], 0.0
        while not cur and w > width and len(word) > 1:  # a word longer than the line breaks mid-word
            cut = max(1, int(len(word) * width / w))
            lines.append([(word[:cut], fam, size, bold)])
            word = word[cut:]
            w = width_pt(word, fam, size, bold)
        cur.append((word, fam, size, bold))
        cur_w += w + sp
    if cur:
        lines.append(cur)
    return lines or [[("", runs[0][1] if runs else "arial", runs[0][2] if runs else 12, False)]]


def _wrap_cjk(runs, width_in):
    """Wrap on CJK character boundaries. Latin words stay whole. No extra space is inserted between Han characters."""
    width = width_in * 72.0
    items = []
    for text, fam, size, bold in runs:
        for frag, kind in _pieces(text):
            items.append((frag, fam, size, bold, kind))
    lines, cur, cur_w = [], [], 0.0
    for frag, fam, size, bold, kind in items:
        w = width_pt(frag, fam, size, bold)
        if kind == "space":
            if not cur:
                continue
            if cur_w + w > width + 0.01:
                lines.append(_trim_space(cur))
                cur, cur_w = [], 0.0
                continue
            cur.append((frag, fam, size, bold))
            cur_w += w
            continue
        if cur and cur_w + w > width + 0.01:
            nxt = _trim_space(cur)
            if nxt:
                lines.append(nxt)
            cur, cur_w = [], 0.0
        if not cur and kind == "word" and w > width and len(frag) > 1:
            while w > width and len(frag) > 1:
                cut = max(1, int(len(frag) * width / w))
                lines.append([(frag[:cut], fam, size, bold)])
                frag = frag[cut:]
                w = width_pt(frag, fam, size, bold)
        if not cur and w > width:
            lines.append([(frag, fam, size, bold)])
            continue
        cur.append((frag, fam, size, bold))
        cur_w += w
    if cur:
        nxt = _trim_space(cur)
        if nxt:
            lines.append(nxt)
    return lines or [[("", runs[0][1] if runs else "arial", runs[0][2] if runs else 12, False)]]


def wrap(runs, width_in):
    """Greedy wrap of styled runs [(text, family, size, bold)] in a box width_in inches wide.
    Returns the lines, each a list of (text, family, size, bold)."""
    if not any(has_cjk(text) for text, *_rest in runs):
        return _wrap_words(runs, width_in)
    return _wrap_cjk(runs, width_in)


def soft_lines(text, width_in, family, size, bold=False):
    """Line strings for text that contains CJK, with Latin words left whole."""
    lines = wrap([(text, family, size, bold)], width_in)
    return ["".join(tok[0] for tok in ln) for ln in lines] or [""]


@functools.lru_cache(maxsize=None)
def line_pitch(family, bold=False):
    """Single-spaced line pitch as a multiple of the size: 1.2, or the font's own ascent + descent when taller
    (Calibri and Aptos run about 1.22)."""
    f = _font(family, bold)
    if f is None:
        return LINE
    a, d = f.getmetrics()
    return max(LINE, (a + d) / 200.0)


def para_height(runs, width_in, line_spacing=1.0):
    """Height in inches of one paragraph of styled runs.

    Line pitch stays the Latin face on the run. Noto CJK's win metrics are about 1.45 em, which
    would make every two-line title miss a grid built for 1.2. PowerPoint draws Han from the East
    Asian face and keeps the paragraph on the Latin face's line grid. Width still uses the CJK face,
    so a line wraps when the glyphs are actually too wide.
    """
    lines = wrap(runs, width_in)
    h = 0.0
    for ln in lines:
        size = max((r[2] for r in ln), default=12)
        pitch = max((line_pitch(r[1], r[3]) for r in ln), default=LINE)
        h += size * pitch * line_spacing / 72.0
    return h


def lines(text, width_in, family, size, bold=False):
    return len(wrap([(text, family, size, bold)], width_in))


def height(text, width_in, family, size, bold=False, line_spacing=1.0):
    return para_height([(text, family, size, bold)], width_in, line_spacing)


def fit(text_list, width_in, height_in, family, size, min_size=9, bold=False, line_spacing=1.0, gap=0.0):
    """Largest size (0.5 pt steps) at which the paragraphs fit width x height."""
    while size > min_size:
        h = sum(height(t, width_in, family, size, bold, line_spacing) for t in text_list) + gap * max(0, len(text_list) - 1)
        if h <= height_in:
            return size
        size -= 0.5
    return min_size


def cjk_ready():
    """True when real CJK font files are available for measurement."""
    return _font("noto sans cjk sc", False) is not None and _font("noto serif cjk sc", True) is not None


def available():
    """True when real font metrics are in use for the default pair."""
    return _font("arial", False) is not None and _font("georgia", True) is not None
