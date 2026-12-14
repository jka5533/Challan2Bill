"""
Challan Typer v1.4 - Jay Kay Associates
---------------------------------------
Reads a handwritten challan photo, finds each item's code from Product_List.xlsx,
lets you check the list, then types it into the Mark Accounting Sales Invoice grid.

For every line the bot presses:
    item code (or the full item name, see below), Enter, [Yes if "Repeat Last Invoice Info?" pops up], qty,
    [Right arrow, rate - only if the line has a rate], Down arrow
A blank rate keeps the rate Mark Accounting shows. Discounts are left to you.

When an item code is also part of other codes (AB412 / AB4120), Mark Accounting can list the
other item first and Enter would pick it. For those items the bot types the full item name in
the Item search bar instead (Right arrow from Item Code), and goes back for the next code line.

Files kept next to this script:
    Product_List.xlsx    your item list (Item Code / Item / Units)
    api_key.txt          your Anthropic API key (needed only for reading photos)
    learned_codes.json   challan wording -> item code, learned from your corrections
    Rates.xlsx           rate per item (same for all customers) with the date and time it was
                         saved (DD-MM-YY HH:MM:SS), saved when you type a rate
    settings.json        remembered paths

How to use: fill the bill header, put the cursor in the Item search bar, then in this
window open the challan photo, check the lines and click "Type into bill".

Stop the bot at any time: move the mouse to the top-left corner of the screen.
"""

import base64
import bisect
import ctypes
import io
import json
import math
import os
import queue
import re
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

# ----------------------------------------------------------------------------------
# Settings you may need to adjust
# ----------------------------------------------------------------------------------
VERSION = "1.6"                      # bump on every change and add a line to CHANGELOG.txt
HOTKEY = "f11"                       # press this in the bill to start typing
BILL_TITLE = "Sales Invoice"        # title of the bill window in Mark Accounting
POPUP_TITLE = "Mark Accounting"      # title of the "Repeat Last Invoice Info?" box
POPUP_TEXT = "repeat last invoice"   # only this pop-up is answered; any other stops the bot
POPUP_ANSWER_KEY = "enter"           # Yes is the highlighted button, so Enter = Yes
KEYS_BEFORE_START = ["left"]         # from the Item search bar to the Item Code search bar
KEY_AFTER_CODE = "enter"
KEY_AFTER_QTY = "down"
KEY_QTY_TO_RATE = "right"            # from Qty to Rate in the bill (only when a rate is given)
TYPE_INTERVAL = 0.03                 # seconds between typed characters
SEARCH_MATCHES = "contains"          # how Mark Accounting's search bars match: "contains" or "startswith"
KEY_CODE_TO_NAME = "right"           # Item Code search bar -> Item search bar
KEY_NAME_TO_CODE = "left"            # Item search bar -> Item Code search bar
CURSOR_AFTER_LINE = "same"           # where the cursor is after the Down arrow:
                                     # "same" = stays in the search bar the last line was typed in
                                     #          (Item after an item name, Item Code after a code)
                                     # "code" = always back in the Item Code search bar
CHECK_FOCUS = False                  # True = also ask Windows which search bar has the cursor
                                     # (off: in Mark Accounting this gave the wrong answer)
WAIT_BEFORE_ENTER_NAME = 0.4         # let the list filter after typing a long name
WAIT_AFTER_CODE = 0.7                # time for the app to fill the line / show popup
WAIT_AFTER_LINE = 0.5
MODEL = "claude-opus-5-5"            # model used to read photos and pick codes
CANDIDATES_PER_LINE = 25

# Shorthand used on challans -> words used in the item list (helps the search)
SHORTHAND = {
    "t/s": "taper shank", "ts": "taper shank", "h/t": "h/t hex", "ht": "h/t",
    "clamp": "clamping", "tap": "taparia", "n,w": "", "nw": "", "spanner": "spanner",
    "handgloves": "hand gloves", "deill": "drill", "washer": "washer",
}

HERE = os.path.dirname(os.path.abspath(sys.argv[0] if sys.argv[0] else __file__))
SETTINGS_FILE = os.path.join(HERE, "settings.json")
LEARNED_FILE = os.path.join(HERE, "learned_codes.json")
API_KEY_FILE = os.path.join(HERE, "api_key.txt")
RATES_FILE = os.path.join(HERE, "Rates.xlsx")


# ----------------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------------
def load_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    os.replace(tmp, path)


def norm_text(s):
    """Normalise challan wording so the same line is recognised next time."""
    s = str(s).lower()
    s = re.sub(r"(?<!\d)\.|\.(?!\d)", " ", s)      # drop dots that are not decimals
    s = re.sub(r"\s*[x×*]\s*(?=\d)", "x", s)         # 16 x 100 -> 16x100
    s = re.sub(r"[^a-z0-9./x\"' ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def fmt_qty(q):
    try:
        q = float(q)
    except Exception:
        return str(q).strip()
    if q == int(q):
        return str(int(q))
    return ("%.3f" % q).rstrip("0").rstrip(".")


def parse_qty(s):
    """'150', '28/750', '28.750 kg', '2 Nos' -> float. None if not readable."""
    s = str(s).strip().lower()
    m = re.match(r"^\s*(\d+)\s*/\s*(\d{1,3})\b", s)          # 28/750 kg -> 28.750
    if m:
        return float(m.group(1) + "." + m.group(2))
    m = re.search(r"\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else None


def parse_rate(s):
    """'127.75', '1,250', 'Rs 90' -> float. '' -> None. Raises ValueError if not a number."""
    s = str(s).strip().replace(",", "")
    if not s:
        return None
    m = re.search(r"\d+(?:\.\d+)?", s)
    if not m:
        raise ValueError("not a number")
    return float(m.group(0))


# ----------------------------------------------------------------------------------
# Rates sheet (Rates.xlsx): one rate per item, same for all customers
# ----------------------------------------------------------------------------------
def load_rates():
    """{CODE: {"code", "item", "rate", "updated"}} from Rates.xlsx (empty if missing)."""
    out = {}
    if not os.path.exists(RATES_FILE):
        return out
    import openpyxl
    wb = openpyxl.load_workbook(RATES_FILE, read_only=True, data_only=True)
    try:
        rows = wb.worksheets[0].iter_rows(values_only=True)
        header = [str(h or "").strip().lower() for h in next(rows, ())]
        if "item code" not in header or "rate" not in header:
            return out
        ci, ri = header.index("item code"), header.index("rate")
        ni = header.index("item") if "item" in header else None
        ui = header.index("updated") if "updated" in header else None
        for r in rows:
            if not r or ci >= len(r) or ri >= len(r) or r[ci] is None:
                continue
            try:
                rate = parse_rate(r[ri])
            except ValueError:
                continue
            if rate is None:
                continue
            code = str(r[ci]).strip()
            out[code.upper()] = {"code": code, "rate": rate,
                                 "item": (r[ni] if ni is not None and ni < len(r) else "") or "",
                                 "updated": r[ui] if ui is not None and ui < len(r) else None}
    finally:
        wb.close()
    return out


def fmt_updated(v):
    """Timestamp from Rates.xlsx as DD-MM-YY HH:MM:SS ('' if none)."""
    import datetime
    if isinstance(v, datetime.datetime):
        return v.strftime("%d-%m-%y %H:%M:%S")
    if isinstance(v, datetime.date):
        return v.strftime("%d-%m-%y")
    return str(v or "").strip()


def save_rates(updates):
    """updates: {code: (rate, item name)}. Merged into the latest Rates.xlsx, then saved.
    Raises PermissionError if the file is open in Excel."""
    import datetime
    import openpyxl
    from openpyxl.styles import Font
    data = load_rates()
    now = datetime.datetime.now().replace(microsecond=0)
    for code, (rate, item) in updates.items():
        data[str(code).strip().upper()] = {"code": str(code).strip(), "rate": rate, "item": item, "updated": now}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rates"
    ws.append(["Item Code", "Item", "Rate", "Updated"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for e in sorted(data.values(), key=lambda e: (str(e["item"]).lower(), e["code"].lower())):
        ws.append([e["code"], e["item"], e["rate"], e["updated"]])
    for row in ws.iter_rows(min_row=2):
        row[2].number_format = "0.00"
        row[3].number_format = "dd-mm-yy hh:mm:ss"
    for col, w in zip("ABCD", (18, 45, 12, 20)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    tmp = RATES_FILE[:-5] + ".saving.xlsx"
    wb.save(tmp)
    try:
        os.replace(tmp, RATES_FILE)
    except OSError:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise PermissionError("Rates.xlsx is open in Excel. Close it and the rates will be saved next time.")


# ----------------------------------------------------------------------------------
# Item list and search
# ----------------------------------------------------------------------------------
def tokens(s):
    s = str(s).lower()
    s = s.replace("×", "x")
    s = re.sub(r"(?<=\d)\s*x\s*(?=\d)", " ", s)              # 20X65 -> 20 65
    s = re.sub(r"\bm(?=\d)", "", s)                          # M20 -> 20
    s = re.sub(r"(?<=\d)\s*(mm|mtr|mt|m)\b", " ", s)         # 32MM -> 32, 1Mtr -> 1
    out = [a + b for a, b in re.findall(r"\b([a-z]{1,3})-([a-z]+)\b", s)]   # T-Nut -> tnut
    for t in re.findall(r"[a-z]+|\d+(?:\.\d+)?(?:/\d+)?", s):
        if re.match(r"^\d+\.0+$", t):
            t = t.split(".")[0]                              # 19.0 -> 19
        out.append(t)
    return out


def expand_shorthand(text):
    t = " " + str(text).lower() + " "
    for k, v in SHORTHAND.items():
        t = re.sub(r"(?<![a-z])" + re.escape(k) + r"\.?(?![a-z])", " " + v + " ", t)
    return t


class ItemList:
    def __init__(self, path):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        rows = ws.iter_rows(values_only=True)
        header = [str(h or "").strip().lower() for h in next(rows)]

        def col(*names):
            for n in names:
                for i, h in enumerate(header):
                    if h == n:
                        return i
            return None

        ci = col("item code", "code")
        ni = col("item", "item name", "name")
        ui = col("units", "unit")
        if ci is None or ni is None:
            raise ValueError("Could not find 'Item Code' and 'Item' columns in the first sheet.")
        self.items = []          # list of (code, name, unit)
        self.problems = []
        self.numeric = set()     # codes Excel stored as numbers: a leading 0 may be lost (020807 -> 20807)
        for r in rows:
            code, name = r[ci], r[ni]
            if code is None or name is None:
                continue
            if isinstance(code, float):
                code = ("%f" % code).rstrip("0").rstrip(".")
                self.problems.append((code, name))
            elif not isinstance(code, (str, int)):
                self.problems.append((str(code), name))
                continue
            code = str(code).strip()
            if isinstance(r[ci], (int, float)):
                self.numeric.add(code.upper())
            self.items.append((code, str(name).strip(), str(r[ui] or "").strip() if ui is not None else ""))
        wb.close()
        self.by_code = {c.upper(): (c, n, u) for c, n, u in self.items}
        self.tok = [set(tokens(n)) | {c.lower()} for c, n, u in self.items]
        df = {}
        for ts in self.tok:
            for t in ts:
                df[t] = df.get(t, 0) + 1
        n = len(self.items)
        self.idf = {t: math.log(1 + n / c) for t, c in df.items()}
        self.words = sorted(t for t in df if t.isalpha())
        self._build_entry_index()

    # ---- code or full name? -----------------------------------------------------
    def _build_entry_index(self):
        self._codesU = [c.upper() for c, n, u in self.items]
        self._namesL = [n.lower() for c, n, u in self.items]
        self._allc = "\x00".join(self._codesU)
        self._alln = "\x00".join(self._namesL)
        self._sc, self._sn = [], []
        pos = 0
        for c in self._codesU:
            self._sc.append(pos)
            pos += len(c) + 1
        pos = 0
        for nm in self._namesL:
            self._sn.append(pos)
            pos += len(nm) + 1
        self._idx = {c: i for i, c in enumerate(self._codesU)}
        self._entry_cache = {}

    @staticmethod
    def _find(needle, hay, starts, strings):
        out = set()
        i = hay.find(needle)
        while i != -1:
            out.add(bisect.bisect_right(starts, i) - 1)
            i = hay.find(needle, i + 1)
        if SEARCH_MATCHES == "startswith":
            out = {j for j in out if strings[j].startswith(needle)}
        return out

    def _above(self, target, matches):
        """Items Mark Accounting may list above the target (its list is sorted by item name)."""
        tn = self.items[target][1]
        out = []
        for j in matches:
            if j != target:
                n = self.items[j][1]
                if n.lower() <= tn.lower() or n < tn:
                    out.append(n)
        return sorted(out, key=str.lower)

    def entry(self, code):
        """How to enter this item: ('code' or 'name', text to type, sure, item that may come up first)."""
        key = str(code).strip().upper()
        if key in self._entry_cache:
            return self._entry_cache[key]
        i = self._idx.get(key)
        if i is None:
            return ("code", str(code).strip(), True, "")
        c, n, u = self.items[i]
        if key in self.numeric and all(32 <= ord(ch) < 127 for ch in n):
            # number-only code from Excel: the real code may start with 0, so type the name
            above_n = self._above(i, self._find(n.lower(), self._alln, self._sn, self._namesL))
            res = ("name", n, not above_n, above_n[0] if above_n else "")
            self._entry_cache[key] = res
            return res
        above_c = self._above(i, self._find(key, self._allc, self._sc, self._codesU))
        if not above_c:
            res = ("code", c, True, "")
        elif not all(32 <= ord(ch) < 127 for ch in n):          # can't type this name safely
            res = ("code", c, False, above_c[0])
        else:
            above_n = self._above(i, self._find(n.lower(), self._alln, self._sn, self._namesL))
            if not above_n:
                res = ("name", n, True, "")
            elif len(above_n) <= len(above_c):
                res = ("name", n, False, above_n[0])
            else:
                res = ("code", c, False, above_c[0])
        self._entry_cache[key] = res
        return res

    def get(self, code):
        return self.by_code.get(str(code).strip().upper())

    def search(self, text, limit=CANDIDATES_PER_LINE):
        """Rank items for a challan line. Sizes (numbers) must match; words add score."""
        text = expand_shorthand(text)
        variants = [text]
        # 12X1Mtr is written as M12X1000 in the list
        alt = re.sub(r"(\d)\s*x\s*(\d+(?:\.\d+)?)\s*(mtr|mt|m)\b",
                     lambda m: "%sx%s" % (m.group(1), fmt_qty(float(m.group(2)) * 1000)), text, flags=re.I)
        if alt != text:
            variants.append(alt)
        best = {}
        for v in variants:
            q = tokens(v)
            nums = [t for t in q if not t.isalpha()]
            wordsq = [t for t in q if t.isalpha() and len(t) >= 2]
            for i, ts in enumerate(self.tok):
                score = 0.0
                for t in nums:
                    score += 6.0 if t in ts else -4.0
                for w in wordsq:
                    if w in ts:
                        score += self.idf.get(w, 1.0)
                    elif len(w) >= 3 and any(x.startswith(w) or w.startswith(x) for x in ts if len(x) >= 3):
                        score += 0.6 * self.idf.get(w, 1.0)
                if score > 0:
                    inum = sum(1 for t in ts if not t.isalpha())
                    score -= 0.3 * max(0, inum - len(nums))  # prefer no extra sizes
                    if score > best.get(i, -1e9):
                        best[i] = score
        ranked = sorted(best.items(), key=lambda kv: -kv[1])
        return [self.items[i] for i, s in ranked[:limit]]

    def filter(self, text, limit=300):
        """Simple search box: every word must appear in the code or name."""
        parts = [p for p in str(text).lower().split() if p]
        out = []
        for c, n, u in self.items:
            hay = (c + " " + n).lower()
            if all(p in hay for p in parts):
                out.append((c, n, u))
                if len(out) >= limit:
                    break
        return out


# ----------------------------------------------------------------------------------
# Claude: read the photo, then pick codes from candidates
# ----------------------------------------------------------------------------------
READ_PROMPT = """This is a photo of a handwritten delivery challan from Jay Kay Associates, a hardware, fastener and cutting-tool dealer in Pune.
List every item line in the Particulars and Qty columns, top to bottom.

Rules:
- A line drawn under an item name (a ditto line) means "same item as above": repeat the item name from the line above and add this line's size.
- Write the item as clean text: correct handwriting spelling (e.g. "deill" -> "Drill") but keep abbreviations and brand short forms exactly as written (YG, T/S, H/T, MS, SS, Tap., Clamp.). Put the size after the name, e.g. "YG T/S Drill 13.5", "Allen Bolt 16x100".
- qty is a number only. A slash in a weight is a decimal point: "28/750 kg" -> 28.75. If a qty was overwritten, use the corrected value. If the qty is written inside the particulars (e.g. "12x65=72") use it and say so in note.
- unit: Nos, No, Kg, Pair, Set, Mtr etc as written, or "" if none.
- Skip lines that are struck through. Ignore the Date, Sign., Rate and Discount columns.
- note: anything doubtful about this line, otherwise "".

Reply with JSON only:
{"lines": [{"sn": 1, "text": "...", "qty": 1, "unit": "No", "note": ""}]}"""

PICK_PROMPT = """You match handwritten challan lines to item codes from the item list of Jay Kay Associates (hardware, fasteners, cutting tools, Pune).
For each line you get candidate items (code | name | unit) found by a search. Choose the one item the line means.

Shorthand used on challans: T/S = Taper Shank, H/T = TVS H/T (high tensile), Clamp. = Clamping, Tap. = Taparia,
"Plated Hex Bolt, N, W" = MS Plated Hex Bolt (bolt with nut and washer, billed in Kg), Allen Bolt without brand = TVS Allen Bolt.
Sizes must match exactly (13.5 is not 13.8; M20X65 is not M20X60). If no candidate fits, return code "".
confidence: "high" if clearly right, "low" if you had to guess (brand or variant not written, colour unclear, etc.).

Past corrections made by the user (challan wording -> code), follow these patterns:
{examples}

Lines and candidates:
{lines}

Reply with JSON only:
{{"picks": [{{"line": 1, "code": "...", "confidence": "high", "why": "short reason"}}]}}"""


def read_api_key():
    k = os.environ.get("ANTHROPIC_API_KEY", "").strip()
    if not k and os.path.exists(API_KEY_FILE):
        with open(API_KEY_FILE, "r", encoding="utf-8") as f:
            k = f.read().strip()
    return k if k.startswith("sk-") else ""


def extract_json(text):
    m = re.search(r"\{.*\}", text, re.S)
    if not m:
        raise ValueError("No JSON in reply:\n" + text[:500])
    return json.loads(m.group(0))


def claude_call(content, max_tokens=4000):
    import anthropic
    key = read_api_key()
    if not key:
        raise RuntimeError("No API key. Put your Anthropic API key in api_key.txt next to this program.")
    client = anthropic.Anthropic(api_key=key)
    msg = client.messages.create(model=MODEL, max_tokens=max_tokens,
                                 messages=[{"role": "user", "content": content}])
    return "".join(b.text for b in msg.content if getattr(b, "type", "") == "text")


def image_block(path):
    from PIL import Image, ImageOps
    im = path if isinstance(path, Image.Image) else Image.open(path)
    im = ImageOps.exif_transpose(im).convert("RGB")
    im.thumbnail((2200, 2200))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=88)
    data = base64.b64encode(buf.getvalue()).decode()
    return {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": data}}


def image_from_clipboard():
    """Picture copied to the clipboard (e.g. WhatsApp 'Copy', screenshot), or a copied image file."""
    from PIL import Image, ImageGrab
    data = ImageGrab.grabclipboard()
    if isinstance(data, Image.Image):
        return data
    if isinstance(data, list):                      # files copied in File Explorer
        for f in data:
            if str(f).lower().endswith((".jpg", ".jpeg", ".png", ".webp", ".bmp")):
                return Image.open(f)
    return None


def read_challan_photo(path):
    reply = claude_call([image_block(path), {"type": "text", "text": READ_PROMPT}])
    lines = extract_json(reply).get("lines", [])
    out = []
    for ln in lines:
        q = ln.get("qty")
        q = parse_qty(q) if not isinstance(q, (int, float)) else float(q)
        out.append({"text": str(ln.get("text", "")).strip(), "qty": q,
                    "unit": str(ln.get("unit", "") or ""), "note": str(ln.get("note", "") or "")})
    return out


def pick_codes(rows, items, learned):
    """rows: list of dicts with text. Fills code/confidence. Uses learned codes first."""
    todo = []
    for r in rows:
        key = norm_text(r["text"])
        if key in learned and items.get(learned[key]):
            r["code"] = items.get(learned[key])[0]
            r["conf"] = "learned"
        else:
            r["cands"] = items.search(r["text"])
            todo.append(r)
    if not todo:
        return
    if not read_api_key():
        for r in todo:                                # no key: best search hit, marked low
            r["code"] = r["cands"][0][0] if r["cands"] else ""
            r["conf"] = "low"
        return
    examples = "\n".join("%s -> %s" % (k, v) for k, v in list(learned.items())[-60:]) or "(none yet)"
    blocks = []
    for i, r in enumerate(todo, 1):
        c = "\n".join("  %s | %s | %s" % x for x in r["cands"]) or "  (no candidates)"
        blocks.append("Line %d: %s (qty %s %s)\n%s" % (i, r["text"], fmt_qty(r["qty"]), r.get("unit", ""), c))
    reply = claude_call([{"type": "text",
                          "text": PICK_PROMPT.format(examples=examples, lines="\n\n".join(blocks))}])
    picks = {int(p.get("line", 0)): p for p in extract_json(reply).get("picks", [])}
    for i, r in enumerate(todo, 1):
        p = picks.get(i, {})
        code = str(p.get("code", "") or "")
        hit = items.get(code) if code else None
        r["code"] = hit[0] if hit else ""
        r["conf"] = p.get("confidence", "low") if hit else "none"
        if p.get("why") and r["conf"] != "high":
            r["note"] = (r.get("note", "") + "  " + p["why"]).strip()


def parse_pasted(text):
    """Lines like 'YG T/S Drill 13.5 - 1 No' or 'item | qty' or 'item<TAB>qty'."""
    rows = []
    for raw in text.splitlines():
        s = raw.strip()
        if not s:
            continue
        s = re.sub(r"^\s*\d+\s*[.)]\s+", "", s)                         # '1. ' numbering
        if "|" in s or "\t" in s:
            parts = [p.strip() for p in re.split(r"[|\t]", s) if p.strip()]
            item, q = parts[0], (parts[1] if len(parts) > 1 else "")
        else:
            m = re.match(r"^(.*?)[\s\-–:=]+(\d+(?:[./]\d+)?)\s*(nos?|no\.?|pcs?|pair|pairs|sets?|kgs?|mtrs?|m|box|pkt|roll|ltr)?\.?\s*$", s, re.I)
            if not m:
                rows.append({"text": s, "qty": None, "unit": "", "note": "qty not found"})
                continue
            item, q = m.group(1), m.group(2) + " " + (m.group(3) or "")
        rows.append({"text": item.strip(" -–:"), "qty": parse_qty(q), "unit": "", "note": ""})
    return rows


# ----------------------------------------------------------------------------------
# Typing into Mark Accounting (Windows)
# ----------------------------------------------------------------------------------
def fg_window():
    """(handle, title) of the window in front. Windows only."""
    user32 = ctypes.windll.user32
    h = user32.GetForegroundWindow()
    n = user32.GetWindowTextLengthW(h)
    buf = ctypes.create_unicode_buffer(n + 1)
    user32.GetWindowTextW(h, buf, n + 1)
    return h, buf.value


def bring_to_front(h):
    user32 = ctypes.windll.user32
    if user32.IsIconic(h):
        user32.ShowWindow(h, 9)          # restore if minimised
    user32.SetForegroundWindow(h)


def window_texts(h):
    """All text inside a window (labels, buttons). Windows only."""
    user32 = ctypes.windll.user32
    texts = []
    proto = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def cb(child, _):
        n = user32.GetWindowTextLengthW(child)
        if n:
            buf = ctypes.create_unicode_buffer(n + 1)
            user32.GetWindowTextW(child, buf, n + 1)
            texts.append(buf.value)
        return True
    user32.EnumChildWindows(h, proto(cb), 0)
    return " ".join(texts)


def focused_control():
    """Handle of the control that has the keyboard focus (0 if unknown). Windows only."""
    class GUITHREADINFO(ctypes.Structure):
        _fields_ = [("cbSize", ctypes.c_ulong), ("flags", ctypes.c_ulong),
                    ("hwndActive", ctypes.c_void_p), ("hwndFocus", ctypes.c_void_p),
                    ("hwndCapture", ctypes.c_void_p), ("hwndMenuOwner", ctypes.c_void_p),
                    ("hwndMoveSize", ctypes.c_void_p), ("hwndCaret", ctypes.c_void_p),
                    ("rcCaret", ctypes.c_long * 4)]
    try:
        gti = GUITHREADINFO(cbSize=ctypes.sizeof(GUITHREADINFO))
        if ctypes.windll.user32.GetGUIThreadInfo(0, ctypes.byref(gti)):
            return gti.hwndFocus or 0
    except Exception:
        pass
    return 0


def is_dialog(h):
    """True for a standard Windows message box (class #32770)."""
    try:
        buf = ctypes.create_unicode_buffer(64)
        ctypes.windll.user32.GetClassNameW(h, buf, 64)
        return buf.value == "#32770"
    except Exception:
        return False


class Typer:
    def __init__(self, log):
        self.log = log

    def run(self, lines, bill_h=None):
        import pyautogui
        pyautogui.FAILSAFE = True
        pyautogui.PAUSE = 0.05
        if bill_h:
            bring_to_front(bill_h)
            time.sleep(0.8)
        main_h, main_title = fg_window()
        if bill_h and main_h != bill_h:
            raise RuntimeError("Could not switch to the bill. Click the Item search bar and press %s instead." % HOTKEY.upper())
        if is_dialog(main_h):
            raise RuntimeError("A Mark Accounting pop-up is open. Close it, click the Item search bar and try again.")
        if main_title.startswith("Challan Typer") or main_title.startswith("Choose item") or main_title.startswith("Paste list"):
            raise RuntimeError("Click the Item search bar in the bill first, then press %s." % HOTKEY.upper())
        self.log("Typing into: %s" % (main_title or "(no title)"))
        item_box = focused_control() if CHECK_FOCUS else 0   # the Item search bar (where you left the cursor)
        for k in KEYS_BEFORE_START:                  # move cursor to the Item Code search bar
            pyautogui.press(k)
            time.sleep(0.2)
        code_box = focused_control() if CHECK_FOCUS else 0
        can_see = bool(item_box and code_box and item_box != code_box)
        col = "code"                                 # which search bar the cursor is in
        for i, (mode, text, qty, rate) in enumerate(lines, 1):
            h, t = fg_window()
            if h != main_h:
                raise RuntimeError("Stopped before line %d: another window came in front (%s)." % (i, t))
            if can_see:
                f = focused_control()
                col = "code" if f == code_box else "name" if f == item_box else col
            if mode != col:                          # switch between Item Code and Item search bars
                pyautogui.press(KEY_CODE_TO_NAME if mode == "name" else KEY_NAME_TO_CODE)
                time.sleep(0.2)
            pyautogui.write(text, interval=TYPE_INTERVAL)
            if mode == "name":
                time.sleep(WAIT_BEFORE_ENTER_NAME)
            pyautogui.press(KEY_AFTER_CODE)
            time.sleep(WAIT_AFTER_CODE)
            self._handle_popup(main_h, i)
            pyautogui.write(qty, interval=TYPE_INTERVAL)
            if rate:                                 # move to Rate and type over the bill's rate
                pyautogui.press(KEY_QTY_TO_RATE)
                time.sleep(0.15)
                pyautogui.write(rate, interval=TYPE_INTERVAL)
            pyautogui.press(KEY_AFTER_QTY)
            time.sleep(WAIT_AFTER_LINE)
            col = "code" if CURSOR_AFTER_LINE == "code" else mode   # Item bar after a name line
            self.log("Line %d typed: %s  qty %s%s" % (i, text, qty, ("  rate " + rate) if rate else ""), done_line=i)

    def _handle_popup(self, main_h, i):
        import pyautogui
        end = time.time() + 0.6
        while time.time() < end:
            h, t = fg_window()
            if h == main_h:
                time.sleep(0.1)
                continue
            if t.strip() == POPUP_TITLE or is_dialog(h):
                inside = window_texts(h)
                if inside.strip() and POPUP_TEXT not in inside.lower() and "repeat" not in inside.lower():
                    raise RuntimeError("Line %d: a different message appeared: %s" % (i, inside[:150] or t))
                pyautogui.press(POPUP_ANSWER_KEY)
                self.log("Line %d: Repeat Last Invoice -> Yes" % i)
                gone = time.time() + 3.0
                while time.time() < gone:
                    time.sleep(0.15)
                    if fg_window()[0] == main_h:
                        time.sleep(0.3)
                        return
                raise RuntimeError("Line %d: the pop-up did not close." % i)
            raise RuntimeError("Line %d: unexpected window '%s'. Check the item code." % (i, t))


# ----------------------------------------------------------------------------------
# Window
# ----------------------------------------------------------------------------------
class App:
    COLS = ("sn", "text", "code", "name", "qty", "rate", "unit", "check")

    def __init__(self, root):
        self.root = root
        root.title("Challan Typer v%s - Jay Kay Associates" % VERSION)
        root.geometry("1150x620")
        root.attributes("-topmost", True)
        self.settings = load_json(SETTINGS_FILE, {})
        self.learned = load_json(LEARNED_FILE, {})
        self.rates = {}
        self.pending_rates = {}                     # typed rates not yet saved (file was open)
        self.items = None
        self.rows = []
        self.q = queue.Queue()
        self.busy = False

        root.minsize(720, 380)
        style = ttk.Style()
        style.configure("Go.TButton", font=("Segoe UI", 11, "bold"), padding=(14, 6))

        # ---- top bar: loading a challan (More menu on the right is packed first, so it never drops off)
        bar = ttk.Frame(root, padding=(6, 6, 6, 2))
        bar.pack(side="top", fill="x")
        more = ttk.Menubutton(bar, text="More")
        menu = tk.Menu(more, tearoff=False)
        menu.add_command(label="Import corrections…", command=self.import_learned)
        menu.add_command(label="Item list…", command=self.choose_item_list)
        more["menu"] = menu
        more.pack(side="right")
        ttk.Button(bar, text="Paste photo (Ctrl+V)", command=self.paste_photo).pack(side="left")
        ttk.Button(bar, text="Open photo…", command=self.open_photo).pack(side="left", padx=(4, 0))
        ttk.Button(bar, text="Paste list…", command=self.paste_list).pack(side="left", padx=(4, 12))
        ttk.Button(bar, text="Add line", command=self.add_line).pack(side="left")
        ttk.Button(bar, text="Delete line(s)", command=self.delete_lines).pack(side="left", padx=(4, 0))
        root.bind("<Control-v>", lambda e: self.paste_photo())
        root.bind("<Control-V>", lambda e: self.paste_photo())

        # ---- bottom bar: packed before the list, so it always stays on screen
        bottom = ttk.Frame(root, padding=(6, 4, 6, 6))
        bottom.pack(side="bottom", fill="x")
        self.type_btn = ttk.Button(bottom, text="▶  Type into bill", style="Go.TButton",
                                   command=lambda: self.start_typing(from_button=True))
        self.type_btn.pack(side="right")
        self.ready = tk.StringVar(value="")
        ttk.Label(bottom, textvariable=self.ready, font=("Segoe UI", 10, "bold")).pack(side="right", padx=10)
        self.status = tk.StringVar(value="Loading item list…")
        ttk.Label(bottom, textvariable=self.status, foreground="#1a4f8b").pack(side="left", fill="x", expand=True)

        # ---- the list, with both scrollbars
        frame = ttk.Frame(root, padding=(6, 0))
        frame.pack(side="top", fill="both", expand=True)
        self.tree = ttk.Treeview(frame, columns=self.COLS, show="headings", selectmode="extended")
        heads = {"sn": ("#", 36, 30), "text": ("Challan says", 220, 140), "code": ("Item Code", 115, 90),
                 "name": ("Item (from list)", 280, 160), "qty": ("Qty", 60, 50), "rate": ("Rate", 70, 55),
                 "unit": ("Unit", 50, 40), "check": ("Check", 260, 160)}
        for c in self.COLS:
            title, width, minw = heads[c]
            self.tree.heading(c, text=title)
            self.tree.column(c, width=width, minwidth=minw, anchor="w", stretch=c in ("name", "check"))
        ysb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        self.tree.tag_configure("bad", background="#ffd6d6")
        self.tree.tag_configure("low", background="#fff2c2")
        self.tree.tag_configure("ok", background="#ffffff")
        self.tree.tag_configure("done", foreground="#888888")
        self.tree.bind("<Double-1>", self.on_double)
        self.tree.bind("<Delete>", lambda e: self.delete_lines())
        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        # ---- show / hide columns (right-click a column heading, or More > Show / hide columns)
        hidden = set(self.settings.get("hidden_columns", []))
        self.col_shown = {c: tk.BooleanVar(value=c not in hidden) for c in self.COLS}
        self.cols_menu = tk.Menu(root, tearoff=False)
        for c in self.COLS:
            self.cols_menu.add_checkbutton(label="# (line no.)" if c == "sn" else heads[c][0],
                                           variable=self.col_shown[c], command=self.apply_columns)
        self.cols_menu.add_separator()
        self.cols_menu.add_command(label="Show all columns", command=self.show_all_columns)
        menu.insert_cascade(0, label="Show / hide columns", menu=self.cols_menu)
        menu.insert_separator(1)
        self.tree.bind("<Button-3>", self.on_right_click)
        self.apply_columns(save=False)

        self.bill_h = None
        root.after(100, self.load_items)
        root.after(150, self.poll)
        root.after(300, self.watch_bill)
        self.setup_hotkey()

    # ---- item list ---------------------------------------------------------------
    def load_items(self, path=None):
        local = os.path.join(HERE, "Product_List.xlsx")
        path = path or (local if os.path.exists(local) else self.settings.get("item_list")) or local
        if not os.path.exists(path):
            messagebox.showinfo("Item list", "Choose your Product_List.xlsx (Item Code / Item / Units).")
            path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
            if not path:
                self.status.set("No item list loaded. Use More > Item list….")
                return
        try:
            self.items = ItemList(path)
        except Exception as e:
            messagebox.showerror("Item list", str(e))
            return
        self.settings["item_list"] = path
        save_json(SETTINGS_FILE, self.settings)
        msg = "%d items loaded from %s." % (len(self.items.items), os.path.basename(path))
        if self.items.problems:
            msg += "  %d codes look damaged by Excel." % len(self.items.problems)
        msg += "  Double-click a cell to change it. Right-click a heading to hide columns."
        self.status.set(msg)
        self.refresh()

    def import_learned(self):
        """Merge a learned_codes.json from another device into this one."""
        p = filedialog.askopenfilename(title="Choose learned_codes.json from another device",
                                       filetypes=[("Learned codes", "*.json")])
        if not p:
            return
        other = load_json(p, None)
        if not isinstance(other, dict):
            return messagebox.showerror("Import corrections", "That file is not a learned_codes.json.")
        latest = load_json(LEARNED_FILE, {})
        new = sum(1 for k in other if k not in latest)
        for k, v in other.items():
            latest.setdefault(k, v)              # keep this device's choice if both have one
        save_json(LEARNED_FILE, latest)
        self.learned = latest
        messagebox.showinfo("Import corrections", "Added %d corrections. Total now: %d." % (new, len(latest)))

    def choose_item_list(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if p:
            self.load_items(p)

    # ---- loading a challan ---------------------------------------------------------
    def paste_photo(self):
        if not self.items:
            return messagebox.showwarning("Item list", "Load the item list first.")
        try:
            img = image_from_clipboard()
        except Exception as e:
            img = None
            self.status.set("Could not read the clipboard: %s" % e)
        if img is None:
            return messagebox.showinfo("Paste photo",
                                       "No picture on the clipboard.\n\nIn WhatsApp, right-click the challan photo and choose Copy, "
                                       "then press Ctrl+V here.")
        img.load()
        self.run_bg("Reading pasted challan photo…", lambda: self._photo_job(img))

    def open_photo(self):
        if not self.items:
            return messagebox.showwarning("Item list", "Load the item list first.")
        p = filedialog.askopenfilename(filetypes=[("Photos", "*.jpg *.jpeg *.png *.webp"), ("All", "*.*")])
        if not p:
            return
        self.run_bg("Reading challan photo…", lambda: self._photo_job(p))

    def _photo_job(self, p):
        rows = read_challan_photo(p)
        self.q.put(("status", "Finding item codes for %d lines…" % len(rows)))
        self.learned = load_json(LEARNED_FILE, self.learned)      # pick up other devices' corrections
        pick_codes(rows, self.items, self.learned)
        self.fill_rates(rows)
        return rows

    def fill_rates(self, rows):
        """Put the saved rate (Rates.xlsx) on each line. Lines with a rate you typed are left alone."""
        try:
            self.rates = load_rates()
        except Exception as e:
            self.q.put(("status", "Could not read Rates.xlsx: %s" % e))
        for code, (rate, item) in self.pending_rates.items():
            self.rates[code.upper()] = {"code": code, "rate": rate, "item": item, "updated": None, "pending": True}
        for r in rows:
            self.set_saved_rate(r)

    def set_saved_rate(self, r):
        if r.get("rate_src") == "user":
            return
        e = self.rates.get(str(r.get("code", "")).strip().upper())
        r["rate"] = e["rate"] if e else None
        r["rate_src"] = "sheet" if e else ""

    def paste_list(self):
        if not self.items:
            return messagebox.showwarning("Item list", "Load the item list first.")
        win = tk.Toplevel(self.root)
        win.title("Paste list: one item per line, qty at the end")
        win.attributes("-topmost", True)
        txt = tk.Text(win, width=70, height=18)
        txt.pack(padx=6, pady=6)

        def go():
            rows = parse_pasted(txt.get("1.0", "end"))
            win.destroy()
            if rows:
                def job():
                    self.learned = load_json(LEARNED_FILE, self.learned)
                    pick_codes(rows, self.items, self.learned)
                    self.fill_rates(rows)
                    return rows
                self.run_bg("Finding item codes…", job)
        ttk.Button(win, text="Use this list", command=go).pack(pady=4)

    def run_bg(self, msg, job):
        if self.busy:
            return
        self.busy = True
        self.status.set(msg)

        def worker():
            try:
                self.q.put(("rows", job()))
            except Exception as e:
                self.q.put(("error", str(e)))
        threading.Thread(target=worker, daemon=True).start()

    # ---- table -------------------------------------------------------------------
    def check_text(self, r):
        hit = self.items.get(r.get("code", "")) if self.items else None
        if not r.get("code"):
            return "bad", "No item code - double-click to choose"
        if not hit:
            return "bad", "Code not in item list"
        if r.get("qty") in (None, ""):
            return "bad", "Qty missing"
        conf = r.get("conf", "")
        note = r.get("note", "")
        if conf in ("low", "none"):
            return "low", ("Please check. " + note).strip()
        unit = (r.get("unit") or "").lower()
        if unit.startswith("kg") and hit[2].lower() != "kg":
            return "low", "Challan says Kg, item is in %s" % hit[2]
        if r.get("rate") is not None and r["rate"] <= 0:
            return "low", "Rate is 0 - check it"
        mode, text, sure, other = self.items.entry(hit[0])
        if not sure:
            return "low", "Check in bill after typing: '%s' may come up first" % other
        if mode == "name":
            note = (note + "  Will type item name").strip()
        if r.get("rate_src") == "user":
            note = (note + "  New rate, will be saved").strip()
        elif r.get("rate_src") == "sheet":
            e = self.rates.get(str(r.get("code", "")).strip().upper(), {})
            if e.get("pending"):
                note = (note + "  Rate waiting to be saved").strip()
            else:
                when = fmt_updated(e.get("updated"))
                note = (note + ("  Rate saved " + when if when else "  Rate from Rates.xlsx")).strip()
        return "ok", note or ("Learned earlier" if conf == "learned" else "")

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        bad = 0
        for i, r in enumerate(self.rows):
            tag, chk = self.check_text(r) if self.items else ("ok", "")
            bad += tag == "bad"
            hit = self.items.get(r.get("code", "")) if self.items else None
            tags = (tag, "done") if r.get("done") else (tag,)
            self.tree.insert("", "end", iid=str(i), tags=tags, values=(
                i + 1, r.get("text", ""), r.get("code", ""), hit[1] if hit else "",
                fmt_qty(r["qty"]) if r.get("qty") is not None else "",
                fmt_qty(r["rate"]) if r.get("rate") is not None else "",
                hit[2] if hit else r.get("unit", ""), chk))
        if not self.rows:
            self.ready.set("")
        elif bad:
            self.ready.set("Fix the %d red line(s) first" % bad)
        else:
            self.ready.set("Ready")
        try:
            self.type_btn.state(["disabled"] if (bad or not self.rows) else ["!disabled"])
        except Exception:
            pass

    def on_select(self, _ev=None):
        """Show the full Check note of the selected line (the column may be cut off)."""
        sel = self.tree.selection()
        if len(sel) == 1 and self.items:
            i = int(sel[0])
            if 0 <= i < len(self.rows):
                r = self.rows[i]
                hit = self.items.get(r.get("code", ""))
                chk = self.check_text(r)[1]
                self.status.set("Line %d: %s%s" % (i + 1, hit[1] if hit else r.get("text", ""),
                                                    ("  —  " + chk) if chk else ""))

    def apply_columns(self, save=True):
        shown = [c for c in self.COLS if self.col_shown[c].get()]
        if not shown:                                # never hide every column
            self.col_shown["code"].set(True)
            shown = ["code"]
        self.tree["displaycolumns"] = shown
        if save:
            self.settings["hidden_columns"] = [c for c in self.COLS if not self.col_shown[c].get()]
            save_json(SETTINGS_FILE, self.settings)

    def show_all_columns(self):
        for v in self.col_shown.values():
            v.set(True)
        self.apply_columns()

    def on_right_click(self, ev):
        if self.tree.identify_region(ev.x, ev.y) == "heading":
            self.cols_menu.tk_popup(ev.x_root, ev.y_root)

    def on_double(self, ev):
        iid = self.tree.identify_row(ev.y)
        col = self.tree.identify_column(ev.x)
        if not iid or not col or col == "#0":
            return
        r = self.rows[int(iid)]
        name = self.tree.column(col, "id")           # works with hidden columns too
        if name == "qty":
            v = simpledialog.askstring("Qty", "Qty for: %s" % r["text"],
                                       initialvalue=fmt_qty(r["qty"]) if r.get("qty") is not None else "",
                                       parent=self.root)
            if v is not None:
                r["qty"] = parse_qty(v)
                self.refresh()
        elif name == "rate":
            hit = self.items.get(r.get("code", "")) if self.items else None
            v = simpledialog.askstring(
                "Rate", "Rate for: %s\n\nLeave blank to keep the rate the bill shows.\n"
                        "A rate you type here is saved for this item (all customers)." % (hit[1] if hit else r["text"]),
                initialvalue=fmt_qty(r["rate"]) if r.get("rate") is not None else "", parent=self.root)
            if v is not None:
                try:
                    rate = parse_rate(v)
                except ValueError:
                    return messagebox.showerror("Rate", "'%s' is not a number." % v)
                if rate is None:
                    r["rate"], r["rate_src"] = None, "blank"     # keep the bill's rate this time
                elif r.get("rate_src") == "sheet" and rate == r.get("rate"):
                    pass
                else:
                    r["rate"], r["rate_src"] = rate, "user"
                self.refresh()
        elif name == "text":
            v = simpledialog.askstring("Challan says", "Wording on the challan:", initialvalue=r["text"], parent=self.root)
            if v is not None:
                r["text"] = v.strip()
                self.refresh()
        else:
            self.pick_dialog(r)

    def pick_dialog(self, r):
        win = tk.Toplevel(self.root)
        win.title("Choose item for: %s" % r["text"])
        win.attributes("-topmost", True)
        win.geometry("720x460")
        var = tk.StringVar()
        ent = ttk.Entry(win, textvariable=var)
        ent.pack(fill="x", padx=6, pady=6)
        lb = tk.Listbox(win, font=("Consolas", 10))
        lb.pack(fill="both", expand=True, padx=6)
        shown = []

        def fill(*_):
            nonlocal shown
            q = var.get().strip()
            shown = self.items.filter(q) if q else (r.get("cands") or self.items.search(r["text"]))
            lb.delete(0, "end")
            for c, n, u in shown:
                lb.insert("end", "%-16s %s  (%s)" % (c, n, u))

        def choose(*_):
            sel = lb.curselection()
            if sel:
                r["code"] = shown[sel[0]][0]
                r["conf"] = "user"
                r["note"] = ""
                self.set_saved_rate(r)
                win.destroy()
                self.refresh()
        var.trace_add("write", fill)
        lb.bind("<Double-1>", choose)
        lb.bind("<Return>", choose)
        ttk.Label(win, text="Type words or a code to search the full list. Double-click to choose.").pack(pady=4)
        fill()
        ent.focus_set()

    def add_line(self):
        self.rows.append({"text": "", "qty": None, "unit": "", "note": "", "code": ""})
        self.refresh()

    def delete_lines(self):
        sel = sorted((int(i) for i in self.tree.selection()), reverse=True)
        for i in sel:
            del self.rows[i]
        self.refresh()

    # ---- typing ------------------------------------------------------------------
    def watch_bill(self):
        """Remember the Sales Invoice window, so 'Type into bill' can go back to it."""
        try:
            h, t = fg_window()
            pid = ctypes.c_ulong()
            ctypes.windll.user32.GetWindowThreadProcessId(h, ctypes.byref(pid))
            if pid.value != os.getpid() and t:
                if BILL_TITLE.lower() in t.lower():
                    self.bill_h = h                     # the Sales Invoice window
                elif "mark" in t.lower() and not self.bill_h:
                    self.bill_h = h                     # Mark Accounting main window
        except Exception:
            pass
        self.root.after(300, self.watch_bill)

    def setup_hotkey(self):
        try:
            import keyboard
            keyboard.add_hotkey(HOTKEY, lambda: self.q.put(("start", None)), suppress=True)
        except Exception as e:
            self.status.set("Hotkey not available (%s). Run as administrator if Mark Accounting is." % e)

    def start_typing(self, from_button=False):
        if self.busy or not self.rows:
            return
        bill_h = None
        if from_button:
            bill_h = self.bill_h
            if not bill_h:
                messagebox.showwarning("Challan Typer", "Open the Sales Invoice in Mark Accounting and put the cursor in the Item search bar first.")
                return
        todo = [r for r in self.rows if not r.get("done")]
        problems = [r for r in todo if self.check_text(r)[0] == "bad"]
        if problems:
            self.root.bell()
            self.status.set("Not typing: fix the red lines first.")
            return
        # remember the user's choices for next time (merged with the shared file)
        latest = load_json(LEARNED_FILE, {})
        for r in todo:
            if r.get("text"):
                latest[norm_text(r["text"])] = r["code"]
        try:
            save_json(LEARNED_FILE, latest)
        except Exception as e:
            self.status.set("Could not save learned codes: %s" % e)
        self.learned = latest
        lines = [self.items.entry(r["code"])[:2] + (fmt_qty(r["qty"]),
                  fmt_qty(r["rate"]) if r.get("rate") is not None else "") for r in todo]
        for r in todo:                              # rates you typed -> Rates.xlsx
            if r.get("rate_src") == "user" and r.get("rate") is not None:
                hit = self.items.get(r["code"])
                self.pending_rates[hit[0]] = (r["rate"], hit[1])
        start_index = self.rows.index(todo[0])
        self.busy = True
        self.status.set("Typing %d lines… (move mouse to top-left corner to stop)" % len(lines))

        def log(msg, done_line=None):
            self.q.put(("log", (msg, None if done_line is None else start_index + done_line - 1)))

        def worker():
            try:
                Typer(log).run(lines, bill_h)
                self.q.put(("typed", len(lines)))
            except Exception as e:
                self.q.put(("error", "Typing stopped: %s" % e))
            finally:
                self.save_pending_rates()
        threading.Thread(target=worker, daemon=True).start()

    def save_pending_rates(self):
        if not self.pending_rates:
            return
        todo = dict(self.pending_rates)
        try:
            save_rates(todo)
            for k in todo:
                self.pending_rates.pop(k, None)
            self.q.put(("rates", "%d rate(s) saved to Rates.xlsx." % len(todo)))
        except Exception as e:
            self.q.put(("rates_failed", str(e)))

    def poll(self):
        try:
            while True:
                kind, data = self.q.get_nowait()
                if kind == "start":
                    self.start_typing()
                elif kind == "status":
                    self.status.set(data)
                elif kind == "rows":
                    self.busy = False
                    self.rows = data
                    self.status.set("%d lines read. Check yellow and red lines." % len(data))
                    self.refresh()
                elif kind == "log":
                    msg, idx = data
                    self.status.set(msg)
                    if idx is not None and 0 <= idx < len(self.rows):
                        self.rows[idx]["done"] = True
                        self.refresh()
                elif kind == "typed":
                    self.busy = False
                    self.status.set("Done: %d lines typed. Now check rates and discounts in the bill." % data)
                elif kind == "rates":
                    self.status.set(self.status.get() + "  " + data)
                elif kind == "rates_failed":
                    messagebox.showwarning("Rates not saved yet", data)
                elif kind == "error":
                    self.busy = False
                    self.status.set(data)
                    messagebox.showerror("Challan Typer", data)
        except queue.Empty:
            pass
        self.root.after(100, self.poll)


def main():
    root = tk.Tk()
    try:
        ttk.Style().theme_use("vista")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
