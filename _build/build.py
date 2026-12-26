"""Builds Dutch_Vocabulary.xlsx, the audio/ folder and the HTML pages from content/*.py.

Run:  python3 _build/build.py              (everything)
      python3 _build/build.py --no-audio   (skip making sound files)
      python3 _build/build.py --no-html
"""
import hashlib
import importlib.util
import math
import os
import re
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "Dutch_Vocabulary.xlsx")
VOICE, RATE = "Xander", 135

# A 🔊 | B de/het | C Dutch | D plural / forms | E how to say | F በአማርኛ | G English | H example | I 🔊
WIDTHS = {"A": 8, "B": 8, "C": 22, "D": 20, "E": 20, "F": 16, "G": 26, "H": 50, "I": 8}
COLS = "ABCDEFGHI"
LAST = "I"
FONT = "Arial"

LEVEL_COLORS = {"A": "2E7D32", "B": "1565C0", "C": "EF6C00", "D": "6A1B9A"}
LEVEL_RANGES = {"A": (1, 12), "B": (13, 24), "C": (25, 32), "D": (33, 99)}
LEVEL_NAMES = {"A": "LEVEL A — Everyday basics (A1)", "B": "LEVEL B — Elementary (A2)",
               "C": "LEVEL C — Intermediate (B1)", "D": "LEVEL D — Advanced (B2)"}
ART_STYLE = {"de": ("1565C0", "FFFFFF"), "het": ("C62828", "FFFFFF"),
             "hebben": ("2E7D32", "FFFFFF"), "zijn": ("EF6C00", "FFFFFF")}
thin = Side(style="thin", color="BDBDBD")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def f(size=11, bold=False, color="212121", italic=False, underline=None):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic, underline=underline)


def fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)


def band(t):
    for lv, (lo, hi) in LEVEL_RANGES.items():
        if lo <= t["num"] <= hi:
            return lv


# ---------------------------------------------------------------- audio
AUDIO_JOBS = {}


def clean_speech(text):
    text = re.sub(r"\(.*?\)", "", text)          # drop English in brackets
    text = text.split("\n")[0]                    # only the Dutch line
    text = re.sub(r"[\u1200-\u139F→]+", " ", text)  # drop fidel and arrows
    text = text.replace("✱", "").replace("…", " ").replace("/", ", ").replace("·", ",")
    text = re.sub(r"\s+", " ", text).strip()
    return re.sub(r"\s+([,.!?])", r"\1", text)


def audio_path(folder, text):
    clean = clean_speech(text)
    slug = re.sub(r"[^a-z0-9]+", "_", clean.lower())[:40].strip("_") or "x"
    h = hashlib.md5(clean.encode()).hexdigest()[:6]
    rel = f"audio/{folder}/{slug}_{h}.m4a"
    AUDIO_JOBS[os.path.join(ROOT, rel)] = clean
    return rel


def make_audio():
    todo = [(p, t) for p, t in AUDIO_JOBS.items() if not os.path.exists(p)]
    print(f"audio: {len(AUDIO_JOBS)} total, {len(todo)} new")

    def run(job):
        p, t = job
        os.makedirs(os.path.dirname(p), exist_ok=True)
        subprocess.run(["say", "-v", VOICE, "-r", str(RATE), "-o", p,
                        "--file-format=m4af", "--data-format=aac", t], check=True)

    with ThreadPoolExecutor(8) as ex:
        list(ex.map(run, todo))


# ---------------------------------------------------------------- writer
class SheetWriter:
    def __init__(self, ws, folder):
        self.ws, self.folder, self.r = ws, folder, 1
        for col, w in WIDTHS.items():
            ws.column_dimensions[col].width = w
        ws.sheet_view.showGridLines = False

    def height(self, text, width_chars, base=15, size=11):
        lines = 0
        for part in str(text).split("\n"):
            n = sum(1.4 if "ሀ" <= ch <= "᎟" else 1 for ch in part)
            lines += max(1, math.ceil(n * (size / 11) / (width_chars * 1.05)))
        return lines * base * (size / 11) + 4

    def merged(self, text, c1="A", c2=LAST, font=None, bg=None, align=WRAP, h=None, border=False):
        ws, r = self.ws, self.r
        if c1 != c2:
            ws.merge_cells(f"{c1}{r}:{c2}{r}")
        cell = ws[f"{c1}{r}"]
        cell.value = text
        cell.font = font or f()
        cell.alignment = align
        cols = COLS[COLS.index(c1):COLS.index(c2) + 1]
        for c in cols:
            if bg:
                ws[f"{c}{r}"].fill = fill(bg)
            if border:
                ws[f"{c}{r}"].border = BORDER
        size = (font.sz if font else 11) or 11
        ws.row_dimensions[r].height = h or self.height(text, sum(WIDTHS[c] for c in cols), size=size)
        return cell

    def gap(self, n=1):
        self.r += n

    def part(self, letter, title):
        self.gap()
        self.merged(f"  PART {letter}   {title}", font=f(14, True, "FFFFFF"), bg=self.level_color,
                    align=Alignment(vertical="center"), h=26)
        self.gap()

    def para(self, item, bg="FFF8E1"):
        kind, text = ("p", item) if isinstance(item, str) else item
        if kind == "h":
            self.merged(text, font=f(12, True, "0D47A1"), bg=bg)
        elif kind == "tip":
            self.merged("💡 " + text, font=f(11, False, "5D4037", italic=True), bg="FFF8E1", border=True)
        elif kind == "key":
            self.merged("⭐ " + text, font=f(11, True, "B71C1C"), bg="FFFFFF", border=True)
        else:
            self.merged(text, font=f(), bg=bg)
        self.gap()

    def header_row(self, cols, bg="37474F"):
        ws, r = self.ws, self.r
        for text, c1, c2 in cols:
            if c1 != c2:
                ws.merge_cells(f"{c1}{r}:{c2}{r}")
            cell = ws[f"{c1}{r}"]
            cell.value = text
            cell.font = f(10, True, "FFFFFF")
            cell.alignment = CENTER
            for c in COLS[COLS.index(c1):COLS.index(c2) + 1]:
                ws[f"{c}{r}"].fill = fill(bg)
                ws[f"{c}{r}"].border = BORDER
        ws.row_dimensions[r].height = 30
        self.gap()

    def data_row(self, cols, bg="FFFFFF", fonts=None, fills=None):
        ws, r = self.ws, self.r
        h = 18
        for i, (text, c1, c2) in enumerate(cols):
            if c1 != c2:
                ws.merge_cells(f"{c1}{r}:{c2}{r}")
            cell = ws[f"{c1}{r}"]
            cell.value = text
            fnt = (fonts or {}).get(i, f())
            cell.font = fnt
            cell.alignment = CENTER if (fills or {}).get(i) else WRAP
            width = 0
            for c in COLS[COLS.index(c1):COLS.index(c2) + 1]:
                ws[f"{c}{r}"].fill = fill((fills or {}).get(i, bg))
                ws[f"{c}{r}"].border = BORDER
                width += WIDTHS[c]
            if text:
                h = max(h, self.height(text, width, size=fnt.sz or 11))
        ws.row_dimensions[r].height = h
        self.gap()
        return r

    def sound(self, ref, text, bg="FFFFFF"):
        cell = self.ws[ref]
        cell.value = "🔊 Play"
        cell.hyperlink = audio_path(self.folder, text)
        cell.font = f(10, True, "1565C0", underline="single")
        cell.alignment = CENTER
        cell.fill = fill(bg)
        cell.border = BORDER


SAY = lambda: f(10, italic=True, color="616161")  # noqa: E731
AMH = lambda: f(11, color="4E342E")  # noqa: E731
WORD = lambda: f(12, True, "1B5E20")  # noqa: E731
ALL_WORDS = []  # for the Woordenlijst: (sort key, dutch, article, english, sheet, speak)
FLASH = {}  # sheet name -> list of flashcards (HTML only)
FLASH_THEMES = range(1, 41)  # themes that get a flashcard deck at the top (all levels)


def card(t, w, kind, tag, word, en, extra, say_, amh, speak):
    if t["num"] in FLASH_THEMES:
        FLASH.setdefault(t["sheet"], []).append(
            {"k": kind, "t": tag, "w": word, "en": en, "x": extra, "s": say_, "f": amh,
             "a": audio_path(w.folder, speak), "say": clean_speech(speak)})


def badge(word):
    bgc, fg = ART_STYLE.get(word, ("ECEFF1", "37474F"))
    return f(11, True, fg), bgc


# ---------------------------------------------------------------- topic sheet
def build_topic(wb, t):
    ws = wb.create_sheet(t["sheet"])
    w = SheetWriter(ws, t["sheet"].replace(" ", "_").replace("&", "and"))
    lvl = band(t)
    w.level_color = LEVEL_COLORS[lvl]
    w.merged(f"{t['num']}.  {t['title']}", font=f(20, True, "FFFFFF"), bg=w.level_color,
             align=Alignment(vertical="center", indent=1), h=40)
    w.gap()
    w.merged(f"Level {lvl} ({t['cefr']})   ·   {t['subtitle']}", c1="A", c2="G", font=f(11, italic=True, color="424242"))
    back = ws[f"H{w.r}"]
    back.value = "◀ Contents"
    back.hyperlink = "#'Contents'!A1"
    back.font = f(10, True, "1565C0", underline="single")
    back.alignment = Alignment(horizontal="right")
    w.gap()
    for p in t.get("intro", []):
        w.para(p, "FFFFFF")

    letters = iter("ABCDEFG")

    # ---------- nouns
    if t.get("nouns"):
        w.part(next(letters), "NOUNS — learn every word WITH de or het")
        w.header_row([("🔊 word", "A", "A"), ("de / het", "B", "B"), ("Dutch", "C", "C"), ("Plural", "D", "D"),
                      ("How to say it", "E", "E"), ("በአማርኛ ፊደል", "F", "F"), ("English", "G", "G"),
                      ("Example sentence (English)", "H", "H"), ("🔊 example", "I", "I")], bg="1565C0")
        for i, n in enumerate(t["nouns"]):
            art, word, plural, say_, amh, en, ex = n
            bg = "FFFFFF" if i % 2 else "F5F9FF"
            bf, bc = badge(art)
            r = w.data_row([("", "A", "A"), (art, "B", "B"), (word, "C", "C"), (plural, "D", "D"), (say_, "E", "E"),
                            (amh, "F", "F"), (en, "G", "G"), (ex, "H", "H"), ("", "I", "I")], bg=bg,
                           fonts={1: bf, 2: WORD(), 3: f(10, color="424242"), 4: SAY(), 5: AMH()}, fills={1: bc})
            speak = f"{art} {word}" if art in ("de", "het") else word
            w.sound(f"A{r}", speak, bg)
            if ex:
                w.sound(f"I{r}", ex, bg)
            ALL_WORDS.append((word.lower(), word, art, en, t["sheet"], speak))
            card(t, w, "noun", art, word, en, f"plural: {plural}" if plural and plural != "—" else "", say_, amh, speak)

    # ---------- verbs
    if t.get("verbs"):
        w.part(next(letters), "VERBS — infinitive · past · perfect (with hebben or zijn)")
        w.header_row([("🔊 forms", "A", "A"), ("hebben / zijn", "B", "B"), ("Infinitive", "C", "C"),
                      ("Past · Past participle", "D", "D"), ("How to say it", "E", "E"), ("በአማርኛ ፊደል", "F", "F"),
                      ("English", "G", "G"), ("Example sentence (English)", "H", "H"), ("🔊 example", "I", "I")],
                     bg="2E7D32")
        for i, v in enumerate(t["verbs"]):
            aux, inf, forms, say_, amh, en, ex = v
            bg = "FFFFFF" if i % 2 else "F1F8E9"
            bf, bc = badge(aux)
            r = w.data_row([("", "A", "A"), (aux, "B", "B"), (inf, "C", "C"), (forms, "D", "D"), (say_, "E", "E"),
                            (amh, "F", "F"), (en, "G", "G"), (ex, "H", "H"), ("", "I", "I")], bg=bg,
                           fonts={1: f(9, True, "FFFFFF"), 2: WORD(), 3: f(10, color="424242"), 4: SAY(), 5: AMH()},
                           fills={1: bc})
            w.sound(f"A{r}", f"{inf}, {forms}", bg)
            if ex:
                w.sound(f"I{r}", ex, bg)
            ALL_WORDS.append((inf.lower(), inf, "verb", en, t["sheet"], f"{inf}, {forms}"))
            card(t, w, "verb", aux, inf, en, forms, say_, amh, f"{inf}, {forms}")

    # ---------- other words
    if t.get("words"):
        w.part(next(letters), "ADJECTIVES & OTHER WORDS")
        w.header_row([("🔊 word", "A", "A"), ("Type", "B", "B"), ("Dutch", "C", "C"), ("Opposite / forms", "D", "D"),
                      ("How to say it", "E", "E"), ("በአማርኛ ፊደል", "F", "F"), ("English", "G", "G"),
                      ("Example sentence (English)", "H", "H"), ("🔊 example", "I", "I")], bg="6A1B9A")
        for i, x in enumerate(t["words"]):
            typ, word, other, say_, amh, en, ex = x
            bg = "FFFFFF" if i % 2 else "FAF5FC"
            r = w.data_row([("", "A", "A"), (typ, "B", "B"), (word, "C", "C"), (other, "D", "D"), (say_, "E", "E"),
                            (amh, "F", "F"), (en, "G", "G"), (ex, "H", "H"), ("", "I", "I")], bg=bg,
                           fonts={1: f(9, color="6A1B9A"), 2: WORD(), 3: f(10, color="424242"), 4: SAY(), 5: AMH()})
            w.sound(f"A{r}", word, bg)
            if ex:
                w.sound(f"I{r}", ex, bg)
            ALL_WORDS.append((word.lower(), word, typ, en, t["sheet"], word))
            card(t, w, "word", typ, word, en, other, say_, amh, word)

    # ---------- phrases
    if t.get("phrases"):
        w.part(next(letters), "USEFUL PHRASES — say them out loud")
        w.header_row([("🔊", "A", "A"), ("Dutch", "B", "D"), ("How to say it", "E", "E"), ("በአማርኛ ፊደል", "F", "F"),
                      ("English", "G", "H"), ("", "I", "I")], bg="00838F")
        for i, (nl, say_, amh, en) in enumerate(t["phrases"]):
            bg = "FFFFFF" if i % 2 else "E0F7FA"
            r = w.data_row([("", "A", "A"), (nl, "B", "D"), (say_, "E", "E"), (amh, "F", "F"), (en, "G", "H"),
                            ("", "I", "I")], bg=bg, fonts={1: WORD(), 2: SAY(), 3: AMH()})
            w.sound(f"A{r}", nl, bg)
            card(t, w, "phrase", "", nl, en, "", say_, amh, nl)

    # ---------- tips
    if t.get("tips"):
        w.part(next(letters), "MEMORY TIPS")
        for p in t["tips"]:
            w.para(p)

    # ---------- practice
    w.part(next(letters), "PRACTICE — cover the answer column, try, then check")
    w.header_row([("#", "A", "A"), ("Exercise", "B", "F"), ("Answer (cover it!)", "G", "I")], bg="F9A825")
    for i, (q, a) in enumerate(t["practice"], 1):
        w.data_row([(str(i), "A", "A"), (q, "B", "F"), (a, "G", "I")], bg="FFFFFF" if i % 2 else "FFFDE7",
                   fonts={0: f(11, True), 2: f(11, True, "2E7D32")})
    w.gap()
    w.merged("◀ Back to Contents", c1="A", c2="D", font=f(11, True, "1565C0", underline="single"), h=20)
    ws[f"A{w.r}"].hyperlink = "#'Contents'!A1"
    ws.freeze_panes = "A3"
    ws.sheet_properties.tabColor = LEVEL_COLORS[lvl]
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ---------------------------------------------------------------- front sheets
def simple_table(w, tb):
    """tb: headers, spans [(c1,c2)...], rows, optional speak_col, badge_col"""
    w.header_row([(h_, s, e) for h_, (s, e) in zip(tb["headers"], tb["spans"])])
    for i, row in enumerate(tb["rows"]):
        bg = "FFFFFF" if i % 2 else "F5F5F5"
        fonts, fills = {0: f(11, True)}, {}
        bc = tb.get("badge_col")
        if bc is not None and row[bc] in ART_STYLE:
            fonts[bc], fills[bc] = badge(row[bc])
        r = w.data_row([(v, s, e) for v, (s, e) in zip(row, tb["spans"])], bg=bg, fonts=fonts, fills=fills)
        sc = tb.get("speak_col")
        if sc is not None and row[sc]:
            w.sound(f"A{r}", row[sc], bg)


def build_start(wb, start):
    ws = wb.active
    ws.title = "Start Here"
    w = SheetWriter(ws, "Start_Here")
    w.level_color = "263238"
    w.merged(start["title"], font=f(22, True, "FFFFFF"), bg="263238", align=Alignment(vertical="center", indent=1), h=44)
    w.gap()
    c = w.merged("▶ Go to the Contents (list of all themes)", c1="A", c2="E", font=f(12, True, "1565C0", underline="single"), h=22)
    c.hyperlink = "#'Contents'!A1"
    w.gap()
    c = w.merged("▶ Woordenlijst — all words from A to Z", c1="A", c2="E", font=f(12, True, "1565C0", underline="single"), h=22)
    c.hyperlink = "#'Woordenlijst'!A1"
    w.gap()
    for sec in start["sections"]:
        w.gap()
        w.merged("  " + sec["title"], font=f(14, True, "FFFFFF"), bg="455A64", align=Alignment(vertical="center"), h=26)
        w.gap()
        for p in sec.get("paras", []):
            w.para(p, "ECEFF1")
        for tb in sec.get("tables", []):
            if tb.get("title"):
                w.merged(tb["title"], font=f(12, True, "0D47A1"))
                w.gap()
            simple_table(w, tb)
            w.gap()
    ws.sheet_properties.tabColor = "263238"


def build_contents(wb, topics):
    ws = wb.create_sheet("Contents", 1)
    w = SheetWriter(ws, "Contents")
    w.level_color = "263238"
    w.merged("CONTENTS — click a theme to open it", font=f(20, True, "FFFFFF"), bg="263238",
             align=Alignment(vertical="center", indent=1), h=40)
    w.gap(2)
    c = w.merged("▶ Woordenlijst — every word from A to Z", c1="A", c2="E", font=f(12, True, "1565C0", underline="single"), h=22)
    c.hyperlink = "#'Woordenlijst'!A1"
    w.gap()
    cur = None
    for t in topics:
        lv = band(t)
        if lv != cur:
            cur = lv
            w.gap()
            w.merged("  " + LEVEL_NAMES[lv], font=f(14, True, "FFFFFF"), bg=LEVEL_COLORS[lv], align=Alignment(vertical="center"), h=26)
            w.gap()
            w.header_row([("#  Theme (click)", "A", "D"), ("What you will learn", "E", "H"), ("Words", "I", "I")])
        n = len(t.get("nouns", [])) + len(t.get("verbs", [])) + len(t.get("words", []))
        w.data_row([(f"{t['num']}.  {t['title']}", "A", "D"), (t["subtitle"], "E", "H"), (str(n), "I", "I")],
                   fonts={0: f(11, True, "1565C0", underline="single")})
        ws[f"A{w.r - 1}"].hyperlink = f"#'{t['sheet']}'!A1"
    w.gap()
    total = len(ALL_WORDS)
    done = max(t["num"] for t in topics) >= 40
    w.merged((f"{total} words in 40 themes. All levels are complete — veel succes!" if done
             else f"{total} words so far. More levels will be added to this same workbook as they are finished."),
             font=f(10, italic=True, color="757575"))
    ws.sheet_properties.tabColor = "263238"


def build_index(wb):
    ws = wb.create_sheet("Woordenlijst", 2)
    w = SheetWriter(ws, "Woordenlijst")
    w.level_color = "263238"
    w.merged("WOORDENLIJST — every word from A to Z (click the theme to jump there)", font=f(18, True, "FFFFFF"),
             bg="263238", align=Alignment(vertical="center", indent=1), h=36)
    w.gap(2)
    w.header_row([("🔊", "A", "A"), ("de / het", "B", "B"), ("Dutch", "C", "D"), ("English", "E", "G"), ("Theme", "H", "I")])
    seen = set()
    letter = None
    for key, word, art, en, sheet, speak in sorted(ALL_WORDS, key=lambda x: (x[0].lstrip("'"), x[2])):
        if (word, art, en) in seen:
            continue
        seen.add((word, art, en))
        first = key.lstrip("'")[:1].upper()
        if first != letter:
            letter = first
            w.merged(f"  {letter}", font=f(13, True, "FFFFFF"), bg="607D8B", h=20)
            w.gap()
        bg = "FFFFFF"
        fonts, fills = {1: f(9, color="6A1B9A"), 2: f(11, True, "1B5E20"), 4: f(10, True, "1565C0", underline="single")}, {}
        if art in ART_STYLE and art in ("de", "het"):
            fonts[1], fills[1] = badge(art)
        r = w.data_row([("", "A", "A"), (art, "B", "B"), (word, "C", "D"), (en, "E", "G"), (sheet, "H", "I")],
                       bg=bg, fonts=fonts, fills=fills)
        w.sound(f"A{r}", speak, bg)
        ws[f"H{r}"].hyperlink = f"#'{sheet}'!A1"
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = "263238"


# ---------------------------------------------------------------- main
def load_content():
    topics, start = [], None
    cdir = os.path.join(HERE, "content")
    for name in sorted(os.listdir(cdir)):
        if not name.endswith(".py"):
            continue
        spec = importlib.util.spec_from_file_location(name[:-3], os.path.join(cdir, name))
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        topics += getattr(mod, "TOPICS", [])
        start = getattr(mod, "START", start)
    topics.sort(key=lambda t: t["num"])
    return start, topics


def main():
    start, topics = load_content()
    wb = Workbook()
    build_start(wb, start)
    for t in topics:
        assert len(t["sheet"]) <= 31, t["sheet"]
        build_topic(wb, t)
    build_contents(wb, topics)
    build_index(wb)
    wb.save(OUT)
    print(f"saved {OUT} with {len(wb.sheetnames)} sheets, {len(ALL_WORDS)} word entries")
    if "--no-audio" not in sys.argv:
        make_audio()
    if "--no-html" not in sys.argv:
        sys.path.insert(0, HERE)
        import to_html
        to_html.export(audio_text={os.path.relpath(p, ROOT): t for p, t in AUDIO_JOBS.items()}, flashcards=FLASH)


if __name__ == "__main__":
    main()
