"""xGenDoc - a small Word-like editor for .docx files.

Open, edit and save Microsoft Word (.docx) documents without Word installed.

Supported editing: text, bold / italic / underline, font size, paragraph
styles (Normal, Title, Headings, lists, Quote), alignment, table cell text.
Pictures, charts, equations, fields (e.g. table of contents), headers and
footers are kept unchanged when saving.

Run:  python xgendoc.py [file.docx]
Needs: pip install python-docx
"""
import base64
import copy
import html as htmllib
import io
import tempfile
import os
import re
import sys
import urllib.parse
import urllib.request
from html.parser import HTMLParser

try:
    from PIL import Image, ImageGrab, ImageTk   # pictures (pip install pillow)
except ImportError:
    Image = ImageGrab = ImageTk = None
import tkinter as tk
from tkinter import ttk, colorchooser, filedialog, messagebox, simpledialog, font as tkfont

try:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
    from docx.oxml import OxmlElement
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor
    from docx.table import Table
    from docx.text.paragraph import Paragraph
except ImportError:  # pragma: no cover
    _r = tk.Tk()
    _r.withdraw()
    messagebox.showerror("xGenDoc", "The 'python-docx' package is missing.\n\n"
                         "Open a command prompt and run:\n    pip install python-docx")
    sys.exit(1)

APP = "xGenDoc"
LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Futuristic X Gen Logo.png")
BASE_FAMILY = "Calibri"
LINEBREAK = "↵"  # shown for a manual line break (Shift+Enter)
STYLE_CHOICES = ["Normal", "Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3",
                 "List Bullet", "List Number", "Quote"]
SIZES = ["8", "9", "10", "10.5", "11", "12", "14", "16", "18", "20", "24", "28", "36", "48", "72"]
ALIGN_NAMES = {WD_ALIGN_PARAGRAPH.LEFT: "left", WD_ALIGN_PARAGRAPH.CENTER: "center",
               WD_ALIGN_PARAGRAPH.RIGHT: "right", WD_ALIGN_PARAGRAPH.JUSTIFY: "justify"}
NAME_TO_ALIGN = {v: k for k, v in ALIGN_NAMES.items()}
# Elements we cannot edit safely: the whole paragraph is kept exactly as it was.
OBJECT_TAGS = {"drawing", "pict", "object", "oMath", "oMathPara", "fldChar", "fldSimple",
               "instrText", "footnoteReference", "endnoteReference", "sdt", "txbxContent",
               "AlternateContent"}
RUN_FORMAT_TAGS = {"b", "bCs", "i", "iCs", "sz", "szCs"}
BULLET_GLYPHS = ["•", "◦", "▪"]           # level 1, 2, 3 (then repeat)
NEW_NUM_FORMATS = ["decimal", "lowerLetter", "lowerRoman"]  # 1.  a.  i.  (then repeat)
INDENT_PX = 36      # on-screen width of one indent step (Word: 0.5 inch)
LIST_PX = 30        # on-screen indent per list level
DEFAULT_INFO = {"pPr": None, "style": "Normal", "align": None, "list": None, "level": 0,
                "num_id": None, "indent": 0}


HEADING_TAGS = {"h1": "Heading 1", "h2": "Heading 2", "h3": "Heading 3"}
BLOCK_TAGS = {"p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "li", "blockquote", "pre", "tr",
              "section", "article", "header", "footer", "dd", "dt", "ul", "ol", "table", "figure",
              "figcaption", "address", "main", "nav", "aside", "form", "fieldset", "hr", "caption",
              "dl", "tbody", "thead"}
SKIP_TAGS = {"script", "style", "head", "title", "noscript", "template", "svg"}
VOID_TAGS = {"br", "img", "hr", "input", "meta", "link", "wbr", "col", "area", "source"}


class HtmlToBlocks(HTMLParser):
    """Turn clipboard HTML into paragraphs: [{style, list, level, indent, align, runs}].

    Each run is (text, bold, italic, underline).
    """

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.blocks = []
        self.stack = []          # (tag, state dict)
        self.skip = 0
        self.lists = []          # "ul" / "ol"
        self.items = []          # [kind, level, used] for open <li>
        self.quote = 0
        self.pre = 0
        self.cur = None
        self.tbl_depth = 0       # >0 while inside a <table>
        self.table = None        # {"rows": [[cell, ...], ...]} of the outermost table
        self.cell = None         # {"runs": [], "cs": n, "rs": n, "th": bool}

    def state(self):
        return self.stack[-1][1] if self.stack else {"b": False, "i": False, "u": False,
                                                      "style": "Normal", "align": None}

    def context(self):
        st = self.state()
        props = {"style": st["style"], "list": None, "level": 0, "indent": self.quote, "align": st["align"]}
        if self.items:
            item = self.items[-1]
            if not item[2]:
                props.update({"list": item[0], "level": item[1]})
                item[2] = True
            else:                       # 2nd paragraph inside the same list item
                props["indent"] = item[1] + 1
        return props

    def flush(self):
        if self.cur and self.cur["runs"]:
            runs = self.cur["runs"]
            runs[-1] = (runs[-1][0].rstrip(" "),) + runs[-1][1:]
            if any(r[0].strip() for r in runs):
                self.blocks.append(self.cur)
        self.cur = None

    def handle_starttag(self, tag, attrs):
        if tag in SKIP_TAGS:
            self.skip += 1
            return
        if tag in ("tr", "td", "th") and self.tbl_depth == 0:
            self.flush()                       # cells without a <table> around them
            self.table = {"rows": []}
            self.tbl_depth = 1
        if tag == "table":
            if self.tbl_depth == 0:
                self.flush()
                self.table = {"rows": []}
            else:
                self.cell_space()          # a table inside a cell is flattened to text
            self.tbl_depth += 1
            return
        if self.tbl_depth:
            self.table_tag(tag, attrs)
            if tag in VOID_TAGS:
                return
            self.push_format(tag, attrs)
            return
        if tag == "br":
            self.flush()
            return
        if tag == "img":
            a = dict(attrs)
            src = a.get("src") or ""
            lazy = a.get("data-src") or a.get("data-original") or ""
            if lazy and (not src or src.startswith("data:")):
                src = lazy
            if not src and a.get("srcset"):
                src = a["srcset"].split(",")[0].strip().split(" ")[0]
            if src:
                self.flush()
                self.blocks.append({"image": src, "alt": a.get("alt") or ""})
            return
        if tag in BLOCK_TAGS:
            self.flush()
        if tag in ("ul", "ol"):
            self.lists.append(tag)
        elif tag == "li":
            kind = "number" if self.lists and self.lists[-1] == "ol" else "bullet"
            self.items.append([kind, max(0, len(self.lists) - 1), False])
        elif tag == "blockquote":
            self.quote += 1
        elif tag == "pre":
            self.pre += 1
        if tag in VOID_TAGS:
            return
        self.push_format(tag, attrs)

    # --- tables -------------------------------------------------------------
    def cell_space(self):
        """Separate pieces of text inside one table cell (paragraphs, line breaks)."""
        if self.cell and self.cell["runs"] and not self.cell["runs"][-1][0].endswith(" "):
            st = self.state()
            self.cell["runs"].append((" ", st["b"], st["i"], st["u"]))

    def table_tag(self, tag, attrs):
        if self.tbl_depth > 1:              # nested table: only keep its words apart
            if tag in ("td", "th", "tr", "br", "p", "div", "li"):
                self.cell_space()
            return
        rows = self.table["rows"]
        if tag == "tr":
            rows.append([])
            self.cell = None
        elif tag in ("td", "th"):
            if not rows:
                rows.append([])
            a = dict(attrs)

            def num(v):
                try:
                    return max(1, min(63, int(str(v).strip() or 1)))
                except ValueError:
                    return 1
            self.cell = {"runs": [], "cs": num(a.get("colspan", 1)), "rs": num(a.get("rowspan", 1)),
                         "th": tag == "th"}
            rows[-1].append(self.cell)
        elif tag in ("br", "p", "div", "li", "h1", "h2", "h3", "h4", "h5", "h6"):
            self.cell_space()

    def end_table(self):
        rows = [r for r in self.table["rows"] if r]
        for row in rows:
            for cell in row:
                runs = [r for r in cell["runs"] if r[0]]
                if runs:
                    runs[0] = (runs[0][0].lstrip(),) + runs[0][1:]
                    runs[-1] = (runs[-1][0].rstrip(),) + runs[-1][1:]
                cell["runs"] = [r for r in runs if r[0]]
        if rows and any(c["runs"] for row in rows for c in row):
            self.blocks.append({"table": rows})
        self.table = self.cell = None

    def push_format(self, tag, attrs):
        st = dict(self.state())
        if tag in ("b", "strong", "th"):
            st["b"] = True
        elif tag in ("i", "em", "cite", "var"):
            st["i"] = True
        elif tag in ("u", "ins"):
            st["u"] = True
        elif tag in HEADING_TAGS:
            st["style"] = HEADING_TAGS[tag]
        elif tag in ("h4", "h5", "h6"):
            st["b"] = True
        css = (dict(attrs).get("style") or "").lower()
        if css:
            m = re.search(r"font-weight\s*:\s*([a-z0-9]+)", css)
            if m:
                w = m.group(1)
                st["b"] = w in ("bold", "bolder") or (w.isdigit() and int(w) >= 600)
            m = re.search(r"font-style\s*:\s*([a-z]+)", css)
            if m:
                st["i"] = m.group(1) in ("italic", "oblique")
            if re.search(r"text-decoration[a-z-]*\s*:[^;]*underline", css):
                st["u"] = True
            m = re.search(r"text-align\s*:\s*([a-z]+)", css)
            if m and tag in BLOCK_TAGS:
                st["align"] = {"center": "center", "right": "right", "justify": "justify"}.get(m.group(1))
        al = (dict(attrs).get("align") or "").lower()
        if al in ("center", "right", "justify") and tag in BLOCK_TAGS:
            st["align"] = al
        self.stack.append((tag, st))

    def handle_endtag(self, tag):
        if tag in SKIP_TAGS:
            self.skip = max(0, self.skip - 1)
            return
        if tag == "table" and self.tbl_depth:
            self.tbl_depth -= 1
            if self.tbl_depth == 0:
                self.end_table()
        elif self.tbl_depth:
            if tag in ("td", "th") and self.tbl_depth == 1:
                self.cell = None
        elif tag in BLOCK_TAGS:
            self.flush()
        if self.tbl_depth:
            pass
        elif tag in ("ul", "ol") and self.lists:
            self.lists.pop()
        elif tag == "li" and self.items:
            self.items.pop()
        elif tag == "blockquote":
            self.quote = max(0, self.quote - 1)
        elif tag == "pre":
            self.pre = max(0, self.pre - 1)
        if any(t == tag for t, _ in self.stack):
            while self.stack:
                if self.stack.pop()[0] == tag:
                    break

    def add_text(self, text, raw=False):
        if self.tbl_depth:
            if self.cell is not None:
                st = self.state()
                self.cell["runs"].append((text, st["b"] or self.cell["th"], st["i"], st["u"]))
            return
        if self.cur is None:
            self.cur = dict(self.context(), runs=[])
        st = self.state()
        self.cur["runs"].append((text, st["b"], st["i"], st["u"]))

    def handle_data(self, data):
        if self.skip:
            return
        if self.pre:
            lines = data.split("\n")
            for n, line in enumerate(lines):
                if n:
                    self.flush()
                if line:
                    self.add_text(line)
            return
        text = re.sub(r"\s+", " ", data)
        if self.tbl_depth:
            if self.cell is None:
                return
            if not self.cell["runs"] or self.cell["runs"][-1][0].endswith(" "):
                text = text.lstrip(" ")
            if text:
                self.add_text(text)
            return
        if self.cur is None or not self.cur["runs"] or self.cur["runs"][-1][0].endswith((" ", "\t")):
            text = text.lstrip(" ")
        if text:
            self.add_text(text)

    def close(self):
        super().close()
        if self.tbl_depth and self.table:   # fragment cut off inside a table
            self.tbl_depth = 0
            self.end_table()
        self.flush()
        return self.blocks


def get_clipboard_html():
    """Read the 'HTML Format' clipboard entry that browsers put there (Windows only)."""
    if sys.platform != "win32":
        return None
    import ctypes
    from ctypes import wintypes
    user32, kernel32 = ctypes.windll.user32, ctypes.windll.kernel32
    user32.RegisterClipboardFormatW.restype = wintypes.UINT
    user32.GetClipboardData.restype = ctypes.c_void_p
    user32.GetClipboardData.argtypes = [wintypes.UINT]
    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.IsClipboardFormatAvailable.argtypes = [wintypes.UINT]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalSize.restype = ctypes.c_size_t
    kernel32.GlobalSize.argtypes = [ctypes.c_void_p]
    fmt = user32.RegisterClipboardFormatW("HTML Format")
    if not user32.IsClipboardFormatAvailable(fmt) or not user32.OpenClipboard(None):
        return None
    try:
        h = user32.GetClipboardData(fmt)
        if not h:
            return None
        ptr = kernel32.GlobalLock(h)
        if not ptr:
            return None
        try:
            raw = ctypes.string_at(ptr, kernel32.GlobalSize(h))
        finally:
            kernel32.GlobalUnlock(h)
    finally:
        user32.CloseClipboard()
    raw = raw.split(b"\x00", 1)[0]
    # Use the whole HTML (not just the fragment): browsers put the ancestors of the
    # selection there, e.g. the <table> around a few selected cells.
    s = re.search(rb"StartHTML:(\d+)", raw)
    e = re.search(rb"EndHTML:(\d+)", raw)
    if not (s and e and int(s.group(1)) > 0):
        s = re.search(rb"StartFragment:(\d+)", raw)
        e = re.search(rb"EndFragment:(\d+)", raw)
    src = re.search(rb"SourceURL:([^\r\n]+)", raw)
    if s and e:
        frag = raw[int(s.group(1)):int(e.group(1))]
    else:
        frag = raw[raw.find(b"<"):] if b"<" in raw else raw
    source = src.group(1).decode("utf-8", errors="replace").strip() if src else None
    return frag.decode("utf-8", errors="replace"), source


def fetch_image(url, base=None):
    """Bytes of a picture referenced by a web page (data: URI, http(s) or file URL)."""
    if url.startswith("data:"):
        header, _, data = url.partition(",")
        if ";base64" in header:
            return base64.b64decode(data)
        return urllib.parse.unquote_to_bytes(data)
    full = urllib.parse.urljoin(base, url) if base else url
    if urllib.parse.urlparse(full).scheme not in ("http", "https", "file"):
        return None
    req = urllib.request.Request(full, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"})
    with urllib.request.urlopen(req, timeout=10) as resp:
        return resp.read(30 * 1024 * 1024)


def prepare_image(data):
    """(bytes Word can store, PIL image) - or None for unusable / tiny tracking images."""
    if Image is None or not data:
        return None
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception:
        return None
    if img.width < 8 or img.height < 8:
        return None
    if img.format in ("JPEG", "PNG", "GIF", "BMP"):
        return data, img
    buf = io.BytesIO()
    out = img if img.mode in ("RGB", "RGBA", "L", "LA", "P") else img.convert("RGBA")
    out.save(buf, "PNG")
    return buf.getvalue(), img


def roman(n):
    out = ""
    for v, s in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                 (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        while n >= v:
            out += s
            n -= v
    return out


def letters(n):
    out = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        out = chr(97 + r) + out
    return out


def format_number(n, fmt):
    if fmt == "lowerLetter":
        return letters(n)
    if fmt == "upperLetter":
        return letters(n).upper()
    if fmt == "lowerRoman":
        return roman(n)
    if fmt == "upperRoman":
        return roman(n).upper()
    if fmt == "decimalZero":
        return f"{n:02d}"
    return str(n)


def local(tag):
    return tag.split("}")[-1] if isinstance(tag, str) else ""


def has_object(el):
    for e in el.iter():
        name = local(e.tag)
        if name in OBJECT_TAGS:
            return True
        if name == "br" and e.get(qn("w:type")) in ("page", "column"):
            return True
    return False


def plain_text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def is_char_tag(t):
    return t in ("b", "i", "u", "restyled") or t.startswith(("sz_", "rpr_", "fg_", "hl_"))


# Word's highlighter colors (WD_COLOR_INDEX member name -> screen color)
HIGHLIGHTS = [("YELLOW", "#FFFF00", "Yellow"), ("BRIGHT_GREEN", "#00FF00", "Bright green"),
              ("TURQUOISE", "#00FFFF", "Turquoise"), ("PINK", "#FF00FF", "Pink"),
              ("BLUE", "#0000FF", "Blue"), ("RED", "#FF0000", "Red"),
              ("DARK_BLUE", "#000080", "Dark blue"), ("TEAL", "#008080", "Teal"),
              ("GREEN", "#008000", "Green"), ("VIOLET", "#800080", "Violet"),
              ("DARK_RED", "#800000", "Dark red"), ("DARK_YELLOW", "#808000", "Dark yellow"),
              ("GRAY_50", "#808080", "Gray 50%"), ("GRAY_25", "#C0C0C0", "Gray 25%"),
              ("BLACK", "#000000", "Black")]
HL_COLORS = {k: c for k, c, _n in HIGHLIGHTS}


def is_para_tag(t):
    return t.startswith(("para_", "ps_", "al_", "ind_"))


class XGenDoc:
    def __init__(self, root, path=None):
        self.root = root
        self.doc = None
        self.path = None
        self.dirty = False
        self.pending = None
        self.fonts = {}
        self.internal_clip = None
        self._reset_state()
        self._build_ui()
        if path:
            self.open_path(path)
        else:
            self.new_doc(confirm=False)

    # ------------------------------------------------------------------ setup
    def _reset_state(self):
        self.para_info = {}     # id -> {"pPr", "style", "align", "style_changed", "align_changed"}
        self.rpr_info = {}      # id -> (rPr copy, bold, italic, underline, half-points)
        self.kept = {}          # embedded widget name -> original XML element
        self.kept_widgets = []
        self.cell_edits = []    # [cell, StringVar, original text]
        self.next_id = 0
        self.eff_cache = {}
        self.lvl_cache = {}
        self.default_hs = 22
        self.bullet_num = None   # numId we created for bullet lists
        self.block_nums = {}     # numbered-list block index -> numId we created
        self.abs_ids = {}        # "bullet"/"number" -> abstractNumId we created

    def _new_id(self):
        self.next_id += 1
        return self.next_id

    def _build_ui(self):
        r = self.root
        r.geometry("1280x820")
        r.protocol("WM_DELETE_WINDOW", self.exit_app)

        menubar = tk.Menu(r)
        fm = tk.Menu(menubar, tearoff=0)
        fm.add_command(label="New", accelerator="Ctrl+N", command=self.new_doc)
        fm.add_command(label="Open...", accelerator="Ctrl+O", command=self.open_doc)
        fm.add_command(label="Save", accelerator="Ctrl+S", command=self.save)
        fm.add_command(label="Save As...", accelerator="Ctrl+Shift+S", command=self.save_as)
        fm.add_separator()
        fm.add_command(label="Print...", accelerator="Ctrl+P", command=self.print_doc)
        fm.add_separator()
        fm.add_command(label="Exit", command=self.exit_app)
        menubar.add_cascade(label="File", menu=fm)
        em = tk.Menu(menubar, tearoff=0)
        em.add_command(label="Undo", accelerator="Ctrl+Z", command=lambda: self.text.event_generate("<<Undo>>"))
        em.add_command(label="Redo", accelerator="Ctrl+Y", command=lambda: self.text.event_generate("<<Redo>>"))
        em.add_separator()
        em.add_command(label="Cut", accelerator="Ctrl+X", command=lambda: self.text.event_generate("<<Cut>>"))
        em.add_command(label="Copy", accelerator="Ctrl+C", command=lambda: self.text.event_generate("<<Copy>>"))
        em.add_command(label="Paste", accelerator="Ctrl+V", command=self.on_paste)
        em.add_command(label="Select All", accelerator="Ctrl+A", command=self.select_all)
        em.add_separator()
        em.add_command(label="Find...", accelerator="Ctrl+F", command=self.find)
        menubar.add_cascade(label="Edit", menu=em)
        om = tk.Menu(menubar, tearoff=0)
        om.add_command(label="Bold", accelerator="Ctrl+B", command=lambda: self.toggle("b"))
        om.add_command(label="Italic", accelerator="Ctrl+I", command=lambda: self.toggle("i"))
        om.add_command(label="Underline", accelerator="Ctrl+U", command=lambda: self.toggle("u"))
        om.add_command(label="Font color...", command=self.color_palette)
        om.add_command(label="Highlight color...", command=self.highlight_palette)
        om.add_separator()
        om.add_command(label="Bulleted list", accelerator="Ctrl+Shift+L", command=lambda: self.toggle_list("bullet"))
        om.add_command(label="Numbered list", accelerator="Ctrl+Shift+N", command=lambda: self.toggle_list("number"))
        om.add_command(label="Increase indent", accelerator="Ctrl+M  /  Tab in a list",
                       command=lambda: self.change_indent(+1))
        om.add_command(label="Decrease indent", accelerator="Ctrl+Shift+M  /  Shift+Tab",
                       command=lambda: self.change_indent(-1))
        menubar.add_cascade(label="Format", menu=om)
        im = tk.Menu(menubar, tearoff=0)
        im.add_command(label="Table...", command=self.insert_table_dialog)
        menubar.add_cascade(label="Insert", menu=im)
        hm = tk.Menu(menubar, tearoff=0)
        hm.add_command(label="About", command=self.about)
        menubar.add_cascade(label="Help", menu=hm)
        r.config(menu=menubar)

        tb = tk.Frame(r, bd=1, relief="raised", padx=4, pady=3)
        tb.pack(side="top", fill="x")

        def btn(text, cmd, **kw):
            b = tk.Button(tb, text=text, command=cmd, relief="flat", padx=6, **kw)
            b.pack(side="left", padx=1)
            return b

        btn("New", self.new_doc)
        btn("Open", self.open_doc)
        btn("Save", self.save)
        btn("Print", self.print_doc)
        ttk.Separator(tb, orient="vertical").pack(side="left", fill="y", padx=6)
        tk.Label(tb, text="Style").pack(side="left")
        self.style_var = tk.StringVar(value="Normal")
        self.style_box = ttk.Combobox(tb, textvariable=self.style_var, values=STYLE_CHOICES,
                                      width=13, state="readonly")
        self.style_box.pack(side="left", padx=3)
        self.style_box.bind("<<ComboboxSelected>>", lambda e: self.apply_style(self.style_var.get()))
        tk.Label(tb, text="Size").pack(side="left", padx=(6, 0))
        self.size_var = tk.StringVar(value="11")
        self.size_box = ttk.Combobox(tb, textvariable=self.size_var, values=SIZES, width=5)
        self.size_box.pack(side="left", padx=3)
        self.size_box.bind("<<ComboboxSelected>>", lambda e: self.set_size(self.size_var.get()))
        self.size_box.bind("<Return>", lambda e: self.set_size(self.size_var.get()))
        ttk.Separator(tb, orient="vertical").pack(side="left", fill="y", padx=6)
        self.b_btn = btn("B", lambda: self.toggle("b"), font=(BASE_FAMILY, 10, "bold"), width=2)
        self.i_btn = btn("I", lambda: self.toggle("i"), font=(BASE_FAMILY, 10, "italic"), width=2)
        self.u_btn = btn("U", lambda: self.toggle("u"), font=(BASE_FAMILY, 10, "underline"), width=2)
        self.last_color = "FF0000"
        self.color_btn = btn("A", lambda: self.set_color(self.last_color),
                             font=(BASE_FAMILY, 11, "bold underline"), fg="#FF0000", width=2)
        self.color_arrow = btn("▼", self.color_palette, width=1, font=(BASE_FAMILY, 8))
        self.last_hl = "YELLOW"
        self.hl_btn = btn("ab", lambda: self.set_highlight(self.last_hl),
                          font=(BASE_FAMILY, 10, "bold"), bg="#FFFF00", activebackground="#FFFF00")
        btn("▼", self.highlight_palette, width=1, font=(BASE_FAMILY, 8))
        ttk.Separator(tb, orient="vertical").pack(side="left", fill="y", padx=6)
        for name, label in (("left", "Left"), ("center", "Center"), ("right", "Right"), ("justify", "Justify")):
            btn(label, lambda n=name: self.apply_align(n))
        ttk.Separator(tb, orient="vertical").pack(side="left", fill="y", padx=6)
        self.bul_btn = btn("• List", lambda: self.toggle_list("bullet"))
        self.num_btn = btn("1. List", lambda: self.toggle_list("number"))
        btn("⇤", lambda: self.change_indent(-1), font=(BASE_FAMILY, 12))
        btn("⇥", lambda: self.change_indent(+1), font=(BASE_FAMILY, 12))
        ttk.Separator(tb, orient="vertical").pack(side="left", fill="y", padx=6)
        btn("▦ Table", self.insert_table_dialog)
        btn("Find", self.find)

        self.status = tk.StringVar()
        tk.Label(r, textvariable=self.status, anchor="w", bd=1, relief="sunken", padx=6).pack(side="bottom", fill="x")

        page = tk.Frame(r, bg="#d9d9d9")
        page.pack(side="top", fill="both", expand=True)
        sb = ttk.Scrollbar(page, orient="vertical")
        sb.pack(side="right", fill="y")
        self.text = tk.Text(page, wrap="word", undo=True, autoseparators=True, maxundo=-1,
                            padx=60, pady=40, width=95, relief="flat", bd=0,
                            font=(BASE_FAMILY, 11), spacing1=2, spacing3=6, insertwidth=2,
                            highlightthickness=0,
                            yscrollcommand=lambda *a: (sb.set(*a), self.schedule_markers()))
        sb.config(command=self.text.yview)
        self.text.pack(side="top", fill="y", expand=True, pady=12)
        t = self.text
        self.marker_labels = []
        self._markers_pending = False
        t.tag_configure("u", underline=True)
        for name in ("left", "center", "right"):
            t.tag_configure(f"al_{name}", justify=name)
        t.tag_configure("al_justify", justify="left")  # Tk cannot display justified text
        t.tag_configure("found", background="#ffe066")
        t.bind("<Configure>", lambda e: self.schedule_markers())
        t.bind("<Shift-Tab>", self.on_shift_tab)
        t.bind("<BackSpace>", self.on_backspace)

        t.bind("<Key>", self.on_key)
        t.bind("<Return>", self.on_return)
        t.bind("<KP_Enter>", self.on_return)
        t.bind("<Shift-Return>", lambda e: (self.insert_typed(LINEBREAK), "break")[1])
        t.bind("<<Paste>>", lambda e: (self.on_paste(), "break")[1])
        t.bind("<<Copy>>", self.capture_copy)
        t.bind("<<Cut>>", self.capture_copy)
        t.bind("<<Modified>>", self.on_modified)
        t.bind("<<Undo>>", lambda e: self.root.after_idle(self.fix_untagged), add="+")
        t.bind("<<Redo>>", lambda e: self.root.after_idle(self.fix_untagged), add="+")
        t.bind("<KeyRelease>", lambda e: self.update_toolbar())
        t.bind("<ButtonRelease-1>", lambda e: self.update_toolbar())
        t.bind("<Button-3>", self.context_menu)

        shortcuts = {"n": self.new_doc, "o": self.open_doc, "s": self.save, "f": self.find,
                     "p": self.print_doc,
                     "b": lambda: self.toggle("b"), "i": lambda: self.toggle("i"),
                     "u": lambda: self.toggle("u"), "a": self.select_all}
        for key, fn in shortcuts.items():
            for k in (key, key.upper()):
                handler = (lambda e, f=fn: (f(), "break")[1])
                t.bind(f"<Control-{k}>", handler)
                r.bind(f"<Control-{k}>", handler)
        shifted = {"S": self.save_as, "L": lambda: self.toggle_list("bullet"),
                   "N": lambda: self.toggle_list("number"), "M": lambda: self.change_indent(-1)}
        for key, fn in shifted.items():
            for k in (f"<Control-Shift-{key}>", f"<Control-Shift-{key.lower()}>"):
                t.bind(k, lambda e, f=fn: (f(), "break")[1])
                r.bind(k, lambda e, f=fn: (f(), "break")[1])
        for k in ("<Control-m>", "<Control-M>"):
            t.bind(k, lambda e: (self.change_indent(+1), "break")[1])

    # ------------------------------------------------------- formatting helpers
    def font_tag(self, b, i, hs):
        name = f"F_{int(bool(b))}{int(bool(i))}_{hs}"
        if name not in self.fonts:
            f = tkfont.Font(family=BASE_FAMILY, size=max(1, round(hs / 2)),
                            weight="bold" if b else "normal", slant="italic" if i else "roman")
            self.fonts[name] = f
            self.text.tag_configure(name, font=f)
        return name

    def fg_tag(self, rgb):
        name = f"fg_{rgb}"
        self.text.tag_configure(name, foreground=f"#{rgb}")
        return name

    def ps_tag(self, style):
        name = f"ps_{style}"
        low = style.lower()
        cfg = {}
        if low.startswith("heading") or low in ("title", "subtitle"):
            cfg = {"foreground": "#1F3864", "spacing1": 12}
        elif "quote" in low:
            cfg = {"lmargin1": 34, "lmargin2": 34, "foreground": "#555555"}
        self.text.tag_configure(name, **cfg)
        self.text.tag_lower(name)
        return name

    def hs_of(self, tags):
        for t in tags:
            if t.startswith("sz_"):
                return int(t[3:])
        return self.default_hs

    def with_font(self, tags):
        tags = {t for t in tags if not t.startswith("F_")}
        tags.add(self.font_tag("b" in tags, "i" in tags, self.hs_of(tags)))
        return tags

    def style_eff(self, name):
        """Effective (bold, italic, half-point size) of a paragraph style."""
        if name in self.eff_cache:
            return self.eff_cache[name]
        b = i = sz = None
        try:
            st = self.doc.styles[name]
        except Exception:
            st = None
        while st is not None and (b is None or i is None or sz is None):
            f = st.font
            b = f.bold if b is None else b
            i = f.italic if i is None else i
            if sz is None and f.size is not None:
                sz = int(round(f.size.pt * 2))
            st = st.base_style
        res = (bool(b), bool(i), sz or self.default_hs)
        self.eff_cache[name] = res
        return res

    def segments(self, start, end):
        """Split a range into pieces that have identical tags."""
        t = self.text
        start, end = t.index(start), t.index(end)
        if t.compare(start, ">=", end):
            return []
        pts = {start, end}
        for _k, _v, ix in t.dump(start, end, tag=True):
            pts.add(t.index(ix))
        pts = sorted(pts, key=lambda s: tuple(map(int, s.split("."))))
        return [(a, b, set(t.tag_names(a))) for a, b in zip(pts, pts[1:]) if t.compare(a, "<", b)]

    def refresh_fonts(self, start, end):
        for a, b, tags in self.segments(start, end):
            for tg in tags:
                if tg.startswith("F_"):
                    self.text.tag_remove(tg, a, b)
            self.text.tag_add(self.font_tag("b" in tags, "i" in tags, self.hs_of(tags)), a, b)

    def line_para_tags(self, idx):
        t = self.text
        tags = [x for x in t.tag_names(f"{idx} lineend") if is_para_tag(x)]
        if not tags:
            tags = [x for x in t.tag_names(f"{idx} linestart") if is_para_tag(x)]
        return tags

    def line_style(self, idx):
        for x in self.line_para_tags(idx):
            if x.startswith("ps_"):
                return x[3:]
        return "Normal"

    def para_of_line(self, line):
        for x in self.text.tag_names(f"{line}.end"):
            if x.startswith("para_"):
                return int(x[5:])
        return None

    def inherit_char_tags(self, idx):
        """Formatting new text should get when inserted at idx (like Word)."""
        t = self.text
        idx = t.index(idx)
        col = int(idx.split(".")[1])
        src = f"{idx}-1c" if col > 0 else idx
        ch = t.get(src)
        tags = {x for x in t.tag_names(src) if is_char_tag(x)} if ch not in ("\n", "") else set()
        if not any(x.startswith("sz_") for x in tags):
            b, i, hs = self.style_eff(self.line_style(idx))
            tags = {f"sz_{hs}"} | ({"b"} if b else set()) | ({"i"} if i else set())
        return tags

    def apply_pending(self, tags, idx):
        p = self.pending
        if not p or self.text.index(p["index"]) != self.text.index(idx):
            return tags
        for k in ("b", "i", "u"):
            if k in p:
                tags = tags | {k} if p[k] else tags - {k}
        if "sz" in p:
            tags = {x for x in tags if not x.startswith("sz_")} | {f"sz_{p['sz']}"}
        if "hl" in p:
            tags = {x for x in tags if not x.startswith("hl_")}
            if p["hl"]:
                tags.add(self.hl_tag(p["hl"]))
        if "fg" in p:
            tags = {x for x in tags if not x.startswith("fg_")}
            if p["fg"]:
                tags.add(self.fg_tag(p["fg"]))
        return tags

    def sel_range(self):
        try:
            return self.text.index("sel.first"), self.text.index("sel.last")
        except tk.TclError:
            return None

    # ------------------------------------------------------------ text events
    def on_key(self, e):
        ctrl, alt = e.state & 0x4, e.state & 0x20000
        if (ctrl or alt) and not (ctrl and alt):
            return None
        ch = e.char
        if not ch or not (ch.isprintable() or ch == "\t"):
            return None
        if ch == "\t":
            rng = self.sel_range()
            multi = rng and rng[0].split(".")[0] != rng[1].split(".")[0]
            at_start = self.text.index("insert").endswith(".0")
            if multi or (self.line_info(self.text.index("insert")).get("list") and at_start):
                self.change_indent(+1)
                return "break"
        self.insert_typed(ch)
        return "break"

    def on_shift_tab(self, e=None):
        self.change_indent(-1)
        return "break"

    def on_backspace(self, e=None):
        """Backspace at the start of a list item / indented paragraph removes that first."""
        if self.sel_range():
            return None
        idx = self.text.index("insert")
        if not idx.endswith(".0"):
            return None
        info = self.line_info(idx)
        if info.get("list"):
            self._set_list_on_lines([int(idx.split(".")[0])], None)
            return "break"
        if info.get("indent"):
            self.change_indent(-1)
            return "break"
        return None

    def _delete_selection(self):
        rng = self.sel_range()
        if rng:
            self.text.delete(*rng)
        return self.text.index("insert")

    def insert_typed(self, s):
        idx = self._delete_selection()
        tags = self.apply_pending(self.inherit_char_tags(idx), idx)
        tags = self.with_font(tags)
        self.text.insert(idx, s, tuple(tags) + tuple(self.line_para_tags(idx)))
        self.pending = None
        self.text.see("insert")

    def on_return(self, e=None):
        idx = self._delete_selection()
        line = int(idx.split(".")[0])
        if self.line_info(idx).get("list") and not self.text.get(f"{line}.0", f"{line}.end").strip():
            self._set_list_on_lines([line], None)   # Enter on an empty list item ends the list
            return "break"
        self.text.insert(idx, "\n", tuple(self.line_para_tags(idx)))
        self.text.see("insert")
        return "break"

    def on_paste(self):
        try:
            clip = self.root.clipboard_get()
        except tk.TclError:
            clip = None          # no text - maybe a picture
        clip = clip.replace("\r\n", "\n").replace("\r", "\n") if clip is not None else None
        # 1) copied inside xGenDoc -> paste with the exact same formatting
        ic = self.internal_clip
        if ic and clip is not None and ic[0].replace("\r\n", "\n") == clip:
            self.paste_internal(ic[1])
            return
        # 2) copied from a web page / Word / Outlook -> rebuild formatting from the HTML
        try:
            html, source = get_clipboard_html() or (None, None)
        except Exception:
            html, source = None, None
        if html:
            try:
                parser = HtmlToBlocks()
                parser.feed(html)
                blocks = parser.close()
            except Exception:
                blocks = None
            if blocks:
                blocks = self.load_pictures(blocks, source)
            if blocks:
                self.paste_blocks(blocks)
                return
        # 3) a picture on the clipboard ("Copy image", screenshots, Paint ...)
        if ImageGrab is not None:
            try:
                grabbed = ImageGrab.grabclipboard()
            except Exception:
                grabbed = None
            if isinstance(grabbed, list):     # files copied in Explorer
                grabbed = next((f for f in grabbed if os.path.isfile(f)), None)
                data = open(grabbed, "rb").read() if grabbed else None
            elif grabbed is not None:
                buf = io.BytesIO()
                grabbed.save(buf, "PNG")
                data = buf.getvalue()
            else:
                data = None
            pic = prepare_image(data) if data else None
            if pic:
                self.paste_blocks([{"image": pic}])
                return
        # 4) plain text
        if not clip:
            return
        idx = self._delete_selection()
        ctags = tuple(self.with_font(self.inherit_char_tags(idx)))
        ptags = tuple(self.line_para_tags(idx))
        args = []
        for n, part in enumerate(clip.split("\n")):
            if n:
                args += ["\n", ptags]
            if part:
                args += [part, ctags + ptags]
        if args:
            self.text.edit_separator()
            self.text.insert(idx, *args)
            self.text.edit_separator()
        self.text.see("insert")

    def capture_copy(self, e=None):
        """Remember formatting of text copied inside xGenDoc (runs before Tk copies it)."""
        rng = self.sel_range()
        if rng:
            segs = [(self.text.get(a, b), tuple(x for x in tags if x not in ("sel", "found")))
                    for a, b, tags in self.segments(*rng)]
            self.internal_clip = (self.text.get(*rng), segs)
        return None

    def tags_in_line(self, line):
        out = set()
        for _a, _b, tags in self.segments(f"{line}.0", f"{line}.end+1c"):
            out |= tags
        return out

    def normalize_lines(self, first, last):
        """Make every character of a line carry the paragraph tags of its line end."""
        t = self.text
        for line in range(first, last + 1):
            ptags = [x for x in t.tag_names(f"{line}.end") if is_para_tag(x)]
            if not ptags:
                continue
            for tg in self.tags_in_line(line):
                if is_para_tag(tg) and tg not in ptags:
                    t.tag_remove(tg, f"{line}.0", f"{line}.end")
            for tg in ptags:
                t.tag_add(tg, f"{line}.0", f"{line}.end")

    def paste_internal(self, segs):
        idx = self._delete_selection()
        first = int(idx.split(".")[0])
        args = []
        for s, tags in segs:
            if s:
                args += [s, tags]
        if not args:
            return
        self.text.edit_separator()
        self.text.insert(idx, *args)
        self.text.edit_separator()
        self.normalize_lines(first, int(self.text.index("insert").split(".")[0]))
        self.after_paste()

    def load_pictures(self, blocks, source):
        """Download the pictures a pasted web fragment refers to; drop the ones that fail."""
        urls = [b for b in blocks if "image" in b]
        if not urls:
            return blocks
        if Image is None:
            self.status.set("  Pictures skipped - install Pillow:  pip install pillow")
            return [b for b in blocks if "image" not in b]
        failed = 0
        out = []
        for n, b in enumerate(blocks):
            if "image" not in b:
                out.append(b)
                continue
            self.status.set(f"  Downloading picture {sum(1 for x in blocks[:n + 1] if 'image' in x)}"
                            f" of {len(urls)} ...")
            self.root.update_idletasks()
            try:
                pic = prepare_image(fetch_image(b["image"], source))
            except Exception:
                pic = None
            if pic:
                out.append({"image": pic})
            else:
                failed += 1
        if failed:
            self.root.after(100, lambda: self.status.set(
                f"  {failed} picture(s) could not be downloaded and were skipped."))
        return out

    def picture_widget(self, images, caption=""):
        f = tk.Frame(self.text, bg=self.text.cget("bg"), bd=0)
        f.photos = []
        for img in images:
            thumb = img.copy()
            try:
                thumb.seek(0)
            except Exception:
                pass
            if thumb.mode not in ("RGB", "RGBA"):
                thumb = thumb.convert("RGBA")
            thumb.thumbnail((640, 640))
            photo = ImageTk.PhotoImage(thumb)
            f.photos.append(photo)
            tk.Label(f, image=photo, bd=0, bg=f.cget("bg")).pack(anchor="w", pady=2)
        if caption:
            tk.Label(f, text=caption, bg=f.cget("bg"), fg="#666666", justify="left", anchor="w",
                     wraplength=650, font=(BASE_FAMILY, 9, "italic")).pack(anchor="w")
        return f

    def make_picture_paragraph(self, data, img):
        p = OxmlElement("w:p")
        para = Paragraph(p, self.doc._body)
        dpi = img.info.get("dpi", (96, 96))[0] or 96
        width = min(6.0, img.width / max(72, min(300, float(dpi))))
        para.add_run().add_picture(io.BytesIO(data), width=Inches(width))
        return p

    def paste_blocks(self, blocks):
        """Insert paragraphs parsed from HTML, each with its own style / list / indent."""
        t = self.text
        def is_obj(b):
            return "image" in b or "table" in b

        blocks = [b for b in blocks if is_obj(b) or b.get("runs")]
        if not blocks:
            return
        idx = self._delete_selection()
        line0 = int(idx.split(".")[0])
        was_empty = not t.get(f"{line0}.0", f"{line0}.end").strip()
        empty = {"style": "Normal", "list": None, "level": 0, "indent": 0, "align": None, "runs": []}
        # a picture / table always sits on its own line
        if is_obj(blocks[0]) and not was_empty:
            if t.get(f"{line0}.0", idx).strip():
                blocks.insert(0, dict(empty))
            else:
                was_empty = True
        if is_obj(blocks[-1]) and (t.get(idx, f"{line0}.end").strip()
                                   or t.compare(f"{line0}.end", "==", "end-1c")):
            blocks.append(dict(empty))
        has_pics = any(is_obj(b) for b in blocks)
        base = {x for x in self.inherit_char_tags(idx)
                if not (x in ("b", "i", "u", "restyled") or x.startswith(("rpr_", "fg_", "hl_")))}
        ptags0 = tuple(self.line_para_tags(idx))
        styles_ok = set(self.style_box.cget("values"))
        args = []
        for k, blk in enumerate(blocks):
            if k:
                args += ["\n", ptags0]
            if is_obj(blk):
                continue
            if blk["style"] not in styles_ok:
                blk["style"] = "Normal"
            heading = blk["style"] != "Normal"
            eb, ei, ehs = self.style_eff(blk["style"])
            for txt, b, i, u in blk["runs"]:
                if not txt:
                    continue
                if heading:
                    tags = {f"sz_{ehs}"} | ({"b"} if eb else set())
                else:
                    tags = set(base) | ({"b"} if b else set())
                tags |= ({"i"} if i else set()) | ({"u"} if u else set())
                args += [txt, tuple(self.with_font(tags)) + ptags0]
        if args:
            t.edit_separator()
            t.insert(idx, *args)
            t.edit_separator()
        for k, blk in enumerate(blocks):
            if "image" in blk:
                data, img = blk["image"]
                w = self.picture_widget([img])
                t.window_create(f"{line0 + k}.0", window=w, padx=2, pady=4)
                self.kept[str(w)] = self.make_picture_paragraph(data, img)
                self.kept_widgets.append(w)
                self._retag_line(line0 + k, {"list": None, "indent": 0})  # no bullet beside it
                continue
            if "table" in blk:
                el = self.html_table_element(blk["table"])
                f = tk.Frame(t, bg="#8c8c8c")
                self.fill_table(f, el)
                t.window_create(f"{line0 + k}.0", window=f, padx=2, pady=4)
                self.kept[str(f)] = el
                self.kept_widgets.append(f)
                self._retag_line(line0 + k, {"list": None, "indent": 0})
                continue
            if k == 0 and not was_empty:
                continue        # first piece joins the paragraph the cursor was in
            self._retag_line(line0 + k, {
                "pPr": None, "style": blk["style"], "style_changed": True,
                "list": blk["list"], "num_id": None, "level": min(8, blk["level"]), "list_changed": True,
                "indent": 0 if blk["list"] else min(12, blk["indent"]), "indent_changed": True,
                "align": NAME_TO_ALIGN.get(blk["align"]) if blk["align"] else None, "align_changed": True})
        if has_pics:
            # Tk's undo cannot track embedded pictures, so start a fresh undo history
            t.edit_reset()
            t.mark_set("insert", f"{line0 + len(blocks) - 1}.end")
        self.after_paste()

    def html_table_element(self, rows):
        """Build a Word table from parsed HTML rows, honouring colspan / rowspan."""
        taken, placed, ncols = set(), [], 0
        for r, row in enumerate(rows):
            c = 0
            for cell in row:
                while (r, c) in taken:
                    c += 1
                cs, rs = cell["cs"], min(cell["rs"], len(rows) - r)
                for dr in range(rs):
                    for dc in range(cs):
                        taken.add((r + dr, c + dc))
                placed.append((r, c, rs, cs, cell))
                c += cs
                ncols = max(ncols, c)
        ncols = max(1, min(63, ncols))
        el = self.new_table_element(len(rows), ncols)
        table = Table(el, self.doc._body)
        for r, c, rs, cs, cell in placed:
            if c >= ncols:
                continue
            cs = min(cs, ncols - c)
            target = table.cell(r, c)
            if rs > 1 or cs > 1:
                try:
                    target = target.merge(table.cell(r + rs - 1, c + cs - 1))
                except Exception:
                    pass
            p = target.paragraphs[0]
            for txt, b, i, u in cell["runs"]:
                run = p.add_run(txt)
                if b:
                    run.bold = True
                if i:
                    run.italic = True
                if u:
                    run.underline = True
        return el

    def after_paste(self):
        self.mark_dirty()
        self.schedule_markers()
        self.text.see("insert")
        self.update_toolbar()

    def fix_untagged(self):
        """Tk's undo restores text without formatting - give it its neighbours' format."""
        for a, b, tags in self.segments("1.0", "end-1c"):
            if any(x.startswith("F_") for x in tags):
                continue
            if not self.text.get(a, b).strip("\n"):
                continue
            ctags = self.with_font(self.inherit_char_tags(a))
            for x in tuple(ctags) + tuple(self.line_para_tags(a)):
                self.text.tag_add(x, a, b)
        self.update_toolbar()

    def on_modified(self, e=None):
        if self.text.edit_modified():
            self.mark_dirty()
            self.text.edit_modified(False)
            self.schedule_markers()

    def mark_dirty(self):
        if not self.dirty:
            self.dirty = True
            self.update_title()

    def context_menu(self, e):
        m = tk.Menu(self.root, tearoff=0)
        m.add_command(label="Cut", command=lambda: self.text.event_generate("<<Cut>>"))
        m.add_command(label="Copy", command=lambda: self.text.event_generate("<<Copy>>"))
        m.add_command(label="Paste", command=self.on_paste)
        m.add_separator()
        m.add_command(label="Bold", command=lambda: self.toggle("b"))
        m.add_command(label="Italic", command=lambda: self.toggle("i"))
        m.add_command(label="Underline", command=lambda: self.toggle("u"))
        m.add_command(label="Font color...", command=lambda: self.color_palette(e.x_root, e.y_root))
        m.add_command(label="Highlight...", command=lambda: self.highlight_palette(e.x_root, e.y_root))
        m.add_separator()
        m.add_command(label="Insert table...", command=self.insert_table_dialog)
        m.tk_popup(e.x_root, e.y_root)

    # ------------------------------------------------------------- text color
    PALETTE = ["000000", "404040", "7F7F7F", "BFBFBF", "1F3864", "2E75B6", "C55A11", "538135", "BF9000", "7030A0",
               "C00000", "FF0000", "FFC000", "FFFF00", "92D050", "00B050", "00B0F0", "0070C0", "002060", "FF66CC"]

    def color_palette(self, x=None, y=None):
        """Small popup with standard colors, 'Automatic' and 'More colors...'."""
        top = tk.Toplevel(self.root)
        top.overrideredirect(True)
        top.configure(bg="#ffffff", bd=1, relief="solid")
        if x is None:
            x = self.color_btn.winfo_rootx()
            y = self.color_btn.winfo_rooty() + self.color_btn.winfo_height()
        top.geometry(f"+{x}+{y}")

        def pick(c):
            top.destroy()
            self.set_color(c)

        tk.Button(top, text="Automatic (no color)", relief="flat", bg="#ffffff", anchor="w",
                  command=lambda: pick(None)).grid(row=0, column=0, columnspan=10, sticky="ew", padx=4, pady=(4, 2))
        for n, c in enumerate(self.PALETTE):
            sw = tk.Frame(top, bg=f"#{c}", width=20, height=20, bd=1, relief="solid", cursor="hand2")
            sw.grid(row=1 + n // 10, column=n % 10, padx=2, pady=2)
            sw.bind("<Button-1>", lambda e, c=c: pick(c))

        def more():
            top.destroy()
            res = colorchooser.askcolor(color=f"#{self.last_color}", title="Font color", parent=self.root)
            if res and res[1]:
                self.set_color(res[1].lstrip("#").upper())

        tk.Button(top, text="More colors...", relief="flat", bg="#ffffff", anchor="w",
                  command=more).grid(row=3, column=0, columnspan=10, sticky="ew", padx=4, pady=(2, 4))
        top.bind("<Escape>", lambda e: top.destroy())
        top.bind("<FocusOut>", lambda e: top.after(150, lambda: top.winfo_exists() and top.destroy()))
        top.focus_force()

    def hl_tag(self, name):
        tag = f"hl_{name}"
        self.text.tag_configure(tag, background=HL_COLORS.get(name, "#FFFF00"))
        self.text.tag_raise("sel")        # a selection must stay visible over a highlight
        self.text.tag_raise("found")
        return tag

    def highlight_palette(self, x=None, y=None):
        top = tk.Toplevel(self.root)
        top.overrideredirect(True)
        top.configure(bg="#ffffff", bd=1, relief="solid")
        if x is None:
            x = self.hl_btn.winfo_rootx()
            y = self.hl_btn.winfo_rooty() + self.hl_btn.winfo_height()
        top.geometry(f"+{x}+{y}")

        def pick(name):
            top.destroy()
            self.set_highlight(name)

        for n, (name, color, label) in enumerate(HIGHLIGHTS):
            sw = tk.Frame(top, bg=color, width=22, height=22, bd=1, relief="solid", cursor="hand2")
            sw.grid(row=n // 5, column=n % 5, padx=2, pady=2)
            sw.bind("<Button-1>", lambda e, nm=name: pick(nm))
        tk.Button(top, text="No highlight", relief="flat", bg="#ffffff", anchor="w",
                  command=lambda: pick(None)).grid(row=3, column=0, columnspan=5, sticky="ew", padx=4, pady=(2, 4))
        top.bind("<Escape>", lambda e: top.destroy())
        top.bind("<FocusOut>", lambda e: top.after(150, lambda: top.winfo_exists() and top.destroy()))
        top.focus_force()

    def set_highlight(self, name):
        """Highlight the selection (or the next typed text). None = remove highlight."""
        if name:
            self.last_hl = name
            self.hl_btn.config(bg=HL_COLORS[name], activebackground=HL_COLORS[name],
                               fg="#FFFFFF" if name in ("BLUE", "DARK_BLUE", "TEAL", "GREEN", "VIOLET",
                                                        "DARK_RED", "GRAY_50", "BLACK") else "#000000")
        rng = self.sel_range()
        if rng:
            for _a, _b, tags in self.segments(*rng):
                for tg in tags:
                    if tg.startswith("hl_"):
                        self.text.tag_remove(tg, *rng)
            if name:
                self.text.tag_add(self.hl_tag(name), *rng)
            self.mark_dirty()
        else:
            idx = self.text.index("insert")
            p = self.pending if self.pending and self.pending["index"] == idx else {"index": idx}
            p["hl"] = name
            self.pending = p
        self.text.focus_set()

    def set_color(self, color):
        """Color the selection (or the next typed text). None = automatic / remove color."""
        if color:
            color = color.upper()
            self.last_color = color
            self.color_btn.config(fg=f"#{color}")
        rng = self.sel_range()
        if rng:
            for _a, _b, tags in self.segments(*rng):
                for tg in tags:
                    if tg.startswith("fg_"):
                        self.text.tag_remove(tg, *rng)
            if color:
                self.text.tag_add(self.fg_tag(color), *rng)
            self.mark_dirty()
        else:
            idx = self.text.index("insert")
            p = self.pending if self.pending and self.pending["index"] == idx else {"index": idx}
            p["fg"] = color
            self.pending = p
        self.text.focus_set()

    def select_all(self):
        self.text.tag_add("sel", "1.0", "end-1c")
        self.text.mark_set("insert", "1.0")

    # --------------------------------------------------------- format commands
    def toggle(self, tag):
        rng = self.sel_range()
        if rng:
            segs = [s for s in self.segments(*rng) if self.text.get(s[0], s[1]).strip("\n")]
            if segs and all(tag in s[2] for s in segs):
                self.text.tag_remove(tag, *rng)
            else:
                self.text.tag_add(tag, *rng)
            self.refresh_fonts(*rng)
            self.mark_dirty()
        else:
            idx = self.text.index("insert")
            cur = self.apply_pending(self.inherit_char_tags(idx), idx)
            p = self.pending if self.pending and self.pending["index"] == idx else {"index": idx}
            p[tag] = tag not in cur
            self.pending = p
        self.text.focus_set()
        self.update_toolbar()

    def set_size(self, value):
        try:
            hs = int(round(float(value) * 2))
            if not 2 <= hs <= 3276:
                raise ValueError
        except ValueError:
            messagebox.showwarning(APP, "Please enter a font size such as 11 or 14.")
            return
        rng = self.sel_range()
        if rng:
            for tg in self.text.tag_names():
                if tg.startswith("sz_"):
                    self.text.tag_remove(tg, *rng)
            self.text.tag_add(f"sz_{hs}", *rng)
            self.refresh_fonts(*rng)
            self.mark_dirty()
        else:
            idx = self.text.index("insert")
            p = self.pending if self.pending and self.pending["index"] == idx else {"index": idx}
            p["sz"] = hs
            self.pending = p
        self.text.focus_set()

    def selected_lines(self):
        rng = self.sel_range()
        if rng:
            a = int(rng[0].split(".")[0])
            b = int(self.text.index(f"{rng[1]}-1c").split(".")[0]) if rng[1].endswith(".0") else int(rng[1].split(".")[0])
            return range(a, max(a, b) + 1)
        line = int(self.text.index("insert").split(".")[0])
        return range(line, line + 1)

    def line_info(self, idx):
        for x in self.line_para_tags(idx):
            if x.startswith("para_"):
                return self.para_info.get(int(x[5:]), DEFAULT_INFO)
        return DEFAULT_INFO

    def ind_tag(self, px):
        name = f"ind_{px}"
        self.text.tag_configure(name, lmargin1=px, lmargin2=px)
        return name

    def para_tags(self, pid, info):
        tags = [f"para_{pid}", self.ps_tag(info["style"]), f"al_{ALIGN_NAMES.get(info['align'], 'left')}"]
        if info.get("list"):
            tags.append(self.ind_tag(LIST_PX * (info.get("level", 0) + 1)))
        elif info.get("indent"):
            tags.append(self.ind_tag(INDENT_PX * info["indent"]))
        return tuple(tags)

    def _retag_line(self, line, change):
        """Give one line a new paragraph-format id with `change` applied."""
        t = self.text
        old = self.para_of_line(line)
        info = dict(DEFAULT_INFO)
        info.update(self.para_info.get(old) or {})
        info.update(change)
        pid = self._new_id()
        self.para_info[pid] = info
        ls, le = f"{line}.0", f"{line}.end+1c"
        for tg in self.tags_in_line(line):
            if is_para_tag(tg):
                t.tag_remove(tg, ls, le)
        for tg in self.para_tags(pid, info):
            t.tag_add(tg, ls, le)
        self.schedule_markers()
        return info

    # ------------------------------------------------------- lists and indent
    def _set_list_on_lines(self, lines, kind):
        for line in lines:
            old = self.para_info.get(self.para_of_line(line)) or DEFAULT_INFO
            if kind is None:
                self._retag_line(line, {"list": None, "list_changed": True})
            elif old.get("list") != kind:
                level = old.get("level", 0) if old.get("list") else 0
                self._retag_line(line, {"list": kind, "num_id": None, "level": level,
                                        "list_changed": True})
        self.mark_dirty()
        self.update_toolbar()

    def toggle_list(self, kind):
        lines = list(self.selected_lines())
        infos = [self.para_info.get(self.para_of_line(n)) or DEFAULT_INFO for n in lines]
        all_on = all(i.get("list") == kind for i in infos)
        self._set_list_on_lines(lines, None if all_on else kind)
        self.text.focus_set()

    def change_indent(self, step):
        for line in self.selected_lines():
            info = self.para_info.get(self.para_of_line(line)) or DEFAULT_INFO
            if info.get("list"):
                level = max(0, min(8, info.get("level", 0) + step))
                if level != info.get("level", 0):
                    self._retag_line(line, {"level": level, "list_changed": True})
            else:
                ind = max(0, min(12, info.get("indent", 0) + step))
                if ind != info.get("indent", 0):
                    self._retag_line(line, {"indent": ind, "indent_changed": True})
        self.mark_dirty()
        self.text.focus_set()

    def _numbering(self, create=False):
        part = self.doc.part
        try:
            return part.part_related_by(RT.NUMBERING).element
        except KeyError:
            return part.numbering_part.element if create else None

    def lvl_def(self, num_id, ilvl):
        """(numFmt, lvlText, start) of an existing list definition in the document."""
        key = (num_id, ilvl)
        if key in self.lvl_cache:
            return self.lvl_cache[key]
        res = ("decimal", f"%{ilvl + 1}.", 1)
        try:
            numbering = self._numbering()
            num = next(n for n in numbering.findall(qn("w:num")) if n.get(qn("w:numId")) == str(num_id))
            aid = num.find(qn("w:abstractNumId")).get(qn("w:val"))
            absn = next(a for a in numbering.findall(qn("w:abstractNum"))
                        if a.get(qn("w:abstractNumId")) == aid)
            lvl = next((l for l in absn.findall(qn("w:lvl")) if l.get(qn("w:ilvl")) == str(ilvl)), None)
            if lvl is not None:
                def val(tag, default):
                    el = lvl.find(qn(tag))
                    return el.get(qn("w:val")) if el is not None and el.get(qn("w:val")) is not None else default
                res = (val("w:numFmt", "decimal"), val("w:lvlText", res[1]), int(val("w:start", 1)))
            for ov in num.findall(qn("w:lvlOverride")):
                so = ov.find(qn("w:startOverride"))
                if ov.get(qn("w:ilvl")) == str(ilvl) and so is not None:
                    res = (res[0], res[1], int(so.get(qn("w:val"))))
        except Exception:
            pass
        self.lvl_cache[key] = res
        return res

    def style_numpr(self, style_name):
        """(numId, ilvl) when a paragraph style itself carries list numbering."""
        try:
            st = self.doc.styles[style_name]
        except Exception:
            return None
        while st is not None:
            pPr = st.element.pPr
            if pPr is not None and pPr.numPr is not None and pPr.numPr.numId is not None:
                ilvl = pPr.numPr.ilvl.val if pPr.numPr.ilvl is not None else 0
                return pPr.numPr.numId.val, ilvl
            st = st.base_style
        return None

    def list_layout(self, upto=None):
        """line -> (marker text, list key). Numbers are counted like Word does."""
        t = self.text
        last = int(t.index("end-1c").split(".")[0])
        if upto:
            last = min(last, upto)
        out, counters = {}, {}
        block, cur_block = 0, None
        for line in range(1, last + 1):
            info = self.para_info.get(self.para_of_line(line))
            if not info or not info.get("list"):
                cur_block = None
                continue
            lvl = info.get("level", 0)
            num_id = info.get("num_id")
            if num_id:
                key = ("o", num_id)
                defs = [self.lvl_def(num_id, k) for k in range(9)]
            elif info["list"] == "bullet":
                out[line] = (BULLET_GLYPHS[lvl % 3], ("bullet",))
                continue
            else:
                if cur_block is None:
                    block += 1
                    cur_block = block
                key = ("n", cur_block)
                defs = [(NEW_NUM_FORMATS[k % 3], f"%{k + 1}.", 1) for k in range(9)]
            fmt, text, start = defs[lvl]
            if fmt == "bullet":
                out[line] = (BULLET_GLYPHS[lvl % 3], key)
                continue
            if fmt == "none":
                continue
            c = counters.setdefault(key, [None] * 9)
            c[lvl] = (c[lvl] if c[lvl] is not None else start - 1) + 1
            for j in range(lvl + 1, 9):
                c[j] = None
            marker = text
            for k in range(9, 0, -1):
                if f"%{k}" in marker:
                    n = c[k - 1] if c[k - 1] is not None else defs[k - 1][2]
                    marker = marker.replace(f"%{k}", format_number(n, defs[k - 1][0]))
            out[line] = (marker, key)
        return out

    def schedule_markers(self):
        if not self._markers_pending:
            self._markers_pending = True
            self.root.after_idle(self.update_markers)

    def update_markers(self):
        """Draw bullets / numbers in the left margin of list lines (not part of the text)."""
        self._markers_pending = False
        t = self.text
        try:
            first = int(t.index("@0,0").split(".")[0])
            last = int(t.index(f"@0,{t.winfo_height()}").split(".")[0])
        except tk.TclError:
            return
        layout = self.list_layout(upto=last)
        used = 0
        bg = t.cget("bg")
        # place() coordinates start inside the Text's border + padding; bbox() does not
        edge = int(t.cget("bd")) + int(t.cget("highlightthickness"))
        ox, oy = edge + int(t.cget("padx")), edge + int(t.cget("pady"))
        for line in range(first, last + 1):
            if line not in layout:
                continue
            bb = t.bbox(f"{line}.0")
            if not bb:
                continue
            if used == len(self.marker_labels):
                lab = tk.Label(t, bg=bg, bd=0, padx=0, pady=0, cursor="xterm")
                lab.bind("<Button-1>", lambda e, l=lab: (t.mark_set("insert", f"{l.line}.0"), t.focus_set()))
                self.marker_labels.append(lab)
            lab = self.marker_labels[used]
            used += 1
            lab.line = line
            ftag = next((x for x in t.tag_names(f"{line}.0") if x.startswith("F_")), None)
            lab.config(text=layout[line][0], font=self.fonts.get(ftag, (BASE_FAMILY, 11)))
            lab.place(x=bb[0] - 6 - ox, y=bb[1] + bb[3] - oy, anchor="se")
        for lab in self.marker_labels[used:]:
            lab.place_forget()

    def apply_style(self, style):
        t = self.text
        b, i, hs = self.style_eff(style)
        for line in self.selected_lines():
            old = self.para_info.get(self.para_of_line(line)) or DEFAULT_INFO
            change = {"style": style, "style_changed": True}
            new_np, old_np = self.style_numpr(style), self.style_numpr(old["style"])
            if new_np:   # e.g. "List Bullet" - the style itself makes a list
                fmt = self.lvl_def(new_np[0], new_np[1])[0]
                change.update({"list": "bullet" if fmt == "bullet" else "number", "num_id": new_np[0],
                               "level": new_np[1], "list_changed": True})
            elif old_np and old.get("num_id") == old_np[0]:
                change.update({"list": None, "list_changed": True})
            self._retag_line(line, change)
            ls, le = f"{line}.0", f"{line}.end"
            for tg in t.tag_names():
                if tg in ("b", "i") or tg.startswith("sz_"):
                    t.tag_remove(tg, ls, le)
            for tg in ([f"sz_{hs}", "restyled"] + (["b"] if b else []) + (["i"] if i else [])):
                t.tag_add(tg, ls, le)
            self.refresh_fonts(ls, f"{line}.end+1c")
        self.mark_dirty()
        t.focus_set()
        self.update_toolbar()

    def apply_align(self, name):
        for line in self.selected_lines():
            self._retag_line(line, {"align": NAME_TO_ALIGN[name], "align_changed": True})
        self.mark_dirty()
        self.text.focus_set()

    def update_toolbar(self):
        t = self.text
        idx = t.index("insert")
        tags = self.apply_pending(self.inherit_char_tags(idx), idx)
        for tag, b in (("b", self.b_btn), ("i", self.i_btn), ("u", self.u_btn)):
            b.config(relief="sunken" if tag in tags else "flat",
                     bg="#cfe2ff" if tag in tags else self.root.cget("bg"))
        kind = self.line_info(idx).get("list")
        for k, b in (("bullet", self.bul_btn), ("number", self.num_btn)):
            b.config(relief="sunken" if kind == k else "flat",
                     bg="#cfe2ff" if kind == k else self.root.cget("bg"))
        hs = self.hs_of(tags)
        self.size_var.set(str(hs / 2).rstrip("0").rstrip("."))
        self.style_var.set(self.line_style(idx))
        words = len(t.get("1.0", "end-1c").split())
        line, col = idx.split(".")
        self.status.set(f"  Line {line}, Col {int(col) + 1}    |    {words} words    |    "
                        f"{self.path or 'New document'}")

    # ----------------------------------------------------------------- loading
    def load_document(self, doc):
        for w in self.kept_widgets:
            w.destroy()
        self.text.delete("1.0", "end")
        self._reset_state()
        self.doc = doc
        self.pending = None
        try:
            sz = doc.styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")) \
                .find(qn("w:rPr")).find(qn("w:sz"))
            self.default_hs = int(sz.get(qn("w:val")))
        except Exception:
            self.default_hs = 22
        names = []
        for s in STYLE_CHOICES:
            try:
                doc.styles[s]
                names.append(s)
            except KeyError:
                pass
        self.style_box.config(values=names or ["Normal"])

        for child in doc.element.body.iterchildren():
            name = local(child.tag)
            if name == "sectPr":
                continue
            if name == "p":
                if has_object(child):
                    preview = plain_text(child).strip()
                    images = self.doc_images(child)
                    if images:
                        w = self.picture_widget(images, preview[:150])
                        self._embed(w, child)
                    else:
                        self.add_kept(child, "[Picture / special object - kept unchanged]"
                                      + (f"\n{preview[:150]}" if preview else ""))
                else:
                    self.add_paragraph(Paragraph(child, doc._body))
            elif name == "tbl":
                self.add_table(child)
            else:
                self.add_kept(child, "[Special content - kept unchanged]\n" + plain_text(child)[:150])
        # Drop the extra trailing newline so there is no phantom empty line at the end;
        # move its paragraph tags onto Tk's own final newline instead.
        if self.text.compare("end-1c", ">", "1.0") and self.text.get("end-2c") == "\n":
            ptags = [x for x in self.text.tag_names("end-2c") if is_para_tag(x)]
            if "\n" == self.text.get("end-2c") and not self.text.dump("end-2c", "end-1c", window=True):
                self.text.delete("end-2c")
                for x in ptags:
                    self.text.tag_add(x, "end-1c")
        self.text.edit_reset()
        self.text.edit_modified(False)
        self.schedule_markers()
        self.text.mark_set("insert", "1.0")
        self.text.see("1.0")
        self.dirty = False
        self.update_title()
        self.update_toolbar()

    def add_paragraph(self, para):
        try:
            style = para.style.name if para.style is not None else "Normal"
        except Exception:
            style = "Normal"
        pPr = para._p.pPr
        info = dict(DEFAULT_INFO)
        info.update({"pPr": copy.deepcopy(pPr) if pPr is not None else None, "style": style,
                     "align": para.alignment})
        # list numbering: on the paragraph itself, or inherited from its style
        num_id = ilvl = None
        if pPr is not None and pPr.numPr is not None:
            if pPr.numPr.numId is not None:
                num_id = pPr.numPr.numId.val
            if pPr.numPr.ilvl is not None:
                ilvl = pPr.numPr.ilvl.val
        snp = self.style_numpr(style)
        if snp:
            num_id = snp[0] if num_id is None else num_id
            ilvl = snp[1] if ilvl is None else ilvl
        if num_id:
            ilvl = ilvl or 0
            fmt = self.lvl_def(num_id, ilvl)[0]
            info.update({"list": "bullet" if fmt == "bullet" else "number", "num_id": num_id,
                         "level": ilvl})
        else:
            try:
                li = para.paragraph_format.left_indent
                info["indent"] = max(0, min(12, round(li.inches / 0.5))) if li else 0
            except Exception:
                pass
        pid = self._new_id()
        self.para_info[pid] = info
        ptags = self.para_tags(pid, info)
        eb, ei, ehs = self.style_eff(style)

        runs = []
        for item in para.iter_inner_content():
            runs.extend(item.runs if hasattr(item, "runs") else [item])
        args = []
        for run in runs:
            txt = run.text.replace("\n", LINEBREAK)
            if not txt:
                continue
            b = run.bold if run.bold is not None else eb
            i = run.italic if run.italic is not None else ei
            u = bool(run.underline)
            hs = int(round(run.font.size.pt * 2)) if run.font.size is not None else ehs
            tags = {f"sz_{hs}"} | ({"b"} if b else set()) | ({"i"} if i else set()) | ({"u"} if u else set())
            fg = None
            try:
                rgb = run.font.color.rgb if run.font.color and run.font.color.type is not None else None
                if rgb is not None:
                    fg = str(rgb).upper()
                    tags.add(self.fg_tag(fg))
            except Exception:
                pass
            hl = None
            try:
                hc = run.font.highlight_color
                if hc is not None and hc.name in HL_COLORS:
                    hl = hc.name
                    tags.add(self.hl_tag(hl))
            except Exception:
                pass
            rpr = run._r.rPr
            if rpr is not None:
                rid = self._new_id()
                self.rpr_info[rid] = (copy.deepcopy(rpr), bool(b), bool(i), u, hs, fg, hl)
                tags.add(f"rpr_{rid}")
            args += [txt, tuple(self.with_font(tags)) + ptags]
        args += ["\n", ptags]
        self.text.insert("end-1c", *args)

    def _embed(self, widget, el):
        self.text.window_create("end-1c", window=widget, padx=2, pady=4)
        self.text.insert("end-1c", "\n")
        self.kept[str(widget)] = el
        self.kept_widgets.append(widget)

    def doc_images(self, el):
        """Pictures stored in the document that this paragraph shows (for display only)."""
        if Image is None:
            return []
        out = []
        for blip in el.iter(qn("a:blip")):
            rid = blip.get(qn("r:embed"))
            try:
                img = Image.open(io.BytesIO(self.doc.part.related_parts[rid].blob))
                img.load()
                out.append(img)
            except Exception:
                pass
        return out

    def add_kept(self, el, label):
        f = tk.Frame(self.text, bg="#f3f3f3", bd=1, relief="solid")
        tk.Label(f, text=label, bg="#f3f3f3", fg="#666666", justify="left", anchor="w",
                 wraplength=650, font=(BASE_FAMILY, 9, "italic")).pack(padx=8, pady=4, anchor="w")
        self._embed(f, el)

    def add_table(self, el):
        f = tk.Frame(self.text, bg="#8c8c8c")
        if not self.fill_table(f, el):
            f.destroy()
            self.add_kept(el, "[Table - kept unchanged]\n" + plain_text(el)[:150])
            return
        self._embed(f, el)

    def fill_table(self, f, el):
        """(Re)build the grid of editable cells for table element `el` inside frame `f`."""
        try:
            table = Table(el, self.doc._body)
            rows = [list(r.cells) for r in table.rows]
        except Exception:
            return False
        for w in f.winfo_children():
            w.destroy()
        self.cell_edits = [c for c in self.cell_edits if c[3] is not f]
        f.table_el = el
        f.cells = {}                       # (row, col) of a cell's top-left -> info
        f.sel = getattr(f, "sel", set())   # selected cells, as (row, col) keys
        f.anchor = getattr(f, "anchor", None)
        seen = set()
        for r, cells in enumerate(rows):
            for c, cell in enumerate(cells):
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
                span = 1
                while c + span < len(cells) and cells[c + span]._tc is cell._tc:
                    span += 1
                rspan = 1          # merged downwards (rowspan)
                while (r + rspan < len(rows) and c < len(rows[r + rspan])
                       and rows[r + rspan][c]._tc is cell._tc):
                    rspan += 1
                p = cell.paragraphs
                simple = (len(p) == 1 and not cell.tables and not has_object(cell._tc)
                          and p[0]._p.find(qn("w:hyperlink")) is None)
                value = cell.text if simple else cell.text.replace("\n", " / ")
                var = tk.StringVar(value=value)
                maxw = max(5, min(40, 110 // max(1, len(cells))))   # keep wide tables on the page
                width = max(min(12, maxw), min(maxw, len(value) + 2)) * span
                runs = [x for x in p[0].runs if x.text.strip()] if p else []
                bold = bool(runs) and all(x.bold for x in runs)
                e = tk.Entry(f, textvariable=var, width=width, relief="flat", bd=4,
                             font=(BASE_FAMILY, 10, "bold") if bold else (BASE_FAMILY, 10))
                if simple:
                    self.cell_edits.append([cell, var, value, f])
                    var.trace_add("write", lambda *a: self.mark_dirty())
                else:
                    e.config(state="readonly")
                e.grid(row=r, column=c, columnspan=span, rowspan=rspan, padx=1, pady=1, sticky="nsew")
                key = (r, c)
                f.cells[key] = {"tc": cell._tc, "entry": e, "span": span, "rspan": rspan}
                e.bind("<Button-3>", lambda ev, tc=cell._tc, k=key: self.table_menu(ev, f, tc, k))
                e.bind("<Button-1>", lambda ev, k=key: self.cell_click(f, k), add="+")
                e.bind("<Shift-Button-1>", lambda ev, k=key: self.cell_select_to(f, k))
                e.bind("<Control-Button-1>", lambda ev, k=key: self.cell_toggle(f, k))
                e.bind("<Escape>", lambda ev: self.cell_select(f, set()))
        f.sel = {k for k in f.sel if k in f.cells}
        if f.anchor not in f.cells:
            f.anchor = None
        self.paint_cells(f)
        return True

    # ------------------------------------------------- table cell selection
    @staticmethod
    def cell_fill(tc):
        """Background (shading) color of a Word cell as 'RRGGBB', or None."""
        tcPr = tc.find(qn("w:tcPr"))
        shd = tcPr.find(qn("w:shd")) if tcPr is not None else None
        fill = shd.get(qn("w:fill")) if shd is not None else None
        if fill and re.fullmatch(r"[0-9A-Fa-f]{6}", fill):
            return fill.upper()
        return None

    def paint_cells(self, f):
        """Show each cell's shading, and a blue frame around the selected cells."""
        for key, info in f.cells.items():
            fill = self.cell_fill(info["tc"])
            bg = f"#{fill}" if fill else "#ffffff"
            fg = "#000000"
            if fill:
                r, g, b = (int(fill[i:i + 2], 16) for i in (0, 2, 4))
                if 0.299 * r + 0.587 * g + 0.114 * b < 128:   # dark fill: Word shows light text
                    fg = "#ffffff"
            edge = "#1a73e8" if key in f.sel else bg
            info["entry"].config(bg=bg, readonlybackground=bg, fg=fg, insertbackground=fg,
                                 highlightthickness=2, highlightbackground=edge,
                                 highlightcolor=edge if key in f.sel else "#9db9e8")

    def cell_select(self, f, keys):
        f.sel = set(keys)
        self.paint_cells(f)

    def cell_click(self, f, key):
        f.anchor = key
        if f.sel:
            self.cell_select(f, set())

    def cell_toggle(self, f, key):
        f.anchor = key
        self.cell_select(f, f.sel ^ {key})
        f.cells[key]["entry"].focus_set()
        return "break"

    def cell_select_to(self, f, key):
        """Select the rectangle of cells from the anchor cell to `key` (Shift+click)."""
        a = f.anchor or key
        r0, r1 = sorted((a[0], key[0]))
        c0, c1 = sorted((a[1], key[1]))
        self.cell_select(f, {k for k, i in f.cells.items()
                             if k[0] <= r1 and k[0] + i["rspan"] - 1 >= r0
                             and k[1] <= c1 and k[1] + i["span"] - 1 >= c0})
        f.cells[key]["entry"].focus_set()
        return "break"

    def cell_select_line(self, f, key, what):
        info = f.cells[key]
        if what == "row":
            lo, hi = key[0], key[0] + info["rspan"] - 1
            keys = {k for k, i in f.cells.items() if k[0] <= hi and k[0] + i["rspan"] - 1 >= lo}
        elif what == "col":
            lo, hi = key[1], key[1] + info["span"] - 1
            keys = {k for k, i in f.cells.items() if k[1] <= hi and k[1] + i["span"] - 1 >= lo}
        else:
            keys = set(f.cells)
        f.anchor = key
        self.cell_select(f, keys)

    @staticmethod
    def _set_tc_fill(tc, color):
        tcPr = tc.find(qn("w:tcPr"))
        if tcPr is None:
            if not color:
                return
            tcPr = OxmlElement("w:tcPr")
            tc.insert(0, tcPr)
        old = tcPr.find(qn("w:shd"))
        if old is not None:
            tcPr.remove(old)
        if not color:
            return
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), color)
        later = {"noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
                 "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"}   # schema order
        nxt = next((ch for ch in tcPr if local(ch.tag) in later), None)
        if nxt is not None:
            nxt.addprevious(shd)
        else:
            tcPr.append(shd)

    @staticmethod
    def _vmerged_tcs(tc):
        """The cell `tc` plus the cells below it that are merged into it (vMerge)."""
        def grid_col(t):
            col = 0
            for prev in t.itersiblings(qn("w:tc"), preceding=True):
                gs = prev.find(qn("w:tcPr") + "/" + qn("w:gridSpan"))
                v = gs.get(qn("w:val")) if gs is not None else "1"
                col += int(v) if v and v.isdigit() else 1
            return col

        out = [tc]
        col = grid_col(tc)
        tr = tc.getparent()
        for row in tr.itersiblings(qn("w:tr")):
            below = next((t for t in row.findall(qn("w:tc")) if grid_col(t) == col), None)
            vm = below.find(qn("w:tcPr") + "/" + qn("w:vMerge")) if below is not None else None
            if vm is None or (vm.get(qn("w:val")) or "continue") != "continue":
                break
            out.append(below)
        return out

    def shade_cells(self, f, keys, color):
        """Give the cells `keys` the background color `color` ('RRGGBB', None = none)."""
        self.apply_cell_edits(f)
        for k in keys:
            if k in f.cells:
                for tc in self._vmerged_tcs(f.cells[k]["tc"]):
                    self._set_tc_fill(tc, color)
        self.paint_cells(f)
        self.mark_dirty()

    SHADES = ["FFFFFF", "F2F2F2", "D9D9D9", "BFBFBF", "808080", "404040", "000000",
              "DEEAF6", "BDD7EE", "9DC3E6", "2E75B6", "1F3864",
              "E2EFDA", "C6E0B4", "A9D08E", "548235",
              "FFF2CC", "FFE699", "FFD966", "BF9000",
              "FCE4D6", "F8CBAD", "F4B084", "C55A11",
              "FFC7CE", "FF9999", "FF0000", "C00000",
              "E4DFEC", "CCC0DA", "7030A0", "00B0F0"]

    def shading_palette(self, f, keys, x, y):
        """Popup to pick a background color for the table cells `keys`."""
        top = tk.Toplevel(self.root)
        top.overrideredirect(True)
        top.configure(bg="#ffffff", bd=1, relief="solid")
        top.geometry(f"+{x}+{y}")
        cols = 8

        def pick(c):
            top.destroy()
            self.shade_cells(f, keys, c)

        tk.Label(top, text=f"Cell shading ({len(keys)} cell{'s' if len(keys) != 1 else ''})",
                 bg="#ffffff", fg="#444444").grid(row=0, column=0, columnspan=cols, sticky="w", padx=4, pady=(4, 2))
        for n, c in enumerate(self.SHADES):
            sw = tk.Frame(top, bg=f"#{c}", width=20, height=20, bd=1, relief="solid", cursor="hand2")
            sw.grid(row=1 + n // cols, column=n % cols, padx=2, pady=2)
            sw.bind("<Button-1>", lambda e, c=c: pick(c))
        last = 1 + (len(self.SHADES) + cols - 1) // cols

        def more():
            top.destroy()
            res = colorchooser.askcolor(title="Cell shading", parent=self.root)
            if res and res[1]:
                self.shade_cells(f, keys, res[1].lstrip("#").upper())

        tk.Button(top, text="No color", relief="flat", bg="#ffffff", anchor="w",
                  command=lambda: pick(None)).grid(row=last, column=0, columnspan=cols, sticky="ew", padx=4)
        tk.Button(top, text="More colors...", relief="flat", bg="#ffffff", anchor="w",
                  command=more).grid(row=last + 1, column=0, columnspan=cols, sticky="ew", padx=4, pady=(0, 4))
        top.bind("<Escape>", lambda e: top.destroy())
        top.bind("<FocusOut>", lambda e: top.after(150, lambda: top.winfo_exists() and top.destroy()))
        top.focus_force()

    def apply_cell_edits(self, frame=None):
        """Write typed cell text into the Word table (keeps the cell's formatting)."""
        for item in self.cell_edits:
            cell, var, orig, f = item
            if frame is not None and f is not frame:
                continue
            new = var.get()
            if new != orig:
                p0 = cell.paragraphs[0]
                runs = p0.runs
                if runs:
                    runs[0].text = new
                    for r in runs[1:]:
                        r._r.getparent().remove(r._r)
                else:
                    p0.add_run(new)
                item[2] = new

    # ----------------------------------------------------------------- tables
    def insert_table_dialog(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("Insert table")
        dlg.transient(self.root)
        dlg.resizable(False, False)
        rows, cols = tk.IntVar(value=3), tk.IntVar(value=3)
        for n, (label, var) in enumerate((("Rows:", rows), ("Columns:", cols))):
            tk.Label(dlg, text=label).grid(row=n, column=0, padx=10, pady=6, sticky="e")
            tk.Spinbox(dlg, from_=1, to=50, textvariable=var, width=6).grid(row=n, column=1, padx=10, pady=6)

        def ok(e=None):
            try:
                r, c = int(rows.get()), int(cols.get())
            except (tk.TclError, ValueError):
                return
            dlg.destroy()
            self.insert_table(max(1, min(50, r)), max(1, min(20, c)))

        bf = tk.Frame(dlg)
        bf.grid(row=2, column=0, columnspan=2, pady=8)
        tk.Button(bf, text="Insert", width=10, command=ok).pack(side="left", padx=4)
        tk.Button(bf, text="Cancel", width=10, command=dlg.destroy).pack(side="left", padx=4)
        dlg.bind("<Return>", ok)
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        dlg.geometry(f"+{self.root.winfo_rootx() + 300}+{self.root.winfo_rooty() + 150}")
        dlg.grab_set()

    def new_table_element(self, rows, cols):
        table = self.doc.add_table(rows=rows, cols=cols)
        el = table._tbl
        el.getparent().remove(el)          # it is placed where the cursor is, not at the end
        tblPr = el.tblPr
        borders = OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = OxmlElement(f"w:{side}")
            for k, v in (("val", "single"), ("sz", "4"), ("space", "0"), ("color", "auto")):
                b.set(qn(f"w:{k}"), v)
            borders.append(b)
        old = tblPr.find(qn("w:tblBorders"))
        if old is not None:
            tblPr.remove(old)
        tblPr.append(borders)
        return el

    def insert_table(self, rows, cols):
        t = self.text
        el = self.new_table_element(rows, cols)
        line = int(t.index("insert").split(".")[0])
        if t.get(f"{line}.0", f"{line}.end").strip() or t.dump(f"{line}.0", f"{line}.end", window=True):
            t.insert(f"{line}.end", "\n", tuple(self.line_para_tags(f"{line}.0")))
            line += 1
        f = tk.Frame(t, bg="#8c8c8c")
        self.fill_table(f, el)
        t.window_create(f"{line}.0", window=f, padx=2, pady=4)
        self.kept[str(f)] = el
        self.kept_widgets.append(f)
        self._retag_line(line, {"list": None, "indent": 0})
        if t.compare(f"{line}.end", "==", "end-1c"):
            t.insert("end-1c", "\n")       # leave a line to keep typing after the table
        t.mark_set("insert", f"{line + 1}.0")
        t.edit_reset()                     # Tk's undo cannot track embedded widgets
        self.mark_dirty()
        self.schedule_markers()
        kids = f.winfo_children()
        if kids:
            kids[0].focus_set()

    def table_menu(self, ev, f, tc, key):
        if key not in f.sel:               # right-click outside the selection: act on this cell
            f.anchor = key
            self.cell_select(f, set())
        keys = set(f.sel) or {key}
        m = tk.Menu(self.root, tearoff=0)
        n = len(keys)
        m.add_command(label=f"Cell shading{f' ({n} cells)' if n > 1 else ''}...",
                      command=lambda: self.shading_palette(f, keys, ev.x_root, ev.y_root))
        m.add_command(label="Select row", command=lambda: self.cell_select_line(f, key, "row"))
        m.add_command(label="Select column", command=lambda: self.cell_select_line(f, key, "col"))
        m.add_command(label="Select table", command=lambda: self.cell_select_line(f, key, "all"))
        if f.sel:
            m.add_command(label="Clear selection", command=lambda: self.cell_select(f, set()))
        m.add_separator()
        m.add_command(label="Insert row above", command=lambda: self.table_op(f, tc, "row", -1))
        m.add_command(label="Insert row below", command=lambda: self.table_op(f, tc, "row", +1))
        m.add_command(label="Insert column left", command=lambda: self.table_op(f, tc, "col", -1))
        m.add_command(label="Insert column right", command=lambda: self.table_op(f, tc, "col", +1))
        m.add_separator()
        m.add_command(label="Delete row", command=lambda: self.table_op(f, tc, "delrow", 0))
        m.add_command(label="Delete column", command=lambda: self.table_op(f, tc, "delcol", 0))
        m.add_command(label="Delete table", command=lambda: self.delete_table(f))
        m.tk_popup(ev.x_root, ev.y_root)

    @staticmethod
    def _clear_cell(tc):
        """Empty a copied cell but keep its formatting (borders, shading, paragraph style)."""
        for vm in list(tc.iter(qn("w:vMerge"))) + list(tc.iter(qn("w:gridSpan"))):
            vm.getparent().remove(vm)
        paras = tc.findall(qn("w:p"))
        for ch in list(tc):
            if local(ch.tag) in ("p", "tbl", "sdt") and (not paras or ch is not paras[0]):
                tc.remove(ch)
        if paras:
            for ch in list(paras[0]):
                if local(ch.tag) != "pPr":
                    paras[0].remove(ch)
        else:
            tc.append(OxmlElement("w:p"))

    @staticmethod
    def _scale_widths(el, factor):
        grid = el.find(qn("w:tblGrid"))
        cols = grid.findall(qn("w:gridCol")) if grid is not None else []
        for w in cols + list(el.iter(qn("w:tcW"))):
            val = w.get(qn("w:w"))
            if val and val.isdigit() and w.get(qn("w:type")) in (None, "dxa"):
                w.set(qn("w:w"), str(max(100, int(int(val) * factor))))

    def table_op(self, f, tc, what, where):
        el = f.table_el
        self.apply_cell_edits(f)            # keep what was typed before changing the grid
        tr = tc.getparent()
        rows = el.findall(qn("w:tr"))
        col = tr.findall(qn("w:tc")).index(tc)
        if what == "row":
            new = copy.deepcopy(tr)
            for c in new.findall(qn("w:tc")):
                self._clear_cell(c)
            (tr.addprevious if where < 0 else tr.addnext)(new)
        elif what == "delrow":
            if len(rows) == 1:
                return self.delete_table(f)
            el.remove(tr)
        elif what in ("col", "delcol"):
            grid = el.find(qn("w:tblGrid"))
            gcols = grid.findall(qn("w:gridCol")) if grid is not None else []
            n = len(gcols) or len(tr.findall(qn("w:tc")))
            if what == "delcol" and n <= 1:
                return self.delete_table(f)
            for row in rows:
                tcs = row.findall(qn("w:tc"))
                if not tcs:
                    continue
                ref = tcs[min(col, len(tcs) - 1)]
                if what == "col":
                    new = copy.deepcopy(ref)
                    self._clear_cell(new)
                    (ref.addprevious if where < 0 else ref.addnext)(new)
                elif col < len(tcs) and len(tcs) > 1:
                    row.remove(ref)
            if gcols:
                gref = gcols[min(col, len(gcols) - 1)]
                if what == "col":
                    (gref.addprevious if where < 0 else gref.addnext)(copy.deepcopy(gref))
                else:
                    grid.remove(gref)
            # keep the table the same overall width
            self._scale_widths(el, n / (n + 1) if what == "col" else n / (n - 1))
        f.sel, f.anchor = set(), None      # the grid changed: positions no longer match
        self.fill_table(f, el)
        self.mark_dirty()
        self.schedule_markers()

    def delete_table(self, f):
        t = self.text
        try:
            idx = t.index(str(f))
        except tk.TclError:
            return
        line = int(idx.split(".")[0])
        t.delete(idx)
        if not t.get(f"{line}.0", f"{line}.end") and t.compare(f"{line}.end", "<", "end-1c"):
            t.delete(f"{line}.end")
        self.kept.pop(str(f), None)
        self.cell_edits = [c for c in self.cell_edits if c[3] is not f]
        if f in self.kept_widgets:
            self.kept_widgets.remove(f)
        f.destroy()
        t.edit_reset()
        self.mark_dirty()
        self.schedule_markers()

    # ------------------------------------------------------------------ saving
    def write_back(self):
        self.apply_cell_edits()
        body = self.doc.element.body
        sect = body.find(qn("w:sectPr"))
        for child in list(body):
            if child is not sect:
                body.remove(child)

        def place(el):
            if sect is not None:
                sect.addprevious(el)
            else:
                body.append(el)

        t = self.text
        self._layout = self.list_layout()
        last = int(t.index("end-1c").split(".")[0])
        for line in range(1, last + 1):
            ls, le = f"{line}.0", f"{line}.end"
            windows = [v for _k, v, _i in t.dump(ls, le, window=True)]
            content = t.get(ls, le)
            if windows:
                for w in windows:
                    el = self.kept.get(str(w))
                    if el is not None:
                        place(el)
                if content.strip():
                    self.build_paragraph(line, place)
                continue
            if line == last and not content and self.para_of_line(line) is None:
                continue
            self.build_paragraph(line, place)

    def build_paragraph(self, line, place):
        t = self.text
        p = OxmlElement("w:p")
        info = self.para_info.get(self.para_of_line(line))
        if info and info.get("pPr") is not None:
            p.append(copy.deepcopy(info["pPr"]))
        place(p)
        para = Paragraph(p, self.doc._body)
        style = info["style"] if info else "Normal"
        if not info or info.get("style_changed") or info.get("pPr") is None:
            try:
                para.style = style
            except Exception:
                pass
        if info and info.get("align_changed"):
            para.alignment = info["align"]
        if info and info.get("list_changed"):
            pPr = p.get_or_add_pPr()
            pPr._remove_numPr()
            pPr._remove_ind()
            nid = None
            if info.get("list"):
                nid = info.get("num_id") or self._num_for(info, self._layout.get(line, (None, None))[1])
            elif self.style_numpr(style):
                nid = 0   # numId 0 = "no list", overriding a list style
            if nid is not None:
                numPr = pPr.get_or_add_numPr()
                numPr.get_or_add_ilvl().val = info.get("level", 0) if nid else 0
                numPr.get_or_add_numId().val = nid
        if info and info.get("indent_changed") and not info.get("list"):
            para.paragraph_format.left_indent = Inches(0.5 * info["indent"]) if info["indent"] else None
        eb, ei, ehs = self.style_eff(style)
        for a, b, tags in self.segments(f"{line}.0", f"{line}.end"):
            s = t.get(a, b)
            if not s:
                continue
            run = para.add_run(s.replace(LINEBREAK, "\n"))
            rid = next((int(x[4:]) for x in tags if x.startswith("rpr_")), None)
            base = (eb, ei, False, ehs)
            base_fg = base_hl = None
            if rid in self.rpr_info:
                rpr, ob, oi, ou, ohs, base_fg, base_hl = self.rpr_info[rid]
                rpr = copy.deepcopy(rpr)
                run._r.insert(0, rpr)
                if "restyled" in tags:
                    for ch in list(rpr):
                        if local(ch.tag) in RUN_FORMAT_TAGS:
                            rpr.remove(ch)
                    base = (eb, ei, ou, ehs)
                else:
                    base = (ob, oi, ou, ohs)
            fg = next((x[3:] for x in tags if x.startswith("fg_")), None)
            if fg != base_fg:
                run.font.color.rgb = RGBColor.from_string(fg) if fg else None
            hl = next((x[3:] for x in tags if x.startswith("hl_")), None)
            if hl != base_hl:
                run.font.highlight_color = getattr(WD_COLOR_INDEX, hl) if hl else None
            cb, ci, cu, chs = "b" in tags, "i" in tags, "u" in tags, self.hs_of(tags)
            if cb != base[0]:
                run.bold = cb
            if ci != base[1]:
                run.italic = ci
            if cu != base[2]:
                run.underline = cu
            if chs != base[3]:
                run.font.size = Pt(chs / 2)

    def _abstract_id(self, kind):
        """Create (once) a 9-level list definition: bullets or 1. / a. / i. numbering."""
        if kind in self.abs_ids:
            return self.abs_ids[kind]
        numbering = self._numbering(create=True)
        ids = [int(a.get(qn("w:abstractNumId"))) for a in numbering.findall(qn("w:abstractNum"))]
        aid = max(ids, default=-1) + 1
        absn = OxmlElement("w:abstractNum")
        absn.set(qn("w:abstractNumId"), str(aid))
        mlt = OxmlElement("w:multiLevelType")
        mlt.set(qn("w:val"), "hybridMultilevel")
        absn.append(mlt)
        for i in range(9):
            lvl = OxmlElement("w:lvl")
            lvl.set(qn("w:ilvl"), str(i))
            vals = (("w:start", "1"),
                    ("w:numFmt", "bullet" if kind == "bullet" else NEW_NUM_FORMATS[i % 3]),
                    ("w:lvlText", BULLET_GLYPHS[i % 3] if kind == "bullet" else f"%{i + 1}."),
                    ("w:lvlJc", "left"))
            for tag, v in vals:
                el = OxmlElement(tag)
                el.set(qn("w:val"), v)
                lvl.append(el)
            ppr, ind = OxmlElement("w:pPr"), OxmlElement("w:ind")
            ind.set(qn("w:left"), str(720 * (i + 1)))
            ind.set(qn("w:hanging"), "360")
            ppr.append(ind)
            lvl.append(ppr)
            absn.append(lvl)
        first_num = numbering.find(qn("w:num"))
        if first_num is not None:
            first_num.addprevious(absn)
        else:
            numbering.append(absn)
        self.abs_ids[kind] = aid
        return aid

    def _num_for(self, info, key):
        """numId to use for a list paragraph created in xGenDoc."""
        numbering = self._numbering(create=True)
        if info["list"] == "bullet":
            if self.bullet_num is None:
                self.bullet_num = numbering.add_num(self._abstract_id("bullet")).numId
            return self.bullet_num
        if key not in self.block_nums:   # each numbered list starts again at 1
            num = numbering.add_num(self._abstract_id("number"))
            for i in range(9):
                num.add_lvlOverride(ilvl=i).add_startOverride(1)
            self.block_nums[key] = num.numId
        return self.block_nums[key]

    # ---------------------------------------------------------------- printing
    def print_doc(self):
        """Render the document as a print-ready web page and open the browser's print dialog."""
        try:
            page = self.export_html(auto_print=True)
            folder = os.path.join(tempfile.gettempdir(), "xGenDoc")
            os.makedirs(folder, exist_ok=True)
            name = os.path.splitext(os.path.basename(self.path))[0] if self.path else "Untitled"
            out = os.path.join(folder, re.sub(r"[^\w\- ]", "_", name) + "_print.html")
            with open(out, "w", encoding="utf-8") as fh:
                fh.write(page)
            os.startfile(out)
            self.status.set("  Opened in your browser - choose a printer (or 'Save as PDF') and click Print.")
        except Exception as ex:
            messagebox.showerror(APP, f"Could not prepare the document for printing:\n{ex}")

    @staticmethod
    def _esc(s):
        return htmllib.escape(s).replace(LINEBREAK, "<br>")

    def _span(self, text, tags, heading=False):
        css = []
        if "b" in tags:
            css.append("font-weight:bold")
        if "i" in tags:
            css.append("font-style:italic")
        if "u" in tags:
            css.append("text-decoration:underline")
        css.append(f"font-size:{self.hs_of(tags) / 2:g}pt")
        fg = next((x[3:] for x in tags if x.startswith("fg_")), None)
        if fg:
            css.append(f"color:#{fg}")
        elif heading:
            css.append("color:#1F3864")
        hl = next((x[3:] for x in tags if x.startswith("hl_")), None)
        if hl:
            css.append(f"background-color:{HL_COLORS.get(hl, '#FFFF00')}")
        return f'<span style="{";".join(css)}">{self._esc(text)}</span>'

    def _runs_html(self, p_el):
        """HTML for the runs of a Word paragraph element (used for table cells)."""
        para = Paragraph(p_el, self.doc._body)
        out = []
        for item in para.iter_inner_content():
            for run in (item.runs if hasattr(item, "runs") else [item]):
                css = []
                if run.bold:
                    css.append("font-weight:bold")
                if run.italic:
                    css.append("font-style:italic")
                if run.underline:
                    css.append("text-decoration:underline")
                if run.font.size is not None:
                    css.append(f"font-size:{run.font.size.pt:g}pt")
                try:
                    if run.font.color and run.font.color.type is not None and run.font.color.rgb is not None:
                        css.append(f"color:#{run.font.color.rgb}")
                    if run.font.highlight_color is not None and run.font.highlight_color.name in HL_COLORS:
                        css.append(f"background-color:{HL_COLORS[run.font.highlight_color.name]}")
                except Exception:
                    pass
                txt = htmllib.escape(run.text).replace("\n", "<br>")
                out.append(f'<span style="{";".join(css)}">{txt}</span>' if css else txt)
        return "".join(out)

    def _table_html(self, el):
        rows = el.findall(qn("w:tr"))
        grid = []          # per row: list of (grid col, tc, colspan, vmerge)
        for tr in rows:
            col, cells = 0, []
            for tc in tr.findall(qn("w:tc")):
                tcPr = tc.find(qn("w:tcPr"))
                span, vm = 1, None
                if tcPr is not None:
                    gs = tcPr.find(qn("w:gridSpan"))
                    if gs is not None and (gs.get(qn("w:val")) or "1").isdigit():
                        span = int(gs.get(qn("w:val")))
                    v = tcPr.find(qn("w:vMerge"))
                    if v is not None:
                        vm = v.get(qn("w:val")) or "continue"
                cells.append((col, tc, span, vm))
                col += span
            grid.append(cells)
        out = ['<table class="t">']
        for r, cells in enumerate(grid):
            out.append("<tr>")
            for col, tc, span, vm in cells:
                if vm == "continue":
                    continue
                rowspan = 1
                if vm == "restart":
                    for nxt in grid[r + 1:]:
                        if any(c == col and v == "continue" for c, _t, _s, v in nxt):
                            rowspan += 1
                        else:
                            break
                parts = []
                for child in tc:
                    if local(child.tag) == "p":
                        parts.append(self._runs_html(child) or "&nbsp;")
                    elif local(child.tag) == "tbl":
                        parts.append(self._table_html(child))
                attrs = (f' colspan="{span}"' if span > 1 else "") + (f' rowspan="{rowspan}"' if rowspan > 1 else "")
                fill = self.cell_fill(tc)
                if fill:
                    attrs += f' style="background-color:#{fill}"'
                out.append(f"<td{attrs}>{'<br>'.join(parts) or '&nbsp;'}</td>")
            out.append("</tr>")
        out.append("</table>")
        return "".join(out)

    def _picture_html(self, el):
        out = []
        for blip in el.iter(qn("a:blip")):
            try:
                part = self.doc.part.related_parts[blip.get(qn("r:embed"))]
                data = base64.b64encode(part.blob).decode()
                width = ""
                ext = next((e for e in el.iter(qn("wp:extent"))), None)
                if ext is not None and ext.get("cx"):
                    width = f' style="width:{int(ext.get("cx")) / 914400:.2f}in"'
                out.append(f'<img src="data:{part.content_type};base64,{data}"{width}>')
            except Exception:
                pass
        return "".join(out)

    def export_html(self, auto_print=False):
        self.apply_cell_edits()
        t = self.text
        layout = self.list_layout()
        body = []
        last = int(t.index("end-1c").split(".")[0])
        for line in range(1, last + 1):
            ls, le = f"{line}.0", f"{line}.end"
            for w in [v for _k, v, _i in t.dump(ls, le, window=True)]:
                el = self.kept.get(str(w))
                if el is None:
                    continue
                if local(el.tag) == "tbl":
                    body.append(self._table_html(el))
                else:
                    pics = self._picture_html(el)
                    txt = plain_text(el).strip()
                    if any(b.get(qn("w:type")) == "page" for b in el.iter(qn("w:br"))):
                        body.append('<div style="page-break-after:always"></div>')
                    body.append(f"<p>{pics}{'<br>' if pics and txt else ''}{htmllib.escape(txt)}</p>"
                                if pics or txt else "")
            if t.dump(ls, le, window=True) and not t.get(ls, le).strip():
                continue
            if line == last and not t.get(ls, le) and self.para_of_line(line) is None:
                continue
            info = self.para_info.get(self.para_of_line(line)) or DEFAULT_INFO
            style = info.get("style", "Normal")
            low = style.lower()
            heading = low.startswith("heading") or low in ("title", "subtitle")
            css = []
            align = ALIGN_NAMES.get(info.get("align"))
            if align and align != "left":
                css.append(f"text-align:{align}")
            if heading:
                css.append("margin-top:12pt")
            if "quote" in low:
                css.append("color:#555;font-style:italic")
            marker = ""
            if line in layout:
                lvl = info.get("level", 0)
                css.append(f"margin-left:{0.25 + 0.375 * (lvl + 1):.3f}in;text-indent:-0.3in")
                ftags = next((tags for _a, _b, tags in self.segments(ls, le)), set())
                marker = (f'<span class="m" style="font-size:{self.hs_of(ftags) / 2:g}pt">'
                          f'{htmllib.escape(layout[line][0])}</span>')
            elif info.get("indent"):
                css.append(f"margin-left:{0.5 * info['indent']:g}in")
            spans = [self._span(t.get(a, b), tags, heading) for a, b, tags in self.segments(ls, le) if t.get(a, b)]
            content = marker + "".join(spans) or "&nbsp;"
            body.append(f'<p style="{";".join(css)}">{content}</p>')
        title = htmllib.escape(os.path.basename(self.path) if self.path else "Untitled")
        script = "<script>window.addEventListener('load',()=>setTimeout(()=>window.print(),300));</script>" \
            if auto_print else ""
        return f"""<!doctype html>
<html><head><meta charset="utf-8"><title>{title}</title>
<style>
  @page {{ margin: 2.2cm; }}
  body {{ font-family: Calibri, 'Segoe UI', Arial, sans-serif; font-size: 11pt; color: #000; max-width: 6.5in; margin: 0 auto; }}
  p {{ margin: 0 0 6pt; white-space: pre-wrap; line-height: 1.25; }}
  .m {{ display: inline-block; width: 0.3in; text-indent: 0; }}
  img {{ max-width: 100%; }}
  table.t {{ border-collapse: collapse; margin: 4pt 0 10pt; width: 100%; page-break-inside: auto; }}
  table.t td {{ border: 1px solid #000; padding: 3pt 5pt; vertical-align: top; font-size: 10.5pt;
               -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  tr {{ page-break-inside: avoid; }}
  @media screen {{ body {{ margin: 30px auto; }} }}
</style></head>
<body>
{chr(10).join(b for b in body if b)}
{script}
</body></html>"""

    # ------------------------------------------------------------ file commands
    def update_title(self):
        name = os.path.basename(self.path) if self.path else "Untitled"
        self.root.title(f"{'*' if self.dirty else ''}{name} - {APP}")

    def confirm_discard(self):
        if not self.dirty:
            return True
        ans = messagebox.askyesnocancel(APP, "Do you want to save your changes?")
        if ans is None:
            return False
        if ans:
            return self.save()
        return True

    def new_doc(self, confirm=True):
        if confirm and not self.confirm_discard():
            return
        self.path = None
        self.load_document(docx.Document())

    def open_doc(self):
        if not self.confirm_discard():
            return
        path = filedialog.askopenfilename(title="Open Word document",
                                          filetypes=[("Word documents", "*.docx *.docm"), ("All files", "*.*")])
        if path:
            self.open_path(path)

    def open_path(self, path):
        try:
            doc = docx.Document(path)
        except Exception as ex:
            msg = f"Could not open:\n{path}\n\n{ex}"
            if path.lower().endswith(".doc"):
                msg += "\n\nOld-style .doc files are not supported - only .docx."
            messagebox.showerror(APP, msg)
            if self.doc is None:
                self.new_doc(confirm=False)
            return
        self.path = os.path.abspath(path)
        self.load_document(doc)

    def save(self):
        if not self.path:
            return self.save_as()
        return self.save_to(self.path)

    def save_as(self):
        path = filedialog.asksaveasfilename(title="Save as", defaultextension=".docx",
                                            initialfile=os.path.basename(self.path) if self.path else "Document.docx",
                                            filetypes=[("Word document", "*.docx")])
        if not path:
            return False
        return self.save_to(path)

    def save_to(self, path):
        try:
            self.write_back()
            self.doc.save(path)
        except PermissionError:
            messagebox.showerror(APP, f"Cannot save - the file is open in another program or read-only:\n{path}")
            return False
        except Exception as ex:
            messagebox.showerror(APP, f"Save failed:\n{ex}")
            return False
        self.path = os.path.abspath(path)
        self.dirty = False
        self.update_title()
        self.update_toolbar()
        return True

    def exit_app(self):
        if self.confirm_discard():
            self.root.destroy()

    def find(self):
        word = simpledialog.askstring("Find", "Find what:", parent=self.root)
        if not word:
            return
        t = self.text
        t.tag_remove("found", "1.0", "end")
        pos = t.search(word, "insert+1c", nocase=True, stopindex="end") or \
            t.search(word, "1.0", nocase=True, stopindex="end")
        if not pos:
            messagebox.showinfo("Find", f"'{word}' was not found.")
            return
        end = f"{pos}+{len(word)}c"
        t.tag_add("found", pos, end)
        t.tag_remove("sel", "1.0", "end")
        t.tag_add("sel", pos, end)
        t.mark_set("insert", pos)
        t.see(pos)
        t.focus_set()

    def about(self):
        msg = ("xGenDoc - a small editor for .docx files.\n\n"
               "Editable: text, bold/italic/underline, size, styles, alignment,\n"
               "table cells and cell shading.\n"
               "Pictures, equations, fields, headers and footers are kept unchanged.\n"
               f"Shift+Enter inserts a line break (shown as {LINEBREAK}).")
        logo = None
        if Image is not None and os.path.exists(LOGO_PATH):
            try:
                img = Image.open(LOGO_PATH).convert("RGB")
                img.thumbnail((220, 220), Image.LANCZOS)
                logo = ImageTk.PhotoImage(img)
            except Exception:
                logo = None
        if logo is None:
            messagebox.showinfo(APP, msg, parent=self.root)
            return
        dlg = tk.Toplevel(self.root, bg="#000000")
        dlg.title(f"About {APP}")
        dlg.transient(self.root)
        dlg.resizable(False, False)
        dlg.logo = logo                    # keep a reference, or Tk drops the image
        tk.Label(dlg, image=logo, bg="#000000", bd=0).pack(padx=30, pady=(20, 10))
        tk.Label(dlg, text=msg, justify="center", bg="#000000", fg="#ffffff",
                 font=(BASE_FAMILY, 10)).pack(padx=24, pady=(0, 12))
        tk.Button(dlg, text="OK", width=10, command=dlg.destroy).pack(pady=(0, 16))
        dlg.bind("<Return>", lambda e: dlg.destroy())
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        dlg.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_height()) // 3
        dlg.geometry(f"+{max(0, x)}+{max(0, y)}")
        dlg.grab_set()
        dlg.focus_set()


def main():
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    XGenDoc(root, sys.argv[1] if len(sys.argv) > 1 else None)
    root.mainloop()


if __name__ == "__main__":
    main()
