"""
DocViewer - A clean, ad-free Word document viewer with Page View
Dependencies: pip install python-docx
"""

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox
import os, sys

try:
    from docx import Document
except ImportError:
    print("Missing dependency. Run: pip install python-docx")
    sys.exit(1)


# ── Theme ──────────────────────────────────────────────────────────────────────
BG       = "#1C1C1E"
TOPBAR   = "#2C2C2E"
SURFACE  = "#3A3A3C"
ACCENT   = "#0A84FF"
TEXT_PRI = "#F5F5F7"
TEXT_SEC = "#8E8E93"
BORDER   = "#48484A"

PAGE_BG    = "#E8E8ED"
PAGE_WHITE = "#FFFFFF"
PAGE_TEXT  = "#1A1A1A"
PAGE_HEAD  = "#0A0A0A"

PAGE_W    = 660
PAGE_H    = 860
PAD_X     = 58
PAD_Y     = 52
CANVAS_PAD = 30


class DocViewer(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DocViewer")
        self.geometry("1060x800")
        self.minsize(750, 540)
        self.configure(bg=BG)

        self.current_file = None
        self.segments     = []
        self.pages_data   = []
        self.current_page = 0
        self.view_mode    = tk.StringVar(value="page")

        self._build_ui()
        self._bind_keys()

    # ── Build UI ───────────────────────────────────────────────────────────────
    def _build_ui(self):
        # Top bar
        bar = tk.Frame(self, bg=TOPBAR, height=52)
        bar.pack(fill="x", side="top")
        bar.pack_propagate(False)

        tk.Label(bar, text="✦ DocViewer", bg=TOPBAR, fg=TEXT_PRI,
                 font=("Georgia", 15, "bold"), padx=18).pack(side="left", pady=10)

        btn = dict(bg=ACCENT, fg="white", relief="flat",
                   font=("Helvetica", 11, "bold"), padx=14, pady=6, cursor="hand2", bd=0)
        tk.Button(bar, text="Open .docx", command=self.open_file, **btn).pack(side="right", padx=14, pady=10)

        self.file_label = tk.Label(bar, text="No file open", bg=TOPBAR,
                                   fg=TEXT_SEC, font=("Helvetica", 10))
        self.file_label.pack(side="right", padx=6)

        # Toolbar
        toolbar = tk.Frame(self, bg=TOPBAR, pady=7)
        toolbar.pack(fill="x", side="top")

        tk.Label(toolbar, text="View:", bg=TOPBAR, fg=TEXT_SEC,
                 font=("Helvetica", 10)).pack(side="left", padx=(14, 4))
        for label, val in (("📄  Page", "page"), ("📜  Scroll", "scroll")):
            tk.Radiobutton(toolbar, text=label, variable=self.view_mode, value=val,
                           command=self._switch_view,
                           bg=TOPBAR, fg=TEXT_SEC, selectcolor=BG,
                           activebackground=TOPBAR, activeforeground=ACCENT,
                           font=("Helvetica", 10), cursor="hand2").pack(side="left", padx=2)

        tk.Frame(toolbar, bg=BORDER, width=1, height=20).pack(side="left", padx=12)

        tk.Label(toolbar, text="Size:", bg=TOPBAR, fg=TEXT_SEC,
                 font=("Helvetica", 10)).pack(side="left", padx=(0, 4))
        self.font_size = tk.IntVar(value=13)
        for s in (10, 12, 13, 15, 18):
            tk.Radiobutton(toolbar, text=str(s), variable=self.font_size, value=s,
                           command=self._on_font_change,
                           bg=TOPBAR, fg=TEXT_SEC, selectcolor=BG,
                           activebackground=TOPBAR, activeforeground=ACCENT,
                           font=("Helvetica", 10), cursor="hand2").pack(side="left")

        tk.Label(toolbar, text="Search:", bg=TOPBAR, fg=TEXT_SEC,
                 font=("Helvetica", 10)).pack(side="right", padx=(0, 4))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self._search())
        tk.Entry(toolbar, textvariable=self.search_var,
                 bg=SURFACE, fg=TEXT_PRI, insertbackground=TEXT_PRI,
                 relief="flat", font=("Helvetica", 11), width=18
                 ).pack(side="right", padx=14, ipady=3)

        # Status bar
        self.status = tk.Label(self, text="Open a .docx file to begin  ·  100% ad-free",
                               bg=SURFACE, fg=TEXT_SEC, font=("Helvetica", 9),
                               anchor="w", padx=12, pady=4)
        self.status.pack(fill="x", side="bottom")

        # Page nav bar
        self.nav_bar = tk.Frame(self, bg=TOPBAR, pady=6)

        nb = dict(bg=SURFACE, fg=TEXT_PRI, relief="flat",
                  font=("Helvetica", 11), padx=14, pady=4, cursor="hand2", bd=0)
        tk.Button(self.nav_bar, text="◀  Prev", command=self.prev_page, **nb).pack(side="left", padx=14)
        tk.Button(self.nav_bar, text="Next  ▶", command=self.next_page, **nb).pack(side="right", padx=14)
        self.page_label = tk.Label(self.nav_bar, text="", bg=TOPBAR,
                                   fg=TEXT_SEC, font=("Helvetica", 10))
        self.page_label.pack(side="left")

        # Main area
        self.main_frame = tk.Frame(self, bg=BG)
        self.main_frame.pack(fill="both", expand=True)

        self._build_page_view()
        self._build_scroll_view()
        self._switch_view()

    def _build_page_view(self):
        self.page_frame = tk.Frame(self.main_frame, bg=PAGE_BG)
        self.page_canvas = tk.Canvas(self.page_frame, bg=PAGE_BG, highlightthickness=0)
        self.page_canvas.pack(fill="both", expand=True)
        self.page_canvas.bind("<Configure>", lambda _: self._render_page())

    def _build_scroll_view(self):
        self.scroll_frame = tk.Frame(self.main_frame, bg=BG)
        sb = tk.Scrollbar(self.scroll_frame, bg=TOPBAR, troughcolor=BG, relief="flat", width=10)
        sb.pack(side="right", fill="y")
        self.text = tk.Text(
            self.scroll_frame,
            bg=BG, fg=TEXT_PRI, font=("Georgia", 13),
            wrap="word", relief="flat", padx=48, pady=24,
            spacing1=4, spacing3=4, selectbackground=ACCENT,
            insertbackground=TEXT_PRI, yscrollcommand=sb.set, state="disabled",
        )
        self.text.pack(fill="both", expand=True)
        sb.config(command=self.text.yview)
        self._setup_scroll_tags(13)

    def _setup_scroll_tags(self, s):
        self.text.tag_config("h1", font=("Georgia", s+9, "bold"), foreground=TEXT_PRI, spacing1=14, spacing3=6)
        self.text.tag_config("h2", font=("Georgia", s+4, "bold"), foreground=TEXT_PRI, spacing1=10, spacing3=4)
        self.text.tag_config("h3", font=("Georgia", s+1, "bold"), foreground=TEXT_SEC, spacing1=8)
        self.text.tag_config("bold",       font=("Georgia", s, "bold"))
        self.text.tag_config("italic",     font=("Georgia", s, "italic"))
        self.text.tag_config("bolditalic", font=("Georgia", s, "bold italic"))
        self.text.tag_config("sep",        foreground=BORDER)
        self.text.tag_config("highlight",  background=ACCENT, foreground="white")

    # ── View switching ─────────────────────────────────────────────────────────
    def _switch_view(self):
        if self.view_mode.get() == "page":
            self.scroll_frame.pack_forget()
            self.page_frame.pack(fill="both", expand=True)
            self.nav_bar.pack(fill="x", side="bottom", before=self.main_frame)
            self._render_page()
        else:
            self.page_frame.pack_forget()
            self.nav_bar.pack_forget()
            self.scroll_frame.pack(fill="both", expand=True)

    # ── File loading ───────────────────────────────────────────────────────────
    def open_file(self):
        path = filedialog.askopenfilename(
            title="Open Word Document",
            filetypes=[("Word Documents", "*.docx"), ("All files", "*.*")]
        )
        if not path:
            return
        self.current_file = path
        self.file_label.config(text=os.path.basename(path))
        self.title(f"DocViewer  –  {os.path.basename(path)}")
        self._load_document(path)

    def _load_document(self, path):
        try:
            doc = Document(path)
        except Exception as e:
            messagebox.showerror("Error", f"Could not open file:\n{e}")
            return

        self.segments = []
        word_count = 0

        self.text.config(state="normal")
        self.text.delete("1.0", "end")

        for para in doc.paragraphs:
            raw   = para.text
            style = para.style.name if para.style else ""

            if not raw.strip():
                self.text.insert("end", "\n")
                self.segments.append(("", "blank"))
                continue

            word_count += len(raw.split())

            if "Heading 1" in style:
                self.text.insert("end", raw + "\n", "h1")
                self.text.insert("end", "─" * 52 + "\n", "sep")
                self.segments.append((raw, "h1"))
                self.segments.append(("─" * 52, "sep"))
            elif "Heading 2" in style:
                self.text.insert("end", raw + "\n", "h2")
                self.segments.append((raw, "h2"))
            elif "Heading 3" in style:
                self.text.insert("end", raw + "\n", "h3")
                self.segments.append((raw, "h3"))
            else:
                runs = self._para_runs(para)
                for txt, tag in runs:
                    self.text.insert("end", txt, tag if tag else "")
                self.text.insert("end", "\n")
                self.segments.append((runs, "runs"))

            self.text.insert("end", "\n")
            self.segments.append(("", "blank"))

        self.text.config(state="disabled")
        self._paginate()
        self.current_page = 0
        self._render_page()

        n = len(self.pages_data)
        self.status.config(
            text=f"{os.path.basename(path)}  ·  {n} page{'s' if n!=1 else ''}  ·  ~{word_count} words  ·  100% ad-free"
        )

    def _para_runs(self, para):
        out = []
        for run in para.runs:
            if not run.text:
                continue
            b, i = run.bold, run.italic
            tag = "bolditalic" if (b and i) else ("bold" if b else ("italic" if i else ""))
            out.append((run.text, tag))
        return out or [(para.text, "")]

    # ── Pagination ─────────────────────────────────────────────────────────────
    def _paginate(self):
        fs = self.font_size.get()
        avail_h = PAGE_H - 2 * PAD_Y - 30   # leave room for footer
        avail_w = PAGE_W - 2 * PAD_X

        pages, page, used = [], [], 0

        def seg_height(seg):
            txt, tag = seg if not isinstance(seg[0], list) else ("", "runs")
            lh_base = fs + 8
            if tag == "blank":
                return int(lh_base * 0.6)
            if tag == "runs":
                total_chars = sum(len(t) for t, _ in seg[0])
                chars_per_line = max(1, avail_w // (fs * 0.6))
                lines = max(1, (total_chars + chars_per_line - 1) // chars_per_line)
                return int(lines * lh_base * 1.35)
            if tag == "sep":
                return int(lh_base * 0.7)
            mult   = {"h1": 1.9, "h2": 1.5, "h3": 1.25}.get(tag, 1.35)
            cpl    = max(1, avail_w // ((fs + (9 if tag=="h1" else 4 if tag=="h2" else 1)) * 0.6))
            lines  = max(1, (len(txt) + cpl - 1) // cpl)
            return int(lines * (fs + (9 if tag=="h1" else 4 if tag=="h2" else 1) + 8) * mult)

        for seg in self.segments:
            h = seg_height(seg)
            if used + h > avail_h and page:
                pages.append(page)
                page, used = [], 0
            page.append(seg)
            used += h

        if page:
            pages.append(page)

        self.pages_data = pages if pages else [[]]

    # ── Page rendering ─────────────────────────────────────────────────────────
    def _render_page(self):
        if not self.pages_data:
            return
        c  = self.page_canvas
        c.delete("all")
        cw = c.winfo_width()
        ch = c.winfo_height()
        if cw < 10:
            return

        # Scale page to always fit the canvas with padding
        scale = min(1.0,
                    (cw - 2 * CANVAS_PAD) / PAGE_W,
                    (ch - 2 * CANVAS_PAD) / PAGE_H)
        pw = int(PAGE_W * scale)
        ph = int(PAGE_H * scale)
        px = (cw - pw) // 2
        py = (ch - ph) // 2

        # Drop shadow layers
        for off, col in ((6, "#C0C0C0"), (4, "#B0B0B0"), (2, "#A8A8A8")):
            c.create_rectangle(px+off, py+off, px+pw+off, py+ph+off,
                               fill=col, outline="")
        # Page face
        c.create_rectangle(px, py, px+pw, py+ph,
                           fill=PAGE_WHITE, outline="#C8C8CC", width=1)

        # Footer page number
        idx = min(self.current_page, len(self.pages_data) - 1)
        n   = len(self.pages_data)
        c.create_text(px + pw // 2, py + ph - max(14, int(20 * scale)),
                      text=f"— {idx+1} —", fill="#AAAAAA",
                      font=("Georgia", max(8, int(10 * scale))))
        self.page_label.config(text=f"Page {idx + 1} of {n}")

        # Render content with scaled font and coordinates
        fs      = max(7, int(self.font_size.get() * scale))
        segs    = self.pages_data[idx]
        pad_x   = int(PAD_X * scale)
        pad_y   = int(PAD_Y * scale)
        x       = px + pad_x
        y       = py + pad_y
        avail_w = pw - 2 * pad_x

        for seg in segs:
            y = self._draw_seg(c, seg, x, px, y, fs, avail_w, pw, pad_x)

    def _draw_seg(self, c, seg, x, px, y, fs, avail_w=None, pw=None, pad_x=None):
        if avail_w is None:
            avail_w = PAGE_W - 2 * PAD_X
        if pw is None:
            pw = PAGE_W
        if pad_x is None:
            pad_x = PAD_X

        if isinstance(seg[0], list):
            # runs paragraph — flatten to plain text for canvas simplicity
            full = "".join(t for t, _ in seg[0])
            return self._draw_text_block(c, full, x, px, y, fs, ("Georgia", fs), PAGE_TEXT, avail_w, 1.35)

        txt, tag = seg

        if tag == "blank":
            return y + int((fs + 8) * 0.6)

        if tag == "sep":
            c.create_line(x, y + 6, px + pw - pad_x, y + 6,
                          fill="#DDDDDD", width=1)
            return y + int((fs + 8) * 0.8)

        if tag == "h1":
            f   = ("Georgia", fs + 9, "bold")
            col = PAGE_HEAD
            lmult = 1.9
        elif tag == "h2":
            f   = ("Georgia", fs + 4, "bold")
            col = PAGE_HEAD
            lmult = 1.5
        elif tag == "h3":
            f   = ("Georgia", fs + 1, "bold")
            col = "#333333"
            lmult = 1.25
        else:
            f   = ("Georgia", fs)
            col = PAGE_TEXT
            lmult = 1.35

        return self._draw_text_block(c, txt, x, px, y, fs, f, col, avail_w, lmult)

    def _draw_text_block(self, c, text, x, px, y, fs, f, col, avail_w, lmult):
        """Word-wrap and draw text; return new y position."""
        font_obj  = tkfont.Font(family=f[0], size=f[1],
                                weight=f[2] if len(f) > 2 else "normal",
                                slant="italic" if (len(f) > 2 and "italic" in f[2]) else "roman")
        lh = f[1] + 8

        words = text.split()
        line  = ""
        for word in words:
            test = (line + " " + word).strip()
            if font_obj.measure(test) > avail_w and line:
                c.create_text(x, y, text=line, anchor="nw",
                              font=f, fill=col, width=avail_w)
                y   += int(lh * lmult)
                line = word
            else:
                line = test

        if line:
            c.create_text(x, y, text=line, anchor="nw",
                          font=f, fill=col, width=avail_w)
            y += int(lh * lmult)

        return y

    # ── Page navigation ────────────────────────────────────────────────────────
    def prev_page(self):
        if self.current_page > 0:
            self.current_page -= 1
            self._render_page()

    def next_page(self):
        if self.current_page < len(self.pages_data) - 1:
            self.current_page += 1
            self._render_page()

    # ── Font change ────────────────────────────────────────────────────────────
    def _on_font_change(self):
        s = self.font_size.get()
        self.text.config(font=("Georgia", s))
        self._setup_scroll_tags(s)
        if self.segments:
            self._paginate()
        self._render_page()

    # ── Search (scroll view) ───────────────────────────────────────────────────
    def _search(self):
        self.text.tag_remove("highlight", "1.0", "end")
        query = self.search_var.get().strip()
        if not query:
            return
        start, count = "1.0", 0
        while True:
            pos = self.text.search(query, start, stopindex="end", nocase=True)
            if not pos:
                break
            end_pos = f"{pos}+{len(query)}c"
            self.text.tag_add("highlight", pos, end_pos)
            start = end_pos
            count += 1
        if count:
            first = self.text.search(query, "1.0", nocase=True)
            if first:
                self.text.see(first)
        self.status.config(text=f"Found {count} match{'es' if count!=1 else ''} for '{query}'")

    # ── Keybindings ────────────────────────────────────────────────────────────
    def _bind_keys(self):
        self.bind("<Control-o>", lambda _: self.open_file())
        self.bind("<Control-q>", lambda _: self.quit())
        self.bind("<Left>",      lambda _: self.prev_page())
        self.bind("<Right>",     lambda _: self.next_page())


if __name__ == "__main__":
    app = DocViewer()
    app.mainloop()