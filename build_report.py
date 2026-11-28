# build_report.py - fills the EEE mini-project template with the report of Group 10.
import copy, json, re, subprocess, sys, importlib
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from PIL import Image

A = "/home/claude/report_assets/"
SRC = "/home/claude/ur_cst_library/"
TEMPLATE = "/home/claude/tpl/t.docx"
sys.path.insert(0, SRC)

MEMBERS = [("Niyonkuru Donatien", "225051725"), ("Ineza Cyntia", "225057198"),
           ("Mbohoza Sano Nelson", "225086151"), ("Ishimwe Chris", "225074035"),
           ("Masengesho Hybert", "225084346"), ("Byiringiro Germie", "225069486"),
           ("Iradukunda Thisie", "225075104")]
TITLE = ("UR-CST Library Portal: Online Catalogue, Loans, Automatic Due-Date "
         "Reminders and Fine Calculation with a Python Graphical Interface")

ABSTRACT = (
    "The library of the University of Rwanda, College of Science and Technology (UR-CST) has no online "
    "catalogue: a student cannot know from a distance which books are available, late returns are "
    "charged by hand and nobody is reminded before a book is due. This mini-project, carried out by "
    "Group 10 for the module ET80363 Python Programming, builds the UR-CST Library Portal, a desktop "
    "application written in Python 3 with a graphical user interface made with tkinter. The portal "
    "serves three kinds of users. Students see every book as Available, Borrowed or Lost, borrow and "
    "return books, see the books they hold and have lost, read their messages and see exactly what they "
    "must pay. Librarians manage books, loans, payments, donations and students. Guests read free "
    "e-books and donate books. The library rules are built in: a loan lasts at most 14 days, every late "
    "day costs RWF 500, a lost book adds its cost to the student's debts, and a reminder message is "
    "sent automatically on each of the three days before the due date. The system is organised in "
    "interface, rules, analysis and data modules and uses functions, modules, lambda expressions, "
    "regular expressions, classes and the datetime module, together with NumPy and Matplotlib for the "
    "statistics and charts of the librarian's analysis page. The solution was tested with 29 automated "
    "test cases, all of which passed, and with a 17-day simulation that produced reminders on exactly "
    "the third, second and first day before the due date and fines of RWF 500 for each late day. With "
    "1,000 loans the daily reminder job runs in about 2.5 milliseconds. The main limits are that data "
    "is kept in memory while the program runs and that messages are simulated; saving to files and "
    "sending real SMS are proposed as future work.")
_words = len(ABSTRACT.split())
assert 250 <= _words <= 300, _words

# ------------------------------------------------------------ real results
import books_data, students_data, librarians_data
for m in (books_data, students_data, librarians_data):
    importlib.reload(m)
import library_logic as lg, library_analysis as an
lg._day_offset = 0
lg.send_reminders()
STATS = an.statistics()
PERF = json.load(open(A + "perf.json"))
REMIND = json.load(open(A + "reminder_table.json"))
TEST_LINES = [l for l in open("/home/claude/test_output.txt").read().splitlines()]
TESTS = []
for l in TEST_LINES:
    m = re.match(r"\s*(\d+)\. \[(PASS|FAIL)\] (.*)", l)
    if m:
        TESTS.append((int(m.group(1)), m.group(3), m.group(2)))
assert len(TESTS) == 29 and all(t[2] == "PASS" for t in TESTS)

# ----------------------------------------------------------- docx helpers
class Builder:
    def __init__(self, pages):
        self.pages = pages            # key -> page text (from previous pass)
        self.doc = docx.Document(TEMPLATE)
        self.h = [0, 0, 0]
        self.fig = 0
        self.tab = 0
        self.toc = []                 # (level, number, title, key)
        self.figs = []                # (n, caption)
        self.tabs = []
        self.body = self.doc.element.body

    # --- low level
    def style(self, p, sid):
        pPr = p._p.get_or_add_pPr()
        old = pPr.find(qn("w:pStyle"))
        if old is not None:
            pPr.remove(old)
        el = OxmlElement("w:pStyle"); el.set(qn("w:val"), sid)
        pPr.insert(0, el)

    def runs(self, p, text, size=None, bold=None, italic=None, font=None):
        """Add text with **bold**, _italic_ and `code` marks."""
        for part in re.split(r"(\*\*.+?\*\*|`.+?`|__.+?__|\[\[.+?\|.*?\]\])", text):
            if not part:
                continue
            if part.startswith("[["):
                base, sub = part[2:-2].split("|")
                r = p.add_run(base); r.italic = True
                r2 = p.add_run(sub); r2.italic = True; r2.font.subscript = True
                continue
            if part.startswith("**"):
                r = p.add_run(part[2:-2]); r.bold = True
            elif part.startswith("__"):
                r = p.add_run(part[2:-2]); r.italic = True
            elif part.startswith("`"):
                r = p.add_run(part[1:-1]); r.font.name = "Courier New"
                r._r.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Courier New")
                r.font.size = Pt((size or 11) - 1)
                continue
            else:
                r = p.add_run(part)
            if size: r.font.size = Pt(size)
            if bold is not None and not part.startswith("**"): r.bold = bold
            if italic is not None and not part.startswith("__"): r.italic = italic
            if font: r.font.name = font
        return p

    def para(self, text="", align="both", after=6, before=0, size=None,
             indent=None, keep=False, style="Normal", bold=None, italic=None):
        p = self.doc.add_paragraph()
        self.style(p, style)
        pf = p.paragraph_format
        pf.space_after = Pt(after); pf.space_before = Pt(before)
        if align == "both": p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif align == "center": p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif align == "left": p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if indent is not None: pf.left_indent = Cm(indent)
        if keep: pf.keep_with_next = True
        if text: self.runs(p, text, size, bold, italic)
        return p

    def bullets(self, items, after=3):
        for t in items:
            p = self.para(after=after)
            p.paragraph_format.left_indent = Cm(0.9)
            p.paragraph_format.first_line_indent = Cm(-0.5)
            self.runs(p, "•  " + t)
        self.para(after=2)

    def numbered(self, items):
        for i, t in enumerate(items, 1):
            p = self.para(after=3)
            p.paragraph_format.left_indent = Cm(0.9)
            p.paragraph_format.first_line_indent = Cm(-0.7)
            self.runs(p, f"{i}.  " + t)
        self.para(after=2)

    # --- headings
    def heading(self, level, text, numbered=True, key=None):
        p = self.doc.add_paragraph()
        self.style(p, f"Heading{level}")
        if numbered:
            self.h[level - 1] += 1
            for i in range(level, 3): self.h[i] = 0
            num = ".".join(str(x) for x in self.h[:level])
        else:
            num = ""
            pPr = p._p.get_or_add_pPr()
            numPr = OxmlElement("w:numPr")
            for tag, val in (("w:ilvl", "0"), ("w:numId", "0")):
                e = OxmlElement(tag); e.set(qn("w:val"), val); numPr.append(e)
            pPr.append(numPr)
            ind = OxmlElement("w:ind"); ind.set(qn("w:start"), "0"); ind.set(qn("w:hanging"), "0")
            pPr.append(ind)
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        rf = r._r.get_or_add_rPr().rFonts
        rf.set(qn("w:hAnsi"), "Times New Roman"); rf.set(qn("w:cs"), "Times New Roman")
        r.font.size = Pt({1: 14, 2: 12, 3: 11}[level])
        self.toc.append((level, num, text, key or f"H:{num}:{text}"))
        return p

    def h1(self, t, **k): return self.heading(1, t, **k)
    def h2(self, t, **k): return self.heading(2, t, **k)
    def h3(self, t, **k): return self.heading(3, t, **k)

    # --- figures, tables, equations
    def figure(self, path, caption, width=14.5, crop=None):
        self.fig += 1
        if crop:
            im = Image.open(path).crop(crop); path = path.replace(".png", "_c.png"); im.save(path)
        p = self.doc.add_paragraph(); self.style(p, "Normal")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_after = Pt(2)
        p.add_run().add_picture(path, width=Cm(width))
        c = self.doc.add_paragraph(); self.style(c, "Figurtext")
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraph_format.space_after = Pt(10)
        r = c.add_run(f"Fig. {self.fig}. {caption}"); r.italic = False
        self.figs.append((self.fig, caption))
        return self.fig

    def table(self, caption, header, rows, widths, size=9, align=None, label=None):
        if label is None:
            self.tab += 1
        c = self.doc.add_paragraph(); self.style(c, "Figurtext")
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraph_format.keep_with_next = True
        c.paragraph_format.space_before = Pt(6); c.paragraph_format.space_after = Pt(4)
        r = c.add_run(f"Table {label or self.tab}. {caption}"); r.italic = True
        if label is None:
            self.tabs.append((self.tab, caption))
        t = self.doc.add_table(rows=1 + len(rows), cols=len(header))
        t.alignment = 1
        tblPr = t._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{edge}")
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4"); e.set(qn("w:color"), "8CA3B8")
            borders.append(e)
        tblPr.append(borders)
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
        for ri, row in enumerate([header] + rows):
            tr = t.rows[ri]
            if ri == 0:
                trPr = tr._tr.get_or_add_trPr()
                th = OxmlElement("w:tblHeader"); trPr.append(th)
            cs = OxmlElement("w:cantSplit"); tr._tr.get_or_add_trPr().append(cs)
            for ci, val in enumerate(row):
                cell = tr.cells[ci]
                cell.width = Cm(widths[ci])
                tcPr = cell._tc.get_or_add_tcPr()
                if ri == 0:
                    sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear")
                    sh.set(qn("w:fill"), "DCE6F1"); tcPr.append(sh)
                p = cell.paragraphs[0]; self.style(p, "Normal")
                pf = p.paragraph_format; pf.space_after = Pt(1); pf.space_before = Pt(1)
                pf.line_spacing = 1.0
                if align and align[ci] == "c": p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif align and align[ci] == "r": p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                self.runs(p, str(val), size=size, bold=True if ri == 0 else None)
                if len(rows) <= 14 and ri < len(rows): pf.keep_with_next = True
        self.para(after=4)
        return self.tab

    def eq(self, parts, number):
        p = self.doc.add_paragraph(); self.style(p, "Normal")
        pf = p.paragraph_format; pf.space_after = Pt(6); pf.space_before = Pt(4)
        pf.tab_stops.add_tab_stop(Cm(8), WD_TAB_ALIGNMENT.CENTER)
        pf.tab_stops.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run("\t")
        for text, kind in parts:
            r = p.add_run(text)
            if kind == "sub": r.font.subscript = True; r.italic = True
            elif kind == "i": r.italic = True
        p.add_run(f"\t({number})")

    def code(self, title, text):
        self.h2(title, numbered=False, key=f"H:code:{title}")
        p = self.doc.add_paragraph(); self.style(p, "Normal")
        pf = p.paragraph_format; pf.line_spacing = 1.0; pf.space_after = Pt(6)
        pPr = p._p.get_or_add_pPr()
        sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:fill"), "F3F6F9"); pPr.append(sh)
        lines = text.rstrip("\n").split("\n")
        for i, ln in enumerate(lines):
            r = p.add_run(ln)
            r.font.name = "Courier New"; r.font.size = Pt(7)
            r._r.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Courier New")
            if i < len(lines) - 1: r.add_break()

    def pagebreak(self):
        p = self.doc.add_paragraph(); self.style(p, "Normal")
        p.add_run().add_break(docx.enum.text.WD_BREAK.PAGE)

    # --- front matter filling
    def set_text(self, p, text):
        runs = p.runs
        if runs:
            runs[0].text = text
            for r in runs[1:]: r._r.getparent().remove(r._r)
        else:
            p.add_run(text)

    def fill_cover(self, kids):
        t = self.doc.tables[0]
        # title
        c = t.rows[0].cells[0].paragraphs[0]
        self.set_text(c, TITLE); c.runs[0].font.size = Pt(15); c.runs[0].bold = True
        for ri in (2, 4):   # exact heights would cut the text
            t.rows[ri]._tr.find(".//" + qn("w:trHeight")).set(qn("w:hRule"), "atLeast")
        # group number
        p = t.rows[2].cells[0].paragraphs[0]
        for r in p.runs[1:]: r._r.getparent().remove(r._r)
        p.runs[0].text = ""
        r = p.add_run("Group Number: "); r.bold = True; r.italic = True; r.font.size = Pt(16)
        r = p.add_run("GROUP 10"); r.bold = True; r.font.size = Pt(16)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # students
        cell = t.rows[3].cells[0]
        for extra in cell.paragraphs[1:]: extra._p.getparent().remove(extra._p)
        p = cell.paragraphs[0]
        for r in list(p.runs): r._r.getparent().remove(r._r)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("Students: Names & Reg. Number"); r.bold = True; r.italic = True; r.font.size = Pt(13)
        for n, (name, reg) in enumerate(MEMBERS, 1):
            q = cell.add_paragraph(); q.alignment = WD_ALIGN_PARAGRAPH.CENTER
            q.paragraph_format.space_after = Pt(0); q.paragraph_format.line_spacing = 1.0
            rr = q.add_run(f"{n}. {name} - {reg}"); rr.font.size = Pt(12)
        p = t.rows[5].cells[0].paragraphs[0]
        self.set_text(p, "November 2026, Academic Year 2026-2027")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # Abstract: replace template instructions
        ab = kids[14]
        self.set_text(docx.text.paragraph.Paragraph(ab, self.doc._body), ABSTRACT)
        pp = docx.text.paragraph.Paragraph(ab, self.doc._body)
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pp.paragraph_format.space_after = Pt(8)
        kw = copy.deepcopy(ab)
        ab.addnext(kw)
        kp = docx.text.paragraph.Paragraph(kw, self.doc._body)
        self.set_text(kp, "")
        for r in list(kp.runs): r._r.getparent().remove(r._r)
        rr = kp.add_run("Keywords: "); rr.bold = True
        kp.add_run("Python, tkinter, library management, due-date reminders, fines, NumPy, Matplotlib, UR-CST.")

    def entry(self, text, page, style="TOC1", indent=0, bold=False):
        p = self.doc.add_paragraph(); self.style(p, style)
        pf = p.paragraph_format; pf.space_after = Pt(2); pf.space_before = Pt(0)
        pf.line_spacing = 1.0
        pf.left_indent = Cm(indent)
        pf.tab_stops.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        r = p.add_run(text + "\t" + str(page)); r.font.size = Pt(10.5); r.bold = bold
        return p


def make(pages, out):
    b = Builder(pages)
    d = b.doc
    kids = list(b.body)
    sect92 = copy.deepcopy(kids[92])
    # fill cover/abstract while original indexes are valid
    b.fill_cover(kids)
    abstract_kw = None
    # remove template instruction paragraphs of the abstract (15, 16) and TOC text (20)
    for i in (2, 4, 5, 7, 9, 15, 16, 20, 21):
        kids[i].getparent().remove(kids[i])
    # remove template body (31..105) except final sectPr
    for i in list(range(31, 106)):
        kids[i].getparent().remove(kids[i])

    # --------------------------------------------------------- main body
    P, B = b.para, b.bullets
    b.h1("Introduction")
    P("This report presents the mini-project of Group 10 for the module ET80363 Python Programming, "
      "Year Two, Electronics and Telecommunication Engineering (ETE), Academic Year 2026-2027. The project "
      "solves a real problem of our own college: the library of the University of Rwanda, College of "
      "Science and Technology (UR-CST) cannot be consulted online, late returns are charged by hand and "
      "students are not reminded before a book is due. The solution is the **UR-CST Library Portal**, a "
      "Python program with a graphical user interface (GUI) that shows the catalogue, manages loans and "
      "calculates fines and reminders automatically. Each section starts with a short introduction so "
      "that the reader always knows what comes next.")
    b.h2("Background")
    P("The UR-CST library lends books in many fields: mathematics, physics, engineering, chemistry, "
      "geography, architecture, arts and fiction. The library rules are simple and are used throughout "
      "this project: a student keeps a book for at most **14 days**; after the due date every late day "
      "costs **RWF 500**; a student who loses a book must pay its cost, which is recorded in the student's "
      "debts of the school system; and the student must be reminded before the due date. Only students "
      "registered by a librarian may borrow. Visitors (guests) cannot borrow, but they may read free "
      "e-books and donate books.")
    b.h2("Problem statement")
    P("The existing practice is a paper register. The problem and its scope, as observed by the group, are:")
    B(["**No online catalogue.** A student cannot check from a phone or a computer which books are "
       "available, so a trip to the library may be wasted.",
       "**No visible status.** Students cannot see which books are borrowed, which are lost and what "
       "they themselves hold or owe.",
       "**No reminders.** Students forget the return date and are charged RWF 500 for each late day.",
       "**Manual calculation.** Fines and the cost of lost books are calculated by hand and passed to the "
       "school system by hand, so mistakes are easy.",
       "**Slow work for librarians.** Finding who holds which book, and when it must come back, means "
       "searching the register."])
    P("The problem is worth solving because students lose time and money, a book that is lost or kept too "
      "long is not available to other students, and the library cannot follow its own rules reliably "
      "without a central record. The scope covers three groups of users (students, librarians and guests) "
      "and the full life of a book: recording, searching, lending, returning, losing and donating.")
    b.h2("Objectives")
    P("The **general objective** is to build a Python portal that lets students see the library "
      "catalogue and their own situation, and that applies the library rules automatically. The "
      "**specific objectives** are measurable and are checked in Chapter 4:")
    b.numbered([
        "Show every book with its status (Available, Borrowed or Lost) and allow searching and sorting.",
        "Set the due date automatically to 14 days after lending and limit a student to 3 books.",
        "Send a reminder message on each of the 3 days before the due date, once per day.",
        "Calculate the fine as RWF 500 for each late day and record it in the student's debts.",
        "Record a lost book, add its cost to the student's debts and notify the librarians.",
        "Let each student see the books held, the books lost, the messages received and the amount to pay.",
        "Provide a graphical user interface for students, librarians and guests.",
        "Analyse the library with NumPy and Matplotlib and prove the behaviour with automated tests."])
    b.h2("Scope, assumptions and limits")
    P("**The project will:** run on one computer with a graphical interface; keep the catalogue, loans, "
      "debts and messages in memory with imaginary sample data; calculate due dates, fines and reminders; "
      "show statistics and charts. **It will not:** save data to disk between runs (file handling comes "
      "later in the course), send real SMS or e-mail (messages are simulated and logged), or connect "
      "directly to the finance system of the university (the debt is only recorded). **Assumptions:** the "
      "computer date is correct; students are registered only by librarians; a student holds at most 3 "
      "books (assumed value, easy to change); all books, students and librarians are imaginary samples.")
    b.h2("Organisation of the report")
    P("Chapter 2 reviews the library concepts, the existing solutions and the Python tools used. Chapter 3 "
      "describes the method: architecture, data, algorithms, interface and tests. Chapter 4 gives the "
      "experiments, results and discussion. Chapter 5 concludes and proposes future work. The mini-project "
      "guidelines of the college are covered as follows: title (cover page), problem description (Section "
      "1.2), existing solutions (Section 2.2), proposed solution (Chapter 3), innovation and expected "
      "outcomes (Section 2.4), technical specifications (Section 3.8), feasibility and resources (Section "
      "3.8), project scope (Section 1.4) and references and supporting documents (References and "
      "Appendices).")

    # ---------------------------------------------------------- chapter 2
    b.h1("Theory (or literature review)")
    P("This chapter presents the library concepts and equations used by the portal, compares the existing "
      "ways of keeping track of books, and explains the Python tools that were chosen.")
    b.h2("Library circulation concepts and equations")
    P("A library lends an item for a **loan period**. The **due date** is the last day on which the book "
      "may be returned without a fine. A **fine** is a payment charged for each day after the due date, "
      "and a **reminder** is a message sent before the due date so that the borrower can return the book "
      "in time. For UR-CST the rules are written as equations that the program uses directly [2], [3]. "
      "The due date is calculated from the lending date, Eq. (1); the days left are the difference "
      "between the due date and today, Eq. (2); the fine is zero until the book is late and then grows by "
      "RWF 500 for each late day, Eq. (3); and a reminder is due when the number of days left is 3, 2 or "
      "1, Eq. (4).")
    b.eq([("d", "i"), ("due", "sub"), (" = d", "i"), ("loan", "sub"), (" + 14 days", None)], 1)
    b.eq([("n", "i"), ("left", "sub"), (" = d", "i"), ("due", "sub"), (" − d", "i"), ("today", "sub"), (" (days)", None)], 2)
    b.eq([("F = 500 × max(0, −n", "i"), ("left", "sub"), (")  RWF", None)], 3)
    b.eq([("reminder ⇔ n", "i"), ("left", "sub"), (" ∈ {3, 2, 1}", None)], 4)
    P("where [[d|loan]] is the lending date, [[d|due]] the due date, [[d|today]] the date of the check, [[n|left]] the "
      "number of days left (negative when the book is late) and [[F|]] the fine in Rwandan francs (RWF). "
      "Example: a book due on 10 December and checked on 13 December has [[n|left]] = −3, so F = 500 × 3 = "
      "RWF 1,500. Each reminder is remembered, so a student receives one message for each of the three "
      "days and never the same message twice.", after=8)
    b.h2("Existing solutions")
    P("Table 1 compares the ways in which a library can keep track of its books. The first line "
      "describes the current practice at the UR-CST library as observed by the group.")
    b.table("Comparison of existing ways to manage library loans.",
            ["Solution", "Strengths", "Weaknesses"],
            [["Paper register and manual follow-up (current practice)",
              "No cost, no computer needed, easy for librarians to start.",
              "Slow search, no online list for students, no reminders, fines calculated by hand, "
              "mistakes are easy."],
             ["Spreadsheet list of books",
              "Simple, free, can be sorted and filtered.",
              "No login roles, no due-date logic, no automatic messages, students cannot use it "
              "without receiving the file."],
             ["Full library systems, for example Koha, an open-source library system [9]",
              "Complete features, used by many libraries.",
              "Needs a server, installation and administration skills; too large for a second-year "
              "Python mini-project; students cannot easily study or change it."]],
            [4.2, 5.2, 6.6])
    P("These solutions are inadequate for UR-CST because they either give students neither a catalogue nor "
      "reminders (paper, spreadsheet) or they are too heavy to build and maintain in a student project "
      "(full systems). A small Python portal fills the gap: it is free, easy to understand and made "
      "for the exact rules of the UR-CST library.")
    b.h2("Python tools used")
    P("All tools below belong to Python 3 or to widely used libraries and were taught or introduced in "
      "Units 1 to 5 of the module [2].")
    b.h3("Functions and modules")
    P("A function is a named block of code that performs one job and may return a value [1]. The portal "
      "has one function for each job (for example `borrow_book()`, `return_book()`, `send_reminders()`), "
      "so that every rule is written once and reused by the interface and by the tests. A module is a "
      "Python file that other files import. The data are placed in three modules, "
      "`books_data`, `students_data` and `librarians_data`, imported with `import ... as ...`.")
    b.h3("Dates and times")
    P("The `datetime` module provides `date.today()`, differences between dates and `timedelta` objects "
      "for date arithmetic [4]. Eq. (1) is `today + timedelta(days=14)` and Eq. (2) is the `.days` of a "
      "difference of two dates. The method `strftime()` writes a date as text, for example 05-Dec-2026.")
    b.h3("Regular expressions")
    P("The `re` module checks that typed text has the right pattern [6]. The portal uses it for "
      "the 9-digit registration number, the phone number (`07x` followed by seven digits) and the e-mail "
      "address, so that wrong data are refused before they are stored.")
    b.h3("Lambda expressions and sorting")
    P("A lambda is a small anonymous function. Each sorting option of the catalogue (subject, A-Z, Z-A, "
      "oldest, newest, code, author) is a lambda that gives the sorting key of a book, and `sorted()` uses "
      "it. Adding a new sorting option needs one new line.")
    b.h3("Classes and the tkinter interface")
    P("A class is a blueprint for objects with shared behaviour [1]. `tkinter` is the standard Python "
      "interface to the Tcl/Tk graphical toolkit [5]. Every page (tab) of the portal is a class derived "
      "from a tkinter frame, with a method `refresh()` that redraws its table from the data.")
    b.h3("NumPy and Matplotlib")
    P("NumPy provides fast arrays and statistics [7]; Matplotlib draws charts [8]. The librarian's "
      "analysis page uses NumPy for the mean, median and standard deviation of the book costs, Eq. (5) "
      "and Eq. (6), and Matplotlib for four charts embedded in the window.")
    b.eq([("x̄ = (1/N) ", None), ("Σ", None), (" x", "i"), ("k", "sub")], 5)
    b.eq([("σ = √[ (1/N) ", None), ("Σ", None), (" (x", "i"), ("k", "sub"), (" − x̄)² ]", None)], 6)
    P("where [[x|k]] is the cost of book k, N the number of books, x̄ the mean cost and σ the standard "
      "deviation, both in RWF.")
    b.h2("Gap and innovation")
    P("The literature and the tools above show what exists but not a solution made for the UR-CST rules. "
      "The novelty of this project is the combination, in one small program that students can read and "
      "improve, of: (i) a catalogue in which every book shows its status, including lost books; (ii) an "
      "**automatic reminder on each of the three days before the due date** and a daily warning after it; "
      "(iii) automatic fine calculation and an itemised view of what the student must pay; (iv) lost-book "
      "handling that updates the debts and notifies the librarians; (v) a librarian analysis page with "
      "NumPy and Matplotlib; and (vi) a demonstration clock (\"Next day\") that proves the reminders "
      "without waiting 14 real days. A paper register only records what happened; this portal also "
      "acts. Unlike a full library system, it needs no server and its code is short enough for students "
      "to test and change. The expected benefits are fewer late returns and fines, students who know "
      "which books are available before coming to the library, faster work for librarians and a clear "
      "record of borrowed, lost and donated books.")

    # ---------------------------------------------------------- chapter 3
    b.h1("Methodology")
    P("The theory of Chapter 2 was applied in six stages. This chapter describes the stages, the "
      "architecture, the data, the algorithms, the interface and the way the solution was tested.")
    b.h2("Development approach")
    b.numbered([
        "**Requirements.** The rules and roles were written from the library practice: 14 days, RWF 500 "
        "per day, reminders, lost books, donations, registration by librarians.",
        "**Design.** Data were planned as lists and dictionaries; rules were fixed as constants; the "
        "screens of each role were sketched.",
        "**Data modules.** Imaginary sample books, students and librarians were placed in three modules.",
        "**Rules module.** All rules were written as functions without any screen code, so that they can be "
        "tested alone (`library_logic.py`).",
        "**Interface and analysis.** The tkinter windows and the NumPy/Matplotlib analysis were added on "
        "top of the rules (`library_gui.py`, `library_analysis.py`).",
        "**Testing.** Automated test cases and a day-by-day simulation checked every rule (Chapter 4)."])
    b.h2("System architecture")
    P("Fig. 1 shows the architecture. The three kinds of users work through the interface. The interface "
      "calls the rules module for every decision and the analysis module for statistics and charts; both "
      "read and write the three data modules. Because the rules contain no screen code, the same functions "
      "serve the interface and the test program.")
    b.figure(A + "fig_architecture.png", "Block diagram of the UR-CST Library Portal.", width=14)
    b.h2("Data design")
    P("The data use the structures of Unit 4 and Unit 5: lists of dictionaries, dictionaries keyed by "
      "registration number, and modules. Table 2 lists them.")
    b.table("Data structures used by the portal.", ["Data", "Structure"],
            [["Available books", "List of dictionaries: code, title, author, publisher, year, edition, ISBN, "
              "affiliation (subject), cost, keywords, hidden."],
             ["Borrowed books (loans)", "List of dictionaries: book, reg_no, borrow_date, due_date, "
              "reminders_sent (list of 3, 2, 1), overdue_notified_on."],
             ["Lost and donated books", "Lists: lost (book, reg_no, date_reported); donated books waiting "
              "for approval."],
             ["Students", "Dictionary: registration number → dictionary (name, e-mail, phone, age, grade, "
              "department)."],
             ["Debts", "Dictionary: registration number → unpaid RWF, plus an itemised ledger (list of "
              "dictionaries: reason, amount, date, paid)."],
             ["Messages and alerts", "List of dictionaries (reg_no, phone, date, text) and the lost-book "
              "reports sent to the librarians."]],
            [4.2, 11.8])
    b.h2("Algorithms")
    b.h3("Borrowing, returning and the life of a book")
    P("A book is always in one state, Fig. 2. A student borrows an available, visible book; the portal "
      "refuses the request if the student already holds 3 books. The book moves to the borrowed list with "
      "a due date of today + 14 days. On return, the fine of Eq. (3) is added to the debts if the book "
      "is late and the book becomes available again. A donated book waits for the approval of a "
      "librarian. A librarian may hide an available book from students without erasing it.")
    b.figure(A + "fig_lifecycle.png", "States of a book and the actions that change them.", width=14)
    b.h3("Automatic reminders")
    P("The reminder job, Fig. 3, runs when the program starts, every hour while it is open, and every time "
      "the demonstration clock moves one day. For each borrowed book it calculates [[n|left]] with Eq. (2). "
      "If [[n|left]] is 3, 2 or 1 and that day has not yet been messaged, it sends a reminder and remembers the "
      "day; if the book is late and the student was not warned today, it sends a late warning with the "
      "current fine. Remembering the day guarantees one message per day and no duplicates.")
    b.figure(A + "fig_flowchart.png", "Flowchart of the automatic reminder job.", width=11.5)
    b.h3("Lost books and payments")
    P("When a book is reported lost, by the student or by a librarian, it leaves the borrowed list and "
      "enters the lost list. The cost of the book, and any late fine up to that day, are added to the "
      "debts of the student, and a report is added to the notifications of the librarians. When the "
      "student pays at the library desk, a librarian records the payment and the debts become zero. "
      "The amount to pay shown to a student is the sum of the recorded debts and the fines that are still "
      "growing on books not yet returned.")
    b.h3("Search, sort and validation")
    P("The catalogue is filtered by status and by a keyword that is searched in the title, author, year, "
      "subject, code and keywords, and then sorted with one of seven lambda keys. Typed data are checked "
      "with regular expressions and with `isdigit()` and range tests, so that bad input never stops the "
      "program.")
    b.h2("Graphical interface")
    P("Table 3 lists the pages of each role. Students and guests see only visible books; the librarian "
      "also sees hidden books and the borrower of each book.")
    b.table("Roles and tabs of the graphical interface.", ["Role", "Tabs"],
            [["Student (login with registration number)",
              "Library books (all statuses, search, sort, borrow); My books (held books with days left or "
              "fine, return, report lost, books lost); What I pay (total and itemised); Messages; E-books; "
              "Donate."],
             ["Librarian (login with PIN)",
              "Books (add, hide/show, remove); Loans (record return, mark lost); Students (payments, "
              "register student); Donations (approve, reject); Lost reports; Messages (send reminders "
              "now); Analysis (statistics and charts). The header has the \"Next day (demo)\" button."],
             ["Guest (no login)", "Books (available only); E-books; Donate."]],
            [4.4, 11.6])
    b.h2("Analysis module")
    P("`library_analysis.py` counts books per subject and status with NumPy arrays, computes the "
      "statistics of Eq. (5) and Eq. (6) with `np.mean`, `np.median` and `np.std`, and draws four charts "
      "with Matplotlib: books per subject (stacked by status), the share of books by status, the average "
      "cost per subject and the days left or late of every borrowed book. The same figure is shown in "
      "the window and can be saved as a picture.")
    b.h2("Testing method")
    P("Three methods were used. (1) A test program, `test_library.py`, starts every test from fresh sample "
      "data and compares the expected and the actual result of 29 test cases. (2) A day-by-day simulation "
      "moves the library clock for 17 days to observe the reminders and the fines. (3) The windows were "
      "operated on a virtual display for each role and screenshots were taken. The success criteria are "
      "given in Section 4.7.")
    b.h2("Technical specifications, feasibility and resources")
    P("The project is feasible because it uses only Python and two widely used libraries, and it needs no "
      "special equipment. Table 4 lists the specifications and the resources.")
    b.table("Technical specifications and resources.", ["Item", "Specification"],
            [["Language", "Python 3 (tested with Python 3.12)"],
             ["Interface", "tkinter graphical user interface (comes with Python)"],
             ["Libraries", "NumPy and Matplotlib (installed with `pip install -r requirements.txt`)"],
             ["Loan period", "14 days (LOAN_DAYS)"],
             ["Reminder days", "3, 2 and 1 day(s) before the due date (REMINDER_DAYS)"],
             ["Fine", "RWF 500 for each late day (FINE_PER_DAY)"],
             ["Books per student", "3 at the same time (MAX_BOOKS, assumed value)"],
             ["Files", "7 Python files: library_gui, library_logic, library_analysis, books_data, "
                       "students_data, librarians_data, test_library"],
             ["Equipment", "One computer (Windows, Linux or macOS), screen and keyboard"],
             ["Software", "Python 3, a text editor or IDLE, Microsoft Word for this report"],
             ["Materials / components", "None: no hardware; all data are imaginary samples"]],
            [4.2, 11.8])
    b.h2("Anticipated challenges")
    B(["**Data are lost when the program closes.** File storage is taught after Unit 5, so the data stay "
       "in the modules during a run. This is declared as a limit and as future work.",
       "**No real SMS.** Messages are created, shown and logged; connecting an SMS service is future work.",
       "**Waiting 14 days to see a reminder.** Solved with the demonstration clock of the librarian.",
       "**Wrong user input.** Every value is checked with regular expressions, `isdigit()` and ranges."])

    # ---------------------------------------------------------- chapter 4
    b.h1("Experiments, Results and Discussion")
    P("This chapter reports what was measured, compares it with the success criteria and discusses the "
      "strengths and weaknesses of the work. All results were produced by running the delivered code.")
    b.h2("Automated test cases")
    n_pass = sum(1 for t in TESTS if t[2] == "PASS")
    P(f"The test program ran {len(TESTS)} test cases; **{n_pass} passed and none failed**. Table 5 groups "
      "them by area; the complete list is given in Appendix C and the printed report in Appendix B.")
    areas = [("Login and registration check", range(1, 4)), ("Loans (due date, shelf, limit)", range(4, 7)),
             ("Hidden books", range(7, 9)), ("Search, sort and status filter", range(9, 13)),
             ("Reminders", range(13, 16)), ("Fines and returns", range(16, 20)),
             ("Lost books", range(20, 23)), ("Payments", range(23, 24)),
             ("Donations", range(24, 26)), ("Data validation", range(26, 29)),
             ("Analysis (NumPy)", range(29, 30))]
    rows = [[a, len(list(r)), sum(1 for t in TESTS if t[0] in r and t[2] == "PASS")] for a, r in areas]
    rows.append(["**Total**", len(TESTS), n_pass])
    b.table("Summary of the automated test cases.", ["Area", "Tests", "Passed"], rows,
            [9.5, 3, 3], align=["l", "c", "c"])
    b.h2("Reminder experiment")
    P("A student borrowed a book and the library clock was moved one day at a time for 17 days, with the "
      "reminder job run after each move. Table 6 shows the result: a message was sent on exactly the "
      "3rd, 2nd and 1st day before the due date (8, 9 and 10 December), none on the due date itself, and a "
      "daily late warning afterwards, while the fine grew by RWF 500 per day.")
    rr = [[str(r[0]), r[1], str(r[2]), f"{r[3]:,}", r[4]] for r in REMIND if r[0] in (0, 10, 11, 12, 13, 14, 15, 16)]
    b.table("Reminders and fines during the 17-day simulation (book borrowed on 27 November, due on 11 December; "
            "selected days).",
            ["Day", "Date", "Days left", "Fine (RWF)", "Message sent"], rr,
            [1.2, 3.0, 2.1, 2.5, 7.2], align=["c", "l", "c", "r", "l"])
    b.h2("Fine calculation")
    P("The fine is zero until the book is late and then grows in steps of RWF 500, as in Fig. 4. For example, "
      "the sample book \"Linear Algebra Essentials\" was 3 days late and its fine was RWF 1,500; when it was "
      "returned this amount was added to the student's debts (test cases 16 and 17).")
    b.figure(A + "fig_fine.png", "Fine in RWF against the number of late days.", width=11.5)
    b.h2("Results of the graphical interface")
    P("Fig. 5 shows the start screen. After login as a student, the **Library books** page, Fig. 6, shows "
      "every book with its status in colour (green Available, amber Borrowed, red Lost); the counts below "
      "the table give 12 available, 2 borrowed and 1 lost. The **My books** page, Fig. 7, shows the book held "
      "with its due date and days left. The **What I pay** page, Fig. 8, shows the amount to pay and each "
      "item. The **Messages** page, Fig. 9, shows the reminders received. The librarian's **Loans** page, "
      "Fig. 10, lists every borrowed book with the student and a red status for late books.")
    b.figure(A + "shot_login.png", "Start screen of the portal.", width=9, crop=(300, 160, 830, 540))
    b.figure(A + "shot_student_books.png", "Student page \"Library books\" showing Available, Borrowed and Lost books.", width=14.5)
    b.figure(A + "shot_student_mybooks.png", "Student page \"My books\".", width=14.5)
    b.figure(A + "shot_student_pay.png", "Student page \"What I pay\" with a running fine.", width=14.5)
    b.figure(A + "shot_student_messages.png", "Student page \"Messages\" with the automatic reminder.", width=14.5)
    b.figure(A + "shot_lib_loans.png", "Librarian page \"Loans\" with a late book in red.", width=14.5)
    b.h2("Analysis results")
    P("Fig. 11 shows the four charts of the librarian's analysis page and Table 7 the statistics computed "
      "with NumPy for the sample library of 15 titles. About 13 % of the titles are on loan; the median "
      "cost of a book is RWF 19,000 and the standard deviation RWF 5,641, so book costs are fairly "
      "similar; the fines running now come from the one book that is late.")
    b.figure(A + "fig_dashboard.png", "Charts of the librarian's analysis page (Matplotlib).", width=15)
    b.table("Statistics of the sample library computed with NumPy.", ["Quantity", "Value"],
            [[str(k), str(v)] for k, v in STATS], [10, 6], align=["l", "r"])
    b.h2("Performance")
    P(f"To check that the program is fast enough, 1,000 students and 1,000 loans were created. Table 8 gives "
      "the measured times on the development computer.")
    b.table("Measured running time with 1,000 loans.", ["Operation", "Time (ms)"],
            [[f"Reminder job, first run ({PERF['messages']} messages created)", f"{PERF['t_first']}"],
             ["Reminder job, second run the same day (no duplicates)", f"{PERF['t_second']}"],
             ["Catalogue sorted A-Z", f"{PERF['t_sort']}"],
             ["Catalogue keyword search", f"{PERF['t_search']}"],
             ["All statistics (NumPy)", f"{PERF['t_stats']}"]],
            [11, 5], align=["l", "r"])
    P("All operations finish in a few milliseconds, far below the one-second target.")
    b.h2("Success criteria and results")
    b.table("Measurable criteria for success and the results obtained.",
            ["Criterion", "Target", "Result"],
            [["Registration check", "Unregistered or malformed numbers refused", "Achieved (tests 1-3)"],
             ["Due date", "Exactly 14 days after lending", "Achieved: 14 days (test 4)"],
             ["Limit", "A fourth book is refused", "Achieved (test 6)"],
             ["Reminders", "One message on each of 3, 2, 1 days left; no duplicates",
              "Achieved: messages on 8, 9, 10 Dec only (Table 6, tests 13-15)"],
             ["Fine", "Late days × RWF 500", "Achieved: 3 days = RWF 1,500 (tests 16-17)"],
             ["Lost book", "Cost in debts and librarians notified", "Achieved: RWF 26,000 (tests 20-21)"],
             ["Student view", "Available, borrowed, lost, held and amount to pay visible", "Achieved (Figs. 6-8)"],
             ["Analysis", "Charts and statistics with NumPy and Matplotlib", "Achieved (Fig. 11, Table 7)"],
             ["Speed", "Reminder job under 1 s for 1,000 loans", f"Achieved: {PERF['t_first']} ms"],
             ["Test cases", "All pass", f"Achieved: {n_pass} of {len(TESTS)}"]],
            [3.2, 6.4, 6.4], size=8.5)
    b.h2("Discussion: strengths and weaknesses")
    P("**Strengths.** The rules are written once in a module without screen code, which made them easy to "
      "test; the reminder logic is exact and cannot send duplicates; students see their whole situation "
      "in one place; the demonstration clock lets the examiner see the reminders in a minute; and the code "
      "uses the concepts of the course (functions, modules, lambda, regular expressions, classes, dates) "
      "so that the group can explain every line.")
    P("**Weaknesses.** Data are kept in memory and return to the sample values when the program closes. "
      "Messages are simulated: they are stored and displayed but no SMS is delivered. The program runs on "
      "one computer, so students cannot yet reach it from their own phones; the \"online\" catalogue is "
      "therefore an online-style catalogue inside the desktop program. The debt is recorded but not sent "
      "to the finance system, and the limit of 3 books is an assumed value that must be confirmed with the "
      "library. Finally, the tests use imaginary data and one computer; a field trial with real students "
      "has not been done.")

    # ---------------------------------------------------------- chapter 5
    b.h1("Conclusions, Recommendations and Future Work")
    P("The mini-project built the UR-CST Library Portal and met all its objectives. Students can see every "
      "book as available, borrowed or lost, borrow and return books, and see what they hold, what they lost, "
      "what messages they received and what they must pay. The portal applies the library rules "
      "automatically: a 14-day loan, a reminder on each of the three days before the due date, a fine of "
      "RWF 500 for each late day and the cost of a lost book added to the debts. Librarians manage books, "
      "loans, payments and donations and see NumPy and Matplotlib analysis. All 29 test cases passed, the "
      "17-day simulation confirmed the reminders and fines, and the program is fast with 1,000 loans. "
      "The work also taught the group to organise a program in modules, to separate rules from the "
      "interface and to test before delivery.")
    P("**Recommendations.** Confirm the limit of books per student with the library and use real data of "
      "the library; test the portal with a small group of students and librarians before general use.")
    P("**Future work.**")
    B(["Save the data to files or a database so that records survive when the program closes.",
       "Connect an SMS or e-mail service so that reminders reach the students' phones.",
       "Provide a web interface so that students can consult the catalogue from their own phones and "
       "computers (a web prototype was started by the group but is not part of the evaluated system).",
       "Send the recorded debts to the finance system of the university.",
       "Add book renewal rules, a reservation list and password protection for each user."])

    # ---------------------------------------------------- end of main section
    b.body.find(qn("w:sectPr")).addprevious(sect92)
    pg = sect92.find(".//" + qn("w:pgNumType"))
    pg.set(qn("w:fmt"), "decimal"); pg.set(qn("w:start"), "1")
    final = b.body.find(qn("w:sectPr"))
    for old in final.findall(qn("w:headerReference")) + final.findall(qn("w:footerReference")):
        final.remove(old)
    src = sect92.find(".//" + qn("w:sectPr"))
    refs_ = [copy.deepcopy(e) for e in src if e.tag in (qn("w:headerReference"), qn("w:footerReference"))]
    for i_, e in enumerate(refs_):
        final.insert(i_, e)
    for e in final.findall(qn("w:pgNumType")): final.remove(e)
    pn = OxmlElement("w:pgNumType"); pn.set(qn("w:fmt"), "decimal"); final.append(pn)
    for e in final.findall(qn("w:titlePg")): final.remove(e)

    # ---------------------------------------------------------- back matter
    b.h1("References", numbered=False)
    refs = [
        "E. Matthes, __Python Crash Course: A Hands-On, Project-Based Introduction to Programming__, 3rd ed. San Francisco, CA, USA: No Starch Press, 2023.",
        "W. Habarurema and A. Kanyeshuli, “ET80363 Python Programming, Unit 5: Functions, Arrays, and Modules,” lecture slides, University of Rwanda, College of Science and Technology, Kigali, Rwanda, 2026.",
        "University of Rwanda, College of Science and Technology, “Instructions on Mini Project Guidelines Report” and “Mini-Project Grading Rubrics 2026-2027,” Kigali, Rwanda, 2026.",
        "Python Software Foundation, “datetime — Basic date and time types,” __Python 3 Documentation__. [Online]. Available: https://docs.python.org/3/library/datetime.html",
        "Python Software Foundation, “tkinter — Python interface to Tcl/Tk,” __Python 3 Documentation__. [Online]. Available: https://docs.python.org/3/library/tkinter.html",
        "Python Software Foundation, “re — Regular expression operations,” __Python 3 Documentation__. [Online]. Available: https://docs.python.org/3/library/re.html",
        "C. R. Harris __et al.__, “Array programming with NumPy,” __Nature__, vol. 585, no. 7825, pp. 357–362, Sep. 2020.",
        "J. D. Hunter, “Matplotlib: A 2D graphics environment,” __Computing in Science & Engineering__, vol. 9, no. 3, pp. 90–95, May 2007.",
        "Koha Community, “Koha Library Software.” [Online]. Available: https://koha-community.org/"]
    for i, r in enumerate(refs, 1):
        p = b.para(align="both", after=4)
        p.paragraph_format.left_indent = Cm(1.0); p.paragraph_format.first_line_indent = Cm(-1.0)
        b.runs(p, f"[{i}]\t" + r)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(1.0))

    b.h1("Appendix A: Source Code", numbered=False)
    P("The complete source code is listed below. The files are also supplied as the folder "
      "`ur_cst_library`. To run the portal: `pip install -r requirements.txt`, then `python library_gui.py`. "
      "To run the tests: `python test_library.py`. Student logins: 222001001, 222001002, 222001003; "
      "librarian PIN: 2026.")
    for fn in ("library_logic.py", "library_analysis.py", "library_gui.py", "books_data.py",
               "students_data.py", "librarians_data.py", "test_library.py"):
        b.code(fn, open(SRC + fn).read())

    b.h1("Appendix B: Sample Output", numbered=False)
    P("Output of `python test_library.py`:")
    b.code("B.1 Test report", "\n".join(TEST_LINES))
    P("Output of the 17-day reminder simulation (Table 6 gives the lines with messages):")
    b.code("B.2 Reminder simulation", "Day  Date          Days left  Fine   Message\n" +
           "\n".join(f"{r[0]:>3}  {r[1]:<12}  {r[2]:>9}  {r[3]:>5}  {r[4]}" for r in REMIND))

    b.h1("Appendix C: Test Cases", numbered=False)
    P("Table C1 lists the 29 automated test cases and their results.")
    b.table("All test cases and their results.", ["No", "Test case", "Result"],
            [[str(n), name, "Passed" if r == "PASS" else "FAILED"] for n, name, r in TESTS],
            [1.2, 12.3, 2.5], size=9, align=["c", "l", "c"], label="C1")

    b.h1("Appendix D: Work Distribution", numbered=False)
    P("The contribution of each member is to be completed by the group before submission.")
    b.table("Group members and contributions.", ["No", "Full names", "Registration No", "Contribution"],
            [[str(i), n, r, ""] for i, (n, r) in enumerate(MEMBERS, 1)],
            [1.2, 5.0, 3.3, 6.5], size=9.5, align=["c", "l", "l", "l"], label="D1")

    # ------------------------------------------------ TOC / lists (front matter)
    kids = list(b.body)
    anchor_toc = [k for k in kids if k.tag == qn("w:sdt")][0]
    # rebuild TOC content as a Word field with cached result
    sc = anchor_toc.find(qn("w:sdtContent"))
    for ch in list(sc): sc.remove(ch)
    entries = [(1, "", "Abstract", "H:front:Abstract"), (1, "", "Table of contents", "H:front:Table of contents"),
               (1, "", "List of Figures", "H:front:List of Figures"), (1, "", "List of Tables", "H:front:List of Tables"),
               (1, "", "List of Abbreviations, Acronyms and Symbols", "H:front:Abbr")] + b.toc
    first = True
    tmp = []
    for lvl, num, text, key in entries:
        label = (num + "   " if num else "") + text
        page = pages.get(key, "0")
        p = b.entry(label, page, style=f"TOC{lvl}", indent=0 if lvl == 1 else 0.6 * (lvl - 1))
        tmp.append(p)
    # field begin/end around the entries
    def fld(p, kind, instr=None, front=True):
        r = OxmlElement("w:r")
        f = OxmlElement("w:fldChar"); f.set(qn("w:fldCharType"), kind); r.append(f)
        if kind == "begin":
            p._p.insert(1 if p._p.find(qn("w:pPr")) is not None else 0, r)
            r2 = OxmlElement("w:r"); it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve")
            it.text = ' TOC \\o "1-3" \\h \\z \\u '; r2.append(it); r.addnext(r2)
            r3 = OxmlElement("w:r"); f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "separate"); r3.append(f3); r2.addnext(r3)
        else:
            p._p.append(r)
    fld(tmp[0], "begin"); fld(tmp[-1], "end")
    for p in tmp:
        sc.append(p._p)
    # lists of figures and tables (after their headings)
    def place_list(heading_text, items, prefix, keyp):
        for k in list(b.body):
            if k.tag == qn("w:p") and "".join(t.text or "" for t in k.iter(qn("w:t"))).strip() == heading_text:
                prev = k
                for n, cap in items:
                    p = b.entry(f"{prefix} {n}. {cap}", pages.get(f"{keyp}:{n}", "0"), style="Normal")
                    p.paragraph_format.left_indent = Cm(0); p.paragraph_format.first_line_indent = Cm(0)
                    prev.addnext(p._p); prev = p._p
                return
    place_list("List of Figures", b.figs, "Fig.", "F")
    # tables of the main body only (appendix table numbers restart)
    place_list("List of Tables", b.tabs, "Table", "T")
    # list of abbreviations
    abbr = [("GUI", "Graphical User Interface"), ("SMS", "Short Message Service"), ("RWF", "Rwandan franc"),
            ("UR-CST", "University of Rwanda, College of Science and Technology"),
            ("ETE", "Electronics and Telecommunication Engineering"), ("PIN", "Personal Identification Number"),
            ("d (loan, due, today)", "lending date, due date and date of the check"),
            ("n (left)", "number of days left before the due date (negative when late)"),
            ("F", "fine in RWF"), ("x̄, σ", "mean and standard deviation of the book costs")]
    for k in list(b.body):
        if k.tag == qn("w:p") and "".join(t.text or "" for t in k.iter(qn("w:t"))).strip().startswith("List of Abbreviations"):
            prev = k
            for a, m in abbr:
                p = b.para(align="left", after=3)
                p.paragraph_format.tab_stops.add_tab_stop(Cm(5))
                b.runs(p, f"**{a}**\t{m}")
                prev.addnext(p._p); prev = p._p
            break
    # the abbreviations heading holds the front-matter section break: move it after the list
    # (the section break paragraph is the heading itself, so the list would fall into the next section).
    return b


def front_fix(b):
    """The section break (roman numbers) sits inside the 'List of Abbreviations' heading
    paragraph. Move it to an empty paragraph after the abbreviation list."""
    body = b.body
    for k in list(body):
        if k.tag == qn("w:p") and "".join(t.text or "" for t in k.iter(qn("w:t"))).strip().startswith("List of Abbreviations"):
            sp = k.find(qn("w:pPr")).find(qn("w:sectPr"))
            k.find(qn("w:pPr")).remove(sp)
            # find the last abbreviation paragraph (the paragraph before 'Introduction' heading)
            nxt = k
            while True:
                n = nxt.getnext()
                txt = "".join(t.text or "" for t in n.iter(qn("w:t"))).strip() if n is not None else ""
                if n is None or txt == "Introduction":
                    break
                nxt = n
            holder = OxmlElement("w:p"); ppr = OxmlElement("w:pPr"); ppr.append(sp); holder.append(ppr)
            nxt.addnext(holder)
            return


def run(pages, out):
    b = make(pages, out)
    front_fix(b)
    b.doc.save(out)
    return b


# ---------------------------------------------------------- page numbers
def pdf_pages(pdf):
    n = int(re.search(r"Pages:\s+(\d+)", subprocess.run(["pdfinfo", pdf], capture_output=True, text=True).stdout).group(1))
    out = []
    for i in range(1, n + 1):
        t = subprocess.run(["pdftotext", "-f", str(i), "-l", str(i), "-layout", pdf, "-"], capture_output=True, text=True).stdout
        lines = [l.strip() for l in t.splitlines() if l.strip()]
        foot = lines[-1] if lines and re.fullmatch(r"[ivxlc]+|\d+", lines[-1]) else "?"
        out.append((foot, [re.sub(r"\s+", " ", l) for l in lines]))
    return out


def locate(b, pdf):
    pages = pdf_pages(pdf)
    intro = next(i for i, (f, ls) in enumerate(pages) if "1 Introduction" in ls and not any("..." in l for l in ls))
    res = {}
    front = {"H:front:Abstract": "Abstract", "H:front:Table of contents": "Table of contents",
             "H:front:List of Figures": "List of Figures", "H:front:List of Tables": "List of Tables",
             "H:front:Abbr": "List of Abbreviations, Acronyms and Symbols"}
    for k, t in front.items():
        for i in range(0, intro):
            if t in pages[i][1] or any(l == t for l in pages[i][1]):
                res[k] = pages[i][0]; break
    appx = next(i for i in range(intro, len(pages)) if any(l.startswith("Appendix A: Source Code") for l in pages[i][1]))
    for lvl, num, text, key in b.toc:
        target = (num + " " + text) if num else text
        start = appx if (key.startswith("H:code") or key.startswith("H::B.")) else intro
        for i in range(start, len(pages)):
            if any(l == target or l.startswith(target) for l in pages[i][1]):
                res[key] = pages[i][0]; break
    for n, cap in b.figs:
        for i in range(intro, len(pages)):
            if any(l.startswith(f"Fig. {n}. ") for l in pages[i][1]):
                res[f"F:{n}"] = pages[i][0]; break
    for n, cap in b.tabs:
        for i in range(intro, len(pages)):
            if any(l.startswith(f"Table {n}. ") for l in pages[i][1]):
                res[f"T:{n}"] = pages[i][0]; break
    return res


if __name__ == "__main__":
    out = "/home/claude/Mini-Project_Report_Group10.docx"
    pages = {}
    for it in range(3):
        b = run(pages, out)
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", "/home/claude/", out],
                       capture_output=True)
        new = locate(b, "/home/claude/Mini-Project_Report_Group10.pdf")
        print("pass", it, "entries located:", len(new))
        if new == pages:
            break
        pages = new
    json.dump(pages, open("/home/claude/pages.json", "w"))
    print("done")
