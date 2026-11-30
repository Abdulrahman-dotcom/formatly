"""Generate dummy project write-ups for testing Formatly's heading detector.

Run from the project root:   python tools/make_samples.py
Creates .docx files in samples/messy/ and answer keys in samples/answer-key/.
All content is made up. Nothing here belongs to a real person.
"""
from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.shared import Pt

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "samples" / "messy"
KEY = ROOT / "samples" / "answer-key"
OUT.mkdir(parents=True, exist_ok=True)
KEY.mkdir(parents=True, exist_ok=True)

TITLE = "Design and Implementation of an Online Student Result Management System"

BODY = [
    "The rapid growth of digital tools has changed how institutions store and share academic records. Many departments still rely on paper files, which are slow to search and easy to damage.",
    "This work examines the problem from the point of view of students, lecturers and administrators, and proposes a practical solution that can be used with ordinary devices.",
    "Data was gathered through observation and short interviews. The findings were then compared against the requirements of the proposed system to confirm that each need was met.",
    "The approach adopted here is simple and repeatable, so that other departments can follow the same steps without special training or expensive equipment.",
]

def body(i):
    return BODY[i % len(BODY)]

# True structure: (kind, level, text). Used for rendering AND for the answer key.
# kinds: title, front, chapter, section, caption, back
FRONT = ["Certification", "Dedication", "Acknowledgements", "Abstract",
         "Table of Contents", "List of Figures", "List of Tables"]

CHAPTERS = [
    ("CHAPTER ONE", "INTRODUCTION", [
        ("1.1", "Background of the Study", []),
        ("1.2", "Statement of the Problem", []),
        ("1.3", "Aim and Objectives of the Study", [
            ("1.3.1", "Aim of the Study"), ("1.3.2", "Objectives of the Study")]),
        ("1.4", "Significance of the Study", []),
        ("1.5", "Scope of the Study", []),
    ]),
    ("CHAPTER TWO", "LITERATURE REVIEW", [
        ("2.1", "Conceptual Review", []),
        ("2.2", "Theoretical Framework", []),
        ("2.3", "Empirical Review", []),
    ]),
    ("CHAPTER THREE", "METHODOLOGY", [
        ("3.1", "Research Design", []),
        ("3.2", "System Analysis", [
            ("3.2.1", "Existing System"), ("3.2.2", "Proposed System")]),
        ("3.3", "Tools Used", []),
    ]),
    ("CHAPTER FOUR", "RESULTS AND DISCUSSION", [
        ("4.1", "System Implementation", []),
        ("4.2", "Testing", []),
        ("4.3", "Discussion of Findings", []),
    ]),
    ("CHAPTER FIVE", "SUMMARY, CONCLUSION AND RECOMMENDATIONS", [
        ("5.1", "Summary", []),
        ("5.2", "Conclusion", []),
        ("5.3", "Recommendations", []),
    ]),
]

REFS = [
    "Adeyemi, T. (2021). Digital record keeping in higher institutions. Journal of Education Technology, 12(3), 45-58.",
    "Bello, S., & Okafor, C. (2020). Web-based result processing systems. African Computing Review, 8(1), 12-27.",
    "Smith, J. (2019). Database design for beginners. Tech Press.",
]

def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

def set_font(doc, name="Times New Roman", size=12):
    st = doc.styles["Normal"]
    st.font.name = name
    st.font.size = Pt(size)

def add_table(doc, rows):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            t.cell(r, c).text = val
    return t

# ---------------------------------------------------------------- Sample A
def make_a():
    """Clean: real Word Heading styles."""
    key = []
    doc = Document(); set_font(doc)
    p = doc.add_paragraph(TITLE); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].bold = True; p.runs[0].font.size = Pt(20)
    key.append("TITLE: " + TITLE)
    for t in ("A Project Submitted to the Department of Computer Science",
              "By: Sample Student (MAT/2020/0001)", "June 2026"):
        q = doc.add_paragraph(t); q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    page_break(doc)
    for f in FRONT:
        doc.add_heading(f, level=1); key.append(f"FRONT MATTER: {f}")
        doc.add_paragraph(body(0)); page_break(doc)
    for num, name, secs in CHAPTERS:
        doc.add_heading(f"{num}: {name}", level=1); key.append(f"L1 | {num}: {name}")
        doc.add_paragraph(body(1))
        for sn, st, subs in secs:
            doc.add_heading(f"{sn} {st}", level=2); key.append(f"L2 | {sn} {st}")
            doc.add_paragraph(body(2))
            for ssn, sst in subs:
                doc.add_heading(f"{ssn} {sst}", level=3); key.append(f"L3 | {ssn} {sst}")
                doc.add_paragraph(body(3))
        if num == "CHAPTER THREE":
            cap = doc.add_paragraph("Figure 3.1: Architecture of the proposed system")
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER; key.append("CAPTION | Figure 3.1")
        if num == "CHAPTER FOUR":
            doc.add_paragraph("Table 4.1: Summary of test results"); key.append("CAPTION | Table 4.1")
            add_table(doc, [["Test", "Result"], ["Login", "Passed"], ["Upload results", "Passed"]])
        page_break(doc)
    doc.add_heading("REFERENCES", level=1); key.append("BACK MATTER: REFERENCES")
    for r in REFS: doc.add_paragraph(r)
    doc.add_heading("APPENDIX A: Sample Source Code", level=1); key.append("BACK MATTER: APPENDIX A")
    doc.add_paragraph("print('hello world')")
    doc.save(OUT / "sample-a-clean-heading-styles.docx")
    return "sample-a-clean-heading-styles.docx", key, (
        "Real Word Heading 1/2/3 styles. This is the easy case: the detector should get everything right.")

# ---------------------------------------------------------------- Sample B
def make_b():
    """Fake headings: everything is Normal style, headings are just bold text."""
    key = []
    doc = Document(); set_font(doc)
    def bold(text, size=12, center=False, italic=False, caps=False):
        p = doc.add_paragraph(); r = p.add_run(text.upper() if caps else text)
        r.bold = True; r.italic = italic; r.font.size = Pt(size)
        if center: p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return p
    bold(TITLE.upper(), 16, center=True); key.append("TITLE: " + TITLE)
    for t in ("A PROJECT SUBMITTED TO THE DEPARTMENT OF COMPUTER SCIENCE", "BY", "SAMPLE STUDENT", "JUNE 2026"):
        q = doc.add_paragraph(t); q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    page_break(doc)
    for f in FRONT:
        bold(f.upper(), 12, center=True); key.append(f"FRONT MATTER: {f}")
        doc.add_paragraph(body(0)); page_break(doc)
    for num, name, secs in CHAPTERS:
        bold(num, 14, center=True); key.append(f"L1 | {num}")
        bold(name, 14, center=True); key.append(f"L1 (title line of chapter) | {name}")
        doc.add_paragraph(body(1))
        for sn, st, subs in secs:
            bold(f"{sn}  {st}", 12); key.append(f"L2 | {sn} {st}")
            doc.add_paragraph(body(2))
            for ssn, sst in subs:
                bold(f"{ssn}  {sst}", 12, italic=True); key.append(f"L3 | {ssn} {sst}")
                doc.add_paragraph(body(3))
        if num == "CHAPTER THREE":
            doc.add_paragraph("Figure 3.1: Architecture of the proposed system").alignment = WD_ALIGN_PARAGRAPH.CENTER
            key.append("CAPTION | Figure 3.1")
        if num == "CHAPTER FOUR":
            doc.add_paragraph("Table 4.1: Summary of test results"); key.append("CAPTION | Table 4.1")
            add_table(doc, [["Test", "Result"], ["Login", "Passed"], ["Upload results", "Passed"]])
        page_break(doc)
    bold("REFERENCES", 12, center=True); key.append("BACK MATTER: REFERENCES")
    for r in REFS: doc.add_paragraph(r)
    bold("APPENDIX A", 12, center=True); key.append("BACK MATTER: APPENDIX A")
    doc.add_paragraph("print('hello world')")
    doc.save(OUT / "sample-b-fake-headings-bold-only.docx")
    return "sample-b-fake-headings-bold-only.docx", key, (
        "No Word styles at all. Headings are only bold text. Chapter number and chapter name are on "
        "separate lines. The detector must find headings from numbering, bold, caps and centring.")

# ---------------------------------------------------------------- Sample C
def make_c():
    """Very messy: inconsistent formatting plus traps that must NOT be headings."""
    key = []
    doc = Document(); set_font(doc, "Calibri", 11)
    p = doc.add_paragraph(); r = p.add_run(TITLE); r.bold = True; r.font.size = Pt(18)
    key.append("TITLE: " + TITLE + " (left aligned, bold 18pt)")
    for _ in range(3): doc.add_paragraph("")
    doc.add_paragraph("Submitted by Sample Student, June 2026")
    page_break(doc)
    # front matter with inconsistent spellings and styles
    for text, style in (("CERTIFICATION", "bold"), ("dedication", "plain"),
                        ("ACKNOWLEDGMENT", "bold"), ("Abstract:", "bold"),
                        ("TABLE OF CONTENTS", "bold"), ("LIST OF FIGURES", "plain")):
        p = doc.add_paragraph(); r = p.add_run(text)
        if style == "bold": r.bold = True
        key.append(f"FRONT MATTER: {text}")
        doc.add_paragraph(body(0)); doc.add_paragraph("")
    page_break(doc)
    # chapter one: heading on two lines, mixed section styles
    p = doc.add_paragraph(); r = p.add_run("CHAPTER ONE"); r.bold = True; r.font.size = Pt(16)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER; key.append("L1 | CHAPTER ONE")
    p = doc.add_paragraph(); r = p.add_run("INTRODUCTION"); r.bold = True; r.font.size = Pt(16)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER; key.append("L1 (title line) | INTRODUCTION")
    doc.add_paragraph(body(1))
    p = doc.add_paragraph(); r = p.add_run("1.1 Background of the Study"); r.bold = True; r.font.size = Pt(13)
    key.append("L2 | 1.1 Background of the Study")
    doc.add_paragraph(body(2))
    doc.add_paragraph("")
    doc.add_paragraph("1.2 Statement of the Problem")   # numbered but NOT bold
    key.append("L2 | 1.2 Statement of the Problem (numbered, not bold)")
    doc.add_paragraph(body(3))
    # trap: bold full sentence that is emphasis, not a heading
    p = doc.add_paragraph(); r = p.add_run(
        "It is very important to note that every student record must be backed up regularly, and this applies to all departments."); r.bold = True
    key.append("NOT A HEADING | bold emphasis sentence")
    p = doc.add_paragraph(); r = p.add_run("1.3 AIM AND OBJECTIVES OF THE STUDY:"); r.bold = True
    key.append("L2 | 1.3 AIM AND OBJECTIVES OF THE STUDY (caps, colon)")
    # trap: numbered list of full sentences
    for i, s in enumerate(("The system shall allow lecturers to upload results.",
                           "The system shall allow students to view their results.",
                           "The system shall keep a log of every change.")):
        doc.add_paragraph(f"{i+1}. {s}")
    key.append("NOT A HEADING | numbered list of requirement sentences (3 lines)")
    p = doc.add_paragraph(); r = p.add_run("1.4 Significance of the Study."); r.bold = True
    key.append("L2 | 1.4 Significance of the Study. (ends with a full stop)")
    doc.add_paragraph(body(0))
    p = doc.add_paragraph(); r = p.add_run("SCOPE OF THE STUDY"); r.bold = True
    key.append("L2 | SCOPE OF THE STUDY (no number, caps, bold)")
    doc.add_paragraph(body(1))
    page_break(doc)
    # chapter two: different format
    p = doc.add_paragraph(); r = p.add_run("Chapter Two - Literature Review"); r.bold = True; r.font.size = Pt(15)
    key.append("L1 | Chapter Two - Literature Review")
    doc.add_paragraph(body(2))
    p = doc.add_paragraph(); r = p.add_run("2.1 Conceptual Review"); r.bold = True
    key.append("L2 | 2.1 Conceptual Review")
    # trap: sentence that merely contains a keyword
    doc.add_paragraph("The list of references used in this chapter appears at the end of the report, and the abstract summarises the key points.")
    key.append("NOT A HEADING | sentence mentioning 'references' and 'abstract'")
    doc.add_paragraph(body(3))
    p = doc.add_paragraph(); r = p.add_run("2.2 Theoretical Framework"); r.bold = True; r.font.size = Pt(14)
    key.append("L2 | 2.2 Theoretical Framework (14pt, different from other L2)")
    doc.add_paragraph(body(0))
    # trap: heading-looking text inside a table
    add_table(doc, [["2.2.1 Technology Acceptance Model", "A model of how users accept technology"],
                    ["CHAPTER SIX", "This text is inside a table cell"]])
    key.append("NOT A HEADING | two table cells that look like headings")
    p = doc.add_paragraph(); r = p.add_run("2.3 Empirical Review"); r.bold = True
    key.append("L2 | 2.3 Empirical Review")
    doc.add_paragraph(body(1))
    page_break(doc)
    # chapter three
    p = doc.add_paragraph(); r = p.add_run("CHAPTER 3  METHODOLOGY"); r.bold = True; r.font.size = Pt(16)
    key.append("L1 | CHAPTER 3  METHODOLOGY (number and name on one line)")
    p = doc.add_paragraph(); r = p.add_run("3.1 Research Design"); r.bold = True
    key.append("L2 | 3.1 Research Design")
    doc.add_paragraph(body(2))
    p = doc.add_paragraph(); r = p.add_run("3.2 System Analysis"); r.bold = True
    key.append("L2 | 3.2 System Analysis")
    p = doc.add_paragraph(); r = p.add_run("3.2.1 Existing System"); r.bold = True; r.italic = True
    key.append("L3 | 3.2.1 Existing System")
    doc.add_paragraph(body(3))
    p = doc.add_paragraph(); r = p.add_run("3.2.2 Proposed System"); r.italic = True   # italic only
    key.append("L3 | 3.2.2 Proposed System (italic, not bold)")
    doc.add_paragraph(body(0))
    p = doc.add_paragraph("Figure 3.1: Architecture of the proposed system"); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].bold = True
    key.append("CAPTION | Figure 3.1 (bold, centred: must be a caption, not a heading)")
    page_break(doc)
    # chapter four, real style used by accident
    doc.add_heading("CHAPTER FOUR: RESULTS AND DISCUSSION", level=1)
    key.append("L1 | CHAPTER FOUR: RESULTS AND DISCUSSION (real Heading 1 style, mixed in)")
    p = doc.add_paragraph(); r = p.add_run("4.1 System Implementation"); r.bold = True
    key.append("L2 | 4.1 System Implementation")
    doc.add_paragraph(body(1))
    doc.add_paragraph("Table 4.1: Summary of test results"); key.append("CAPTION | Table 4.1")
    add_table(doc, [["Test", "Result"], ["Login", "Passed"], ["Upload results", "Passed"]])
    p = doc.add_paragraph(); r = p.add_run("4.2 Testing"); r.bold = True
    key.append("L2 | 4.2 Testing")
    doc.add_paragraph(body(2))
    page_break(doc)
    p = doc.add_paragraph(); r = p.add_run("CHAPTER FIVE"); r.bold = True; r.font.size = Pt(16)
    key.append("L1 | CHAPTER FIVE")
    p = doc.add_paragraph(); r = p.add_run("SUMMARY, CONCLUSION AND RECOMMENDATIONS"); r.bold = True
    key.append("L1 (title line) | SUMMARY, CONCLUSION AND RECOMMENDATIONS")
    for n, t in (("5.1", "Summary"), ("5.2", "Conclusion"), ("5.3", "Recommendations")):
        p = doc.add_paragraph(); r = p.add_run(f"{n} {t}"); r.bold = True
        key.append(f"L2 | {n} {t}")
        doc.add_paragraph(body(3))
    page_break(doc)
    p = doc.add_paragraph(); r = p.add_run("References:"); r.bold = True
    key.append("BACK MATTER: References:")
    for rf in REFS: doc.add_paragraph(rf)
    doc.save(OUT / "sample-c-very-messy.docx")
    return "sample-c-very-messy.docx", key, (
        "Deliberately messy: inconsistent heading looks, headings with trailing colon or full stop, "
        "a numbered heading that is not bold, an italic-only heading, extra blank lines, and 4 TRAPS "
        "(bold emphasis sentence, numbered list of sentences, sentence mentioning references/abstract, "
        "heading-like text inside a table). The traps must NOT appear as headings.")

# ---------------------------------------------------------------- Sample D
def make_d():
    """Short seminar report: no chapters and no numbering."""
    key = []
    doc = Document(); set_font(doc, "Arial", 11)
    p = doc.add_paragraph(); r = p.add_run("Effects of Social Media on Student Study Habits"); r.bold = True; r.font.size = Pt(22)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER; key.append("TITLE: Effects of Social Media on Student Study Habits")
    doc.add_paragraph("Seminar report presented by Sample Student").alignment = WD_ALIGN_PARAGRAPH.CENTER
    for h in ("Abstract", "Introduction", "Methodology", "Findings", "Conclusion", "References"):
        p = doc.add_paragraph(); r = p.add_run(h); r.bold = True; r.font.size = Pt(14)
        key.append(("FRONT MATTER: " if h == "Abstract" else "BACK MATTER: " if h == "References" else "L1 | ") + h)
        if h != "References":
            doc.add_paragraph(body(len(h))); doc.add_paragraph(body(len(h) + 1))
    for r_ in REFS: doc.add_paragraph(r_)
    doc.save(OUT / "sample-d-short-seminar-report.docx")
    return "sample-d-short-seminar-report.docx", key, (
        "Short report with no chapters and no numbering. Headings are plain words in bold 14pt. "
        "All of them should be level 1.")

def main():
    results = [make_a(), make_b(), make_c(), make_d()]
    for name, key, note in results:
        lines = [f"# Expected structure: {name}", "", note, "", "What a correct report should contain:", ""]
        lines += [f"- {k}" for k in key]
        (KEY / (name.replace(".docx", "") + ".expected.md")).write_text("\n".join(lines) + "\n", encoding="utf-8")
        print("created", name)

if __name__ == "__main__":
    main()
