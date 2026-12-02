"""Editable Word version of the cover letter — same content as cover-letter.html."""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLACK = RGBColor(0, 0, 0)
PH = RGBColor(0x44, 0x44, 0x44)
FONT = "Arial"

doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21.0), Cm(29.7)
s.top_margin = s.bottom_margin = Cm(1.8)
s.left_margin = s.right_margin = Cm(2.0)

n = doc.styles["Normal"]
n.font.name = FONT
n.font.size = Pt(10.5)
n.font.color.rgb = BLACK
n.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
n.paragraph_format.space_before = Pt(0)
n.paragraph_format.space_after = Pt(0)
n.paragraph_format.line_spacing = 1.15


def para(before=0, after=0, align=None, line=1.15):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    return p


def run(p, text, size=10.5, bold=False, italic=False, color=BLACK):
    r = p.add_run(text)
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    return r


def ph(p, text, size=10.5):
    """Placeholder: bracketed, italic, dashed-free but clearly marked."""
    return run(p, text, size=size, italic=True, color=PH)


def bottom_rule(p):
    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), "8")
    b.set(qn("w:space"), "4")
    b.set(qn("w:color"), "000000")
    bdr.append(b)
    pPr.append(bdr)


J = WD_ALIGN_PARAGRAPH.JUSTIFY

# ---------- header ----------
p = para()
run(p, "MOHAMAD KHAIRUL HAIQAL BIN MOHAMAD RAZALI", size=15, bold=True)
p = para(before=2)
run(p, "+60 18-206 7512 | khairulhaiqal39@gmail.com | Selangor, Malaysia", size=9.5)
p = para(after=10)
run(p, "khairul-haiqal.vercel.app | github.com/redberrysss", size=9.5)
bottom_rule(p)

# ---------- date + recipient ----------
p = para(before=10)
ph(p, "[DD Month YYYY]")

for i, txt in enumerate(["Hiring Manager"]):
    p = para(before=12)
    run(p, txt)
for txt in ["[Company Name]", "[Company Address]", "[Postcode, City]", "[State]"]:
    p = para()
    ph(p, txt)

p = para(before=12, after=9)
run(p, "Dear Sir/Madam,")

p = para(after=9)
run(p, "Application for Internship Placement", bold=True)

# ---------- body ----------
p = para(after=9, align=J)
run(p, "I am writing to apply for the ")
ph(p, "[Internship Position]")
run(p, " internship at ")
ph(p, "[Company Name]")
run(p, ". I am a Bachelor of Information Technology (Honours) student at Universiti Malaysia Kelantan, "
       "currently holding a CGPA of 3.61 and expected to graduate in November 2027. I am available for a ")
ph(p, "[XX]")
run(p, "-week internship from ")
ph(p, "[start date]")
run(p, " to ")
ph(p, "[end date]")
run(p, ", and I am keen to join ")
ph(p, "[Company Name]")
run(p, " to put what I have built at university into production work.")

p = para(after=9, align=J)
run(p, "What I enjoy most is finishing a product rather than stopping at a prototype. My main project, "
       "KongsiRezeki, is a campus food-aid platform that is live at kongsirezeki.org: I developed its Flutter "
       "mobile application with separate workflows for students, donors, volunteers and administrators, wrote "
       "the Firestore security rules, and the release is verified by 48 Flutter tests and 37 backend tests. "
       "I work mainly in Flutter, React and Next.js on Firebase, and I recently added a Gemini-assisted feature "
       "that reads food photos during donation intake — an area I am exploring further through my coursework in "
       "Machine Learning and Natural Language Processing.")

p = para(after=9, align=J)
run(p, "Alongside my studies I have worked at AGTRAN Car Rental at KLIA since June 2022, covering five roles in "
       "the operations team, including operations supervisor, booking officer and vehicle inspection. "
       "Coordinating staff schedules and resolving customer issues at an airport counter taught me to stay "
       "accurate under time pressure and to explain technical detail to people who do not work in technology — "
       "habits I would bring to a development team.")

p = para(after=9, align=J)
run(p, "I have attached my resume for your reference, and my portfolio and GitHub are listed above. I would "
       "welcome the opportunity to discuss how I can contribute to ")
ph(p, "[Company Name]")
run(p, ", and I am available for an interview at your convenience.")

p = para(after=12)
run(p, "Thank you for your consideration.")

# ---------- sign-off ----------
p = para(before=4)
run(p, "Sincerely,")
sig = para(before=2, after=2)
sig.add_run().add_picture("signature.png", width=Cm(5.6))
p = para(before=2)
run(p, "MOHAMAD KHAIRUL HAIQAL BIN MOHAMAD RAZALI", bold=True)
p = para()
run(p, "Bachelor of Information Technology with Honours", size=9.5)
p = para()
run(p, "Universiti Malaysia Kelantan", size=9.5)

out = "/Users/kerol/Project/resume-2026/Cover-Letter-Khairul-Haiqal.docx"
doc.save(out)
print("saved", out)
