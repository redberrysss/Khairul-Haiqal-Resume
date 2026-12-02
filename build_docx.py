"""ATS-friendly Word resume — single column, real headings, real bullets, no tables/images."""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLACK = RGBColor(0, 0, 0)
PH = RGBColor(0x55, 0x55, 0x55)
FONT = "Arial"

doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21.0), Cm(29.7)
s.top_margin, s.bottom_margin = Cm(1.3), Cm(1.1)
s.left_margin = s.right_margin = Cm(1.5)
W = Cm(21.0 - 3.0)

n = doc.styles["Normal"]
n.font.name = FONT
n.font.size = Pt(9.5)
n.font.color.rgb = BLACK
n.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
n.paragraph_format.space_before = Pt(0)
n.paragraph_format.space_after = Pt(0)
n.paragraph_format.line_spacing = 1.1

lb = doc.styles["List Bullet"]
lb.font.name = FONT
lb.font.size = Pt(9.5)
lb.paragraph_format.space_before = Pt(1)
lb.paragraph_format.space_after = Pt(0)
lb.paragraph_format.line_spacing = 1.1


def para(before=0, after=0, indent=None, hang=None, align=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.1
    if indent is not None:
        pf.left_indent = indent
    if hang is not None:
        pf.first_line_indent = hang
    if align is not None:
        p.alignment = align
    return p


def run(p, text, size=9.5, bold=False, italic=False, color=BLACK, spacing=None):
    r = p.add_run(text)
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    if spacing:
        rpr = r._element.get_or_add_rPr()
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(spacing))
        rpr.append(sp)
    return r


def underline_para(p, sz=8):
    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), str(sz))
    b.set(qn("w:space"), "2")
    b.set(qn("w:color"), "000000")
    bdr.append(b)
    pPr.append(bdr)


def heading(text, before=9):
    p = para(before=before, after=2.5)
    run(p, text.upper(), size=10, bold=True, spacing=14)
    underline_para(p)
    return p


def row(left, right, bold_left=True, left_size=9.5, ph_left=None, ph_right=None, before=4):
    """Left title with optional right-aligned meta, using a right tab stop (ATS-safe)."""
    p = para(before=before, after=0)
    p.paragraph_format.tab_stops.add_tab_stop(W, WD_TAB_ALIGNMENT.RIGHT)
    run(p, left, size=left_size, bold=bold_left)
    if ph_left:
        run(p, ph_left, size=left_size, italic=True, color=PH)
    if right or ph_right:
        run(p, "\t", size=left_size)
    if right:
        run(p, right, size=9)
    if ph_right:
        run(p, ph_right, size=9, italic=True, color=PH)
    return p


def line(text, size=9, italic=False, color=BLACK, before=0.5):
    p = para(before=before, after=0)
    run(p, text, size=size, italic=italic, color=color)
    return p


def bullet(text, ph_text=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1.2)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.1
    p.paragraph_format.left_indent = Cm(0.55)
    p.paragraph_format.first_line_indent = Cm(-0.35)
    if ph_text:
        run(p, ph_text, size=9.5, italic=True, color=PH)
    run(p, text, size=9.5)
    return p


# ---------------- header ----------------
p = para()
run(p, "MOHAMAD KHAIRUL HAIQAL BIN MOHAMAD RAZALI", size=18, bold=True)
p = para(before=1.5)
run(p, "Software Engineer Intern — Selangor, Malaysia", size=10, bold=True)
p = para(before=1.5)
run(p, "[Phone number — to add]", size=9, italic=True, color=PH)
run(p, " | khairulhaiqal39@gmail.com | Selangor, Malaysia", size=9)
p = para()
run(p, "portfolio-beta-rust-30.vercel.app | github.com/redberrysss", size=9)

# ---------------- summary ----------------
heading("Professional Summary")
p = para(before=1.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
run(p, "Information Technology (Honours) student at Universiti Malaysia Kelantan with a CGPA of 3.61, "
       "seeking a software engineering internship in Selangor. Builds cross-platform mobile and web "
       "applications with Flutter, React and Next.js on Firebase backends, including a campus food-aid "
       "platform that is live at kongsirezeki.org. Comfortable working across the full stack — interface, "
       "data model, security rules and release builds — with a growing focus on AI-assisted features.")

# ---------------- education ----------------
heading("Education")
row("Bachelor of Information Technology with Honours", "Oct 2023 – Present", before=2.5)
line("Faculty of Data Science & Computing, Universiti Malaysia Kelantan (UMK)")
p = para(before=0.5)
run(p, "CGPA: 3.61  ·  Expected graduation: ")
run(p, "[month and year — to add]", italic=True, color=PH)
p = para(before=0.5)
run(p, "Relevant coursework: ")
run(p, "[add 3–4 course names, e.g. software engineering, database systems, data structures & algorithms]",
    italic=True, color=PH)

# ---------------- skills ----------------
heading("Technical Skills")
for label, items in [
    ("Programming Languages:", "Dart, TypeScript, JavaScript, Python, Swift, Kotlin"),
    ("Frameworks & Libraries:", "Flutter, React, Next.js, SwiftUI, Tailwind CSS, Recharts"),
    ("Backend & Databases:", "Firebase (Authentication, Cloud Firestore, Security Rules), REST APIs"),
    ("AI & Machine Learning:", "Gemini API integration, Core ML, Vision"),
    ("Tools:", "Git, GitHub, Vite, Xcode, Figma"),
]:
    p = para(before=1.4)
    run(p, label + " ", bold=True)
    run(p, items)

# ---------------- projects ----------------
heading("Selected Projects")

row("KongsiRezeki — Campus Food Aid Platform", "Flutter, Firebase, Next.js, TypeScript", before=2.5)
line("github.com/redberrysss/KongsiRezeki-App  ·  kongsirezeki.org")
bullet("Developed the mobile application for a campus food-aid platform serving four roles — students, donors, "
       "volunteers and administrators — with role-based access and dedicated workflows for each.")
bullet("Implemented donation tracking, volunteer pickup stages, and an explainable food-allocation match with "
       "private match views for recipients; added a Gemini-powered intake flow for food photos.")
bullet("Wrote Firestore security rules and test-data tooling, and verified the release with 48 Flutter tests, "
       "37 backend tests, clean static analysis, and working Android and web builds.")

row("Smart Stall Analytics — IoT Retail Dashboard", "React, Vite, Firebase, Recharts", before=6)
line("github.com/redberrysss/SmartStall")
bullet("Built a business intelligence dashboard for market and retail stall operations, covering sales figures, "
       "analytics and live stall monitoring.")
bullet("Visualised metrics with Recharts and stored live operational data in Firebase, in a React application "
       "built with Vite.")

row("Rompin Explorer — Full-Stack Mobile Application", "Flutter, Firebase", before=6)
line("In progress", italic=True)
bullet("Developing a full-stack mobile application for Rompin Explorer using Flutter for the client and Firebase "
       "for backend services. Scope and features are still being finalised.")

# ---------------- work experience ----------------
heading("Work Experience")
row("Food Delivery ", "[employer, city, dates — to add]", ph_left="[job title to confirm]", before=2.5)
bullet("", ph_text="[Add 2–3 responsibilities: typical deliveries per shift, route planning, order accuracy, "
                   "customer handling]")
row("Warehouse ", "[employer, city, dates — to add]", ph_left="[job title to confirm]", before=5)
bullet("", ph_text="[Add 2–3 responsibilities: picking and packing, inventory handling, safety procedures, "
                   "team coordination]")

# ---------------- additional ----------------
heading("Additional Information")
p = para(before=2)
run(p, "Languages: ", bold=True)
run(p, "Malay (native), English (fluent)")
p = para(before=1.4)
run(p, "Certifications & activities: ", bold=True)
run(p, "[add only if verifiable — omit this line if none]", italic=True, color=PH)

out = "/Users/kerol/Project/resume-2026/Khairul-Haiqal-Resume.docx"
doc.save(out)
print("saved", out)
