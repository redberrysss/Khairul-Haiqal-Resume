"""Build an editable, single-column Word version of the resume (ATS-friendly master)."""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x12, 0x29, 0x4B)
BLUE = RGBColor(0x2F, 0x6F, 0xB3)
GREY = RGBColor(0x5A, 0x6B, 0x80)
BODY = RGBColor(0x2B, 0x37, 0x45)
FONT = "Calibri"

doc = Document()

# page setup
s = doc.sections[0]
s.page_width, s.page_height = Cm(21.0), Cm(29.7)
s.top_margin = Cm(1.6); s.bottom_margin = Cm(1.4)
s.left_margin = Cm(1.8); s.right_margin = Cm(1.8)
CONTENT_W = Cm(21.0 - 3.6)

st = doc.styles["Normal"]
st.font.name = FONT
st.font.size = Pt(9.5)
st.font.color.rgb = BODY
st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
st.paragraph_format.space_before = Pt(0)
st.paragraph_format.space_after = Pt(0)
st.paragraph_format.line_spacing = 1.06


def para(space_before=0, space_after=0, align=None, line=1.06):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line
    if align is not None:
        p.alignment = align
    return p


def run(p, text, size=9.5, bold=False, italic=False, color=BODY, caps=False, spacing=None):
    r = p.add_run(text)
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    r.font.all_caps = caps
    if spacing is not None:
        rpr = r._element.get_or_add_rPr()
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(spacing))
        rpr.append(sp)
    return r


def bottom_border(p, size=12, color="12294B"):
    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), str(size))
    b.set(qn("w:space"), "2")
    b.set(qn("w:color"), color)
    bdr.append(b)
    pPr.append(bdr)


def section(title, space_before=11):
    p = para(space_before=space_before, space_after=3.5)
    run(p, title, size=9, bold=True, color=NAVY, caps=True, spacing=30)
    bottom_border(p, size=6, color="CCD6E2")
    return p


def entry(title, meta, stack=None, sub=None):
    p = para(space_before=5, space_after=0)
    p.paragraph_format.tab_stops.add_tab_stop(CONTENT_W, WD_TAB_ALIGNMENT.RIGHT)
    run(p, title, size=10, bold=True, color=RGBColor(0x16, 0x23, 0x3A))
    if meta:
        run(p, "\t" + meta, size=8.5, color=GREY)
    if stack:
        p2 = para(space_before=0.5, space_after=0)
        run(p2, stack, size=8.5, bold=True, color=BLUE)
    if sub:
        p3 = para(space_before=0.5, space_after=0)
        run(p3, sub, size=9, italic=True, color=GREY)


def bullet(text, bold_prefix=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.06
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.first_line_indent = Cm(-0.35)
    if bold_prefix:
        run(p, bold_prefix, size=9.5, bold=True)
    run(p, text, size=9.5)


# ---------------- header ----------------
p = para(space_after=0)
run(p, "MOHAMAD KHAIRUL HAIQAL BIN MOHAMAD RAZALI", size=17, bold=True, color=NAVY)
p = para(space_before=1, space_after=0)
run(p, "INFORMATION TECHNOLOGY STUDENT  ·  FULL-STACK DEVELOPER", size=8.5, bold=True, color=BLUE, spacing=20)
p = para(space_before=3, space_after=0)
run(p, "+60 18-260 7512   |   khairulhaiqal39@address.com   |   github.com/redberrysss   |   Selangor, Malaysia",
    size=9, color=GREY)
bottom_border(p, size=14)

# ---------------- profile ----------------
section("Profile", space_before=10)
p = para(space_after=0, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
run(p, "Information Technology student at Universiti Malaysia Kelantan (CGPA 3.77) who builds and ships complete "
       "products — web, mobile and real-time. Four self-directed projects cover an AI-assisted order system, a "
       "Flutter donation app on Firebase, a server-authoritative multiplayer game and a data dashboard. "
       "Comfortable owning a feature from schema through UI; looking for a software engineering internship where "
       "that range is useful.", size=9.5)

# ---------------- projects ----------------
section("Projects")
entry("UniOrder AI — Order Management for Student Sellers", "Next.js · n8n",
      "Next.js 16 App Router · TypeScript · Tailwind CSS · n8n")
bullet("Built a Malay-language web app for student food sellers who take cake and kuih orders through WhatsApp "
       "groups: pasted messages are parsed by an AI workflow into structured line items, then reviewed and "
       "confirmed before saving.")
bullet("Wrote server-side API routes with HMAC-SHA256 signed HttpOnly session cookies, keeping the webhook URL and "
       "API key off the client.")

entry("KongsiRezeki Mobile — Community Donation App", "Flutter · Firebase",
      "Flutter (Material 3) · Dart · Firebase Auth · Firestore")
bullet("Ported an existing donation and volunteering web platform to a Flutter app shipping on Android, iOS, macOS "
       "and web from one codebase, preserving the Firestore schema and Malay role names so both clients share one "
       "live backend.")
bullet("Tested flows against the Firebase emulator suite with seeded data, so feature work ran without touching "
       "production records.")

entry("Neon Rift — Real-Time Multiplayer Arcade", "Node.js · Three.js",
      "Express 5 · WebSocket (ws) · Three.js · QR pairing")
bullet("Built a local multiplayer game where 2–4 phones become controllers for a shared screen after joining via a "
       "QR code on the same Wi-Fi.")
bullet("Kept the server authoritative — movement, pickups, cooldowns, scoring and the match clock all run "
       "server-side while phones only send input.")

entry("Autism Progress Dashboard", "React · Firebase",
      "React 19 · Vite · React Router · Recharts · Leaflet")
bullet("Developed a role-separated dashboard — public overview plus parent login — with child profiles, progress "
       "monitoring and generated reports.")
bullet("Visualised developmental progress with Recharts and mapped geolocated records on a Leaflet map, backed by "
       "Firebase authentication and live data.")

# ---------------- leadership ----------------
section("Leadership & Activities")
entry("Technical Exco — Selangor Student Association", "Oct 2025 – Jun 2026")
bullet("Ran technical setup for club programmes and events — multimedia, sound and system operations — "
       "coordinating with committee teams to keep events on schedule.")
entry("Vice President — SST Club", "Oct 2025 – Jun 2026")
bullet("Led club activities and student programmes, and coordinated technical workshops and collaborative "
       "sessions for members.")

# ---------------- education ----------------
section("Education")
entry("Bachelor of Information Technology", "Oct 2023 – Present",
      sub="Universiti Malaysia Kelantan · CGPA 3.77")
entry("Matriculation Programme (Physical Science)", "Jul 2021 – Jul 2023",
      sub="Kolej Matrikulasi Melaka · CGPA 3.57")
entry("Sijil Pelajaran Malaysia (SPM)", "2019 – 2022",
      sub="Sekolah Menengah Kebangsaan Seksyen 19, Selangor")

# ---------------- skills / languages ----------------
section("Technical Skills")
for label, items in [
    ("Languages", "JavaScript, TypeScript, Dart, Python, PHP, Java, C++"),
    ("Frontend", "React, Next.js, Flutter, Tailwind CSS, HTML/CSS"),
    ("Backend & Data", "Node.js, Express, REST APIs, Firebase (Firestore, Auth), n8n, SQL"),
    ("Tools", "Git & GitHub, Android Studio, Xcode, Figma, Vite"),
]:
    p = para(space_before=2, space_after=0)
    run(p, label + ": ", size=9.5, bold=True, color=NAVY)
    run(p, items, size=9.5)
p = para(space_before=4, space_after=0)
run(p, "Languages: ", size=9.5, bold=True, color=NAVY)
run(p, "Malay (Native) · English (Fluent) · Mandarin (Basic)", size=9.5)

doc.save("/Users/kerol/Project/resume-2026/Khairul-Haiqal-Resume.docx")
print("saved docx")
