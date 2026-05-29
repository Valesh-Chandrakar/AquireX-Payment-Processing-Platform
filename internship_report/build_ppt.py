# -*- coding: utf-8 -*-
"""Generate AcquirerX Internship Presentation (.pptx) for LPU submission."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------- Palette ----------
NAVY    = RGBColor(0x14, 0x21, 0x40)   # deep navy background
NAVY2   = RGBColor(0x1E, 0x30, 0x5C)   # panel navy
ORANGE  = RGBColor(0xF0, 0x55, 0x22)   # LPU orange accent
GOLD    = RGBColor(0xF4, 0xA0, 0x1F)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT   = RGBColor(0xD7, 0xDE, 0xEC)
MUTED   = RGBColor(0x9A, 0xA7, 0xC2)
CARD    = RGBColor(0x24, 0x37, 0x63)
LINE    = RGBColor(0x33, 0x46, 0x73)
GREEN   = RGBColor(0x36, 0xC2, 0x7A)

SW, SH = Inches(13.333), Inches(7.5)

prs = Presentation()
prs.slide_width = SW
prs.slide_height = SH
BLANK = prs.slide_layouts[6]


def slide():
    return prs.slides.add_slide(BLANK)


def bg(s, color=NAVY):
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = color


def rect(s, x, y, w, h, fill=None, line=None, line_w=1.0, shape=MSO_SHAPE.RECTANGLE, shadow=False):
    sp = s.shapes.add_shape(shape, x, y, w, h)
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
    sp.shadow.inherit = False
    if shadow:
        el = sp._element.spPr
        ef = el.makeelement(qn('a:effectLst'), {})
        sh = ef.makeelement(qn('a:outerShdw'), {'blurRad': '90000', 'dist': '40000', 'dir': '5400000', 'rotWithShape': '0'})
        clr = sh.makeelement(qn('a:srgbClr'), {'val': '0A0F1F'})
        al = clr.makeelement(qn('a:alpha'), {'val': '55000'})
        clr.append(al); sh.append(clr); ef.append(sh); el.append(ef)
    return sp


def txt(s, x, y, w, h, lines, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, wrap=True):
    """lines: list of dicts {t, size, color, bold, italic, space_after, bullet}"""
    tb = s.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0; tf.margin_bottom = 0
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ln.get('align', align)
        if ln.get('space_before') is not None:
            p.space_before = Pt(ln['space_before'])
        p.space_after = Pt(ln.get('space_after', 4))
        if ln.get('line_spacing'):
            p.line_spacing = ln['line_spacing']
        runtext = ln['t']
        if ln.get('bullet'):
            runtext = ln['t']
        r = p.add_run()
        r.text = runtext
        r.font.size = Pt(ln.get('size', 18))
        r.font.bold = ln.get('bold', False)
        r.font.italic = ln.get('italic', False)
        r.font.color.rgb = ln.get('color', LIGHT)
        r.font.name = ln.get('font', 'Segoe UI')
        if ln.get('bullet'):
            _bullet(p, ln.get('bullet_color', ORANGE))
        elif ln.get('nobullet'):
            _nobullet(p)
    return tb


def _bullet(p, color):
    pPr = p._pPr
    if pPr is None:
        pPr = p._p.get_or_add_pPr()
    buFont = pPr.makeelement(qn('a:buFont'), {'typeface': 'Arial'})
    buChar = pPr.makeelement(qn('a:buChar'), {'char': '▪'})
    clr = pPr.makeelement(qn('a:buClr'), {})
    sc = clr.makeelement(qn('a:srgbClr'), {'val': '%02X%02X%02X' % (color[0], color[1], color[2])})
    clr.append(sc)
    pPr.insert(0, buChar); pPr.insert(0, buFont); pPr.insert(0, clr)


def _nobullet(p):
    pPr = p._p.get_or_add_pPr()
    none = pPr.makeelement(qn('a:buNone'), {})
    pPr.append(none)


def accent_bar(s, x=Inches(0), y=Inches(0), w=Inches(0.18), h=SH, color=ORANGE):
    rect(s, x, y, w, h, fill=color)


def header(s, kicker, title, num):
    accent_bar(s)
    rect(s, Inches(0.55), Inches(0.55), Inches(0.55), Inches(0.10), fill=ORANGE)
    txt(s, Inches(0.55), Inches(0.62), Inches(11), Inches(0.4),
        [{'t': kicker, 'size': 13, 'color': GOLD, 'bold': True}])
    txt(s, Inches(0.5), Inches(0.95), Inches(11.5), Inches(0.8),
        [{'t': title, 'size': 30, 'color': WHITE, 'bold': True}])
    rect(s, Inches(0.55), Inches(1.72), Inches(12.2), Pt(1.4), fill=LINE)
    # page number chip
    c = rect(s, Inches(12.55), Inches(6.95), Inches(0.45), Inches(0.32), fill=NAVY2, line=LINE, line_w=0.75)
    txt(s, Inches(12.55), Inches(6.97), Inches(0.45), Inches(0.28),
        [{'t': str(num), 'size': 11, 'color': MUTED, 'bold': True, 'align': PP_ALIGN.CENTER}],
        anchor=MSO_ANCHOR.MIDDLE)
    txt(s, Inches(0.55), Inches(6.97), Inches(6), Inches(0.28),
        [{'t': 'AcquirerX  •  Internship Report', 'size': 10, 'color': MUTED}])


def lpu_logo(s, cx, cy, scale=1.0):
    """Draw a stylized LPU emblem centered at (cx, cy)."""
    r = Inches(0.95 * scale)
    outer = rect(s, cx - r, cy - r, 2 * r, 2 * r, fill=WHITE, shape=MSO_SHAPE.OVAL, shadow=True)
    r2 = Inches(0.86 * scale)
    rect(s, cx - r2, cy - r2, 2 * r2, 2 * r2, fill=NAVY, shape=MSO_SHAPE.OVAL)
    r3 = Inches(0.78 * scale)
    rect(s, cx - r3, cy - r3, 2 * r3, 2 * r3, fill=None, line=GOLD, line_w=2.0 * scale, shape=MSO_SHAPE.OVAL)
    # open book shape (simple) using a rounded rectangle accent
    txt(s, cx - r3, cy - Inches(0.62 * scale), 2 * r3, Inches(0.7 * scale),
        [{'t': 'LPU', 'size': 40 * scale, 'color': WHITE, 'bold': True, 'align': PP_ALIGN.CENTER}],
        anchor=MSO_ANCHOR.MIDDLE)
    rect(s, cx - Inches(0.5 * scale), cy + Inches(0.12 * scale), Inches(1.0 * scale), Pt(1.5), fill=GOLD)
    txt(s, cx - r3, cy + Inches(0.18 * scale), 2 * r3, Inches(0.5 * scale),
        [{'t': 'LOVELY\nPROFESSIONAL\nUNIVERSITY', 'size': 7 * scale, 'color': GOLD, 'bold': True, 'align': PP_ALIGN.CENTER, 'line_spacing': 0.95}],
        anchor=MSO_ANCHOR.MIDDLE)


# =================================================================
# SLIDE 1 — TITLE
# =================================================================
s = slide(); bg(s)
# decorative panels
rect(s, Inches(0), Inches(0), SW, Inches(0.22), fill=ORANGE)
rect(s, Inches(0), SH - Inches(0.22), SW, Inches(0.22), fill=ORANGE)
rect(s, Inches(8.7), Inches(0.6), Inches(4.2), Inches(6.3), fill=NAVY2)
lpu_logo(s, Inches(10.8), Inches(2.15), scale=1.15)
txt(s, Inches(8.8), Inches(3.5), Inches(4.0), Inches(2.6),
    [{'t': 'SUBMITTED BY', 'size': 11, 'color': GOLD, 'bold': True, 'align': PP_ALIGN.CENTER, 'space_after': 8},
     {'t': 'Valesh Chandrakar', 'size': 20, 'color': WHITE, 'bold': True, 'align': PP_ALIGN.CENTER, 'space_after': 2, 'nobullet': True},
     {'t': 'Reg. No. 12207909', 'size': 14, 'color': LIGHT, 'align': PP_ALIGN.CENTER, 'space_after': 14, 'nobullet': True},
     {'t': 'Lovely Professional University', 'size': 12, 'color': LIGHT, 'align': PP_ALIGN.CENTER, 'bold': True, 'nobullet': True},
     {'t': 'Jalandhar, Punjab, India', 'size': 11, 'color': MUTED, 'align': PP_ALIGN.CENTER, 'nobullet': True}])

txt(s, Inches(0.7), Inches(1.15), Inches(7.6), Inches(0.5),
    [{'t': 'INDUSTRIAL INTERNSHIP REPORT', 'size': 15, 'color': GOLD, 'bold': True}])
txt(s, Inches(0.7), Inches(1.75), Inches(7.7), Inches(2.2),
    [{'t': 'Full-Stack Software', 'size': 44, 'color': WHITE, 'bold': True, 'space_after': 0, 'line_spacing': 1.0},
     {'t': 'Engineering Internship', 'size': 44, 'color': WHITE, 'bold': True, 'space_after': 0, 'line_spacing': 1.0, 'nobullet': True}])
rect(s, Inches(0.72), Inches(3.7), Inches(1.2), Inches(0.08), fill=ORANGE)
txt(s, Inches(0.7), Inches(3.95), Inches(7.7), Inches(1.4),
    [{'t': 'IDE Java FSE – React (Stage 2 Plus)  •  GenC DevLed Skilling Program', 'size': 15, 'color': LIGHT, 'bold': True, 'space_after': 6},
     {'t': 'Capstone Project:  AcquirerX – Payment Acquiring Platform', 'size': 15, 'color': ORANGE, 'bold': True, 'nobullet': True}])
txt(s, Inches(0.7), Inches(5.5), Inches(7.7), Inches(1.4),
    [{'t': 'Organization:  Cognizant Technology Solutions', 'size': 13, 'color': LIGHT, 'space_after': 4},
     {'t': 'Program Duration:  14.24 Weeks  (5 Agile Sprints)', 'size': 13, 'color': LIGHT, 'nobullet': True, 'space_after': 4},
     {'t': 'Technology Track:  Java | Spring Boot | Microservices | React', 'size': 13, 'color': LIGHT, 'nobullet': True}])

# =================================================================
# SLIDE 2 — INDEX / CONTENTS
# =================================================================
s = slide(); bg(s)
header(s, 'OVERVIEW', 'Table of Contents', 2)
items_l = [
    ('01', 'Introduction & Objectives'),
    ('02', 'About the Organization'),
    ('03', 'Internship Program Overview'),
    ('04', 'DevLed Skilling Methodology'),
    ('05', 'Agile Training Structure'),
    ('06', 'Sprint 1 – Backend & Data Foundations'),
    ('07', 'Sprint 2 – API Development & Testing'),
]
items_r = [
    ('08', 'Sprint 3 – Microservices & Containers'),
    ('09', 'Sprint 4 – Advanced UI Development'),
    ('10', 'Sprint 5 – DevOps & Code Quality'),
    ('11', 'Capstone Project: AcquirerX'),
    ('12', 'Architecture & Tech Stack'),
    ('13', 'Evaluation & Learning Outcomes'),
    ('14', 'Conclusion'),
]
def toc_col(x, items):
    y = 2.05
    for num, title in items:
        rect(s, Inches(x), Inches(y), Inches(0.62), Inches(0.62), fill=CARD, line=LINE, line_w=0.75)
        txt(s, Inches(x), Inches(y), Inches(0.62), Inches(0.62),
            [{'t': num, 'size': 16, 'color': ORANGE, 'bold': True, 'align': PP_ALIGN.CENTER}],
            anchor=MSO_ANCHOR.MIDDLE)
        txt(s, Inches(x + 0.8), Inches(y), Inches(4.9), Inches(0.62),
            [{'t': title, 'size': 14, 'color': LIGHT, 'bold': True}], anchor=MSO_ANCHOR.MIDDLE)
        y += 0.72
toc_col(0.6, items_l)
toc_col(6.95, items_r)

# =================================================================
# Helper: bullet content slide with optional side panel
# =================================================================
def content_slide(kicker, title, num, bullets, sub=None):
    s = slide(); bg(s)
    header(s, kicker, title, num)
    lines = []
    if sub:
        lines.append({'t': sub, 'size': 15, 'color': GOLD, 'bold': True, 'space_after': 12, 'nobullet': True})
    for b in bullets:
        if isinstance(b, tuple):
            head, desc = b
            lines.append({'t': head, 'size': 17, 'color': WHITE, 'bold': True, 'bullet': True, 'space_after': 1, 'space_before': 6})
            lines.append({'t': desc, 'size': 13, 'color': MUTED, 'nobullet': True, 'space_after': 4, 'line_spacing': 1.05})
        else:
            lines.append({'t': b, 'size': 16, 'color': LIGHT, 'bullet': True, 'space_after': 7, 'line_spacing': 1.05})
    txt(s, Inches(0.7), Inches(2.0), Inches(11.9), Inches(4.8), lines)
    return s

# =================================================================
# SLIDE 3 — Introduction & Objectives
# =================================================================
s = slide(); bg(s)
header(s, 'CHAPTER 01', 'Introduction & Objectives', 3)
txt(s, Inches(0.7), Inches(2.0), Inches(7.1), Inches(4.6),
    [{'t': 'This report documents the industrial internship completed under the Cognizant GenC DevLed Skilling Program on the "IDE Java FSE – React (Stage 2 Plus)" track — a 14.24-week immersive, project-based full-stack engineering program.', 'size': 15, 'color': LIGHT, 'nobullet': True, 'space_after': 14, 'line_spacing': 1.15},
     {'t': 'Objectives of the Internship', 'size': 16, 'color': GOLD, 'bold': True, 'nobullet': True, 'space_after': 8},
     {'t': 'Build production-grade full-stack engineering skills across backend, frontend and DevOps', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6},
     {'t': 'Apply Agile/Scrum practices in a simulated real-world delivery environment', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6},
     {'t': 'Design and deliver an end-to-end capstone project (AcquirerX)', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6},
     {'t': 'Achieve day-one billability through hands-on, outcome-driven learning', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6}])
# stat cards
def stat(x, y, big, small):
    rect(s, Inches(x), Inches(y), Inches(2.55), Inches(1.35), fill=CARD, line=LINE, line_w=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    txt(s, Inches(x), Inches(y + 0.18), Inches(2.55), Inches(0.7),
        [{'t': big, 'size': 30, 'color': ORANGE, 'bold': True, 'align': PP_ALIGN.CENTER}], anchor=MSO_ANCHOR.MIDDLE)
    txt(s, Inches(x), Inches(y + 0.85), Inches(2.55), Inches(0.4),
        [{'t': small, 'size': 11, 'color': LIGHT, 'align': PP_ALIGN.CENTER, 'bold': True}], anchor=MSO_ANCHOR.MIDDLE)
stat(8.2, 2.05, '14.24', 'WEEKS DURATION')
stat(10.85, 2.05, '5', 'AGILE SPRINTS')
stat(8.2, 3.55, '9', 'MICROSERVICES BUILT')
stat(10.85, 3.55, '20+', 'TOOLS & FRAMEWORKS')
rect(s, Inches(8.2), Inches(5.05), Inches(5.2), Inches(1.55), fill=NAVY2, line=ORANGE, line_w=1.0, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, Inches(8.45), Inches(5.2), Inches(4.8), Inches(1.3),
    [{'t': 'CAPSTONE OUTCOME', 'size': 11, 'color': GOLD, 'bold': True, 'nobullet': True, 'space_after': 4},
     {'t': 'A cloud-ready payment acquiring platform built with Spring Boot microservices and a React SPA.', 'size': 13, 'color': LIGHT, 'nobullet': True, 'line_spacing': 1.1}])

# =================================================================
# SLIDE 4 — About the Organization
# =================================================================
content_slide('CHAPTER 02', 'About the Organization', 4, [
    ('Cognizant Technology Solutions', 'A leading multinational IT services and consulting company delivering digital engineering, consulting and operations services to global clients.'),
    ('GenC – Generation Cognizant', 'Cognizant’s entry-level talent program that trains fresh engineers into industry-ready professionals through structured, role-aligned skilling tracks.'),
    ('DevLed Skilling Program', 'A transformative, project-based training initiative that simulates a real-world software delivery environment from day one — agile teams, sprint cycles and live ceremonies.'),
    ('Training Track', 'IDE Java FSE – React (Stage 2 Plus): full-stack engineering across Java, Spring Boot, microservices, React, testing, containers and cloud/DevOps.'),
])

# =================================================================
# SLIDE 5 — Program Overview
# =================================================================
content_slide('CHAPTER 03', 'Internship Program Overview', 5, [
    ('Self-Learning Modules', 'Curated e-learning, videos, readings and quizzes hosted on the GenC Learn platform, mapped to each sprint’s technical scope.'),
    ('Hands-On Exercises', 'Mandatory coding challenges and an Integrated Capability Test reinforcing each framework and language concept.'),
    ('Classroom Sessions', 'Daily instructor-led (SME) sessions for concept reinforcement, Q&A and live coding.'),
    ('Agile Ceremonies', 'Daily stand-ups, sprint planning, reviews and retrospectives simulating real delivery teams.'),
    ('Capstone Project (IDP)', 'An Integrated Development Project carried across all five sprints — designed, built and delivered as a full-stack application.'),
])

# =================================================================
# SLIDE 6 — DevLed Methodology (Why DevLed)
# =================================================================
content_slide('CHAPTER 04', 'DevLed Skilling Methodology', 6, [
    ('Real-World Simulation', 'Work in agile teams, attend ceremonies and follow sprint cycles exactly like a live customer project.'),
    ('End-to-End Exposure', 'From UI to backend services, testing, logging and DevOps — the full software development lifecycle.'),
    ('Customer-Centric Mindset', 'Emphasis on delivering value to stakeholders, fostering ownership and accountability.'),
    ('Hands-On & Outcome Driven', 'Guided exercises, classroom sessions and a capstone make learning deeply practical.'),
    ('Day-One Billability', 'Graduates are equipped with the skills, mindset and experience to contribute to real projects immediately.'),
])

# =================================================================
# SLIDE 7 — Agile Training Structure (table)
# =================================================================
s = slide(); bg(s)
header(s, 'CHAPTER 05', 'Agile Training Structure — 5 Sprints', 7)
rows = [
    ('Sprint', 'Dur.', 'Phase', 'Key Modules'),
    ('Sprint 1', '3.02 w', 'Backend & Data Foundations', 'Agile, Jira, Git, DSA, Design Patterns, Spring Core, Maven, Spring Data JPA + Hibernate'),
    ('Sprint 2', '2.40 w', 'API Development & Testing', 'Spring REST (Boot 3), Backend Debugging, TDD with JUnit & Mockito, SLF4J, Lombok'),
    ('Sprint 3', '1.91 w', 'Microservices & Containers', 'Microservices with Spring Boot 3 & Spring Cloud, Docker'),
    ('Sprint 4', '2.51 w', 'Advanced UI Development', 'Node.js, TypeScript, Bootstrap 5, React, Front-end Debugging'),
    ('Sprint 5', '2.00 w', 'DevOps, Cloud & Code Quality', 'Code Quality Standards, SonarQube, Cloud & DevOps with AWS'),
]
x0 = 0.6; y0 = 2.0
widths = [1.35, 0.95, 3.0, 6.8]
rh = [0.5] + [0.78]*5
colors_accent = [ORANGE, GOLD, ORANGE, GOLD, ORANGE]
yy = y0
for ri, row in enumerate(rows):
    xx = x0
    head = ri == 0
    for ci, cell in enumerate(row):
        fill = NAVY2 if head else (CARD if ri % 2 else RGBColor(0x1B, 0x2B, 0x52))
        rect(s, Inches(xx), Inches(yy), Inches(widths[ci]), Inches(rh[ri]), fill=fill, line=LINE, line_w=0.75)
        if head:
            txt(s, Inches(xx+0.1), Inches(yy), Inches(widths[ci]-0.2), Inches(rh[ri]),
                [{'t': cell, 'size': 13, 'color': GOLD, 'bold': True}], anchor=MSO_ANCHOR.MIDDLE)
        elif ci == 0:
            txt(s, Inches(xx+0.12), Inches(yy), Inches(widths[ci]-0.2), Inches(rh[ri]),
                [{'t': cell, 'size': 14, 'color': WHITE, 'bold': True}], anchor=MSO_ANCHOR.MIDDLE)
        elif ci == 1:
            txt(s, Inches(xx+0.05), Inches(yy), Inches(widths[ci]-0.1), Inches(rh[ri]),
                [{'t': cell, 'size': 12, 'color': ORANGE, 'bold': True, 'align': PP_ALIGN.CENTER}], anchor=MSO_ANCHOR.MIDDLE)
        else:
            sz = 12 if ci == 2 else 11
            col = LIGHT if ci == 2 else MUTED
            bold = ci == 2
            txt(s, Inches(xx+0.12), Inches(yy), Inches(widths[ci]-0.24), Inches(rh[ri]),
                [{'t': cell, 'size': sz, 'color': col, 'bold': bold, 'line_spacing': 1.0}], anchor=MSO_ANCHOR.MIDDLE)
        xx += widths[ci]
    yy += rh[ri]

# =================================================================
# SLIDES 8-12 — Sprint detail slides
# =================================================================
def sprint_slide(num, kicker, title, phase, modules, focus):
    s = slide(); bg(s)
    header(s, kicker, title, num)
    # left module list
    rect(s, Inches(0.6), Inches(2.0), Inches(0.62), Inches(0.5), fill=ORANGE)
    txt(s, Inches(0.6), Inches(2.0), Inches(7.2), Inches(0.5),
        [{'t': '  ' + phase, 'size': 16, 'color': WHITE, 'bold': True}], anchor=MSO_ANCHOR.MIDDLE)
    lines = [{'t': 'Modules Covered', 'size': 13, 'color': GOLD, 'bold': True, 'nobullet': True, 'space_after': 8, 'space_before': 6}]
    for m in modules:
        lines.append({'t': m, 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 7, 'line_spacing': 1.05})
    txt(s, Inches(0.7), Inches(2.7), Inches(7.0), Inches(4.2), lines)
    # right focus panel
    rect(s, Inches(8.0), Inches(2.0), Inches(4.75), Inches(4.6), fill=NAVY2, line=LINE, line_w=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    fl = [{'t': 'WHAT I PRACTISED', 'size': 12, 'color': GOLD, 'bold': True, 'nobullet': True, 'space_after': 10}]
    for f in focus:
        fl.append({'t': f, 'size': 13, 'color': LIGHT, 'bullet': True, 'bullet_color': GREEN, 'space_after': 9, 'line_spacing': 1.08})
    txt(s, Inches(8.3), Inches(2.25), Inches(4.2), Inches(4.1), fl)
    return s

sprint_slide(8, 'CHAPTER 06 • SPRINT 1', 'Backend & Data Foundations', 'Sprint 1 — 3.02 weeks',
    ['Agile Methodology & Scrum framework', 'Jira Basics — backlog, boards, sprints', 'Git Basics — branching & collaboration',
     'Data Structures & Algorithms', 'Design Patterns & SOLID Principles', 'Spring Core & Maven build tool', 'Spring Data JPA with Spring Boot & Hibernate'],
    ['Set up the project environment and Git workflow', 'Modelled JPA entities, repositories & relationships',
     'Implemented CRUD with derived & @Query methods', 'Applied pagination, sorting and auditing', 'Established the AcquirerX domain & data layer'])

sprint_slide(9, 'CHAPTER 07 • SPRINT 2', 'API Development & Testing', 'Sprint 2 — 2.40 weeks',
    ['Spring REST using Spring Boot 3', 'RESTful CRUD, DTOs & validation', 'Exception handling & content negotiation',
     'Application Debugging (Backend)', 'TDD using JUnit and Mockito', 'SLF4J logging & Lombok'],
    ['Built REST controllers with proper HTTP semantics', 'Mapped entities to DTOs & validated input',
     'Wrote unit tests with JUnit + Mockito (MockMvc)', 'Added structured logging via SLF4J', 'Cleared the Interim Evaluation (RAG: Green)'])

sprint_slide(10, 'CHAPTER 08 • SPRINT 3', 'Microservices & Containerization', 'Sprint 3 — 1.91 weeks',
    ['Microservices architecture (MSA) concepts', 'Spring Cloud — Eureka service discovery', 'Spring Cloud Gateway (API Gateway)',
     'OpenFeign declarative REST clients', 'Resilience4j circuit breakers', 'Docker & Docker Compose'],
    ['Decomposed AcquirerX into 9 microservices', 'Configured Eureka discovery & gateway routing',
     'Implemented inter-service calls with Feign', 'Added circuit breakers with fallbacks', 'Containerized services with Docker Compose'])

sprint_slide(11, 'CHAPTER 09 • SPRINT 4', 'Advanced UI Development', 'Sprint 4 — 2.51 weeks',
    ['Node.js fundamentals & module system', 'TypeScript basics & typing', 'Bootstrap 5 responsive UI',
     'React (component model, hooks, routing)', 'Front-end Application Debugging (DevTools)'],
    ['Built the AcquirerX React 19 + Vite SPA', 'Created role-based routing & protected views',
     'Integrated Axios with the API gateway', 'Used React Hook Form + Zod for validation', 'Styled a responsive dashboard with Bootstrap'])

sprint_slide(12, 'CHAPTER 10 • SPRINT 5', 'DevOps, Cloud & Code Quality', 'Sprint 5 — 2.00 weeks',
    ['Code Quality Standards & best practices', 'SonarQube static analysis', 'Cloud & DevOps basics using AWS',
     'CI/CD fundamentals', 'Secure coding (mandatory learning)'],
    ['Analysed code quality with SonarQube', 'Applied secure-coding & clean-code practices',
     'Learned cloud service & deployment models', 'Prepared local deployment of all services', 'Cleared the Final Evaluation & assessment'])

# =================================================================
# SLIDE 13 — Capstone: AcquirerX overview
# =================================================================
s = slide(); bg(s)
header(s, 'CHAPTER 11 • CAPSTONE', 'AcquirerX — Payment Acquiring Platform', 13)
txt(s, Inches(0.7), Inches(2.0), Inches(7.1), Inches(4.6),
    [{'t': 'AcquirerX is a microservices-based payment acquiring platform that lets an acquiring bank onboard merchants, manage POS terminals, authorize card transactions, run risk checks, settle funds and handle disputes — end to end.', 'size': 15, 'color': LIGHT, 'nobullet': True, 'space_after': 14, 'line_spacing': 1.15},
     {'t': 'Core Capabilities', 'size': 16, 'color': GOLD, 'bold': True, 'nobullet': True, 'space_after': 8},
     {'t': 'Merchant onboarding with KYC, pricing & settlement profiles', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6},
     {'t': 'Terminal / POS provisioning and management', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6},
     {'t': 'Card transaction authorization with idempotency & PAN masking', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6},
     {'t': 'Real-time risk scoring with a fail-closed policy', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6},
     {'t': 'Settlement batches, payouts and dispute / chargeback handling', 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 6}])
# role panel
rect(s, Inches(8.1), Inches(2.0), Inches(4.65), Inches(4.6), fill=NAVY2, line=ORANGE, line_w=1.0, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, Inches(8.4), Inches(2.2), Inches(4.1), Inches(4.2),
    [{'t': 'ROLE-BASED ACCESS (RBAC)', 'size': 12, 'color': GOLD, 'bold': True, 'nobullet': True, 'space_after': 10},
     {'t': 'ADMIN — full platform control', 'size': 13, 'color': LIGHT, 'bullet': True, 'space_after': 7},
     {'t': 'RISK — review & risk decisions', 'size': 13, 'color': LIGHT, 'bullet': True, 'space_after': 7},
     {'t': 'DISPUTES — chargebacks & cases', 'size': 13, 'color': LIGHT, 'bullet': True, 'space_after': 7},
     {'t': 'RECON — settlement & recon', 'size': 13, 'color': LIGHT, 'bullet': True, 'space_after': 7},
     {'t': 'MERCHANT_OPS — onboarding', 'size': 13, 'color': LIGHT, 'bullet': True, 'space_after': 7},
     {'t': 'POS_OPS — terminal management', 'size': 13, 'color': LIGHT, 'bullet': True, 'space_after': 7}])

# =================================================================
# SLIDE 14 — Architecture (9 microservices)
# =================================================================
s = slide(); bg(s)
header(s, 'CHAPTER 12', 'System Architecture', 14)
# top: client + gateway
def node(x, y, w, h, label, sub, fill, lc):
    rect(s, Inches(x), Inches(y), Inches(w), Inches(h), fill=fill, line=lc, line_w=1.0, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    txt(s, Inches(x), Inches(y+0.06), Inches(w), Inches(h-0.1),
        [{'t': label, 'size': 12.5, 'color': WHITE, 'bold': True, 'align': PP_ALIGN.CENTER, 'space_after': 1},
         {'t': sub, 'size': 9, 'color': LIGHT, 'align': PP_ALIGN.CENTER, 'nobullet': True}], anchor=MSO_ANCHOR.MIDDLE)
node(4.4, 1.95, 4.5, 0.7, 'React 19 SPA  (Vite + Bootstrap)', 'Browser client — role-based UI', CARD, LINE)
node(4.4, 2.95, 4.5, 0.7, 'Spring Cloud API Gateway', 'JWT validation • routing • role headers', RGBColor(0x3A,0x2A,0x12), GOLD)
# eureka on side
node(10.2, 2.45, 2.55, 0.7, 'Eureka Server', 'Service discovery', NAVY2, LINE)
# microservices grid
services = [
    ('Auth', 'auth-service'), ('Merchant', 'merchant-service'), ('Terminal', 'terminal-service'),
    ('Transaction', 'transaction-service'), ('Risk', 'risk-service'), ('Settlement', 'settlement-service'),
    ('Ops', 'ops-service'),
]
gx, gy, gw, gh, gap = 0.6, 4.15, 1.66, 0.95, 0.13
x = gx
for i,(nm, svc) in enumerate(services):
    rect(s, Inches(x), Inches(gy), Inches(gw), Inches(gh), fill=CARD, line=ORANGE, line_w=0.9, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    txt(s, Inches(x), Inches(gy+0.1), Inches(gw), Inches(gh-0.15),
        [{'t': nm, 'size': 13, 'color': WHITE, 'bold': True, 'align': PP_ALIGN.CENTER, 'space_after': 2},
         {'t': 'MySQL DB', 'size': 9, 'color': GREEN, 'align': PP_ALIGN.CENTER, 'nobullet': True}], anchor=MSO_ANCHOR.MIDDLE)
    x += gw + gap
txt(s, Inches(0.6), Inches(5.25), Inches(12.2), Inches(0.5),
    [{'t': '7 business microservices — each with its own MySQL schema (database-per-service pattern)', 'size': 12, 'color': MUTED, 'nobullet': True, 'align': PP_ALIGN.CENTER}])
# patterns row
rect(s, Inches(0.6), Inches(5.75), Inches(12.15), Inches(1.0), fill=NAVY2, line=LINE, line_w=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, Inches(0.85), Inches(5.85), Inches(11.7), Inches(0.8),
    [{'t': 'Cross-cutting patterns', 'size': 11, 'color': GOLD, 'bold': True, 'nobullet': True, 'space_after': 3},
     {'t': 'OpenFeign clients  •  Resilience4j circuit breakers + fallbacks  •  JWT (HS256) security  •  Idempotency keys  •  PAN masking  •  Fail-closed risk policy', 'size': 12.5, 'color': LIGHT, 'nobullet': True}])

# =================================================================
# SLIDE 15 — Tech Stack
# =================================================================
s = slide(); bg(s)
header(s, 'CHAPTER 12', 'Technology Stack', 15)
groups = [
    ('Backend', GOLD, ['Java 21', 'Spring Boot 3.3.4', 'Spring Data JPA', 'Hibernate', 'Spring Security', 'Maven']),
    ('Microservices', ORANGE, ['Netflix Eureka', 'Spring Cloud Gateway', 'OpenFeign', 'Resilience4j', 'JWT (HS256)']),
    ('Frontend', GREEN, ['React 19', 'Vite', 'TypeScript', 'Bootstrap 5', 'Axios', 'React Hook Form + Zod']),
    ('Data & DevOps', RGBColor(0x5B,0x9B,0xF5), ['MySQL 8.4', 'Docker', 'Docker Compose', 'SonarQube', 'Git / Jira', 'AWS (basics)']),
]
gw = 2.95; gh = 4.4; gap = 0.18; x = 0.6; y = 2.05
for name, col, items in groups:
    rect(s, Inches(x), Inches(y), Inches(gw), Inches(gh), fill=CARD, line=LINE, line_w=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    rect(s, Inches(x), Inches(y), Inches(gw), Inches(0.6), fill=col, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    txt(s, Inches(x), Inches(y), Inches(gw), Inches(0.6),
        [{'t': name, 'size': 16, 'color': NAVY, 'bold': True, 'align': PP_ALIGN.CENTER}], anchor=MSO_ANCHOR.MIDDLE)
    lines = []
    for it in items:
        lines.append({'t': it, 'size': 14, 'color': LIGHT, 'bullet': True, 'bullet_color': col, 'space_after': 11})
    txt(s, Inches(x+0.28), Inches(y+0.85), Inches(gw-0.5), Inches(gh-1.0), lines)
    x += gw + gap

# =================================================================
# SLIDE 16 — Evaluation & Learning Outcomes
# =================================================================
s = slide(); bg(s)
header(s, 'CHAPTER 13', 'Evaluation & Learning Outcomes', 16)
# eval cards
rect(s, Inches(0.6), Inches(2.0), Inches(6.0), Inches(2.05), fill=NAVY2, line=GREEN, line_w=1.0, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, Inches(0.85), Inches(2.15), Inches(5.5), Inches(1.8),
    [{'t': 'INTERIM EVALUATION  —  after Sprint 2', 'size': 13, 'color': GREEN, 'bold': True, 'nobullet': True, 'space_after': 5},
     {'t': 'One-on-one technical + project review covering foundational skills, agile practices, backend, data access and testing. Graded on RAG scale.', 'size': 12.5, 'color': LIGHT, 'nobullet': True, 'line_spacing': 1.1, 'space_after': 5},
     {'t': 'Outcome: Green — on track', 'size': 13, 'color': WHITE, 'bold': True, 'nobullet': True}])
rect(s, Inches(6.75), Inches(2.0), Inches(6.0), Inches(2.05), fill=NAVY2, line=GREEN, line_w=1.0, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, Inches(7.0), Inches(2.15), Inches(5.5), Inches(1.8),
    [{'t': 'FINAL EVALUATION  —  end of Sprint 5', 'size': 13, 'color': GREEN, 'bold': True, 'nobullet': True, 'space_after': 5},
     {'t': 'Technical interview + capstone walkthrough covering full-stack development, microservices, code quality and DevOps, plus the HackerRank final assessment.', 'size': 12.5, 'color': LIGHT, 'nobullet': True, 'line_spacing': 1.1, 'space_after': 5},
     {'t': 'Outcome: Green — successful completion', 'size': 13, 'color': WHITE, 'bold': True, 'nobullet': True}])
txt(s, Inches(0.6), Inches(4.25), Inches(12.1), Inches(0.5),
    [{'t': 'Key Learning Outcomes', 'size': 16, 'color': GOLD, 'bold': True, 'nobullet': True}])
oc_l = ['End-to-end full-stack engineering (Java + React)', 'Designing & building Spring Boot microservices', 'Agile/Scrum delivery in sprint cycles']
oc_r = ['Test-driven development with JUnit & Mockito', 'Containerization with Docker & code quality with SonarQube', 'Secure coding, JWT auth and resilient service design']
txt(s, Inches(0.7), Inches(4.85), Inches(6.0), Inches(2.2),
    [{'t': o, 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 10, 'line_spacing': 1.05} for o in oc_l])
txt(s, Inches(6.85), Inches(4.85), Inches(6.0), Inches(2.2),
    [{'t': o, 'size': 14, 'color': LIGHT, 'bullet': True, 'space_after': 10, 'line_spacing': 1.05} for o in oc_r])

# =================================================================
# SLIDE 17 — Conclusion / Thank You
# =================================================================
s = slide(); bg(s)
rect(s, Inches(0), Inches(0), SW, Inches(0.22), fill=ORANGE)
rect(s, Inches(0), SH - Inches(0.22), SW, Inches(0.22), fill=ORANGE)
lpu_logo(s, Inches(6.66), Inches(1.9), scale=1.0)
txt(s, Inches(1), Inches(3.15), Inches(11.33), Inches(0.8),
    [{'t': 'Conclusion', 'size': 36, 'color': WHITE, 'bold': True, 'align': PP_ALIGN.CENTER}])
txt(s, Inches(1.8), Inches(4.0), Inches(9.73), Inches(1.6),
    [{'t': 'The IDE Java FSE – React (Stage 2 Plus) internship provided complete, hands-on exposure to the modern full-stack software lifecycle. Delivering the AcquirerX capstone consolidated backend, microservices, frontend and DevOps skills in a real, delivery-style environment — achieving the program’s goal of day-one billability.', 'size': 15, 'color': LIGHT, 'align': PP_ALIGN.CENTER, 'nobullet': True, 'line_spacing': 1.25}])
txt(s, Inches(1), Inches(5.9), Inches(11.33), Inches(0.9),
    [{'t': 'Thank You', 'size': 26, 'color': ORANGE, 'bold': True, 'align': PP_ALIGN.CENTER, 'space_after': 4},
     {'t': 'Valesh Chandrakar  •  Reg. No. 12207909  •  Lovely Professional University', 'size': 13, 'color': MUTED, 'align': PP_ALIGN.CENTER, 'nobullet': True}])

out = r'C:\Users\2478553\OneDrive - Cognizant\Documents\AquireX\ax\internship_report\AcquirerX_Internship_Presentation.pptx'
prs.save(out)
print('Saved:', out)
print('Slides:', len(prs.slides._sldIdLst))
