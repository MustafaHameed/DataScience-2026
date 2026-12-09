"""Generate a lecture deck about Agile development, Scrum, and XP."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


OUT = Path(__file__).with_name("Agile_Development_Techniques_Lecture.pptx")

W, H = Inches(13.333), Inches(7.5)
NAVY = RGBColor(0x10, 0x2A, 0x43)
BLUE = RGBColor(0x1F, 0x6F, 0x8B)
TEAL = RGBColor(0x2A, 0x9D, 0x8F)
GOLD = RGBColor(0xE9, 0xA8, 0x2A)
CORAL = RGBColor(0xE7, 0x6F, 0x51)
INK = RGBColor(0x1F, 0x29, 0x37)
MUTED = RGBColor(0x5F, 0x6B, 0x76)
PAPER = RGBColor(0xF7, 0xF9, 0xFB)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
PALE_BLUE = RGBColor(0xE8, 0xF2, 0xF6)
PALE_TEAL = RGBColor(0xE7, 0xF5, 0xF1)
PALE_GOLD = RGBColor(0xFC, 0xF3, 0xDE)
PALE_CORAL = RGBColor(0xFC, 0xED, 0xE8)
LINE = RGBColor(0xD6, 0xDF, 0xE5)

FONT = "Aptos"
TITLE_FONT = "Aptos Display"


def rect(slide, x, y, w, h, fill, radius=False, line=None):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line or fill
    if radius:
        shape.adjustments[0] = 0.08
    return shape


def textbox(slide, x, y, w, h, text="", size=20, color=INK, bold=False,
            font=FONT, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(x, y, w, h)
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = 0
    frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = valign
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def add_paragraph(frame, text, size=18, color=INK, bold=False, level=0,
                  bullet=True, space_after=8):
    paragraph = frame.add_paragraph()
    paragraph.text = text
    paragraph.level = level
    paragraph.font.name = FONT
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = color
    paragraph.space_after = Pt(space_after)
    if bullet:
        paragraph.text = f"•  {text}"
    return paragraph


def base_slide(prs, section, title, number, subtitle=None, dark=False):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = NAVY if dark else PAPER
    rect(slide, 0, 0, W, H, bg)
    rect(slide, 0, 0, Inches(0.18), H, GOLD if dark else TEAL)
    if not dark:
        textbox(slide, Inches(0.65), Inches(0.35), Inches(4.8), Inches(0.28),
                section.upper(), 11, TEAL, True)
        textbox(slide, Inches(0.65), Inches(0.68), Inches(11.7), Inches(0.7),
                title, 28, NAVY, True, TITLE_FONT)
        if subtitle:
            textbox(slide, Inches(0.65), Inches(1.38), Inches(11.4), Inches(0.4),
                    subtitle, 13, MUTED)
        rect(slide, Inches(0.65), Inches(6.92), Inches(12.0), Inches(0.02), LINE)
        textbox(slide, Inches(0.65), Inches(7.02), Inches(9.5), Inches(0.22),
                "Agile Development Techniques · Lecture", 9, MUTED)
        textbox(slide, Inches(11.8), Inches(7.02), Inches(0.8), Inches(0.22),
                f"{number:02d}", 9, MUTED, True, align=PP_ALIGN.RIGHT)
    return slide


def card(slide, x, y, w, h, title, body, accent=TEAL, fill=WHITE,
         title_size=18, body_size=14):
    shadow = rect(slide, x + Inches(0.05), y + Inches(0.06), w, h, LINE, True)
    shadow.fill.transparency = 65
    box = rect(slide, x, y, w, h, fill, True, LINE)
    rect(slide, x, y, Inches(0.08), h, accent, True)
    textbox(slide, x + Inches(0.28), y + Inches(0.22), w - Inches(0.52),
            Inches(0.34), title, title_size, NAVY, True)
    text = slide.shapes.add_textbox(
        x + Inches(0.28), y + Inches(0.72), w - Inches(0.52), h - Inches(0.9)
    )
    frame = text.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = 0
    frame.margin_top = frame.margin_bottom = 0
    if isinstance(body, str):
        frame.paragraphs[0].text = body
        frame.paragraphs[0].font.name = FONT
        frame.paragraphs[0].font.size = Pt(body_size)
        frame.paragraphs[0].font.color.rgb = INK
    else:
        frame.paragraphs[0].text = ""
        for index, item in enumerate(body):
            add_paragraph(frame, item, body_size, INK, space_after=5)
        if frame.paragraphs[0].text == "":
            frame._element.remove(frame.paragraphs[0]._element)
    return box


def section_label(slide, x, y, text, fill=TEAL):
    pill = rect(slide, x, y, Inches(1.35), Inches(0.36), fill, True)
    textbox(slide, x, y + Inches(0.03), Inches(1.35), Inches(0.24), text,
            10, WHITE, True, align=PP_ALIGN.CENTER)
    return pill


def add_title_slide(prs):
    slide = base_slide(prs, "", "", 1, dark=True)
    rect(slide, Inches(8.95), 0, Inches(4.38), H, BLUE)
    rect(slide, Inches(9.38), Inches(0.8), Inches(3.2), Inches(5.9), NAVY, True)

    for y, color, width in [
        (1.25, GOLD, 2.1),
        (2.18, TEAL, 2.7),
        (3.11, CORAL, 2.35),
        (4.04, WHITE, 2.7),
        (4.97, GOLD, 1.75),
    ]:
        rect(slide, Inches(9.9), Inches(y), Inches(width), Inches(0.42), color, True)
    textbox(slide, Inches(9.93), Inches(5.8), Inches(2.5), Inches(0.45),
            "DELIVER → LEARN → ADAPT", 11, WHITE, True)

    section_label(slide, Inches(0.78), Inches(0.65), "LECTURE", GOLD)
    textbox(slide, Inches(0.78), Inches(1.3), Inches(7.7), Inches(1.75),
            "Agile Development\nTechniques", 42, WHITE, True, TITLE_FONT)
    textbox(slide, Inches(0.8), Inches(3.45), Inches(6.9), Inches(0.65),
            "Scrum, Extreme Programming, and practical hybrid teams",
            20, RGBColor(0xCF, 0xE4, 0xEB))
    rect(slide, Inches(0.8), Inches(4.45), Inches(1.15), Inches(0.05), GOLD)
    textbox(slide, Inches(0.8), Inches(4.75), Inches(7.2), Inches(0.9),
            "Dr. Mustafa Hameed\nInformation Technology · Fall 2026",
            15, WHITE)
    return slide


def add_objectives(prs):
    slide = base_slide(prs, "Orientation", "Learning outcomes", 2,
                       "What students should be able to do after this lecture")
    outcomes = [
        ("01", "Explain why", "Agile emerged for uncertain and changing requirements"),
        ("02", "Map Scrum", "Connect roles, events, artifacts, and a sprint cycle"),
        ("03", "Use XP practices", "Apply TDD, pair programming, refactoring, and CI"),
        ("04", "Choose deliberately", "Compare methods and avoid “Agile theatre”"),
    ]
    for i, (num, title, body) in enumerate(outcomes):
        x = Inches(0.68 + i * 3.1)
        rect(slide, x, Inches(2.05), Inches(2.75), Inches(3.95), WHITE, True, LINE)
        textbox(slide, x + Inches(0.25), Inches(2.3), Inches(0.8), Inches(0.55),
                num, 26, [TEAL, BLUE, CORAL, GOLD][i], True, TITLE_FONT)
        textbox(slide, x + Inches(0.25), Inches(3.05), Inches(2.2), Inches(0.4),
                title, 18, NAVY, True)
        textbox(slide, x + Inches(0.25), Inches(3.7), Inches(2.2), Inches(1.25),
                body, 14, INK)
        rect(slide, x + Inches(0.25), Inches(5.45), Inches(0.75), Inches(0.06),
             [TEAL, BLUE, CORAL, GOLD][i])
    return slide


def add_why_agile(prs):
    slide = base_slide(prs, "Foundations", "Why Agile changed software delivery", 3)
    card(slide, Inches(0.7), Inches(1.95), Inches(3.65), Inches(4.45),
         "Predictive delivery", [
             "Assumes requirements can be fixed early",
             "Delays usable feedback until late stages",
             "Makes changes expensive and slow",
             "Optimizes a plan more than learning",
         ], CORAL, PALE_CORAL)
    card(slide, Inches(4.83), Inches(1.95), Inches(3.65), Inches(4.45),
         "Adaptive delivery", [
             "Builds a usable slice in short increments",
             "Collects evidence from users and the system",
             "Reorders work as value and risk become clear",
             "Treats change as an input, not failure",
         ], TEAL, PALE_TEAL)
    card(slide, Inches(8.96), Inches(1.95), Inches(3.65), Inches(4.45),
         "The Agile mindset", [
             "People and collaboration over rigid process",
             "Working software over excessive documentation",
             "Customer partnership over contract negotiation",
             "Responding to change over following a plan",
         ], GOLD, PALE_GOLD)
    return slide


def add_loop(prs):
    slide = base_slide(prs, "Foundations", "Agile is a learning loop", 4,
                       "Short feedback cycles reduce uncertainty faster")
    steps = [
        ("1", "Understand", "Clarify a valuable outcome"),
        ("2", "Design small", "Slice work into a testable increment"),
        ("3", "Build", "Collaborate, integrate, automate"),
        ("4", "Demonstrate", "Show real working behaviour"),
        ("5", "Measure", "Observe value, quality, and constraints"),
        ("6", "Adapt", "Change process and priorities"),
    ]
    centers = [
        (1.65, 2.55), (4.0, 2.1), (6.55, 2.55),
        (6.55, 5.0), (4.0, 5.45), (1.65, 5.0),
    ]
    for i, ((num, title, body), (cx, cy)) in enumerate(zip(steps, centers)):
        x, y = Inches(cx - 0.75), Inches(cy - 0.75)
        rect(slide, x, y, Inches(1.5), Inches(1.5), WHITE, True, LINE)
        textbox(slide, x, y + Inches(0.18), Inches(1.5), Inches(0.32),
                num, 16, [TEAL, BLUE, CORAL, GOLD, TEAL, BLUE][i],
                True, align=PP_ALIGN.CENTER)
        textbox(slide, x + Inches(0.08), y + Inches(0.53), Inches(1.34),
                Inches(0.3), title, 14, NAVY, True, align=PP_ALIGN.CENTER)
        textbox(slide, x + Inches(0.13), y + Inches(0.9), Inches(1.24),
                Inches(0.45), body, 9, MUTED, align=PP_ALIGN.CENTER)
        if i < len(centers):
            nx, ny = centers[(i + 1) % len(centers)]
            line = slide.shapes.add_connector(
                MSO_CONNECTOR.STRAIGHT, Inches(cx + (0.62 if nx > cx else -0.62)),
                Inches(cy), Inches(nx - (0.62 if nx > cx else -0.62)), Inches(ny)
            )
            line.line.color.rgb = LINE
            line.line.width = Pt(2)
            line.line.end_arrowhead = True
    rect(slide, Inches(8.9), Inches(2.08), Inches(3.55), Inches(3.92), NAVY, True)
    textbox(slide, Inches(9.2), Inches(2.42), Inches(2.9), Inches(0.45),
            "The key question", 18, GOLD, True)
    textbox(slide, Inches(9.2), Inches(3.1), Inches(2.85), Inches(1.4),
            "How quickly can the team learn something that changes the next decision?",
            22, WHITE, True, TITLE_FONT)
    textbox(slide, Inches(9.2), Inches(5.0), Inches(2.75), Inches(0.5),
            "Not: how busy did everyone look?", 12, RGBColor(0xCF, 0xE4, 0xEB))
    return slide


def add_scrum_overview(prs):
    slide = base_slide(prs, "Scrum", "Scrum: organize work around a product goal", 5)
    card(slide, Inches(0.72), Inches(1.95), Inches(3.8), Inches(1.5),
         "Purpose", "Deliver useful increments and inspect/adapt progress toward a Product Goal.",
         BLUE, PALE_BLUE, 18, 14)
    card(slide, Inches(4.77), Inches(1.95), Inches(3.8), Inches(1.5),
         "Container", "Sprint: a fixed-length event (usually 1–4 weeks) in which other Scrum events occur.",
         TEAL, PALE_TEAL, 18, 14)
    card(slide, Inches(8.82), Inches(1.95), Inches(3.8), Inches(1.5),
         "Result", "A usable, quality-checked increment—not merely completed tasks or ceremony.",
         GOLD, PALE_GOLD, 18, 14)

    stages = [
        ("Product\nBacklog", BLUE), ("Sprint\nPlanning", TEAL),
        ("Daily\nScrum", CORAL), ("Sprint\nReview", GOLD),
        ("Sprint\nRetrospective", BLUE), ("Increment", TEAL),
    ]
    for i, (label, color) in enumerate(stages):
        x = Inches(0.72 + i * 2.02)
        rect(slide, x, Inches(4.45), Inches(1.58), Inches(1.1), WHITE, True, LINE)
        rect(slide, x, Inches(4.45), Inches(1.58), Inches(0.12), color, True)
        textbox(slide, x + Inches(0.08), Inches(4.72), Inches(1.42), Inches(0.55),
                label, 13, NAVY, True, align=PP_ALIGN.CENTER)
        if i < len(stages) - 1:
            textbox(slide, x + Inches(1.62), Inches(4.76), Inches(0.35),
                    Inches(0.3), "→", 20, MUTED, True, align=PP_ALIGN.CENTER)
    textbox(slide, Inches(0.8), Inches(6.05), Inches(11.7), Inches(0.4),
            "Scrum is lightweight to define—but the accountability, transparency, and engineering discipline are demanding.",
            14, MUTED, True, align=PP_ALIGN.CENTER)
    return slide


def add_scrum_accountabilities(prs):
    slide = base_slide(prs, "Scrum", "Three accountabilities, one Scrum Team", 6)
    roles = [
        ("Product Owner", "Maximizes product value",
         ["Owns Product Goal and ordering", "Clarifies value and acceptance", "Can delegate—not abdicate"], BLUE),
        ("Scrum Master", "Enables effective Scrum",
         ["Coaches team and organization", "Removes systemic impediments", "Protects empiricism and events"], TEAL),
        ("Developers", "Create a usable increment",
         ["Plan and deliver a Sprint Backlog", "Hold each other professionally accountable", "Meet the Definition of Done"], CORAL),
    ]
    for i, (title, lead, items, color) in enumerate(roles):
        x = Inches(0.72 + i * 4.08)
        rect(slide, x, Inches(2.0), Inches(3.65), Inches(4.35), WHITE, True, LINE)
        rect(slide, x, Inches(2.0), Inches(3.65), Inches(0.75), color, True)
        textbox(slide, x + Inches(0.25), Inches(2.2), Inches(3.15), Inches(0.3),
                title, 18, WHITE, True)
        textbox(slide, x + Inches(0.25), Inches(2.98), Inches(3.12), Inches(0.55),
                lead, 17, NAVY, True)
        frame = slide.shapes.add_textbox(
            x + Inches(0.25), Inches(3.72), Inches(3.05), Inches(1.9)
        ).text_frame
        frame.clear()
        frame.margin_left = frame.margin_right = 0
        frame.paragraphs[0].text = ""
        for item in items:
            add_paragraph(frame, item, 14, INK, space_after=9)
        frame._element.remove(frame.paragraphs[0]._element)
        textbox(slide, x + Inches(0.25), Inches(5.87), Inches(3.05), Inches(0.32),
                "Shared ownership of delivery", 10, color, True,
                align=PP_ALIGN.CENTER)
    return slide


def add_scrum_events(prs):
    slide = base_slide(prs, "Scrum", "The Sprint rhythm turns meetings into decisions", 7)
    events = [
        ("Sprint Planning", "Why is this Sprint valuable?\nWhat can be Done?\nHow will the work get done?", BLUE),
        ("Daily Scrum", "15 minutes for Developers\nInspect progress toward Sprint Goal\nAdapt the plan", TEAL),
        ("Sprint Review", "Inspect outcome with stakeholders\nDiscuss product direction\nAdapt the Product Backlog", GOLD),
        ("Retrospective", "Inspect quality and effectiveness\nIdentify improvements\nCommit to the most helpful one", CORAL),
    ]
    for i, (title, body, color) in enumerate(events):
        x = Inches(0.72 + i * 3.05)
        card(slide, x, Inches(1.95), Inches(2.7), Inches(3.45), title, body,
             color, WHITE, 17, 13)
        textbox(slide, x + Inches(0.25), Inches(5.63), Inches(2.2), Inches(0.35),
                ["TIME-BOX: choose", "TIME-BOX: 15 min", "TIME-BOX: 4 h max", "TIME-BOX: 3 h max"][i],
                10, color, True, align=PP_ALIGN.CENTER)
    rect(slide, Inches(1.1), Inches(6.12), Inches(11.1), Inches(0.48), NAVY, True)
    textbox(slide, Inches(1.3), Inches(6.23), Inches(10.7), Inches(0.25),
            "Good events end in an updated plan, not a status report.",
            14, WHITE, True, align=PP_ALIGN.CENTER)
    return slide


def add_artifacts(prs):
    slide = base_slide(prs, "Scrum", "Artifacts expose work; commitments create focus", 8)
    rows = [
        ("Artifact", "Purpose", "Commitment", "Question it answers"),
        ("Product Backlog", "Known product work", "Product Goal", "Where are we going?"),
        ("Sprint Backlog", "Plan for the Sprint", "Sprint Goal", "Why and what next?"),
        ("Increment", "Integrated, usable value", "Definition of Done", "Is it genuinely usable?"),
    ]
    y, row_h = Inches(1.95), Inches(1.0)
    widths = [2.1, 3.0, 2.55, 3.7]
    x_positions = [0.72]
    for width in widths[:-1]:
        x_positions.append(x_positions[-1] + width + 0.08)
    for r, row in enumerate(rows):
        for c, text in enumerate(row):
            fill = NAVY if r == 0 else (WHITE if r % 2 else PALE_BLUE)
            box = rect(slide, Inches(x_positions[c]), y + Inches(r * 1.08),
                       Inches(widths[c]), row_h, fill, True, fill if r == 0 else LINE)
            textbox(slide, Inches(x_positions[c] + 0.16),
                    y + Inches(r * 1.08 + 0.2), Inches(widths[c] - 0.32),
                    Inches(0.62), text, 13 if r else 12,
                    WHITE if r == 0 else (NAVY if c == 0 else INK),
                    r == 0 or c == 0, valign=MSO_ANCHOR.MIDDLE)
    textbox(slide, Inches(0.8), Inches(6.35), Inches(11.7), Inches(0.32),
            "Tip: “Done” should be testable. Avoid separate quality gates after the Sprint.",
            13, CORAL, True, align=PP_ALIGN.CENTER)
    return slide


def add_xp_overview(prs):
    slide = base_slide(prs, "Extreme Programming", "XP: engineer for continuous change", 9,
                       "XP complements Scrum by prescribing strong technical practices")
    center_x, center_y = 6.65, 4.05
    rect(slide, Inches(center_x - 1.05), Inches(center_y - 0.75),
         Inches(2.1), Inches(1.5), NAVY, True)
    textbox(slide, Inches(center_x - 0.9), Inches(center_y - 0.47),
            Inches(1.8), Inches(0.95), "Simple design\nthat works now", 17, WHITE,
            True, TITLE_FONT, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    practices = [
        ("Communication", "On-site customer\nPair programming\nCollective code ownership", TEAL, 1.0, 2.05),
        ("Feedback", "Small releases\nContinuous integration\nTest-driven development", BLUE, 8.55, 2.05),
        ("Simplicity", "The simplest thing\nSmall design steps\nRefactor relentlessly", GOLD, 1.0, 4.65),
        ("Courage", "Change poor code\nTell the truth early\nAddress technical debt", CORAL, 8.55, 4.65),
    ]
    for title, body, color, x, y in practices:
        card(slide, Inches(x), Inches(y), Inches(3.75), Inches(1.72),
             title, body, color, WHITE, 17, 12)
    return slide


def add_xp_practices(prs):
    slide = base_slide(prs, "Extreme Programming", "XP practices reinforce one another", 10)
    practices = [
        ("TDD", "Test → code → refactor", "Design becomes executable; regressions are fast to detect.", TEAL),
        ("Pair programming", "Two minds, one keyboard", "Knowledge spreads; design is reviewed while it is created.", BLUE),
        ("Continuous integration", "Integrate many times daily", "Small merges reveal conflicts and broken assumptions early.", GOLD),
        ("Refactoring", "Improve structure without changing behaviour", "Keeps change affordable under a reliable test suite.", CORAL),
    ]
    for i, (title, lead, detail, color) in enumerate(practices):
        y = Inches(1.85 + i * 1.2)
        rect(slide, Inches(0.75), y, Inches(11.85), Inches(0.98), WHITE, True, LINE)
        rect(slide, Inches(0.75), y, Inches(2.25), Inches(0.98), color, True)
        textbox(slide, Inches(0.95), y + Inches(0.28), Inches(1.85), Inches(0.3),
                title, 15, WHITE, True)
        textbox(slide, Inches(3.25), y + Inches(0.2), Inches(3.15), Inches(0.42),
                lead, 15, NAVY, True)
        textbox(slide, Inches(6.55), y + Inches(0.2), Inches(5.55), Inches(0.52),
                detail, 13, INK)
    textbox(slide, Inches(0.8), Inches(6.77), Inches(11.7), Inches(0.25),
            "XP principle: maintain a pace that can continue indefinitely—sustainable quality beats heroic overtime.",
            12, MUTED, True, align=PP_ALIGN.CENTER)
    return slide


def add_tdd_cycle(prs):
    slide = base_slide(prs, "Extreme Programming", "TDD: use a failing test as a design prompt", 11)
    steps = [
        ("RED", "Write a small test\nfor desired behaviour", CORAL),
        ("GREEN", "Write only enough\ncode to pass", TEAL),
        ("REFACTOR", "Improve structure\nwhile tests stay green", BLUE),
    ]
    for i, (name, body, color) in enumerate(steps):
        x = Inches(1.1 + i * 4.0)
        rect(slide, x, Inches(2.2), Inches(2.8), Inches(2.55), WHITE, True, LINE)
        rect(slide, x, Inches(2.2), Inches(2.8), Inches(0.55), color, True)
        textbox(slide, x, Inches(2.34), Inches(2.8), Inches(0.27), name,
                14, WHITE, True, align=PP_ALIGN.CENTER)
        textbox(slide, x + Inches(0.35), Inches(3.2), Inches(2.1), Inches(0.85),
                body, 16, NAVY, True, align=PP_ALIGN.CENTER)
        textbox(slide, x + Inches(0.35), Inches(4.22), Inches(2.1), Inches(0.28),
                ["Observable contract", "Small implementation", "Sustainable design"][i],
                10, MUTED, align=PP_ALIGN.CENTER)
        if i < 2:
            textbox(slide, x + Inches(3.05), Inches(3.08), Inches(0.7),
                    Inches(0.5), "→", 28, MUTED, True, align=PP_ALIGN.CENTER)
    card(slide, Inches(3.25), Inches(5.3), Inches(6.85), Inches(0.95),
         "Important distinction", "TDD is not “test everything first.” It is a fast design–feedback loop.",
         GOLD, PALE_GOLD, 15, 12)
    return slide


def add_comparison(prs):
    slide = base_slide(prs, "Application", "Scrum and XP solve different parts of delivery", 12)
    headers = ["Dimension", "Scrum", "Extreme Programming", "Together"]
    rows = [
        ("Primary focus", "Flow, priorities, feedback", "Code quality and technical change", "Product + engineering discipline"),
        ("Cadence", "Sprint and four events", "Continuous, very small steps", "Plan in Sprints; integrate continuously"),
        ("Roles", "Explicit accountabilities", "Whole-team practices", "Clear ownership; shared engineering"),
        ("Backlog", "Ordered Product Backlog", "User stories and fine-grained tasks", "Value-ordered, testable stories"),
        ("Quality", "Definition of Done", "TDD, CI, pair/refactor", "Done means technically and functionally complete"),
    ]
    table = slide.shapes.add_table(
        len(rows) + 1, 4, Inches(0.7), Inches(1.86), Inches(11.95), Inches(4.68)
    ).table
    col_widths = [1.7, 2.65, 3.5, 4.1]
    for i, width in enumerate(col_widths):
        table.columns[i].width = Inches(width)
    for r, values in enumerate([headers] + rows):
        table.rows[r].height = Inches(0.75 if r == 0 else 0.79)
        for c, value in enumerate(values):
            cell = table.cell(r, c)
            cell.text = value
            cell.margin_left = cell.margin_right = Inches(0.12)
            cell.margin_top = cell.margin_bottom = Inches(0.07)
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY if r == 0 else (
                WHITE if r % 2 else PALE_BLUE
            )
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.font.name = FONT
            p.font.size = Pt(12 if r == 0 else 11.5)
            p.font.bold = r == 0 or c == 0
            p.font.color.rgb = WHITE if r == 0 else (NAVY if c == 0 else INK)
            p.alignment = PP_ALIGN.CENTER if r == 0 else PP_ALIGN.LEFT
    return slide


def add_case_study(prs):
    slide = base_slide(prs, "Application", "Mini-case: build a student portal", 13)
    textbox(slide, Inches(0.75), Inches(1.82), Inches(4.2), Inches(0.42),
            "Scenario", 16, TEAL, True)
    textbox(slide, Inches(0.75), Inches(2.2), Inches(3.8), Inches(1.35),
            "A university needs admissions status, fee payments, and document upload. Requirements will change after the pilot.",
            20, NAVY, True, TITLE_FONT)
    textbox(slide, Inches(0.75), Inches(4.1), Inches(3.85), Inches(1.4),
            "Team: 5 developers, 1 Product Owner, 1 Scrum Master\nSprint: 2 weeks\nFirst outcome: students can submit documents and see status",
            14, INK)
    blocks = [
        ("Slice 1 · Thin vertical increment", "Login → upload one PDF → store → display status", BLUE),
        ("Scrum mechanics", "Sprint Goal: complete document submission journey\nReview with students each Sprint", TEAL),
        ("XP engineering", "TDD the upload rules\nPair on payment risk\nCI after every merge", CORAL),
        ("Adaptation signal", "If only 12% use mobile upload, redesign before expanding features", GOLD),
    ]
    for i, (title, body, color) in enumerate(blocks):
        card(slide, Inches(5.15 if i % 2 == 0 else 8.92),
             Inches(1.85 if i < 2 else 4.25), Inches(3.4), Inches(1.9),
             title, body, color, WHITE, 14, 12)
    return slide


def add_pitfalls(prs):
    slide = base_slide(prs, "Application", "Avoid Agile theatre", 14,
                       "The ceremonies exist to improve learning and delivery—not to signal compliance")
    pairs = [
        ("Theatre", "A busy board and many meetings", "Reality", "Small increments with demonstrable value", CORAL, TEAL),
        ("Theatre", "Velocity used as a productivity target", "Reality", "Forecasting aid plus outcome measures", CORAL, TEAL),
        ("Theatre", "Definition of Done postponed to release", "Reality", "Done means integrated, tested, and usable now", CORAL, TEAL),
        ("Theatre", "Retrospective actions never revisited", "Reality", "One improvement owned and checked next Sprint", CORAL, TEAL),
    ]
    for i, (left_tag, left, right_tag, right, lc, rc) in enumerate(pairs):
        y = Inches(1.85 + i * 1.2)
        rect(slide, Inches(0.75), y, Inches(5.45), Inches(0.92), PALE_CORAL, True, LINE)
        rect(slide, Inches(6.42), y, Inches(5.85), Inches(0.92), PALE_TEAL, True, LINE)
        section_label(slide, Inches(0.98), y + Inches(0.27), left_tag, lc)
        textbox(slide, Inches(2.55), y + Inches(0.22), Inches(3.3), Inches(0.42),
                left, 13, INK, True)
        textbox(slide, Inches(6.18), y + Inches(0.28), Inches(0.38), Inches(0.28),
                "→", 19, MUTED, True)
        section_label(slide, Inches(6.65), y + Inches(0.27), right_tag, rc)
        textbox(slide, Inches(8.2), y + Inches(0.2), Inches(3.75), Inches(0.45),
                right, 13, INK, True)
    return slide


def add_discussion(prs):
    slide = base_slide(prs, "Review", "Discussion: diagnose and improve", 15)
    prompts = [
        ("1", "A team completes every Sprint item, but users cannot use the feature. What is broken?", BLUE),
        ("2", "Stakeholders frequently change priorities. What belongs in Scrum—and what belongs in engineering practice?", TEAL),
        ("3", "Pair programming feels expensive. What evidence would justify keeping or changing it?", GOLD),
        ("4", "Which one improvement would you make if the team’s CI build is consistently red?", CORAL),
    ]
    for i, (num, question, color) in enumerate(prompts):
        x = Inches(0.75 + (i % 2) * 6.05)
        y = Inches(1.85 + (i // 2) * 2.25)
        rect(slide, x, y, Inches(5.65), Inches(1.85), WHITE, True, LINE)
        rect(slide, x, y, Inches(0.75), Inches(1.85), color, True)
        textbox(slide, x, y + Inches(0.65), Inches(0.75), Inches(0.5),
                num, 22, WHITE, True, align=PP_ALIGN.CENTER)
        textbox(slide, x + Inches(1.05), y + Inches(0.42), Inches(4.25), Inches(1.0),
                question, 16, NAVY, True, valign=MSO_ANCHOR.MIDDLE)
    textbox(slide, Inches(0.8), Inches(6.45), Inches(11.65), Inches(0.32),
            "Discuss in pairs for 4 minutes · then nominate one practical change",
            13, MUTED, True, align=PP_ALIGN.CENTER)
    return slide


def add_takeaways(prs):
    slide = base_slide(prs, "Close", "Three ideas to take into the next project", 16, dark=True)
    lessons = [
        ("01", "Agile optimizes learning", "Short increments and direct feedback reduce risk earlier."),
        ("02", "Scrum creates focus", "Accountabilities, events, and artifacts support inspection and adaptation."),
        ("03", "XP keeps change affordable", "TDD, CI, pairing, and refactoring make the system responsive."),
    ]
    for i, (num, title, body) in enumerate(lessons):
        x = Inches(0.8 + i * 4.1)
        rect(slide, x, Inches(2.05), Inches(3.65), Inches(3.25), WHITE, True)
        textbox(slide, x + Inches(0.28), Inches(2.35), Inches(0.8), Inches(0.5),
                num, 25, [GOLD, TEAL, CORAL][i], True)
        textbox(slide, x + Inches(0.28), Inches(3.05), Inches(3.0), Inches(0.55),
                title, 18, NAVY, True)
        textbox(slide, x + Inches(0.28), Inches(3.9), Inches(2.95), Inches(0.85),
                body, 14, INK)
    textbox(slide, Inches(0.8), Inches(0.75), Inches(11.5), Inches(0.85),
            "Three ideas to take\ninto the next project", 31, WHITE, True, TITLE_FONT)
    rect(slide, Inches(0.8), Inches(6.05), Inches(11.5), Inches(0.05), GOLD)
    textbox(slide, Inches(0.8), Inches(6.3), Inches(11.5), Inches(0.55),
            "References: Agile Manifesto (2001) · The Scrum Guide (2020) · Extreme Programming Explained (Beck)",
            11, RGBColor(0xCF, 0xE4, 0xEB), align=PP_ALIGN.CENTER)
    return slide


def build():
    prs = Presentation()
    prs.slide_width = W
    prs.slide_height = H
    add_title_slide(prs)
    add_objectives(prs)
    add_why_agile(prs)
    add_loop(prs)
    add_scrum_overview(prs)
    add_scrum_accountabilities(prs)
    add_scrum_events(prs)
    add_artifacts(prs)
    add_xp_overview(prs)
    add_xp_practices(prs)
    add_tdd_cycle(prs)
    add_comparison(prs)
    add_case_study(prs)
    add_pitfalls(prs)
    add_discussion(prs)
    add_takeaways(prs)
    prs.save(OUT)
    print(f"Created {OUT} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    build()
