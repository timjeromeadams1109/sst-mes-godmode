#!/usr/bin/env python3
"""
SST Manufacturing Execution System - Creative Team Leader Academy PPTX
People • Customers • Growth framework with Simpson Strong-Tie quotes
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

# Colors
SST_ORANGE = RGBColor(0xFF, 0x66, 0x00)
SST_DARK_ORANGE = RGBColor(0xE5, 0x5A, 0x00)
SST_BLACK = RGBColor(0x1A, 0x1A, 0x1A)
SST_GRAY = RGBColor(0x4D, 0x4D, 0x4D)
SST_LIGHT_GRAY = RGBColor(0xF5, 0xF5, 0xF5)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
PEOPLE_COLOR = RGBColor(0x1E, 0x88, 0xE5)
CUSTOMERS_COLOR = RGBColor(0xFF, 0x66, 0x00)
GROWTH_COLOR = RGBColor(0x43, 0xA0, 0x47)

def add_gradient_slide(prs, title, subtitle="", dark=False):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SST_BLACK if dark else SST_ORANGE
    bg.line.fill.background()
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(3.2), Inches(10), Inches(0.1))
    accent.fill.solid()
    accent.fill.fore_color.rgb = WHITE if dark else SST_DARK_ORANGE
    accent.line.fill.background()
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER
    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.5), Inches(4), Inches(9), Inches(1))
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(24)
        p.font.color.rgb = WHITE if dark else SST_LIGHT_GRAY
        p.alignment = PP_ALIGN.CENTER
    return slide

def add_quote_slide(prs, quote, attribution, accent_color=SST_ORANGE):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SST_LIGHT_GRAY
    bg.line.fill.background()
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(2), Inches(0.15), Inches(3.5))
    accent.fill.solid()
    accent.fill.fore_color.rgb = accent_color
    accent.line.fill.background()
    quote_mark = slide.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(1), Inches(1))
    tf = quote_mark.text_frame
    p = tf.paragraphs[0]
    p.text = '"'
    p.font.size = Pt(72)
    p.font.color.rgb = accent_color
    quote_box = slide.shapes.add_textbox(Inches(1), Inches(2.3), Inches(8), Inches(3.2))
    tf = quote_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = quote
    p.font.size = Pt(28)
    p.font.italic = True
    p.font.color.rgb = SST_BLACK
    attr_box = slide.shapes.add_textbox(Inches(1), Inches(5.8), Inches(8), Inches(0.5))
    tf = attr_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"— {attribution}"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = SST_GRAY
    return slide

def add_section_divider(prs, section_num, section_title, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SST_BLACK
    bg.line.fill.background()
    num_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.8), Inches(9), Inches(2))
    tf = num_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"0{section_num}" if section_num < 10 else str(section_num)
    p.font.size = Pt(120)
    p.font.bold = True
    p.font.color.rgb = SST_ORANGE
    p.alignment = PP_ALIGN.CENTER
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(4), Inches(9), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = section_title.upper()
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER
    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.5), Inches(5), Inches(9), Inches(0.8))
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(20)
        p.font.color.rgb = SST_GRAY
        p.alignment = PP_ALIGN.CENTER
    return slide

def add_content_slide(prs, title, bullets, accent_color=SST_ORANGE, notes=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1.2))
    header.fill.solid()
    header.fill.fore_color.rgb = accent_color
    header.line.fill.background()
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE
    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(9), Inches(5.5))
    tf = content_box.text_frame
    tf.word_wrap = True
    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if bullet.startswith("##"):
            p.text = bullet[2:].strip()
            p.font.size = Pt(22)
            p.font.bold = True
            p.font.color.rgb = accent_color
            p.space_before = Pt(16)
        elif bullet.startswith("  "):
            p.text = f"    • {bullet.strip()}"
            p.font.size = Pt(16)
            p.font.color.rgb = SST_GRAY
        elif bullet == "":
            p.text = ""
        else:
            p.text = f"• {bullet}"
            p.font.size = Pt(18)
            p.font.color.rgb = SST_BLACK
        p.space_after = Pt(6)
    if notes:
        notes_slide = slide.notes_slide
        notes_slide.notes_text_frame.text = f"SPEAKER NOTES:\n\n{notes}"
    return slide

def add_three_pillar_slide(prs, title, pillar1, pillar2, pillar3):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1.2))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_BLACK
    header.line.fill.background()
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE
    pillars = [(pillar1, "PEOPLE", PEOPLE_COLOR), (pillar2, "CUSTOMERS", CUSTOMERS_COLOR), (pillar3, "GROWTH", GROWTH_COLOR)]
    x_positions = [0.3, 3.5, 6.7]
    for i, (content, label, color) in enumerate(pillars):
        x = x_positions[i]
        header_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.5), Inches(3), Inches(0.8))
        header_shape.fill.solid()
        header_shape.fill.fore_color.rgb = color
        header_shape.line.fill.background()
        label_box = slide.shapes.add_textbox(Inches(x), Inches(1.65), Inches(3), Inches(0.6))
        tf = label_box.text_frame
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        p = tf.paragraphs[0]
        p.text = label
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER
        content_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.4), Inches(3), Inches(4.5))
        content_shape.fill.solid()
        content_shape.fill.fore_color.rgb = WHITE
        content_shape.line.color.rgb = color
        content_shape.line.width = Pt(2)
        content_box = slide.shapes.add_textbox(Inches(x + 0.15), Inches(2.6), Inches(2.7), Inches(4.2))
        tf = content_box.text_frame
        tf.word_wrap = True
        for j, item in enumerate(content):
            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
            p.text = f"• {item}"
            p.font.size = Pt(14)
            p.font.color.rgb = SST_BLACK
            p.space_after = Pt(8)
    return slide

def add_two_column_slide(prs, title, left_title, left_items, right_title, right_items, left_color=PEOPLE_COLOR, right_color=GROWTH_COLOR):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1.2))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_BLACK
    header.line.fill.background()
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE
    left_header = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.3), Inches(1.5), Inches(4.5), Inches(0.7))
    left_header.fill.solid()
    left_header.fill.fore_color.rgb = left_color
    left_header.line.fill.background()
    lh_box = slide.shapes.add_textbox(Inches(0.3), Inches(1.6), Inches(4.5), Inches(0.6))
    tf = lh_box.text_frame
    p = tf.paragraphs[0]
    p.text = left_title
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER
    left_box = slide.shapes.add_textbox(Inches(0.4), Inches(2.4), Inches(4.3), Inches(4.5))
    tf = left_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(left_items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(16)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(8)
    right_header = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5.2), Inches(1.5), Inches(4.5), Inches(0.7))
    right_header.fill.solid()
    right_header.fill.fore_color.rgb = right_color
    right_header.line.fill.background()
    rh_box = slide.shapes.add_textbox(Inches(5.2), Inches(1.6), Inches(4.5), Inches(0.6))
    tf = rh_box.text_frame
    p = tf.paragraphs[0]
    p.text = right_title
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER
    right_box = slide.shapes.add_textbox(Inches(5.3), Inches(2.4), Inches(4.3), Inches(4.5))
    tf = right_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(right_items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(16)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(8)
    return slide

def add_assessment_slide(prs, q_num, question, options, correct, explanation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_GRAY
    header.line.fill.background()
    q_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(9), Inches(0.5))
    tf = q_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"Question {q_num}"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = WHITE
    question_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(9), Inches(1.5))
    tf = question_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = question
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = SST_BLACK
    options_box = slide.shapes.add_textbox(Inches(0.7), Inches(2.9), Inches(8.5), Inches(4.2))
    tf = options_box.text_frame
    tf.word_wrap = True
    for i, option in enumerate(options):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = option
        p.font.size = Pt(18)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(14)
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = f"CORRECT ANSWER: {correct}\n\nEXPLANATION: {explanation}"
    return slide

def build_presentation():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # ================================================================
    # COVER
    # ================================================================
    slide = add_gradient_slide(prs, "Team Leader Academy", "Owners of Daily Execution")
    info_box = slide.shapes.add_textbox(Inches(0.5), Inches(5.5), Inches(9), Inches(1.5))
    tf = info_box.text_frame
    p = tf.paragraphs[0]
    p.text = "Simpson Strong-Tie | Riverside, CA"
    p.font.size = Pt(18)
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER
    p = tf.add_paragraph()
    p.text = "People • Customers • Growth"
    p.font.size = Pt(14)
    p.font.color.rgb = SST_LIGHT_GRAY
    p.alignment = PP_ALIGN.CENTER

    # ================================================================
    # FOUNDER QUOTE
    # ================================================================
    add_quote_slide(prs,
        "Everybody matters. Everyone contributes value. Use first names, recognize all contributions equally, and work collaboratively toward shared goals.",
        "Simpson Strong-Tie Principle #5")

    # ================================================================
    # AGENDA
    # ================================================================
    add_content_slide(prs, "Academy Agenda", [
        "Pre-Assessment (8 questions)",
        "##Module 1-2: Role & Standard Work",
        "  Team Leader role clarity, Leader Standard Work",
        "##Module 3-4: Tier 1 & Escalation",
        "  Meeting standard, escalation rules",
        "##Module 5-6: Safety & Quality",
        "  JBOs, Good Catches, First Piece, NCRs",
        "##Module 7-8: Flow & Jidoka",
        "  Batch vs. flow, Andon response",
        "##Module 9-11: Problem Solving & Improvement",
        "  A3, 5-Why, SMED, TPM",
        "Post-Assessment (8 questions)"
    ], SST_ORANGE)

    # ================================================================
    # PRE-ASSESSMENT
    # ================================================================
    add_section_divider(prs, 0, "Pre-Assessment", "8 questions")

    assessment_questions = [
        ("What is the PRIMARY role of a Team Leader in SST-MES?",
         ["A) To supervise operators and assign tasks",
          "B) To own daily execution and facilitate Tier 1 meetings",
          "C) To handle HR issues and discipline",
          "D) To make production scheduling decisions"],
         "B", "Team Leaders own execution and facilitate, but don't supervise or discipline."),
        ("How long should a Tier 1 meeting last?",
         ["A) 30-45 minutes", "B) 20-25 minutes", "C) 10-15 minutes", "D) 5 minutes"],
         "C", "10-15 minutes is the standard. Longer = poor preparation."),
        ("When should you escalate an issue to Tier 2?",
         ["A) Immediately for all problems",
          "B) When you cannot resolve it at Tier 1",
          "C) Only at the end of the shift",
          "D) Never — Team Leaders handle everything"],
         "B", "Escalate when you lack authority, resources, or time to resolve."),
        ("What is the purpose of First Piece Inspection?",
         ["A) To check quality at the end of a run",
          "B) To verify setup before full production",
          "C) To satisfy customer requirements",
          "D) To document production for Quality"],
         "B", "FPI prevents defects by verifying setup before running."),
        ("What does 'Andon' mean in SST-MES?",
         ["A) A type of equipment",
          "B) A signal to stop and get help",
          "C) A quality inspection method",
          "D) A scheduling system"],
         "B", "Andon signals problems and gets immediate support."),
        ("In 5-Why analysis, when do you stop asking 'Why'?",
         ["A) After exactly 5 questions",
          "B) When you reach a cause you can control",
          "C) When the supervisor tells you",
          "D) After 2-3 questions"],
         "B", "Stop when you reach a root cause you can act on."),
        ("What is Internal vs. External setup time?",
         ["A) Inside vs. outside the plant",
          "B) Machine stopped vs. machine running",
          "C) Documented vs. informal",
          "D) No difference"],
         "B", "Key SMED concept: convert Internal to External."),
        ("What is Autonomous Maintenance?",
         ["A) Maintenance by robots",
          "B) Operator cleaning, inspection, and basic maintenance",
          "C) Maintenance without supervision",
          "D) Self-healing equipment"],
         "B", "AM is operator-driven equipment care."),
    ]

    for i, (q, opts, correct, expl) in enumerate(assessment_questions, 1):
        add_assessment_slide(prs, i, q, opts, correct, expl)

    # ================================================================
    # MODULE 1: ROLE CLARITY
    # ================================================================
    add_section_divider(prs, 1, "Team Leader Role", "What you own")

    add_three_pillar_slide(prs,
        "The Team Leader's Impact",
        ["Coach your team", "Build capability", "Recognize contributions", "Create safe environment", "Develop people daily"],
        ["First Piece verification", "Quality at the source", "Respond to Andons", "NCR documentation", "Customer focus"],
        ["Continuous improvement", "Problem solving (5-Why)", "Idea generation", "Standard work discipline", "Long-range thinking"]
    )

    add_two_column_slide(prs,
        "Team Leader vs. Supervisor",
        "TEAM LEADER",
        ["Hourly position", "Member of bargaining unit", "Facilitates, doesn't direct", "First responder to problems", "Runs Tier 1 meetings", "Coaches standard work", "No disciplinary authority"],
        "SUPERVISOR",
        ["Salaried position", "Management representative", "Directs and assigns", "Escalation point from Tier 1", "Runs Tier 2 meetings", "Handles personnel issues", "Has disciplinary authority"],
        PEOPLE_COLOR, SST_ORANGE
    )

    add_content_slide(prs, "The 5 Team Leader Behaviors", [
        "##1. BE PRESENT",
        "  At the gemba, visible, available",
        "##2. BE PREPARED",
        "  Know the plan, have the information",
        "##3. BE OBSERVANT",
        "  Watch for abnormalities, don't ignore",
        "##4. BE RESPONSIVE",
        "  Act on problems, don't defer",
        "##5. BE CONSISTENT",
        "  Same standard, every shift, every day"
    ], PEOPLE_COLOR)

    # ================================================================
    # MODULE 2: LEADER STANDARD WORK
    # ================================================================
    add_section_divider(prs, 2, "Leader Standard Work", "Your daily rhythm")

    add_quote_slide(prs,
        "A company can only be temporarily successful without a quality product. Build trust with customers by showing genuine interest in their needs.",
        "Simpson Strong-Tie Principle #3",
        CUSTOMERS_COLOR)

    add_two_column_slide(prs,
        "Shift Start & End Standard Work",
        "SHIFT START (30 min)",
        ["Get handoff from previous TL", "Walk area, check abnormalities", "Review production schedule", "Facilitate Tier 1 meeting", "Verify first piece inspection"],
        "SHIFT END (30 min)",
        ["Update Tier 1 board", "Close out open issues", "Prepare handoff notes", "Brief incoming Team Leader", "Complete LSW documentation"],
        PEOPLE_COLOR, GROWTH_COLOR
    )

    add_content_slide(prs, "Hourly Checks", [
        "##EVERY HOUR, VERIFY:",
        "  Production vs. target (on track?)",
        "  Quality status (any defects, NCRs?)",
        "  Equipment health (any alarms, downtime?)",
        "  Material availability (enough for next hour?)",
        "  People (everyone present, engaged?)",
        "",
        "##IF ABNORMALITY DETECTED:",
        "  Investigate immediately",
        "  Take action if within your authority",
        "  Escalate if needed",
        "  Document on the board"
    ], SST_ORANGE)

    # ================================================================
    # MODULE 3: TIER 1 MEETING
    # ================================================================
    add_section_divider(prs, 3, "Tier 1 Meeting", "The 10-15 minute huddle")

    add_content_slide(prs, "Tier 1 Meeting Standard", [
        "##PURPOSE:",
        "  Align team on status, surface problems, assign actions",
        "##FORMAT:",
        "  Stand-up meeting at the visual board",
        "  Same time every shift, same sequence",
        "##SEQUENCE: People → Customers → Growth",
        "  Safety & People first (attendance, training)",
        "  Quality & Delivery (FPI, NCRs, schedule)",
        "  Cost & Improvement (scrap, ideas, actions)"
    ], CUSTOMERS_COLOR)

    add_content_slide(prs, "Tier 1 Meeting Script", [
        "##Min 0-2: OPENING & PEOPLE",
        "  'Good morning. Let's review status. Safety concerns? Attendance?'",
        "##Min 2-5: CUSTOMERS (Quality & Delivery)",
        "  'FPI status? NCRs? How did we do vs. target?'",
        "##Min 5-8: GROWTH (Cost & Improvement)",
        "  'Scrap? Downtime? Ideas? Open actions?'",
        "##Min 8-12: ACTION REVIEW",
        "  'Open items from yesterday? New items today?'",
        "##Min 12-15: ESCALATION & CLOSE",
        "  'What needs Tier 2? Thanks, let's execute.'"
    ], SST_BLACK)

    # ================================================================
    # MODULE 4: ESCALATION
    # ================================================================
    add_section_divider(prs, 4, "Escalation Rules", "What, When, How")

    add_content_slide(prs, "When to Escalate", [
        "##ESCALATE WHEN:",
        "  You can't resolve with your authority",
        "  Issue requires resources you don't control",
        "  Issue affects other areas",
        "  Safety issue requiring investigation",
        "",
        "##ESCALATION FORMAT:",
        "  'I have [issue type] that I need to escalate.'",
        "  'The problem is [specific description]'",
        "  'I've already tried [what you did]'",
        "  'I need [specific help required]'"
    ], SST_ORANGE)

    # ================================================================
    # MODULE 5: SAFETY
    # ================================================================
    add_section_divider(prs, 5, "Safety", "Your #1 Accountability")

    add_quote_slide(prs,
        "Support others within your community through daily acts of generosity.",
        "Simpson Strong-Tie Principle #8: Give Back",
        PEOPLE_COLOR)

    add_content_slide(prs, "Safety Leadership", [
        "##SAFETY IS NOT A PRIORITY. IT'S A VALUE.",
        "  Priorities change. Values don't.",
        "",
        "##YOUR AUTHORITY:",
        "  You CAN stop work for safety",
        "  You MUST report hazards",
        "  You WILL coach safe behaviors",
        "",
        "##GOOD CATCH PROGRAM:",
        "  Near-miss = opportunity to prevent injury",
        "  Target: 3+ Good Catches per week per team",
        "  Recognize and thank reporters"
    ], PEOPLE_COLOR)

    # ================================================================
    # MODULE 6: QUALITY
    # ================================================================
    add_section_divider(prs, 6, "Quality", "Building it in")

    add_content_slide(prs, "Quality at the Source", [
        "##PRINCIPLE:",
        "  Build quality in, don't inspect it in",
        "",
        "##FIRST PIECE INSPECTION:",
        "  Verify setup BEFORE full production",
        "  Catch problems when they're cheap to fix",
        "  Sign off on FPI log",
        "",
        "##NCR PROCESS:",
        "  Segregate non-conforming material",
        "  Mark/tag clearly",
        "  Escalate to Quality for disposition",
        "  NEVER ship suspect material"
    ], CUSTOMERS_COLOR)

    # ================================================================
    # MODULE 7: FLOW
    # ================================================================
    add_section_divider(prs, 7, "Flow Basics", "Batch vs. Flow")

    add_two_column_slide(prs,
        "Batch Thinking vs. Flow Thinking",
        "BATCH THINKING",
        ["'Big batches save time'", "'Run everything at once'", "'Build buffer just in case'", "Hides problems", "Long lead times", "High WIP inventory"],
        "FLOW THINKING",
        ["'Small batches surface problems'", "'Frequent setups = responsive'", "'Buffers hide, not solve'", "Exposes problems", "Short lead times", "Minimum WIP"],
        SST_GRAY, GROWTH_COLOR
    )

    # ================================================================
    # MODULE 8: JIDOKA & ANDON
    # ================================================================
    add_section_divider(prs, 8, "Jidoka & Andon", "Built-in quality")

    add_content_slide(prs, "Andon Response Standard", [
        "##WHEN ANDON IS CALLED:",
        "",
        "1. ACKNOWLEDGE — Go to station immediately (<2 min)",
        "2. ASSESS — What's the problem?",
        "3. ACT — Can you fix it in 2 minutes?",
        "  Yes → Fix it, reset Andon",
        "  No → Escalate, keep working on it",
        "4. DOCUMENT — Log the Andon call",
        "",
        "##NEVER ignore an Andon.",
        "Problems are opportunities."
    ], CUSTOMERS_COLOR)

    # ================================================================
    # MODULE 9: PROBLEM SOLVING
    # ================================================================
    add_section_divider(prs, 9, "Problem Solving", "A3 & 5-Why")

    add_quote_slide(prs,
        "Don't become stagnant in your job, be curious... take risks. Be creative and you'll inspire yourself and others.",
        "Simpson Strong-Tie Principle #7",
        GROWTH_COLOR)

    add_content_slide(prs, "5-Why Analysis", [
        "##EXAMPLE:",
        "  Problem: Machine stopped",
        "  Why? → Fuse blew",
        "  Why? → Circuit overloaded",
        "  Why? → Bearings seized",
        "  Why? → Insufficient lubrication",
        "  Why? → No PM schedule",
        "",
        "##ROOT CAUSE: No preventive maintenance schedule",
        "##COUNTERMEASURE: Create and follow PM schedule",
        "",
        "Keep asking 'Why?' until you reach a cause you can act on."
    ], GROWTH_COLOR)

    # ================================================================
    # MODULE 10: SMED
    # ================================================================
    add_section_divider(prs, 10, "SMED Basics", "Quick changeover")

    add_content_slide(prs, "Internal vs. External Setup", [
        "##INTERNAL: Machine STOPPED",
        "  Work that requires machine to be stopped",
        "  Example: Installing die, adjusting settings",
        "",
        "##EXTERNAL: Machine RUNNING",
        "  Work done while machine is still running",
        "  Example: Getting tools, preparing paperwork",
        "",
        "##THE SMED INSIGHT:",
        "  Much 'internal' work can be converted to 'external'",
        "  Convert → Reduce → Simplify"
    ], SST_ORANGE)

    # ================================================================
    # MODULE 11: TPM
    # ================================================================
    add_section_divider(prs, 11, "TPM & AM", "Autonomous Maintenance")

    add_content_slide(prs, "Clean, Inspect, Lubricate", [
        "##CLEAN:",
        "  Remove dirt, chips, debris daily",
        "  Clean = Inspect (you see problems when you clean)",
        "",
        "##INSPECT:",
        "  Look for abnormalities",
        "  Use your senses: look, listen, feel, smell",
        "",
        "##LUBRICATE:",
        "  Right lubricant, right amount, right place",
        "",
        "##C-I-L IS DAILY. It takes 5-10 minutes."
    ], GROWTH_COLOR)

    # ================================================================
    # POST-ASSESSMENT
    # ================================================================
    add_section_divider(prs, 12, "Post-Assessment", "Same 8 questions")

    for i, (q, opts, correct, expl) in enumerate(assessment_questions, 1):
        add_assessment_slide(prs, i, q, opts, correct, expl)

    # ================================================================
    # CLOSING
    # ================================================================
    add_content_slide(prs, "What Good Looks Like", [
        "##EXEMPLAR TEAM LEADERS:",
        "",
        "Present at the gemba, not hiding",
        "Prepared for every shift — knows the plan",
        "Runs Tier 1 on time, every time",
        "Escalates appropriately",
        "Responds to safety and quality immediately",
        "Coaches standard work, doesn't just enforce",
        "Documents everything",
        "Communicates clearly across shifts",
        "",
        "You are the backbone of SST-MES."
    ], PEOPLE_COLOR)

    add_gradient_slide(prs, "Building Stronger", "People • Customers • Growth", dark=True)

    # Save
    output_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'SST_MES_Team_Leader_Academy_Creative.pptx')
    prs.save(output_path)
    print(f"  Saved: {output_path}")
    return output_path

if __name__ == '__main__':
    print("Building SST_MES_Team_Leader_Academy_Creative.pptx...")
    build_presentation()
