#!/usr/bin/env python3
"""
SST Manufacturing Execution System - Creative Playbook PPTX Generator
Incorporates Simpson Strong-Tie values and People, Customers, Growth framework
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# SST Brand Colors
SST_ORANGE = RGBColor(0xFF, 0x66, 0x00)
SST_DARK_ORANGE = RGBColor(0xE5, 0x5A, 0x00)
SST_BLACK = RGBColor(0x1A, 0x1A, 0x1A)
SST_GRAY = RGBColor(0x4D, 0x4D, 0x4D)
SST_LIGHT_GRAY = RGBColor(0xF5, 0xF5, 0xF5)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SST_BLUE = RGBColor(0x00, 0x5A, 0x9C)
SST_GREEN = RGBColor(0x2E, 0x7D, 0x32)
SST_TEAL = RGBColor(0x00, 0x7A, 0x7A)

# People, Customers, Growth Colors
PEOPLE_COLOR = RGBColor(0x1E, 0x88, 0xE5)  # Blue
CUSTOMERS_COLOR = RGBColor(0xFF, 0x66, 0x00)  # Orange
GROWTH_COLOR = RGBColor(0x43, 0xA0, 0x47)  # Green

def add_gradient_slide(prs, title, subtitle="", dark=False):
    """Add a visually striking title slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Background shape
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(7.5))
    if dark:
        bg.fill.solid()
        bg.fill.fore_color.rgb = SST_BLACK
    else:
        bg.fill.solid()
        bg.fill.fore_color.rgb = SST_ORANGE
    bg.line.fill.background()

    # Accent bar
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(3.2), Inches(10), Inches(0.1))
    accent.fill.solid()
    accent.fill.fore_color.rgb = WHITE if dark else SST_DARK_ORANGE
    accent.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    # Subtitle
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
    """Add an inspiring quote slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Light background
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SST_LIGHT_GRAY
    bg.line.fill.background()

    # Left accent bar
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(2), Inches(0.15), Inches(3.5))
    accent.fill.solid()
    accent.fill.fore_color.rgb = accent_color
    accent.line.fill.background()

    # Quote mark
    quote_mark = slide.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(1), Inches(1))
    tf = quote_mark.text_frame
    p = tf.paragraphs[0]
    p.text = '"'
    p.font.size = Pt(72)
    p.font.color.rgb = accent_color

    # Quote text
    quote_box = slide.shapes.add_textbox(Inches(1), Inches(2.3), Inches(8), Inches(3.2))
    tf = quote_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = quote
    p.font.size = Pt(28)
    p.font.italic = True
    p.font.color.rgb = SST_BLACK

    # Attribution
    attr_box = slide.shapes.add_textbox(Inches(1), Inches(5.8), Inches(8), Inches(0.5))
    tf = attr_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"— {attribution}"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = SST_GRAY

    return slide

def add_three_pillar_slide(prs, title, pillar1, pillar2, pillar3):
    """Add a People/Customers/Growth three-pillar slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Header bar
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1.2))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_BLACK
    header.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE

    # Three pillars
    pillars = [
        (pillar1, "PEOPLE", PEOPLE_COLOR, "👥"),
        (pillar2, "CUSTOMERS", CUSTOMERS_COLOR, "🎯"),
        (pillar3, "GROWTH", GROWTH_COLOR, "📈"),
    ]

    x_positions = [0.3, 3.5, 6.7]

    for i, (content, label, color, icon) in enumerate(pillars):
        x = x_positions[i]

        # Pillar header box
        header_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.5), Inches(3), Inches(0.8))
        header_shape.fill.solid()
        header_shape.fill.fore_color.rgb = color
        header_shape.line.fill.background()

        # Pillar label
        label_box = slide.shapes.add_textbox(Inches(x), Inches(1.65), Inches(3), Inches(0.6))
        tf = label_box.text_frame
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        p = tf.paragraphs[0]
        p.text = label
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

        # Pillar content box
        content_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.4), Inches(3), Inches(4.5))
        content_shape.fill.solid()
        content_shape.fill.fore_color.rgb = WHITE
        content_shape.line.color.rgb = color
        content_shape.line.width = Pt(2)

        # Pillar content text
        content_box = slide.shapes.add_textbox(Inches(x + 0.15), Inches(2.6), Inches(2.7), Inches(4.2))
        tf = content_box.text_frame
        tf.word_wrap = True

        for j, item in enumerate(content):
            if j == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
            p.text = f"• {item}"
            p.font.size = Pt(14)
            p.font.color.rgb = SST_BLACK
            p.space_after = Pt(8)

    return slide

def add_content_slide(prs, title, bullets, accent_color=SST_ORANGE):
    """Add a standard content slide with modern styling"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Header bar
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1.2))
    header.fill.solid()
    header.fill.fore_color.rgb = accent_color
    header.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE

    # Content
    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(9), Inches(5.5))
    tf = content_box.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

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
        else:
            p.text = f"• {bullet}"
            p.font.size = Pt(18)
            p.font.color.rgb = SST_BLACK
        p.space_after = Pt(6)

    return slide

def add_section_divider(prs, section_num, section_title, subtitle=""):
    """Add a section divider slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Dark background
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SST_BLACK
    bg.line.fill.background()

    # Large section number
    num_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.8), Inches(9), Inches(2))
    tf = num_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"0{section_num}" if section_num < 10 else str(section_num)
    p.font.size = Pt(120)
    p.font.bold = True
    p.font.color.rgb = SST_ORANGE
    p.alignment = PP_ALIGN.CENTER

    # Section title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(4), Inches(9), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = section_title.upper()
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    # Subtitle
    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.5), Inches(5), Inches(9), Inches(0.8))
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(20)
        p.font.color.rgb = SST_GRAY
        p.alignment = PP_ALIGN.CENTER

    return slide

def add_two_column_slide(prs, title, left_title, left_items, right_title, right_items):
    """Add a two-column comparison slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Header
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

    # Left column header
    left_header = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.3), Inches(1.5), Inches(4.5), Inches(0.7))
    left_header.fill.solid()
    left_header.fill.fore_color.rgb = PEOPLE_COLOR
    left_header.line.fill.background()

    lh_box = slide.shapes.add_textbox(Inches(0.3), Inches(1.6), Inches(4.5), Inches(0.6))
    tf = lh_box.text_frame
    p = tf.paragraphs[0]
    p.text = left_title
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    # Left content
    left_box = slide.shapes.add_textbox(Inches(0.4), Inches(2.4), Inches(4.3), Inches(4.5))
    tf = left_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(left_items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(16)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(8)

    # Right column header
    right_header = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5.2), Inches(1.5), Inches(4.5), Inches(0.7))
    right_header.fill.solid()
    right_header.fill.fore_color.rgb = GROWTH_COLOR
    right_header.line.fill.background()

    rh_box = slide.shapes.add_textbox(Inches(5.2), Inches(1.6), Inches(4.5), Inches(0.6))
    tf = rh_box.text_frame
    p = tf.paragraphs[0]
    p.text = right_title
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    # Right content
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

def add_tier_visual_slide(prs):
    """Add Tiered Daily Management visual"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Header
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1.2))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_ORANGE
    header.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = "Tiered Daily Management"
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE

    # Tier boxes (pyramid style)
    tiers = [
        ("TIER 4", "Executive", "Monthly Strategy", 1, SST_BLACK),
        ("TIER 3", "Plant Level", "Daily/Weekly Alignment", 2, SST_GRAY),
        ("TIER 2", "Department", "Daily Problem Solving", 3, SST_ORANGE),
        ("TIER 1", "Team Level", "Shift Execution", 4, SST_DARK_ORANGE),
    ]

    for tier_name, level, desc, row, color in tiers:
        width = 2 + (row * 1.3)
        x = (10 - width) / 2
        y = 1.3 + (row * 1.2)

        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(width), Inches(1.05))
        shape.fill.solid()
        shape.fill.fore_color.rgb = color
        shape.line.fill.background()

        # Tier text
        text_box = slide.shapes.add_textbox(Inches(x), Inches(y + 0.1), Inches(width), Inches(0.5))
        tf = text_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{tier_name}: {level}"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

        desc_box = slide.shapes.add_textbox(Inches(x), Inches(y + 0.55), Inches(width), Inches(0.4))
        tf = desc_box.text_frame
        p = tf.paragraphs[0]
        p.text = desc
        p.font.size = Pt(12)
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

    # Arrow annotation
    arrow_box = slide.shapes.add_textbox(Inches(7.8), Inches(3.5), Inches(2), Inches(2))
    tf = arrow_box.text_frame
    p = tf.paragraphs[0]
    p.text = "↑ Escalate"
    p.font.size = Pt(16)
    p.font.color.rgb = SST_GRAY
    p = tf.add_paragraph()
    p.text = "↓ Support"
    p.font.size = Pt(16)
    p.font.color.rgb = SST_GRAY

    return slide

def build_playbook_presentation():
    """Build the creative Playbook presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # ================================================================
    # COVER
    # ================================================================
    add_gradient_slide(prs,
        "SST Manufacturing Execution System",
        "People • Customers • Growth")

    # Add company info to cover
    slide = prs.slides[0]
    info_box = slide.shapes.add_textbox(Inches(0.5), Inches(5.5), Inches(9), Inches(1.5))
    tf = info_box.text_frame
    p = tf.paragraphs[0]
    p.text = "Simpson Strong-Tie | Riverside, CA"
    p.font.size = Pt(18)
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER
    p = tf.add_paragraph()
    p.text = "PLAYBOOK v1.0 | February 2026"
    p.font.size = Pt(14)
    p.font.color.rgb = SST_LIGHT_GRAY
    p.alignment = PP_ALIGN.CENTER

    # ================================================================
    # FOUNDER QUOTE
    # ================================================================
    add_quote_slide(prs,
        "Great companies are built with great people. They make the company the kind of place where they want to stay and help build it.",
        "Barclay Simpson, Founder")

    # ================================================================
    # VISION & MISSION
    # ================================================================
    add_gradient_slide(prs,
        "Our Vision",
        "To provide the most trusted construction solutions on jobs worldwide.",
        dark=True)

    add_gradient_slide(prs,
        "Our Mission",
        "We deliver innovative solutions that help people design and build safer, stronger structures.")

    # ================================================================
    # PEOPLE, CUSTOMERS, GROWTH FRAMEWORK
    # ================================================================
    add_section_divider(prs, 1, "Our Framework", "People • Customers • Growth")

    add_three_pillar_slide(prs,
        "The SST-MES Operating System",
        ["Everybody Matters", "Enable Growth", "Have Fun, Be Humble", "Develop Leaders", "Build Capability"],
        ["Relentless Customer Focus", "High-Quality Products", "Be The Leader", "Deliver Solutions", "Build Trust"],
        ["Long-Range View", "Risk-Taking Innovation", "Continuous Improvement", "Sustainable Results", "Give Back"]
    )

    add_quote_slide(prs,
        "When people join our company, they don't come for a bus stop. This is a career. People are encouraged to grow, to seek out the positive in everyday challenges.",
        "Barclay Simpson, Founder",
        PEOPLE_COLOR)

    # ================================================================
    # WHY SST-MES
    # ================================================================
    add_section_divider(prs, 2, "Why SST-MES", "The problems we're solving")

    add_content_slide(prs, "Challenges We're Addressing", [
        "##PEOPLE",
        "  Teams working in silos by department and shift",
        "  Leaders reacting instead of managing a system",
        "##CUSTOMERS",
        "  Disconnected documentation that doesn't drive action",
        "  Quality issues escaping to customers",
        "##GROWTH",
        "  Metrics reviewed but not owned or acted on",
        "  Lack of consistent communication across functions"
    ], SST_BLACK)

    add_three_pillar_slide(prs,
        "SST-MES Target Outcomes by Week 30",
        ["Team Leaders certified", "Coaching standard work", "Skills coverage visible", "People developed daily"],
        ["Problems surfaced quickly", "Quality at the source", "Visual management active", "Customer focus relentless"],
        ["One connected system", "Tiered Daily Management", "PDCA discipline", "Continuous improvement"]
    )

    # ================================================================
    # TIERED DAILY MANAGEMENT
    # ================================================================
    add_section_divider(prs, 3, "Tiered Daily Management", "Connecting the organization")

    add_tier_visual_slide(prs)

    add_content_slide(prs, "Tier 1: Team Level", [
        "##Purpose",
        "Align the team on daily status, surface problems, assign actions",
        "##Format",
        "10-15 minute stand-up meeting at the visual board",
        "Team Leader facilitates, all team members participate",
        "##Sequence: People → Customers → Growth",
        "  Safety and People first (attendance, training)",
        "  Quality and Delivery focus (FPI, NCRs, schedule)",
        "  Cost and Improvement (scrap, ideas, actions)"
    ], CUSTOMERS_COLOR)

    add_content_slide(prs, "Tier 2: Department Level", [
        "##Purpose",
        "Review escalations, solve cross-functional problems, allocate resources",
        "##Format",
        "15-20 minutes daily, Supervisor/Manager facilitates",
        "##Focus Areas",
        "  Aggregated metrics from Tier 1 teams",
        "  Issues requiring Maintenance, Quality, Engineering",
        "  Resource constraints and staffing",
        "  Escalations to Tier 3"
    ], SST_ORANGE)

    add_content_slide(prs, "Tier 3 & 4: Plant & Executive", [
        "##Tier 3: Plant Level",
        "  20-30 minutes daily/weekly",
        "  Strategic issues and resource allocation",
        "  Plant Manager facilitates",
        "##Tier 4: Executive Level",
        "  Monthly strategic review",
        "  Capital decisions and policy",
        "  Long-range view alignment"
    ], SST_BLACK)

    # ================================================================
    # STANDARD WORK BY ROLE
    # ================================================================
    add_section_divider(prs, 4, "Standard Work by Role", "What good looks like")

    add_quote_slide(prs,
        "A company can only be temporarily successful without a quality product. Build trust with customers by showing genuine interest in their needs.",
        "Simpson Strong-Tie Principle #3",
        CUSTOMERS_COLOR)

    add_two_column_slide(prs,
        "Team Leader Standard Work",
        "SHIFT START (30 min)",
        ["Get handoff from previous TL", "Walk area, check for abnormalities", "Review production schedule", "Facilitate Tier 1 meeting", "Verify first piece inspection"],
        "SHIFT END (30 min)",
        ["Update Tier 1 board", "Close out open issues", "Prepare handoff notes", "Brief incoming Team Leader", "Complete Leader Standard Work"]
    )

    add_content_slide(prs, "Hourly Team Leader Checks", [
        "##Every Hour, Verify:",
        "Production vs. target (on track?)",
        "Quality status (any defects, NCRs?)",
        "Equipment health (any alarms, downtime?)",
        "Material availability (enough for next hour?)",
        "People (everyone present, engaged?)",
        "##If Abnormality Detected:",
        "  Investigate immediately",
        "  Take action if within your authority",
        "  Escalate if needed",
        "  Document on the board"
    ], PEOPLE_COLOR)

    # ================================================================
    # PROBLEM SOLVING
    # ================================================================
    add_section_divider(prs, 5, "Problem Solving", "PDCA and A3 Thinking")

    add_quote_slide(prs,
        "Don't become stagnant in your job, be curious... take risks. Be creative and you'll inspire yourself and others.",
        "Simpson Strong-Tie Principle #7: Risk-Taking Innovation",
        GROWTH_COLOR)

    add_content_slide(prs, "PDCA: Our Improvement Engine", [
        "##PLAN",
        "  Identify the problem with data",
        "  Analyze root cause (5-Why)",
        "  Develop countermeasures",
        "##DO",
        "  Implement on a small scale first",
        "  Test the countermeasure",
        "##CHECK",
        "  Verify results vs. expected",
        "  Did it work?",
        "##ACT",
        "  Standardize if successful",
        "  Return to PLAN if not"
    ], SST_ORANGE)

    add_content_slide(prs, "5-Why Root Cause Analysis", [
        "##Example:",
        "Problem: Machine stopped",
        "  Why? → Fuse blew",
        "  Why? → Circuit overloaded",
        "  Why? → Bearings seized",
        "  Why? → Insufficient lubrication",
        "  Why? → No PM schedule for lubrication",
        "##Root Cause: No preventive maintenance schedule",
        "##Countermeasure: Create and follow PM schedule",
        "",
        "Keep asking 'Why?' until you reach a cause you can act on."
    ], SST_GRAY)

    # ================================================================
    # PEOPLE DEVELOPMENT
    # ================================================================
    add_section_divider(prs, 6, "People Development", "Everybody Matters")

    add_quote_slide(prs,
        "You must do everything you can to make people feel that they're valued. Our company culture says that everyone gets recognized for their contribution, no matter the role.",
        "Simpson Strong-Tie Culture",
        PEOPLE_COLOR)

    add_content_slide(prs, "Training & Certification", [
        "##Train-the-Trainer Program",
        "  Build internal capability",
        "  4+ certified trainers by Week 5",
        "##Team Leader Academy",
        "  Wave 1: Weeks 3-6 (Press, Laser)",
        "  Wave 2: Weeks 7-10 (Welding, Assembly)",
        "  Wave 3: Weeks 12-15 (Packaging, Warehouse)",
        "##Certification Requirements",
        "  Complete training program",
        "  Pass assessment (80%+)",
        "  Demonstrate competence at gemba"
    ], PEOPLE_COLOR)

    add_content_slide(prs, "Coaching at the Gemba", [
        "##Gemba = Where value is created",
        "The press, the welding cell, the assembly line",
        "Not the conference room or the office",
        "##Coaching Kata Questions",
        "  What is the target condition?",
        "  What is the actual condition now?",
        "  What obstacles are you facing?",
        "  What is your next step?",
        "  When can we go and see?",
        "##Remember: Ask, don't tell"
    ], SST_ORANGE)

    # ================================================================
    # CUSTOMER FOCUS
    # ================================================================
    add_section_divider(prs, 7, "Customer Focus", "Quality at the Source")

    add_content_slide(prs, "Quality is Everyone's Job", [
        "##First Piece Inspection",
        "Verify setup before full production",
        "Catch problems when they're cheap to fix",
        "##Jidoka: Built-in Quality",
        "  Stop and notify of abnormalities",
        "  Don't pass defects downstream",
        "##Andon: Call for Help",
        "  Safety (Red) — Immediate stop",
        "  Quality (Yellow) — Need support",
        "  Equipment (Blue) — Need Maintenance"
    ], CUSTOMERS_COLOR)

    add_content_slide(prs, "Andon Response Standard", [
        "##When Andon is Called:",
        "1. ACKNOWLEDGE — Go to station immediately (<2 min)",
        "2. ASSESS — What's the problem?",
        "3. ACT — Can you fix it in 2 minutes?",
        "  Yes → Fix it, reset Andon",
        "  No → Escalate, keep working on it",
        "4. DOCUMENT — Log the Andon call",
        "",
        "##Never ignore an Andon. Problems are opportunities."
    ], SST_BLACK)

    # ================================================================
    # GROWTH & SUSTAINABILITY
    # ================================================================
    add_section_divider(prs, 8, "Sustainable Growth", "Long-Range View")

    add_quote_slide(prs,
        "Focus on long-term outcomes rather than short-term gains. Build relationships on trust and respect through straightforward communication.",
        "Simpson Strong-Tie Principle #2: Long-Range View",
        GROWTH_COLOR)

    add_three_pillar_slide(prs,
        "Sustaining the System",
        ["Weekly LSW audits", "Gemba walks (3x/week)", "Coaching documentation", "Skills matrix reviews", "Recognition programs"],
        ["Layered Process Audits", "5S workplace audits", "Quality escape tracking", "Customer feedback loops", "Tier meeting effectiveness"],
        ["KPI trend analysis", "A3 problem solving", "PDCA cycles active", "Retraining triggers", "Continuous improvement"]
    )

    # ================================================================
    # 30-WEEK ROADMAP
    # ================================================================
    add_section_divider(prs, 9, "30-Week Roadmap", "From launch to sustainment")

    add_content_slide(prs, "Rollout Phases", [
        "##FOUNDATION (Weeks 1-6)",
        "  Kickoff, trainer certification, pilot Tier 1 meetings",
        "  Team Leader Academy Wave 1",
        "##BUILD (Weeks 7-15)",
        "  Tier 2 launch, Andon activation",
        "  Team Leader Academy Waves 2 & 3",
        "  5S and LPA deployment",
        "##EXECUTE (Weeks 16-24)",
        "  Tier 3 launch, TPM rollout",
        "  Full system integration",
        "##SUSTAIN (Weeks 25-30)",
        "  System audit, coaching depth",
        "  Week 30 gate review"
    ], GROWTH_COLOR)

    add_content_slide(prs, "Week 1 Quick Start", [
        "##Monday: Kickoff",
        "  All-hands kickoff event",
        "  Leadership alignment session",
        "##Tuesday-Wednesday: Preparation",
        "  Begin trainer preparation",
        "  Install Tier 1 boards (pilot areas)",
        "##Thursday-Friday: Foundation",
        "  Deploy LSW templates",
        "  Week 1 gate review",
        "  Plan Week 2 activities"
    ], SST_ORANGE)

    # ================================================================
    # CLOSING
    # ================================================================
    add_gradient_slide(prs,
        "Building Stronger",
        "People • Customers • Growth",
        dark=True)

    # Final quote
    add_quote_slide(prs,
        "Support others within your community through daily acts of generosity. Maintain a positive attitude. Balance productivity with enjoyment.",
        "Simpson Strong-Tie Principles #8 & #9: Give Back, Have Fun",
        SST_ORANGE)

    # Save
    output_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'SST_MES_Playbook_Creative.pptx')
    prs.save(output_path)
    print(f"  Saved: {output_path}")

    return output_path

if __name__ == '__main__':
    print("Building SST_MES_Playbook_Creative.pptx...")
    build_playbook_presentation()
