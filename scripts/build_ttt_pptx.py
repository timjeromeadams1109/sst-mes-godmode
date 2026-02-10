#!/usr/bin/env python3
"""
SST Manufacturing Execution System - Train-the-Trainer PPTX Generator
Generates SST_MES_Train-the-Trainer.pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# SST Brand Colors
SST_ORANGE = RGBColor(0xFF, 0x66, 0x00)
SST_BLACK = RGBColor(0x00, 0x00, 0x00)
SST_GRAY = RGBColor(0x4D, 0x4D, 0x4D)
SST_LIGHT_GRAY = RGBColor(0xE0, 0xE0, 0xE0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

def add_title_slide(prs, title, subtitle=""):
    """Add a title slide"""
    slide_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(slide_layout)

    # Orange header bar
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1.5))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_ORANGE
    header.line.fill.background()

    # Title text
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    # Subtitle
    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.6), Inches(9), Inches(0.8))
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(24)
        p.font.color.rgb = SST_GRAY
        p.alignment = PP_ALIGN.CENTER

    # Add speaker notes placeholder
    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    notes_tf.text = f"SPEAKER NOTES:\n\nSlide: {title}\n\n[Facilitator guidance will be added here]"

    return slide

def add_section_header(prs, section_title, section_number=""):
    """Add a section header slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # Full orange background
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SST_ORANGE
    bg.line.fill.background()

    # Section number
    if section_number:
        num_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1))
        tf = num_box.text_frame
        p = tf.paragraphs[0]
        p.text = section_number
        p.font.size = Pt(72)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

    # Section title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(3.5), Inches(9), Inches(2))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = section_title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    return slide

def add_content_slide(prs, title, bullets, speaker_notes=""):
    """Add a standard content slide with bullets"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # Header bar
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_ORANGE
    header.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE

    # Content box
    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(9), Inches(5.5))
    tf = content_box.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        # Handle nested bullets
        if bullet.startswith('  - '):
            p.text = bullet.strip()[2:]
            p.level = 1
        else:
            p.text = bullet.strip('- ')
            p.level = 0

        p.font.size = Pt(20)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(12)

    # Speaker notes
    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    if speaker_notes:
        notes_tf.text = f"SPEAKER NOTES:\n\n{speaker_notes}"
    else:
        notes_tf.text = f"SPEAKER NOTES:\n\nSlide: {title}\n\n[Add facilitator guidance]"

    return slide

def add_assessment_question(prs, question_num, question_text, options, correct_answer="", speaker_notes=""):
    """Add an assessment question slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # Header
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_GRAY
    header.line.fill.background()

    # Question number
    q_box = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.6))
    tf = q_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"Question {question_num}"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = WHITE

    # Question text
    question_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(9), Inches(1.5))
    tf = question_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = question_text
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = SST_BLACK

    # Options
    options_box = slide.shapes.add_textbox(Inches(0.7), Inches(3), Inches(8.5), Inches(4))
    tf = options_box.text_frame
    tf.word_wrap = True

    for i, option in enumerate(options):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = option
        p.font.size = Pt(20)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(16)

    # Speaker notes with answer
    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    if correct_answer:
        notes_tf.text = f"CORRECT ANSWER: {correct_answer}\n\n{speaker_notes}"
    else:
        notes_tf.text = speaker_notes

    return slide

def add_two_column_slide(prs, title, left_content, right_content, speaker_notes=""):
    """Add a two-column content slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # Header bar
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_ORANGE
    header.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE

    # Left column
    left_box = slide.shapes.add_textbox(Inches(0.3), Inches(1.3), Inches(4.5), Inches(5.5))
    tf = left_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(left_content):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(18)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(8)

    # Right column
    right_box = slide.shapes.add_textbox(Inches(5.2), Inches(1.3), Inches(4.5), Inches(5.5))
    tf = right_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(right_content):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(18)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(8)

    # Vertical divider
    divider = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.9), Inches(1.3), Inches(0.02), Inches(5.5))
    divider.fill.solid()
    divider.fill.fore_color.rgb = SST_LIGHT_GRAY
    divider.line.fill.background()

    # Speaker notes
    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    notes_tf.text = f"SPEAKER NOTES:\n\n{speaker_notes}" if speaker_notes else f"SPEAKER NOTES:\n\n[Add guidance]"

    return slide

def add_table_slide(prs, title, headers, rows, speaker_notes=""):
    """Add a slide with a table"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # Header bar
    header_shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1))
    header_shape.fill.solid()
    header_shape.fill.fore_color.rgb = SST_ORANGE
    header_shape.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE

    # Table
    num_cols = len(headers)
    num_rows = len(rows) + 1
    col_width = Inches(9) / num_cols

    table = slide.shapes.add_table(num_rows, num_cols, Inches(0.5), Inches(1.3), Inches(9), Inches(0.5 * num_rows)).table

    # Headers
    for i, header_text in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = header_text
        cell.fill.solid()
        cell.fill.fore_color.rgb = SST_GRAY
        para = cell.text_frame.paragraphs[0]
        para.font.bold = True
        para.font.size = Pt(14)
        para.font.color.rgb = WHITE

    # Rows
    for row_idx, row_data in enumerate(rows, 1):
        for col_idx, cell_text in enumerate(row_data):
            cell = table.cell(row_idx, col_idx)
            cell.text = str(cell_text)
            para = cell.text_frame.paragraphs[0]
            para.font.size = Pt(12)

    # Notes
    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    notes_tf.text = f"SPEAKER NOTES:\n\n{speaker_notes}" if speaker_notes else "SPEAKER NOTES:\n\n[Add guidance]"

    return slide

def build_presentation():
    """Build the complete Train-the-Trainer presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # ============================================================
    # COVER SLIDE
    # ============================================================
    slide = add_title_slide(prs,
        "SST Manufacturing Execution System",
        "Train-the-Trainer Certification Program")

    # Add additional cover info
    slide_layout = prs.slide_layouts[6]
    info_box = prs.slides[0].shapes.add_textbox(Inches(0.5), Inches(4), Inches(9), Inches(2.5))
    tf = info_box.text_frame
    tf.word_wrap = True

    details = [
        "Simpson Strong-Tie | Riverside, CA",
        "",
        "Version 1.0 | February 2026",
        "",
        "Building Internal Capability to Deploy and Sustain",
        "the SST Manufacturing Execution System"
    ]

    for i, line in enumerate(details):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(18)
        p.font.color.rgb = SST_GRAY
        p.alignment = PP_ALIGN.CENTER

    # ============================================================
    # AGENDA
    # ============================================================
    add_content_slide(prs, "Program Agenda", [
        "Pre-Assessment (10 questions)",
        "Module 1: System Overview & SST-MES Model",
        "Module 2: Trainer Role & Expectations",
        "Module 3: Facilitation Standard Work",
        "Module 4: Coaching at the Gemba",
        "Module 5: Connecting Training → Metrics → Actions",
        "Module 6: Trainer Certification Requirements",
        "Post-Assessment (10 questions)",
        "Closing: What Good Looks Like"
    ],
    speaker_notes="""SAY: "Welcome to the Train-the-Trainer program. Over the next two days, you'll learn how to deploy and sustain the SST Manufacturing Execution System."

KEY POINTS:
- This is a certification program - there is a pass/fail gate
- You will practice facilitation with feedback
- Upon certification, you own training deployment in your area

TIME: 2 minutes for agenda overview

TRANSITION: "Before we dive in, let's see where everyone is starting from with a pre-assessment.""")

    # ============================================================
    # PRE-ASSESSMENT INSTRUCTIONS
    # ============================================================
    add_content_slide(prs, "Pre-Assessment Instructions", [
        "Purpose: Establish your baseline knowledge",
        "10 multiple-choice questions",
        "Answer based on what you know NOW",
        "No penalty for wrong answers",
        "You'll take the same assessment at the end",
        "Results are confidential to you and the facilitator",
        "Time limit: 10 minutes"
    ],
    speaker_notes="""SAY: "We're starting with a 10-question pre-assessment. This isn't to judge you - it's to measure how much you learn during this program."

KEY POINTS:
- Emphasize no penalty for wrong answers
- Tell them they'll see the same questions later
- Remind them to answer based on current knowledge, not guesses

TIME: 2 minutes for instructions, 10 minutes for assessment

TRANSITION: "Please begin. I'll give you a 2-minute warning." """)

    # ============================================================
    # PRE-ASSESSMENT QUESTIONS (10)
    # ============================================================
    pre_assessment_questions = [
        ("What does SQDCPE stand for?",
         ["A) Safety, Quality, Delivery, Cost, People, Excellence",
          "B) Safety, Quality, Delivery, Cost, People, Environment",
          "C) Standards, Quality, Delivery, Cost, People, Environment",
          "D) Safety, Quality, Design, Cost, People, Efficiency"],
         "B",
         "This is a foundational concept. SQDCPE is the universal framework for daily management."),

        ("In Tiered Daily Management, which tier represents the team-level huddle?",
         ["A) Tier 4",
          "B) Tier 3",
          "C) Tier 2",
          "D) Tier 1"],
         "D",
         "Tier 1 is the front-line team meeting. Escalation flows upward from 1 to 4."),

        ("What is the primary purpose of Leader Standard Work?",
         ["A) To monitor employees for compliance",
          "B) To ensure leaders perform consistent, value-adding activities",
          "C) To reduce the need for supervisors",
          "D) To create a record for HR"],
         "B",
         "LSW ensures leaders are doing the right things at the right time."),

        ("The Coaching Kata uses a specific sequence of questions. Which comes FIRST?",
         ["A) What did you plan as your last step?",
          "B) What is your target condition?",
          "C) What is the actual condition now?",
          "D) What obstacles are you facing?"],
         "B",
         "The sequence starts with target condition, then actual, then obstacles."),

        ("What is the ideal duration for a Tier 1 meeting?",
         ["A) 30-45 minutes",
          "B) 20-25 minutes",
          "C) 10-15 minutes",
          "D) 5 minutes"],
         "C",
         "Tier 1 meetings should be 10-15 minutes. Longer meetings indicate poor preparation."),

        ("When a KPI turns red, who takes the FIRST action?",
         ["A) Plant Manager",
          "B) Quality Manager",
          "C) The owner of the metric at that tier",
          "D) The CI team"],
         "C",
         "The metric owner at that tier takes first action per the reaction plan."),

        ("Which of the following is NOT a trainer responsibility?",
         ["A) Preparing the training environment",
          "B) Making decisions on behalf of the team",
          "C) Coaching at the gemba after training",
          "D) Observing and providing feedback"],
         "B",
         "Trainers facilitate learning, they don't make operational decisions."),

        ("What does 'Genchi Genbutsu' mean?",
         ["A) Respect for people",
          "B) Go and see for yourself",
          "C) Continuous improvement",
          "D) Just-in-time production"],
         "B",
         "Genchi Genbutsu = Go to the actual place and see the actual situation."),

        ("In adult learning, which method has the HIGHEST retention rate?",
         ["A) Lecture",
          "B) Reading",
          "C) Demonstration",
          "D) Practice by doing"],
         "D",
         "Adults retain ~75% from practice, vs. 5% from lecture. Design training accordingly."),

        ("A trainer notices a participant is disengaged. What is the BEST first response?",
         ["A) Call them out in front of the group",
          "B) Ignore it and continue",
          "C) Take a break and speak with them privately",
          "D) Send them back to their work area"],
         "C",
         "Address issues privately first. Maintain psychological safety."),
    ]

    for i, (question, options, correct, notes) in enumerate(pre_assessment_questions, 1):
        add_assessment_question(prs, i, question, options, correct,
            f"CORRECT ANSWER: {correct}\n\nEXPLANATION: {notes}")

    # ============================================================
    # MODULE 1: SYSTEM OVERVIEW
    # ============================================================
    add_section_header(prs, "System Overview & SST-MES Model", "MODULE 1")

    add_content_slide(prs, "Why SST-MES Exists", [
        "Silos between departments prevent problem solving",
        "Inconsistent communication creates rework and waste",
        "Documentation exists but doesn't drive action",
        "Metrics are reviewed but not owned",
        "Leaders react instead of managing a system",
        "",
        "SST-MES creates ONE connected operating system."
    ],
    speaker_notes="""SAY: "Let's be honest about why we're doing this. These five problems are real in our plant. SST-MES is designed to solve them."

KEY POINTS:
- Read each problem slowly - let it sink in
- Ask: "Which of these do you see in your area?"
- Don't be defensive about current state

GEMBA CONNECTION: Ask participants to write down one specific example of each problem they've witnessed.

TIME: 8 minutes

TRANSITION: "Now let's look at how we're going to fix these problems." """)

    add_content_slide(prs, "The 5 Pain Points We're Solving", [
        "1. SILOS → Tiered Daily Management connects all functions",
        "2. COMMUNICATION → Standard meeting cadence forces dialogue",
        "3. DISCONNECTED DATA → Visual boards show real-time status",
        "4. UNOWNED METRICS → Every KPI has a name attached",
        "5. REACTIVE LEADERSHIP → Leader Standard Work creates routine",
        "",
        "These aren't problems to 'work around' — they're the TARGET."
    ],
    speaker_notes="""SAY: "Each pain point has a specific countermeasure. This is not theory - this is what we're implementing."

KEY POINTS:
- Map each problem to its solution
- Emphasize ownership and accountability
- This is a system, not a set of tools

FACILITATOR ACTION: Draw this on a whiteboard as you explain each pair.

TIME: 10 minutes

TRANSITION: "Let's look at the architecture of the system." """)

    add_content_slide(prs, "SST-MES Model Architecture", [
        "FOUNDATION: Standard Work + 5S + Visual Management",
        "PILLARS:",
        "  - Just-in-Time (Flow, Pull, Takt)",
        "  - Jidoka (Built-in Quality, Andon)",
        "ROOF: Safety, Quality, Delivery, Cost, People, Environment",
        "CENTER: Continuous Improvement & Respect for People",
        "",
        "The TPS House adapted for SST manufacturing."
    ],
    speaker_notes="""SAY: "The SST-MES is based on the Toyota Production System, adapted for metal fabrication, forming, and assembly."

KEY POINTS:
- Draw the TPS house on the board or flip chart
- Explain that the foundation must be solid before building pillars
- Everything connects - no isolated tools

VISUAL: Show TPS house diagram (reference Playbook Appendix A)

GEMBA EXERCISE: Ask participants to rate their area's foundation (0-5 scale) for Standard Work, 5S, Visual Management.

TIME: 15 minutes

TRANSITION: "Let's go deeper on SQDCPE." """)

    add_content_slide(prs, "SQDCPE Framework", [
        "S - SAFETY: Zero harm, Good Catches, JBOs",
        "Q - QUALITY: First Pass Yield, NCRs, Escapes",
        "D - DELIVERY: On-Time, Schedule Attainment, Changeover",
        "C - COST: Scrap, OT, Efficiency, Material Variance",
        "P - PEOPLE: Attendance, Training, Skills Coverage",
        "E - ENVIRONMENT: Waste, Recycling, Energy, Spills",
        "",
        "Every Tier board, every meeting, every metric follows SQDCPE."
    ],
    speaker_notes="""SAY: "SQDCPE is the language of SST-MES. Every board, every meeting, every metric is organized this way."

KEY POINTS:
- S always comes first - safety is non-negotiable
- Order matters - this is the sequence we review
- 'P' is People, not Productivity

DISCUSSION: Ask "What metrics do you track today in each category?"

TIME: 10 minutes

TRANSITION: "Now let's see how this plays out in Tiered Daily Management." """)

    add_content_slide(prs, "Tiered Daily Management Overview", [
        "TIER 1 (10-15 min): Team level at the gemba",
        "  - Team Leader facilitates, operators participate",
        "  - Review SQDCPE, escalate issues that can't be solved",
        "",
        "TIER 2 (15-20 min): Department level",
        "  - Supervisor/Manager facilitates",
        "  - Review Tier 1 escalations, cross-functional issues",
        "",
        "TIER 3 (20-30 min): Plant level",
        "  - Plant Manager facilitates",
        "  - Strategic issues, resource allocation",
        "",
        "TIER 4 (Monthly): Executive review"
    ],
    speaker_notes="""SAY: "Tiered Daily Management is the heartbeat of SST-MES. Problems surface at Tier 1, escalate if needed, and come back down with countermeasures."

KEY POINTS:
- Tiers are CASCADED - they connect
- Escalation has rules (what, when, how)
- Information flows both up AND down

DRAW: Show the cascade visually on a flip chart

QUESTION: "How many of you have seen a problem get stuck between departments?" This is what we're solving.

TIME: 12 minutes

TRANSITION: "By Week 30, this is what success looks like." """)

    add_content_slide(prs, "Target Outcomes by Week 30", [
        "1. ONE connected operating system across all functions",
        "2. Tiered Daily Management running with discipline",
        "3. Problems surfaced daily and driven through PDCA",
        "4. Team Leaders certified and coaching standard work",
        "5. Visual management that FORCES action, not just reporting",
        "",
        "These are not aspirational. They are gates."
    ],
    speaker_notes="""SAY: "In 30 weeks, these five things must be true. Your role as trainers is to make it happen."

KEY POINTS:
- These are measurable, observable outcomes
- Week 30 is a checkpoint, not the end
- Each of you owns part of this

ACTION: Have each participant write down which outcome they are most excited about and most concerned about.

TIME: 8 minutes

TRANSITION: "Now let's talk about YOUR role as a trainer." """)

    # ============================================================
    # MODULE 2: TRAINER ROLE & EXPECTATIONS
    # ============================================================
    add_section_header(prs, "Trainer Role & Expectations", "MODULE 2")

    add_content_slide(prs, "What Trainers Own", [
        "You are NOT external consultants",
        "You are the INTERNAL capability for SST-MES deployment",
        "",
        "TRAINERS OWN:",
        "- Preparing and delivering training modules",
        "- Coaching at the gemba after classroom sessions",
        "- Observing behaviors and providing feedback",
        "- Identifying and escalating skill gaps",
        "- Sustaining the system through audits and retraining",
        "",
        "This is a role, not a one-time activity."
    ],
    speaker_notes="""SAY: "Being a trainer is not a side gig. It's a critical role in making SST-MES stick."

KEY POINTS:
- Trainers are internal - you know the plant, the people, the problems
- Training doesn't end when class is over
- You are accountable for skill transfer

QUESTION: "Who here has trained someone before? What worked? What didn't?"

TIME: 8 minutes

TRANSITION: "Let's distinguish between three hats you'll wear." """)

    add_two_column_slide(prs,
        "Trainer vs. Facilitator vs. Coach",
        [
            "TRAINER",
            "- Delivers content",
            "- Explains concepts",
            "- Answers questions",
            "- Checks comprehension",
            "",
            "FACILITATOR",
            "- Guides discussion",
            "- Manages group dynamics",
            "- Draws out participation",
            "- Keeps time/focus"
        ],
        [
            "COACH",
            "- Observes on the floor",
            "- Asks questions",
            "- Provides feedback",
            "- Follows up on actions",
            "",
            "You will switch between all three.",
            "Know which hat you're wearing.",
            "Each requires different skills."
        ],
        speaker_notes="""SAY: "You'll wear three hats - Trainer, Facilitator, and Coach. Knowing which one to wear is critical."

KEY POINTS:
- Trainer = I teach you
- Facilitator = I help you discover
- Coach = I help you apply

EXERCISE: Give examples from manufacturing context for each role.

TIME: 10 minutes""")

    add_content_slide(prs, "The 3 Hats Model", [
        "EXPERT HAT (Trainer)",
        "  - Used when teaching new concepts",
        "  - You have knowledge they need",
        "",
        "FACILITATOR HAT",
        "  - Used when group has experience",
        "  - Your job is to draw it out",
        "",
        "COACH HAT",
        "  - Used after initial training",
        "  - At the gemba, in real work",
        "",
        "Mistake: Wearing only one hat"
    ],
    speaker_notes="""SAY: "The biggest mistake new trainers make is staying in expert mode. You have to switch hats based on the situation."

KEY POINTS:
- Expert mode is necessary but not sufficient
- Facilitation increases engagement and retention
- Coaching is where behavior change happens

SELF-REFLECTION: "Which hat is most comfortable for you? Which is most uncomfortable?"

TIME: 8 minutes

TRANSITION: "Let's talk about how adults learn differently." """)

    add_content_slide(prs, "Adult Learning Principles", [
        "Adults are NOT children. They learn differently.",
        "",
        "1. SELF-DIRECTED: They want control over their learning",
        "2. EXPERIENCE-BASED: They connect new info to what they know",
        "3. RELEVANCE: They need to know 'Why does this matter?'",
        "4. PROBLEM-CENTERED: They learn better by solving real problems",
        "5. INTERNAL MOTIVATION: Recognition and respect matter",
        "",
        "Implication: Lecture alone doesn't work."
    ],
    speaker_notes="""SAY: "Your audience is adults with years of experience. Treat them accordingly."

KEY POINTS:
- Adults bring experience - use it
- 'Why' must come before 'What'
- Real problems > hypothetical scenarios

DISCUSSION: "Think of the best training you ever received. What made it effective?"

TIME: 10 minutes

TRANSITION: "How do we create an environment where people can learn?" """)

    add_content_slide(prs, "Creating Psychological Safety", [
        "People can't learn if they're afraid to fail or speak up.",
        "",
        "TRAINERS MUST:",
        "- Acknowledge that questions are welcome",
        "- Never shame wrong answers",
        "- Admit when you don't know something",
        "- Protect confidentiality when appropriate",
        "- Address disruptive behavior privately",
        "",
        "Test: Can someone admit 'I don't understand' in your session?"
    ],
    speaker_notes="""SAY: "Psychological safety is the foundation of learning. If people are afraid to look stupid, they won't engage."

KEY POINTS:
- Model vulnerability - say 'I don't know' yourself
- Thank people for asking questions
- Never ridicule or dismiss

WARNING: In a union environment, be especially careful about how feedback is delivered.

TIME: 8 minutes

TRANSITION: "Let's look at the full competency model for trainers." """)

    add_table_slide(prs,
        "Trainer Competency Model",
        ["Competency", "Definition", "Observable Behavior"],
        [
            ["Content Mastery", "Deep understanding of SST-MES", "Can answer questions without notes"],
            ["Facilitation Skills", "Managing group dynamics", "All voices heard, time managed"],
            ["Coaching Ability", "Gemba-based skill transfer", "Asks before telling, observes first"],
            ["Feedback Delivery", "Constructive, specific feedback", "Behavior-based, not personal"],
            ["Adaptability", "Adjusting to learner needs", "Changes approach when stuck"],
            ["Self-Awareness", "Recognizing own gaps", "Seeks feedback, admits mistakes"],
        ],
        speaker_notes="""SAY: "This is the trainer competency model. You will be assessed against this at certification."

KEY POINTS:
- Observable = we can see it
- This is what 'good' looks like
- Use this for self-assessment

ACTION: Rate yourself 1-5 on each competency. We'll revisit at the end.

TIME: 10 minutes""")

    # ============================================================
    # MODULE 3: FACILITATION STANDARD WORK
    # ============================================================
    add_section_header(prs, "Facilitation Standard Work", "MODULE 3")

    add_content_slide(prs, "Before / During / After", [
        "Facilitation is a PROCESS, not just 'show up and talk'",
        "",
        "BEFORE: Preparation (room, materials, mindset)",
        "DURING: Delivery (content, engagement, time)",
        "AFTER: Follow-up (feedback, coaching, reinforcement)",
        "",
        "Each phase has standard work.",
        "Skipping any phase compromises the training."
    ],
    speaker_notes="""SAY: "Great training is 50% preparation, 30% delivery, 20% follow-up. Most trainers only focus on delivery."

KEY POINTS:
- Preparation prevents problems
- Follow-up converts learning to behavior

FACILITATOR ACTION: Draw a timeline showing the three phases.

TIME: 5 minutes

TRANSITION: "Let's go through each phase in detail." """)

    add_content_slide(prs, "Before Training — Preparation Checklist", [
        "ENVIRONMENT:",
        "  - Room booked, temperature checked",
        "  - Chairs/tables arranged for engagement",
        "  - Visual aids visible, projector tested",
        "",
        "MATERIALS:",
        "  - Participant materials printed, organized",
        "  - Flip charts, markers, sticky notes ready",
        "  - Pre-assessment ready to distribute",
        "",
        "FACILITATOR:",
        "  - Content reviewed, speaker notes internalized",
        "  - Timing practiced, backup plans considered",
        "  - Personal energy and focus prepared"
    ],
    speaker_notes="""SAY: "This is your checklist. Do it every time. No exceptions."

KEY POINTS:
- Walk through each item
- Explain why it matters (example: wrong room temp = distracted learners)

EXERCISE: Add to this list - what else should be checked?

TIME: 10 minutes

TRANSITION: "Now let's talk about what happens during training." """)

    add_content_slide(prs, "During Training — Facilitation Flow", [
        "OPENING (10%): Hook, agenda, expectations, pre-assessment",
        "CORE CONTENT (70%): Teach, discuss, practice, check",
        "CLOSING (20%): Summarize, post-assessment, next steps",
        "",
        "KEY BEHAVIORS DURING:",
        "- Make eye contact, move around the room",
        "- Check for understanding frequently",
        "- Use names, acknowledge contributions",
        "- Manage time with visible clock",
        "- Park off-topic items on a 'parking lot'"
    ],
    speaker_notes="""SAY: "The 70% in the middle is where learning happens. But the opening sets the tone and the closing locks in the learning."

KEY POINTS:
- Opening: 'Why are we here? What will you learn?'
- Closing: 'What are you taking away? What will you do?'

PRACTICE: Each participant will practice a 5-minute opening during this program.

TIME: 12 minutes

TRANSITION: "What do you do when participants are difficult?" """)

    add_content_slide(prs, "Managing Difficult Participants", [
        "THE TALKER: 'Thanks, John. Let's hear from others.'",
        "THE SILENT ONE: Direct questions, smaller groups",
        "THE CHALLENGER: Acknowledge, redirect, park if needed",
        "THE DISENGAGED: Private conversation at break",
        "THE EXPERT: 'Great experience - can you share a story?'",
        "",
        "RULES:",
        "- Never embarrass anyone publicly",
        "- Assume positive intent first",
        "- Use breaks strategically",
        "- Document patterns for supervisor"
    ],
    speaker_notes="""SAY: "Difficult participants are part of the job. How you handle them defines your credibility."

KEY POINTS:
- Most 'difficult' behavior has a cause
- Private conversations are almost always better than public
- Your reaction is what the group remembers

ROLE PLAY: Practice responding to each type.

TIME: 15 minutes

TRANSITION: "What happens after the session ends?" """)

    add_content_slide(prs, "After Training — Follow-up Standard", [
        "IMMEDIATE (Same Day):",
        "- Collect assessments, note key observations",
        "- Address any urgent concerns with supervisor",
        "",
        "SHORT-TERM (1-2 Weeks):",
        "- Gemba walk to observe application",
        "- Provide coaching and reinforcement",
        "- Document skill gaps for retraining",
        "",
        "ONGOING:",
        "- Track metrics linked to training",
        "- Identify sustainment audit findings",
        "- Feed gaps back to training curriculum"
    ],
    speaker_notes="""SAY: "Training without follow-up is entertainment. The real work happens after class."

KEY POINTS:
- Gemba observation is required, not optional
- Metrics should improve after training
- If they don't, investigate why

COMMITMENT: Each trainer commits to 3 gemba walks per week.

TIME: 10 minutes

TRANSITION: "Let's talk about the gemba." """)

    # ============================================================
    # MODULE 4: COACHING AT THE GEMBA
    # ============================================================
    add_section_header(prs, "Coaching at the Gemba", "MODULE 4")

    add_content_slide(prs, "The Gemba is Where Value is Created", [
        "GEMBA = 'The actual place' (Japanese)",
        "",
        "For SST: The press, the welding cell, the assembly line",
        "NOT: The conference room, the office, the breakroom",
        "",
        "PRINCIPLE: Go to where the work is done.",
        "See the process, talk to the people, observe the work.",
        "",
        "Coaching at the gemba is 10x more effective than",
        "coaching in a training room."
    ],
    speaker_notes="""SAY: "You can't coach effectively from a conference room. You have to be where the work happens."

KEY POINTS:
- Gemba is specific - it's not 'the floor', it's the actual workstation
- Observation must be at the gemba

GEMBA WALK: We will do a gemba walk together during this program.

TIME: 8 minutes

TRANSITION: "Let's talk about the Coaching Kata." """)

    add_content_slide(prs, "The Coaching Kata", [
        "A structured approach to developing problem-solving skills",
        "",
        "THE 5 QUESTIONS:",
        "1. What is the TARGET CONDITION?",
        "2. What is the ACTUAL CONDITION now?",
        "3. What OBSTACLES are preventing you from reaching target?",
        "4. What is your NEXT STEP? (PDCA)",
        "5. When can we go and SEE what we have learned?",
        "",
        "ASK, don't TELL.",
        "The learner figures it out with your guidance."
    ],
    speaker_notes="""SAY: "The Coaching Kata is your framework for developing problem-solving capability in others."

KEY POINTS:
- Always in this order
- Don't give the answer - ask questions
- Schedule the next check-in

PRACTICE: Pair up and practice asking these questions.

TIME: 15 minutes

TRANSITION: "What does it mean to observe without judgment?" """)

    add_content_slide(prs, "Observation Without Judgment", [
        "SEEING vs. INTERPRETING:",
        "- 'He's not following the process' (interpretation)",
        "- 'He skipped step 3' (observation)",
        "",
        "DESCRIBE what you see, not what you think it means.",
        "",
        "THEN ASK:",
        "- 'I noticed you did X instead of Y. Can you tell me why?'",
        "- There may be a good reason",
        "- There may be a training gap",
        "- There may be a process problem"
    ],
    speaker_notes="""SAY: "Before you judge, observe. Before you observe, check your biases."

KEY POINTS:
- Use specific language: 'I saw...' not 'You were...'
- Ask before assuming

EXERCISE: Describe what you see in a video clip without interpretation.

TIME: 10 minutes

TRANSITION: "How do we have coaching conversations?" """)

    add_content_slide(prs, "Asking vs. Telling", [
        "TELLING: 'You should do it this way.'",
        "ASKING: 'What do you think would happen if you tried X?'",
        "",
        "WHY ASKING IS BETTER:",
        "- Builds ownership",
        "- Develops thinking capability",
        "- Uncovers root causes",
        "- Creates intrinsic motivation",
        "",
        "WHEN TO TELL:",
        "- Safety issue that requires immediate correction",
        "- New hire with zero experience",
        "- Clear standard that must be followed"
    ],
    speaker_notes="""SAY: "Your default mode should be asking. Only tell when safety or clear standards require it."

KEY POINTS:
- Asking takes longer but builds capability
- Telling is faster but creates dependency
- Know when to use each

PRACTICE: Convert 5 'telling' statements to 'asking' questions.

TIME: 10 minutes

TRANSITION: "Let's look at the Gemba Walk Standard Work." """)

    add_content_slide(prs, "Gemba Walk Standard Work", [
        "BEFORE:",
        "- Define purpose (coaching, auditing, supporting)",
        "- Review area metrics and recent issues",
        "- Bring relevant documents (LSW, audit form)",
        "",
        "DURING:",
        "- Arrive at start of shift if possible",
        "- Observe for 5 minutes before engaging",
        "- Ask open-ended questions",
        "- Document observations (specific, behavioral)",
        "",
        "AFTER:",
        "- Provide feedback (positive first)",
        "- Document findings and actions",
        "- Follow up on commitments"
    ],
    speaker_notes="""SAY: "A gemba walk is not a random stroll. It's a structured activity with a purpose."

KEY POINTS:
- Define your purpose before you go
- Observe before engaging
- Document everything

GEMBA EXERCISE: We will walk an area using this standard.

TIME: 12 minutes

TRANSITION: "How do we document what we observe?" """)

    add_content_slide(prs, "Coaching Documentation", [
        "WHAT TO DOCUMENT:",
        "- Date, time, area, person observed",
        "- Specific behaviors observed (not interpretations)",
        "- Questions asked and responses",
        "- Feedback provided",
        "- Follow-up actions and dates",
        "",
        "WHY DOCUMENT:",
        "- Protects both parties",
        "- Creates data for trend analysis",
        "- Enables handoff to other coaches",
        "- Supports progressive discipline if needed"
    ],
    speaker_notes="""SAY: "Documentation protects everyone. It also creates data we can use to improve."

KEY POINTS:
- Be specific: 'John at press #3 at 9:15am'
- Avoid subjective language
- Date and sign

UNION NOTE: In a union environment, documentation standards may be defined by the CBA. Know the rules.

TIME: 8 minutes

TRANSITION: "Now let's connect training to metrics." """)

    # ============================================================
    # MODULE 5: CONNECTING TRAINING → METRICS → ACTIONS
    # ============================================================
    add_section_header(prs, "Connecting Training → Metrics → Actions", "MODULE 5")

    add_content_slide(prs, "The Training-Metrics Feedback Loop", [
        "Training should CHANGE behavior.",
        "Changed behavior should IMPROVE metrics.",
        "Improved metrics confirm training WORKED.",
        "",
        "THE LOOP:",
        "1. Identify skill gap (from metrics or observation)",
        "2. Design/deliver targeted training",
        "3. Coach application at the gemba",
        "4. Measure metric improvement",
        "5. Repeat or adjust"
    ],
    speaker_notes="""SAY: "Training isn't an event - it's part of a feedback loop. If metrics don't improve, training didn't work."

KEY POINTS:
- Start with the metric, not the training
- Measure impact
- Adjust if not working

EXAMPLE: First Piece Inspection pass rate improves after FPI training.

TIME: 10 minutes

TRANSITION: "How do we identify training gaps from data?" """)

    add_content_slide(prs, "Using KPIs to Identify Training Gaps", [
        "QUESTION: When a KPI is red, is it a training problem?",
        "",
        "MAYBE — if:",
        "- New operators have worse results than experienced",
        "- Same error repeats despite corrective action",
        "- Standard work exists but isn't followed",
        "- People don't know the 'why' behind the standard",
        "",
        "PROBABLY NOT — if:",
        "- Equipment is the constraint",
        "- Materials are defective",
        "- The process design is flawed",
        "",
        "Investigate before assuming training is the answer."
    ],
    speaker_notes="""SAY: "Training is not the answer to every problem. Use data to distinguish training gaps from other root causes."

KEY POINTS:
- Ask: 'Can they do it, or won't they do it?'
- Check: 'Do they have the resources?'
- Verify: 'Is the standard clear?'

EXERCISE: Given a red KPI, walk through this decision tree.

TIME: 12 minutes

TRANSITION: "How do we know if training worked?" """)

    add_content_slide(prs, "Training Effectiveness Measurement", [
        "LEVEL 1 (REACTION): Did they like the training?",
        "  - Post-training survey",
        "LEVEL 2 (LEARNING): Did they learn the content?",
        "  - Pre/post assessment score improvement",
        "LEVEL 3 (BEHAVIOR): Did they apply it on the job?",
        "  - Gemba observation",
        "LEVEL 4 (RESULTS): Did the KPIs improve?",
        "  - Metric trend analysis",
        "",
        "Most training stops at Level 1 or 2. We go to Level 4."
    ],
    speaker_notes="""SAY: "We're going to measure training effectiveness all the way to business results."

KEY POINTS:
- Level 1 is 'smiley sheet' - nice but not enough
- Level 2 is what we test with assessments
- Level 3 requires gemba observation
- Level 4 is the ultimate test

ACTION: Identify 2-3 KPIs you will track after Team Leader Academy.

TIME: 10 minutes

TRANSITION: "How do we catch drift?" """)

    add_content_slide(prs, "Sustainment Auditing", [
        "DRIFT: The gradual return to old habits",
        "",
        "HOW TO CATCH IT:",
        "- Layered Process Audits (LPA)",
        "- Gemba observations by trainers",
        "- Tier meeting effectiveness reviews",
        "- Skills matrix coverage checks",
        "",
        "FREQUENCY:",
        "- LPA: Weekly at multiple levels",
        "- Trainer gemba walks: 3x per week minimum",
        "- Skills matrix review: Monthly",
        "",
        "Audit results drive retraining decisions."
    ],
    speaker_notes="""SAY: "Systems don't sustain themselves. Auditing is how we catch drift before it becomes a problem."

KEY POINTS:
- Drift is natural - expect it
- Audits are not punishment
- Use findings for improvement

REVIEW: Look at the LPA sheet in the workbook.

TIME: 10 minutes

TRANSITION: "When do we retrain?" """)

    add_content_slide(prs, "Retraining Triggers", [
        "RETRAIN WHEN:",
        "- KPI degrades after initial improvement",
        "- Audit findings repeat the same issue",
        "- New operators join the team",
        "- Process or equipment changes",
        "- Standard work is updated",
        "- Incident investigation reveals skill gap",
        "",
        "RETRAINING IS NOT FAILURE",
        "It's recognition that skills need reinforcement.",
        "Build retraining into the annual training plan."
    ],
    speaker_notes="""SAY: "Retraining should be planned, not reactive. Build it into your calendar."

KEY POINTS:
- One training session doesn't create mastery
- Plan for refresher cycles
- Use data to prioritize

ACTION: Identify which modules need 6-month refreshers.

TIME: 8 minutes

TRANSITION: "Now let's talk about certification requirements." """)

    # ============================================================
    # MODULE 6: TRAINER CERTIFICATION REQUIREMENTS
    # ============================================================
    add_section_header(prs, "Trainer Certification Requirements", "MODULE 6")

    add_content_slide(prs, "What It Takes to Pass", [
        "CERTIFICATION REQUIREMENTS:",
        "",
        "1. Complete Train-the-Trainer program (2 days)",
        "2. Pass post-assessment with 80%+ score",
        "3. Successfully facilitate a practice session (observed)",
        "4. Complete 3 gemba coaching observations",
        "5. Pass the certification rubric evaluation",
        "",
        "ALL 5 requirements must be met.",
        "Certification is valid for 12 months.",
        "Recertification requires active training and audits."
    ],
    speaker_notes="""SAY: "Certification is not automatic. You must demonstrate competence."

KEY POINTS:
- Walk through each requirement
- Explain the rubric
- Set expectations for observation

QUESTION: "Any questions about what's required?"

TIME: 8 minutes

TRANSITION: "Let's look at the certification rubric." """)

    add_table_slide(prs,
        "Certification Rubric",
        ["Competency", "Pass Criteria", "Fail Criteria"],
        [
            ["Content Delivery", "Accurate, clear, uses examples", "Errors, confusion, no examples"],
            ["Engagement", "All participants involved", "Lecture only, no interaction"],
            ["Time Management", "Within 5% of scheduled time", "Runs over by 10%+"],
            ["Question Handling", "Answers or parks appropriately", "Dismisses or ignores"],
            ["Gemba Coaching", "Asks before tells, specific feedback", "Tells without asking"],
            ["Documentation", "Complete, specific, objective", "Missing or subjective"],
        ],
        speaker_notes="""SAY: "This is how you'll be evaluated. Green on all = pass. Red on any = develop and re-evaluate."

KEY POINTS:
- Review each row
- Explain what 'pass' looks like with examples
- Explain how to avoid 'fail'

SELF-ASSESSMENT: Rate yourself now. Where do you need to develop?

TIME: 12 minutes""")

    add_content_slide(prs, "Observation Checklist", [
        "DURING YOUR PRACTICE SESSION, OBSERVERS WILL CHECK:",
        "",
        "□ Opens with clear learning objectives",
        "□ Explains 'why' before 'what'",
        "□ Uses visual aids effectively",
        "□ Asks check-for-understanding questions",
        "□ Manages participation (all voices)",
        "□ Handles questions professionally",
        "□ Summarizes key points",
        "□ Closes with clear next steps",
        "□ Stays on time",
        "□ Demonstrates SST-MES content mastery"
    ],
    speaker_notes="""SAY: "This is what the observer is looking for. Study it, practice it."

KEY POINTS:
- 10 items, each scored pass/fail
- Need 8/10 to pass
- You can re-attempt once if needed

PRACTICE: Practice your session with a peer and use this checklist.

TIME: 8 minutes

TRANSITION: "Let's do a practice facilitation exercise." """)

    add_content_slide(prs, "Practice Facilitation Exercise", [
        "ASSIGNMENT:",
        "",
        "Each participant will facilitate a 10-minute segment:",
        "- Choose a topic from Team Leader Academy",
        "- Prepare your opening, content, and closing",
        "- Include at least one engagement technique",
        "- Manage time to exactly 10 minutes",
        "",
        "You will be observed by peers and the lead facilitator.",
        "Feedback will be provided using the Feedback Model.",
        "",
        "This is practice — take risks, try new techniques."
    ],
    speaker_notes="""SAY: "This is where you practice. It's meant to be uncomfortable. That's how you grow."

KEY POINTS:
- Assign topics
- Give 30 minutes to prepare
- Each person presents, gets feedback

TIME: 30+ minutes for preparation, 15 minutes per presenter

TRANSITION: "Let's talk about how to give and receive feedback." """)

    add_content_slide(prs, "Feedback Model", [
        "GIVING FEEDBACK:",
        "1. Ask permission: 'Can I share some observations?'",
        "2. Start positive: 'What I saw work well was...'",
        "3. Be specific: 'When you did X, the result was Y'",
        "4. Suggest one thing: 'Next time, try...'",
        "5. End supportive: 'I'm confident you'll improve'",
        "",
        "RECEIVING FEEDBACK:",
        "- Listen without defending",
        "- Ask clarifying questions",
        "- Thank the person",
        "- Decide what to apply"
    ],
    speaker_notes="""SAY: "Feedback is a gift. How you give and receive it defines your growth as a trainer."

KEY POINTS:
- Model this when giving feedback
- Expect it when receiving
- Practice makes it natural

EXERCISE: Give feedback to your partner on their practice session.

TIME: 10 minutes

TRANSITION: "Let's do the post-assessment." """)

    # ============================================================
    # POST-ASSESSMENT
    # ============================================================
    add_content_slide(prs, "Post-Assessment Instructions", [
        "Same 10 questions as the pre-assessment",
        "Answer based on what you know NOW",
        "You should score significantly higher",
        "Passing score: 80% (8/10)",
        "Time limit: 10 minutes",
        "",
        "This is a gate for certification.",
        "If you don't pass, you'll have one re-attempt."
    ],
    speaker_notes="""SAY: "Now we see how much you've learned. Same questions, different answers hopefully."

KEY POINTS:
- Emphasize this is a gate
- One re-attempt allowed
- Those who don't pass will get additional coaching

TIME: 10 minutes

TRANSITION: "Please begin the post-assessment." """)

    # Same 10 questions for post-assessment
    for i, (question, options, correct, notes) in enumerate(pre_assessment_questions, 1):
        add_assessment_question(prs, i, question, options, correct,
            f"CORRECT ANSWER: {correct}\n\nEXPLANATION: {notes}")

    # ============================================================
    # CLOSING
    # ============================================================
    add_section_header(prs, "Closing: What Good Looks Like", "")

    add_content_slide(prs, "What Good Looks Like — Trainer Behaviors", [
        "EXEMPLAR TRAINERS:",
        "",
        "✓ Prepare thoroughly — never 'wing it'",
        "✓ Start with 'why' — connect to business outcomes",
        "✓ Engage all participants — not just the vocal ones",
        "✓ Coach at the gemba — not just in the classroom",
        "✓ Measure impact — not just satisfaction",
        "✓ Seek feedback — continuously improve",
        "✓ Model the behaviors they teach — lead by example",
        "",
        "You are the standard. Act like it."
    ],
    speaker_notes="""SAY: "This is the standard we're holding you to. And you should hold each other to it."

KEY POINTS:
- Read each behavior slowly
- Ask for commitment to each

TIME: 5 minutes

TRANSITION: "Let's close with a commitment." """)

    add_content_slide(prs, "Trainer Pledge", [
        "I commit to:",
        "",
        "1. Representing SST-MES with accuracy and conviction",
        "2. Preparing fully for every training session",
        "3. Engaging learners as adults with valuable experience",
        "4. Coaching at the gemba, not just in the classroom",
        "5. Measuring the impact of training on performance",
        "6. Continuously improving my own capability",
        "7. Supporting my fellow trainers",
        "",
        "Signature: _________________ Date: _______"
    ],
    speaker_notes="""SAY: "I'm asking each of you to make this commitment. Sign it, keep it, live it."

KEY POINTS:
- Read each commitment aloud
- Ask for verbal commitment
- Collect signed copies

CLOSING: Thank participants, explain next steps for certification.

TIME: 5 minutes""")

    # ============================================================
    # APPENDICES
    # ============================================================
    add_section_header(prs, "Appendices", "")

    add_content_slide(prs, "Resources & References", [
        "INTERNAL DOCUMENTS:",
        "- SST_MES_Playbook.pdf (System playbook)",
        "- SST_MES_System_Workbook.xlsx (Templates)",
        "- SST_MES_Team_Leader_Academy.pptx (TL training)",
        "",
        "EXTERNAL REFERENCES:",
        "- Toyota Kata (Mike Rother)",
        "- Learning to See (Rother & Shook)",
        "- Training Within Industry (TWI Institute)",
        "",
        "CONTACTS:",
        "- CI Manager: [Name]",
        "- Program Sponsor: [Name]"
    ],
    speaker_notes="""RESOURCES:\n\nProvide copies or access to all listed documents.\nRecommend external reading for those interested.\nShare contact information for questions.""")

    add_content_slide(prs, "Facilitation Script Template", [
        "USE THIS FORMAT FOR YOUR SPEAKER NOTES:",
        "",
        "SAY: [Word-for-word opening statement]",
        "",
        "KEY POINTS:",
        "- [Main point 1]",
        "- [Main point 2]",
        "- [Main point 3]",
        "",
        "FACILITATOR ACTION: [What to do physically]",
        "",
        "TIME: [Minutes for this slide]",
        "",
        "TRANSITION: [Bridge to next slide]"
    ],
    speaker_notes="""This template should be used for all speaker notes in training materials.\n\nConsistency helps trainers and enables handoffs.""")

    add_content_slide(prs, "Training Calendar Template", [
        "MONTHLY TRAINING CALENDAR:",
        "",
        "Week 1: Team Leader Academy — Wave X",
        "Week 2: (Practice week / Gemba coaching)",
        "Week 3: Refresher: [Topic based on audit findings]",
        "Week 4: New Hire Orientation / Makeup sessions",
        "",
        "POST TO:",
        "- Plant communication boards",
        "- Shift handoff logs",
        "- HR training system",
        "",
        "MINIMUM: 12 training days per quarter."
    ],
    speaker_notes="""Trainers should maintain a 90-day rolling training calendar.\n\nCoordinate with Production and HR for scheduling.""")

    # Save presentation
    output_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'SST_MES_Train-the-Trainer.pptx')
    prs.save(output_path)
    print(f"  Saved: {output_path}")

    return output_path

if __name__ == '__main__':
    print("Building SST_MES_Train-the-Trainer.pptx...")
    build_presentation()
