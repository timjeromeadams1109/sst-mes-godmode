#!/usr/bin/env python3
"""
SST Manufacturing Execution System - Creative Train-the-Trainer PPTX
People • Customers • Growth framework with Simpson Strong-Tie quotes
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

# People, Customers, Growth Colors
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

    pillars = [
        (pillar1, "PEOPLE", PEOPLE_COLOR),
        (pillar2, "CUSTOMERS", CUSTOMERS_COLOR),
        (pillar3, "GROWTH", GROWTH_COLOR),
    ]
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
    slide = add_gradient_slide(prs, "Train-the-Trainer", "Certification Program")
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
        "Great companies are built with great people. They make the company the kind of place where they want to stay and help build it.",
        "Barclay Simpson, Founder")

    # ================================================================
    # AGENDA
    # ================================================================
    add_content_slide(prs, "Program Agenda", [
        "Pre-Assessment (10 questions)",
        "##Module 1: System Overview",
        "  SST-MES Model & People-Customers-Growth Framework",
        "##Module 2: Trainer Role",
        "  Expectations, Competencies, The 3 Hats",
        "##Module 3: Facilitation",
        "  Before / During / After Standard Work",
        "##Module 4: Coaching at the Gemba",
        "  Coaching Kata, Observation, Feedback",
        "##Module 5: Training → Metrics → Actions",
        "  Connecting learning to business results",
        "##Module 6: Certification",
        "  Requirements, Rubric, Practice",
        "Post-Assessment (10 questions)"
    ], SST_ORANGE,
    notes="SAY: Welcome to the Train-the-Trainer program. Over the next two days, you'll learn how to deploy and sustain the SST Manufacturing Execution System.\n\nKEY POINTS:\n- This is a certification program with pass/fail criteria\n- You will practice facilitation with feedback\n- Upon certification, you own training deployment")

    # ================================================================
    # PRE-ASSESSMENT
    # ================================================================
    add_section_divider(prs, 0, "Pre-Assessment", "10 questions to establish your baseline")

    assessment_questions = [
        ("What does 'People, Customers, Growth' represent in SST-MES?",
         ["A) Three departments in the plant",
          "B) The three strategic pillars of our operating system",
          "C) A customer satisfaction survey",
          "D) Three types of training programs"],
         "B", "People, Customers, Growth are the three pillars that frame everything in SST-MES."),

        ("In Tiered Daily Management, which tier represents the team-level huddle?",
         ["A) Tier 4", "B) Tier 3", "C) Tier 2", "D) Tier 1"],
         "D", "Tier 1 is the front-line team meeting. Escalation flows upward from 1 to 4."),

        ("What is the primary purpose of Leader Standard Work?",
         ["A) To monitor employees for compliance",
          "B) To ensure leaders perform consistent, value-adding activities",
          "C) To reduce the need for supervisors",
          "D) To create a record for HR"],
         "B", "LSW ensures leaders are doing the right things at the right time."),

        ("The Coaching Kata uses a specific sequence. Which question comes FIRST?",
         ["A) What did you plan as your last step?",
          "B) What is your target condition?",
          "C) What is the actual condition now?",
          "D) What obstacles are you facing?"],
         "B", "The sequence: Target condition → Actual condition → Obstacles → Next step → When to see."),

        ("What is the ideal duration for a Tier 1 meeting?",
         ["A) 30-45 minutes", "B) 20-25 minutes", "C) 10-15 minutes", "D) 5 minutes"],
         "C", "Tier 1 meetings should be 10-15 minutes. Longer meetings indicate poor preparation."),

        ("When a KPI turns red, who takes the FIRST action?",
         ["A) Plant Manager", "B) Quality Manager", "C) The owner of the metric at that tier", "D) The CI team"],
         "C", "The metric owner at that tier takes first action per the reaction plan."),

        ("Which of the following is NOT a trainer responsibility?",
         ["A) Preparing the training environment",
          "B) Making decisions on behalf of the team",
          "C) Coaching at the gemba after training",
          "D) Observing and providing feedback"],
         "B", "Trainers facilitate learning; they don't make operational decisions."),

        ("What does 'Genchi Genbutsu' mean?",
         ["A) Respect for people", "B) Go and see for yourself", "C) Continuous improvement", "D) Just-in-time"],
         "B", "Genchi Genbutsu = Go to the actual place and see the actual situation."),

        ("In adult learning, which method has the HIGHEST retention rate?",
         ["A) Lecture", "B) Reading", "C) Demonstration", "D) Practice by doing"],
         "D", "Adults retain ~75% from practice vs. 5% from lecture. Design training accordingly."),

        ("A trainer notices a participant is disengaged. What is the BEST first response?",
         ["A) Call them out in front of the group",
          "B) Ignore it and continue",
          "C) Take a break and speak with them privately",
          "D) Send them back to their work area"],
         "C", "Address issues privately first. Maintain psychological safety."),
    ]

    for i, (q, opts, correct, explanation) in enumerate(assessment_questions, 1):
        add_assessment_slide(prs, i, q, opts, correct, explanation)

    # ================================================================
    # MODULE 1: SYSTEM OVERVIEW
    # ================================================================
    add_section_divider(prs, 1, "System Overview", "The SST-MES Model")

    add_quote_slide(prs,
        "We deliver innovative solutions that help people design and build safer, stronger structures.",
        "Simpson Strong-Tie Mission",
        CUSTOMERS_COLOR)

    add_three_pillar_slide(prs,
        "People • Customers • Growth",
        ["Everybody Matters", "Enable Growth", "Have Fun, Be Humble", "Develop capability", "Respect for people"],
        ["Relentless Customer Focus", "High-Quality Products", "Be The Leader", "Build trust", "Deliver solutions"],
        ["Long-Range View", "Risk-Taking Innovation", "Continuous Improvement", "Sustainable results", "Give Back"]
    )

    add_content_slide(prs, "Why SST-MES Exists", [
        "##PEOPLE Challenges",
        "  Teams working in silos by department and shift",
        "  Leaders reacting instead of managing a system",
        "##CUSTOMER Challenges",
        "  Disconnected documentation that doesn't drive action",
        "  Quality issues not caught at the source",
        "##GROWTH Challenges",
        "  Metrics reviewed but not owned or acted on",
        "  Lack of consistent communication across functions"
    ], SST_BLACK,
    notes="SAY: Let's be honest about why we're doing this. These problems are real. SST-MES is designed to solve them.\n\nKEY POINTS:\n- Read each problem slowly\n- Ask: Which of these do you see in your area?")

    add_content_slide(prs, "Target Outcomes by Week 30", [
        "##PEOPLE",
        "  Team Leaders certified and coaching standard work",
        "  Skills coverage visible across all areas",
        "##CUSTOMERS",
        "  Problems surfaced daily through visual management",
        "  Quality at the source, not inspection",
        "##GROWTH",
        "  One connected operating system",
        "  Tiered Daily Management running with discipline",
        "  PDCA driving continuous improvement"
    ], GROWTH_COLOR)

    # ================================================================
    # MODULE 2: TRAINER ROLE
    # ================================================================
    add_section_divider(prs, 2, "Trainer Role", "What you own")

    add_quote_slide(prs,
        "When people join our company, they don't come for a bus stop. This is a career. People are encouraged to grow.",
        "Barclay Simpson, Founder",
        PEOPLE_COLOR)

    add_content_slide(prs, "What Trainers Own", [
        "You are NOT external consultants",
        "You are the INTERNAL capability for SST-MES deployment",
        "",
        "##TRAINERS OWN:",
        "  Preparing and delivering training modules",
        "  Coaching at the gemba after classroom sessions",
        "  Observing behaviors and providing feedback",
        "  Identifying and escalating skill gaps",
        "  Sustaining the system through audits and retraining",
        "",
        "This is a role, not a one-time activity."
    ], PEOPLE_COLOR)

    add_three_pillar_slide(prs,
        "The 3 Hats Model",
        ["EXPERT HAT", "Used when teaching new concepts", "You have knowledge they need", "Deliver content clearly"],
        ["FACILITATOR HAT", "Used when group has experience", "Draw out their knowledge", "Manage group dynamics"],
        ["COACH HAT", "Used after initial training", "At the gemba, in real work", "Ask before telling"]
    )

    add_content_slide(prs, "Adult Learning Principles", [
        "Adults are NOT children. They learn differently.",
        "",
        "##Key Principles:",
        "  SELF-DIRECTED: They want control over their learning",
        "  EXPERIENCE-BASED: Connect new info to what they know",
        "  RELEVANCE: They need to know 'Why does this matter?'",
        "  PROBLEM-CENTERED: Learn by solving real problems",
        "  INTERNAL MOTIVATION: Recognition and respect matter",
        "",
        "Implication: Lecture alone doesn't work."
    ], SST_ORANGE)

    # ================================================================
    # MODULE 3: FACILITATION
    # ================================================================
    add_section_divider(prs, 3, "Facilitation", "Standard Work")

    add_content_slide(prs, "Before / During / After", [
        "##BEFORE: Preparation",
        "  Room, materials, mindset ready",
        "  Content reviewed, timing practiced",
        "##DURING: Delivery",
        "  Opening (10%): Hook, agenda, expectations",
        "  Core (70%): Teach, discuss, practice, check",
        "  Closing (20%): Summarize, assess, next steps",
        "##AFTER: Follow-up",
        "  Gemba observation within 1-2 weeks",
        "  Coaching and reinforcement",
        "  Track metrics linked to training"
    ], CUSTOMERS_COLOR)

    add_content_slide(prs, "Managing Difficult Participants", [
        "##THE TALKER",
        "  'Thanks, John. Let's hear from others.'",
        "##THE SILENT ONE",
        "  Direct questions, use smaller groups",
        "##THE CHALLENGER",
        "  Acknowledge, redirect, park if needed",
        "##THE DISENGAGED",
        "  Private conversation at break",
        "##RULES:",
        "  Never embarrass anyone publicly",
        "  Assume positive intent first",
        "  Use breaks strategically"
    ], SST_GRAY)

    # ================================================================
    # MODULE 4: COACHING AT THE GEMBA
    # ================================================================
    add_section_divider(prs, 4, "Coaching at the Gemba", "Where value is created")

    add_quote_slide(prs,
        "Don't become stagnant in your job, be curious... take risks. Be creative and you'll inspire yourself and others.",
        "Simpson Strong-Tie Principle #7",
        GROWTH_COLOR)

    add_content_slide(prs, "The Coaching Kata", [
        "A structured approach to developing problem-solving skills",
        "",
        "##THE 5 QUESTIONS:",
        "  1. What is the TARGET CONDITION?",
        "  2. What is the ACTUAL CONDITION now?",
        "  3. What OBSTACLES are preventing you?",
        "  4. What is your NEXT STEP? (PDCA)",
        "  5. When can we go and SEE what we learned?",
        "",
        "ASK, don't TELL.",
        "The learner figures it out with your guidance."
    ], PEOPLE_COLOR)

    add_content_slide(prs, "Gemba Walk Standard Work", [
        "##BEFORE:",
        "  Define purpose (coaching, auditing, supporting)",
        "  Review area metrics and recent issues",
        "  Bring relevant documents (LSW, audit form)",
        "##DURING:",
        "  Arrive at start of shift if possible",
        "  Observe for 5 minutes before engaging",
        "  Ask open-ended questions",
        "  Document observations (specific, behavioral)",
        "##AFTER:",
        "  Provide feedback (positive first)",
        "  Document findings and actions",
        "  Follow up on commitments"
    ], SST_ORANGE)

    # ================================================================
    # MODULE 5: TRAINING → METRICS → ACTIONS
    # ================================================================
    add_section_divider(prs, 5, "Training → Metrics → Actions", "Connecting to results")

    add_content_slide(prs, "The Training-Metrics Feedback Loop", [
        "Training should CHANGE behavior",
        "Changed behavior should IMPROVE metrics",
        "Improved metrics confirm training WORKED",
        "",
        "##THE LOOP:",
        "  1. Identify skill gap (from metrics or observation)",
        "  2. Design/deliver targeted training",
        "  3. Coach application at the gemba",
        "  4. Measure metric improvement",
        "  5. Repeat or adjust"
    ], GROWTH_COLOR)

    add_content_slide(prs, "Training Effectiveness Measurement", [
        "##LEVEL 1 (REACTION): Did they like it?",
        "  Post-training survey",
        "##LEVEL 2 (LEARNING): Did they learn?",
        "  Pre/post assessment score improvement",
        "##LEVEL 3 (BEHAVIOR): Did they apply it?",
        "  Gemba observation",
        "##LEVEL 4 (RESULTS): Did KPIs improve?",
        "  Metric trend analysis",
        "",
        "Most training stops at Level 1-2. We go to Level 4."
    ], CUSTOMERS_COLOR)

    # ================================================================
    # MODULE 6: CERTIFICATION
    # ================================================================
    add_section_divider(prs, 6, "Certification", "What it takes to pass")

    add_content_slide(prs, "Certification Requirements", [
        "##ALL 5 REQUIREMENTS MUST BE MET:",
        "",
        "1. Complete Train-the-Trainer program (2 days)",
        "2. Pass post-assessment with 80%+ score",
        "3. Successfully facilitate a practice session (observed)",
        "4. Complete 3 gemba coaching observations",
        "5. Pass the certification rubric evaluation",
        "",
        "Certification is valid for 12 months.",
        "Recertification requires active training and audits."
    ], SST_BLACK)

    add_content_slide(prs, "Observation Checklist", [
        "##DURING YOUR PRACTICE SESSION, OBSERVERS CHECK:",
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
    ], SST_ORANGE)

    # ================================================================
    # POST-ASSESSMENT
    # ================================================================
    add_section_divider(prs, 7, "Post-Assessment", "Same 10 questions")

    for i, (q, opts, correct, explanation) in enumerate(assessment_questions, 1):
        add_assessment_slide(prs, i, q, opts, correct, explanation)

    # ================================================================
    # CLOSING
    # ================================================================
    add_quote_slide(prs,
        "Support others within your community through daily acts of generosity. Maintain a positive attitude. Balance productivity with enjoyment.",
        "Simpson Strong-Tie Principles #8 & #9",
        SST_ORANGE)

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
    ], PEOPLE_COLOR)

    add_gradient_slide(prs, "Building Stronger", "People • Customers • Growth", dark=True)

    # Save
    output_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'SST_MES_Train-the-Trainer_Creative.pptx')
    prs.save(output_path)
    print(f"  Saved: {output_path}")
    return output_path

if __name__ == '__main__':
    print("Building SST_MES_Train-the-Trainer_Creative.pptx...")
    build_presentation()
