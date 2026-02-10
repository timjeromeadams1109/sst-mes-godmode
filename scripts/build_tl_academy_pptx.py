#!/usr/bin/env python3
"""
SST Manufacturing Execution System - Team Leader Academy PPTX Generator
Generates SST_MES_Team_Leader_Academy.pptx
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
SST_RED = RGBColor(0xCC, 0x00, 0x00)
SST_GREEN = RGBColor(0x00, 0x88, 0x00)

def add_title_slide(prs, title, subtitle=""):
    """Add a title slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1.5))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_ORANGE
    header.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.6), Inches(9), Inches(0.8))
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(24)
        p.font.color.rgb = SST_GRAY
        p.alignment = PP_ALIGN.CENTER

    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    notes_tf.text = f"SPEAKER NOTES:\n\nSlide: {title}"

    return slide

def add_section_header(prs, section_title, section_number=""):
    """Add a section header slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SST_ORANGE
    bg.line.fill.background()

    if section_number:
        num_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1))
        tf = num_box.text_frame
        p = tf.paragraphs[0]
        p.text = section_number
        p.font.size = Pt(72)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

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

    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_ORANGE
    header.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE

    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(9), Inches(5.5))
    tf = content_box.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        if bullet.startswith('  '):
            p.text = bullet.strip()[2:] if bullet.strip().startswith('-') else bullet.strip()
            p.level = 1
        else:
            p.text = bullet.strip('- ')
            p.level = 0

        p.font.size = Pt(18)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(10)

    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    notes_tf.text = f"SPEAKER NOTES:\n\n{speaker_notes}" if speaker_notes else f"SPEAKER NOTES:\n\nSlide: {title}"

    return slide

def add_assessment_question(prs, question_num, question_text, options, correct_answer="", speaker_notes=""):
    """Add an assessment question slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_GRAY
    header.line.fill.background()

    q_box = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.6))
    tf = q_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"Question {question_num}"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = WHITE

    question_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(9), Inches(1.5))
    tf = question_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = question_text
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = SST_BLACK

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

    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    notes_tf.text = f"CORRECT ANSWER: {correct_answer}\n\n{speaker_notes}" if correct_answer else speaker_notes

    return slide

def add_two_column_slide(prs, title, left_content, right_content, speaker_notes=""):
    """Add a two-column content slide"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = SST_ORANGE
    header.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.3), Inches(0.2), Inches(9.4), Inches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE

    left_box = slide.shapes.add_textbox(Inches(0.3), Inches(1.3), Inches(4.5), Inches(5.5))
    tf = left_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(left_content):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(16)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(6)

    right_box = slide.shapes.add_textbox(Inches(5.2), Inches(1.3), Inches(4.5), Inches(5.5))
    tf = right_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(right_content):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(16)
        p.font.color.rgb = SST_BLACK
        p.space_after = Pt(6)

    divider = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.9), Inches(1.3), Inches(0.02), Inches(5.5))
    divider.fill.solid()
    divider.fill.fore_color.rgb = SST_LIGHT_GRAY
    divider.line.fill.background()

    notes_slide = slide.notes_slide
    notes_tf = notes_slide.notes_text_frame
    notes_tf.text = f"SPEAKER NOTES:\n\n{speaker_notes}" if speaker_notes else "SPEAKER NOTES:\n\n[Add guidance]"

    return slide

def build_presentation():
    """Build the complete Team Leader Academy presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # ============================================================
    # COVER SLIDE
    # ============================================================
    slide = add_title_slide(prs,
        "SST Team Leader Academy",
        "Building Owners of Daily Execution")

    info_box = prs.slides[0].shapes.add_textbox(Inches(0.5), Inches(4), Inches(9), Inches(2.5))
    tf = info_box.text_frame
    tf.word_wrap = True

    details = [
        "Simpson Strong-Tie | Riverside, CA",
        "",
        "SST Manufacturing Execution System",
        "Version 1.0 | February 2026"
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
    add_content_slide(prs, "Academy Agenda", [
        "Pre-Assessment (8 questions)",
        "Module 1: Team Leader Role Clarity",
        "Module 2: Leader Standard Work",
        "Module 3: Tier 1 Meeting Standard",
        "Module 4: Escalation Rules",
        "Module 5: Safety — JBOs & Good Catches",
        "Module 6: Quality — First Piece & NCRs",
        "Module 7: Flow Basics",
        "Module 8: Jidoka & Andon",
        "Module 9: A3 & 5-Why Problem Solving",
        "Module 10: SMED Basics",
        "Module 11: TPM & Autonomous Maintenance",
        "Post-Assessment (8 questions)"
    ],
    speaker_notes="""SAY: "Welcome to the Team Leader Academy. Over the next day, you'll learn how to own daily execution in your area."

KEY POINTS:
- This is a certification program
- Upon completion, you'll run Tier 1 meetings
- You'll be the first responder to problems

TIME: 3 minutes

TRANSITION: "Let's start with a baseline assessment." """)

    # ============================================================
    # PRE-ASSESSMENT INSTRUCTIONS
    # ============================================================
    add_content_slide(prs, "Pre-Assessment Instructions", [
        "Purpose: Establish your baseline knowledge",
        "8 multiple-choice questions",
        "Answer based on what you know NOW",
        "No penalty for wrong answers",
        "Time limit: 8 minutes"
    ],
    speaker_notes="""SAY: "Let's see where everyone is starting. This is not a test — it's a baseline."

TIME: 2 minutes for instructions, 8 minutes for assessment""")

    # ============================================================
    # PRE-ASSESSMENT QUESTIONS (8)
    # ============================================================
    pre_assessment_questions = [
        ("What is the PRIMARY role of a Team Leader in SST-MES?",
         ["A) To supervise operators and assign tasks",
          "B) To own daily execution and facilitate Tier 1 meetings",
          "C) To handle HR issues and discipline",
          "D) To make production scheduling decisions"],
         "B",
         "Team Leaders own execution and facilitate, but don't supervise or discipline."),

        ("How long should a Tier 1 meeting last?",
         ["A) 30-45 minutes",
          "B) 20-25 minutes",
          "C) 10-15 minutes",
          "D) 5 minutes or less"],
         "C",
         "10-15 minutes is the standard. Longer meetings indicate poor preparation."),

        ("When should you escalate an issue to Tier 2?",
         ["A) Immediately for all problems",
          "B) When you cannot resolve it at Tier 1",
          "C) Only at the end of the shift",
          "D) Never — Team Leaders handle everything"],
         "B",
         "Escalate when you lack authority, resources, or time to resolve at Tier 1."),

        ("What is the purpose of First Piece Inspection?",
         ["A) To check quality at the end of a run",
          "B) To verify setup before full production",
          "C) To satisfy customer requirements",
          "D) To document production for the Quality department"],
         "B",
         "FPI prevents producing defects by verifying setup before running."),

        ("What does 'Andon' mean in the SST-MES context?",
         ["A) A type of equipment",
          "B) A signal to stop and get help",
          "C) A quality inspection method",
          "D) A production scheduling system"],
         "B",
         "Andon is a signal system to surface problems and get immediate support."),

        ("In 5-Why analysis, how do you know when to stop asking 'Why'?",
         ["A) After exactly 5 questions",
          "B) When you reach a cause you can control",
          "C) When the supervisor tells you to stop",
          "D) After 2-3 questions"],
         "B",
         "Stop when you reach a root cause you can take action on."),

        ("What is the difference between Internal and External setup time?",
         ["A) Internal is inside the plant, External is outside",
          "B) Internal requires machine stopped, External can happen while running",
          "C) Internal is documented, External is informal",
          "D) There is no difference"],
         "B",
         "Key SMED concept: convert Internal to External to reduce changeover time."),

        ("What is Autonomous Maintenance?",
         ["A) Maintenance done by robots",
          "B) Operator-performed cleaning, inspection, and basic maintenance",
          "C) Maintenance done without supervision",
          "D) Self-healing equipment"],
         "B",
         "AM is operator-driven care of equipment: Clean, Inspect, Lubricate."),
    ]

    for i, (question, options, correct, notes) in enumerate(pre_assessment_questions, 1):
        add_assessment_question(prs, i, question, options, correct,
            f"EXPLANATION: {notes}")

    # ============================================================
    # MODULE 1: TEAM LEADER ROLE CLARITY
    # ============================================================
    add_section_header(prs, "Team Leader Role Clarity", "MODULE 1")

    add_content_slide(prs, "What a Team Leader Owns", [
        "YOU OWN:",
        "- Daily execution in your area (not strategy)",
        "- Tier 1 meeting facilitation",
        "- First response to abnormalities",
        "- Standard work verification",
        "- Escalation when needed",
        "- Communication across shifts",
        "",
        "YOU DO NOT OWN:",
        "- Hiring/firing/discipline (that's Supervisor)",
        "- Capital equipment decisions (that's Manager)",
        "- Production scheduling (that's Planning)"
    ],
    speaker_notes="""SAY: "Let's be crystal clear about what you own and what you don't."

KEY POINTS:
- Ownership means accountability
- Know your boundaries
- Don't overreach, don't under-deliver

DISCUSSION: "What do you think you own today? Let's compare."

TIME: 10 minutes""")

    add_two_column_slide(prs,
        "Team Leader vs. Supervisor",
        [
            "TEAM LEADER:",
            "• Hourly position",
            "• Member of the bargaining unit",
            "• Facilitates, doesn't direct",
            "• First responder to problems",
            "• Runs Tier 1 meetings",
            "• Coaches standard work",
            "• No disciplinary authority",
            "• Reports to Supervisor"
        ],
        [
            "SUPERVISOR:",
            "• Salaried position",
            "• Management representative",
            "• Directs and assigns",
            "• Escalation point from Tier 1",
            "• Runs Tier 2 meetings",
            "• Handles personnel issues",
            "• Has disciplinary authority",
            "• Reports to Manager"
        ],
        speaker_notes="""SAY: "The line between Team Leader and Supervisor is clear. Don't cross it."

KEY POINTS:
- Team Leader = peer leader with specific responsibilities
- Supervisor = management role with personnel authority

UNION NOTE: In a union environment, this distinction is especially important.

TIME: 8 minutes""")

    add_content_slide(prs, "The 5 Team Leader Behaviors", [
        "1. BE PRESENT: At the gemba, visible, available",
        "2. BE PREPARED: Know the plan, have the information",
        "3. BE OBSERVANT: Watch for abnormalities, don't ignore",
        "4. BE RESPONSIVE: Act on problems, don't defer",
        "5. BE CONSISTENT: Same standard, every shift, every day",
        "",
        "These are behaviors, not activities.",
        "They define WHO you are, not just WHAT you do."
    ],
    speaker_notes="""SAY: "These five behaviors are non-negotiable. They define what a Team Leader looks like."

KEY POINTS:
- Behaviors are observable
- Ask yourself: Am I doing this?

SELF-ASSESSMENT: Rate yourself 1-5 on each behavior.

TIME: 10 minutes""")

    add_content_slide(prs, "Team Leader Authority & Accountability", [
        "AUTHORITY (What you CAN do):",
        "- Stop production for safety",
        "- Stop production for quality",
        "- Call Andon for help",
        "- Assign tasks within your team",
        "- Conduct training on standard work",
        "",
        "ACCOUNTABILITY (What you MUST do):",
        "- Run Tier 1 meeting daily",
        "- Verify first piece inspection",
        "- Log and escalate abnormalities",
        "- Complete Leader Standard Work",
        "- Hand off to next shift completely"
    ],
    speaker_notes="""SAY: "Authority and accountability go together. You can't have one without the other."

KEY POINTS:
- Authority to stop for safety/quality is absolute
- Accountability is documented and auditable

QUESTION: "What happens if you DON'T do these things?"

TIME: 8 minutes""")

    add_content_slide(prs, "Your Daily Rhythm", [
        "SHIFT START (First 30 min):",
        "- Get handoff from previous shift",
        "- Walk the area, check for abnormalities",
        "- Review production schedule",
        "- Facilitate Tier 1 meeting",
        "",
        "DURING SHIFT:",
        "- Hourly checks on production, quality, safety",
        "- Respond to Andons",
        "- Coach and verify standard work",
        "",
        "SHIFT END (Last 30 min):",
        "- Update boards",
        "- Prepare handoff notes",
        "- Communicate to next Team Leader"
    ],
    speaker_notes="""SAY: "This is your rhythm. It's not optional. It's Leader Standard Work."

KEY POINTS:
- First 30 min sets the shift up for success
- Hourly checks catch problems early
- Last 30 min enables the next shift

TIME: 10 minutes

TRANSITION: "Let's dive deeper into Leader Standard Work." """)

    # ============================================================
    # MODULE 2: LEADER STANDARD WORK
    # ============================================================
    add_section_header(prs, "Leader Standard Work", "MODULE 2")

    add_content_slide(prs, "What is Leader Standard Work?", [
        "A documented routine that ensures consistent leader behaviors",
        "",
        "PURPOSE:",
        "- Ensures critical activities happen every shift",
        "- Makes abnormalities visible",
        "- Creates predictability for the team",
        "- Enables coaching and auditing",
        "",
        "NOT A CHECKLIST:",
        "LSW is not just 'check the box'",
        "It defines the standard for WHAT you do and WHEN"
    ],
    speaker_notes="""SAY: "Leader Standard Work is the backbone of SST-MES. Without it, we have chaos."

KEY POINTS:
- Documented = can be audited
- Consistent = every shift, every day
- Visible = posted for all to see

SHOW: Example LSW template from workbook.

TIME: 8 minutes""")

    add_content_slide(prs, "LSW Template Walkthrough", [
        "THE TEMPLATE INCLUDES:",
        "- Time blocks (30 min / 1 hour increments)",
        "- Activity description",
        "- Location (where you do it)",
        "- Duration (how long it takes)",
        "- Frequency (hourly, daily, weekly)",
        "- Completion check-off",
        "",
        "THE LSW IS:",
        "- Posted at your workstation",
        "- Completed in real-time (not at end of shift)",
        "- Audited by Supervisor weekly"
    ],
    speaker_notes="""SAY: "Let me walk you through the template you'll use every day."

KEY POINTS:
- Review each column
- Emphasize real-time completion
- Explain audit process

EXERCISE: Fill out your first LSW based on today's content.

TIME: 12 minutes""")

    add_two_column_slide(prs,
        "Shift Start Standard Work",
        [
            "FIRST 30 MINUTES:",
            "",
            "1. Clock in, go to area (not breakroom)",
            "2. Get handoff from previous TL",
            "3. Review handoff notes",
            "4. Walk the area:",
            "   - Safety hazards?",
            "   - Equipment running?",
            "   - Material available?",
            "5. Check schedule for the shift",
            "6. Prepare for Tier 1 meeting"
        ],
        [
            "HANDOFF INCLUDES:",
            "",
            "• Production status (ahead/behind)",
            "• Quality issues (any NCRs?)",
            "• Equipment issues (downtime?)",
            "• Personnel (attendance, skills)",
            "• Open escalations",
            "• Safety concerns",
            "",
            "NEVER skip the handoff."
        ],
        speaker_notes="""SAY: "The first 30 minutes sets the tone. Do it right every time."

KEY POINTS:
- Go directly to the floor
- Handoff is non-negotiable
- Know the status before Tier 1

TIME: 10 minutes""")

    add_content_slide(prs, "Hourly Checks Standard Work", [
        "EVERY HOUR, CHECK:",
        "- Production vs. target (on track?)",
        "- Quality (any defects, NCRs?)",
        "- Equipment (any alarms, downtime?)",
        "- Material (enough for next hour?)",
        "- People (everyone present, working?)",
        "",
        "IF ABNORMALITY:",
        "- Investigate immediately",
        "- Take corrective action if within authority",
        "- Escalate if needed",
        "- Log it on the board",
        "",
        "HOURLY CHECKS TAKE 3-5 MINUTES"
    ],
    speaker_notes="""SAY: "Hourly checks are your early warning system. Don't skip them."

KEY POINTS:
- Quick visual check
- Act on abnormalities immediately
- Document everything

GEMBA: Practice an hourly check in a simulated area.

TIME: 10 minutes""")

    add_content_slide(prs, "Shift End Standard Work", [
        "LAST 30 MINUTES:",
        "",
        "1. Update Tier 1 board (final numbers)",
        "2. Close out any open issues or escalations",
        "3. Prepare handoff notes",
        "4. Walk the area one final time",
        "5. Brief incoming Team Leader",
        "6. Complete your LSW for the shift",
        "",
        "NEVER leave without a handoff.",
        "The next Team Leader should be set up for success."
    ],
    speaker_notes="""SAY: "End of shift is not 'clock out and go'. It's a process."

KEY POINTS:
- Update boards before handoff
- Written notes + verbal briefing
- Leave the area ready for the next shift

TIME: 8 minutes""")

    add_content_slide(prs, "Handoff Standard Work", [
        "THE HANDOFF LOG INCLUDES:",
        "- Production: Scheduled vs. Actual, variance",
        "- Quality: NCRs, FPI issues, escapes",
        "- Equipment: Downtime, Andon calls, pending work orders",
        "- People: Absences, skill coverage, training notes",
        "- Open Issues: What's still in progress?",
        "- Next Shift Focus: What needs attention?",
        "",
        "VERBAL BRIEFING:",
        "- Walk the board together",
        "- Point out anything unusual",
        "- Answer questions",
        "",
        "SIGN THE LOG. Both Team Leaders."
    ],
    speaker_notes="""SAY: "The handoff log is a legal document. Treat it that way."

KEY POINTS:
- Written + verbal
- Both parties sign
- Keeps continuity across shifts

SHOW: Example handoff log.

TIME: 10 minutes""")

    # ============================================================
    # MODULE 3: TIER 1 MEETING STANDARD
    # ============================================================
    add_section_header(prs, "Tier 1 Meeting Standard", "MODULE 3")

    add_content_slide(prs, "The 10-15 Minute Huddle", [
        "PURPOSE:",
        "- Align the team on SQDCPE status",
        "- Surface problems quickly",
        "- Assign ownership to issues",
        "- Escalate what can't be solved here",
        "",
        "FORMAT:",
        "- Stand-up meeting (no chairs)",
        "- At the Tier 1 board",
        "- Same time every shift",
        "- Same sequence every day",
        "",
        "WHO ATTENDS: All team members, support if needed"
    ],
    speaker_notes="""SAY: "Tier 1 is the heartbeat of SST-MES. It's where problems surface."

KEY POINTS:
- Stand up = keep it short
- At the board = visual
- Same time = routine

TIME: 8 minutes""")

    add_content_slide(prs, "Tier 1 Board Layout", [
        "BOARD SECTIONS (Left to Right):",
        "S — Safety: Good Catches, JBOs, Safety Topic",
        "Q — Quality: FPI status, NCRs, Escapes",
        "D — Delivery: Hourly targets, Downtime",
        "C — Cost: Scrap, OT",
        "P — People: Attendance, Training due",
        "E — Environment: Waste, Recycling",
        "",
        "ACTION TRACKER:",
        "- Issue | Owner | Due Date | Status",
        "",
        "UPDATE DAILY. Stale boards = no trust."
    ],
    speaker_notes="""SAY: "The board tells the story. If it's not on the board, it didn't happen."

KEY POINTS:
- SQDCPE sequence is mandatory
- Action tracker closes the loop
- Board must be current (within 24 hours)

SHOW: Example board photo.

TIME: 10 minutes""")

    add_content_slide(prs, "Tier 1 Meeting Script", [
        "MINUTE 0-1: OPENING",
        "'Good morning. Let's review our SQDCPE status.'",
        "",
        "MINUTE 1-3: SAFETY",
        "'Any safety concerns? Good Catches? JBO status?'",
        "",
        "MINUTE 3-5: QUALITY",
        "'FPI status? NCRs? Any quality escapes?'",
        "",
        "MINUTE 5-7: DELIVERY",
        "'How did we do vs. target? Any downtime?'",
        "",
        "MINUTE 7-9: COST/PEOPLE/ENVIRONMENT",
        "'Scrap? Attendance? Any environmental issues?'",
        "",
        "MINUTE 9-12: ACTION REVIEW",
        "'Open items from yesterday? New items today?'",
        "",
        "MINUTE 12-15: ESCALATION & CLOSE",
        "'What needs to go to Tier 2? Thanks, let's execute.'"
    ],
    speaker_notes="""SAY: "This is your script. Practice it until it's natural."

KEY POINTS:
- Timing is tight — stay focused
- Questions, not lectures
- End with clear escalations

ROLE PLAY: Practice facilitating a Tier 1 meeting.

TIME: 15 minutes""")

    add_content_slide(prs, "What Good Looks Like — Tier 1", [
        "GOOD TIER 1 MEETING:",
        "- Starts on time, ends on time",
        "- All team members participate",
        "- Data is current and accurate",
        "- Problems are surfaced, not hidden",
        "- Actions have owners and due dates",
        "- Escalations are clear",
        "",
        "BAD TIER 1 MEETING:",
        "- Starts late, runs long",
        "- Team Leader talks the whole time",
        "- Data is old or missing",
        "- Problems are ignored or blamed",
        "- Actions are vague",
        "- Nothing escalates (or everything does)"
    ],
    speaker_notes="""SAY: "You'll know a good Tier 1 when you see it. Here's what to look for."

KEY POINTS:
- Time discipline is critical
- Participation from all
- Clarity on next steps

OBSERVATION: Watch a video of good vs. bad Tier 1.

TIME: 10 minutes""")

    add_content_slide(prs, "Common Tier 1 Failures", [
        "FAILURE 1: 'We don't have time'",
        "  → You don't have time NOT to. Skipping Tier 1 creates chaos.",
        "",
        "FAILURE 2: 'Nobody talks except me'",
        "  → Ask direct questions. Call on people by name.",
        "",
        "FAILURE 3: 'The board is never updated'",
        "  → Update it hourly. Make it a habit.",
        "",
        "FAILURE 4: 'We talk about the same problem every day'",
        "  → Escalate it or solve it. Don't let it rot.",
        "",
        "FAILURE 5: 'Support functions never show up'",
        "  → Escalate to Tier 2. Document the gap."
    ],
    speaker_notes="""SAY: "Let's be honest about what goes wrong. If you see these patterns, fix them."

KEY POINTS:
- Each failure has a countermeasure
- Don't accept dysfunction

DISCUSSION: "Which of these have you seen? What happened?"

TIME: 10 minutes""")

    # ============================================================
    # MODULE 4: ESCALATION RULES
    # ============================================================
    add_section_header(prs, "Escalation Rules", "MODULE 4")

    add_content_slide(prs, "What, When, How to Escalate", [
        "WHAT TO ESCALATE:",
        "- Issues you can't resolve with your authority",
        "- Issues requiring resources you don't control",
        "- Issues affecting other areas",
        "- Safety issues requiring investigation",
        "",
        "WHEN TO ESCALATE:",
        "- Immediately for safety",
        "- At Tier 1 meeting for most issues",
        "- Within 1 hour if waiting risks the shift",
        "",
        "HOW TO ESCALATE:",
        "- State the problem clearly",
        "- Say what you've already tried",
        "- Request specific help"
    ],
    speaker_notes="""SAY: "Escalation is not weakness. It's how the system works."

KEY POINTS:
- Know your limits
- Escalate early for safety
- Be specific in your request

TIME: 10 minutes""")

    add_content_slide(prs, "Escalation Decision Tree", [
        "ASK YOURSELF:",
        "",
        "1. Can I resolve this with my authority? → YES → Act now",
        "                                        → NO → Go to 2",
        "",
        "2. Is this a safety issue? → YES → STOP. Escalate immediately.",
        "                          → NO → Go to 3",
        "",
        "3. Does this affect production in the next hour?",
        "   → YES → Escalate now, don't wait for Tier 2",
        "   → NO → Add to Tier 1 board, escalate at meeting",
        "",
        "4. Does this require another department?",
        "   → YES → Escalate to Tier 2 for cross-functional action",
        "   → NO → Resolve within your team"
    ],
    speaker_notes="""SAY: "Use this decision tree. It will become second nature."

KEY POINTS:
- Safety = immediate
- Production impact = urgent
- Cross-functional = needs Tier 2

PRACTICE: Walk through scenarios using this tree.

TIME: 12 minutes""")

    add_content_slide(prs, "What to Escalate vs. Own", [
        "ESCALATE TO TIER 2:",
        "- Equipment requiring Maintenance work order",
        "- Quality issue requiring engineering investigation",
        "- Material shortage requiring Purchasing action",
        "- Repeat problem that hasn't been fixed",
        "- Personnel issue requiring Supervisor involvement",
        "",
        "OWN AT TIER 1:",
        "- Minor equipment adjustments",
        "- Operator training gaps (you can coach)",
        "- Material staging within your area",
        "- First-time occurrences (try to solve first)"
    ],
    speaker_notes="""SAY: "The goal is to solve as much as you can at Tier 1. Escalate the rest."

KEY POINTS:
- Ownership builds capability
- Escalation gets help when needed
- Don't bounce problems back and forth

TIME: 8 minutes""")

    add_content_slide(prs, "Escalation Communication Standard", [
        "WHEN YOU ESCALATE, SAY:",
        "",
        "'[Supervisor Name], I have [issue type] that I need to escalate.'",
        "",
        "'The problem is: [Specific description]'",
        "",
        "'I've already tried: [What you did]'",
        "",
        "'I need: [Specific help required]'",
        "",
        "'If this isn't resolved by [time], we will [impact].'",
        "",
        "BE SPECIFIC. Be calm. Be factual."
    ],
    speaker_notes="""SAY: "This is the escalation script. Use it."

KEY POINTS:
- Structure your escalation
- State what you've tried
- Be clear on urgency

ROLE PLAY: Practice escalating a scenario.

TIME: 10 minutes""")

    add_content_slide(prs, "Following Up on Escalations", [
        "ESCALATION DOESN'T END WHEN YOU HAND IT OFF",
        "",
        "YOUR RESPONSIBILITY:",
        "- Track it on the Tier 1 board",
        "- Ask for updates at Tier 2",
        "- Communicate status to your team",
        "- Verify when it's closed",
        "",
        "IF IT'S NOT GETTING RESOLVED:",
        "- Re-escalate with urgency",
        "- Document the delay",
        "- Escalate the escalation if needed",
        "",
        "Don't let problems fall into a black hole."
    ],
    speaker_notes="""SAY: "You own the follow-up until the issue is closed."

KEY POINTS:
- Track on the board
- Don't assume it's being worked
- Re-escalate if stuck

TIME: 8 minutes""")

    # ============================================================
    # MODULE 5: SAFETY
    # ============================================================
    add_section_header(prs, "Safety — Your #1 Accountability", "MODULE 5")

    add_content_slide(prs, "Safety First Mindset", [
        "SAFETY IS NOT A PRIORITY. It's a VALUE.",
        "",
        "Priorities change. Values don't.",
        "",
        "AS A TEAM LEADER:",
        "- You have AUTHORITY to stop work for safety",
        "- You have ACCOUNTABILITY to report hazards",
        "- You have RESPONSIBILITY to coach safe behaviors",
        "",
        "NO PRODUCTION TARGET justifies an injury.",
        "If you see something unsafe, STOP IT."
    ],
    speaker_notes="""SAY: "Safety is not something we balance against production. It's absolute."

KEY POINTS:
- Stop-work authority is real
- Use it when needed
- No one will fault you for stopping for safety

TIME: 8 minutes""")

    add_content_slide(prs, "Job Breakdown Observations (JBOs)", [
        "WHAT IS A JBO?",
        "- A structured observation of an operator performing a task",
        "- Compares actual work to standard work",
        "- Identifies deviations and coaching opportunities",
        "",
        "YOUR JBO RESPONSIBILITY:",
        "- Conduct X JBOs per week (per your LSW)",
        "- Document observations",
        "- Coach immediately on safety deviations",
        "- Report findings to Supervisor",
        "",
        "JBOs are not punishment. They are coaching."
    ],
    speaker_notes="""SAY: "JBOs are how we verify that standard work is being followed."

KEY POINTS:
- Observe, don't interrogate
- Coach on the spot
- Document for trends

SHOW: JBO form from workbook.

TIME: 10 minutes""")

    add_content_slide(prs, "Good Catch Program", [
        "WHAT IS A GOOD CATCH?",
        "A near-miss or hazard identified before it caused harm",
        "",
        "EXAMPLES:",
        "- Oil on the floor that could cause a slip",
        "- Guard not properly secured",
        "- Forklift without horn working",
        "- Sharp edge on material",
        "",
        "YOUR ROLE:",
        "- Encourage team to report Good Catches",
        "- Recognize and thank reporters",
        "- Log on Tier 1 board and investigate",
        "- Escalate if immediate action needed",
        "",
        "TARGET: 3+ Good Catches per week per team"
    ],
    speaker_notes="""SAY: "Good Catches are leading indicators. They prevent injuries."

KEY POINTS:
- Reporting is positive, not punitive
- Recognize and thank
- Log every one

DISCUSSION: "What Good Catches have you seen this week?"

TIME: 10 minutes""")

    add_content_slide(prs, "Safety Escalation Protocol", [
        "IMMEDIATE ESCALATION FOR:",
        "- Any injury (even minor)",
        "- Any near-miss that could have caused serious harm",
        "- Equipment operating unsafely",
        "- Missing guards or safety devices",
        "- Hazardous material spill",
        "",
        "YOUR RESPONSE:",
        "1. STOP the work/equipment",
        "2. SECURE the area",
        "3. GET HELP (first aid, Supervisor)",
        "4. REPORT (document what happened)",
        "5. DON'T RESTART until safe",
        "",
        "You have full authority to stop for safety."
    ],
    speaker_notes="""SAY: "When safety is at risk, you stop. No questions."

KEY POINTS:
- Stop, Secure, Get Help, Report
- Don't restart until it's safe
- Document everything

TIME: 10 minutes""")

    add_content_slide(prs, "Safety Leading Indicators", [
        "LEADING INDICATORS (Predict future performance):",
        "- Good Catches reported",
        "- JBOs completed",
        "- Training completion %",
        "- Audit scores",
        "",
        "LAGGING INDICATORS (Measure past performance):",
        "- Recordable injuries",
        "- Lost time injuries",
        "- Days since last injury",
        "",
        "FOCUS ON LEADING INDICATORS.",
        "By the time lagging indicators move, someone got hurt."
    ],
    speaker_notes="""SAY: "We measure leading indicators because we can act on them."

KEY POINTS:
- Good Catches = leading
- Injuries = lagging
- Drive the leading, the lagging will follow

TIME: 8 minutes""")

    # ============================================================
    # MODULE 6: QUALITY
    # ============================================================
    add_section_header(prs, "Quality — Building It In", "MODULE 6")

    add_content_slide(prs, "Quality at the Source", [
        "PRINCIPLE: Build quality in, don't inspect it in",
        "",
        "WHAT THIS MEANS:",
        "- Operators are responsible for the quality of their work",
        "- Defects are caught where they're created",
        "- We don't pass bad parts to the next station",
        "",
        "YOUR ROLE:",
        "- Verify First Piece Inspection is done",
        "- Respond to quality Andons",
        "- Coach operators on quality standards",
        "- Escalate repeat quality issues"
    ],
    speaker_notes="""SAY: "Quality is not the Quality department's job alone. It's everyone's job."

KEY POINTS:
- Quality at the source = operator ownership
- Inspect at the point of creation
- Don't pass defects downstream

TIME: 8 minutes""")

    add_content_slide(prs, "First Piece Inspection", [
        "WHAT IS FPI?",
        "Inspection of the first piece after setup or changeover",
        "",
        "PURPOSE:",
        "- Verify setup is correct BEFORE full production",
        "- Catch problems when they're cheap to fix",
        "- Create documentation trail",
        "",
        "YOUR ROLE:",
        "- Ensure operator completes FPI before running",
        "- Sign off on FPI log",
        "- STOP production if FPI fails",
        "- Escalate if FPI cannot be passed after adjustment"
    ],
    speaker_notes="""SAY: "First Piece is your insurance policy. Never skip it."

KEY POINTS:
- FPI before production
- Sign-off required
- Stop if it fails

SHOW: FPI log example.

TIME: 10 minutes""")

    add_content_slide(prs, "NCR Process", [
        "NCR = Non-Conformance Report",
        "",
        "WHEN TO WRITE AN NCR:",
        "- Product doesn't meet specification",
        "- Process deviation occurred",
        "- Material doesn't meet requirements",
        "",
        "YOUR ROLE:",
        "- Ensure NCR is written (operator or you)",
        "- Segregate non-conforming material",
        "- Mark/tag the material clearly",
        "- Escalate to Quality for disposition",
        "- Log on Tier 1 board",
        "",
        "NEVER ship suspect material."
    ],
    speaker_notes="""SAY: "NCRs are how we document and contain quality problems."

KEY POINTS:
- Segregate immediately
- Mark clearly (red tag)
- Escalate for disposition

SHOW: NCR form.

TIME: 10 minutes""")

    add_content_slide(prs, "Quality Escapes", [
        "ESCAPE: A defect that leaves your area without being caught",
        "",
        "WHY ESCAPES MATTER:",
        "- More expensive to fix downstream",
        "- Can reach the customer",
        "- Indicates a detection gap",
        "",
        "WHEN AN ESCAPE OCCURS:",
        "- CONTAIN: Find and segregate all suspect material",
        "- NOTIFY: Tell downstream immediately",
        "- INVESTIGATE: Why didn't we catch it?",
        "- COUNTERMEASURE: Prevent recurrence",
        "",
        "ESCAPES ARE A BIG DEAL. Treat them that way."
    ],
    speaker_notes="""SAY: "An escape means our system failed. We have to fix it."

KEY POINTS:
- Contain first
- Notify downstream
- Investigate root cause

TIME: 10 minutes""")

    add_content_slide(prs, "Quality Escalation Protocol", [
        "ESCALATE QUALITY ISSUES WHEN:",
        "- FPI fails twice",
        "- NCR requires engineering review",
        "- Escape occurs",
        "- SPC chart shows out-of-control",
        "- Customer complaint related to your area",
        "",
        "YOUR ESCALATION:",
        "- 'We have a quality issue in [area] affecting [product]'",
        "- 'The defect is [description]'",
        "- 'We've contained [X] pieces'",
        "- 'We need [Quality support / Engineering review]'"
    ],
    speaker_notes="""SAY: "Quality escalation follows the same format. Be specific."

KEY POINTS:
- State the problem
- Describe containment
- Request specific help

TIME: 8 minutes""")

    # ============================================================
    # MODULE 7: FLOW BASICS
    # ============================================================
    add_section_header(prs, "Flow Basics", "MODULE 7")

    add_content_slide(prs, "Batch vs. Flow", [
        "BATCH: Make a lot, move a lot",
        "FLOW: Make one, move one",
        "",
        "BATCH THINKING:",
        "- 'We save time running big batches'",
        "- 'It's more efficient to do all the setups at once'",
        "- 'We need the buffer in case something goes wrong'",
        "",
        "FLOW THINKING:",
        "- 'Small batches surface problems faster'",
        "- 'More frequent setups = better responsiveness'",
        "- 'Buffers hide problems, they don't solve them'"
    ],
    speaker_notes="""SAY: "This is a mindset shift. Batch thinking is intuitive but often wrong."

KEY POINTS:
- Batch feels efficient but hides waste
- Flow exposes problems
- Our goal is smaller batches over time

TIME: 10 minutes""")

    add_content_slide(prs, "Why Batch Thinking Hurts", [
        "HIDDEN COSTS OF BATCHING:",
        "",
        "1. WIP inventory (cash on the floor)",
        "2. Longer lead times (customer waits)",
        "3. Quality issues amplified (find late, fix many)",
        "4. Space for storage",
        "5. Handling damage",
        "6. Harder to schedule",
        "",
        "ANALOGY:",
        "Would you rather find a defect after 1 piece or 1,000?"
    ],
    speaker_notes="""SAY: "Batching has costs we don't see. Let's make them visible."

KEY POINTS:
- WIP = hidden money
- Lead time = customer pain
- Quality multiplies with batch size

EXERCISE: Calculate WIP cost in your area.

TIME: 10 minutes""")

    add_content_slide(prs, "One-Piece Flow Concept", [
        "IDEAL STATE: Make one piece, move one piece",
        "",
        "WHY ONE-PIECE FLOW?",
        "- Shortest lead time",
        "- Immediate feedback on quality",
        "- Minimum WIP",
        "- Balanced workload",
        "",
        "WE MAY NOT GET THERE, BUT:",
        "Smaller batches are always better than bigger ones.",
        "Every reduction in batch size is an improvement."
    ],
    speaker_notes="""SAY: "One-piece flow is the ideal. We move toward it incrementally."

KEY POINTS:
- Perfect = one-piece
- Progress = smaller batches
- Don't let perfect be the enemy of better

TIME: 8 minutes""")

    add_content_slide(prs, "Identifying Bottlenecks", [
        "BOTTLENECK: The resource that limits total system output",
        "",
        "HOW TO SPOT IT:",
        "- WIP piles up in front of it",
        "- It's always running (or should be)",
        "- Downstream is starving",
        "- Upstream is waiting",
        "",
        "YOUR ROLE:",
        "- Know where the bottleneck is in your area",
        "- Protect it (don't let it stop)",
        "- Escalate bottleneck issues immediately"
    ],
    speaker_notes="""SAY: "Know your bottleneck. Protect it. An hour lost there is gone forever."

KEY POINTS:
- Bottleneck = constraint
- Protect it relentlessly
- All other resources serve the bottleneck

QUESTION: "What's the bottleneck in your area?"

TIME: 10 minutes""")

    add_content_slide(prs, "Managing WIP", [
        "WIP = Work In Process",
        "",
        "WHY LIMIT WIP?",
        "- Less WIP = shorter lead time",
        "- Less WIP = visible problems",
        "- Less WIP = lower inventory cost",
        "",
        "HOW TO CONTROL WIP:",
        "- Visual limits (floor markings, lane sizes)",
        "- Stop starting, start finishing",
        "- Match input to output rate",
        "",
        "RULE: If WIP is over the limit, stop starting more."
    ],
    speaker_notes="""SAY: "Controlling WIP is a discipline. It feels uncomfortable at first."

KEY POINTS:
- WIP limits are visual
- Stop input when limit reached
- Finishing > starting

TIME: 8 minutes""")

    # ============================================================
    # MODULE 8: JIDOKA & ANDON
    # ============================================================
    add_section_header(prs, "Jidoka & Andon", "MODULE 8")

    add_content_slide(prs, "Jidoka — Autonomation", [
        "JIDOKA: Automation with a human touch",
        "",
        "PRINCIPLE: Machines/processes that detect abnormalities",
        "and stop automatically",
        "",
        "WHY JIDOKA?",
        "- Defects don't continue",
        "- Problems are surfaced immediately",
        "- Operators aren't just watchers",
        "",
        "EXAMPLES AT SST:",
        "- Press sensors that stop on misload",
        "- Welders with fault detection",
        "- Poka-yoke fixtures that prevent wrong assembly"
    ],
    speaker_notes="""SAY: "Jidoka means we don't depend on humans alone to catch defects."

KEY POINTS:
- Built-in detection
- Automatic stop
- Human response

DISCUSSION: "What Jidoka examples do you have in your area?"

TIME: 10 minutes""")

    add_content_slide(prs, "Andon System", [
        "ANDON: A signal to call for help",
        "",
        "TYPES OF ANDON:",
        "- SAFETY (Red): Immediate stop, emergency",
        "- QUALITY (Yellow): Defect detected, need support",
        "- EQUIPMENT (Blue): Machine issue, need Maintenance",
        "- MATERIAL (White): Running low, need replenishment",
        "",
        "THE ANDON IS NOT WEAKNESS:",
        "It's how we get problems solved fast.",
        "A culture that hides problems is a culture that fails."
    ],
    speaker_notes="""SAY: "Andon is how we ask for help. Use it."

KEY POINTS:
- Color codes matter
- Calling Andon is good, not bad
- Hidden problems are the real threat

TIME: 10 minutes""")

    add_content_slide(prs, "Andon Response Standard", [
        "WHEN ANDON IS CALLED:",
        "",
        "1. ACKNOWLEDGE: Go to the station immediately",
        "2. ASSESS: What's the problem?",
        "3. ACT: Can you fix it in 2 minutes?",
        "   - YES → Fix it, reset Andon",
        "   - NO → Escalate, document, keep working on it",
        "4. DOCUMENT: Log the Andon (time, issue, action)",
        "",
        "RESPONSE TIME TARGET: < 2 minutes to arrive",
        "",
        "NEVER ignore an Andon."
    ],
    speaker_notes="""SAY: "This is your Andon response protocol. Memorize it."

KEY POINTS:
- Acknowledge immediately
- Assess quickly
- Act or escalate
- Document always

ROLE PLAY: Practice Andon response.

TIME: 12 minutes""")

    add_content_slide(prs, "When to Pull Andon", [
        "PULL ANDON WHEN:",
        "- You can't make the cycle time",
        "- You see a defect",
        "- Equipment isn't working properly",
        "- You're running out of material",
        "- You're unsure about the process",
        "- Something feels unsafe",
        "",
        "DON'T WAIT:",
        "- 'Maybe it will fix itself' — No.",
        "- 'I don't want to bother anyone' — Pull it.",
        "- 'I'll just work around it' — No. Pull it."
    ],
    speaker_notes="""SAY: "When in doubt, pull the Andon. We'd rather have a false alarm than a real problem."

KEY POINTS:
- Pull early
- Don't self-solve if it takes too long
- We want Andon calls

ENCOURAGEMENT: Celebrate Andon usage in early weeks.

TIME: 8 minutes""")

    add_content_slide(prs, "Andon Log Completion", [
        "EVERY ANDON CALL MUST BE LOGGED:",
        "",
        "LOG INCLUDES:",
        "- Date / Time / Shift",
        "- Area / Machine / Cell",
        "- Andon Type (Safety/Quality/Equipment/Material)",
        "- Issue Description",
        "- Response Time (when help arrived)",
        "- Responder (who came)",
        "- Root Cause (if known)",
        "- Countermeasure (what was done)",
        "- Status (Open / Closed)",
        "",
        "This data drives improvement. Don't skip the log."
    ],
    speaker_notes="""SAY: "The Andon log is gold. It tells us where to focus improvement."

KEY POINTS:
- Complete the log in real-time
- Be specific
- Root cause may come later, but get the data now

SHOW: Andon log from workbook.

TIME: 8 minutes""")

    # ============================================================
    # MODULE 9: A3 & 5-WHY PROBLEM SOLVING
    # ============================================================
    add_section_header(prs, "A3 & 5-Why Problem Solving", "MODULE 9")

    add_content_slide(prs, "A3 Problem Solving", [
        "A3: A problem-solving approach on one page (A3 paper size)",
        "",
        "WHY A3?",
        "- Forces clarity and brevity",
        "- Structured thinking",
        "- Visual, shareable",
        "- Tracks from problem to result",
        "",
        "SECTIONS:",
        "Left side: Problem definition, Current condition, Goal, Root cause",
        "Right side: Countermeasures, Action plan, Results, Follow-up"
    ],
    speaker_notes="""SAY: "A3 is how we think through problems. It's simple but powerful."

KEY POINTS:
- One page forces discipline
- Follow the sections in order
- Don't skip steps

SHOW: A3 template from workbook.

TIME: 8 minutes""")

    add_content_slide(prs, "A3 Template Walkthrough", [
        "1. BACKGROUND: Why is this problem important?",
        "2. CURRENT CONDITION: What is happening now? (Data)",
        "3. GOAL: What should be happening?",
        "4. ROOT CAUSE ANALYSIS: Why is this happening? (5-Why)",
        "5. COUNTERMEASURES: What will we do to fix it?",
        "6. ACTION PLAN: Who, What, When",
        "7. RESULTS: Did it work?",
        "8. FOLLOW-UP: What's next? Standardize?",
        "",
        "WORK LEFT-TO-RIGHT, TOP-TO-BOTTOM.",
        "Don't jump to solutions."
    ],
    speaker_notes="""SAY: "Let me walk through each section."

KEY POINTS:
- Background = 'Why should anyone care?'
- Current condition = data, not opinion
- Root cause = where 5-Why fits

EXERCISE: Start an A3 for a real problem in your area.

TIME: 15 minutes""")

    add_content_slide(prs, "5-Why Analysis", [
        "TECHNIQUE: Ask 'Why?' repeatedly until you reach root cause",
        "",
        "EXAMPLE:",
        "Problem: Machine stopped",
        "Why? → Fuse blew",
        "Why? → Circuit overloaded",
        "Why? → Bearings seized",
        "Why? → Insufficient lubrication",
        "Why? → No PM schedule for lubrication",
        "",
        "ROOT CAUSE: No preventive maintenance schedule",
        "COUNTERMEASURE: Create and follow PM schedule",
        "",
        "It's not always exactly 5. Stop when you reach a cause you can act on."
    ],
    speaker_notes="""SAY: "5-Why is simple but requires discipline. Don't accept the first answer."

KEY POINTS:
- Ask until you reach something you can change
- Verify each 'Why' is logically connected
- The last 'Why' should be actionable

PRACTICE: 5-Why exercise with a partner.

TIME: 15 minutes""")

    add_content_slide(prs, "5-Why Practice", [
        "PRACTICE PROBLEM:",
        "The packaging line stopped for 20 minutes.",
        "",
        "WORK WITH A PARTNER:",
        "1. Ask 'Why did the packaging line stop?'",
        "2. Write the answer",
        "3. Ask 'Why?' again",
        "4. Continue until you reach root cause",
        "5. Propose a countermeasure",
        "",
        "TIME: 10 minutes",
        "DEBRIEF: Share your analysis with the group"
    ],
    speaker_notes="""SAY: "Let's practice. Work with your partner."

FACILITATOR:
- Walk around and coach
- Listen for logic jumps
- Debrief with 2-3 examples

TIME: 15 minutes total""")

    add_content_slide(prs, "When to Use A3 vs. Quick Fix", [
        "USE A3 WHEN:",
        "- Problem is recurring",
        "- Root cause is not obvious",
        "- Multiple factors may be involved",
        "- Cross-functional input needed",
        "- Impact is significant (safety, quality, cost)",
        "",
        "USE QUICK FIX WHEN:",
        "- Cause is obvious",
        "- First-time occurrence",
        "- Low impact",
        "- Can be fixed immediately",
        "",
        "IF QUICK FIX DOESN'T WORK → Start an A3"
    ],
    speaker_notes="""SAY: "Not every problem needs an A3. Know when to use each."

KEY POINTS:
- Recurring = A3
- One-time obvious = quick fix
- Quick fix fails = A3

TIME: 8 minutes""")

    # ============================================================
    # MODULE 10: SMED BASICS
    # ============================================================
    add_section_header(prs, "SMED Basics", "MODULE 10")

    add_content_slide(prs, "SMED — Single-Minute Exchange of Die", [
        "GOAL: Reduce changeover time to single-digit minutes (<10)",
        "",
        "WHY SMED?",
        "- Faster changeovers = smaller batches",
        "- Smaller batches = better flow",
        "- Better flow = shorter lead times",
        "",
        "SMED IS A MINDSET:",
        "Changeovers are not fixed. They can be improved.",
        "What takes 45 minutes today can take 10 minutes."
    ],
    speaker_notes="""SAY: "SMED is about attacking changeover time. It's one of the biggest opportunities."

KEY POINTS:
- Single-digit = under 10 minutes
- Changeovers can always improve
- This is a competitive advantage

TIME: 8 minutes""")

    add_content_slide(prs, "Internal vs. External Setup", [
        "INTERNAL SETUP: Work done while machine is STOPPED",
        "EXTERNAL SETUP: Work done while machine is RUNNING",
        "",
        "THE KEY INSIGHT:",
        "Much 'internal' work can be converted to 'external'",
        "",
        "EXAMPLES:",
        "- Getting tools → External (get before changeover)",
        "- Installing die → Internal (machine must stop)",
        "- Paperwork → External (prepare before, sign after)",
        "",
        "STEP 1 OF SMED: Separate internal and external"
    ],
    speaker_notes="""SAY: "The magic of SMED is moving work from internal to external."

KEY POINTS:
- External = while running
- Internal = while stopped
- Move as much as possible to external

EXERCISE: List internal vs. external tasks for a changeover in your area.

TIME: 12 minutes""")

    add_content_slide(prs, "SMED Observation", [
        "HOW TO STUDY A CHANGEOVER:",
        "",
        "1. OBSERVE the current changeover (video if possible)",
        "2. DOCUMENT every step, time each one",
        "3. CLASSIFY each step: Internal or External?",
        "4. IDENTIFY what can be converted from I to E",
        "5. BRAINSTORM improvements for each step",
        "6. TEST the improved method",
        "7. STANDARDIZE the new process",
        "",
        "YOUR ROLE: Participate in SMED observations",
        "Know what good looks like in your area"
    ],
    speaker_notes="""SAY: "SMED starts with observation. You can't improve what you don't understand."

KEY POINTS:
- Video is powerful
- Time every step
- Challenge everything

SHOW: SMED worksheet from workbook.

TIME: 10 minutes""")

    add_content_slide(prs, "Your Role in Changeover", [
        "BEFORE CHANGEOVER:",
        "- Ensure all materials/tools are staged",
        "- Verify next job paperwork is ready",
        "- Communicate to team what's coming",
        "",
        "DURING CHANGEOVER:",
        "- Observe and time if possible",
        "- Help remove barriers",
        "- Don't interrupt unnecessarily",
        "",
        "AFTER CHANGEOVER:",
        "- Verify First Piece Inspection",
        "- Log changeover time",
        "- Note any issues for improvement"
    ],
    speaker_notes="""SAY: "You're not doing the changeover, but you're supporting it."

KEY POINTS:
- Preparation is key
- Remove barriers
- Document for improvement

TIME: 8 minutes""")

    # ============================================================
    # MODULE 11: TPM & AUTONOMOUS MAINTENANCE
    # ============================================================
    add_section_header(prs, "TPM & Autonomous Maintenance", "MODULE 11")

    add_content_slide(prs, "TPM & Autonomous Maintenance", [
        "TPM = Total Productive Maintenance",
        "AM = Autonomous Maintenance (Operator-performed)",
        "",
        "THE PHILOSOPHY:",
        "- Operators own their equipment",
        "- Small daily actions prevent big breakdowns",
        "- Maintenance is everyone's job",
        "",
        "WHY AM?",
        "- Operators know their equipment best",
        "- Early detection of problems",
        "- Frees Maintenance for complex work"
    ],
    speaker_notes="""SAY: "TPM means we all take care of the equipment. AM is the operator's piece."

KEY POINTS:
- Operators = first line of defense
- Daily care prevents breakdowns
- Partnership with Maintenance

TIME: 8 minutes""")

    add_content_slide(prs, "Clean, Inspect, Lubricate", [
        "THE AM BASICS:",
        "",
        "CLEAN: Remove dirt, chips, debris",
        "- Clean equipment daily",
        "- Clean = inspect (you see problems when you clean)",
        "",
        "INSPECT: Look for abnormalities",
        "- Leaks, cracks, wear, loose parts",
        "- Use your senses: look, listen, feel, smell",
        "",
        "LUBRICATE: Apply lubricant per schedule",
        "- Right lubricant, right amount, right place",
        "",
        "C-I-L IS DAILY. It takes 5-10 minutes."
    ],
    speaker_notes="""SAY: "Clean, Inspect, Lubricate. Do it every day."

KEY POINTS:
- Cleaning is inspecting
- Use all your senses
- Follow the schedule

SHOW: Example AM checklist.

TIME: 10 minutes""")

    add_content_slide(prs, "AM Checklist Standard", [
        "YOUR AM CHECKLIST INCLUDES:",
        "- Equipment/Machine ID",
        "- Tasks (Clean, Inspect, Lubricate)",
        "- Frequency (Daily, Weekly)",
        "- OK / Not OK check",
        "- Abnormality notes",
        "- Completion signature",
        "",
        "YOUR ROLE:",
        "- Ensure operators complete AM checklists",
        "- Review for abnormalities",
        "- Escalate abnormalities to Maintenance",
        "- Verify AM is done during LSW"
    ],
    speaker_notes="""SAY: "The AM checklist is your evidence that care is happening."

KEY POINTS:
- Check completion
- Review for abnormalities
- Escalate issues

SHOW: AM checklist from workbook.

TIME: 8 minutes""")

    add_content_slide(prs, "Tagging Abnormalities", [
        "WHEN YOU FIND SOMETHING WRONG:",
        "",
        "1. TAG IT: Use the AM tag (red tag for urgent)",
        "2. DESCRIBE IT: What is the problem? Location?",
        "3. REPORT IT: Log it, tell Maintenance",
        "4. TRACK IT: Follow up until it's fixed",
        "",
        "TAGGING MAKES PROBLEMS VISIBLE.",
        "A tagged problem gets fixed. An untagged one gets worse."
    ],
    speaker_notes="""SAY: "Tagging is how we communicate with Maintenance."

KEY POINTS:
- Tag = visible signal
- Describe clearly
- Follow up

SHOW: Example tag system.

TIME: 8 minutes""")

    add_content_slide(prs, "TPM Leading Indicators", [
        "MEASURE AM EFFECTIVENESS:",
        "",
        "- AM checklist completion rate (%)",
        "- Number of abnormality tags generated",
        "- Time to close abnormality tags",
        "- Unplanned downtime trend",
        "- OEE (Overall Equipment Effectiveness)",
        "",
        "IF AM IS WORKING:",
        "- Completion is high (>95%)",
        "- Abnormalities are found and fixed",
        "- Downtime is decreasing",
        "",
        "Review these weekly in Tier 2."
    ],
    speaker_notes="""SAY: "We measure AM to know if it's working."

KEY POINTS:
- Completion = are they doing it?
- Abnormalities = are they finding problems?
- Downtime = is it helping?

TIME: 8 minutes""")

    # ============================================================
    # POST-ASSESSMENT
    # ============================================================
    add_content_slide(prs, "Post-Assessment Instructions", [
        "Same 8 questions as the pre-assessment",
        "Answer based on what you know NOW",
        "Passing score: 80% (6.5/8 → 7/8)",
        "Time limit: 8 minutes",
        "",
        "This is a certification gate.",
        "If you don't pass, you'll have one re-attempt."
    ],
    speaker_notes="""SAY: "Time to see what you've learned."

TIME: 8 minutes for assessment""")

    for i, (question, options, correct, notes) in enumerate(pre_assessment_questions, 1):
        add_assessment_question(prs, i, question, options, correct,
            f"EXPLANATION: {notes}")

    # ============================================================
    # CLOSING
    # ============================================================
    add_section_header(prs, "What Good Looks Like — Team Leader", "")

    add_content_slide(prs, "What Good Looks Like — Team Leader", [
        "EXEMPLAR TEAM LEADERS:",
        "",
        "✓ Present at the gemba, not hiding in the office",
        "✓ Prepared for every shift — knows the plan",
        "✓ Runs Tier 1 on time, every time",
        "✓ Escalates appropriately — not too much, not too little",
        "✓ Responds to safety and quality immediately",
        "✓ Coaches standard work, doesn't just enforce",
        "✓ Documents everything — boards, logs, handoffs",
        "✓ Communicates clearly across shifts",
        "",
        "You are the backbone of SST-MES. Act like it."
    ],
    speaker_notes="""SAY: "This is the standard. Live it."

TIME: 5 minutes""")

    add_content_slide(prs, "Team Leader Certification Path", [
        "TO BE CERTIFIED:",
        "",
        "1. Complete Team Leader Academy (today)",
        "2. Pass post-assessment with 80%+",
        "3. Shadow a certified Team Leader for 2 shifts",
        "4. Be observed running Tier 1 (pass rubric)",
        "5. Complete LSW for 5 consecutive shifts",
        "",
        "CERTIFICATION IS VALID FOR 12 MONTHS.",
        "Recertification requires active practice and audit.",
        "",
        "NEXT STEPS: Your Supervisor will schedule your shadowing."
    ],
    speaker_notes="""SAY: "Here's your path to certification. Complete these steps."

KEY POINTS:
- 5 requirements
- 12-month validity
- Supervisor coordinates shadowing

TIME: 5 minutes""")

    # ============================================================
    # APPENDICES
    # ============================================================
    add_section_header(prs, "Appendices", "")

    add_content_slide(prs, "Leader Standard Work Template", [
        "REFERENCE: SST_MES_System_Workbook.xlsx",
        "",
        "TEMPLATE INCLUDES:",
        "- Shift Start tasks",
        "- Hourly check tasks",
        "- Shift End tasks",
        "- Weekly tasks",
        "- Completion check-off",
        "",
        "POST YOUR LSW AT YOUR WORKSTATION.",
        "Complete it in real-time.",
        "Your Supervisor will audit it weekly."
    ],
    speaker_notes="""REFERENCE: Direct participants to the workbook for the template.""")

    add_content_slide(prs, "Tier 1 Board Example", [
        "REFERENCE: SST_MES_System_Workbook.xlsx",
        "",
        "BOARD LAYOUT:",
        "- SQDCPE sections left to right",
        "- Current shift status",
        "- Action tracker at bottom",
        "",
        "UPDATE DAILY (or more).",
        "Stale data = no trust.",
        "If it's not on the board, it didn't happen."
    ],
    speaker_notes="""REFERENCE: Show the Tier1_Board_Template from the workbook.""")

    add_content_slide(prs, "Escalation Quick Reference", [
        "ESCALATION POCKET CARD:",
        "",
        "SAFETY → STOP. Escalate immediately.",
        "QUALITY → Contain. Escalate if FPI fails twice or escape occurs.",
        "EQUIPMENT → Call Andon. Escalate if not fixed in 15 min.",
        "MATERIAL → Call Andon. Escalate if risk to production.",
        "PEOPLE → Document. Escalate to Supervisor.",
        "",
        "USE THIS FORMAT:",
        "'I have [issue type]. The problem is [X]. I've tried [Y]. I need [Z].'",
        "",
        "PRINT THIS CARD. Keep it with you."
    ],
    speaker_notes="""REFERENCE: This can be printed as a pocket card for Team Leaders.""")

    # Save presentation
    output_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'SST_MES_Team_Leader_Academy.pptx')
    prs.save(output_path)
    print(f"  Saved: {output_path}")

    return output_path

if __name__ == '__main__':
    print("Building SST_MES_Team_Leader_Academy.pptx...")
    build_presentation()
