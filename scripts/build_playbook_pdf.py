#!/usr/bin/env python3
"""
SST Manufacturing Execution System - Playbook PDF Generator
Generates SST_MES_Playbook.pdf
"""

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, Image, ListFlowable, ListItem
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY
from reportlab.pdfgen import canvas
from io import BytesIO
import os

# SST Brand Colors
SST_ORANGE = colors.Color(1, 0.4, 0)
SST_BLACK = colors.black
SST_GRAY = colors.Color(0.3, 0.3, 0.3)
SST_LIGHT_GRAY = colors.Color(0.9, 0.9, 0.9)

def create_styles():
    """Create custom paragraph styles"""
    styles = getSampleStyleSheet()

    styles.add(ParagraphStyle(
        'CustomTitle',
        parent=styles['Title'],
        fontSize=28,
        textColor=SST_ORANGE,
        spaceAfter=30,
        alignment=TA_CENTER
    ))

    styles.add(ParagraphStyle(
        'ChapterTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=SST_ORANGE,
        spaceBefore=20,
        spaceAfter=15,
        borderWidth=2,
        borderColor=SST_ORANGE,
        borderPadding=10
    ))

    styles.add(ParagraphStyle(
        'SectionTitle',
        parent=styles['Heading2'],
        fontSize=16,
        textColor=SST_GRAY,
        spaceBefore=15,
        spaceAfter=10
    ))

    styles.add(ParagraphStyle(
        'SubsectionTitle',
        parent=styles['Heading3'],
        fontSize=14,
        textColor=SST_BLACK,
        spaceBefore=12,
        spaceAfter=8
    ))

    # Modify existing BodyText style instead of adding
    styles['BodyText'].fontSize = 11
    styles['BodyText'].textColor = SST_BLACK
    styles['BodyText'].spaceAfter = 8
    styles['BodyText'].alignment = TA_JUSTIFY

    styles.add(ParagraphStyle(
        'BulletText',
        parent=styles['Normal'],
        fontSize=11,
        textColor=SST_BLACK,
        leftIndent=20,
        spaceAfter=4
    ))

    styles.add(ParagraphStyle(
        'TableHeader',
        parent=styles['Normal'],
        fontSize=10,
        textColor=colors.white,
        alignment=TA_CENTER
    ))

    styles.add(ParagraphStyle(
        'TableCell',
        parent=styles['Normal'],
        fontSize=9,
        textColor=SST_BLACK,
        alignment=TA_LEFT
    ))

    styles.add(ParagraphStyle(
        'Callout',
        parent=styles['Normal'],
        fontSize=11,
        textColor=SST_BLACK,
        backColor=SST_LIGHT_GRAY,
        borderWidth=1,
        borderColor=SST_ORANGE,
        borderPadding=10,
        spaceBefore=10,
        spaceAfter=10
    ))

    return styles

def add_header_footer(canvas, doc):
    """Add header and footer to each page"""
    canvas.saveState()

    # Header
    canvas.setStrokeColor(SST_ORANGE)
    canvas.setLineWidth(2)
    canvas.line(0.5*inch, 10.5*inch, 8*inch, 10.5*inch)
    canvas.setFont('Helvetica-Bold', 8)
    canvas.setFillColor(SST_GRAY)
    canvas.drawString(0.5*inch, 10.6*inch, "SST MANUFACTURING EXECUTION SYSTEM PLAYBOOK")
    canvas.drawRightString(8*inch, 10.6*inch, "Simpson Strong-Tie | Riverside, CA")

    # Footer
    canvas.setLineWidth(1)
    canvas.line(0.5*inch, 0.5*inch, 8*inch, 0.5*inch)
    canvas.setFont('Helvetica', 8)
    canvas.drawString(0.5*inch, 0.35*inch, "Version 1.0 | February 2026")
    canvas.drawCentredString(4.25*inch, 0.35*inch, f"Page {doc.page}")
    canvas.drawRightString(8*inch, 0.35*inch, "CONFIDENTIAL")

    canvas.restoreState()

def build_playbook():
    """Build the complete SST-MES Playbook PDF"""
    output_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'SST_MES_Playbook.pdf')

    doc = SimpleDocTemplate(
        output_path,
        pagesize=letter,
        rightMargin=0.75*inch,
        leftMargin=0.75*inch,
        topMargin=1*inch,
        bottomMargin=0.75*inch
    )

    styles = create_styles()
    story = []

    # ================================================================
    # COVER PAGE
    # ================================================================
    story.append(Spacer(1, 2*inch))
    story.append(Paragraph("SST MANUFACTURING EXECUTION SYSTEM", styles['CustomTitle']))
    story.append(Spacer(1, 0.5*inch))
    story.append(Paragraph("PLAYBOOK", styles['CustomTitle']))
    story.append(Spacer(1, 1*inch))
    story.append(Paragraph("Simpson Strong-Tie | Riverside, CA", styles['BodyText']))
    story.append(Paragraph("Version 1.0 | February 2026", styles['BodyText']))
    story.append(Spacer(1, 2*inch))
    story.append(Paragraph("<b>Single Source of Truth for the SST Manufacturing Execution System</b>", styles['BodyText']))
    story.append(PageBreak())

    # ================================================================
    # TABLE OF CONTENTS
    # ================================================================
    story.append(Paragraph("TABLE OF CONTENTS", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    toc_data = [
        ["Chapter", "Title", "Page"],
        ["1", "Introduction to SST-MES", "4"],
        ["2", "System Architecture", "8"],
        ["3", "Governance & Ownership", "14"],
        ["4", "Tiered Daily Management", "19"],
        ["5", "Standard Work by Role", "29"],
        ["6", "Metrics & Performance", "37"],
        ["7", "Problem Solving", "45"],
        ["8", "Training & Certification", "51"],
        ["App A", "TPS House Diagram", "56"],
        ["App B", "Tier Escalation Flow", "57"],
        ["App C", "PDCA Loop Diagram", "58"],
        ["App D", "Andon Response Flow", "59"],
        ["App E", "Training Pipeline", "60"],
        ["App F-I", "Templates", "61"],
        ["App J", "Glossary", "65"],
        ["App K", "References", "68"],
        ["App L", "Assumptions Log", "69"],
    ]

    toc_table = Table(toc_data, colWidths=[1*inch, 4.5*inch, 1*inch])
    toc_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SST_ORANGE),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('ALIGN', (2, 0), (2, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, SST_GRAY),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, SST_LIGHT_GRAY]),
    ]))
    story.append(toc_table)
    story.append(PageBreak())

    # ================================================================
    # DOCUMENT CONTROL
    # ================================================================
    story.append(Paragraph("DOCUMENT CONTROL", styles['ChapterTitle']))
    story.append(Spacer(1, 0.2*inch))

    control_data = [
        ["Version", "Date", "Author", "Changes"],
        ["1.0", "February 2026", "CI Manager", "Initial release"],
    ]
    control_table = Table(control_data, colWidths=[1*inch, 1.5*inch, 1.5*inch, 2.5*inch])
    control_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SST_ORANGE),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('GRID', (0, 0), (-1, -1), 0.5, SST_GRAY),
    ]))
    story.append(control_table)
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("<b>Document Owner:</b> CI Manager, Riverside Plant", styles['BodyText']))
    story.append(Paragraph("<b>Review Cycle:</b> Quarterly", styles['BodyText']))
    story.append(Paragraph("<b>Distribution:</b> All Production, Warehouse, Maintenance, Quality leaders", styles['BodyText']))
    story.append(PageBreak())

    # ================================================================
    # CHAPTER 1: INTRODUCTION
    # ================================================================
    story.append(Paragraph("CHAPTER 1: INTRODUCTION TO SST-MES", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("1.1 Why We Built This System", styles['SectionTitle']))
    story.append(Paragraph(
        "The SST Manufacturing Execution System (SST-MES) was developed to create a single, connected operating system across Safety, Quality, Production, Maintenance, and Warehouse functions at the Riverside facility. This system is based on the Toyota Production System (TPS) and World Class Manufacturing (WCM) principles, adapted specifically for Simpson Strong-Tie's metal fabrication, forming, welding, assembly, packaging, and warehouse operations.",
        styles['BodyText']
    ))
    story.append(Paragraph(
        "SST-MES is not a software system — it is an operating system: a set of standards, meetings, metrics, and behaviors that connect everyone in the plant to a common way of working.",
        styles['BodyText']
    ))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("1.2 The Problems We're Solving", styles['SectionTitle']))
    story.append(Paragraph("SST-MES was designed to address five specific pain points observed at the Riverside facility:", styles['BodyText']))

    problems = [
        "<b>Silos between departments and shifts:</b> Teams working in isolation without cross-functional collaboration",
        "<b>Inconsistent communication:</b> Lack of structured communication and teamwork across functions",
        "<b>Disconnected documentation:</b> Data collection that does not drive action or improvement",
        "<b>Unowned metrics:</b> Performance indicators reviewed but not actively managed",
        "<b>Reactive leadership:</b> Leaders responding to crises instead of managing a proactive system"
    ]
    for p in problems:
        story.append(Paragraph(f"• {p}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("1.3 What Success Looks Like", styles['SectionTitle']))
    story.append(Paragraph("By Week 30 of the rollout (August 2026), the following outcomes must be achieved:", styles['BodyText']))

    outcomes = [
        "One connected operating system across Safety, Quality, Production, Maintenance, Warehouse",
        "Tiered Daily Management running with discipline (Tier 1–4)",
        "Problems surfaced daily and driven through PDCA",
        "Team Leaders certified and capable of coaching standard work",
        "Visual management that forces action, not just reporting"
    ]
    for i, o in enumerate(outcomes, 1):
        story.append(Paragraph(f"{i}. {o}", styles['BulletText']))
    story.append(PageBreak())

    # ================================================================
    # CHAPTER 2: SYSTEM ARCHITECTURE
    # ================================================================
    story.append(Paragraph("CHAPTER 2: SYSTEM ARCHITECTURE", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("2.1 TPS House — SST Interpretation", styles['SectionTitle']))
    story.append(Paragraph(
        "The SST-MES is built on the Toyota Production System 'House' structure, adapted for Simpson Strong-Tie's manufacturing environment. The house structure represents the interdependent nature of the system — all elements must be present for the system to be stable.",
        styles['BodyText']
    ))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("<b>ROOF: Customer Satisfaction (SQDCPE)</b>", styles['SubsectionTitle']))
    story.append(Paragraph("Safety, Quality, Delivery, Cost, People, Environment — the outcomes we deliver to customers and stakeholders.", styles['BodyText']))

    story.append(Paragraph("<b>LEFT PILLAR: Just-in-Time</b>", styles['SubsectionTitle']))
    jit_points = [
        "Takt time: Producing at the rate of customer demand",
        "Continuous flow: Moving products without waiting",
        "Pull system: Producing only what is needed, when needed"
    ]
    for p in jit_points:
        story.append(Paragraph(f"• {p}", styles['BulletText']))

    story.append(Paragraph("<b>RIGHT PILLAR: Jidoka (Built-in Quality)</b>", styles['SubsectionTitle']))
    jidoka_points = [
        "Stop and notify of abnormalities",
        "Separate human work from machine work",
        "Error-proofing (Poka-yoke)"
    ]
    for p in jidoka_points:
        story.append(Paragraph(f"• {p}", styles['BulletText']))

    story.append(Paragraph("<b>FOUNDATION: Standardized Work, 5S, Visual Management</b>", styles['SubsectionTitle']))
    story.append(Paragraph("The foundation must be solid before the pillars can be built. This includes standard work documentation, 5S workplace organization, and visual controls that make abnormalities visible.", styles['BodyText']))

    story.append(Paragraph("<b>CENTER: Continuous Improvement & Respect for People</b>", styles['SubsectionTitle']))
    story.append(Paragraph("These core values permeate the entire system. Continuous improvement (Kaizen) drives daily problem-solving. Respect for people ensures we develop capability and empower the workforce.", styles['BodyText']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("2.2 SQDCPE Framework", styles['SectionTitle']))
    story.append(Paragraph("SQDCPE is the universal framework used in SST-MES for organizing metrics, meetings, and visual boards. Every Tier meeting, every board, every report follows this sequence:", styles['BodyText']))

    sqdcpe_data = [
        ["Category", "Focus Area", "Example Metrics"],
        ["S - Safety", "Zero harm to people", "Good Catches, JBOs, Recordable Rate, Days Since LTI"],
        ["Q - Quality", "Right first time", "First Pass Yield, NCRs, Quality Escapes, FPI Pass Rate"],
        ["D - Delivery", "On-time performance", "Schedule Attainment, OTD, Changeover Time, Downtime"],
        ["C - Cost", "Efficient operations", "Scrap Rate, Labor Efficiency, Overtime %, Material Variance"],
        ["P - People", "Engaged workforce", "Attendance, Training Completion, Skills Coverage, Suggestions"],
        ["E - Environment", "Sustainable operations", "Waste to Landfill, Recycling Rate, Energy, Spill Incidents"],
    ]

    sqdcpe_table = Table(sqdcpe_data, colWidths=[1.2*inch, 1.5*inch, 3.8*inch])
    sqdcpe_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SST_ORANGE),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('GRID', (0, 0), (-1, -1), 0.5, SST_GRAY),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, SST_LIGHT_GRAY]),
    ]))
    story.append(sqdcpe_table)
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("2.3 PDCA as the Operating System", styles['SectionTitle']))
    story.append(Paragraph(
        "PDCA (Plan-Do-Check-Act) is the fundamental improvement cycle that powers SST-MES. Every problem, every improvement, every daily management cycle follows PDCA:",
        styles['BodyText']
    ))

    pdca_points = [
        "<b>PLAN:</b> Identify the problem, analyze root cause, develop countermeasures",
        "<b>DO:</b> Implement the countermeasures on a small scale",
        "<b>CHECK:</b> Verify the results, compare to expected outcomes",
        "<b>ACT:</b> Standardize if successful, or return to PLAN if not"
    ]
    for p in pdca_points:
        story.append(Paragraph(f"• {p}", styles['BulletText']))
    story.append(Paragraph("PDCA is embedded in Tier meetings, A3 problem solving, and leader standard work.", styles['BodyText']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("2.4 Visual Management Philosophy", styles['SectionTitle']))
    story.append(Paragraph(
        "Visual management in SST-MES follows the principle: 'At a glance, anyone can see normal from abnormal and take action.' Visual controls should:",
        styles['BodyText']
    ))
    visual_points = [
        "Make the standard visible (what should be happening)",
        "Make the actual visible (what is happening now)",
        "Make the gap visible (abnormality)",
        "Force action (not just information)"
    ]
    for p in visual_points:
        story.append(Paragraph(f"• {p}", styles['BulletText']))
    story.append(PageBreak())

    # ================================================================
    # CHAPTER 3: GOVERNANCE & OWNERSHIP
    # ================================================================
    story.append(Paragraph("CHAPTER 3: GOVERNANCE & OWNERSHIP", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("3.1 System Ownership Structure", styles['SectionTitle']))
    story.append(Paragraph("SST-MES has a clear ownership structure to ensure accountability and sustainment:", styles['BodyText']))

    ownership_data = [
        ["Role", "Responsibility"],
        ["Plant Manager", "Executive sponsor; Tier 3/4 owner; strategic direction"],
        ["CI Manager", "System architect; training owner; audit coordinator"],
        ["Production Manager", "Tier 2 owner for Production; TL development"],
        ["Quality Manager", "Quality pillar owner; escape investigation"],
        ["Maintenance Manager", "TPM pillar owner; equipment reliability"],
        ["Warehouse Manager", "Tier 2 owner for Warehouse; shipping metrics"],
        ["Supervisors", "Tier 2 facilitators; Team Leader coaching"],
        ["Team Leaders", "Tier 1 facilitators; daily execution owners"],
    ]

    ownership_table = Table(ownership_data, colWidths=[1.8*inch, 4.7*inch])
    ownership_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SST_ORANGE),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('GRID', (0, 0), (-1, -1), 0.5, SST_GRAY),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, SST_LIGHT_GRAY]),
    ]))
    story.append(ownership_table)
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("3.2 Roles & Responsibilities Matrix", styles['SectionTitle']))
    story.append(Paragraph("The RACI matrix below clarifies who is Responsible, Accountable, Consulted, and Informed for key SST-MES activities:", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    raci_data = [
        ["Activity", "TL", "Supv", "Mgr", "Plant Mgr"],
        ["Tier 1 Meeting", "R/A", "C", "I", "I"],
        ["Tier 2 Meeting", "C", "R/A", "C", "I"],
        ["Tier 3 Meeting", "I", "C", "R", "A"],
        ["A3 Problem Solving", "R", "A", "C", "I"],
        ["Training Delivery", "C", "C", "R/A", "I"],
        ["Audit Completion", "R", "R/A", "C", "I"],
        ["Safety Stop-Work", "R/A", "R/A", "R/A", "R/A"],
    ]

    raci_table = Table(raci_data, colWidths=[2*inch, 1*inch, 1*inch, 1*inch, 1.5*inch])
    raci_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SST_ORANGE),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.5, SST_GRAY),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, SST_LIGHT_GRAY]),
    ]))
    story.append(raci_table)
    story.append(Paragraph("R=Responsible, A=Accountable, C=Consulted, I=Informed", styles['BodyText']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("3.3 Change Management Process", styles['SectionTitle']))
    story.append(Paragraph("Changes to SST-MES standards, templates, or processes must follow this change management process:", styles['BodyText']))
    change_steps = [
        "<b>Identify:</b> Document the proposed change and rationale",
        "<b>Propose:</b> Submit change request to CI Manager",
        "<b>Review:</b> CI Manager reviews with affected stakeholders",
        "<b>Approve:</b> Plant Manager approves significant changes",
        "<b>Implement:</b> Update documentation, communicate, train",
        "<b>Verify:</b> Audit to confirm change is implemented correctly"
    ]
    for p in change_steps:
        story.append(Paragraph(f"• {p}", styles['BulletText']))
    story.append(PageBreak())

    # ================================================================
    # CHAPTER 4: TIERED DAILY MANAGEMENT
    # ================================================================
    story.append(Paragraph("CHAPTER 4: TIERED DAILY MANAGEMENT", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("4.1 Tier Structure Overview", styles['SectionTitle']))
    story.append(Paragraph(
        "Tiered Daily Management is the heartbeat of SST-MES. It creates a structured cascade of information, problems, and countermeasures from the front line to executive leadership and back.",
        styles['BodyText']
    ))
    story.append(Spacer(1, 0.2*inch))

    tier_data = [
        ["Tier", "Level", "Frequency", "Duration", "Facilitator", "Location"],
        ["1", "Team", "Each shift", "10-15 min", "Team Leader", "Area board"],
        ["2", "Department", "Daily", "15-20 min", "Supervisor/Mgr", "Dept board"],
        ["3", "Plant", "Daily/Weekly", "20-30 min", "Plant Manager", "Plant board"],
        ["4", "Executive", "Monthly", "60 min", "Director", "Conference room"],
    ]

    tier_table = Table(tier_data, colWidths=[0.6*inch, 1.2*inch, 1*inch, 1*inch, 1.5*inch, 1.2*inch])
    tier_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SST_ORANGE),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.5, SST_GRAY),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, SST_LIGHT_GRAY]),
    ]))
    story.append(tier_table)
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("4.2 Tier 1: Team Level", styles['SectionTitle']))
    story.append(Paragraph("<b>Purpose:</b> Align the team on SQDCPE status, surface problems, assign ownership, escalate what cannot be solved.", styles['BodyText']))
    story.append(Paragraph("<b>Format:</b> Stand-up meeting at the Tier 1 visual board", styles['BodyText']))
    story.append(Paragraph("<b>Participants:</b> All team members, support functions as needed", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("<b>Tier 1 Meeting Script (10-15 minutes):</b>", styles['SubsectionTitle']))
    t1_script = [
        "Min 0-1: Opening — 'Good morning. Let's review our SQDCPE status.'",
        "Min 1-3: Safety — 'Any safety concerns? Good Catches? JBO status?'",
        "Min 3-5: Quality — 'FPI status? NCRs? Any quality escapes?'",
        "Min 5-7: Delivery — 'How did we do vs. target? Any downtime?'",
        "Min 7-9: Cost/People/Environment — 'Scrap? Attendance? Environmental issues?'",
        "Min 9-12: Action Review — 'Open items from yesterday? New items today?'",
        "Min 12-15: Escalation & Close — 'What needs to go to Tier 2? Thanks, let's execute.'"
    ]
    for s in t1_script:
        story.append(Paragraph(f"• {s}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("4.3 Tier 2: Department Level", styles['SectionTitle']))
    story.append(Paragraph("<b>Purpose:</b> Review escalations from Tier 1, address cross-functional issues, allocate resources.", styles['BodyText']))
    story.append(Paragraph("<b>Focus:</b> Aggregate SQDCPE metrics from Tier 1 areas, escalated issues, cross-functional problems requiring Maintenance, Quality, Engineering.", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("4.4 Tier 3: Plant Level", styles['SectionTitle']))
    story.append(Paragraph("<b>Purpose:</b> Strategic issues, resource allocation, plant-wide performance review.", styles['BodyText']))
    story.append(Paragraph("<b>Focus:</b> Tier 2 escalations, plant KPIs, improvement priorities, staffing decisions.", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("4.5 Tier 4: Executive Level", styles['SectionTitle']))
    story.append(Paragraph("<b>Purpose:</b> Strategic review, capital allocation, policy decisions.", styles['BodyText']))
    story.append(Paragraph("<b>Focus:</b> Month-to-date performance, improvement initiatives, strategic alignment.", styles['BodyText']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("4.6 Escalation Flow", styles['SectionTitle']))
    story.append(Paragraph("Escalation is how problems move from Tier 1 to higher tiers for resolution. Escalation is not failure — it is how the system works.", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("<b>Escalation Criteria:</b>", styles['SubsectionTitle']))
    esc_criteria = [
        "Issue cannot be resolved with Tier 1 authority or resources",
        "Issue affects other areas (cross-functional)",
        "Safety issue requiring investigation",
        "Quality escape or repeat NCR",
        "Equipment requiring work order",
        "Resource constraint (staffing, material, equipment)"
    ]
    for e in esc_criteria:
        story.append(Paragraph(f"• {e}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("<b>Escalation Communication Format:</b>", styles['SubsectionTitle']))
    story.append(Paragraph("'I have [issue type] that I need to escalate. The problem is [specific description]. I've already tried [actions taken]. I need [specific help required]. If this isn't resolved by [time], we will [impact].'", styles['Callout']))
    story.append(PageBreak())

    # ================================================================
    # CHAPTER 5: STANDARD WORK BY ROLE
    # ================================================================
    story.append(Paragraph("CHAPTER 5: STANDARD WORK BY ROLE", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("5.1 Operator Standard Work", styles['SectionTitle']))
    story.append(Paragraph("Operators are responsible for executing production tasks per documented standard work. Key responsibilities:", styles['BodyText']))
    op_sw = [
        "Follow documented work instructions",
        "Complete First Piece Inspection before full production",
        "Perform Autonomous Maintenance (Clean, Inspect, Lubricate)",
        "Report abnormalities via Andon",
        "Participate in Tier 1 meetings",
        "Report Good Catches and safety concerns"
    ]
    for s in op_sw:
        story.append(Paragraph(f"• {s}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("5.2 Team Leader Standard Work", styles['SectionTitle']))
    story.append(Paragraph("Team Leaders are the owners of daily execution. Their Leader Standard Work includes:", styles['BodyText']))
    story.append(Spacer(1, 0.1*inch))

    story.append(Paragraph("<b>Shift Start (First 30 minutes):</b>", styles['SubsectionTitle']))
    tl_start = [
        "Get handoff from previous Team Leader",
        "Walk the area, check for abnormalities",
        "Review production schedule",
        "Facilitate Tier 1 meeting"
    ]
    for s in tl_start:
        story.append(Paragraph(f"• {s}", styles['BulletText']))

    story.append(Paragraph("<b>During Shift (Hourly):</b>", styles['SubsectionTitle']))
    tl_during = [
        "Check production vs. target",
        "Verify quality (any defects, NCRs?)",
        "Check equipment status",
        "Respond to Andons",
        "Coach and verify standard work"
    ]
    for s in tl_during:
        story.append(Paragraph(f"• {s}", styles['BulletText']))

    story.append(Paragraph("<b>Shift End (Last 30 minutes):</b>", styles['SubsectionTitle']))
    tl_end = [
        "Update Tier 1 board",
        "Close out open issues",
        "Prepare handoff notes",
        "Brief incoming Team Leader"
    ]
    for s in tl_end:
        story.append(Paragraph(f"• {s}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("5.3 Supervisor Standard Work", styles['SectionTitle']))
    story.append(Paragraph("Supervisors own Tier 2 and are responsible for:", styles['BodyText']))
    supv_sw = [
        "Facilitate Tier 2 meeting daily",
        "Coach Team Leaders",
        "Audit Leader Standard Work weekly",
        "Address escalations from Tier 1",
        "Conduct Job Breakdown Observations",
        "Manage personnel issues per CBA/policy"
    ]
    for s in supv_sw:
        story.append(Paragraph(f"• {s}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("5.4 Manager Standard Work", styles['SectionTitle']))
    story.append(Paragraph("Managers own strategic execution and system health:", styles['BodyText']))
    mgr_sw = [
        "Attend Tier 3 meeting",
        "Conduct weekly gemba walks",
        "Review KPI trends weekly",
        "Coach Supervisors",
        "Sponsor A3 problem solving",
        "Approve resources for improvement activities"
    ]
    for s in mgr_sw:
        story.append(Paragraph(f"• {s}", styles['BulletText']))
    story.append(PageBreak())

    # ================================================================
    # CHAPTER 6: METRICS & PERFORMANCE
    # ================================================================
    story.append(Paragraph("CHAPTER 6: METRICS & PERFORMANCE", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("6.1 KPI Definitions", styles['SectionTitle']))
    story.append(Paragraph("All metrics in SST-MES are defined with the following attributes:", styles['BodyText']))
    kpi_attrs = [
        "<b>Name:</b> Clear, unambiguous metric name",
        "<b>Definition:</b> What the metric measures",
        "<b>Formula:</b> How it is calculated",
        "<b>Unit:</b> How it is expressed (%, count, rate, etc.)",
        "<b>Owner:</b> Who is accountable for this metric",
        "<b>Frequency:</b> How often it is updated",
        "<b>Data Source:</b> Where the data comes from",
        "<b>Baseline:</b> Current performance level",
        "<b>Target:</b> Goal performance level",
        "<b>Thresholds:</b> Red/Yellow/Green criteria"
    ]
    for a in kpi_attrs:
        story.append(Paragraph(f"• {a}", styles['BulletText']))
    story.append(Paragraph("Complete metric definitions are in the SST_MES_System_Workbook.xlsx (KPI_Tree sheet).", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("6.2 Safety Metrics", styles['SectionTitle']))
    safety_metrics = [
        ["Metric", "Definition", "Target"],
        ["Recordable Incident Rate", "OSHA recordables per 200,000 hours", "<1.0"],
        ["Good Catches", "Near-miss reports per week", ">15"],
        ["JBO Completion", "JBOs completed vs. required", ">95%"],
        ["Days Since LTI", "Calendar days since last lost-time injury", ">180"],
    ]
    safety_table = Table(safety_metrics, colWidths=[2*inch, 3*inch, 1.5*inch])
    safety_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SST_ORANGE),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('GRID', (0, 0), (-1, -1), 0.5, SST_GRAY),
    ]))
    story.append(safety_table)
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("6.3-6.7 Quality, Delivery, Cost, People, Environment Metrics", styles['SectionTitle']))
    story.append(Paragraph("Complete metric definitions for all SQDCPE categories are documented in the KPI_Tree sheet of the System Workbook. Each metric includes formula, owner, baseline, target, and threshold definitions.", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("6.8 Thresholds & Escalation Triggers", styles['SectionTitle']))
    story.append(Paragraph("Each metric has Red/Yellow/Green thresholds that trigger specific actions:", styles['BodyText']))
    threshold_rules = [
        "<b>GREEN:</b> Target met or exceeded. Continue current approach.",
        "<b>YELLOW:</b> Below target but within acceptable range. Investigate, monitor closely.",
        "<b>RED:</b> Below acceptable range. Immediate action required per Reaction Plan."
    ]
    for t in threshold_rules:
        story.append(Paragraph(f"• {t}", styles['BulletText']))
    story.append(Paragraph("The Reaction_Plan sheet in the System Workbook defines specific actions for each metric when thresholds are breached.", styles['BodyText']))
    story.append(PageBreak())

    # ================================================================
    # CHAPTER 7: PROBLEM SOLVING
    # ================================================================
    story.append(Paragraph("CHAPTER 7: PROBLEM SOLVING", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("7.1 Problem Solving Philosophy", styles['SectionTitle']))
    story.append(Paragraph("In SST-MES, problems are not failures — they are opportunities. A culture that hides problems is a culture that cannot improve. Our approach:", styles['BodyText']))
    ps_philosophy = [
        "Surface problems quickly through visual management and Andon",
        "Go to the gemba — see the actual condition",
        "Ask 'Why?' until you reach root cause",
        "Implement countermeasures, not just corrections",
        "Standardize successful countermeasures",
        "Share learning across shifts and areas"
    ]
    for p in ps_philosophy:
        story.append(Paragraph(f"• {p}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("7.2 A3 Thinking", styles['SectionTitle']))
    story.append(Paragraph("A3 is a structured problem-solving approach documented on a single A3-size (11x17) page. The structure forces clarity and brevity:", styles['BodyText']))
    a3_sections = [
        "1. <b>Background:</b> Why is this problem important?",
        "2. <b>Current Condition:</b> What is happening now? (with data)",
        "3. <b>Goal:</b> What should be happening?",
        "4. <b>Root Cause Analysis:</b> Why is this happening? (5-Why, fishbone)",
        "5. <b>Countermeasures:</b> What will we do to fix it?",
        "6. <b>Action Plan:</b> Who, What, When",
        "7. <b>Results:</b> Did it work?",
        "8. <b>Follow-up:</b> What's next? Standardize?"
    ]
    for s in a3_sections:
        story.append(Paragraph(f"• {s}", styles['BulletText']))
    story.append(Paragraph("The A3 template is in the System Workbook (A3_Template sheet).", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("7.3 5-Why Methodology", styles['SectionTitle']))
    story.append(Paragraph("5-Why is a technique for drilling down to root cause by repeatedly asking 'Why?' The number 5 is a guideline — continue until you reach a cause you can act on.", styles['BodyText']))
    story.append(Spacer(1, 0.1*inch))
    story.append(Paragraph("<b>Example:</b>", styles['SubsectionTitle']))
    five_why_example = [
        "Problem: Machine stopped",
        "Why? → Fuse blew",
        "Why? → Circuit overloaded",
        "Why? → Bearings seized",
        "Why? → Insufficient lubrication",
        "Why? → No PM schedule for lubrication",
        "<b>Root Cause:</b> No preventive maintenance schedule",
        "<b>Countermeasure:</b> Create and follow PM schedule"
    ]
    for f in five_why_example:
        story.append(Paragraph(f, styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("7.4 PDCA Cycles", styles['SectionTitle']))
    story.append(Paragraph("Every improvement follows PDCA. Large problems may have multiple PDCA cycles. Each cycle should be documented and reviewed.", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("7.5 Escalation vs. Resolution", styles['SectionTitle']))
    story.append(Paragraph("Not every problem requires an A3. Use this decision tree:", styles['BodyText']))
    esc_vs_res = [
        "Quick Fix: Cause obvious, first occurrence, low impact → Fix it and document",
        "A3: Recurring problem, root cause unknown, significant impact → Start an A3",
        "Escalate: Need resources/authority beyond your level → Escalate to next Tier"
    ]
    for e in esc_vs_res:
        story.append(Paragraph(f"• {e}", styles['BulletText']))
    story.append(PageBreak())

    # ================================================================
    # CHAPTER 8: TRAINING & CERTIFICATION
    # ================================================================
    story.append(Paragraph("CHAPTER 8: TRAINING & CERTIFICATION", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("8.1 Training Philosophy", styles['SectionTitle']))
    story.append(Paragraph("Training in SST-MES follows these principles:", styles['BodyText']))
    training_phil = [
        "Training is not an event — it is a continuous process",
        "Adults learn by doing, not just hearing",
        "Training must be connected to metrics and outcomes",
        "Gemba coaching is required after classroom training",
        "Retraining is planned, not reactive"
    ]
    for t in training_phil:
        story.append(Paragraph(f"• {t}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("8.2 Training Matrix", styles['SectionTitle']))
    story.append(Paragraph("The Training Matrix (in System Workbook) defines which roles require which training modules. Each cell is marked:", styles['BodyText']))
    matrix_legend = [
        "<b>R (Required):</b> Mandatory for this role",
        "<b>O (Optional):</b> Beneficial but not mandatory",
        "<b>N (Not Applicable):</b> Not relevant to this role"
    ]
    for m in matrix_legend:
        story.append(Paragraph(f"• {m}", styles['BulletText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("8.3 Certification Requirements", styles['SectionTitle']))
    story.append(Paragraph("<b>Team Leader Certification:</b>", styles['SubsectionTitle']))
    tl_cert = [
        "Complete Team Leader Academy",
        "Pass post-assessment with 80%+",
        "Shadow a certified TL for 2 shifts",
        "Be observed running Tier 1 (pass rubric)",
        "Complete LSW for 5 consecutive shifts"
    ]
    for c in tl_cert:
        story.append(Paragraph(f"• {c}", styles['BulletText']))

    story.append(Paragraph("<b>Trainer Certification:</b>", styles['SubsectionTitle']))
    trainer_cert = [
        "Complete Train-the-Trainer program",
        "Pass post-assessment with 80%+",
        "Successfully facilitate a practice session (observed)",
        "Complete 3 gemba coaching observations",
        "Pass the certification rubric"
    ]
    for c in trainer_cert:
        story.append(Paragraph(f"• {c}", styles['BulletText']))
    story.append(Paragraph("Certifications are valid for 12 months. Recertification requires active practice and successful audits.", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    story.append(Paragraph("8.4 Sustainment & Retraining", styles['SectionTitle']))
    story.append(Paragraph("Retraining is triggered by:", styles['BodyText']))
    retrain_triggers = [
        "KPI degradation after initial improvement",
        "Repeat audit findings on the same issue",
        "New operators joining the team",
        "Process or equipment changes",
        "Standard work updates",
        "Incident investigation revealing skill gaps"
    ]
    for r in retrain_triggers:
        story.append(Paragraph(f"• {r}", styles['BulletText']))
    story.append(PageBreak())

    # ================================================================
    # APPENDIX A: TPS HOUSE DIAGRAM
    # ================================================================
    story.append(Paragraph("APPENDIX A: TPS HOUSE DIAGRAM", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))
    story.append(Paragraph("""
    The TPS House represents the SST Manufacturing Execution System architecture:

    ┌─────────────────────────────────────────────────────────┐
    │                    CUSTOMER SATISFACTION                 │
    │              Safety | Quality | Delivery | Cost          │
    │                  People | Environment                    │
    └─────────────────────────────────────────────────────────┘
                              │
          ┌───────────────────┴───────────────────┐
          │                                       │
    ┌─────┴─────┐                           ┌─────┴─────┐
    │           │                           │           │
    │   JUST    │                           │  JIDOKA   │
    │   IN      │                           │  (Built-  │
    │   TIME    │                           │   in      │
    │           │                           │  Quality) │
    │  • Takt   │                           │           │
    │  • Flow   │    Continuous Improvement │  • Andon  │
    │  • Pull   │    & Respect for People   │  • Stop   │
    │           │                           │  • Poka-  │
    │           │                           │    yoke   │
    └───────────┘                           └───────────┘
          │                                       │
          └───────────────────┬───────────────────┘
                              │
    ┌─────────────────────────┴─────────────────────────┐
    │                     FOUNDATION                      │
    │                                                     │
    │     Standard Work  |  5S  |  Visual Management     │
    │                                                     │
    │                    Stability                        │
    └─────────────────────────────────────────────────────┘
    """, styles['BodyText']))
    story.append(PageBreak())

    # ================================================================
    # APPENDIX B: TIER ESCALATION FLOW
    # ================================================================
    story.append(Paragraph("APPENDIX B: TIER ESCALATION FLOW DIAGRAM", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))
    story.append(Paragraph("""
    Escalation flows upward through the Tier structure.
    Countermeasures and information flow back down.

    ┌──────────────────────────────────────┐
    │            TIER 4 (Monthly)          │
    │         Executive Review             │
    │   Strategic Issues | Capital Needs   │
    └──────────────────┬───────────────────┘
                       ↑ Escalate          ↓ Direction
    ┌──────────────────┴───────────────────┐
    │          TIER 3 (Daily/Weekly)       │
    │          Plant Manager               │
    │   Resource Allocation | Strategy     │
    └──────────────────┬───────────────────┘
                       ↑ Escalate          ↓ Support
    ┌──────────────────┴───────────────────┐
    │            TIER 2 (Daily)            │
    │         Supervisor/Manager           │
    │   Cross-functional | Escalations     │
    └──────────────────┬───────────────────┘
                       ↑ Escalate          ↓ Action
    ┌──────────────────┴───────────────────┐
    │          TIER 1 (Each Shift)         │
    │           Team Leader                │
    │   SQDCPE Review | Daily Execution    │
    └──────────────────────────────────────┘

    ESCALATION CRITERIA:
    • Cannot resolve with current authority
    • Cross-functional issue
    • Safety or quality emergency
    • Resource constraint
    """, styles['BodyText']))
    story.append(PageBreak())

    # ================================================================
    # APPENDIX C: PDCA LOOP
    # ================================================================
    story.append(Paragraph("APPENDIX C: PDCA LOOP DIAGRAM", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))
    story.append(Paragraph("""
    PDCA (Plan-Do-Check-Act) is the improvement engine of SST-MES.

                    ┌─────────────┐
                    │             │
                    │    PLAN     │
                    │             │
                    │ • Identify  │
                    │   problem   │
                    │ • Analyze   │
                    │   root cause│
                    │ • Develop   │
                    │   countermeasures
                    │             │
                    └──────┬──────┘
                           │
         ┌─────────────────┼─────────────────┐
         │                 ↓                 │
         │          ┌─────────────┐          │
         │          │             │          │
         │          │     DO      │          │
         ↑          │             │          │
         │          │ • Implement │          │
    ┌────┴────┐     │   countermeasures      │
    │         │     │ • Small     │          │
    │   ACT   │     │   scale     │          │
    │         │     │   first     │          │
    │ • If OK,│     └──────┬──────┘          │
    │   standardize        │                 │
    │ • If not,│           ↓                 │
    │   return │     ┌─────────────┐         │
    │   to PLAN│     │             │         │
    │         │     │   CHECK     │          │
    └────┬────┘     │             │          │
         │          │ • Verify    │          │
         │          │   results   │          │
         │          │ • Compare to│          │
         │          │   expected  │          │
         │          └──────┬──────┘          │
         │                 │                 │
         └─────────────────┼─────────────────┘
                           ↓
                     Continue cycle
    """, styles['BodyText']))
    story.append(PageBreak())

    # ================================================================
    # APPENDIX D: ANDON RESPONSE FLOW
    # ================================================================
    story.append(Paragraph("APPENDIX D: ANDON RESPONSE FLOW DIAGRAM", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))
    story.append(Paragraph("""
    ANDON RESPONSE STANDARD (Target: < 2 minutes to arrive)

    ┌─────────────────────────────────────────────────────────┐
    │                  ABNORMALITY OCCURS                      │
    │        (Safety, Quality, Equipment, Material)            │
    └─────────────────────────┬───────────────────────────────┘
                              │
                              ↓
    ┌─────────────────────────────────────────────────────────┐
    │              OPERATOR PULLS ANDON                        │
    │         (Signal type: Safety/Quality/Equipment/Material) │
    └─────────────────────────┬───────────────────────────────┘
                              │
                              ↓
    ┌─────────────────────────────────────────────────────────┐
    │         TEAM LEADER ACKNOWLEDGES (< 2 min)               │
    │              Goes to station immediately                 │
    └─────────────────────────┬───────────────────────────────┘
                              │
                              ↓
    ┌─────────────────────────────────────────────────────────┐
    │                 ASSESS THE PROBLEM                       │
    │              What happened? Root cause?                  │
    └─────────────────────────┬───────────────────────────────┘
                              │
                    ┌─────────┴─────────┐
                    │                   │
              Fix in 2 min?       Fix in 2 min?
                   YES                 NO
                    │                   │
                    ↓                   ↓
    ┌───────────────────────┐ ┌───────────────────────┐
    │    FIX IT             │ │   ESCALATE            │
    │    Reset Andon        │ │   Call for support    │
    │    Document           │ │   Continue working    │
    └───────────────────────┘ │   on resolution       │
                              └───────────┬───────────┘
                                          │
                                          ↓
                              ┌───────────────────────┐
                              │   DOCUMENT IN LOG     │
                              │   (Time, Issue,       │
                              │    Response, Action)  │
                              └───────────────────────┘
    """, styles['BodyText']))
    story.append(PageBreak())

    # ================================================================
    # APPENDIX E: TRAINING PIPELINE
    # ================================================================
    story.append(Paragraph("APPENDIX E: TRAINING PIPELINE DIAGRAM", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))
    story.append(Paragraph("""
    TRAINING DEVELOPMENT AND CERTIFICATION FLOW

    ┌─────────────────────────────────────────────────────────┐
    │                  TRAIN-THE-TRAINER                       │
    │                    (Week 2-5)                            │
    │                                                          │
    │   • System Overview                                      │
    │   • Facilitation Skills                                  │
    │   • Coaching at Gemba                                    │
    │   • Assessment (80%+)                                    │
    │                                                          │
    │   OUTPUT: Certified Internal Trainers                    │
    └─────────────────────────┬───────────────────────────────┘
                              │
                              ↓
    ┌─────────────────────────────────────────────────────────┐
    │              TEAM LEADER ACADEMY                         │
    │                 (Waves 1-3)                              │
    │                                                          │
    │   Wave 1: Week 3-6                                       │
    │   Wave 2: Week 7-10                                      │
    │   Wave 3: Week 12-15                                     │
    │                                                          │
    │   OUTPUT: Certified Team Leaders                         │
    └─────────────────────────┬───────────────────────────────┘
                              │
                              ↓
    ┌─────────────────────────────────────────────────────────┐
    │               GEMBA COACHING                             │
    │              (Weeks 6-30+)                               │
    │                                                          │
    │   • Shadow certified TL                                  │
    │   • Observation by trainer                               │
    │   • Feedback and coaching                                │
    │                                                          │
    │   OUTPUT: Demonstrated competence on the floor           │
    └─────────────────────────┬───────────────────────────────┘
                              │
                              ↓
    ┌─────────────────────────────────────────────────────────┐
    │               CERTIFICATION                              │
    │                                                          │
    │   • Assessment passed                                    │
    │   • Observation passed                                   │
    │   • LSW completed for 5 shifts                           │
    │                                                          │
    │   OUTPUT: Certified Team Leader (12-month validity)      │
    └─────────────────────────┬───────────────────────────────┘
                              │
                              ↓
    ┌─────────────────────────────────────────────────────────┐
    │               SUSTAINMENT                                │
    │                                                          │
    │   • Audits verify continued competence                   │
    │   • Retraining triggered by gaps                         │
    │   • Annual recertification                               │
    │                                                          │
    │   OUTPUT: Sustained capability                           │
    └─────────────────────────────────────────────────────────┘
    """, styles['BodyText']))
    story.append(PageBreak())

    # ================================================================
    # APPENDIX J: GLOSSARY
    # ================================================================
    story.append(Paragraph("APPENDIX J: GLOSSARY", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    glossary = [
        ("5S", "Workplace organization: Sort, Set in Order, Shine, Standardize, Sustain"),
        ("5-Why", "Root cause analysis technique using repeated 'Why?' questions"),
        ("A3", "One-page problem-solving format (named for A3 paper size)"),
        ("AM", "Autonomous Maintenance: operator-performed equipment care"),
        ("Andon", "Visual/audible signal system to call for help"),
        ("CBA", "Collective Bargaining Agreement"),
        ("FPI", "First Piece Inspection"),
        ("Gemba", "The actual place where work is done"),
        ("JBO", "Job Breakdown Observation"),
        ("Jidoka", "Autonomation: built-in quality with automatic stop on defect"),
        ("JIT", "Just-in-Time: producing only what is needed, when needed"),
        ("KPI", "Key Performance Indicator"),
        ("LPA", "Layered Process Audit"),
        ("LSW", "Leader Standard Work"),
        ("NCR", "Non-Conformance Report"),
        ("OEE", "Overall Equipment Effectiveness"),
        ("PDCA", "Plan-Do-Check-Act improvement cycle"),
        ("Poka-yoke", "Error-proofing device or method"),
        ("SMED", "Single-Minute Exchange of Die: quick changeover methodology"),
        ("SQDCPE", "Safety, Quality, Delivery, Cost, People, Environment"),
        ("Takt Time", "Rate of production to match customer demand"),
        ("TL", "Team Leader"),
        ("TPM", "Total Productive Maintenance"),
        ("TPS", "Toyota Production System"),
        ("WCM", "World Class Manufacturing"),
        ("WIP", "Work in Process"),
    ]

    for term, definition in glossary:
        story.append(Paragraph(f"<b>{term}:</b> {definition}", styles['BulletText']))
    story.append(PageBreak())

    # ================================================================
    # APPENDIX K: REFERENCES
    # ================================================================
    story.append(Paragraph("APPENDIX K: REFERENCES", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("<b>Internal Documents:</b>", styles['SubsectionTitle']))
    internal_refs = [
        "SST_MES_Train-the-Trainer.pptx",
        "SST_MES_Team_Leader_Academy.pptx",
        "SST_MES_System_Workbook.xlsx",
        "Simpson Strong-Tie Quality Manual",
        "Riverside Plant Safety Policies"
    ]
    for r in internal_refs:
        story.append(Paragraph(f"• {r}", styles['BulletText']))

    story.append(Paragraph("<b>External References:</b>", styles['SubsectionTitle']))
    external_refs = [
        "Ohno, Taiichi. Toyota Production System: Beyond Large-Scale Production",
        "Rother, Mike. Toyota Kata: Managing People for Improvement",
        "Rother, Mike and Shook, John. Learning to See",
        "Liker, Jeffrey. The Toyota Way",
        "Training Within Industry (TWI) Institute materials"
    ]
    for r in external_refs:
        story.append(Paragraph(f"• {r}", styles['BulletText']))
    story.append(Spacer(1, 0.3*inch))

    # ================================================================
    # APPENDIX L: ASSUMPTIONS LOG
    # ================================================================
    story.append(Paragraph("APPENDIX L: ASSUMPTIONS LOG", styles['ChapterTitle']))
    story.append(Spacer(1, 0.3*inch))
    story.append(Paragraph("The following assumptions were made in developing SST-MES. If any assumption is incorrect, the affected sections should be reviewed and adjusted.", styles['BodyText']))
    story.append(Spacer(1, 0.2*inch))

    assumptions_data = [
        ["#", "Assumption", "Impact if Wrong"],
        ["A1", "Riverside plant operates 3 shifts", "Adjust Tier 1 meeting schedule"],
        ["A2", "Approximately 150-200 production employees", "Adjust training capacity planning"],
        ["A3", "Union environment (CBA in place)", "Adjust coaching/discipline references"],
        ["A4", "ERP system in use (assumed SAP or similar)", "Adjust data source references"],
        ["A5", "No formal TDM currently deployed", "Adjust sequencing if partially deployed"],
        ["A6", "Maintenance has CMMS in place", "Adjust TPM integration"],
        ["A7", "Quality has inspection at key process steps", "Adjust first-piece references"],
        ["A8", "Plant Manager is executive sponsor", "Critical risk if not true"],
        ["A9", "IT support available for data systems", "Adjust to manual workarounds"],
        ["A10", "Budget allocated for visual boards/printing", "Adjust to lower-cost alternatives"],
    ]

    assumptions_table = Table(assumptions_data, colWidths=[0.5*inch, 3.5*inch, 2.5*inch])
    assumptions_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SST_ORANGE),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('GRID', (0, 0), (-1, -1), 0.5, SST_GRAY),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, SST_LIGHT_GRAY]),
    ]))
    story.append(assumptions_table)

    # Build the document
    doc.build(story, onFirstPage=add_header_footer, onLaterPages=add_header_footer)
    print(f"  Saved: {output_path}")

    return output_path

if __name__ == '__main__':
    print("Building SST_MES_Playbook.pdf...")
    build_playbook()
