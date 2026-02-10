#!/usr/bin/env python3
"""
SST Manufacturing Execution System - Workbook Generator
Generates SST_MES_System_Workbook.xlsx with all operational sheets
"""

from openpyxl import Workbook
from openpyxl.styles import Font, Fill, PatternFill, Border, Side, Alignment, Protection
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from datetime import datetime, timedelta
import os

# SST Brand Colors
SST_ORANGE = "FF6600"
SST_BLACK = "000000"
SST_GRAY = "4D4D4D"
SST_LIGHT_GRAY = "E0E0E0"
WHITE = "FFFFFF"
RED = "FF0000"
YELLOW = "FFFF00"
GREEN = "00FF00"
LIGHT_GREEN = "90EE90"
LIGHT_RED = "FFB6C1"
LIGHT_YELLOW = "FFFFE0"

# Rollout Start Date
WEEK1_START = datetime(2026, 2, 16)

def create_header_style():
    return {
        'font': Font(bold=True, color=WHITE, size=11),
        'fill': PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid'),
        'alignment': Alignment(horizontal='center', vertical='center', wrap_text=True),
        'border': Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    }

def create_cell_style():
    return {
        'alignment': Alignment(vertical='center', wrap_text=True),
        'border': Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    }

def apply_header_style(cell):
    style = create_header_style()
    cell.font = style['font']
    cell.fill = style['fill']
    cell.alignment = style['alignment']
    cell.border = style['border']

def apply_cell_style(cell):
    style = create_cell_style()
    cell.alignment = style['alignment']
    cell.border = style['border']

def set_column_widths(ws, widths):
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

def create_30w_rollout(wb):
    """Create the 30-week rollout plan sheet"""
    ws = wb.create_sheet("30W_Rollout")

    # Headers
    headers = ['Week #', 'Start Date', 'End Date', 'Phase', 'Focus Area',
               'Deliverables', 'Owner', 'Success Criteria', 'Status', 'Notes']

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        apply_header_style(cell)

    # Column widths
    widths = {'A': 8, 'B': 12, 'C': 12, 'D': 12, 'E': 20,
              'F': 40, 'G': 15, 'H': 35, 'I': 10, 'J': 25}
    set_column_widths(ws, widths)

    # Rollout data - 30 weeks
    phases = {
        (1, 6): ('Foundation', 'Build the Base'),
        (7, 15): ('Build', 'Deploy Systems'),
        (16, 24): ('Execute', 'Run the System'),
        (25, 30): ('Sustain', 'Lock in Gains')
    }

    rollout_data = [
        # Week 1-6: Foundation
        (1, 'Foundation', 'System Launch',
         '• Kick-off event\n• Core team training\n• Visual board installation',
         'Plant Manager',
         '• 100% leadership attendance at kick-off\n• Trainer certification begins'),
        (2, 'Foundation', 'Trainer Certification',
         '• Complete TTT Module 1-3\n• Practice facilitation\n• Gemba walks',
         'CI Manager',
         '• 4+ trainers in certification process'),
        (3, 'Foundation', 'Team Leader Academy Launch',
         '• Begin TL Academy Wave 1\n• LSW templates deployed\n• Tier 1 boards installed',
         'Production Manager',
         '• Wave 1 TLs (8-10) in training'),
        (4, 'Foundation', 'Tier 1 Pilot',
         '• First Tier 1 meetings (2-3 areas)\n• Trainer observation\n• Feedback collection',
         'Supervisors',
         '• Tier 1 meetings running in pilot areas'),
        (5, 'Foundation', 'Trainer Certification Complete',
         '• TTT certification exams\n• Trainer calibration session\n• Training schedule locked',
         'CI Manager',
         '• 4+ certified trainers'),
        (6, 'Foundation', 'TL Academy Wave 1 Complete',
         '• TL certification exams\n• LSW implementation verified\n• Tier 1 running in pilot areas',
         'Production Manager',
         '• Wave 1 TLs certified (80%+ pass)'),

        # Week 7-15: Build
        (7, 'Build', 'TL Academy Wave 2',
         '• Begin Wave 2 TL training\n• Expand Tier 1 to new areas\n• Problem solving training',
         'Supervisors',
         '• Wave 2 TLs (8-10) in training'),
        (8, 'Build', 'Tier 2 Launch',
         '• First Tier 2 meetings\n• Escalation flow tested\n• KPI dashboards deployed',
         'Department Managers',
         '• Tier 2 running daily'),
        (9, 'Build', 'Andon System Activation',
         '• Andon response standards deployed\n• Andon logs active\n• Response time tracking',
         'Production Manager',
         '• Andon calls logged and tracked'),
        (10, 'Build', 'TL Academy Wave 2 Complete',
         '• Wave 2 certification\n• SMED pilot identified\n• TPM baseline established',
         'Supervisors',
         '• Wave 2 TLs certified'),
        (11, 'Build', '5S Deployment',
         '• 5S audit program launched\n• Red tag event in pilot area\n• Visual workplace standards',
         'CI Manager',
         '• 5S audits running weekly'),
        (12, 'Build', 'TL Academy Wave 3',
         '• Begin Wave 3 TL training\n• A3 coaching begins\n• Skills matrix deployed',
         'Supervisors',
         '• Wave 3 TLs in training'),
        (13, 'Build', 'SMED Pilot',
         '• SMED event on pilot press\n• Changeover time baseline\n• Quick wins implemented',
         'CI Manager',
         '• 30%+ changeover reduction on pilot'),
        (14, 'Build', 'LPA Launch',
         '• Layered Process Audit deployed\n• Audit schedule established\n• Findings tracked',
         'Quality Manager',
         '• LPA running weekly at all levels'),
        (15, 'Build', 'TL Academy Wave 3 Complete',
         '• Wave 3 certification\n• All production areas covered\n• Tier 2 stable',
         'Production Manager',
         '• All production TLs certified'),

        # Week 16-24: Execute
        (16, 'Execute', 'Tier 3 Launch',
         '• Plant-level Tier 3 meeting\n• Cross-functional problem review\n• Strategic metric tracking',
         'Plant Manager',
         '• Tier 3 running daily/weekly'),
        (17, 'Execute', 'TPM Wave 1',
         '• AM checklists deployed (pressing)\n• Operator TPM training\n• Equipment condition baseline',
         'Maintenance Manager',
         '• AM running on press lines'),
        (18, 'Execute', 'Problem Solving Depth',
         '• A3 coaching intensive\n• Problem backlog review\n• PDCA discipline enforcement',
         'CI Manager',
         '• Active A3s with visible progress'),
        (19, 'Execute', 'Warehouse Integration',
         '• Tier 1 boards in warehouse\n• Shipping metrics integrated\n• Flow visibility improved',
         'Warehouse Manager',
         '• Warehouse in Tier system'),
        (20, 'Execute', 'TPM Wave 2',
         '• AM checklists (welding/assembly)\n• Abnormality tagging active\n• PM schedule optimization',
         'Maintenance Manager',
         '• AM across all major equipment'),
        (21, 'Execute', 'SMED Expansion',
         '• SMED events on 2+ additional lines\n• Standard work for changeovers\n• Training for all shifts',
         'CI Manager',
         '• Changeover standards deployed'),
        (22, 'Execute', 'Metrics Maturity',
         '• KPI review and refinement\n• Automated data collection\n• Threshold tuning',
         'Plant Manager',
         '• Reliable daily metrics'),
        (23, 'Execute', 'Support Functions',
         '• Quality/Maintenance in Tier meetings\n• Cross-functional standard work\n• Shared accountability',
         'Department Managers',
         '• Support functions integrated'),
        (24, 'Execute', 'System Integration',
         '• Full Tier 1-2-3 running\n• Problem solving maturity\n• Leader behaviors embedded',
         'Plant Manager',
         '• System running without major gaps'),

        # Week 25-30: Sustain
        (25, 'Sustain', 'Sustainment Audit',
         '• Full system audit\n• Gap identification\n• Corrective action planning',
         'CI Manager',
         '• Audit completed, gaps < 10'),
        (26, 'Sustain', 'Coaching Depth',
         '• Leader coaching sessions\n• Behavior observation\n• Feedback integration',
         'Plant Manager',
         '• Coaching routine established'),
        (27, 'Sustain', 'Tier 4 Preparation',
         '• Executive reporting structure\n• Strategic alignment review\n• Resource planning',
         'Plant Manager',
         '• Tier 4 design approved'),
        (28, 'Sustain', 'Retraining Cycle',
         '• Identify skill gaps\n• Refresher training deployed\n• New hire onboarding updated',
         'CI Manager',
         '• Retraining program active'),
        (29, 'Sustain', 'Recognition & Celebration',
         '• Milestone celebration\n• Success story sharing\n• Best practice documentation',
         'Plant Manager',
         '• Team recognized for progress'),
        (30, 'Sustain', 'Week 30 Gate Review',
         '• Full system health check\n• Target outcome verification\n• Next phase planning',
         'Plant Manager',
         '• All 5 target outcomes verified'),
    ]

    for row_idx, data in enumerate(rollout_data, 2):
        week = data[0]
        start_date = WEEK1_START + timedelta(weeks=week-1)
        end_date = start_date + timedelta(days=4)

        row_data = [
            week,
            start_date.strftime('%m/%d/%Y'),
            end_date.strftime('%m/%d/%Y'),
            data[1],
            data[2],
            data[3],
            data[4],
            data[5],
            'Not Started',
            ''
        ]

        for col, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col, value=value)
            apply_cell_style(cell)

    # Data validation for Status
    status_dv = DataValidation(type="list", formula1='"Not Started,In Progress,Complete,Blocked"')
    ws.add_data_validation(status_dv)
    status_dv.add(f'I2:I{len(rollout_data)+1}')

    # Conditional formatting for Status
    ws.conditional_formatting.add(f'I2:I{len(rollout_data)+1}',
        FormulaRule(formula=['$I2="Complete"'], fill=PatternFill(bgColor=LIGHT_GREEN)))
    ws.conditional_formatting.add(f'I2:I{len(rollout_data)+1}',
        FormulaRule(formula=['$I2="Blocked"'], fill=PatternFill(bgColor=LIGHT_RED)))
    ws.conditional_formatting.add(f'I2:I{len(rollout_data)+1}',
        FormulaRule(formula=['$I2="In Progress"'], fill=PatternFill(bgColor=LIGHT_YELLOW)))

    # Freeze panes
    ws.freeze_panes = 'D2'

    # Print area
    ws.print_area = f'A1:J{len(rollout_data)+1}'

    return ws

def create_training_matrix(wb):
    """Create the training matrix sheet"""
    ws = wb.create_sheet("Training_Matrix")

    # Roles (rows)
    roles = [
        'Operator - Press',
        'Operator - Laser',
        'Operator - Welding',
        'Operator - Assembly',
        'Operator - Packaging',
        'Operator - Warehouse',
        'Team Leader - Press',
        'Team Leader - Laser',
        'Team Leader - Welding',
        'Team Leader - Assembly',
        'Team Leader - Packaging',
        'Team Leader - Warehouse',
        'Supervisor - Production',
        'Supervisor - Warehouse',
        'Quality Technician',
        'Maintenance Technician',
        'Process Engineer',
        'Quality Engineer',
        'CI Specialist',
        'Department Manager',
        'Plant Manager',
        'Trainer (Certified)'
    ]

    # Training modules (columns)
    modules = [
        'SST-MES Overview',
        'SQDCPE Framework',
        'Tiered Daily Mgmt',
        'Leader Standard Work',
        'Tier 1 Facilitation',
        'Escalation Protocol',
        'Safety - JBO/Good Catch',
        'Quality - FPI/NCR',
        'Flow Basics',
        'Jidoka/Andon',
        'A3 Problem Solving',
        '5-Why Analysis',
        'SMED Basics',
        'TPM/AM Basics',
        '5S Audit',
        'LPA Audit',
        'Skills Matrix',
        'TTT - Facilitation',
        'TTT - Coaching',
        'TTT - Certification'
    ]

    # Role-to-module mapping (R=Required, O=Optional, N=Not Applicable)
    mapping = {
        'Operator': ['R','R','R','N','N','R','R','R','O','R','O','R','O','R','R','N','N','N','N','N'],
        'Team Leader': ['R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','O','O','N'],
        'Supervisor': ['R','R','R','R','O','R','R','R','R','R','R','R','R','R','O','R','R','O','O','N'],
        'Technician': ['R','R','R','O','N','R','R','R','O','R','R','R','O','R','O','O','R','N','N','N'],
        'Engineer': ['R','R','R','O','O','R','R','R','R','R','R','R','R','R','O','O','R','N','N','N'],
        'CI Specialist': ['R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R'],
        'Manager': ['R','R','R','R','O','R','R','R','R','R','R','R','R','R','O','R','R','O','R','N'],
        'Plant Manager': ['R','R','R','R','O','R','O','O','R','R','R','R','O','O','N','O','R','O','R','N'],
        'Trainer': ['R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R','R']
    }

    # Headers
    ws.cell(row=1, column=1, value='Role').font = Font(bold=True)
    apply_header_style(ws.cell(row=1, column=1))
    for col, module in enumerate(modules, 2):
        cell = ws.cell(row=1, column=col, value=module)
        apply_header_style(cell)
        cell.alignment = Alignment(textRotation=90, horizontal='center', vertical='bottom')

    # Last column for completion %
    cell = ws.cell(row=1, column=len(modules)+2, value='% Complete')
    apply_header_style(cell)

    # Data
    for row_idx, role in enumerate(roles, 2):
        cell = ws.cell(row=row_idx, column=1, value=role)
        apply_cell_style(cell)

        # Determine role category
        if 'Operator' in role:
            role_map = mapping['Operator']
        elif 'Team Leader' in role:
            role_map = mapping['Team Leader']
        elif 'Supervisor' in role:
            role_map = mapping['Supervisor']
        elif 'Technician' in role:
            role_map = mapping['Technician']
        elif 'Engineer' in role:
            role_map = mapping['Engineer']
        elif 'CI Specialist' in role:
            role_map = mapping['CI Specialist']
        elif 'Manager' in role and 'Plant' not in role:
            role_map = mapping['Manager']
        elif 'Plant Manager' in role:
            role_map = mapping['Plant Manager']
        elif 'Trainer' in role:
            role_map = mapping['Trainer']
        else:
            role_map = ['O'] * len(modules)

        for col_idx, req in enumerate(role_map, 2):
            cell = ws.cell(row=row_idx, column=col_idx, value=req)
            apply_cell_style(cell)
            cell.alignment = Alignment(horizontal='center')
            if req == 'R':
                cell.fill = PatternFill(start_color=LIGHT_GREEN, end_color=LIGHT_GREEN, fill_type='solid')
            elif req == 'O':
                cell.fill = PatternFill(start_color=LIGHT_YELLOW, end_color=LIGHT_YELLOW, fill_type='solid')
            elif req == 'N':
                cell.fill = PatternFill(start_color=SST_LIGHT_GRAY, end_color=SST_LIGHT_GRAY, fill_type='solid')

        # Completion % formula
        cell = ws.cell(row=row_idx, column=len(modules)+2, value=0)
        apply_cell_style(cell)
        cell.alignment = Alignment(horizontal='center')

    # Column widths
    ws.column_dimensions['A'].width = 25
    for col in range(2, len(modules)+3):
        ws.column_dimensions[get_column_letter(col)].width = 4
    ws.column_dimensions[get_column_letter(len(modules)+2)].width = 12

    # Data validation
    ron_dv = DataValidation(type="list", formula1='"R,O,N"')
    ws.add_data_validation(ron_dv)
    ron_dv.add(f'B2:{get_column_letter(len(modules)+1)}{len(roles)+1}')

    # Freeze panes
    ws.freeze_panes = 'B2'

    # Row height for headers
    ws.row_dimensions[1].height = 100

    return ws

def create_kpi_tree(wb):
    """Create KPI tree with SQDCPE metrics"""
    ws = wb.create_sheet("KPI_Tree")

    # Headers
    headers = ['Category', 'Metric Name', 'Definition', 'Formula', 'Unit',
               'Owner', 'Frequency', 'Data Source', 'Baseline', 'Target',
               'Red Threshold', 'Yellow Threshold', 'Green Threshold', 'Tier Level']

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        apply_header_style(cell)

    # KPI Data
    kpis = [
        # SAFETY
        ('Safety', 'Recordable Incident Rate', 'OSHA recordable injuries per 200,000 hours worked',
         '(Recordables × 200,000) / Hours Worked', 'Rate', 'Safety Manager', 'Monthly',
         'EHS System', '2.5', '1.0', '>2.0', '1.0-2.0', '<1.0', 'Tier 3'),
        ('Safety', 'Good Catches', 'Near-miss reports submitted',
         'Count of Good Catch reports', 'Count', 'Team Leaders', 'Weekly',
         'Good Catch Log', '5/wk', '15/wk', '<5', '5-10', '>10', 'Tier 1/2'),
        ('Safety', 'JBO Completion', 'Job Breakdown Observations completed vs. required',
         '(JBOs Completed / JBOs Required) × 100', '%', 'Supervisors', 'Weekly',
         'JBO Log', '60%', '100%', '<80%', '80-95%', '>95%', 'Tier 2'),
        ('Safety', 'Days Since LTI', 'Calendar days since last Lost Time Injury',
         'Current Date - Last LTI Date', 'Days', 'Plant Manager', 'Daily',
         'EHS System', '45', '180', '<30', '30-90', '>90', 'Tier 3'),
        ('Safety', 'Safety Audit Score', 'Average score from safety audits',
         'Sum of Audit Scores / Number of Audits', '%', 'Safety Manager', 'Monthly',
         'Audit Records', '75%', '95%', '<80%', '80-90%', '>90%', 'Tier 3'),

        # QUALITY
        ('Quality', 'First Pass Yield', 'Units passing inspection without rework',
         '(Good Units / Total Units Inspected) × 100', '%', 'Quality Manager', 'Daily',
         'QMS/Inspection Data', '92%', '98%', '<95%', '95-97%', '>97%', 'Tier 2'),
        ('Quality', 'Customer Complaints', 'External customer quality complaints received',
         'Count of valid complaints', 'Count', 'Quality Manager', 'Monthly',
         'CRM/Complaint System', '10/mo', '3/mo', '>8', '4-8', '<4', 'Tier 3'),
        ('Quality', 'NCRs - Internal', 'Non-conformance reports generated internally',
         'Count of internal NCRs', 'Count', 'Quality Techs', 'Weekly',
         'NCR Log', '25/wk', '10/wk', '>20', '10-20', '<10', 'Tier 2'),
        ('Quality', 'Quality Escapes', 'Defects that left the department/plant',
         'Count of escapes', 'Count', 'Quality Manager', 'Weekly',
         'Escape Log', '5/wk', '0', '>3', '1-3', '0', 'Tier 3'),
        ('Quality', 'First Piece Approval Rate', 'First pieces approved on first inspection',
         '(First Pieces Approved / First Pieces Inspected) × 100', '%', 'Quality Techs', 'Daily',
         'FPI Log', '85%', '98%', '<90%', '90-95%', '>95%', 'Tier 1'),
        ('Quality', 'SPC Compliance', 'Processes with active SPC and in control',
         '(In-Control Processes / Total SPC Processes) × 100', '%', 'Quality Engineer', 'Weekly',
         'SPC System', '70%', '95%', '<80%', '80-90%', '>90%', 'Tier 2'),

        # DELIVERY
        ('Delivery', 'On-Time Shipment', 'Orders shipped on or before requested date',
         '(On-Time Orders / Total Orders) × 100', '%', 'Warehouse Manager', 'Daily',
         'ERP/WMS', '88%', '98%', '<92%', '92-96%', '>96%', 'Tier 3'),
        ('Delivery', 'Schedule Attainment', 'Actual production vs. scheduled production',
         '(Actual Units / Scheduled Units) × 100', '%', 'Production Manager', 'Daily',
         'Production Schedule', '85%', '98%', '<90%', '90-95%', '>95%', 'Tier 2'),
        ('Delivery', 'Changeover Time', 'Average time to change from one product to another',
         'Sum of Changeover Times / Number of Changeovers', 'Minutes', 'Supervisors', 'Daily',
         'Changeover Log', '45 min', '15 min', '>30', '15-30', '<15', 'Tier 1'),
        ('Delivery', 'Downtime - Unplanned', 'Equipment downtime not scheduled for maintenance',
         'Total Unplanned Downtime Minutes', 'Minutes', 'Production Manager', 'Daily',
         'Downtime Log', '120/day', '30/day', '>90', '30-90', '<30', 'Tier 2'),
        ('Delivery', 'Takt Time Adherence', 'Actual cycle time vs. takt time',
         '(Takt Time / Actual Cycle Time) × 100', '%', 'Team Leaders', 'Hourly',
         'Production Tracking', '90%', '100%', '<95%', '95-98%', '>98%', 'Tier 1'),
        ('Delivery', 'WIP Days', 'Days of work-in-process inventory',
         'WIP Value / Daily Throughput Value', 'Days', 'Production Manager', 'Weekly',
         'ERP/Inventory', '5 days', '2 days', '>4', '2-4', '<2', 'Tier 3'),

        # COST
        ('Cost', 'Scrap Rate', 'Scrap value as percentage of production value',
         '(Scrap Value / Total Production Value) × 100', '%', 'Production Manager', 'Weekly',
         'Scrap Log/ERP', '3.0%', '1.0%', '>2.5%', '1.0-2.5%', '<1.0%', 'Tier 2'),
        ('Cost', 'Overtime Hours', 'Overtime hours worked vs. total hours',
         '(OT Hours / Total Hours) × 100', '%', 'Production Manager', 'Weekly',
         'Payroll/Timekeeping', '12%', '5%', '>10%', '5-10%', '<5%', 'Tier 3'),
        ('Cost', 'Labor Efficiency', 'Earned hours vs. actual hours worked',
         '(Earned Hours / Actual Hours) × 100', '%', 'Production Manager', 'Daily',
         'Production Tracking', '85%', '95%', '<88%', '88-93%', '>93%', 'Tier 2'),
        ('Cost', 'Material Variance', 'Actual material usage vs. standard',
         '((Actual - Standard) / Standard) × 100', '%', 'Production Manager', 'Monthly',
         'ERP/BOM', '5%', '2%', '>4%', '2-4%', '<2%', 'Tier 3'),
        ('Cost', 'Energy Consumption', 'kWh per unit produced',
         'Total kWh / Units Produced', 'kWh/unit', 'Facilities', 'Monthly',
         'Utility Meters', 'TBD', '-10%', '>+5%', '0-5%', '<0%', 'Tier 3'),

        # PEOPLE
        ('People', 'Attendance Rate', 'Scheduled hours worked vs. scheduled hours',
         '(Hours Worked / Hours Scheduled) × 100', '%', 'Supervisors', 'Daily',
         'Timekeeping', '92%', '97%', '<94%', '94-96%', '>96%', 'Tier 2'),
        ('People', 'Training Completion', 'Required training completed on time',
         '(Completed Training / Required Training) × 100', '%', 'CI Manager', 'Monthly',
         'Training Matrix', '70%', '95%', '<80%', '80-90%', '>90%', 'Tier 3'),
        ('People', 'Skills Matrix Coverage', 'Critical skills with 2+ qualified operators',
         '(Covered Skills / Critical Skills) × 100', '%', 'Supervisors', 'Monthly',
         'Skills Matrix', '60%', '90%', '<70%', '70-85%', '>85%', 'Tier 2'),
        ('People', 'Suggestion Participation', 'Employees submitting suggestions',
         '(Employees with Suggestions / Total Employees) × 100', '%', 'CI Manager', 'Monthly',
         'Suggestion System', '10%', '40%', '<15%', '15-30%', '>30%', 'Tier 3'),
        ('People', 'TL Certification Rate', 'Team Leaders certified in SST-MES',
         '(Certified TLs / Total TLs) × 100', '%', 'CI Manager', 'Monthly',
         'Training Records', '0%', '100%', '<80%', '80-95%', '>95%', 'Tier 3'),

        # ENVIRONMENT
        ('Environment', 'Waste to Landfill', 'Waste sent to landfill vs. recycled',
         '(Landfill Waste / Total Waste) × 100', '%', 'Facilities', 'Monthly',
         'Waste Hauler Reports', '60%', '30%', '>50%', '30-50%', '<30%', 'Tier 3'),
        ('Environment', 'Recycling Rate', 'Material recycled vs. total waste',
         '(Recycled Material / Total Waste) × 100', '%', 'Facilities', 'Monthly',
         'Waste Hauler Reports', '40%', '70%', '<50%', '50-65%', '>65%', 'Tier 3'),
        ('Environment', 'Spill Incidents', 'Reportable spill events',
         'Count of spill incidents', 'Count', 'Safety Manager', 'Monthly',
         'EHS System', '2/mo', '0', '>1', '1', '0', 'Tier 3'),
        ('Environment', 'Water Consumption', 'Gallons per unit produced',
         'Total Gallons / Units Produced', 'Gal/unit', 'Facilities', 'Monthly',
         'Utility Meters', 'TBD', '-10%', '>+5%', '0-5%', '<0%', 'Tier 3'),
    ]

    for row_idx, kpi in enumerate(kpis, 2):
        for col_idx, value in enumerate(kpi, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            apply_cell_style(cell)

            # Color code by category
            if col_idx == 1:
                if value == 'Safety':
                    cell.fill = PatternFill(start_color="FF6666", end_color="FF6666", fill_type='solid')
                elif value == 'Quality':
                    cell.fill = PatternFill(start_color="66B2FF", end_color="66B2FF", fill_type='solid')
                elif value == 'Delivery':
                    cell.fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type='solid')
                elif value == 'Cost':
                    cell.fill = PatternFill(start_color="FFD700", end_color="FFD700", fill_type='solid')
                elif value == 'People':
                    cell.fill = PatternFill(start_color="DDA0DD", end_color="DDA0DD", fill_type='solid')
                elif value == 'Environment':
                    cell.fill = PatternFill(start_color="98FB98", end_color="98FB98", fill_type='solid')

    # Column widths
    widths = {'A': 12, 'B': 22, 'C': 45, 'D': 40, 'E': 8,
              'F': 18, 'G': 12, 'H': 18, 'I': 10, 'J': 10,
              'K': 15, 'L': 15, 'M': 15, 'N': 10}
    set_column_widths(ws, widths)

    # Freeze panes
    ws.freeze_panes = 'C2'

    return ws

def create_tier1_board(wb):
    """Create Tier 1 Board Template"""
    ws = wb.create_sheet("Tier1_Board_Template")

    # Title row
    for col in range(1, 13):
        cell = ws.cell(row=1, column=col)
        cell.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    ws.cell(row=1, column=1, value='TIER 1 DAILY MANAGEMENT BOARD')
    ws.cell(row=1, column=1).font = Font(bold=True, size=20, color=WHITE)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 40

    # Area/Shift info row
    ws.cell(row=2, column=1, value='Area:').font = Font(bold=True, size=11)
    ws.cell(row=2, column=2, value='________________')
    ws.cell(row=2, column=4, value='Shift:').font = Font(bold=True, size=11)
    ws.cell(row=2, column=5, value='___')
    ws.cell(row=2, column=7, value='Team Leader:').font = Font(bold=True, size=11)
    ws.cell(row=2, column=8, value='________________')
    ws.cell(row=2, column=10, value='Date:').font = Font(bold=True, size=11)
    ws.cell(row=2, column=11, value='___/___/______')

    # SQDCPE Headers
    sqdcpe = [
        ('S', 'SAFETY', 1, 'FF6666'),
        ('Q', 'QUALITY', 3, '66B2FF'),
        ('D', 'DELIVERY', 5, '90EE90'),
        ('C', 'COST', 7, 'FFD700'),
        ('P', 'PEOPLE', 9, 'DDA0DD'),
        ('E', 'ENVIRON', 11, '98FB98'),
    ]

    for letter, name, col, color in sqdcpe:
        cell = ws.cell(row=3, column=col, value=name)
        cell.font = Font(bold=True, size=12, color=SST_BLACK)
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = Border(left=Side(style='thick'), right=Side(style='thick'),
                            top=Side(style='thick'), bottom=Side(style='thick'))
        # Fill second column of pair
        cell2 = ws.cell(row=3, column=col+1)
        cell2.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
        cell2.border = Border(left=Side(style='thick'), right=Side(style='thick'),
                             top=Side(style='thick'), bottom=Side(style='thick'))
    ws.row_dimensions[3].height = 25

    # Content data for each section
    section_data = [
        ['Good Catches:', 'JBOs Due:', 'Near Misses:', 'Safety Topic:'],
        ['FPI Status:', 'NCRs Today:', 'Escapes:', 'Quality Alert:'],
        ['Target:', 'Actual:', 'Variance:', 'Downtime:'],
        ['Scrap $:', 'OT Hours:', 'Waste:', 'Notes:'],
        ['Attendance:', 'Training Due:', 'Recognition:', 'Positions:'],
        ['Recycling:', 'Spills:', 'Energy:', 'Notes:'],
    ]

    for sec_idx, labels in enumerate(section_data):
        col1 = sec_idx * 2 + 1
        for row_idx, label in enumerate(labels, 4):
            cell = ws.cell(row=row_idx, column=col1, value=label)
            cell.font = Font(size=9)
            apply_cell_style(cell)
            apply_cell_style(ws.cell(row=row_idx, column=col1+1))

    # Action Tracker header
    for col in range(1, 13):
        cell = ws.cell(row=9, column=col)
        cell.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    ws.cell(row=9, column=1, value='ACTION TRACKER')
    ws.cell(row=9, column=1).font = Font(bold=True, size=14, color=WHITE)
    ws.cell(row=9, column=1).alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[9].height = 25

    # Action tracker column headers (no merged cells)
    action_headers = ['#', 'Issue/Concern', '', '', 'Cat', 'Owner', '', 'Due', 'Status', '', 'Notes', '']
    for col, header in enumerate(action_headers, 1):
        cell = ws.cell(row=10, column=col, value=header)
        apply_header_style(cell)

    # Action tracker rows
    for row in range(11, 16):
        ws.cell(row=row, column=1, value=row-10)
        for col in range(1, 13):
            apply_cell_style(ws.cell(row=row, column=col))

    # Column widths
    ws.column_dimensions['A'].width = 4
    for col in range(2, 13):
        ws.column_dimensions[get_column_letter(col)].width = 10

    # Print setup
    ws.print_area = 'A1:L15'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = 17
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    return ws

def create_tier2_board(wb):
    """Create Tier 2 Board Template"""
    ws = wb.create_sheet("Tier2_Board_Template")

    # Title row (fill all cells in row 1)
    for col in range(1, 11):
        cell = ws.cell(row=1, column=col)
        cell.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    ws.cell(row=1, column=1, value='TIER 2 DEPARTMENT DAILY MANAGEMENT BOARD')
    ws.cell(row=1, column=1).font = Font(bold=True, size=18, color=WHITE)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 40

    # Department info row
    ws.cell(row=2, column=1, value='Department:').font = Font(bold=True)
    ws.cell(row=2, column=2, value='________________')
    ws.cell(row=2, column=4, value='Manager:').font = Font(bold=True)
    ws.cell(row=2, column=5, value='________________')
    ws.cell(row=2, column=7, value='Date:').font = Font(bold=True)
    ws.cell(row=2, column=8, value='___/___/______')

    # SQDCPE Summary header
    for col in range(1, 11):
        cell = ws.cell(row=3, column=col)
        cell.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    ws.cell(row=3, column=1, value='SQDCPE DAILY SUMMARY')
    ws.cell(row=3, column=1).font = Font(bold=True, size=14, color=WHITE)
    ws.row_dimensions[3].height = 25

    # Metric summary table headers
    summary_headers = ['Metric', 'Target', 'Actual', 'Status', 'Trend']
    for col, header in enumerate(summary_headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        apply_header_style(cell)

    metrics = [
        ('Safety - Good Catches', '3/day', '', '', ''),
        ('Quality - FPY', '97%', '', '', ''),
        ('Delivery - Schedule Att.', '95%', '', '', ''),
        ('Cost - Scrap Rate', '<1.5%', '', '', ''),
        ('People - Attendance', '96%', '', '', ''),
        ('Environment - Recycling', '60%', '', '', ''),
    ]

    for row_idx, metric in enumerate(metrics, 5):
        for col_idx, value in enumerate(metric, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            apply_cell_style(cell)

    # Escalation Tracker header
    for col in range(1, 11):
        cell = ws.cell(row=12, column=col)
        cell.fill = PatternFill(start_color="CC0000", end_color="CC0000", fill_type='solid')
    ws.cell(row=12, column=1, value='ESCALATION TRACKER (From Tier 1)')
    ws.cell(row=12, column=1).font = Font(bold=True, size=12, color=WHITE)
    ws.row_dimensions[12].height = 25

    esc_headers = ['#', 'Area', 'Issue', 'Category', 'Escalated By', 'Time', 'Status', 'Resolution', '', '']
    for col, header in enumerate(esc_headers, 1):
        cell = ws.cell(row=13, column=col, value=header)
        apply_header_style(cell)

    for row in range(14, 19):
        ws.cell(row=row, column=1, value=row-13)
        for col in range(1, 11):
            apply_cell_style(ws.cell(row=row, column=col))

    # Cross-functional Issues header
    for col in range(1, 11):
        cell = ws.cell(row=20, column=col)
        cell.fill = PatternFill(start_color="0066CC", end_color="0066CC", fill_type='solid')
    ws.cell(row=20, column=1, value='CROSS-FUNCTIONAL ISSUES (Maintenance, Quality, Engineering)')
    ws.cell(row=20, column=1).font = Font(bold=True, size=12, color=WHITE)
    ws.row_dimensions[20].height = 25

    xf_headers = ['#', 'Issue', 'Function', 'Owner', 'Due', 'Status', 'Notes', '', '', '']
    for col, header in enumerate(xf_headers, 1):
        cell = ws.cell(row=21, column=col, value=header)
        apply_header_style(cell)

    for row in range(22, 27):
        ws.cell(row=row, column=1, value=row-21)
        for col in range(1, 11):
            apply_cell_style(ws.cell(row=row, column=col))

    # Column widths
    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 25
    for col in range(4, 11):
        ws.column_dimensions[get_column_letter(col)].width = 12

    # Print setup
    ws.print_area = 'A1:J27'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = 17

    return ws

def create_5s_audit(wb):
    """Create 5S Audit sheet"""
    ws = wb.create_sheet("5S_Audit")

    # Title
    ws.merge_cells('A1:G1')
    title = ws.cell(row=1, column=1, value='5S WORKPLACE AUDIT')
    title.font = Font(bold=True, size=18, color=WHITE)
    title.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 35

    # Info section
    info = [
        ('Area:', '', 'Date:', ''),
        ('Auditor:', '', 'Shift:', ''),
    ]

    row = 2
    for info_row in info:
        ws.cell(row=row, column=1, value=info_row[0]).font = Font(bold=True)
        ws.cell(row=row, column=3, value=info_row[2]).font = Font(bold=True)
        row += 1

    # Scoring Legend
    ws.merge_cells('A5:G5')
    legend = ws.cell(row=5, column=1, value='SCORING: 0=Not Implemented | 1=Started | 2=Partial | 3=Mostly | 4=Fully Compliant')
    legend.font = Font(italic=True)

    # Audit sections
    sections = {
        'SORT (Seiri) - Remove unnecessary items': [
            'Only necessary items are present in the work area',
            'Red tag area is maintained and items are dispositioned',
            'Personal items are stored appropriately',
            'No obsolete documents, tools, or materials visible',
            'Inventory levels are within defined min/max',
        ],
        'SET IN ORDER (Seiton) - Organize remaining items': [
            'All items have a designated, labeled location',
            'Shadow boards or outlines are used for tools',
            'Aisles and walkways are clearly marked',
            'Frequently used items are within easy reach',
            'FIFO is visually managed for materials',
        ],
        'SHINE (Seiso) - Clean and inspect': [
            'Work area is clean and free of debris',
            'Equipment is clean and well-maintained',
            'Cleaning schedules are posted and followed',
            'Cleaning supplies are available and organized',
            'Abnormalities are visible (no hidden problems)',
        ],
        'STANDARDIZE (Seiketsu) - Create standards': [
            'Visual standards are posted (photos, diagrams)',
            'Standard work is documented and current',
            '5S responsibilities are assigned and understood',
            'Audit schedule is posted and followed',
            'Best practices are shared across shifts',
        ],
        'SUSTAIN (Shitsuke) - Maintain and improve': [
            'Regular 5S audits are conducted',
            'Audit results are posted and reviewed',
            'Corrective actions are completed on time',
            'Team is engaged in continuous improvement',
            'Management regularly participates in 5S walks',
        ],
    }

    row = 7
    for section, questions in sections.items():
        # Section header
        ws.merge_cells(f'A{row}:F{row}')
        header = ws.cell(row=row, column=1, value=section)
        header.font = Font(bold=True, size=12, color=WHITE)
        header.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
        ws.cell(row=row, column=7, value='Score')
        apply_header_style(ws.cell(row=row, column=7))
        row += 1

        for q in questions:
            ws.merge_cells(f'A{row}:F{row}')
            ws.cell(row=row, column=1, value=q)
            apply_cell_style(ws.cell(row=row, column=1))
            apply_cell_style(ws.cell(row=row, column=7))
            row += 1

        # Subtotal
        ws.merge_cells(f'A{row}:F{row}')
        ws.cell(row=row, column=1, value=f'{section.split(" ")[0]} Subtotal:').font = Font(bold=True)
        ws.cell(row=row, column=7, value='=SUM(G' + str(row-5) + ':G' + str(row-1) + ')')
        apply_cell_style(ws.cell(row=row, column=7))
        row += 1

    # Total Score
    ws.merge_cells(f'A{row}:F{row}')
    total = ws.cell(row=row, column=1, value='TOTAL SCORE (out of 100):')
    total.font = Font(bold=True, size=14)
    ws.cell(row=row, column=7).font = Font(bold=True, size=14)
    row += 2

    # Comments section
    ws.merge_cells(f'A{row}:G{row}')
    ws.cell(row=row, column=1, value='COMMENTS / OBSERVATIONS:').font = Font(bold=True)
    row += 1
    for _ in range(4):
        ws.merge_cells(f'A{row}:G{row}')
        apply_cell_style(ws.cell(row=row, column=1))
        ws.row_dimensions[row].height = 25
        row += 1

    # Signatures
    ws.cell(row=row, column=1, value='Auditor Signature:').font = Font(bold=True)
    ws.cell(row=row, column=5, value='Area Lead Signature:').font = Font(bold=True)

    # Data validation for scores
    score_dv = DataValidation(type="list", formula1='"0,1,2,3,4"')
    ws.add_data_validation(score_dv)
    score_dv.add('G8:G37')

    # Column widths
    for col in range(1, 7):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.column_dimensions['G'].width = 8

    # Print setup
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToPage = True

    return ws

def create_lpa_audit(wb):
    """Create Layered Process Audit sheet"""
    ws = wb.create_sheet("LPA_Audit")

    # Title
    ws.merge_cells('A1:H1')
    title = ws.cell(row=1, column=1, value='LAYERED PROCESS AUDIT (LPA)')
    title.font = Font(bold=True, size=18, color=WHITE)
    title.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 35

    # Info
    info_labels = ['Area:', 'Process:', 'Auditor:', 'Auditor Level:', 'Date:', 'Shift:']
    for idx, label in enumerate(info_labels):
        ws.cell(row=2, column=idx+1, value=label).font = Font(bold=True, size=10)

    # Auditor Level Legend
    ws.merge_cells('A4:H4')
    legend = ws.cell(row=4, column=1, value='AUDITOR LEVELS: L1=Operator | L2=Team Leader | L3=Supervisor | L4=Manager/Director')
    legend.font = Font(italic=True, size=10)

    # Audit Questions by Category
    categories = {
        'SAFETY': [
            ('PPE worn correctly (eyes, ears, gloves, shoes)', 'L1,L2,L3,L4'),
            ('Lockout/tagout procedures followed', 'L2,L3,L4'),
            ('Guards and safety devices in place and functional', 'L1,L2,L3,L4'),
            ('Emergency exits and equipment accessible', 'L3,L4'),
            ('Hazardous materials properly stored/labeled', 'L2,L3,L4'),
        ],
        'QUALITY': [
            ('First piece inspection completed and documented', 'L1,L2,L3,L4'),
            ('Current revision of work instructions at station', 'L1,L2,L3'),
            ('Inspection gages calibrated and within date', 'L2,L3,L4'),
            ('Non-conforming material properly segregated', 'L1,L2,L3,L4'),
            ('SPC charts current and in control', 'L2,L3,L4'),
        ],
        'PROCESS': [
            ('Operator following standard work sequence', 'L1,L2,L3,L4'),
            ('Correct tools and equipment being used', 'L1,L2,L3'),
            ('Process parameters within specification', 'L2,L3,L4'),
            ('Changeover checklist completed', 'L2,L3'),
            ('Visual controls in place and being used', 'L1,L2,L3,L4'),
        ],
        'DOCUMENTATION': [
            ('Production records completed accurately', 'L1,L2,L3'),
            ('Downtime/Andon logs current', 'L2,L3'),
            ('Training records up to date', 'L3,L4'),
            ('Audit findings from previous week addressed', 'L3,L4'),
            ('Tier boards current (within 24 hours)', 'L2,L3,L4'),
        ],
    }

    headers = ['#', 'Question', 'Audit Levels', 'OK', 'Not OK', 'N/A', 'Notes']
    row = 6
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        apply_header_style(cell)

    row = 7
    q_num = 1
    for category, questions in categories.items():
        # Category header
        ws.merge_cells(f'A{row}:H{row}')
        cat_cell = ws.cell(row=row, column=1, value=category)
        cat_cell.font = Font(bold=True, size=12, color=WHITE)
        cat_cell.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
        row += 1

        for question, levels in questions:
            ws.cell(row=row, column=1, value=q_num)
            ws.cell(row=row, column=2, value=question)
            ws.cell(row=row, column=3, value=levels)
            for col in range(1, 8):
                apply_cell_style(ws.cell(row=row, column=col))
            q_num += 1
            row += 1

    # Summary section
    row += 1
    ws.merge_cells(f'A{row}:H{row}')
    ws.cell(row=row, column=1, value='SUMMARY').font = Font(bold=True, size=12)
    row += 1

    summary_items = ['Total OK:', 'Total Not OK:', 'Score %:', 'Corrective Actions Required:']
    for item in summary_items:
        ws.cell(row=row, column=1, value=item).font = Font(bold=True)
        apply_cell_style(ws.cell(row=row, column=2))
        row += 1

    # Signatures
    row += 1
    ws.cell(row=row, column=1, value='Auditor Signature:').font = Font(bold=True)
    ws.cell(row=row, column=5, value='Auditee Signature:').font = Font(bold=True)

    # Data validation
    okna_dv = DataValidation(type="list", formula1='"X"')
    ws.add_data_validation(okna_dv)
    okna_dv.add(f'D7:F{row-5}')

    # Column widths
    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 45
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 8
    ws.column_dimensions['F'].width = 6
    ws.column_dimensions['G'].width = 6
    ws.column_dimensions['H'].width = 20

    return ws

def create_a3_template(wb):
    """Create A3 Problem Solving Template"""
    ws = wb.create_sheet("A3_Template")

    # Title
    ws.merge_cells('A1:L1')
    title = ws.cell(row=1, column=1, value='A3 PROBLEM SOLVING REPORT')
    title.font = Font(bold=True, size=18, color=WHITE)
    title.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 35

    # Header info
    headers_row2 = [('Title:', 'A2:D2'), ('Owner:', 'E2:F2'), ('Date:', 'G2:H2'), ('Status:', 'I2:J2'), ('A3 #:', 'K2:L2')]
    for label, merge_range in headers_row2:
        ws.merge_cells(merge_range)
        start_col = merge_range.split(':')[0]
        col_num = ord(start_col[0]) - 64
        ws.cell(row=2, column=col_num, value=label).font = Font(bold=True)

    # Left Side - Problem Definition
    row = 4

    # 1. Background
    ws.merge_cells(f'A{row}:F{row}')
    bg = ws.cell(row=row, column=1, value='1. BACKGROUND (Why is this important?)')
    bg.font = Font(bold=True, color=WHITE)
    bg.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    row += 1
    ws.merge_cells(f'A{row}:F{row+2}')
    apply_cell_style(ws.cell(row=row, column=1))
    ws.row_dimensions[row].height = 60
    row += 3

    # 2. Current Condition
    ws.merge_cells(f'A{row}:F{row}')
    cc = ws.cell(row=row, column=1, value='2. CURRENT CONDITION (What is happening now?)')
    cc.font = Font(bold=True, color=WHITE)
    cc.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    row += 1
    ws.merge_cells(f'A{row}:F{row+3}')
    apply_cell_style(ws.cell(row=row, column=1))
    ws.row_dimensions[row].height = 80
    row += 4

    # 3. Goal
    ws.merge_cells(f'A{row}:F{row}')
    goal = ws.cell(row=row, column=1, value='3. GOAL / TARGET CONDITION (What should be happening?)')
    goal.font = Font(bold=True, color=WHITE)
    goal.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    row += 1
    ws.merge_cells(f'A{row}:F{row+1}')
    apply_cell_style(ws.cell(row=row, column=1))
    ws.row_dimensions[row].height = 40
    row += 2

    # 4. Root Cause Analysis
    ws.merge_cells(f'A{row}:F{row}')
    rca = ws.cell(row=row, column=1, value='4. ROOT CAUSE ANALYSIS (5-Why / Fishbone)')
    rca.font = Font(bold=True, color=WHITE)
    rca.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    row += 1
    ws.merge_cells(f'A{row}:F{row+4}')
    apply_cell_style(ws.cell(row=row, column=1))
    ws.row_dimensions[row].height = 100

    # Right Side - Countermeasures and Follow-up
    row = 4

    # 5. Countermeasures
    ws.merge_cells(f'G{row}:L{row}')
    cm = ws.cell(row=row, column=7, value='5. COUNTERMEASURES (What will we do?)')
    cm.font = Font(bold=True, color=WHITE)
    cm.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    row += 1

    # Countermeasure table
    cm_headers = ['#', 'Action', 'Owner', 'Due', 'Status']
    cm_cols = [7, 8, 10, 11, 12]
    for col, header in zip(cm_cols, cm_headers):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = Font(bold=True, size=9)
        apply_cell_style(cell)
    row += 1

    for i in range(1, 6):
        ws.cell(row=row, column=7, value=i)
        for col in cm_cols:
            apply_cell_style(ws.cell(row=row, column=col))
        row += 1

    row += 1

    # 6. Implementation Plan
    ws.merge_cells(f'G{row}:L{row}')
    ip = ws.cell(row=row, column=7, value='6. IMPLEMENTATION PLAN')
    ip.font = Font(bold=True, color=WHITE)
    ip.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    row += 1
    ws.merge_cells(f'G{row}:L{row+1}')
    apply_cell_style(ws.cell(row=row, column=7))
    ws.row_dimensions[row].height = 40
    row += 2

    # 7. Results
    ws.merge_cells(f'G{row}:L{row}')
    res = ws.cell(row=row, column=7, value='7. RESULTS (Did it work?)')
    res.font = Font(bold=True, color=WHITE)
    res.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    row += 1
    ws.merge_cells(f'G{row}:L{row+1}')
    apply_cell_style(ws.cell(row=row, column=7))
    ws.row_dimensions[row].height = 40
    row += 2

    # 8. Follow-up
    ws.merge_cells(f'G{row}:L{row}')
    fu = ws.cell(row=row, column=7, value='8. FOLLOW-UP & STANDARDIZATION')
    fu.font = Font(bold=True, color=WHITE)
    fu.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')
    row += 1
    ws.merge_cells(f'G{row}:L{row+1}')
    apply_cell_style(ws.cell(row=row, column=7))

    # Column widths
    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = 12

    # Print setup for 11x17
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = 17
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    return ws

def create_andon_log(wb):
    """Create Andon Log sheet"""
    ws = wb.create_sheet("Andon_Log")

    # Title
    ws.merge_cells('A1:M1')
    title = ws.cell(row=1, column=1, value='ANDON EVENT LOG')
    title.font = Font(bold=True, size=18, color=WHITE)
    title.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 35

    # Headers
    headers = ['Date', 'Time', 'Shift', 'Area', 'Machine/Cell', 'Andon Type',
               'Issue Description', 'Response Time (min)', 'Responder',
               'Root Cause', 'Countermeasure', 'Status', 'Follow-up Required']

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col, value=header)
        apply_header_style(cell)

    # Sample data rows (empty for use)
    for row in range(3, 53):
        for col in range(1, 14):
            apply_cell_style(ws.cell(row=row, column=col))

    # Data validations
    shift_dv = DataValidation(type="list", formula1='"1st,2nd,3rd"')
    ws.add_data_validation(shift_dv)
    shift_dv.add('C3:C52')

    area_dv = DataValidation(type="list", formula1='"Press,Laser,Welding,Assembly,Packaging,Warehouse"')
    ws.add_data_validation(area_dv)
    area_dv.add('D3:D52')

    type_dv = DataValidation(type="list", formula1='"Safety,Quality,Equipment,Material,Process,Other"')
    ws.add_data_validation(type_dv)
    type_dv.add('F3:F52')

    status_dv = DataValidation(type="list", formula1='"Open,In Progress,Closed,Escalated"')
    ws.add_data_validation(status_dv)
    status_dv.add('L3:L52')

    yn_dv = DataValidation(type="list", formula1='"Yes,No"')
    ws.add_data_validation(yn_dv)
    yn_dv.add('M3:M52')

    # Column widths
    widths = {'A': 10, 'B': 8, 'C': 6, 'D': 12, 'E': 15, 'F': 12,
              'G': 30, 'H': 15, 'I': 12, 'J': 25, 'K': 25, 'L': 10, 'M': 15}
    set_column_widths(ws, widths)

    # Freeze panes
    ws.freeze_panes = 'A3'

    return ws

def create_reaction_plan(wb):
    """Create Reaction Plan matrix"""
    ws = wb.create_sheet("Reaction_Plan")

    # Title
    ws.merge_cells('A1:G1')
    title = ws.cell(row=1, column=1, value='ABNORMALITY REACTION PLAN')
    title.font = Font(bold=True, size=18, color=WHITE)
    title.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 35

    # Headers
    headers = ['Metric', 'Green (Target)', 'Yellow (Caution)', 'Red (Action Required)',
               'Immediate Action', 'Escalation Path', 'Documentation']

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col, value=header)
        apply_header_style(cell)

    # Reaction plan data
    plans = [
        ('Hourly Production',
         '≥95% of target', '85-94% of target', '<85% of target',
         'Check for material, operator, equipment issues. Verify standard work.',
         'If not recovered in 1 hour → Supervisor → Production Manager',
         'Log in downtime tracker, note cause'),

        ('First Piece Inspection',
         'Pass on 1st check', 'Pass on 2nd check', 'Fail 2nd check',
         'Stop production, verify setup, check tooling, review work instruction',
         'Quality Tech → Quality Engineer → Stop line authority',
         'NCR if product suspect, FPI log entry'),

        ('Safety Incident',
         'No incidents', 'Near-miss/Good Catch', 'Injury or illness',
         'STOP work, secure area, first aid, notify supervisor immediately',
         'Supervisor → Safety Manager → Plant Manager → EHS Director',
         'Good Catch form, Incident report, Investigation'),

        ('Equipment Downtime',
         '<15 min/shift', '15-45 min/shift', '>45 min/shift',
         'Operator troubleshooting → Andon → Maintenance call',
         'Team Leader → Maintenance Tech → Maintenance Supervisor',
         'Downtime log, Work order, Root cause if >30 min'),

        ('Quality Escape',
         '0 escapes', 'Caught at next station', 'Escaped to customer',
         'Stop shipment, sort/contain, notify downstream, investigate',
         'Quality Manager → Plant Manager → Customer notification',
         'NCR, Containment record, 8D report'),

        ('Attendance',
         '≥97%', '94-96%', '<94%',
         'Reassign tasks, adjust line balance, prioritize work',
         'Team Leader → Supervisor → Production Manager',
         'Attendance log, shift report'),

        ('Changeover Time',
         '≤15 min', '16-30 min', '>30 min',
         'Observe changeover, identify delays, support team',
         'If repeated → CI Specialist → SMED event',
         'Changeover log, time study'),

        ('Scrap Rate',
         '<1%', '1-2%', '>2%',
         'Inspect setup, check material, verify process parameters',
         'Quality Tech → Process Engineer → Production Manager',
         'Scrap log, Pareto, investigation if >$500'),
    ]

    for row_idx, plan in enumerate(plans, 3):
        for col_idx, value in enumerate(plan, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            apply_cell_style(cell)
            if col_idx == 2:
                cell.fill = PatternFill(start_color=LIGHT_GREEN, end_color=LIGHT_GREEN, fill_type='solid')
            elif col_idx == 3:
                cell.fill = PatternFill(start_color=LIGHT_YELLOW, end_color=LIGHT_YELLOW, fill_type='solid')
            elif col_idx == 4:
                cell.fill = PatternFill(start_color=LIGHT_RED, end_color=LIGHT_RED, fill_type='solid')

    # Column widths
    widths = {'A': 20, 'B': 18, 'C': 18, 'D': 20, 'E': 40, 'F': 35, 'G': 30}
    set_column_widths(ws, widths)

    # Freeze panes
    ws.freeze_panes = 'B3'

    return ws

def create_smed_worksheet(wb):
    """Create SMED analysis worksheet"""
    ws = wb.create_sheet("SMED_Worksheet")

    # Title
    ws.merge_cells('A1:J1')
    title = ws.cell(row=1, column=1, value='SMED (Single-Minute Exchange of Die) ANALYSIS WORKSHEET')
    title.font = Font(bold=True, size=18, color=WHITE)
    title.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 35

    # Header info
    info = [
        ('Machine/Line:', 'A2', 'B2'),
        ('Product From:', 'C2', 'D2'),
        ('Product To:', 'E2', 'F2'),
        ('Date:', 'G2', 'H2'),
        ('Observer:', 'I2', 'J2'),
    ]

    for label, label_cell, value_cell in info:
        ws[label_cell] = label
        ws[label_cell].font = Font(bold=True)
        apply_cell_style(ws[value_cell])

    # Current State section
    ws.merge_cells('A4:J4')
    cs = ws.cell(row=4, column=1, value='CURRENT STATE OBSERVATION')
    cs.font = Font(bold=True, size=14, color=WHITE)
    cs.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')

    # Current state headers
    cs_headers = ['Step #', 'Task Description', 'Start Time', 'End Time', 'Duration (sec)',
                  'Internal (I) / External (E)', 'Value Add (VA) / Non-VA', 'Walk Distance (ft)',
                  'Wait Time (sec)', 'Notes/Observations']

    for col, header in enumerate(cs_headers, 1):
        cell = ws.cell(row=5, column=col, value=header)
        apply_header_style(cell)

    # Data rows for current state
    for row in range(6, 26):
        ws.cell(row=row, column=1, value=row-5)
        for col in range(1, 11):
            apply_cell_style(ws.cell(row=row, column=col))

    # Summary row
    ws.merge_cells('A26:B26')
    ws.cell(row=26, column=1, value='CURRENT STATE TOTALS:').font = Font(bold=True)
    for col in [5, 8, 9]:
        apply_cell_style(ws.cell(row=26, column=col))

    # Data validations
    ie_dv = DataValidation(type="list", formula1='"I,E"')
    ws.add_data_validation(ie_dv)
    ie_dv.add('F6:F25')

    va_dv = DataValidation(type="list", formula1='"VA,NVA"')
    ws.add_data_validation(va_dv)
    va_dv.add('G6:G25')

    # Improvement Section
    ws.merge_cells('A28:J28')
    imp = ws.cell(row=28, column=1, value='IMPROVEMENT IDEAS')
    imp.font = Font(bold=True, size=14, color=WHITE)
    imp.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')

    imp_headers = ['#', 'Step Affected', 'Improvement Idea', 'Convert I→E?', 'Eliminate?',
                   'Estimated Savings (sec)', 'Owner', 'Due Date', 'Status', 'Notes']

    for col, header in enumerate(imp_headers, 1):
        cell = ws.cell(row=29, column=col, value=header)
        apply_header_style(cell)

    for row in range(30, 40):
        ws.cell(row=row, column=1, value=row-29)
        for col in range(1, 11):
            apply_cell_style(ws.cell(row=row, column=col))

    # Target State Summary
    ws.merge_cells('A41:J41')
    ts = ws.cell(row=41, column=1, value='TARGET STATE SUMMARY')
    ts.font = Font(bold=True, size=14, color=WHITE)
    ts.fill = PatternFill(start_color=SST_GRAY, end_color=SST_GRAY, fill_type='solid')

    summary_items = [
        ('Current Changeover Time:', '', 'minutes'),
        ('Internal Time (Machine Stopped):', '', 'minutes'),
        ('External Time (Machine Running):', '', 'minutes'),
        ('Target Changeover Time:', '', 'minutes'),
        ('Improvement Percentage:', '', '%'),
    ]

    for idx, (label, value, unit) in enumerate(summary_items):
        row = 42 + idx
        ws.cell(row=row, column=1, value=label).font = Font(bold=True)
        apply_cell_style(ws.cell(row=row, column=2))
        ws.cell(row=row, column=3, value=unit)

    # Column widths
    widths = {'A': 8, 'B': 30, 'C': 12, 'D': 12, 'E': 15,
              'F': 20, 'G': 18, 'H': 15, 'I': 15, 'J': 25}
    set_column_widths(ws, widths)

    return ws

def create_skills_matrix(wb):
    """Create Skills Matrix sheet"""
    ws = wb.create_sheet("Skills_Matrix")

    # Title
    ws.merge_cells('A1:P1')
    title = ws.cell(row=1, column=1, value='SKILLS MATRIX — RIVERSIDE PRODUCTION')
    title.font = Font(bold=True, size=18, color=WHITE)
    title.fill = PatternFill(start_color=SST_ORANGE, end_color=SST_ORANGE, fill_type='solid')
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 35

    # Area info
    ws.cell(row=2, column=1, value='Area:').font = Font(bold=True)
    ws.cell(row=2, column=3, value='Supervisor:').font = Font(bold=True)
    ws.cell(row=2, column=5, value='Last Updated:').font = Font(bold=True)

    # Legend
    ws.merge_cells('A3:P3')
    legend = ws.cell(row=3, column=1,
        value='SKILL LEVELS: 0=No Exposure | 1=In Training | 2=Can Perform with Support | 3=Fully Competent | 4=Can Train Others')
    legend.font = Font(italic=True, size=10)

    # Skills (columns) - Example for Press area
    skills = [
        'Press Setup',
        'Press Operation',
        'Turret Programming',
        'Brake Setup',
        'First Piece Insp.',
        'SPC Charting',
        'Changeover',
        'Andon Response',
        'Basic PM',
        'Forklift',
        'Quality Check',
        'Pack/Label',
    ]

    # Headers
    ws.cell(row=4, column=1, value='Employee Name').font = Font(bold=True)
    ws.cell(row=4, column=2, value='Badge #').font = Font(bold=True)
    apply_header_style(ws.cell(row=4, column=1))
    apply_header_style(ws.cell(row=4, column=2))

    for col, skill in enumerate(skills, 3):
        cell = ws.cell(row=4, column=col, value=skill)
        apply_header_style(cell)
        cell.alignment = Alignment(textRotation=90, horizontal='center', vertical='bottom')

    # Summary columns
    ws.cell(row=4, column=len(skills)+3, value='Avg Level').font = Font(bold=True)
    ws.cell(row=4, column=len(skills)+4, value='Critical Gaps').font = Font(bold=True)
    apply_header_style(ws.cell(row=4, column=len(skills)+3))
    apply_header_style(ws.cell(row=4, column=len(skills)+4))

    # Employee rows
    employees = [
        ('Smith, John', '12345'),
        ('Garcia, Maria', '12346'),
        ('Johnson, David', '12347'),
        ('Williams, Sarah', '12348'),
        ('Brown, Michael', '12349'),
        ('Jones, Jennifer', '12350'),
        ('Miller, Robert', '12351'),
        ('Davis, Lisa', '12352'),
        ('Rodriguez, Carlos', '12353'),
        ('Martinez, Ana', '12354'),
    ]

    for row_idx, (name, badge) in enumerate(employees, 5):
        ws.cell(row=row_idx, column=1, value=name)
        ws.cell(row=row_idx, column=2, value=badge)
        apply_cell_style(ws.cell(row=row_idx, column=1))
        apply_cell_style(ws.cell(row=row_idx, column=2))

        for col in range(3, len(skills)+5):
            apply_cell_style(ws.cell(row=row_idx, column=col))

    # Coverage summary row
    summary_row = 5 + len(employees)
    ws.cell(row=summary_row, column=1, value='COVERAGE COUNT (Level 3+):').font = Font(bold=True)
    for col in range(3, len(skills)+3):
        apply_cell_style(ws.cell(row=summary_row, column=col))

    # Risk row
    risk_row = summary_row + 1
    ws.cell(row=risk_row, column=1, value='RISK STATUS:').font = Font(bold=True)
    for col in range(3, len(skills)+3):
        apply_cell_style(ws.cell(row=risk_row, column=col))

    # Data validation for skill levels
    skill_dv = DataValidation(type="list", formula1='"0,1,2,3,4"')
    ws.add_data_validation(skill_dv)
    skill_dv.add(f'C5:{get_column_letter(len(skills)+2)}{4+len(employees)}')

    # Conditional formatting for skill levels
    # Red for 0-1, Yellow for 2, Green for 3-4
    for col in range(3, len(skills)+3):
        col_letter = get_column_letter(col)
        ws.conditional_formatting.add(f'{col_letter}5:{col_letter}{4+len(employees)}',
            FormulaRule(formula=[f'{col_letter}5<=1'], fill=PatternFill(bgColor=LIGHT_RED)))
        ws.conditional_formatting.add(f'{col_letter}5:{col_letter}{4+len(employees)}',
            FormulaRule(formula=[f'{col_letter}5=2'], fill=PatternFill(bgColor=LIGHT_YELLOW)))
        ws.conditional_formatting.add(f'{col_letter}5:{col_letter}{4+len(employees)}',
            FormulaRule(formula=[f'{col_letter}5>=3'], fill=PatternFill(bgColor=LIGHT_GREEN)))

    # Column widths
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 10
    for col in range(3, len(skills)+5):
        ws.column_dimensions[get_column_letter(col)].width = 5

    # Row height for headers
    ws.row_dimensions[4].height = 80

    # Freeze panes
    ws.freeze_panes = 'C5'

    return ws

def main():
    """Generate the complete SST-MES System Workbook"""
    print("Building SST_MES_System_Workbook.xlsx...")

    wb = Workbook()

    # Remove default sheet
    wb.remove(wb.active)

    # Create all sheets
    print("  Creating 30W_Rollout...")
    create_30w_rollout(wb)

    print("  Creating Training_Matrix...")
    create_training_matrix(wb)

    print("  Creating KPI_Tree...")
    create_kpi_tree(wb)

    print("  Creating Tier1_Board_Template...")
    create_tier1_board(wb)

    print("  Creating Tier2_Board_Template...")
    create_tier2_board(wb)

    print("  Creating 5S_Audit...")
    create_5s_audit(wb)

    print("  Creating LPA_Audit...")
    create_lpa_audit(wb)

    print("  Creating A3_Template...")
    create_a3_template(wb)

    print("  Creating Andon_Log...")
    create_andon_log(wb)

    print("  Creating Reaction_Plan...")
    create_reaction_plan(wb)

    print("  Creating SMED_Worksheet...")
    create_smed_worksheet(wb)

    print("  Creating Skills_Matrix...")
    create_skills_matrix(wb)

    # Save workbook
    output_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'SST_MES_System_Workbook.xlsx')
    wb.save(output_path)
    print(f"  Saved: {output_path}")

    return output_path

if __name__ == '__main__':
    main()
