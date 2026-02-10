# SST Manufacturing Execution System (SST-MES) — ARCHITECTURE DOCUMENT

**Company:** Simpson Strong-Tie
**Plant/Branch:** Riverside, CA
**Rollout Start Date:** Week of February 16, 2026 (Week 1 = Monday, February 16, 2026)
**Build Version:** 1.0.0-GODMODE
**Build Date:** February 1, 2026

---

## FILE STRUCTURE

```
./sst_mes_godmode/
├── ARCHITECTURE.md                      (this file)
├── README.md                            (deployment guide)
├── SST_MES_Train-the-Trainer.pptx       (trainer certification program)
├── SST_MES_Team_Leader_Academy.pptx     (team leader development program)
├── SST_MES_System_Workbook.xlsx         (operational workbook)
├── SST_MES_Playbook.pdf                 (system playbook)
├── assets/
│   ├── tps_house_diagram.png
│   ├── tier_escalation_flow.png
│   ├── pdca_loop.png
│   ├── andon_response_flow.png
│   └── training_pipeline.png
├── templates/
│   └── (print-ready templates extracted from workbook)
├── scripts/
│   └── build_system.py                  (generation scripts)
└── .venv/                               (Python virtual environment)
```

---

## DELIVERABLE 1: SST_MES_Train-the-Trainer.pptx

### PURPOSE
Build internal trainers who can deploy, facilitate, and sustain the SST Manufacturing Execution System without external consultants.

### TABLE OF CONTENTS

| Slide # | Section | Title | Content Summary |
|---------|---------|-------|-----------------|
| 1 | Cover | SST Manufacturing Execution System: Train-the-Trainer Certification | Title, logo placeholder, version, date |
| 2 | Agenda | Program Agenda | Full agenda overview |
| 3 | Pre-Assessment | Pre-Assessment Instructions | 10-question assessment launch |
| 4-13 | Pre-Assessment | Questions 1-10 | Individual assessment questions |
| 14 | Module 1 | System Overview | Why SST-MES exists |
| 15 | Module 1 | The Problem We're Solving | 5 pain points mapped to solutions |
| 16 | Module 1 | SST-MES Model Architecture | Visual model diagram |
| 17 | Module 1 | TPS House — SST Interpretation | SST-branded TPS house |
| 18 | Module 1 | SQDCPE Framework | Safety, Quality, Delivery, Cost, People, Environment |
| 19 | Module 1 | Tiered Daily Management Overview | Tier 1-4 structure |
| 20 | Module 1 | Target Outcomes by Week 30 | Success criteria |
| 21 | Module 2 | Trainer Role & Expectations | What trainers own |
| 22 | Module 2 | Trainer vs. Facilitator vs. Coach | Role clarity |
| 23 | Module 2 | The 3 Hats Model | Expert, Facilitator, Coach |
| 24 | Module 2 | Adult Learning Principles | How adults learn differently |
| 25 | Module 2 | Creating Psychological Safety | Environment for learning |
| 26 | Module 2 | Trainer Competency Model | Required skills and behaviors |
| 27 | Module 3 | Facilitation Standard Work | Before/During/After |
| 28 | Module 3 | Before Training — Preparation Checklist | 15-item checklist |
| 29 | Module 3 | During Training — Facilitation Flow | Minute-by-minute guidance |
| 30 | Module 3 | Managing Difficult Participants | Response protocols |
| 31 | Module 3 | After Training — Follow-up Standard | Post-training actions |
| 32 | Module 3 | Training Room Setup | Physical arrangement |
| 33 | Module 4 | Coaching at the Gemba | Floor-based coaching |
| 34 | Module 4 | The Coaching Kata | Question sequence |
| 35 | Module 4 | Observation Without Judgment | Seeing vs. interpreting |
| 36 | Module 4 | Asking vs. Telling | Coaching conversations |
| 37 | Module 4 | Gemba Walk Standard Work | How to walk the floor |
| 38 | Module 4 | Coaching Documentation | Recording observations |
| 39 | Module 5 | Connecting Training → Metrics → Actions | The feedback loop |
| 40 | Module 5 | Using KPIs to Identify Training Gaps | Data-driven training |
| 41 | Module 5 | Training Effectiveness Measurement | How to know it worked |
| 42 | Module 5 | Sustainment Auditing | Checking for drift |
| 43 | Module 5 | Retraining Triggers | When to retrain |
| 44 | Module 6 | Trainer Certification Requirements | What it takes to pass |
| 45 | Module 6 | Certification Rubric | Pass/Fail criteria |
| 46 | Module 6 | Observation Checklist | 25-point observation form |
| 47 | Module 6 | Practice Facilitation Exercise | Live practice |
| 48 | Module 6 | Feedback Model | How to give/receive feedback |
| 49 | Module 7 | Post-Assessment Instructions | Same 10 questions |
| 50-59 | Post-Assessment | Questions 1-10 | Individual assessment questions |
| 60 | Closing | What Good Looks Like | Exemplar trainer behaviors |
| 61 | Closing | Trainer Pledge | Commitment statement |
| 62 | Appendix | Resources & References | Supporting materials |
| 63 | Appendix | Facilitation Script Template | Word-for-word guidance |
| 64 | Appendix | Training Calendar Template | Scheduling tool |

### LEARNING OBJECTIVES
Upon completion, trainers will be able to:
1. Explain the SST-MES architecture and its connection to TPS/WCM
2. Facilitate Team Leader Academy modules with confidence
3. Coach standard work at the gemba using Coaching Kata
4. Connect training outcomes to operational metrics
5. Audit training effectiveness and trigger retraining when needed
6. Pass the Trainer Certification assessment with 80%+ score

### SPEAKER NOTES STANDARD
Every slide will include:
- Word-for-word facilitation script (what to say)
- Key points to emphasize
- Common questions and answers
- Time allocation
- Transition language to next slide

---

## DELIVERABLE 2: SST_MES_Team_Leader_Academy.pptx

### PURPOSE
Transform Team Leaders into the owners of daily execution who run Tier 1 meetings, respond to abnormalities, and coach standard work.

### TABLE OF CONTENTS

| Slide # | Section | Title | Content Summary |
|---------|---------|-------|-----------------|
| 1 | Cover | SST Team Leader Academy | Title, version, date |
| 2 | Agenda | Academy Agenda | Full agenda overview |
| 3 | Pre-Assessment | Pre-Assessment Instructions | 8-question assessment |
| 4-11 | Pre-Assessment | Questions 1-8 | Individual assessment questions |
| 12 | Module 1 | Team Leader Role Clarity | What a TL owns |
| 13 | Module 1 | Team Leader vs. Supervisor | Role boundaries |
| 14 | Module 1 | The 5 Team Leader Behaviors | Core behavioral expectations |
| 15 | Module 1 | Team Leader Authority & Accountability | What you can/must do |
| 16 | Module 1 | Your Daily Rhythm | Hour-by-hour flow |
| 17 | Module 2 | Leader Standard Work | Your documented routine |
| 18 | Module 2 | LSW Template Walkthrough | How to use the template |
| 19 | Module 2 | Shift Start Standard Work | First 30 minutes |
| 20 | Module 2 | Hourly Checks Standard Work | Throughout the shift |
| 21 | Module 2 | Shift End Standard Work | Last 30 minutes |
| 22 | Module 2 | Handoff Standard Work | Shift-to-shift communication |
| 23 | Module 3 | Tier 1 Meeting Standard | The 10-15 minute huddle |
| 24 | Module 3 | Tier 1 Board Layout | Visual board structure |
| 25 | Module 3 | Tier 1 Meeting Script | Minute-by-minute script |
| 26 | Module 3 | What Good Looks Like — Tier 1 | Video/photo examples |
| 27 | Module 3 | Common Tier 1 Failures | Anti-patterns to avoid |
| 28 | Module 4 | Escalation Rules | What, When, How to escalate |
| 29 | Module 4 | Escalation Decision Tree | Visual decision logic |
| 30 | Module 4 | What to Escalate vs. Own | Boundary clarity |
| 31 | Module 4 | Escalation Communication Standard | How to communicate up |
| 32 | Module 4 | Following Up on Escalations | Tracking and closure |
| 33 | Module 5 | Safety — Your #1 Accountability | Safety first mindset |
| 34 | Module 5 | Job Breakdown Observations (JBOs) | Watching for safety |
| 35 | Module 5 | Good Catch Program | Reporting near-misses |
| 36 | Module 5 | Safety Escalation Protocol | When to stop work |
| 37 | Module 5 | Safety Leading Indicators | Proactive safety metrics |
| 38 | Module 6 | Quality — Building It In | Quality at the source |
| 39 | Module 6 | First Piece Inspection | Start-of-run verification |
| 40 | Module 6 | NCR Process | Non-conformance reporting |
| 41 | Module 6 | Quality Escapes | When defects leave your area |
| 42 | Module 6 | Quality Escalation Protocol | When to stop for quality |
| 43 | Module 7 | Flow Basics | Batch vs. Flow |
| 44 | Module 7 | Why Batch Thinking Hurts | Hidden costs of batching |
| 45 | Module 7 | One-Piece Flow Concept | Ideal state |
| 46 | Module 7 | Identifying Bottlenecks | Where flow stops |
| 47 | Module 7 | Managing WIP | Work-in-process control |
| 48 | Module 8 | Jidoka — Autonomation | Build quality in |
| 49 | Module 8 | Andon System | Signaling abnormality |
| 50 | Module 8 | Andon Response Standard | Your response protocol |
| 51 | Module 8 | When to Pull Andon | Decision criteria |
| 52 | Module 8 | Andon Log Completion | Documentation requirement |
| 53 | Module 9 | A3 Problem Solving | One-page thinking |
| 54 | Module 9 | A3 Template Walkthrough | Section by section |
| 55 | Module 9 | 5-Why Analysis | Root cause technique |
| 56 | Module 9 | 5-Why Practice | Hands-on exercise |
| 57 | Module 9 | When to Use A3 vs. Quick Fix | Decision criteria |
| 58 | Module 10 | SMED Basics | Quick changeover |
| 59 | Module 10 | Internal vs. External Setup | Key distinction |
| 60 | Module 10 | SMED Observation | How to watch changeovers |
| 61 | Module 10 | Your Role in Changeover | TL responsibility |
| 62 | Module 11 | TPM & Autonomous Maintenance | Operator-driven care |
| 63 | Module 11 | Clean, Inspect, Lubricate | Basic AM tasks |
| 64 | Module 11 | AM Checklist Standard | Daily/weekly checks |
| 65 | Module 11 | Tagging Abnormalities | Marking problems for PM |
| 66 | Module 11 | TPM Leading Indicators | Measuring AM effectiveness |
| 67 | Module 12 | Post-Assessment Instructions | Same 8 questions |
| 68-75 | Post-Assessment | Questions 1-8 | Individual assessment questions |
| 76 | Closing | What Good Looks Like — Team Leader | Exemplar behaviors |
| 77 | Closing | Team Leader Certification Path | Next steps |
| 78 | Appendix | Leader Standard Work Template | Printable LSW |
| 79 | Appendix | Tier 1 Board Example | Visual reference |
| 80 | Appendix | Escalation Quick Reference | Pocket card |

### LEARNING OBJECTIVES
Upon completion, Team Leaders will be able to:
1. Describe their role, authority, and accountability within SST-MES
2. Execute Leader Standard Work consistently across shifts
3. Facilitate a Tier 1 meeting in under 15 minutes
4. Escalate appropriately using defined criteria
5. Respond to safety concerns and quality abnormalities per standard
6. Apply basic flow, Jidoka, SMED, and TPM concepts
7. Conduct 5-Why analysis for simple problems
8. Pass the Team Leader Academy assessment with 80%+ score

---

## DELIVERABLE 3: SST_MES_System_Workbook.xlsx

### PURPOSE
Single operational workbook containing all templates, tracking tools, and audit forms for SST-MES deployment.

### SHEET INDEX

| Sheet # | Tab Name | Purpose | Key Features |
|---------|----------|---------|--------------|
| 1 | 30W_Rollout | 30-week implementation plan | Week #, dates auto-calculated from Feb 16 2026, owners, deliverables, gates, success criteria |
| 2 | Training_Matrix | Roles vs. training modules | R/O/N dropdowns (Required/Optional/Not Applicable), completion tracking |
| 3 | KPI_Tree | SQDCPE metric definitions | Metric name, formula, owner, frequency, baseline, target, data source |
| 4 | Tier1_Board_Template | Print-ready Tier 1 visual | 24x36 format, SQDCPE layout, action tracker |
| 5 | Tier2_Board_Template | Print-ready Tier 2 visual | Department rollup, escalation tracker |
| 6 | 5S_Audit | 5S audit checklist | Sort, Set, Shine, Standardize, Sustain scoring |
| 7 | LPA_Audit | Layered Process Audit form | Multi-level audit with question bank |
| 8 | A3_Template | Problem-solving A3 | Standard A3 format with guidance |
| 9 | Andon_Log | Andon event tracking | Timestamp, area, issue, response, resolution, countermeasure |
| 10 | Reaction_Plan | Abnormality response matrix | Red/Yellow/Green thresholds, immediate actions, escalation |
| 11 | SMED_Worksheet | Changeover analysis | Internal/external separation, time study |
| 12 | Skills_Matrix | Skills/certification tracking | Person vs. skill, risk scoring, coverage calculation |

### DETAILED SHEET SPECIFICATIONS

#### Sheet 1: 30W_Rollout
- **Columns:** Week #, Start Date, End Date, Phase, Focus Area, Deliverables, Owner, Success Criteria, Status, Notes
- **Dates:** Auto-calculated from Week 1 = February 16, 2026
- **Phases:** Foundation (W1-6), Build (W7-15), Execute (W16-24), Sustain (W25-30)
- **Conditional Formatting:** Red/Yellow/Green status
- **Frozen Panes:** Row 1, Column A-C

#### Sheet 2: Training_Matrix
- **Rows:** All roles (Operator, Team Leader, Supervisor, Manager, Maintenance Tech, Quality Tech, etc.)
- **Columns:** Each training module from both PPTX deliverables
- **Data Validation:** R/O/N dropdown
- **Summary:** Completion percentage by role

#### Sheet 3: KPI_Tree
- **Categories:** Safety, Quality, Delivery, Cost, People, Environment
- **For Each Metric:** Name, Definition, Formula, Unit, Owner, Frequency, Data Source, Baseline, Target, Red/Yellow/Green thresholds
- **Linkage:** Which Tier reviews this metric

#### Sheet 4: Tier1_Board_Template
- **Format:** Landscape, 24x36 print area
- **Sections:** Safety (Good Catches, JBOs), Quality (FPI, NCRs, Escapes), Delivery (Hourly Targets, Downtime), Cost (Scrap, OT), People (Attendance, Training), Environment (Waste, Energy)
- **Action Tracker:** Issue, Owner, Due Date, Status

#### Sheet 5: Tier2_Board_Template
- **Format:** Landscape, 36x48 print area
- **Sections:** Aggregated KPIs from Tier 1 areas, Cross-functional issues, Escalation tracker
- **Pareto Charts:** Space for top issues

#### Sheet 6: 5S_Audit
- **Categories:** Sort (5 questions), Set in Order (5 questions), Shine (5 questions), Standardize (5 questions), Sustain (5 questions)
- **Scoring:** 0-4 scale per question
- **Total Score:** Automatic calculation
- **Signature Block:** Auditor, Area, Date

#### Sheet 7: LPA_Audit
- **Layers:** Operator self-check, Team Leader audit, Supervisor audit, Manager audit
- **Question Bank:** 20+ questions across Safety, Quality, Process
- **Scheduling:** Weekly rotation matrix

#### Sheet 8: A3_Template
- **Left Side:** Background, Current Condition, Goal, Root Cause Analysis
- **Right Side:** Countermeasures, Implementation Plan, Results, Follow-up
- **Format:** Print to 11x17

#### Sheet 9: Andon_Log
- **Columns:** Date, Time, Shift, Area, Machine/Cell, Issue Description, Andon Type (Safety/Quality/Equipment/Material), Response Time, Responder, Root Cause, Countermeasure, Status
- **Data Validation:** Dropdowns for Area, Shift, Andon Type
- **Timestamp:** Auto-fill current date/time

#### Sheet 10: Reaction_Plan
- **Format:** Matrix of KPIs vs. Threshold Levels
- **For Each Cell:** Immediate Action, Escalation Path, Documentation Required
- **Color Coding:** Red/Yellow/Green visual

#### Sheet 11: SMED_Worksheet
- **Sections:** Current State (steps, times), Internal vs. External classification, Target State, Improvement Actions
- **Time Study:** Start, End, Duration per step
- **Summary:** Current changeover time, Target, Improvement %

#### Sheet 12: Skills_Matrix
- **Rows:** Employee names
- **Columns:** Required skills for area
- **Scoring:** 0=No exposure, 1=In training, 2=Can perform with help, 3=Fully competent, 4=Can train others
- **Risk Calculation:** Coverage gaps, single-points-of-failure highlighted

---

## DELIVERABLE 4: SST_MES_Playbook.pdf

### PURPOSE
Single source of truth for the SST Manufacturing Execution System — governance, standards, definitions, and visual references.

### TABLE OF CONTENTS

| Chapter | Title | Page Est. |
|---------|-------|-----------|
| - | Cover Page | 1 |
| - | Table of Contents | 2 |
| - | Document Control | 1 |
| 1 | Introduction to SST-MES | 4 |
| 1.1 | Why We Built This System | - |
| 1.2 | The Problems We're Solving | - |
| 1.3 | What Success Looks Like | - |
| 2 | System Architecture | 6 |
| 2.1 | TPS House — SST Interpretation | - |
| 2.2 | SQDCPE Framework | - |
| 2.3 | PDCA as the Operating System | - |
| 2.4 | Visual Management Philosophy | - |
| 3 | Governance & Ownership | 5 |
| 3.1 | System Ownership Structure | - |
| 3.2 | Roles & Responsibilities Matrix | - |
| 3.3 | Change Management Process | - |
| 4 | Tiered Daily Management | 10 |
| 4.1 | Tier Structure Overview | - |
| 4.2 | Tier 1: Team Level | - |
| 4.3 | Tier 2: Department Level | - |
| 4.4 | Tier 3: Plant Level | - |
| 4.5 | Tier 4: Executive Level | - |
| 4.6 | Escalation Flow | - |
| 4.7 | Meeting Standards | - |
| 5 | Standard Work by Role | 8 |
| 5.1 | Operator Standard Work | - |
| 5.2 | Team Leader Standard Work | - |
| 5.3 | Supervisor Standard Work | - |
| 5.4 | Manager Standard Work | - |
| 5.5 | Support Function Standard Work | - |
| 6 | Metrics & Performance | 8 |
| 6.1 | KPI Definitions | - |
| 6.2 | Safety Metrics | - |
| 6.3 | Quality Metrics | - |
| 6.4 | Delivery Metrics | - |
| 6.5 | Cost Metrics | - |
| 6.6 | People Metrics | - |
| 6.7 | Environment Metrics | - |
| 6.8 | Thresholds & Escalation Triggers | - |
| 7 | Problem Solving | 6 |
| 7.1 | Problem Solving Philosophy | - |
| 7.2 | A3 Thinking | - |
| 7.3 | 5-Why Methodology | - |
| 7.4 | PDCA Cycles | - |
| 7.5 | Escalation vs. Resolution | - |
| 8 | Training & Certification | 5 |
| 8.1 | Training Philosophy | - |
| 8.2 | Training Matrix | - |
| 8.3 | Certification Requirements | - |
| 8.4 | Trainer Certification | - |
| 8.5 | Sustainment & Retraining | - |
| 9 | Appendices | 15 |
| A | TPS House Diagram | - |
| B | Tier Escalation Flow Diagram | - |
| C | PDCA Loop Diagram | - |
| D | Andon Response Flow Diagram | - |
| E | Training Pipeline Diagram | - |
| F | Template: Tier 1 Board | - |
| G | Template: Tier 2 Board | - |
| H | Template: A3 | - |
| I | Template: Leader Standard Work | - |
| J | Glossary | - |
| K | References | - |
| L | Assumptions Log | - |

### ESTIMATED TOTAL PAGES: ~70

---

## DELIVERABLE 5: README.md

### PURPOSE
Deployment guide for the SST-MES system.

### SECTIONS

1. **Quick Start — Week 1 Deployment**
   - Pre-deployment checklist
   - Day 1 actions
   - First Tier 1 meeting launch

2. **How to Train Leaders and Team Leaders**
   - Train-the-Trainer sequence
   - Team Leader Academy sequence
   - Certification process

3. **How to Audit and Sustain the System**
   - LPA schedule
   - 5S audit schedule
   - Sustainment review cadence
   - Drift indicators

4. **File Index**
   - All files with descriptions
   - Print specifications
   - File ownership

5. **Printing Guidance**
   - Recommended print specs per file
   - Lamination guidance
   - Board mounting specs

---

## ASSUMPTIONS LOG

| # | Assumption | Rationale | Impact if Wrong |
|---|------------|-----------|-----------------|
| A1 | Riverside plant operates 3 shifts | Standard manufacturing pattern | Adjust Tier 1 meeting schedule |
| A2 | Approximately 150-200 production employees | Mid-size SST facility | Adjust training capacity planning |
| A3 | Union environment (CBA in place) | SST has union representation in some plants | Adjust coaching/discipline references |
| A4 | ERP system in use (assumed SAP or similar) | Enterprise-class company | Adjust data source references |
| A5 | Current state: No formal Tiered Daily Management | Common greenfield state | Adjust sequencing if partially deployed |
| A6 | Maintenance has CMMS in place | Standard for manufacturing | Adjust TPM integration |
| A7 | Quality has inspection at key process steps | Standard QMS | Adjust first-piece references |
| A8 | Plant Manager is executive sponsor | Required for success | Critical risk if not true |
| A9 | IT support available for data systems | Required for KPI dashboards | Adjust manual workaround |
| A10 | Budget allocated for visual boards and printing | Required for Tier boards | Adjust to lower-cost alternatives |

---

## BUILD SEQUENCE

**STEP A — ARCHITECTURE** ✓ (This document)

**STEP B — BUILD**
1. Generate SST_MES_Train-the-Trainer.pptx
2. Generate SST_MES_Team_Leader_Academy.pptx
3. Generate SST_MES_System_Workbook.xlsx
4. Generate diagram assets (PNG)
5. Generate SST_MES_Playbook.pdf
6. Generate README.md

**STEP C — QA**
- Verify all files exist
- Verify assessments included
- Verify date calculations
- Verify print readiness

**STEP D — RELEASE**
- Final file manifest
- Deployment confirmation

---

*Architecture Document Complete — Proceeding to STEP B: BUILD*
