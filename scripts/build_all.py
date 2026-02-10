#!/usr/bin/env python3
"""
SST Manufacturing Execution System - Master Build Script
Builds all SST-MES deliverables
"""

import os
import sys

def main():
    print("=" * 60)
    print("SST MANUFACTURING EXECUTION SYSTEM — GODMODE BUILD")
    print("Simpson Strong-Tie | Riverside, CA")
    print("=" * 60)
    print()

    # Change to scripts directory
    script_dir = os.path.dirname(os.path.abspath(__file__))
    os.chdir(script_dir)

    print("STEP B: BUILD")
    print("-" * 40)

    # Build Excel Workbook
    print("\n[1/4] Building SST_MES_System_Workbook.xlsx...")
    try:
        from build_workbook import main as build_workbook
        build_workbook()
        print("      ✓ Workbook complete")
    except Exception as e:
        print(f"      ✗ Error: {e}")
        return 1

    # Build Train-the-Trainer PPTX
    print("\n[2/4] Building SST_MES_Train-the-Trainer.pptx...")
    try:
        from build_ttt_pptx import build_presentation as build_ttt
        build_ttt()
        print("      ✓ Train-the-Trainer complete")
    except Exception as e:
        print(f"      ✗ Error: {e}")
        return 1

    # Build Team Leader Academy PPTX
    print("\n[3/4] Building SST_MES_Team_Leader_Academy.pptx...")
    try:
        from build_tl_academy_pptx import build_presentation as build_tla
        build_tla()
        print("      ✓ Team Leader Academy complete")
    except Exception as e:
        print(f"      ✗ Error: {e}")
        return 1

    # Build Playbook PDF
    print("\n[4/4] Building SST_MES_Playbook.pdf...")
    try:
        from build_playbook_pdf import build_playbook
        build_playbook()
        print("      ✓ Playbook complete")
    except Exception as e:
        print(f"      ✗ Error: {e}")
        return 1

    print("\n" + "=" * 60)
    print("BUILD COMPLETE")
    print("=" * 60)

    # List generated files
    parent_dir = os.path.dirname(script_dir)
    files = [
        'SST_MES_System_Workbook.xlsx',
        'SST_MES_Train-the-Trainer.pptx',
        'SST_MES_Team_Leader_Academy.pptx',
        'SST_MES_Playbook.pdf',
        'README.md',
        'ARCHITECTURE.md'
    ]

    print("\nGenerated Files:")
    for f in files:
        path = os.path.join(parent_dir, f)
        if os.path.exists(path):
            size = os.path.getsize(path)
            print(f"  ✓ {f} ({size:,} bytes)")
        else:
            print(f"  ○ {f} (not yet created)")

    return 0

if __name__ == '__main__':
    sys.exit(main())
