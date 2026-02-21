🏭 Production Scheduling Tool

Automated capacity-aware production planning built with Excel VBA & Google Apps Script
<img width="1658" height="758" alt="Screenshot 2026-02-20 at 7 14 52 PM" src="https://github.com/user-attachments/assets/40cecd34-d9af-477c-a9e8-cb58a45f7f30" />

<img width="1680" height="759" alt="Screenshot 2026-02-20 at 7 16 54 PM" src="https://github.com/user-attachments/assets/cd5995c3-ec1e-487c-a1e9-6749eecd0847" />


🎯 What This Tool Does
This tool was built to solve a real manufacturing problem: manually scheduling production across 20+ part numbers while staying within shop floor capacity limits.
Before: Hours of manual planning in spreadsheets
After: One button click generates a complete weekly production plan in seconds

✨ Features

One-Click Scheduling — Click a button, get a full production plan instantly
Capacity-Aware — Respects daily and weekly machine/labor capacity limits
Partial Scheduling — Schedules what fits, flags leftover for next cycle
ISO Week Grouping — Plans organized by ISO week for easy shop floor use
Utilization Tracking — Live capacity usage percentage and remaining time
Overflow Detection — Highlights parts that couldn't fit this week in red


🌐 Live Interactive Demo
👉 [Click here to try it live](https://github.com/tejaskamp77/production-scheduler))
No installation needed. Edit quantities, click Schedule Weekly, see instant results.

🗂️ Files in This Repository
FileDescriptionindex.htmlInteractive web demo — runs in any browserCode.gsGoogle Apps Script — works in Google Sheets (free)ScheduleWeekly.basExcel VBA source codeREADME.mdThis documentation

🛠️ How to Use
Option A — Try the Live Demo (Easiest)
Click the Live Demo button above. No setup needed.
Option B — Google Sheets (Free, works on Mac)

Open Google Sheets → create new spreadsheet
Click Extensions → Apps Script
Paste the contents of Code.gs
Click Save → Run → setupSpreadsheet (first time only)
Use the 🏭 Production Scheduler menu to run

Option C — Excel (Requires Excel 2016+)

Open ProductionScheduling_Portfolio.xlsx
Save as .xlsm (macro-enabled format)
Press Alt+F11 → Insert → Module → paste ScheduleWeekly.bas
Assign macro to button → Click to run


⚙️ How the Scheduling Algorithm Works
For each part (ordered by deadline):
  IF  qty × cycleTime ≤ remainingCapacity
      → Schedule full quantity this week
  ELSE IF remainingCapacity > 0
      → Schedule partial: floor(remainingCap ÷ cycleTime) units
      → Flag leftover for next week
  ELSE
      → No capacity — skip to next cycle

📊 Workbook Structure
SheetPurposePartsDBMaster parts list with cycle times (min/unit)DataInputEnter quantities + capacity settings hereWeeklyPlanAuto-generated output grouped by ISO weekDaily PlanBreakdown by individual production day

🔮 Planned Improvements

 Multi-week rollover scheduling
 Priority/urgency color coding by deadline proximity
 Export to PDF report
 Email summary to production team
 Integration with ERP system via API


👤 About
Built as a real-world operations efficiency project at a manufacturing facility.
Connects skills in: process automation · capacity planning · VBA · JavaScript
