# 📦 Excel Production Scheduling Tool (VBA)

A dynamic **production scheduling system** built in Microsoft Excel using VBA macros. Automatically generates weekly production plans based on available capacity, inventory, and deadlines.

---

## 🎯 Overview

This tool was built to solve a real manufacturing challenge: **manually scheduling production across dozens of part numbers** while respecting shop floor capacity limits. What used to take hours of manual planning now runs in seconds with a single button click.

---

## ✨ Features

- **Automated Weekly Scheduling** — One-click plan generation based on available capacity
- **Capacity-Aware Scheduling** — Respects daily and weekly machine/labor capacity (minutes)
- **Partial Scheduling** — Handles overflow: schedules what fits, flags what's left over
- **ISO Week Grouping** — Organizes plans by ISO week for easy shop floor use
- **Multi-Sheet Architecture** — Clean separation between Parts DB, Scheduling, Weekly Plan, and Daily Plan
- **Capacity Usage Chart** — Visual pie/bar chart showing Used vs. Remaining capacity per week
- **Adjusted Quantity Logic** — Accounts for existing inventory before scheduling
- **Deadline Prioritization** — Parts with earlier deadlines are scheduled first

---

## 🗂️ Workbook Structure

| Sheet | Purpose |
|-------|---------|
| `PartsDB` | Master list of all parts, descriptions, cycle times |
| `Scheduling` | Raw data entry — quantities, inventory, deadlines, daily workers |
| `WeeklyPlan` | Auto-generated output grouped by ISO week |
| `Daily Plan` | Breakdown of work by individual day |

---

## 📊 How It Works

### Input Fields (Scheduling Sheet)

| Column | Field | Description |
|--------|-------|-------------|
| A | Part Number | Unique part identifier |
| B | Description | Part name/description |
| C | Quantity | Units to produce |
| D | Inventory Qty | Current stock on hand |
| E | Deadline | Production due date |
| F | Daily Workers | Number of workers assigned |
| G | Daily Capacity (min) | Available production minutes per day |
| H | Adjusted Quantity | Qty - Inventory (actual units needed) |
| I | Total Time (min) | Adjusted Qty × Cycle Time |

### Weekly Capacity
- Set in cell `B2` of the Scheduling sheet (e.g., `39,150 minutes`)
- Drives how much work is scheduled per week
- Remaining capacity is tracked and displayed in real-time

### Scheduling Logic
```
IF (Qty × CycleTime) ≤ Remaining Capacity
    → Schedule full quantity
ELSE IF Remaining Capacity > 0
    → Schedule partial: Floor(RemainingCap / CycleTime) units
ELSE
    → Stop scheduling (capacity exhausted)
```

---

## 🚀 How to Use

1. **Open the workbook** and navigate to the `Scheduling` sheet
2. **Enter your parts data** — quantities, deadlines, inventory levels, workers
3. **Set your Weekly Capacity** in cell `B2`
4. **Click the "Create Weekly Plan" button**
5. **Review the `WeeklyPlan` sheet** — parts are grouped by ISO week with capacity tracking
6. **Check the capacity chart** to visualize usage vs. remaining

---

## 🧑‍💻 VBA Code

### Main Macro: `CreateWeeklyPlan()`

```vba
Sub CreateWeeklyPlan()
    ' Reads from Scheduling sheet
    ' Schedules parts based on weekly capacity
    ' Writes output to WeeklyPlan sheet with ISO week grouping
    ' Tracks remaining capacity row by row
End Sub
```

> Full annotated source code is in [`/vba/CreateWeeklyPlan.bas`](./vba/CreateWeeklyPlan.bas)

---

## 📁 Files in This Repository

```
📂 excel-production-scheduler/
├── 📊 ProductionScheduling.xlsm     ← Main workbook (macro-enabled)
├── 📄 README.md                     ← This file
├── 📂 vba/
│   └── CreateWeeklyPlan.bas         ← Exported VBA source code
├── 📂 screenshots/
│   ├── scheduling_sheet.png         ← Data entry view
│   └── weekly_plan_output.png       ← Generated plan view
└── 📄 sample_data.csv               ← Sample parts data for testing
```

---

## 🛠️ Requirements

- Microsoft Excel 2016 or later (Windows or Mac)
- Macros must be **enabled** when opening the file
- No external libraries or add-ins required

---

## 🔮 Future Improvements

- [ ] Daily Plan auto-generation from weekly schedule
- [ ] Email export of weekly plan to production team
- [ ] Color-coded deadline urgency (green / yellow / red)
- [ ] Multi-machine / multi-line capacity support
- [ ] Integration with ERP system via ODBC

---

## 👤 Author

Built as a real-world operations efficiency project to automate production scheduling at a manufacturing facility.

---

## 📄 License

This project is open source and available under the [MIT License](LICENSE).
