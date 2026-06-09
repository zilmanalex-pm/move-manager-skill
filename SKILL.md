---
name: move-manager
description: >
  Full household move project manager. Use this skill whenever someone is planning,
  preparing for, or managing a residential move — even if they just say "we're moving",
  "help me organise the move", "I need a packing plan", "who does what", or "when should
  we start packing". Generates a personalised Gantt chart (Excel), live progress dashboard,
  Google Drive upload, and Google Calendar deadline events. Works for any household size,
  timeline (2 weeks to 6 months), and any sharing target (Drive, local folder, GitHub Pages).
  Always start with the intake questions before building anything.
---

# Move Manager Skill

A complete relocation project manager. Given a move date and a household roster,
it produces a coordinated task plan with clear owner assignments, a formula-driven
Gantt workbook (editable — the family edits tasks, the Gantt auto-updates), a live
progress dashboard, and shared calendar events.

---

## 1 — Intake (always do this first)

Ask the user these questions before generating anything. Collect all answers in one
AskUserQuestion call where possible.

| Question | Purpose |
|---|---|
| Move date (or date range, e.g. "June 29–30") | Anchors all relative deadlines |
| How many weeks/months until the move? | Sets urgency level |
| Who is moving? (name, age/role for each person) | Drives task assignment |
| Any helpers on moving day? (friends, family) | Adds to moving-day roster |
| Where to share project files? (Google Drive / local folder / both) | Determines upload target |
| Scope: Gantt only, or also dashboard + calendar events? | Controls what to build |

**Role mapping rules (apply after intake):**
- Household coordinator (usually the person asking): admin tasks, utility transfers, school notifications
- Partner / second adult: logistics, heavy lifting, vendor bookings
- Teenagers 16+: pack own room, heavy moving-day help
- Children 12–15: pack own room, lighter packing tasks
- Children under 12: supervised packing only
- Helpers (friends/family): moving-day loading/unloading only
- "Everyone" / whole household: moving-day tasks only

---

## 2 — Task Architecture

Build the task list anchored to T = move day (e.g. T−20 = 20 days before).
Adjust start/end dates to fit the actual timeline. If the move is < 3 weeks away,
compress Phase 1 and 2 and flag urgent tasks.

### Phase 1 — Planning & Admin  (T−20 to T−14)
Assign primarily to coordinator and partner.

- Confirm moving company booking
- Book elevator access — old building (date + time window)
- Book elevator access — new building (date + time window)
- Book truck parking at both locations
- Purchase packing supplies (boxes, tape, bubble wrap, markers)
- Create home inventory list (room by room)
- Notify school(s) — address change + records transfer
- Notify municipality / government offices
- Update bank account address(es)
- Update insurance policies (home, car, health)
- Schedule utility disconnection — old address (electricity, gas, water)
- Schedule utility connection — new address
- Transfer / cancel / re-book internet service
- Update subscriptions and delivery addresses

### Phase 2 — Packing  (T−14 to T−8)
Assign rooms to individuals. Shared areas to coordinator + any adult helper.

- Each person packs their own bedroom (assign by name)
- Pack living room — non-essentials
- Pack kitchen — non-essentials (keep 1 week of essentials accessible)
- Pack storage / utility room
- Pack books, decorations, wall art
- Label all boxes with room name + brief contents (ongoing)
- Sort donations — items to donate / dispose of
- Arrange sale or disposal of furniture not moving

### Phase 3 — Final Prep  (T−7 to T−1)
- Pack remaining kitchen (everything except next-day breakfast kit)
- Pack all clothing and linens (leave out 2 days' worth)
- Pack electronics, cables, and valuables (in labelled bags)
- Prepare essentials box: phone chargers, toiletries, change of clothes, snacks, important docs
- Confirm movers: arrival time, address, lift access, parking details
- Pre-clean new home before move-in (if accessible)
- Coordinate helper schedule (confirm who's coming, what time, what to bring)
- Disassemble large furniture (beds, wardrobes)
- Final walkthrough of old home — check all rooms, cupboards, loft

### Phase 4 — Moving Day  (T and T+1)
- Load truck at old address — coordinator supervises, everyone helps
- Transport to new address
- Unload and place furniture in correct rooms (label boxes help here)
- Re-assemble beds and large furniture
- Connect appliances (fridge, washing machine) and electronics
- Set up each person's bedroom with essentials
- Clean old apartment / carry out final inspection
- Return keys, confirm handover with landlord or agent

### Phase 5 — Post-Move  (T+1 to T+7)
- Unpack and organise kitchen fully
- Unpack each bedroom
- Set up internet and TV
- Confirm all utilities are working (gas, water, electricity)
- Update driver's licence / national ID address
- Update any remaining accounts not yet changed

---

## 3 — Excel Workbook (formula-driven, fully editable)

Build a `.xlsx` file with five sheets. Use the `xlsx` skill.

### Architecture principle
The **Tasks sheet is the single source of truth**. It is a proper Excel Table (`TaskList`).
The Gantt sheet reads from it with `INDEX(TaskList[column], row)` formulas.
Family members edit Tasks → the Gantt auto-updates. Never hardcode data in the Gantt.

### Sheet 1 — Tasks (editable)
Excel Table named `TaskList`. Columns:
`#` | `Phase` (dropdown) | `Task Name` | `Owner` (from Contacts list) | `Start Date` | `End Date` | `Done %` (0–1) | `Priority` (dropdown: High/Medium/Low) | `Notes`

Pre-populate with all tasks from Section 2, adjusted to the user's actual move date.
Add data validation dropdowns for Phase and Priority. Format dates as DD/MM/YY.

### Sheet 2 — Gantt (formula-driven)
- Row 1: Title
- Row 2: Month span labels (merged cells)
- Row 3: Actual date values formatted as day numbers (formulas compare against these)
- Row 4: Day-of-week abbreviations
- Rows 5–84: Task rows (80 task capacity)

For each task row `n` (row = n+4, task index = n):
```
Task name:  =IFERROR(INDEX(TaskList[Task Name], n), "")
Owner:      =IFERROR(INDEX(TaskList[Owner], n), "")
Done %:     =IFERROR(INDEX(TaskList[Done %], n), "")
Day cell:   =IF(IFERROR(INDEX(TaskList[Task Name],n),"")="","",
               IF(AND(IFERROR(INDEX(TaskList[Start Date],n),"")<=date_cell,
                      date_cell<=IFERROR(INDEX(TaskList[End Date],n),"")),1,""))
```

**Conditional formatting:**
- Day cells: `value = 1` → teal fill (#1D9E75)
- Owner column: 8 MATCH-based rules — `=MATCH($D5, Contacts!$B$3:$B$20, 0)=slot` → pastel fill per slot
- Weekend day columns: light grey background

Freeze panes at the first day column, row 5.

### Sheet 3 — Contacts (editable)
Name | Role | Phone | Email | Availability | Notes
One row per person. Order determines Gantt colour slot (row 1 = colour 1, etc.).
Add an instructional note explaining this.

### Sheet 4 — Vendors (editable)
Category | Company | Contact | Phone/Email | Booking Ref | Date Confirmed | Key Deadline | Status (dropdown) | Notes
Pre-populate with: Moving Company, Elevator (old/new), Electricity (old/new), Gas, Water, Internet, Insurance, School, Cleaning Service.

### Sheet 5 — How to Use
Plain-language instructions: how to add/remove tasks, how to mark done, how colours work.

After building: run `scripts/recalc.py` and verify zero formula errors.

---

## 4 — Progress Dashboard (Cowork artifact)

Build an interactive HTML widget using `mcp__visualize__show_widget` with:

- **Countdown** to move date (days remaining)
- **Metric cards**: Total tasks | Done | Days left | Due this week
- **Donut chart** (Chart.js): overall % complete
- **Phase progress bars**: per-phase done/total, with phase colour coding
- **Team workload**: avatar grid (initials), task count per person
- **Upcoming deadlines**: next 7 days, sorted ascending, urgent ones flagged
- **Full task checklist**: collapsible by phase, checkbox per task, owner + due date shown
- **Save progress** button (localStorage)

Use owner names from the intake — populate the avatar grid dynamically.
Colour-code bars and avatars with the same 8-slot pastel palette used in the Excel.

---

## 5 — Google Drive Upload (if requested)

Use `mcp__61754884-b759-43bf-b8e5-c81d575fb589__create_file`:
- `contentMimeType`: `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
- `disableConversionToGoogleType`: `true` (keep as .xlsx, not Google Sheets)
- `title`: `Move Project – [Family Name or City] [Year]`

If a project folder is requested, first create it with `create_file` and `mimeType: application/vnd.google-apps.folder`, then pass the folder's `id` as `parentId` when uploading the workbook.

---

## 6 — Google Calendar Events (if requested)

Use `mcp__0235bb2d-c3c2-48db-ac48-5fc9de1395f9__create_event` for key milestones:

| Event | Timing |
|---|---|
| Buy packing supplies | T−18 |
| School / municipality notification deadline | T−17 |
| Utility transfer deadline | T−16 |
| Packing checkpoint (Phase 2 complete) | T−8 |
| Confirm movers | T−3 |
| Moving Day — Day 1 | T (all-day) |
| Moving Day — Day 2 | T+1 (all-day, if applicable) |
| Keys handed back | T+1 |

---

## 7 — Local Project Folder (if requested)

Use `mcp__cowork__request_cowork_directory` to let the user pick a folder.
Save the workbook there. Create a `README.md` with:
- Move date and family roster
- Link to Google Drive folder
- Quick guide to the workbook sheets
- Who to contact for each category (admin, logistics, packing leads)

---

## 8 — GitHub Packaging (if requested)

After generating the skill artifacts, provide these steps:

```bash
# 1. Create a GitHub repo (e.g. "move-manager-skill")
git clone https://github.com/YOUR_USERNAME/move-manager-skill.git
cd move-manager-skill

# 2. Add the skill files
#    move-manager-skill/
#    ├── SKILL.md
#    └── README.md  (optional)

# 3. Push
git add .
git commit -m "Add move-manager Cowork skill"
git push origin main

# 4. Install in Cowork
# Settings → Plugins → Add Plugin → paste repo URL
```

---

## Output Checklist

Before finishing, verify:
- [ ] Intake complete — move date, all names/roles, sharing target confirmed
- [ ] All task dates adjusted to actual move date (not example dates)
- [ ] Tasks sheet pre-populated and Excel Table named `TaskList`
- [ ] Gantt formulas reference `TaskList` — no hardcoded bars
- [ ] `scripts/recalc.py` returns zero errors
- [ ] Contacts sheet populated in owner order (row 1 = primary coordinator)
- [ ] Dashboard widget rendered and interactive
- [ ] Google Drive upload complete (if requested)
- [ ] Calendar events created (if requested)
- [ ] README saved to project folder (if folder requested)
