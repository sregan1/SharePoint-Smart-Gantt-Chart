# SharePoint Smart Gantt Chart — SPFx Project Management Web Part

[![Website](https://img.shields.io/badge/Website-sharepointsmartsolutions.com-0078D4?style=for-the-badge&logo=microsoftsharepoint&logoColor=white)](https://sharepointsmartsolutions.com/smart-gantt)
[![User Guide](https://img.shields.io/badge/User_Guide-Read%20the%20Docs-107C10?style=for-the-badge&logo=readthedocs&logoColor=white)](USER-GUIDE.md)
[![Download](https://img.shields.io/badge/Download-Latest%20Release-CA5010?style=for-the-badge&logo=github&logoColor=white)](../../releases/latest)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=for-the-badge)](LICENSE)

A SharePoint Framework (SPFx) web part for project management with five views — Portfolio, Gantt chart, List, Kanban board, and Dashboard — all backed by SharePoint lists. Current release: **v1.7.0** (see the [Changelog](CHANGELOG.md)).

![SPFx](https://img.shields.io/badge/SPFx-1.20.0-0078D4?logo=microsoft&logoColor=white) ![Node](https://img.shields.io/badge/Node-18.x-339933?logo=nodedotjs&logoColor=white) ![React](https://img.shields.io/badge/React-17-61DAFB?logo=react&logoColor=black) ![TypeScript](https://img.shields.io/badge/TypeScript-4.7-3178C6?logo=typescript&logoColor=white) ![PnPjs](https://img.shields.io/badge/PnPjs-3.26-orange) ![pptxgenjs](https://img.shields.io/badge/pptxgenjs-4.0-blueviolet)

![Gantt Chart View](docs/screenshots/screenshot-gantt.png)

---

## Features

- **Portfolio View** — Cross-project overview showing all projects as summary cards with computed health indicators, progress bars, task counts, and a mini date-range timeline. Accessible from the project selector dropdown.
- **Health Status** — Automatic "On Track / At Risk / Overdue" indicators computed from each task's dates and progress percentage — no manual entry required. Shown as badges in the List, Kanban, Gantt tooltip, and Portfolio views, with a "By Health" Gantt bar color option.
- **Gantt Chart** — Custom SVG timeline with drag-to-move, drag-to-resize, drag-to-create, drag-to-link, drag-to-reorder tasks, keyboard move/resize, dependency arrows (FS / SS / FF / SF with lag), auto-shifting dependents with Undo, critical path highlight, baselines with variance, phase grouping, zoom levels (Day / Week / Month / Quarter) plus fit-to-project, and a today indicator
- **List View** — Sortable, Excel-style grid with drag-to-reorder tasks, inline status and priority editing, bulk edit and bulk delete, CSV export, overdue highlighting, progress bars, and health badges
- **Kanban Board** — Drag-and-drop cards across status columns (Not Started → In Progress → On Hold → Completed → Canceled), with health badges, WIP limits, and optional Phase or Assignee swimlanes
- **Task Filter Bar** — Third toolbar row with text search, multi-select Status / Priority / Assignee / Phase filters, and a due-date filter (Overdue / Due Today / Due in 7 days). Active filters persist across view switches; a match count and one-click Clear keep filtering fast
- **Project management** — Each project gets its own SharePoint list with 17 pre-built columns (status, priority, dates, assignee, % complete, phase, milestones, dependencies, baseline dates, and more)
- **Display settings** — Customize colors (including by health), header theme, week numbering, bar style, row height, and show/hide toggles including health badges
- **Export** — Download tasks as Excel or CSV, export a full PowerPoint project report (cover, summary, Gantt chart, and recent activity), save the Gantt as a high-resolution PNG, print or save as PDF, export milestones as an iCal (`.ics`) file, or export the Portfolio as Excel, CSV, PowerPoint, a timeline image (PNG), or print/save the timeline as PDF
- **Import** — Bring in tasks from Excel/CSV files (including MS Project exports) or directly from Microsoft Planner, with a column-mapping screen for non-standard headers; or create a brand new project directly from an import file via the project selector dropdown. Dependencies (predecessors) are resolved to the correct tasks after import — by row number, by title, or MS Project style (e.g. `3FS+2d`). Date order (Month/Day/Year or Day/Month/Year) is auto-detected with a manual override, and a validation preview lets you skip rows with problems
- **People picker** — Assigned To and Project Manager search your directory as you type, or accept free-text external people with an optional email
- **Autocomplete** — the Phase field suggests values already used in the project
- **Undo / Redo** — undo and redo task edits, drags, and dependent shifts (Ctrl+Z / Ctrl+Y)
- **Working calendar** — choose working days and holidays in the web part property pane; scheduling and dependency lag respect them
- **Baselines** — save the current plan as a baseline, then see baseline bars and finish variance on the Gantt
- **Copy link to view** — share a link that opens the same project, view, zoom, and filters
- **Theme and accessibility** — colors follow the site theme and high-contrast mode; roles, labels, and keyboard support throughout
- **Archiving and Recycle Bin** — archive a project to hide it from the selector and Portfolio without deleting it, or send it to the SharePoint recycle bin (93-day recovery) when it's no longer needed
- **Localization** — the full interface is translated into 30 languages and automatically follows each user's SharePoint display-language setting, no configuration required
- **Concurrent-edit protection** — if two people save the same task or project at nearly the same time, the second save is rejected with a clear "changed by someone else" message instead of silently overwriting the first person's changes. Task saves are serialized per task, and a conflict reloads the latest tasks
- **Resilient saves** — throttled requests (429 / 503 / 504) are retried automatically with backoff
- **Keyboard and touch support** — List column headers, Kanban cards, toolbar menus, and Gantt bars are keyboard-operable; Gantt bars can also be dragged and resized with touch or pen input, not just a mouse

---

## Views

### Portfolio View

![Portfolio View](docs/screenshots/screenshot-portfolio.png)

![Portfolio timeline](docs/screenshots/screenshot-portfolio-timeline.png)

- Accessible from the **project selector dropdown** (⊞ Portfolio) — not a tab in the view switcher
- Responsive card grid showing all projects at a glance
- Each card shows: project name, manager avatar, manual status badge, computed health badge, overall progress bar, task count breakdown (Done / Active / At Risk / Overdue), and a mini timeline bar with a today marker
- Header bar shows aggregate health summary (X On Track / Y At Risk / Z Overdue) across all projects
- Search projects by name and optionally **hide completed / canceled** projects
- Sort cards by name, health, status (lifecycle order), or completion percentage — your sort choice is remembered
- **Timeline layout** — a **Cards / Timeline** toggle switches to one chart with every project on a shared date axis: progress-filled bars, health badges, milestone diamonds (open, done, and overdue), dashed planned-date outlines, a today line, Fit / Months / Quarters zoom, and grouping by status, health, or manager
- Filter by health (including **Needs attention**) as well as by name; sort by start date
- Click any card or timeline row to navigate directly into that project's Gantt view; click a milestone to open the Gantt at that date

### Gantt Chart

![Gantt Chart View](docs/screenshots/screenshot-gantt.png)

- Colored project title bar at the top of the timeline
- Three-row toolbar: project/task actions, view/zoom controls, and the Task Filter Bar (see below)
- Undo / Redo buttons and a **Fit** button that zooms to the whole project; Ctrl + mouse wheel also zooms
- Sticky task list on the left; scrollable SVG timeline on the right
- Four zoom levels: Day, Week, Month, Quarter
- Task bars color-coded by status, priority, phase, or health; progress overlay shows % complete
- Drag a bar horizontally to move dates; drag the right edge to resize — works with mouse, touch, or pen input. A live date label follows the drag and the timeline auto-scrolls near the edges; **Esc** cancels
- Moving a task automatically shifts its dependents, with an **Undo** button
- Drag across an empty row to create a task; drag a bar's link handle onto another task to create a dependency
- Drag a task's **⠿** handle in the left panel to reorder it within its phase or parent (Alt + Up / Down from the keyboard)
- Keyboard: focus a bar, then Left/Right moves it one working day, Shift + Left/Right changes the end date, Enter opens it
- Dependency arrows drawn between tasks; link types FS / SS / FF / SF with lag in working days
- **Critical path** highlight and **baseline** bars with finish variance
- Phase rows collapse/expand to group related tasks, with Collapse all / Expand all (remembered)
- Hover tooltip shows task name, dates, status, priority, assignee, % complete, and health indicator
- Today line with red indicator
- **Milestones** render as a ◆ diamond marker instead of a bar, at the task's date on the timeline:

  ![Milestone marker on the Gantt timeline](docs/screenshots/screenshot-milestone.png)

### Task Filter Bar

![Task Filter Bar — active Status filter](docs/screenshots/screenshot-filter-bar.png)

- Third toolbar row, shown whenever the current project has at least one task
- Text search, plus multi-select Status / Priority / Assignee / Phase filters and a due-date filter
- A match count (e.g. *"2 of 10"*) and a one-click **✕ Clear filters** appear once any filter is active
- Active filters persist as you switch between Gantt, List, Kanban, and Dashboard

### List View

![List View](docs/screenshots/screenshot-list.png)

- Click any column header to sort ascending/descending (a third click returns to the manual order)
- Drag a row's **⠿** handle to reorder tasks within a phase or parent — shown while no column sort is active
- Change status or priority inline via dropdown — saves to SharePoint immediately
- **Health** column shows an automatic On Track / At Risk / Overdue badge for each task
- **Predecessors** column shows the names of tasks each row depends on
- Select rows with checkboxes for bulk status, priority, % complete, assignee, or delete; **Export CSV**
- Overdue tasks highlighted in red; non-working days marked
- Phase group rows visually separate tasks
- Subtasks indented under their parent

### Kanban Board

![Kanban View](docs/screenshots/screenshot-kanban.png)

- Five columns matching task statuses; the Canceled column is collapsible
- Optional **WIP limits** per column and **swimlanes** by Phase or Assignee
- Drag cards between columns to update status
- Cards show priority color, tags, health badge, due date, assignee avatar, and progress bar
- Add Task button in each column pre-sets that column's status

### Dashboard

- Status and health summary, overall progress, and phase progress (leaf tasks only; canceled tasks excluded)
- **Burndown** chart, **Workload by Assignee**, and a **Critical Path** list
- Overdue list (oldest first) and recent activity

### Task Panel

Click any task name or **+ Add Task** to open the task panel. It has three tabs:

| Tab | Key fields |
|---|---|
| **Basic** | Name, description, dates, status, priority, % complete slider, assigned to (people picker) |
| **Details** | Phase (auto-colors the bar), milestone toggle, custom bar color picker, notes |
| **Links** | Parent task (sub-task hierarchy), dependencies with link type (FS / SS / FF / SF) and lag, baseline start/finish and variance |

![Task panel — Details tab](docs/screenshots/screenshot-task-panel-details.png)
![Task panel — Links tab](docs/screenshots/screenshot-task-panel-links.png)

---

## Display Settings

Click **⚙ Options** in the toolbar (visible when a project is selected) to open the settings panel.

| Setting | Options |
|---|---|
| **Color Coding** | By Status, By Priority, By Phase (each phase gets a consistent auto-color), **By Health** (On Track = blue, At Risk = orange, Overdue = red) |
| **Header Color** | Dark (default), Navy, Teal, Purple, Light |
| **Week Numbering** | ISO weeks (W23, W24…) or Project-relative (W1, W2, W3… from the first task's start date) |
| **Bar Style** | Gradient or Flat |
| **Row Height** | Compact (36px), Normal (40px), Spacious (52px) |
| **Show / Hide** | Weekend shading, dependency arrows (with sub-options: *Critical path always visible* and *All others on hover only*), critical path highlight, progress % on bars, assignee name on bars, **health status badges** |

Settings are applied live and remembered in your browser's local storage.

**Project-relative week numbers** are particularly useful for presentations — stakeholders can refer to "Week 3" without needing to know the calendar date.

---

## Exporting

![Export menu](docs/screenshots/screenshot-export-menu.png)

All export options are in the **⋯ menu** (top-right of the toolbar).

### Export to Excel

Downloads `<ProjectName> - Tasks.xlsx` with all task columns (name, phase, dates, status, priority, assignee, % complete, milestone flag, notes). Columns are auto-sized to their content.

### Other exports

- **Export Tasks to CSV** — `<ProjectName> - Tasks.csv` (also available from the List view), including ID, dependencies, and baseline dates
- **Export Milestones (iCal)** — `<ProjectName> - Milestones.ics` for import into Outlook or any calendar app
- **Print / Save as PDF** — opens the browser print dialog (allow pop-ups if blocked)
- **Portfolio** — in Portfolio view the ⋯ menu exports Excel, CSV (`Portfolio Summary.csv`), and PowerPoint (the table and the project timeline paginate across slides)
- **Copy Link** — copies a link to the current project, view, zoom, and filters

### Export to PowerPoint

![PowerPoint export — Cover, Summary, and Gantt slides](docs/screenshots/screenshot-pptx-export.png)

Downloads `<ProjectName> - Project Report.pptx` — a four-slide deck:

| Slide | Contents |
|---|---|
| **Cover** | Project title, status, date range, description, and project manager |
| **Summary** | Task counts by status, overall progress bar, and status breakdown |
| **Gantt Timeline** | Full Gantt chart rendered as a high-resolution PNG image |
| **Summary & Recent Activity** | Project overview on the left; tasks completed or updated in the past 7 days on the right |

### Export as Image (PNG)

Renders the full Gantt chart — every task, the complete date range, the project title bar, and the current color/theme settings — as a clean 2× high-resolution PNG. No browser window cropping. Suitable for pasting directly into Word or email.

The export uses the current Display Settings, so you can tune colors and layout before exporting.

---

## Language Support

The web part's interface is localized into 30 languages: Arabic, Chinese (Simplified & Traditional), Czech, Danish, Dutch, English, Finnish, French, German, Greek, Hebrew, Hindi, Hungarian, Indonesian, Italian, Japanese, Korean, Norwegian Bokmål, Polish, Portuguese (Brazil & Portugal), Romanian, Russian, Spanish, Swedish, Thai, Turkish, Ukrainian, and Vietnamese.

There's no in-app language switcher — the displayed language automatically follows each user's SharePoint display-language setting (or the site's default language), falling back to English for any unsupported language. Only interface text is translated; user-entered data (task names, descriptions, notes, phase and assignee names) always displays exactly as typed. See [Language Support](USER-GUIDE.md#16-language-support) in the User Guide for details.

---

## Requirements

| Requirement | Version |
|---|---|
| Node.js | 18.x |
| SharePoint Online | Any |
| SPFx | 1.20.0 |
| Permissions | Site Member or above (list creation requires Site Owner on first use) |

For **Planner import**, a Microsoft 365 admin must approve Graph API permissions once after deployment (see [Planner Import Setup](#planner-import-setup)).

---

## External / Guest User Access

The web part supports **Microsoft 365 guest users** (Azure AD B2B external collaborators) with a small set of caveats.

### What guests can do

Once a guest has been invited to the SharePoint site and granted **Site Member (Contribute)** permission by a Site Owner, they can:

| Feature | Supported |
|---|---|
| View projects, tasks, and all views (Portfolio, Gantt, List, Kanban, Dashboard) | ✅ |
| Add, edit, and delete tasks | ✅ |
| Export to Excel, PowerPoint, and PNG | ✅ (all client-side) |
| Be assigned to tasks | ✅ (type a name, with an optional email, as free text — no Azure AD lookup required) |
| Import tasks from Excel / CSV | ✅ |

### What guests cannot do

| Feature | Limitation | Workaround |
|---|---|---|
| **Create new projects** | Requires "Manage Lists" permission — guests cannot be Site Owners | An internal Site Owner or Member creates the project; guests work within it |
| **Planner import** | Requires `Group.Read.All` Graph permission; guests typically cannot read organizational Planner plans | Export the Planner plan to Excel first, then import via the Excel path |

### Setting up guest access

1. In the SharePoint site, go to **Settings → Site Permissions → Invite People**
2. Enter the guest's email address — they'll receive an invitation email
3. Grant them **Edit** (Contribute) permission, which maps to Site Member access
4. An internal Site Owner should create any new projects before the guest arrives; the guest can then manage all tasks within those projects

> **Note:** Guests must accept the SharePoint invitation and sign in with their Microsoft account (personal, work, or school) before they can access the site. This is standard Microsoft 365 B2B guest behavior and is not specific to this web part.

---

## Getting Started

> **No build required.** Download the pre-built `.sppkg` from the [latest release](../../releases/latest), upload it to your App Catalog, and you're done. The steps below are only needed if you want to modify or develop the web part.

### Deploy (no build needed)

1. Go to the [latest release](../../releases/latest) and download `sharepoint-smart-gantt-chart.sppkg`
2. Upload it to your **SharePoint App Catalog** (tenant-wide or site collection)
3. Approve any API permission requests if prompted (required for Planner import only — see [Planner Import Setup](#planner-import-setup))
4. Add the **Smart Gantt Chart** web part to any SharePoint page

That's it — no Node.js, no build tools, no configuration files.

---

### Develop (build from source)

#### 1. Clone and install

```bash
git clone <repo-url>
cd SharePointSmartGanttChart
npm install
```

#### 2. Configure the workbench URL

`config/serve.json` is excluded from the repo (it contains your tenant URL). Copy the example file and fill in your tenant:

```bash
cp config/serve.json.example config/serve.json
```

Then edit `config/serve.json`:

```json
{
  "port": 4321,
  "https": true,
  "initialPage": "https://<your-tenant>.sharepoint.com/_layouts/15/workbench.aspx"
}
```

#### 3. Trust the dev certificate (first time only)

```bash
gulp trust-dev-cert
```

#### 4. Run the dev server

```bash
gulp serve
```

The browser will open to your SharePoint workbench. Add the **Smart Gantt Chart** web part from the toolbox.

---

## Running the Tests

`npm run test:unit` compiles the logic and components under test (portfolio timeline layout, project stats, date and health helpers, the portfolio view, and the PowerPoint timeline slides) to a temporary folder and runs them with Node's built-in test runner. It needs no SharePoint connection or browser. Test files live in `tests/`.

## Building for Production

```bash
# Bundle (minified)
gulp bundle --ship

# Package the .sppkg
gulp package-solution --ship
```

Upload `sharepoint/solution/sharepoint-smart-gantt-chart.sppkg` to your **SharePoint App Catalog**.

### Automated releases

Pushing a `vX.Y.Z` tag triggers [`.github/workflows/release.yml`](.github/workflows/release.yml). It checks that the tag matches the version in `package.json`, builds the `.sppkg`, and publishes a Release using that version's [CHANGELOG](CHANGELOG.md) section. Pushing commits to `master` does not build or release anything, and no other CI runs on this repo (no build/test workflow on ordinary pushes or PRs).

To release: bump the version in `package.json` and `config/package-solution.json`, add the CHANGELOG entry, commit and push, then tag and push the tag:

```bash
git tag v1.7.0
git push origin v1.7.0
```

---

## How It Works

### SharePoint lists

The web part creates and manages two types of lists on the current site:

| List | Purpose |
|---|---|
| `SmartGantt_Projects` | Registry of all projects (created automatically on first use) |
| `SGP_<ProjectName>_<id>` | One list per project, containing all tasks |

**Project list columns** (created automatically):

| Column | Type | Notes |
|---|---|---|
| Title | Text | Task name |
| TaskDescription | Note | Optional description |
| StartDate | DateTime | |
| DueDate | DateTime | |
| Status | Choice | Not Started / In Progress / Completed / On Hold / Cancelled (stored value; displayed as "Canceled" in the English UI) |
| Priority | Choice | Critical / High / Medium / Low |
| PercentComplete | Number | 0–100 |
| AssignedToName | Text | Assignee display name |
| AssignedToEmail | Text | Assignee email |
| Phase | Text | Groups tasks on the Gantt |
| IsMilestone | Boolean | Renders as a diamond on the Gantt |
| ParentTaskId | Number | ID of parent task (for subtask hierarchy) |
| Dependencies | Text | Comma-separated task IDs with optional link type and lag, e.g. `12,15SS+2` (a bare ID means Finish to Start, no lag) |
| Notes | Note | Rich notes field |
| TaskColor | Text | Hex color override (auto-colors by status if blank) |
| SortOrder | Number | Display order (changed by dragging tasks in the Gantt or List view) |
| BaselineStart | DateTime | Baseline start (added automatically to older lists when permitted) |
| BaselineDue | DateTime | Baseline finish |

Dates are stored at 10:00 UTC so a task's calendar day is the same in every time zone.

---

## Importing Tasks

![Import Tasks dialog — source picker](docs/screenshots/screenshot-import-dialog.png)

**Two import paths:**

- **Import File as New Project** — click the project selector dropdown → **📥 Import File as New Project…** to create a new project directly from an Excel or CSV file
- **Import Tasks into an existing project** — access from the **⋯ menu** → **Import Tasks…**

### From Excel or CSV

1. Drop or browse for a `.xlsx`, `.xls`, `.csv`, or `.ods` file
2. The importer reads the first sheet and detects headers
3. Common column names are auto-mapped (e.g. "Owner" → Assigned To, "Finish" → Due Date)
4. Unrecognized columns appear in the column mapper — assign each to a Smart Gantt field or mark as Skip
5. A preview shows the first 3 rows with mapped values
6. Pick the **date order** (auto-detected; override with Month/Day/Year or Day/Month/Year) — it applies to dates written with numbers such as 03/04/2026
7. A validation preview lists rows with problems (missing name, invalid or reversed dates); tick **Skip rows with problems** to leave them out
8. Click **Import** to create all tasks; any dependency warnings are listed afterward

**Microsoft Project Desktop:** Use File → Save As → Excel Workbook (.xlsx) in Project, then import that file. All standard Project columns are recognized automatically.

### From Microsoft Planner

1. Select **Microsoft Planner** as the source
2. Browse the list of Planner plans you have access to
3. Select a plan — tasks load automatically
4. Planner buckets become Phases; assignments, dates, and % complete are mapped automatically
5. Click **Import**

#### Planner Import Setup

Planner import requires Graph API permissions approved once by a Microsoft 365 admin:

1. Deploy the `.sppkg` to the App Catalog
2. In the **SharePoint Admin Center**, go to **Advanced → API Access**
3. Approve the following requests:
   - `Microsoft Graph — Tasks.Read`
   - `Microsoft Graph — Group.Read.All`
   - `Microsoft Graph — User.ReadBasic.All`

These permissions are tenant-wide and only need to be approved once.

---

## Sample Data

Two ready-to-import `.xlsx` files are included in [`docs/sample-data/`](docs/sample-data/) to help you try the import feature immediately.

| File | Scenario | Phases | Tasks |
|---|---|---|---|
| `Tech-Conference-Tasks.xlsx` | Annual tech conference planning, conference days Oct 1–2 2026 | Planning, Content, Logistics, Marketing | 25 |
| `Website-Rollout-Tasks.xlsx` | Corporate website redesign and launch project | Discovery, Design, Build, Launch | 20 |
| `ERP-Implementation-Tasks.xlsx` | Cloud ERP implementation (Finance + HR modules), Apr–Oct 2026 | Discovery & Planning, Design & Configuration, Data Migration, Build & Integration, Testing & Training, Go-Live & Hypercare | 31 |

Import either file via **⋯ menu → Import Tasks…** — all columns are named to match Smart Gantt's auto-mapping, so no manual column mapping is required.

---

## Project Structure

```
src/
└── webparts/smartGantt/
    ├── SmartGanttWebPart.ts              # Web part entry point
    ├── SmartGanttWebPart.manifest.json
    ├── models/
    │   └── index.ts                      # IProject, ITask, IGanttDisplaySettings,
    │                                     # TaskHealth, ProjectHealth, IProjectTaskStats,
    │                                     # color constants, theme definitions
    ├── loc/
    │   ├── mystrings.d.ts                # ISmartGanttWebPartStrings interface (all loc keys)
    │   └── en-us.js, de-de.js, ...        # One AMD strings module per locale (30 languages)
    ├── utils/
    │   ├── healthUtils.ts                # computeTaskHealth, computeProjectHealth,
    │   │                                 # healthColor, healthLabel — pure functions, no React
    │   └── reorderUtils.ts               # computeReorder, canReorderOnto — drag-to-reorder sortOrder math
    ├── services/
    │   ├── SharePointService.ts          # All SharePoint list operations (PnPjs);
    │                                     # includes getProjectTaskStats, getAllProjectStats
    │   ├── ImportService.ts              # Excel parsing, Planner Graph calls, batch import
    │   └── ExportService.ts              # Excel export, SVG/PNG Gantt rendering
    └── components/
        ├── SmartGantt.tsx                # Root component — state, routing between views
        ├── toolbar/
        │   └── Toolbar.tsx               # Two-row toolbar: project selector (with Portfolio
        │                                 # entry) + view controls
        ├── gantt/
        │   ├── GanttChart.tsx            # Custom SVG Gantt chart
        │   └── GanttSettings.tsx         # Display settings panel
        ├── views/
        │   ├── ListView.tsx              # Sortable grid view with health column
        │   ├── KanbanView.tsx            # Drag-and-drop Kanban board with health badges
        │   ├── DashboardView.tsx         # Summary stats and recent activity
        │   ├── PortfolioView.tsx         # Cross-project card grid with health and stats
        │   └── PortfolioTimeline.tsx     # Portfolio timeline: shared-axis bars and milestones
        ├── panels/
        │   ├── ProjectPanel.tsx          # Create / edit project side panel
        │   └── TaskPanel.tsx             # Create / edit task side panel (3 tabs)
        ├── common/
        │   ├── AutocompleteField.tsx     # Reusable keyboard-navigable suggestion input
        │   └── HealthBadge.tsx           # On Track / At Risk / Overdue / Done pill badge
        ├── import/
        │   ├── ImportPanel.tsx           # 4-step import flow
        │   └── ColumnMapper.tsx          # Column mapping UI with auto-map and preview
        └── localeUtils.ts                # formatString() token substitution + getEffectiveLocale()
```

---

## Tech Stack

| Library | Version | Purpose |
|---|---|---|
| SPFx | 1.20.0 | SharePoint web part framework |
| React | 17.0.1 | UI |
| Fluent UI | 8.125.6 | Microsoft design system components |
| PnPjs | 3.26.0 | SharePoint REST API client |
| SheetJS (xlsx) | 0.20.3 | Excel/CSV file parsing and export (pinned to the SheetJS CDN build — npm's last published version has unfixed CVEs) |
| pptxgenjs | 4.0.1 | PowerPoint export |
| date-fns | 2.30.0 | Date calculations for Gantt rendering and export |

Microsoft Graph is accessed via the SPFx built-in `msGraphClientFactory` — no extra SDK required.

---

## Configuration

The web part property pane has these settings:

| Property | Default | Description |
|---|---|---|
| Title | Smart Gantt Chart | Web part display title |
| Default view | Gantt | View shown first (Gantt, List, Kanban, Dashboard, or Portfolio). A viewer's remembered choice or a shared link takes priority |
| Default zoom | Week | Gantt zoom shown first (Day, Week, Month, or Quarter) |
| Default Portfolio layout | Cards | Portfolio layout shown first (Cards or Timeline). A viewer's remembered choice takes priority |
| Default color coding / header color / bar style | By Phase / Dark / Gradient | Starting Gantt display options. A viewer's own changes in the Options panel take priority |
| Date format | Jan 5, 2026 | How dates are written everywhere: Jan 5, 2026; 5 Jan 2026; MM/DD/YYYY; DD/MM/YYYY; YYYY-MM-DD; or match the page language |
| Working calendar | Mon–Fri | Toggle each weekday as a working day, and list holidays (one `yyyy-MM-dd` date per line) |

All other configuration (projects, tasks, colors, display settings) is managed through the web part UI itself.

---

## Troubleshooting

**"You do not have permission to create lists"** — Project creation requires Site Owner permissions. Ask your SharePoint site owner to create the first project, after which Site Members can manage all tasks within it.

**"Planner plans are not showing up"** — The three Microsoft Graph permissions (`Tasks.Read`, `Group.Read.All`, `User.ReadBasic.All`) have not been approved. A Microsoft 365 admin must approve them once in **SharePoint Admin Center → Advanced → API Access**. See [Planner Import Setup](#planner-import-setup).

**`gulp serve` fails with a certificate error** — Run `gulp trust-dev-cert` once to install the local dev certificate, then retry `gulp serve`.

**`gulp serve` fails with a Node version error** — SPFx 1.20.0 requires Node 18.x exactly. Use [nvm-windows](https://github.com/coreybutler/nvm-windows) to switch: `nvm use 18`.

**Portfolio view is slow to load** — Stats for all projects are fetched in parallel on first visit. For portfolios with 20+ projects, this may take several seconds. A loading spinner is displayed while fetching. Stats are cached until the next project or task change.

**Display settings didn't stick after closing my browser** — Settings are saved to your browser's local storage, keyed to this specific web part on this specific page. Clearing browser data, using a private/incognito window, or viewing the page in a different browser will show the defaults instead of your saved settings.

**A pasted link shows as `https&#58;//…` after I edit the task in the SharePoint list form** — SharePoint's rich-text editor encodes the text in multiline columns. The web part decodes it when it loads the task and shows clickable links. To stop the list form changing it, set **Use enhanced rich text** to **No** on the list's **Notes** and **TaskDescription** columns (new lists already use plain text).

**Portfolio card shows "Stats unavailable"** — The web part couldn't load task statistics for that project, usually due to a permissions issue or a temporary network/throttling problem. Click **↻ Refresh** in the Portfolio header to retry; if it persists, confirm you still have access to that project's underlying SharePoint list.

---

## Known Limitations

- **MS Project Desktop (.mpp files)** — the binary `.mpp` format cannot be parsed in a browser. Use File → Save As → Excel in Project Desktop instead.
- **Planner import** requires admin approval of Graph permissions (one-time setup).
- **Display settings** persist to browser local storage per web part instance, not the web part property bag — they won't follow you to a different browser or carry over if local storage is cleared. Future work could persist them to the property bag instead.
- The web part requires **Site Owner** permissions on the SharePoint site for the first project creation (list creation). Subsequent task operations work with Site Member permissions.
- **Guest users** cannot create projects (list creation requires elevated permissions), but can fully manage tasks in existing projects. See [External / Guest User Access](#external--guest-user-access) for setup instructions.
- **Portfolio view** loads task stats for all projects in parallel on first visit. For portfolios with 30+ projects this may take a few seconds; a spinner is shown while loading.

---

## Screenshots

| | |
|---|---|
| **Portfolio view** | **Gantt chart** |
| ![Portfolio view](docs/screenshots/screenshot-portfolio.png) | ![Gantt chart](docs/screenshots/screenshot-gantt.png) |
| **List view with Health column** | **Kanban board** |
| ![List view](docs/screenshots/screenshot-list.png) | ![Kanban board](docs/screenshots/screenshot-kanban.png) |
| **Display Settings** | **Export menu** |
| ![Display Settings](docs/screenshots/screenshot-display-settings.png) | ![Export menu](docs/screenshots/screenshot-export-menu.png) |
| **Task panel — Details tab** | **Task panel — Links tab** |
| ![Task panel — Details tab](docs/screenshots/screenshot-task-panel-details.png) | ![Task panel — Links tab](docs/screenshots/screenshot-task-panel-links.png) |
| **Task Filter Bar (active filter)** | **Import Tasks dialog** |
| ![Task Filter Bar](docs/screenshots/screenshot-filter-bar.png) | ![Import Tasks dialog](docs/screenshots/screenshot-import-dialog.png) |
| **Milestone marker on the Gantt** | |
| ![Milestone marker](docs/screenshots/screenshot-milestone.png) | |

---

## About

Originally created and released in June 2026 by Sean Regan.

Copyright (c) 2026 Vivity, Inc.

Part of SharePoint Smart Solutions, a software product brand of Vivity, Inc.

## Disclaimer

This software is provided "as is", without warranty of any kind, under the terms of the MIT License. To the extent
permitted by law, Vivity, Inc. and the authors are not liable for any loss or damage arising from its use. Review imported
and edited task data before you rely on it. This project is not affiliated with or endorsed by Microsoft. SharePoint,
Microsoft 365, Microsoft Planner and Microsoft Project are trademarks of Microsoft Corporation.

## License

[MIT](LICENSE) © 2026 Vivity, Inc.
