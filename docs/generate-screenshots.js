'use strict';
// Generates mockup screenshots of the Smart Gantt Chart web part.
// Run with: node docs/generate-screenshots.js

const puppeteer = require('puppeteer-core');
const path = require('path');
const fs = require('fs');

const CHROME = 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe';
const OUT = path.join(__dirname, 'screenshots');
if (!fs.existsSync(OUT)) fs.mkdirSync(OUT, { recursive: true });

// ── Dummy data ─────────────────────────────────────────────────────────────
const PROJECT = { title: 'Website Redesign', color: '#0078D4', status: 'Active' };
const TODAY = new Date('2026-06-07');

// Health helpers (mirrors src/utils/healthUtils.ts logic)
function computeHealth(task) {
  if (task.status === 'Completed' || task.status === 'Cancelled') return 'complete';
  const today = TODAY, end = new Date(task.end), start = new Date(task.start);
  if (end < today) return 'overdue';
  if (start < today && task.status === 'Not Started') return 'at-risk';
  if (task.pct !== undefined) {
    const total = (end - start) / 86400000;
    if (total >= 3) {
      const elapsed = (today - start) / 86400000;
      const expected = (elapsed / total) * 100;
      if (task.pct < expected - 10) return 'at-risk';
    }
  }
  return 'on-track';
}
const HEALTH_COLOR = { complete: '#107C10', 'on-track': '#0078D4', 'at-risk': '#CA5010', overdue: '#D13438' };
const HEALTH_BG    = { complete: '#F1FAF1', 'on-track': '#EFF6FC', 'at-risk': '#FFF4EC', overdue: '#FDF3F4' };
const HEALTH_LABEL = { complete: 'Done', 'on-track': 'On Track', 'at-risk': 'At Risk', overdue: 'Overdue' };
function healthBadge(health, size) {
  const c = HEALTH_COLOR[health], bg = HEALTH_BG[health], label = HEALTH_LABEL[health];
  if (size === 'md') {
    return `<span style="display:inline-flex;align-items:center;gap:5px;padding:3px 10px;border-radius:12px;font-size:12px;font-weight:600;background:${bg};color:${c};white-space:nowrap;"><span style="width:6px;height:6px;border-radius:50%;background:${c};flex-shrink:0;"></span>${label}</span>`;
  }
  return `<span style="display:inline-flex;align-items:center;gap:4px;padding:1px 7px;border-radius:10px;font-size:10px;font-weight:600;background:${bg};color:${c};white-space:nowrap;"><span style="width:5px;height:5px;border-radius:50%;background:${c};flex-shrink:0;"></span>${label}</span>`;
}

const TASKS = [
  { id:1, phase:'Discovery', title:'Requirements Gathering', status:'Completed',   pct:100, assignee:'Sarah M.', start:'2026-05-15', end:'2026-05-27', priority:'High'   },
  { id:2, phase:'Discovery', title:'Stakeholder Interviews',  status:'Completed',   pct:100, assignee:'John S.',  start:'2026-05-18', end:'2026-05-29', priority:'Medium' },
  { id:3, phase:'Discovery', title:'Current State Analysis',  status:'In Progress', pct:75,  assignee:'Sarah M.', start:'2026-05-28', end:'2026-06-06', priority:'High'   },
  { id:4, phase:'Design',    title:'UX Wireframes',           status:'In Progress', pct:40,  assignee:'Amy K.',   start:'2026-06-03', end:'2026-06-17', priority:'Medium', deps:[1,2], baseline:['2026-06-01','2026-06-12'] },
  { id:5, phase:'Design',    title:'Visual Design',           status:'Not Started', pct:0,   assignee:'Amy K.',   start:'2026-06-10', end:'2026-06-24', priority:'Medium', baseline:['2026-06-10','2026-06-24'] },
  { id:6, phase:'Design',    title:'Design Review',           status:'Not Started', pct:0,   assignee:'',         start:'2026-06-27', end:'2026-06-27', milestone:true,   priority:'High',   deps:[5] },
  { id:7, phase:'Development', title:'Frontend Build',        status:'Not Started', pct:0,   assignee:'Mike R.',  start:'2026-06-26', end:'2026-07-17', priority:'Medium', critical:true, baseline:['2026-06-24','2026-07-10'] },
  { id:8, phase:'Development', title:'API Integration',       status:'Not Started', pct:0,   assignee:'Dave C.',  start:'2026-07-08', end:'2026-07-23', priority:'High'   },
  { id:9, phase:'Development', title:'QA Testing',            status:'Not Started', pct:0,   assignee:'Sarah M.', start:'2026-07-21', end:'2026-08-04', priority:'Medium', deps:[7,8], links:{ 8:{type:'SS',lag:2} }, critical:true },
  { id:10, phase:'Development', title:'Go Live',              status:'Not Started', pct:0,   assignee:'',         start:'2026-08-07', end:'2026-08-07', milestone:true,   priority:'Critical', deps:[9], critical:true },
];

// ── Colors ─────────────────────────────────────────────────────────────────
const LINK_LABEL = l => (!l || l.type==='FS' && !l.lag) ? '' : `${l.type}${l.lag>0?'+':l.lag<0?'-':''}${l.lag?Math.abs(l.lag):''}`;
const STATUS_COLOR = {
  'Not Started': '#8B929A', 'In Progress': '#0078D4',
  'Completed': '#107C10',   'On Hold': '#CA5010', 'Cancelled': '#D13438',
};
const STATUS_BG = {
  'Not Started': '#F3F2F1', 'In Progress': '#EFF6FC',
  'Completed': '#F1FAF1',   'On Hold': '#FFF4EC',  'Cancelled': '#FDF3F4',
};
const PRIORITY_COLOR = { Critical:'#D13438', High:'#CA5010', Medium:'#0078D4', Low:'#107C10' };

// ── Gantt SVG ──────────────────────────────────────────────────────────────
function ganttSVG() {
  const D = 8; // px per day
  const LW = 300, TH = 48, HH = 56, RH = 40, BH = 24;
  const range0 = new Date('2026-05-01');
  const range1 = new Date('2026-08-31');
  const days = (d) => Math.round((d - range0) / 86400000);
  const totalDays = days(range1) + 1;
  const TW = totalDays * D;
  const W  = LW + TW;

  // rows: phases + tasks
  const rows = [];
  let lastPhase = null;
  for (const t of TASKS) {
    if (t.phase !== lastPhase) { rows.push({ type:'phase', phase: t.phase }); lastPhase = t.phase; }
    rows.push({ type:'task', task: t });
  }
  const bodyH = rows.length * RH + 20;
  const H = TH + HH + bodyH;

  // month bands
  const months = [
    { label:'May 2026', x:0,   w:31*D },
    { label:'Jun 2026', x:31*D, w:30*D },
    { label:'Jul 2026', x:61*D, w:31*D },
    { label:'Aug 2026', x:92*D, w:31*D },
  ];

  // week bands (Mondays; May 1 = Friday, so Mon Apr 27 = day -4)
  const weekBands = [];
  const todayDate = TODAY;
  const thisMonday = new Date(todayDate);
  thisMonday.setDate(todayDate.getDate() - ((todayDate.getDay() + 6) % 7));

  let wStart = new Date('2026-04-27'); // Mon before May 1
  let wNum = 18;
  while (wStart <= range1) {
    const wx0 = Math.max(0, days(wStart));
    const wx1 = Math.min(totalDays - 1, days(wStart) + 6);
    if (wx1 >= 0) {
      const isCurrent = wStart.getTime() === thisMonday.getTime();
      weekBands.push({ x: wx0 * D, w: (wx1 - wx0 + 1) * D, label: `W${wNum}`, current: isCurrent });
    }
    wStart = new Date(wStart); wStart.setDate(wStart.getDate() + 7);
    wNum++;
  }

  // weekend rects
  const weekendRects = [];
  for (let d = 0; d < totalDays; d++) {
    const dt = new Date(range0); dt.setDate(range0.getDate() + d);
    const dow = dt.getDay();
    if (dow === 0 || dow === 6) {
      weekendRects.push(`<rect x="${LW + d*D}" y="${TH+HH}" width="${D}" height="${bodyH}" fill="#F8F7F6"/>`);
    }
  }

  // rows
  const bars = []; const todayX = LW + days(TODAY)*D + D/2;
  rows.forEach((row, i) => {
    const y0 = TH + HH + i * RH;
    if (row.type === 'phase') {
      bars.push(
        `<rect x="0" y="${y0}" width="${LW}" height="${RH}" fill="#F3F2F1"/>`,
        `<rect x="${LW}" y="${y0}" width="${TW}" height="${RH}" fill="#F8F7F6"/>`,
        `<text x="14" y="${y0+RH/2+4}" font-size="11" font-weight="700" fill="#605E5C" font-family="Segoe UI,sans-serif" letter-spacing="0.5">▼ ${row.phase.toUpperCase()}</text>`,
      );
      return;
    }
    const t = row.task;
    const sc = STATUS_COLOR[t.status] || '#0078D4';
    bars.push(
      `<rect x="0" y="${y0}" width="${LW}" height="${RH}" fill="${i%2===0?'#FFFFFF':'#FAFAFA'}"/>`,
      `<line x1="0" y1="${y0+RH}" x2="${LW}" y2="${y0+RH}" stroke="#F3F2F1" stroke-width="1"/>`,
      `<text x="4" y="${y0+RH/2+5}" font-size="14" fill="#A19F9D" font-family="Segoe UI,sans-serif">⠿</text>`,
      `<circle cx="28" cy="${y0+RH/2}" r="4" fill="${sc}"/>`,
      `<text x="40" y="${y0+RH/2+4}" font-size="12" fill="#323130" font-family="Segoe UI,sans-serif">${t.title.substring(0,32)}</text>`,
    );
    const s = new Date(t.start), e = new Date(t.end);
    const bx = LW + days(s)*D;
    const bw = Math.max(8, (days(e)-days(s)+1)*D);
    const by = y0 + (RH-BH)/2;
    const pw = bw * t.pct/100;

    if (t.milestone) {
      const mx = LW + days(s)*D + D/2, my = y0+RH/2, ms=9;
      bars.push(`<polygon points="${mx},${my-ms} ${mx+ms},${my} ${mx},${my+ms} ${mx-ms},${my}" fill="${sc}" stroke="white" stroke-width="1.5"/>`);
    } else {
      bars.push(
        `<rect x="${bx}" y="${by}" width="${bw}" height="${BH}" rx="4" fill="${sc}28"/>`,
        pw>0 ? `<rect x="${bx}" y="${by}" width="${pw}" height="${BH}" rx="4" fill="${sc}"/>` : '',
        t.critical ? `<rect x="${bx}" y="${by}" width="${bw}" height="${BH}" rx="4" fill="none" stroke="#D13438" stroke-width="1.5" stroke-dasharray="4,2"/>` : '',
      );
      if (t.pct > 0 && bw > 40) bars.push(
        `<text x="${bx+6}" y="${by+BH/2+4}" font-size="10" font-weight="700" fill="${pw>bw*.45?'#fff':sc}" font-family="Segoe UI,sans-serif">${t.pct}%</text>`
      );
    }
    if (t.baseline) {
      const bs = new Date(t.baseline[0]), be = new Date(t.baseline[1]);
      const slipped = e > be;
      bars.push(`<rect x="${LW+days(bs)*D}" y="${y0+(RH-BH)/2+BH+1}" width="${(days(be)-days(bs)+1)*D}" height="3" rx="1.5" fill="${slipped?'#D13438':'#A19F9D'}" opacity="0.85"/>`);
    }
    bars.push(`<line x1="${LW}" y1="${y0+RH}" x2="${LW+TW}" y2="${y0+RH}" stroke="#F3F2F1" stroke-width="1"/>`);
  });

  // Dependency arrows — orthogonal (90°) routing only, matching
  // GanttChart.tsx's renderDependencyArrows() exactly: a forward elbow
  // (H/V/H) for the common case, a routing lane in the mid-gap between rows
  // when the dependency starts after its successor, and a special case when
  // the dependency itself is a milestone (anchored at the diamond's bottom
  // tip, not its bounding box). Previously this drew a smooth Bézier curve,
  // which the real app hasn't used since v1.2.1.
  const taskById2 = new Map(TASKS.map(t => [t.id, t]));
  const rowIdxById = new Map();
  rows.forEach((row, i) => { if (row.type === 'task') rowIdxById.set(row.task.id, i); });
  const arrowPaths = [];
  const MS = 9; // matches the diamond half-size used in the milestone drawing above
  TASKS.forEach(task => {
    if (!task.deps || !task.deps.length) return;
    const taskRowIdx = rowIdxById.get(task.id);
    if (taskRowIdx === undefined) return;
    const toX = LW + days(new Date(task.start)) * D - 2;
    const toY = TH + HH + taskRowIdx * RH + RH / 2;
    task.deps.forEach(depId => {
      const dep = taskById2.get(depId);
      if (!dep) return;
      const depRowIdx = rowIdxById.get(depId);
      if (depRowIdx === undefined) return;
      const fromY = TH + HH + depRowIdx * RH + RH / 2;
      const routePad = Math.max(D * 0.6, 10);

      const link = (task.links && task.links[depId]) || { type:'FS', lag:0 };
      const isCrit = !!(task.critical && dep.critical);
      let labelX = toX, labelAnchor = 'end';
      let pathD;
      if (link.type !== 'FS') {
        const fromSide = link.type === 'FF' ? 'end' : link.type === 'SF' ? 'start' : 'start';
        const toSide = link.type === 'SS' ? 'start' : 'end';
        const fdir = fromSide === 'end' ? 1 : -1, tdir = toSide === 'start' ? -1 : 1;
        const fx2 = LW + (fromSide === 'end' ? days(new Date(dep.end)) + 1 : days(new Date(dep.start))) * D;
        const ax2 = LW + (toSide === 'start' ? days(new Date(task.start)) : days(new Date(task.end)) + 1) * D + tdir * 2;
        const p1 = fx2 + fdir * routePad, q1 = ax2 + tdir * routePad;
        const midY = toY >= fromY ? fromY + RH * 0.5 : fromY - RH * 0.5;
        pathD = `M ${fx2} ${fromY} H ${p1} V ${midY} H ${q1} V ${toY} H ${ax2}`;
        labelX = ax2 + tdir * 4; labelAnchor = tdir === -1 ? 'end' : 'start';
      } else if (dep.milestone) {
        const mx = LW + days(new Date(dep.start)) * D + D / 2;
        const myBottom = fromY + MS;
        if (toX > mx) {
          pathD = `M ${mx} ${myBottom} V ${toY} H ${toX}`;
        } else {
          const barTopY = TH + HH + taskRowIdx * RH + (RH - BH) / 2 - 2;
          pathD = `M ${mx} ${myBottom} V ${barTopY}`;
        }
      } else {
        const fromX = LW + (days(new Date(dep.end)) + 1) * D;
        if (toX >= fromX) {
          const midX = fromX + (toX - fromX) / 2;
          pathD = `M ${fromX} ${fromY} H ${midX} V ${toY} H ${toX}`;
        } else {
          const overshoot = toY >= fromY ? toY - RH * 0.5 : toY + RH * 0.5;
          pathD = `M ${fromX} ${fromY} H ${fromX + routePad} V ${overshoot} H ${toX - routePad} V ${toY} H ${toX}`;
        }
      }
      arrowPaths.push(`<path d="${pathD}" stroke="${isCrit?'#D13438':'#8A8886'}" stroke-width="${isCrit?2:1.5}" fill="none" marker-end="url(#${isCrit?'dep-arrow-crit':'dep-arrow'})"/>`);
      if (LINK_LABEL(link)) arrowPaths.push(`<text x="${labelX}" y="${toY-4}" text-anchor="${labelAnchor}" font-size="9" fill="${isCrit?'#D13438':'#605E5C'}" font-family="Segoe UI,sans-serif">${LINK_LABEL(link)}</text>`);
    });
  });

  const theme = { bg:'#1B1B3A', text:'rgba(255,255,255,0.9)', sub:'rgba(255,255,255,0.55)' };

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" style="background:white;font-family:'Segoe UI',Arial,sans-serif">
  <defs>
    <marker id="dep-arrow" markerWidth="7" markerHeight="5" refX="6" refY="2.5" orient="auto">
      <polygon points="0 0, 7 2.5, 0 5" fill="#8A8886"/>
    </marker>
    <marker id="dep-arrow-crit" markerWidth="7" markerHeight="5" refX="6" refY="2.5" orient="auto">
      <polygon points="0 0, 7 2.5, 0 5" fill="#D13438"/>
    </marker>
  </defs>
  <!-- title bar -->
  <rect width="${W}" height="${TH}" fill="${PROJECT.color}"/>
  <circle cx="24" cy="${TH/2}" r="7" fill="white" opacity="0.25"/>
  <text x="38" y="${TH/2+6}" font-size="17" font-weight="700" fill="white" font-family="Segoe UI,sans-serif">${PROJECT.title}</text>
  <text x="${W-12}" y="${TH/2+5}" font-size="11" fill="rgba(255,255,255,0.7)" text-anchor="end" font-family="Segoe UI,sans-serif">${PROJECT.status}</text>

  <!-- header bg -->
  <rect y="${TH}" width="${LW}" height="${HH}" fill="${theme.bg}"/>
  <rect x="${LW}" y="${TH}" width="${TW}" height="${HH}" fill="${theme.bg}"/>
  <text x="16" y="${TH+HH/2+4}" font-size="11" font-weight="600" fill="${theme.sub}" letter-spacing="0.5" font-family="Segoe UI,sans-serif">TASK NAME</text>
  <text x="${LW-52}" y="${TH+HH/2+5}" font-size="14" fill="${theme.sub}" font-family="Segoe UI,sans-serif">⊟  ⊞</text>

  <!-- month bands -->
  ${months.map(m => `
    <line x1="${LW+m.x}" y1="${TH}" x2="${LW+m.x}" y2="${TH+28}" stroke="rgba(255,255,255,0.15)" stroke-width="1"/>
    <text x="${LW+m.x+6}" y="${TH+18}" font-size="12" font-weight="600" fill="${theme.text}" font-family="Segoe UI,sans-serif">${m.label}</text>
  `).join('')}

  <!-- week bands -->
  ${weekBands.map(w => `
    ${w.current ? `<rect x="${LW+w.x}" y="${TH+28}" width="${w.w}" height="28" fill="rgba(255,215,0,0.15)"/>` : ''}
    <line x1="${LW+w.x}" y1="${TH+28}" x2="${LW+w.x}" y2="${TH+HH}" stroke="rgba(255,255,255,0.1)" stroke-width="1"/>
    <text x="${LW+w.x+3}" y="${TH+HH-9}" font-size="10" fill="${w.current?'#FFD700':theme.sub}" font-weight="${w.current?'700':'400'}" font-family="Segoe UI,sans-serif">${w.label}</text>
  `).join('')}

  <!-- body -->
  <rect y="${TH+HH}" width="${W}" height="${bodyH}" fill="white"/>
  ${weekendRects.join('\n  ')}
  ${arrowPaths.join('\n  ')}
  ${bars.join('\n  ')}

  <!-- divider -->
  <line x1="${LW}" y1="${TH}" x2="${LW}" y2="${H}" stroke="#EDEBE9" stroke-width="2"/>

  <!-- today -->
  <line x1="${todayX}" y1="${TH+HH}" x2="${todayX}" y2="${H}" stroke="#D13438" stroke-width="2" stroke-dasharray="4,3"/>
  <circle cx="${todayX}" cy="${TH+HH}" r="4" fill="#D13438"/>
</svg>`;
}

// ── Shared CSS ─────────────────────────────────────────────────────────────
const CSS = `
* { box-sizing: border-box; margin: 0; padding: 0; }
body { font-family: 'Segoe UI', Arial, sans-serif; background: #FAF9F8; color: #323130; font-size: 14px; }
.webpart { background: #fff; border-radius: 4px; box-shadow: 0 1px 4px rgba(0,0,0,0.08); overflow: hidden; }

/* Toolbar */
.toolbar { background: #fff; border-bottom: 1px solid #EDEBE9; padding: 0 16px; }
.row1, .row2 { display: flex; align-items: center; gap: 8px; height: 44px; }
.row2 { border-top: 1px solid #F3F2F1; }
.project-selector { display:flex; align-items:center; gap:8px; padding:6px 10px; border:1px solid #EDEBE9; border-radius:4px; cursor:pointer; min-width:200px; background:#fff; }
.project-dot { width:10px; height:10px; border-radius:50%; background:${PROJECT.color}; flex-shrink:0; }
.project-name { font-weight:600; font-size:13px; color:#323130; }
.chevron { color:#605E5C; font-size:11px; margin-left:auto; }
.divider { width:1px; height:24px; background:#EDEBE9; margin:0 4px; }
.btn { display:inline-flex; align-items:center; gap:5px; padding:5px 12px; border-radius:4px; font-size:13px; cursor:pointer; border:1px solid transparent; font-family:inherit; }
.btn-primary { background:${PROJECT.color}; color:#fff; border-color:${PROJECT.color}; font-weight:600; }
.btn-secondary { background:#fff; color:#323130; border-color:#EDEBE9; }
.btn-ghost { background:transparent; color:#323130; border:none; padding:5px 8px; }
.zoom-group { display:flex; }
.zoom-btn { padding:4px 10px; font-size:12px; background:#fff; border:1px solid #EDEBE9; cursor:pointer; font-family:inherit; color:#323130; }
.zoom-btn:first-child { border-radius:4px 0 0 4px; }
.zoom-btn:last-child  { border-radius:0 4px 4px 0; }
.zoom-btn.active { background:${PROJECT.color}; color:#fff; border-color:${PROJECT.color}; font-weight:600; }
.view-switcher { display:flex; border:1px solid #EDEBE9; border-radius:4px; overflow:hidden; }
.view-btn { display:flex; align-items:center; gap:4px; padding:5px 12px; font-size:12px; background:#fff; border:none; border-right:1px solid #EDEBE9; cursor:pointer; font-family:inherit; color:#605E5C; }
.view-btn:last-child { border-right:none; }
.view-btn.active { background:#EFF6FC; color:${PROJECT.color}; font-weight:600; }
.settings-btn { padding:5px 10px; font-size:12px; background:#fff; border:1px solid #EDEBE9; border-radius:4px; cursor:pointer; font-family:inherit; color:#323130; }
.icon-btn { padding:5px 10px; font-size:16px; background:#fff; border:1px solid #EDEBE9; border-radius:4px; cursor:pointer; font-family:inherit; color:#323130; line-height:1; }
.row2-left { display:flex; align-items:center; gap:8px; flex:1; }
.row2-right { display:flex; align-items:center; gap:6px; margin-left:auto; }
.today-btn { padding:5px 10px; font-size:12px; background:#fff; border:1px solid #EDEBE9; border-radius:4px; cursor:pointer; color:#323130; font-family:inherit; }

/* Row 3 — Task Filter Bar */
.row3 { display:flex; align-items:center; gap:6px; flex-wrap:wrap; height:40px; border-top:1px solid #F3F2F1; }
.filter-search { width:160px; padding:4px 10px; border-radius:12px; border:1px solid #D2D0CE; font-size:12px; font-family:inherit; color:#323130; }
.filter-chip { display:inline-flex; align-items:center; gap:4px; padding:3px 10px; border-radius:12px; font-size:12px; font-weight:400; cursor:pointer; border:1px solid #D2D0CE; background:#fff; color:#605E5C; font-family:inherit; white-space:nowrap; }
.filter-chip.active { border-color:${PROJECT.color}; background:#EFF6FC; color:${PROJECT.color}; font-weight:600; }
.filter-clear { background:none; border:none; color:${PROJECT.color}; font-size:12px; font-weight:600; cursor:pointer; padding:3px 6px; font-family:inherit; }
.filter-count { font-size:12px; color:#605E5C; }
`;

// ── Task Filter Bar (row 3) ─────────────────────────────────────────────────
// filterState: 'neutral' (no active filters — most screenshots) or an object
// describing an active filter, e.g. { statusActive: true, matchCount: 4, totalCount: 10 }
function filterBarRow(filterState = 'neutral') {
  const active = filterState !== 'neutral';
  const statusActive = active && filterState.statusActive;
  return `<div class="row3">
    <input class="filter-search" type="search" placeholder="Search tasks…" value="${active && filterState.searchText ? filterState.searchText : ''}"/>
    <button class="filter-chip ${statusActive ? 'active' : ''}">Status${statusActive ? ' (1)' : ''} ▾</button>
    <button class="filter-chip">Priority ▾</button>
    <button class="filter-chip">Assignee ▾</button>
    <button class="filter-chip">Phase ▾</button>
    <select class="filter-chip" style="appearance:none;-webkit-appearance:none;padding-right:18px;">
      <option>Any due date</option>
      <option>Overdue</option>
      <option>Due today</option>
      <option>Due in 7 days</option>
    </select>
    ${active ? `
      <span class="filter-count">${filterState.matchCount} of ${filterState.totalCount}</span>
      <button class="filter-clear">✕ Clear filters</button>
    ` : ''}
  </div>`;
}

// ── Toolbar HTML ───────────────────────────────────────────────────────────
function toolbar(view, extra = '', filterState = 'neutral') {
  return `<div class="toolbar">
  <div class="row1">
    <div class="project-selector">
      <div class="project-dot"></div>
      <span class="project-name">${PROJECT.title}</span>
      <span class="chevron">▾</span>
    </div>
    <div class="divider"></div>
    <button class="btn btn-primary">+ Add Task</button>
    <button class="btn btn-secondary">Edit Project</button>
    ${extra}
    <div style="margin-left:auto;display:flex;align-items:center;gap:6px;">
      <button class="settings-btn">🔗 Copy Link</button>
      <button class="settings-btn">⚙ Options</button>
    </div>
  </div>
  <div class="row2">
    <div class="row2-left">
      ${view === 'gantt' ? `
        <button class="today-btn">◉ Today</button>
        <div class="zoom-group">
          <button class="zoom-btn">Day</button>
          <button class="zoom-btn active">Week</button>
          <button class="zoom-btn">Month</button>
          <button class="zoom-btn">Quarter</button>
        </div>
        <button class="today-btn">Fit</button>
      ` : ''}
      <button class="today-btn" title="Undo (Ctrl+Z)">↶</button>
      <button class="today-btn" title="Redo (Ctrl+Y)" style="opacity:0.45;">↷</button>
    </div>
    <div class="row2-right">
      <div class="view-switcher">
        <button class="view-btn">◫ Dashboard</button>
        <button class="view-btn ${view==='list'?'active':''}">☰ List</button>
        <button class="view-btn ${view==='gantt'?'active':''}">▬ Gantt</button>
        <button class="view-btn ${view==='kanban'?'active':''}">⬜ Kanban</button>
      </div>
      <button class="icon-btn">⋯</button>
    </div>
  </div>
  ${filterBarRow(filterState)}
</div>`;
}

// ── Wrapper ────────────────────────────────────────────────────────────────
function page(body, extraCss = '') {
  return `<!DOCTYPE html><html><head><meta charset="utf-8">
<style>${CSS}${extraCss}</style></head><body>
<div style="padding:20px;background:#FAF9F8;min-height:100vh;">
<div class="webpart">${body}</div>
</div></body></html>`;
}

// ── 1. Gantt view ──────────────────────────────────────────────────────────
function ganttPage() {
  const svg = ganttSVG();
  return page(`
    ${toolbar('gantt')}
    <div style="overflow:auto; background:#fff;">
      ${svg}
    </div>
  `);
}

// ── 2. List view ───────────────────────────────────────────────────────────
function listPage(filterState = 'neutral') {
  const fmtDate = d => new Date(d).toLocaleDateString('en-US', {month:'short',day:'numeric',year:'numeric'});
  const isOverdue = d => new Date(d) < TODAY;

  const visibleTasks = (filterState !== 'neutral' && filterState.filterStatuses)
    ? TASKS.filter(t => filterState.filterStatuses.includes(t.status))
    : TASKS;

  let rows = '';
  let lastPhase = null;
  for (const t of visibleTasks) {
    if (t.phase !== lastPhase) {
      rows += `<tr style="background:#F3F2F1;"><td colspan="10" style="padding:6px 12px;font-size:11px;font-weight:700;color:#605E5C;letter-spacing:0.5px;">${t.phase.toUpperCase()}</td></tr>`;
      lastPhase = t.phase;
    }
    const sc = STATUS_COLOR[t.status], sbg = STATUS_BG[t.status];
    const pc = PRIORITY_COLOR[t.priority];
    const due = isOverdue(t.end) && t.status !== 'Completed';
    const health = computeHealth(t);
    const isSel = filterState === 'neutral' && (t.id === 3 || t.id === 4);
    rows += `<tr style="border-bottom:1px solid #F3F2F1;${isSel?'background:#EFF6FC;':''}">
      <td style="padding:10px 0 10px 8px;width:18px;color:#A19F9D;font-size:14px;line-height:1;">⠿</td>
      <td style="padding:10px 0 10px 12px;width:28px;"><input type="checkbox" ${isSel?'checked':''} style="accent-color:${PROJECT.color};"/></td>
      <td style="padding:10px 12px;display:flex;align-items:center;gap:8px;">
        <span style="width:8px;height:8px;border-radius:50%;background:${sc};display:inline-block;flex-shrink:0;"></span>
        <span style="font-size:13px;color:#323130;">${t.milestone?'◆ ':''}${t.title}</span>
      </td>
      <td style="padding:10px 12px;"><span style="padding:2px 8px;border-radius:12px;font-size:11px;font-weight:600;background:${sbg};color:${sc};">${t.status}</span></td>
      <td style="padding:10px 12px;">${healthBadge(health)}</td>
      <td style="padding:10px 12px;"><span style="padding:2px 8px;border-radius:12px;font-size:11px;font-weight:600;background:${sbg};color:${pc};">${t.priority}</span></td>
      <td style="padding:10px 12px;font-size:12px;color:#605E5C;">${fmtDate(t.start)}</td>
      <td style="padding:10px 12px;font-size:12px;color:${due?'#D13438':'#605E5C'};">${fmtDate(t.end)}${due?' ⚠':''}</td>
      <td style="padding:10px 12px;font-size:12px;color:#323130;">${t.assignee||'—'}</td>
      <td style="padding:10px 12px;min-width:120px;">
        <div style="display:flex;align-items:center;gap:6px;">
          <div style="flex:1;height:6px;background:#EDEBE9;border-radius:3px;overflow:hidden;">
            <div style="width:${t.pct}%;height:100%;background:${sc};border-radius:3px;"></div>
          </div>
          <span style="font-size:11px;color:#605E5C;width:28px;text-align:right;">${t.pct}%</span>
        </div>
      </td>
    </tr>`;
  }

  return page(`
    ${toolbar('list', '', filterState)}
    ${filterState === 'neutral' ? `<div style="display:flex;align-items:center;gap:8px;padding:8px 16px;background:#EFF6FC;border-bottom:1px solid #90C8F6;font-size:12px;flex-wrap:wrap;">
      <span style="font-weight:700;color:#323130;">2 selected</span>
      <select class="filter-chip" style="appearance:none;"><option>Set status…</option></select>
      <select class="filter-chip" style="appearance:none;"><option>Set priority…</option></select>
      <input class="filter-search" style="width:120px;border-radius:4px;" placeholder="Assign to…"/><button class="btn btn-secondary" style="padding:3px 10px;font-size:12px;">Assign</button>
      <input class="filter-search" style="width:90px;border-radius:4px;" placeholder="% complete"/><button class="btn btn-secondary" style="padding:3px 10px;font-size:12px;">Set %</button>
      <button class="btn btn-secondary" style="padding:3px 10px;font-size:12px;color:#D13438;">Delete selected</button>
      <button class="btn btn-ghost" style="font-size:12px;color:${PROJECT.color};">Clear selection</button>
      <button class="btn btn-secondary" style="padding:3px 10px;font-size:12px;margin-left:auto;">Export CSV</button>
    </div>` : `<div style="display:flex;justify-content:flex-end;padding:8px 16px;border-bottom:1px solid #F3F2F1;"><button class="btn btn-secondary" style="padding:3px 10px;font-size:12px;">Export CSV</button></div>`}
    <div style="overflow:auto;background:#fff;">
      <table style="width:100%;border-collapse:collapse;">
        <thead>
          <tr style="background:#F3F2F1;border-bottom:1px solid #EDEBE9;">
            <th style="padding:10px 0 10px 8px;width:18px;"></th>
            <th style="padding:10px 0 10px 12px;width:28px;"><input type="checkbox" style="accent-color:${PROJECT.color};"/></th>
            <th style="padding:10px 12px;font-size:11px;font-weight:600;color:#605E5C;text-align:left;min-width:250px;">TASK NAME ↑</th>
            <th style="padding:10px 12px;font-size:11px;font-weight:600;color:#605E5C;text-align:left;">STATUS</th>
            <th style="padding:10px 12px;font-size:11px;font-weight:600;color:#605E5C;text-align:left;">HEALTH</th>
            <th style="padding:10px 12px;font-size:11px;font-weight:600;color:#605E5C;text-align:left;">PRIORITY</th>
            <th style="padding:10px 12px;font-size:11px;font-weight:600;color:#605E5C;text-align:left;">START</th>
            <th style="padding:10px 12px;font-size:11px;font-weight:600;color:#605E5C;text-align:left;">DUE</th>
            <th style="padding:10px 12px;font-size:11px;font-weight:600;color:#605E5C;text-align:left;">ASSIGNED TO</th>
            <th style="padding:10px 12px;font-size:11px;font-weight:600;color:#605E5C;text-align:left;min-width:120px;">PROGRESS</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
    </div>
  `);
}

// ── 2b. List view — active Task Filter Bar ──────────────────────────────────
// The Filter Bar is a real, documented feature (README/USER-GUIDE §4) that
// had no screenshot anywhere in docs/screenshots — this demonstrates it live.
function filterActivePage() {
  const inProgressCount = TASKS.filter(t => t.status === 'In Progress').length;
  return listPage({
    statusActive: true,
    filterStatuses: ['In Progress'],
    matchCount: inProgressCount,
    totalCount: TASKS.length,
  });
}

// ── 3. Kanban view ─────────────────────────────────────────────────────────
function kanbanPage() {
  const cols = ['Not Started','In Progress','On Hold','Completed','Cancelled'];
  const colLabel = c => c === 'Cancelled' ? 'Canceled' : c;
  const WIP = { 'In Progress': 3 };
  const fmtDate = d => new Date(d).toLocaleDateString('en-US', {month:'short',day:'numeric'});

  function card(t) {
    const sc = STATUS_COLOR[t.status], pc = PRIORITY_COLOR[t.priority];
    const initials = t.assignee ? t.assignee.split(' ').map(w=>w[0]).join('').substring(0,2) : null;
    const health = computeHealth(t);
    return `<div style="background:#fff;border:1px solid #EDEBE9;border-radius:6px;padding:10px;margin-bottom:8px;box-shadow:0 1px 3px rgba(0,0,0,0.04);">
      <div style="display:flex;align-items:flex-start;gap:6px;margin-bottom:6px;">
        <div style="width:6px;height:6px;border-radius:50%;background:${pc};flex-shrink:0;margin-top:5px;"></div>
        <span style="font-size:13px;font-weight:600;color:#323130;line-height:1.3;">${t.milestone?'◆ ':''}${t.title}</span>
      </div>
      <div style="display:flex;gap:4px;flex-wrap:wrap;margin-bottom:6px;">
        <span style="padding:1px 6px;border-radius:10px;font-size:10px;font-weight:600;background:${STATUS_BG[t.status]};color:${sc};">${t.status}</span>
        <span style="padding:1px 6px;border-radius:10px;font-size:10px;background:#F3F2F1;color:#605E5C;">${t.phase}</span>
        ${healthBadge(health)}
      </div>
      ${!t.milestone ? `<div style="font-size:11px;color:#605E5C;margin-bottom:6px;">${fmtDate(t.start)} → ${fmtDate(t.end)}</div>` : ''}
      <div style="display:flex;align-items:center;gap:6px;">
        <div style="flex:1;height:4px;background:#EDEBE9;border-radius:2px;overflow:hidden;">
          <div style="width:${t.pct}%;height:100%;background:${sc};border-radius:2px;"></div>
        </div>
        ${initials ? `<div style="width:20px;height:20px;border-radius:50%;background:${sc};color:#fff;font-size:9px;font-weight:700;display:flex;align-items:center;justify-content:center;">${initials}</div>` : ''}
      </div>
    </div>`;
  }

  const colHtml = cols.map(col => {
    const colTasks = TASKS.filter(t => t.status === col);
    if (col === 'Cancelled') {
      // Collapsed Canceled column (collapsible, still a drop target)
      return `<div style="width:40px;flex-shrink:0;background:#F3F2F1;border-radius:6px;padding:10px 0;display:flex;flex-direction:column;align-items:center;gap:10px;cursor:pointer;" title="Expand Canceled column">
        <span style="font-size:11px;color:#605E5C;">▸</span>
        <span style="writing-mode:vertical-rl;font-size:12px;font-weight:700;color:#323130;">Canceled</span>
        <span style="background:#EDEBE9;color:#605E5C;font-size:11px;font-weight:600;padding:1px 7px;border-radius:10px;">${colTasks.length}</span>
      </div>`;
    }
    const limit = WIP[col];
    const exceeded = limit && colTasks.length > limit;
    const wip = limit
      ? `<span style="font-size:10px;font-weight:600;padding:1px 6px;border-radius:10px;border:1px solid ${exceeded?'#D13438':'#D2D0CE'};color:${exceeded?'#D13438':'#605E5C'};background:${exceeded?'#FDF3F4':'#fff'};">${exceeded?'⚠ ':''}WIP ${colTasks.length}/${limit}</span>`
      : `<span style="font-size:10px;color:#8A8886;padding:1px 6px;border-radius:10px;border:1px dashed #D2D0CE;">WIP</span>`;
    return `<div style="flex:1;min-width:0;background:${exceeded?'#FDF3F4':'#F3F2F1'};border-radius:6px;padding:10px;display:flex;flex-direction:column;">
      <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;gap:6px;">
        <span style="font-size:12px;font-weight:700;color:#323130;">${colLabel(col)}</span>
        <span style="display:flex;align-items:center;gap:6px;">${wip}<span style="background:#EDEBE9;color:#605E5C;font-size:11px;font-weight:600;padding:1px 7px;border-radius:10px;">${colTasks.length}</span></span>
      </div>
      ${colTasks.map(card).join('')}
      <div style="margin-top:4px;text-align:center;padding:6px;font-size:12px;color:#8A8886;cursor:pointer;">+ Add Task</div>
    </div>`;
  }).join('');

  const swimlanes = `<div style="padding:10px 16px 0;background:#FAF9F8;display:flex;align-items:center;gap:8px;font-size:12px;color:#605E5C;">
    <label>Swimlanes</label>
    <select style="padding:4px 8px;border:1px solid #D2D0CE;border-radius:4px;font-size:12px;font-family:inherit;color:#323130;background:#fff;"><option>None</option><option>Assignee</option><option>Phase</option></select>
  </div>`;

  return page(`
    ${toolbar('kanban')}
    ${swimlanes}
    <div style="padding:12px 16px 16px;display:flex;gap:12px;background:#FAF9F8;min-height:600px;">
      ${colHtml}
    </div>
  `);
}

// ── 4. Task panel ──────────────────────────────────────────────────────────
function taskPanelPage() {
  const t = TASKS[3]; // UX Wireframes
  const svg = ganttSVG();

  return page(`
    ${toolbar('gantt')}
    <div style="display:flex;position:relative;overflow:hidden;">
      <div style="flex:1;overflow:auto;">${svg}</div>
      <div style="width:420px;flex-shrink:0;border-left:1px solid #EDEBE9;background:#fff;display:flex;flex-direction:column;height:740px;overflow:auto;">
        <div style="padding:16px 20px;border-bottom:1px solid #EDEBE9;display:flex;align-items:center;justify-content:space-between;">
          <span style="font-size:16px;font-weight:700;color:#323130;">Edit Task</span>
          <button style="border:none;background:none;font-size:18px;color:#605E5C;cursor:pointer;">✕</button>
        </div>
        <!-- Tabs -->
        <div style="display:flex;border-bottom:1px solid #EDEBE9;">
          <div style="padding:10px 20px;font-size:13px;font-weight:600;color:${PROJECT.color};border-bottom:2px solid ${PROJECT.color};cursor:pointer;">Basic</div>
          <div style="padding:10px 20px;font-size:13px;color:#605E5C;cursor:pointer;">Details</div>
          <div style="padding:10px 20px;font-size:13px;color:#605E5C;cursor:pointer;">Links</div>
        </div>
        <!-- Fields -->
        <div style="padding:20px;display:flex;flex-direction:column;gap:16px;flex:1;">
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Task Name <span style="color:#D13438;">*</span></label>
            <input style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;font-size:13px;font-family:inherit;color:#323130;" value="${t.title}"/>
          </div>
          <div style="display:flex;gap:12px;">
            <div style="flex:1;">
              <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Start Date</label>
              <input type="text" style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;font-size:13px;font-family:inherit;color:#323130;" value="Jun 3, 2026"/>
            </div>
            <div style="flex:1;">
              <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Due Date</label>
              <input type="text" style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;font-size:13px;font-family:inherit;color:#323130;" value="Jun 17, 2026"/>
            </div>
          </div>
          <div style="display:flex;gap:12px;">
            <div style="flex:1;">
              <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Status</label>
              <select style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;font-size:13px;font-family:inherit;color:#323130;">
                <option>Not Started</option>
                <option selected>In Progress</option>
                <option>Completed</option>
                <option>On Hold</option>
                <option>Canceled</option>
              </select>
            </div>
            <div style="flex:1;">
              <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Priority</label>
              <select style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;font-size:13px;font-family:inherit;color:#323130;">
                <option>Critical</option>
                <option>High</option>
                <option selected>Medium</option>
                <option>Low</option>
              </select>
            </div>
          </div>
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">% Complete</label>
            <div style="display:flex;align-items:center;gap:10px;">
              <input type="range" min="0" max="100" value="40" style="flex:1;accent-color:${PROJECT.color};"/>
              <span style="font-size:13px;font-weight:600;color:${PROJECT.color};width:36px;text-align:right;">40%</span>
            </div>
          </div>
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Assigned To</label>
            <input style="width:100%;padding:7px 10px;border:1px solid ${PROJECT.color};border-radius:4px;font-size:13px;font-family:inherit;color:#323130;" value="Am" placeholder="Search people…"/>
            <div style="border:1px solid #EDEBE9;border-radius:4px;box-shadow:0 4px 12px rgba(0,0,0,0.10);margin-top:2px;background:#fff;font-size:12px;overflow:hidden;">
              <div style="padding:5px 10px;font-size:10px;font-weight:700;color:#605E5C;background:#F3F2F1;letter-spacing:0.4px;">PEOPLE IN DIRECTORY</div>
              <div style="padding:7px 10px;background:#EFF6FC;"><strong>Am</strong>y Kim <span style="color:#605E5C;">· amy.kim@contoso.com</span></div>
              <div style="padding:7px 10px;"><strong>Am</strong>anda Lopez <span style="color:#605E5C;">· amanda.lopez@contoso.com</span></div>
              <div style="padding:7px 10px;border-top:1px solid #EDEBE9;color:#323130;">Use “Am” (external / not in directory)</div>
            </div>
            <div style="margin-top:8px;">
              <label style="display:block;font-size:11px;color:#605E5C;margin-bottom:2px;">Email (optional)</label>
              <input style="width:100%;padding:6px 10px;border:1px solid #EDEBE9;border-radius:4px;font-size:12px;font-family:inherit;" placeholder="name@company.com"/>
            </div>
          </div>
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Description</label>
            <textarea style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;font-size:13px;font-family:inherit;color:#323130;resize:none;height:72px;">Create low-fidelity wireframes for all key screens including homepage, product pages, and checkout flow.</textarea>
          </div>
        </div>
        <div style="padding:16px 20px;border-top:1px solid #EDEBE9;display:flex;gap:8px;justify-content:flex-end;">
          <button class="btn btn-secondary">Cancel</button>
          <button class="btn btn-primary">Save</button>
        </div>
      </div>
    </div>
  `);
}

// ── 5. Display settings ────────────────────────────────────────────────────
function displaySettingsPage() {
  const svg = ganttSVG();
  return page(`
    ${toolbar('gantt')}
    <div style="display:flex;position:relative;">
      <div style="flex:1;overflow:auto;">${svg}</div>
      <div style="width:330px;flex-shrink:0;border-left:1px solid #EDEBE9;background:#fff;height:860px;overflow:auto;padding:16px;">
        <div style="font-size:15px;font-weight:700;color:#323130;margin-bottom:16px;padding-bottom:12px;border-bottom:1px solid #EDEBE9;">Display Settings</div>

        <div style="margin-bottom:16px;">
          <div style="font-size:12px;font-weight:600;color:#323130;margin-bottom:8px;">Color Coding</div>
          ${['By Status','By Priority','By Phase','By Health'].map((o,i)=>`
          <label style="display:flex;align-items:center;gap:8px;padding:4px 0;cursor:pointer;">
            <input type="radio" name="color" ${i===0?'checked':''} style="accent-color:${PROJECT.color};"/> <span style="font-size:13px;color:#323130;">${o}</span>
          </label>`).join('')}
        </div>

        <div style="margin-bottom:16px;">
          <div style="font-size:12px;font-weight:600;color:#323130;margin-bottom:8px;">Header Theme</div>
          <div style="display:flex;gap:6px;">
            ${[['#1B1B3A','Dark'],['#1565C0','Navy'],['#00695C','Teal'],['#4527A0','Purple'],['#F3F2F1','Light']].map(([c,l],i)=>`
            <div style="width:32px;height:28px;background:${c};border-radius:4px;border:${i===0?`2px solid ${PROJECT.color}`:'2px solid transparent'};cursor:pointer;display:flex;align-items:center;justify-content:center;">
              ${i===0?`<span style="color:white;font-size:10px;">✓</span>`:''}
            </div>`).join('')}
          </div>
        </div>

        <div style="margin-bottom:16px;">
          <div style="font-size:12px;font-weight:600;color:#323130;margin-bottom:8px;">Week Numbering</div>
          ${['ISO Weeks (W23, W24…)','Project Weeks (W1, W2…)'].map((o,i)=>`
          <label style="display:flex;align-items:center;gap:8px;padding:4px 0;cursor:pointer;">
            <input type="radio" name="week" ${i===0?'checked':''} style="accent-color:${PROJECT.color};"/> <span style="font-size:13px;color:#323130;">${o}</span>
          </label>`).join('')}
        </div>

        <div style="margin-bottom:16px;">
          <div style="font-size:12px;font-weight:600;color:#323130;margin-bottom:8px;">Bar Style</div>
          ${['Gradient','Flat'].map((o,i)=>`
          <label style="display:flex;align-items:center;gap:8px;padding:4px 0;cursor:pointer;">
            <input type="radio" name="bar" ${i===0?'checked':''} style="accent-color:${PROJECT.color};"/> <span style="font-size:13px;color:#323130;">${o}</span>
          </label>`).join('')}
        </div>

        <div style="margin-bottom:16px;">
          <div style="font-size:12px;font-weight:600;color:#323130;margin-bottom:8px;">Row Height</div>
          ${['Compact (36px)','Normal (40px)','Spacious (52px)'].map((o,i)=>`
          <label style="display:flex;align-items:center;gap:8px;padding:4px 0;cursor:pointer;">
            <input type="radio" name="row" ${i===1?'checked':''} style="accent-color:${PROJECT.color};"/> <span style="font-size:13px;color:#323130;">${o}</span>
          </label>`).join('')}
        </div>

        <div>
          <div style="font-size:12px;font-weight:600;color:#323130;margin-bottom:8px;">Show / Hide</div>
          ${(() => {
            // Matches DEFAULT_GANTT_SETTINGS in models/index.ts: dependency
            // arrows on with both sub-options on by default; critical path
            // highlight off by default (a separate toggle from arrow visibility).
            const toggleRow = (label, on, indent) => `
              <label style="display:flex;align-items:center;gap:8px;padding:5px 0;cursor:pointer;${indent ? 'padding-left:20px;' : ''}">
                <div style="width:32px;height:18px;background:${on?PROJECT.color:'#EDEBE9'};border-radius:9px;position:relative;flex-shrink:0;">
                  <div style="width:14px;height:14px;background:white;border-radius:50%;position:absolute;top:2px;${on?'right:2px':'left:2px'};box-shadow:0 1px 3px rgba(0,0,0,0.2);"></div>
                </div>
                <span style="font-size:13px;color:${indent?'#605E5C':'#323130'};">${label}</span>
              </label>`;
            return [
              toggleRow('Weekend shading', true, false),
              toggleRow('Dependency arrows', true, false),
              toggleRow('Critical path always visible', true, true),
              toggleRow('All others on hover only', true, true),
              toggleRow('Critical path highlight', false, false),
              toggleRow('Progress % on bars', true, false),
              toggleRow('Assignee name on bars', false, false),
              toggleRow('Health status badges', true, false),
            ].join('');
          })()}
        </div>
      </div>
    </div>
  `);
}

// ── 6. Export menu ─────────────────────────────────────────────────────────
function exportMenuPage() {
  const svg = ganttSVG();
  return page(`
    ${toolbar('gantt')}
    <div style="position:relative;">
      <div style="overflow:auto;">${svg}</div>
      <!-- Callout positioned near top-right -->
      <div style="position:absolute;top:4px;right:12px;background:#fff;border:1px solid #EDEBE9;border-radius:4px;box-shadow:0 4px 16px rgba(0,0,0,0.12);min-width:230px;z-index:100;overflow:hidden;">
        <div style="padding:4px 0;">
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">📥&ensp;Import Tasks…</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">📊&ensp;Export to Excel</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;background:#EFF6FC;display:flex;align-items:center;gap:8px;">📑&ensp;Export to PowerPoint</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">🖼&ensp;Export as Image (PNG)</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">🖨&ensp;Print / Save as PDF</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">📄&ensp;Export Tasks to CSV</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">📅&ensp;Export Milestones (iCal)</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">🖼&ensp;Export as Image (PNG)</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">🖨&ensp;Print / Save as PDF</div>
          <div style="height:1px;background:#EDEBE9;margin:4px 0;"></div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">📐&ensp;Set Baseline…</div>
          <div style="height:1px;background:#EDEBE9;margin:4px 0;"></div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;">✏️&ensp;Edit Project</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;">🗄️&ensp;Archive Project</div>
          <div style="padding:9px 16px;font-size:13px;color:#D13438;cursor:pointer;">🗑️&ensp;Send to Recycle Bin</div>
        </div>
      </div>
    </div>
  `);
}

// ── 6b. Import Tasks dialog — source picker ────────────────────────────────
// Mirrors ImportPanel.tsx's "source" step: two source cards (Excel/CSV,
// Microsoft Planner) plus the step indicator and footer. Excel/CSV is shown
// selected with a file already dropped, since that's the path that also
// covers MS Project, Asana, Monday.com, Jira, etc. (anything that exports to
// Excel/CSV) — there is no separate picker button per external tool.
function importSourceDialogPage() {
  const svg = ganttSVG();
  const steps = ['Source', 'Map', 'Import', 'Done'];
  const activeIdx = 0;

  const stepBar = steps.map((label, i) => {
    const state = i < activeIdx ? 'done' : i === activeIdx ? 'active' : 'pending';
    const circleBg = state === 'done' ? '#107C10' : state === 'active' ? PROJECT.color : '#EDEBE9';
    const circleColor = state === 'pending' ? '#8A8886' : '#fff';
    const labelColor = state === 'pending' ? '#8A8886' : '#323130';
    const connector = i < steps.length - 1
      ? `<div style="flex:1;height:2px;background:${state === 'done' ? '#107C10' : '#EDEBE9'};margin:0 8px 22px;"></div>`
      : '';
    return `
      <div style="display:flex;flex-direction:column;align-items:center;gap:6px;">
        <div style="width:28px;height:28px;border-radius:50%;background:${circleBg};color:${circleColor};
          display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:700;flex-shrink:0;">${state === 'done' ? '✓' : i + 1}</div>
        <span style="font-size:11px;font-weight:${state === 'active' ? 700 : 400};color:${labelColor};white-space:nowrap;">${label}</span>
      </div>
      ${connector}`;
  }).join('');

  // Side panel is a normal flex item with an explicit height (matching the
  // pattern already used by panelShell()/taskPanelPage() elsewhere in this
  // file), not absolutely positioned — safer to size correctly than an
  // overlay/scrim approach, and consistent with how every other panel
  // screenshot in this generator is built.
  return page(`
    ${toolbar('gantt')}
    <div style="display:flex;position:relative;overflow:hidden;">
      <div style="flex:1;overflow:auto;">${svg}</div>
      <div style="width:640px;flex-shrink:0;border-left:1px solid #EDEBE9;background:#fff;
        height:740px;display:flex;flex-direction:column;">

        <div style="padding:18px 24px;border-bottom:1px solid #EDEBE9;display:flex;align-items:center;justify-content:space-between;flex-shrink:0;">
          <span style="font-size:16px;font-weight:700;color:#323130;">Import Tasks into "${PROJECT.title}"</span>
          <button style="border:none;background:none;font-size:18px;color:#605E5C;cursor:pointer;">✕</button>
        </div>

        <div style="padding:20px 24px;overflow:auto;flex:1;">
          <div style="display:flex;align-items:flex-start;margin-bottom:26px;">${stepBar}</div>

          <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:20px;">
            <div style="border:2px solid ${PROJECT.color};border-radius:8px;padding:20px 16px;text-align:center;cursor:pointer;background:#EFF6FC;">
              <div style="font-size:30px;margin-bottom:8px;">📊</div>
              <div style="font-size:14px;font-weight:700;color:#323130;margin-bottom:4px;">Excel / CSV</div>
              <div style="font-size:12px;color:#605E5C;line-height:1.4;">Upload .xlsx, .xls, or .csv — including exports from MS Project Desktop</div>
            </div>
            <div style="border:1px solid #EDEBE9;border-radius:8px;padding:20px 16px;text-align:center;cursor:pointer;">
              <div style="font-size:30px;margin-bottom:8px;">📋</div>
              <div style="font-size:14px;font-weight:700;color:#323130;margin-bottom:4px;">Microsoft Planner</div>
              <div style="font-size:12px;color:#605E5C;line-height:1.4;">Import tasks directly from any Planner plan in your Microsoft 365 account</div>
            </div>
          </div>

          <div style="border:2px dashed ${PROJECT.color};border-radius:8px;padding:28px;text-align:center;background:#FAFDFF;">
            <div style="font-size:26px;margin-bottom:6px;">✅</div>
            <div style="font-size:14px;color:#323130;"><strong>Website-Rollout-Tasks.xlsx</strong></div>
            <div style="font-size:12px;color:#605E5C;margin-top:4px;">20 rows · 9 columns — click to change</div>
          </div>

          <div style="margin-top:16px;display:flex;align-items:center;gap:8px;">
            <span style="font-size:22px;font-weight:700;color:${PROJECT.color};">20</span>
            <span style="font-size:13px;color:#605E5C;">tasks found in Website-Rollout-Tasks.xlsx</span>
          </div>
        </div>

        <div style="padding:16px 24px;border-top:1px solid #EDEBE9;display:flex;gap:10px;flex-shrink:0;">
          <button class="btn btn-primary">Next: Map Columns →</button>
          <button class="btn btn-secondary">Cancel</button>
        </div>
      </div>
    </div>
  `);
}

// ── 6c. Milestone tagged on the Gantt timeline ─────────────────────────────
// A focused, zoomed-in crop around a milestone diamond with its hover
// tooltip open, mirroring the real tooltip content/structure in GanttChart.tsx
// (title, date, status + priority, % complete, health badge, phase — no
// assignee row since milestones here are unassigned) and its dark #1B1B3A
// styling from GanttChart.module.scss.
function milestoneZoomPage() {
  const D = 26; // wider per-day spacing than the full gantt, for a clear close-up
  const LW = 260, RH = 52, BH = 30;
  const range0 = new Date('2026-06-20');
  const days = (d) => Math.round((d - range0) / 86400000);

  const rows = [
    { title: 'Visual Design', status: 'Not Started', pct: 0, start: '2026-06-10', end: '2026-06-24', priority: 'Medium' },
    { title: 'Design Review', status: 'Not Started', pct: 0, start: '2026-06-27', end: '2026-06-27', priority: 'High', milestone: true, phase: 'Design' },
    { title: 'Frontend Build', status: 'Not Started', pct: 0, start: '2026-06-26', end: '2026-07-17', priority: 'Medium' },
  ];
  const totalDays = days(new Date('2026-07-04')) + 1;
  const TW = totalDays * D;
  const W = LW + TW;
  const bodyH = rows.length * RH + 16;
  const HH = 34;
  const H = HH + bodyH;

  const bars = [];
  let milestoneCx = 0, milestoneCy = 0;
  rows.forEach((t, i) => {
    const y0 = HH + i * RH;
    const sc = STATUS_COLOR[t.status];
    bars.push(
      `<rect x="0" y="${y0}" width="${LW}" height="${RH}" fill="${i % 2 === 0 ? '#FFFFFF' : '#FAFAFA'}"/>`,
      `<line x1="0" y1="${y0 + RH}" x2="${W}" y2="${y0 + RH}" stroke="#F3F2F1" stroke-width="1"/>`,
      `<circle cx="10" cy="${y0 + RH / 2}" r="4" fill="${sc}"/>`,
      `<text x="22" y="${y0 + RH / 2 + 4}" font-size="13" fill="#323130" font-family="Segoe UI,sans-serif">${t.milestone ? '◆ ' : ''}${t.title}</text>`,
    );
    const s = new Date(t.start), e = new Date(t.end);
    const bx = LW + days(s) * D;
    const by = y0 + (RH - BH) / 2;
    if (t.milestone) {
      const ms = 13;
      const mx = bx + D / 2, my = y0 + RH / 2;
      milestoneCx = mx; milestoneCy = my;
      bars.push(`<polygon points="${mx},${my - ms} ${mx + ms},${my} ${mx},${my + ms} ${mx - ms},${my}" fill="${sc}" stroke="#D13438" stroke-width="2"/>`);
    } else {
      const bw = Math.max(10, (days(e) - days(s) + 1) * D);
      bars.push(`<rect x="${bx}" y="${by}" width="${bw}" height="${BH}" rx="4" fill="${sc}28"/>`);
    }
  });

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" style="background:white;font-family:'Segoe UI',Arial,sans-serif">
    <rect y="0" width="${LW}" height="${HH}" fill="#1B1B3A"/>
    <rect x="${LW}" y="0" width="${TW}" height="${HH}" fill="#1B1B3A"/>
    <text x="16" y="${HH / 2 + 4}" font-size="11" font-weight="600" fill="rgba(255,255,255,0.55)" letter-spacing="0.5" font-family="Segoe UI,sans-serif">TASK NAME</text>
    ${(() => {
      let out = '';
      for (let d = 0; d < totalDays; d += 1) {
        const dt = new Date(range0); dt.setDate(range0.getDate() + d);
        if (dt.getDate() % 7 === 0 || d === 0) {
          out += `<text x="${LW + d * D + 4}" y="${HH - 10}" font-size="10" fill="rgba(255,255,255,0.6)" font-family="Segoe UI,sans-serif">${dt.toLocaleDateString('en-US', { month: 'short', day: 'numeric' })}</text>`;
        }
      }
      return out;
    })()}
    <rect y="${HH}" width="${W}" height="${bodyH}" fill="white"/>
    ${bars.join('\n    ')}
  </svg>`;

  // Tooltip — matches GanttChart.tsx's real content order and
  // GanttChart.module.scss's .tooltip styling (#1B1B3A bg, white text, 6px
  // radius). Positioned below-right of the diamond (mirroring the real
  // component's cursor-relative placement) within an explicitly-sized canvas
  // — absolutely-positioned children don't grow a shrink-to-fit parent, and
  // .webpart clips at its own box, so an implicit canvas size would risk
  // silently cropping the tooltip out of the screenshot.
  const TOOLTIP_W = 240, TOOLTIP_H = 150;
  const health = 'on-track';
  const tooltipLeft = milestoneCx + 15;
  const tooltipTop = milestoneCy + 10;
  const tooltip = `
    <div style="position:absolute;left:${tooltipLeft}px;top:${tooltipTop}px;
      background:#1B1B3A;color:#fff;border-radius:6px;padding:10px 14px;font-size:12px;
      pointer-events:none;box-shadow:0 4px 16px rgba(0,0,0,0.3);width:${TOOLTIP_W}px;box-sizing:border-box;line-height:1.6;">
      <div style="font-weight:600;font-size:13px;margin-bottom:4px;">Design Review</div>
      <div style="display:flex;gap:6px;align-items:center;color:rgba(255,255,255,0.8);">
        <span>📅</span><span>Jun 27, 2026 → Jun 27, 2026</span>
      </div>
      <div style="display:flex;gap:6px;align-items:center;color:rgba(255,255,255,0.8);">
        <span style="width:8px;height:8px;border-radius:50%;background:${STATUS_COLOR['Not Started']};display:inline-block;flex-shrink:0;"></span>
        <span>Not Started</span><span style="margin-left:4px;">▪</span><span>High</span>
      </div>
      <div style="display:flex;gap:6px;align-items:center;color:rgba(255,255,255,0.8);">
        <span>⬛</span><span>0% complete</span>
      </div>
      <div style="display:flex;gap:6px;align-items:center;">${healthBadge(health, 'md')}</div>
      <div style="display:flex;gap:6px;align-items:center;color:rgba(255,255,255,0.8);">
        <span>🏷</span><span>Design</span>
      </div>
    </div>`;

  const CANVAS_W = Math.max(W, tooltipLeft + TOOLTIP_W + 20);
  const CANVAS_H = Math.max(H, tooltipTop + TOOLTIP_H + 12);

  return page(`
    <div style="position:relative;width:${CANVAS_W}px;height:${CANVAS_H}px;">
      <div style="position:absolute;top:0;left:0;">${svg}</div>
      ${tooltip}
    </div>
  `);
}

// ── Shared panel shell ─────────────────────────────────────────────────────
function panelShell(activeTab, titleText, content) {
  const svg = ganttSVG();
  const tab = t => `
    <button style="padding:7px 16px;font-size:13px;font-weight:${t===activeTab?600:400};
      color:${t===activeTab?PROJECT.color:'#605E5C'};
      border-bottom:${t===activeTab?`2px solid ${PROJECT.color}`:'2px solid transparent'};
      background:transparent;border:none;cursor:pointer;">${t.charAt(0).toUpperCase()+t.slice(1)}</button>`;
  return page(`
    ${toolbar('gantt')}
    <div style="display:flex;position:relative;overflow:hidden;">
      <div style="flex:1;overflow:auto;">${svg}</div>
      <div style="width:460px;flex-shrink:0;border-left:1px solid #EDEBE9;background:#fff;
                  display:flex;flex-direction:column;height:740px;">
        <!-- Panel header -->
        <div style="padding:16px 20px;border-bottom:1px solid #EDEBE9;display:flex;align-items:center;justify-content:space-between;">
          <span style="font-size:16px;font-weight:700;color:#323130;">${titleText}</span>
          <button style="border:none;background:none;font-size:18px;color:#605E5C;cursor:pointer;">✕</button>
        </div>
        <!-- Project banner -->
        <div style="display:flex;align-items:center;gap:8px;background:${PROJECT.color}12;
                    border-radius:4px;padding:8px 12px;margin:12px 20px 0;">
          <div style="width:10px;height:10px;border-radius:50%;background:${PROJECT.color};"></div>
          <span style="font-size:12px;color:#605E5C;">Project: <strong style="color:#323130;">${PROJECT.title}</strong></span>
        </div>
        <!-- Tabs -->
        <div style="display:flex;border-bottom:1px solid #EDEBE9;margin:10px 20px 0;padding:0;">
          ${tab('basic')}${tab('details')}${tab('links')}
        </div>
        <!-- Content -->
        <div style="flex:1;overflow:auto;padding:20px;">
          ${content}
        </div>
        <!-- Footer -->
        <div style="padding:14px 20px;border-top:1px solid #EDEBE9;display:flex;gap:8px;">
          <button class="btn btn-primary" style="min-width:120px;">Save Changes</button>
          <button class="btn btn-secondary">Cancel</button>
        </div>
      </div>
    </div>
  `);
}

// ── 7. Task panel — Details tab ────────────────────────────────────────────
function taskPanelDetailsPage() {
  const COLORS = ['#0078D4','#107C10','#CA5010','#8764B8','#038387','#D13438','#C43148','#00B7C3','#881798','#498205'];
  const selectedColor = '#8764B8'; // purple — shown as custom bar color for this task

  const swatches = [
    // "Auto" swatch
    `<div title="Auto color" style="width:28px;height:28px;border-radius:50%;
      background:linear-gradient(135deg,#ccc 50%,#fff 50%);cursor:pointer;
      border:2px solid #EDEBE9;box-sizing:border-box;flex-shrink:0;"></div>`,
    // Palette swatches
    ...COLORS.map(c => `
      <div style="width:28px;height:28px;border-radius:50%;background:${c};cursor:pointer;
        border:${c===selectedColor?'3px solid #323130':'2px solid transparent'};
        outline:${c===selectedColor?`2px solid ${c}`:'none'};
        outline-offset:2px;box-sizing:border-box;flex-shrink:0;"></div>`),
    // Rainbow custom swatch
    `<div title="Pick a custom color" style="width:28px;height:28px;border-radius:50%;
      background:conic-gradient(red,yellow,lime,cyan,blue,magenta,red);
      border:2px solid #EDEBE9;cursor:pointer;box-sizing:border-box;flex-shrink:0;"></div>`,
  ].join('');

  const content = `
    <div style="display:flex;flex-direction:column;gap:16px;">

      <!-- Phase -->
      <div>
        <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Phase</label>
        <div style="position:relative;">
          <input value="Design" style="width:100%;padding:7px 10px;border:1px solid ${PROJECT.color};
            border-radius:4px;font-size:13px;font-family:inherit;color:#323130;box-sizing:border-box;"/>
        </div>
        <div style="font-size:11px;color:#605E5C;margin-top:4px;">
          Groups tasks visually on the Gantt. Start typing to see existing phases.
        </div>
      </div>

      <!-- Milestone toggle -->
      <div style="display:flex;align-items:center;justify-content:space-between;padding:4px 0;">
        <div>
          <div style="font-size:12px;font-weight:600;color:#323130;">Milestone</div>
          <div style="font-size:12px;color:#605E5C;margin-top:2px;">No</div>
        </div>
        <div style="width:44px;height:22px;background:#EDEBE9;border-radius:11px;position:relative;cursor:pointer;flex-shrink:0;">
          <div style="width:18px;height:18px;background:#fff;border-radius:50%;position:absolute;
            top:2px;left:2px;box-shadow:0 1px 3px rgba(0,0,0,0.2);"></div>
        </div>
      </div>

      <!-- Custom bar color -->
      <div>
        <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:6px;">
          Custom Bar Color <span style="font-weight:400;color:#605E5C;">(optional)</span>
        </label>
        <div style="display:flex;gap:7px;flex-wrap:wrap;align-items:center;">
          ${swatches}
        </div>
        <div style="display:flex;align-items:center;gap:6px;margin-top:6px;">
          <div style="width:10px;height:10px;border-radius:50%;background:${selectedColor};"></div>
          <span style="font-size:11px;color:#605E5C;">Custom color: ${selectedColor}</span>
        </div>
      </div>

      <!-- Notes -->
      <div>
        <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Notes</label>
        <textarea style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;
          font-size:13px;font-family:inherit;color:#323130;resize:none;height:108px;box-sizing:border-box;">Focus on mobile-first responsive layouts. Review with Sarah on brand guidelines before final approval. Figma source: figma.com/file/xyz</textarea>
      </div>

    </div>`;

  return panelShell('details', 'Edit: UX Wireframes', content);
}

// ── 8. Task panel — Links tab ──────────────────────────────────────────────
function taskPanelLinksPage() {
  // Show API Integration (task 8) which depends on UX Wireframes + Frontend Build
  const depChips = [
    { title: 'UX Wireframes',      color: '#0078D4', type: 'Finish to Start (FS)', lag: 0 },
    { title: 'Current State Analysis', color: '#0078D4', type: 'Start to Start (SS)', lag: 2 },
  ].map(d => `
    <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:6px 8px;background:#EFF6FC;border:1px solid #90C8F6;border-radius:6px;">
      <span style="display:inline-flex;align-items:center;gap:6px;flex:1 1 120px;font-size:12px;color:#323130;">
        <span style="width:6px;height:6px;border-radius:50%;background:${d.color};flex-shrink:0;"></span>${d.title}
      </span>
      <select style="width:170px;padding:4px 6px;border:1px solid #D2D0CE;border-radius:4px;font-size:12px;font-family:inherit;background:#fff;"><option>${d.type}</option></select>
      <input value="${d.lag}" style="width:44px;padding:4px 6px;border:1px solid #D2D0CE;border-radius:4px;font-size:12px;font-family:inherit;text-align:center;"/>
      <button style="background:none;border:none;cursor:pointer;padding:0 4px;color:#0078D4;font-size:18px;line-height:1;">×</button>
    </div>`).join('') + `<div style="font-size:11px;color:#605E5C;">Lag is in working days. Use a negative number for lead time.</div>`;

  const depOptions = ['Select a task…','Requirements Gathering','Visual Design','Frontend Build','QA Testing']
    .map((o,i) => `<option${i===0?' value=""':''}>${o}</option>`).join('');

  const parentOptions = [
    'None (top-level task)',
    'Requirements Gathering',
    'Current State Analysis',
    'UX Wireframes',
    'Frontend Build',
  ].map((o,i) => `<option${i===0?' selected':''}>${o}</option>`).join('');

  const content = `
    <div style="display:flex;flex-direction:column;gap:20px;">

      <!-- Parent Task -->
      <div>
        <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Parent Task</label>
        <select style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;
          font-size:13px;font-family:inherit;color:#323130;background:#fff;">
          ${parentOptions}
        </select>
        <div style="font-size:11px;color:#605E5C;margin-top:4px;">
          Makes this a sub-task, shown indented below the parent.
        </div>
      </div>

      <!-- Depends On -->
      <div>
        <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:6px;">Depends On</label>

        <!-- Chips -->
        <div style="display:flex;flex-direction:column;gap:8px;margin-bottom:10px;">
          ${depChips}
        </div>

        <!-- Add dependency dropdown -->
        <select style="width:100%;padding:7px 10px;border:1px solid #EDEBE9;border-radius:4px;
          font-size:13px;font-family:inherit;color:#605E5C;background:#fff;">
          ${depOptions}
        </select>

        <div style="font-size:11px;color:#605E5C;margin-top:6px;">
          Task cannot start until these are completed.
        </div>
      </div>

      <!-- Baseline (read-only) -->
      <div>
        <label style="display:block;font-size:12px;font-weight:600;color:#323130;margin-bottom:4px;">Baseline</label>
        <div style="font-size:12px;color:#323130;display:flex;flex-direction:column;gap:4px;">
          <div><strong>Baseline start</strong> Jul 8, 2026 <span style="color:#605E5C;">(on baseline)</span></div>
          <div><strong>Baseline finish</strong> Jul 17, 2026 <span style="color:#605E5C;">(4 working day(s) later)</span></div>
        </div>
      </div>

    </div>`;

  return panelShell('links', 'Edit: API Integration', content);
}

// ── 9. PowerPoint export preview ──────────────────────────────────────────
// Renders a pixel-accurate HTML mock of the exported PPTX slides so the docs
// can show what the output looks like without needing LibreOffice to convert.
function pptxPreviewPage() {
  // Slide dimensions: 13.33" × 7.5" @ 96 dpi = 1280 × 720px
  const W = 1280, H = 720;
  const COLOR = PROJECT.color;
  const hex = c => c.replace('#','');

  // ── Stat data ───────────────────────────────────────────────────────────
  const byStatus = { 'Completed':2, 'In Progress':2, 'Not Started':5, 'On Hold':0, 'Cancelled':1 };
  const total = Object.values(byStatus).reduce((a,b)=>a+b,0);
  const overallPct = Math.round(TASKS.reduce((s,t)=>s+t.pct,0)/TASKS.length);

  const statItems = [
    { label:'Total Tasks',  value:total, bg:'#F3F2F1', fg:'#323130' },
    { label:'Completed',    value:byStatus['Completed'],   bg:'#F1FAF1', fg:'#107C10' },
    { label:'In Progress',  value:byStatus['In Progress'], bg:'#EFF6FC', fg:'#0078D4' },
    { label:'On Hold',      value:byStatus['On Hold'],     bg:'#FFF4EC', fg:'#CA5010' },
    { label:'Not Started',  value:byStatus['Not Started'], bg:'#F3F2F1', fg:'#605E5C' },
  ];

  const statusRows = [
    { label:'Completed',   color:'#107C10' },
    { label:'In Progress', color:'#0078D4' },
    { label:'Not Started', color:'#8B929A' },
    { label:'On Hold',     color:'#CA5010' },
    { label:'Canceled',    color:'#D13438' },
  ];

  // ── Slide 1: Cover ──────────────────────────────────────────────────────
  const coverSlide = `
    <div style="width:${W}px;height:${H}px;background:${COLOR};position:relative;
                font-family:'Segoe UI',Arial,sans-serif;overflow:hidden;flex-shrink:0;">
      <!-- White lower panel -->
      <div style="position:absolute;bottom:0;left:0;right:0;height:220px;background:#fff;"></div>

      <!-- "PROJECT REPORT" label -->
      <div style="position:absolute;top:86px;left:62px;font-size:13px;color:rgba(255,255,255,0.7);
                  letter-spacing:3px;font-weight:400;">PROJECT REPORT</div>

      <!-- Project title -->
      <div style="position:absolute;top:110px;left:62px;right:62px;font-size:50px;font-weight:700;
                  color:#fff;line-height:1.15;">${PROJECT.title}</div>

      <!-- Status + dates -->
      <div style="position:absolute;top:290px;left:62px;font-size:18px;color:rgba(255,255,255,0.88);">
        Status: ${PROJECT.status}
      </div>
      <div style="position:absolute;top:320px;left:62px;font-size:15px;color:rgba(255,255,255,0.65);">
        Jun 1, 2026  →  Aug 31, 2026
      </div>

      <!-- Description (in white panel) -->
      <div style="position:absolute;bottom:140px;left:62px;right:62px;font-size:14px;color:#323130;line-height:1.5;">
        A full redesign of the company website including UX research, visual design,<br>
        frontend development, and QA — targeting a Q3 2026 launch.
      </div>

      <!-- Project Manager -->
      <div style="position:absolute;bottom:90px;left:62px;font-size:13px;color:#605E5C;">
        Project Manager: Sarah Miller
      </div>

      <!-- Generated date -->
      <div style="position:absolute;bottom:24px;right:24px;font-size:11px;color:#605E5C;">
        Generated June 4, 2026
      </div>
    </div>`;

  // ── Slide 2: Project Summary ────────────────────────────────────────────
  const barW = W - 100; // progress bar total width in px
  const fillW = Math.round(barW * overallPct / 100);

  const summarySlide = `
    <div style="width:${W}px;height:${H}px;background:#fff;position:relative;
                font-family:'Segoe UI',Arial,sans-serif;overflow:hidden;flex-shrink:0;">
      <!-- Header bar -->
      <div style="position:absolute;top:0;left:0;right:0;height:82px;background:${COLOR};
                  display:flex;align-items:center;padding:0 38px;justify-content:space-between;">
        <span style="font-size:24px;font-weight:700;color:#fff;">Project Summary</span>
        <span style="font-size:14px;color:rgba(255,255,255,0.65);">${PROJECT.title}</span>
      </div>

      <!-- Stat boxes -->
      <div style="position:absolute;top:105px;left:0;right:0;display:flex;justify-content:center;gap:14px;padding:0 32px;">
        ${statItems.map(s=>`
          <div style="flex:1;background:${s.bg};border:1px solid #EDEBE9;border-radius:6px;
                      padding:14px 10px 10px;text-align:center;">
            <div style="font-size:38px;font-weight:700;color:${s.fg};line-height:1;">${s.value}</div>
            <div style="font-size:12px;color:#605E5C;margin-top:8px;">${s.label}</div>
          </div>`).join('')}
      </div>

      <!-- Progress bar -->
      <div style="position:absolute;top:310px;left:50px;right:50px;">
        <div style="display:flex;justify-content:space-between;align-items:baseline;margin-bottom:8px;">
          <span style="font-size:14px;font-weight:700;color:#323130;">Overall Progress</span>
          <span style="font-size:14px;font-weight:700;color:${COLOR};">${overallPct}%</span>
        </div>
        <div style="height:18px;background:#EDEBE9;border-radius:4px;overflow:hidden;">
          <div style="width:${overallPct}%;height:100%;background:${COLOR};border-radius:4px;"></div>
        </div>
      </div>

      <!-- Status breakdown -->
      <div style="position:absolute;top:385px;left:50px;right:50px;">
        <div style="font-size:13px;font-weight:700;color:#323130;margin-bottom:12px;">Status Breakdown</div>
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:6px 40px;">
          ${statusRows.map(s=>{
            const cnt = byStatus[s.label]||0;
            const pct = Math.round(cnt/total*100);
            return `<div style="display:flex;align-items:center;gap:8px;font-size:13px;color:#323130;">
              <div style="width:10px;height:10px;border-radius:50%;background:${s.color};flex-shrink:0;"></div>
              ${s.label}: <strong>${cnt}</strong> <span style="color:#605E5C;">(${pct}%)</span>
            </div>`;
          }).join('')}
        </div>
      </div>
    </div>`;

  // ── Slide 3: Gantt Timeline ─────────────────────────────────────────────
  // Embed the full gantt SVG, scaled to fit the slide width
  const svg = ganttSVG();
  const ganttSlide = `
    <div style="width:${W}px;height:${H}px;background:#fff;position:relative;
                font-family:'Segoe UI',Arial,sans-serif;overflow:hidden;flex-shrink:0;">
      <!-- Header bar -->
      <div style="position:absolute;top:0;left:0;right:0;height:72px;background:${COLOR};
                  display:flex;align-items:center;padding:0 38px;justify-content:space-between;z-index:1;">
        <span style="font-size:24px;font-weight:700;color:#fff;">Gantt Timeline</span>
        <span style="font-size:14px;color:rgba(255,255,255,0.65);">${PROJECT.title}</span>
      </div>
      <!-- Gantt SVG scaled to fit below the header -->
      <div style="position:absolute;top:72px;left:0;right:0;bottom:0;overflow:hidden;">
        <div style="transform:scale(0.78);transform-origin:top left;width:128%;">
          ${svg}
        </div>
      </div>
    </div>`;

  // ── Page layout: 3 slides stacked vertically with slide labels ──────────
  const slideCSS = `
    body { background:#6B6B6B; margin:0; padding:0; }
    .deck { display:flex; flex-direction:column; align-items:center; gap:0; padding:32px 40px; }
    .slide-wrap { display:flex; flex-direction:column; align-items:flex-start; margin-bottom:28px; }
    .slide-label { font-family:'Segoe UI',Arial,sans-serif; font-size:12px; color:rgba(255,255,255,0.7);
                   margin-bottom:6px; letter-spacing:0.5px; }
    .slide { box-shadow: 0 4px 24px rgba(0,0,0,0.5); }
  `;

  return `<!DOCTYPE html><html><head><meta charset="utf-8">
<style>${slideCSS}</style></head><body>
<div class="deck">
  <div class="slide-wrap">
    <div class="slide-label">SLIDE 1 — Cover</div>
    <div class="slide">${coverSlide}</div>
  </div>
  <div class="slide-wrap">
    <div class="slide-label">SLIDE 2 — Project Summary</div>
    <div class="slide">${summarySlide}</div>
  </div>
  <div class="slide-wrap">
    <div class="slide-label">SLIDE 3 — Gantt Timeline</div>
    <div class="slide">${ganttSlide}</div>
  </div>
</div>
</body></html>`;
}

// ── 10. Portfolio view ─────────────────────────────────────────────────────
function portfolioPage(layout = 'cards') {
  const PROJECTS_DATA = [
    {
      id: 1, title: 'Website Redesign', color: '#0078D4', status: 'Active',
      manager: 'Sarah M.', start: '2026-05-15', end: '2026-08-07',
      tasks: TASKS,
    },
    {
      id: 2, title: 'Mobile App Launch', color: '#107C10', status: 'Active',
      manager: 'Mike R.', start: '2026-04-01', end: '2026-07-31',
      tasks: [
        { status:'Completed',   pct:100, priority:'High',   start:'2026-04-01', end:'2026-04-20' },
        { status:'Completed',   pct:100, priority:'Medium', start:'2026-04-15', end:'2026-05-05' },
        { status:'In Progress', pct:85,  priority:'High',   start:'2026-05-01', end:'2026-05-30' },
        { status:'In Progress', pct:60,  priority:'High',   start:'2026-05-20', end:'2026-06-15' },
        { status:'In Progress', pct:30,  priority:'Medium', start:'2026-06-01', end:'2026-06-30' },
        { status:'Not Started', pct:0,   priority:'Medium', start:'2026-07-01', end:'2026-07-25' },
        { status:'Not Started', pct:0,   priority:'Low',    start:'2026-07-15', end:'2026-07-31' },
      ],
    },
    {
      id: 3, title: 'Data Platform Migration', color: '#CA5010', status: 'Planning',
      manager: 'Dave C.', start: '2026-06-01', end: '2026-09-30',
      tasks: [
        { status:'Not Started', pct:0,  priority:'Critical', start:'2026-05-15', end:'2026-06-01' },
        { status:'Not Started', pct:0,  priority:'High',     start:'2026-06-10', end:'2026-07-10' },
        { status:'Not Started', pct:0,  priority:'Medium',   start:'2026-07-01', end:'2026-08-15' },
        { status:'Not Started', pct:0,  priority:'Medium',   start:'2026-08-01', end:'2026-09-15' },
        { status:'Not Started', pct:0,  priority:'Low',      start:'2026-09-01', end:'2026-09-30' },
      ],
    },
    {
      id: 4, title: 'Brand Refresh', color: '#8764B8', status: 'On Hold',
      manager: 'Amy K.', start: '2026-03-01', end: '2026-06-01',
      tasks: [
        { status:'Completed',   pct:100, priority:'High',   start:'2026-03-01', end:'2026-03-20' },
        { status:'Completed',   pct:100, priority:'Medium', start:'2026-03-15', end:'2026-04-05' },
        { status:'In Progress', pct:50,  priority:'High',   start:'2026-04-01', end:'2026-05-15' },
        { status:'Not Started', pct:0,   priority:'High',   start:'2026-05-10', end:'2026-06-01' },
      ],
    },
  ];

  const portfolioRange0 = new Date('2026-03-01');
  const portfolioRange1 = new Date('2026-10-31');
  const totalMs = portfolioRange1 - portfolioRange0;

  function miniTimeline(start, end) {
    const s = new Date(start), e = new Date(end);
    const left = Math.max(0, Math.min(100, ((s - portfolioRange0) / totalMs) * 100));
    const right = Math.max(0, Math.min(100, ((e - portfolioRange0) / totalMs) * 100));
    const width = Math.max(2, right - left);
    const todayPct = Math.max(0, Math.min(100, ((TODAY - portfolioRange0) / totalMs) * 100));
    return `<div style="position:relative;height:6px;background:#F3F2F1;border-radius:3px;margin:8px 0 2px;">
      <div style="position:absolute;left:${left}%;width:${width}%;height:100%;background:#EDEBE9;border-radius:3px;"></div>
      <div style="position:absolute;left:${todayPct}%;width:2px;height:100%;background:#D13438;border-radius:1px;top:0;"></div>
    </div>
    <div style="display:flex;justify-content:space-between;font-size:10px;color:#8A8886;">
      <span>${new Date(start).toLocaleDateString('en-US',{month:'short',year:'numeric'})}</span>
      <span>${new Date(end).toLocaleDateString('en-US',{month:'short',year:'numeric'})}</span>
    </div>`;
  }

  const cards = PROJECTS_DATA.map(proj => {
    const tasks = proj.tasks;
    const total = tasks.length;
    const completedCount = tasks.filter(t => t.status === 'Completed').length;
    const inProgressCount = tasks.filter(t => t.status === 'In Progress').length;
    const overallPct = total ? Math.round(tasks.reduce((s, t) => s + t.pct, 0) / total) : 0;

    // Compute per-task health for at-risk/overdue counts
    const healthCounts = tasks.map(t => computeHealth(t));
    const overdueCount = healthCounts.filter(h => h === 'overdue').length;
    const atRiskCount  = healthCounts.filter(h => h === 'at-risk').length;

    // Project-level health: worst of critical/high tasks
    const critHighTasks = tasks.filter(t => t.priority === 'Critical' || t.priority === 'High');
    let projHealth = 'complete';
    for (const t of tasks) {
      const h = computeHealth(t);
      if (h === 'overdue' && (t.priority === 'Critical' || t.priority === 'High')) { projHealth = 'overdue'; break; }
      if (h === 'overdue') projHealth = projHealth === 'complete' ? 'at-risk' : projHealth;
      if (h === 'at-risk' && projHealth !== 'overdue') projHealth = 'at-risk';
      if (h === 'on-track' && projHealth === 'complete') projHealth = 'on-track';
    }
    if (tasks.every(t => t.status === 'Completed')) projHealth = 'complete';
    if (proj.status === 'On Hold' || proj.status === 'Planning') projHealth = projHealth === 'overdue' ? 'at-risk' : projHealth;

    const statusColor = { Active:'#107C10', Planning:'#0078D4', 'On Hold':'#CA5010', Completed:'#8A8886' };
    const statusBg    = { Active:'#F1FAF1', Planning:'#EFF6FC', 'On Hold':'#FFF4EC', Completed:'#F3F2F1' };
    const sc = statusColor[proj.status] || '#8A8886';
    const sbg = statusBg[proj.status]   || '#F3F2F1';

    const initials = proj.manager.split(' ').map(w => w[0]).join('').substring(0, 2);

    const fmtEndDate = d => new Date(d).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
    return `<div style="background:#fff;border:1px solid #EDEBE9;border-radius:8px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,0.06);display:flex;flex-direction:column;">
      <!-- Colored left accent + header -->
      <div style="padding:14px 16px 12px;border-bottom:1px solid #F3F2F1;border-left:4px solid ${proj.color};">
        <div style="display:flex;align-items:center;gap:10px;margin-bottom:10px;">
          <div style="width:36px;height:36px;border-radius:50%;background:${proj.color};color:#fff;font-size:13px;font-weight:700;display:flex;align-items:center;justify-content:center;flex-shrink:0;">${initials}</div>
          <div style="flex:1;min-width:0;">
            <div style="font-size:14px;font-weight:700;color:#323130;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${proj.title}</div>
            <div style="font-size:11px;color:#605E5C;margin-top:2px;">${proj.manager} &nbsp;·&nbsp; <span style="font-weight:600;color:#323130;">Due: ${fmtEndDate(proj.end)}</span></div>
          </div>
        </div>
        <div style="display:flex;align-items:center;gap:8px;">
          <span style="padding:4px 12px;border-radius:12px;font-size:12px;font-weight:700;background:${sbg};color:${sc};border:1px solid ${sc}30;">${proj.status}</span>
          <span style="padding:4px 12px;border-radius:12px;font-size:12px;font-weight:700;background:${HEALTH_BG[projHealth]};color:${HEALTH_COLOR[projHealth]};border:1px solid ${HEALTH_COLOR[projHealth]}30;display:inline-flex;align-items:center;gap:5px;"><span style="width:7px;height:7px;border-radius:50%;background:${HEALTH_COLOR[projHealth]};display:inline-block;flex-shrink:0;"></span>${HEALTH_LABEL[projHealth]}</span>
        </div>
      </div>
      <!-- Progress -->
      <div style="padding:12px 16px 0;">
        <div style="display:flex;justify-content:space-between;align-items:baseline;margin-bottom:5px;">
          <span style="font-size:11px;color:#605E5C;">Overall progress</span>
          <span style="font-size:12px;font-weight:700;color:${proj.color};">${overallPct}%</span>
        </div>
        <div style="height:7px;background:#F3F2F1;border-radius:4px;overflow:hidden;">
          <div style="width:${overallPct}%;height:100%;background:${proj.color};border-radius:4px;"></div>
        </div>
      </div>
      <!-- Stats grid -->
      <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:0;padding:10px 16px;border-bottom:1px solid #F3F2F1;margin-top:10px;">
        ${[
          { label:'Done',    value: completedCount,  color:'#107C10', bg:'#F1FAF1' },
          { label:'Active',  value: inProgressCount, color:'#0078D4', bg:'#EFF6FC' },
          { label:'At Risk', value: atRiskCount,      color:'#CA5010', bg:'#FFF4EC' },
          { label:'Overdue', value: overdueCount,     color:'#D13438', bg:'#FDF3F4' },
        ].map(s => `<div style="text-align:center;padding:4px 0;">
          <div style="font-size:18px;font-weight:700;color:${s.color};">${s.value}</div>
          <div style="font-size:10px;color:#605E5C;margin-top:1px;">${s.label}</div>
        </div>`).join('')}
      </div>
      <!-- Mini timeline -->
      <div style="padding:8px 16px 12px;">
        ${miniTimeline(proj.start, proj.end)}
      </div>
      <!-- Footer link -->
      <div style="padding:8px 16px;border-top:1px solid #F3F2F1;text-align:right;margin-top:auto;">
        <span style="font-size:12px;color:${proj.color};font-weight:600;cursor:pointer;">View Gantt →</span>
      </div>
    </div>`;
  }).join('');

  // Aggregate health counts
  const allHealthBadges = PROJECTS_DATA.map(proj => {
    const tasks = proj.tasks;
    const healthCounts = tasks.map(t => computeHealth(t));
    const overdueCount = healthCounts.filter(h => h === 'overdue').length;
    const atRiskCount  = healthCounts.filter(h => h === 'at-risk').length;
    return { overdueCount, atRiskCount };
  });
  const totalOverdue = allHealthBadges.reduce((s, p) => s + p.overdueCount, 0);
  const totalAtRisk  = allHealthBadges.reduce((s, p) => s + p.atRiskCount, 0);
  const totalOnTrack = PROJECTS_DATA.length - (totalOverdue > 0 ? 1 : 0) - (totalAtRisk > 0 ? 1 : 0);

  // Portfolio toolbar (no row2, no project selector showing a project)
  const portfolioToolbar = `<div class="toolbar" style="position:relative;">
  <div class="row1">
    <div class="project-selector" style="background:#EFF6FC;border-color:#90C8F6;">
      <span style="font-size:14px;margin-right:2px;">⊞</span>
      <span class="project-name" style="color:#0078D4;">Portfolio</span>
      <span class="chevron">▾</span>
    </div>
    <div class="divider"></div>
    <button class="btn btn-primary">+ New Project</button>
    <div style="margin-left:auto;display:flex;align-items:center;gap:6px;position:relative;">
      <button class="icon-btn" style="background:#EFF6FC;border-color:#90C8F6;color:#0078D4;">⋯</button>
      ${layout === 'timeline' ? '' : `      <!-- Export callout (shown open) -->
      <div style="position:absolute;top:38px;right:0;background:#fff;border:1px solid #EDEBE9;border-radius:4px;box-shadow:0 4px 16px rgba(0,0,0,0.12);min-width:220px;z-index:100;overflow:hidden;">
        <div style="padding:4px 0;">
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;display:flex;align-items:center;gap:8px;">📊&ensp;Export to Excel</div>
          <div style="padding:9px 16px;font-size:13px;color:#323130;cursor:pointer;background:#EFF6FC;display:flex;align-items:center;gap:8px;">📑&ensp;Export to PowerPoint</div>
        </div>
      </div>
`}
    </div>
  </div>
</div>`;

  const portfolioCSS = `
  .portfolio-header { display:flex; align-items:center; justify-content:space-between; padding:16px 20px 12px; border-bottom:1px solid #EDEBE9; }
  .portfolio-grid { display:grid; grid-template-columns:repeat(2,1fr); gap:16px; padding:20px; background:#FAF9F8; }
  `;

  const sortBtns = '<label style="display:flex;align-items:center;gap:6px;font-size:12px;color:#605E5C;">Sort: <select style="padding:4px 6px;border-radius:4px;border:1px solid #C8C6C4;font-size:12px;background:#fff;"><option>Health</option></select></label>';

  // Timeline layout: one row per project on a shared axis, with milestone markers.
  const MILESTONES = {
    1: [{ d:'2026-06-12', done:false, t:'Design sign-off' }, { d:'2026-07-17', done:false, t:'Beta' }, { d:'2026-07-17', done:false, t:'Docs freeze' }, { d:'2026-08-07', done:false, t:'Launch' }],
    2: [{ d:'2026-04-20', done:true, t:'Alpha' }, { d:'2026-06-30', done:false, t:'Store submission' }, { d:'2026-07-31', done:false, t:'Release' }],
    3: [{ d:'2026-06-01', done:false, t:'Kickoff' }, { d:'2026-09-30', done:false, t:'Cutover' }],
    4: [{ d:'2026-03-20', done:true, t:'Brand audit' }, { d:'2026-05-20', done:false, t:'Guidelines review' }],
  };
  const PLANNED = { 2: { start:'2026-03-20', end:'2026-07-15' } };   // plan differs from where the tasks actually fall
  const TL_START = new Date('2026-03-01'), TL_END = new Date('2026-10-31');
  const TL_MS = TL_END - TL_START;
  const pctOf = (d, extraDay) => Math.max(0, Math.min(100, ((new Date(d) - TL_START) / 86400000 + (extraDay || 0)) / (TL_MS / 86400000) * 100));
  const TODAY_COLOR = '#8A3FBF';
  const LABEL_W = 220;
  const monthsList = [];
  for (let m = 2; m <= 9; m++) monthsList.push(new Date(2026, m, 1));
  const monthHeader = monthsList.map((m, i) => `<div style="position:absolute;left:${pctOf(m)}%;top:0;bottom:0;border-left:1px solid #EDEBE9;"><span style="position:absolute;left:4px;top:18px;font-size:11px;color:#605E5C;white-space:nowrap;">${m.toLocaleDateString('en-US', i === 0 ? { month:'short', year:'numeric' } : { month:'short' })}</span></div>`).join('');
  const grid = monthsList.map(m => `<div style="position:absolute;left:${pctOf(m)}%;top:0;bottom:0;border-left:1px solid #F3F2F1;"></div>`).join('');
  const tlRows = PROJECTS_DATA.map(proj => {
    const tStart = proj.tasks.reduce((a, t) => t.start < a ? t.start : a, '9999');
    const tEnd = proj.tasks.reduce((a, t) => t.end > a ? t.end : a, '0000');
    const pct = Math.round(proj.tasks.reduce((a, t) => a + t.pct, 0) / proj.tasks.length);
    const L = pctOf(tStart), W = pctOf(tEnd, 1) - L;
    const planned = PLANNED[proj.id];
    const groupMs = {};
    (MILESTONES[proj.id] || []).forEach(m => { (groupMs[m.d] = groupMs[m.d] || []).push(m); });
    const markers = Object.keys(groupMs).map(d => {
      const items = groupMs[d];
      const overdue = items.some(m => !m.done && new Date(m.d) < TODAY);
      const done = items.every(m => m.done);
      const bg = done ? proj.color : overdue ? '#D13438' : '#fff';
      const bd = overdue && !done ? '#D13438' : proj.color;
      return `<div style="position:absolute;left:calc(${pctOf(d, 0.5)}% - 12px);top:10px;width:24px;height:24px;">
        <div style="position:absolute;top:6px;left:6px;width:12px;height:12px;transform:rotate(45deg);box-sizing:border-box;background:${bg};border:2px solid ${bd};box-shadow:0 0 0 1px #fff;"></div>
        ${overdue && !done ? '<div style="position:absolute;inset:0;display:flex;align-items:center;justify-content:center;color:#fff;font-size:10px;font-weight:800;">!</div>' : ''}
        ${items.length > 1 ? `<div style="position:absolute;top:0;right:0;min-width:14px;height:14px;padding:0 3px;box-sizing:border-box;border-radius:7px;background:#fff;border:1px solid ${bd};font-size:10px;font-weight:700;line-height:12px;text-align:center;color:#1B1B1B;">${items.length}</div>` : ''}
      </div>`;
    }).join('');
    const hl = proj.id === 1 ? 'at-risk' : proj.id === 2 ? 'on-track' : proj.id === 3 ? 'on-track' : 'at-risk';
    return `<div style="display:flex;height:44px;border-bottom:1px solid #F3F2F1;position:relative;">
      <div style="width:${LABEL_W}px;flex-shrink:0;box-sizing:border-box;padding:0 12px;border-left:4px solid ${proj.color};display:flex;align-items:center;gap:8px;background:#fff;position:relative;z-index:3;">
        <span style="flex:1;font-size:13px;font-weight:600;color:#1B1B1B;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${proj.title}</span>${healthBadge(hl, 'sm')}
      </div>
      <div style="position:relative;flex:1;">
        ${planned ? `<div style="position:absolute;left:${pctOf(planned.start)}%;width:${pctOf(planned.end, 1) - pctOf(planned.start)}%;top:8px;height:28px;box-sizing:border-box;border:2px dashed ${proj.color};border-radius:6px;"></div>` : ''}
        <div style="position:absolute;left:${L}%;width:${W}%;top:14px;height:16px;box-sizing:border-box;border-radius:4px;background:rgba(0,0,0,0.0);border:1px solid ${proj.color};overflow:hidden;">
          <div style="position:absolute;inset:0;background:${proj.color};opacity:0.3;"></div>
          <div style="position:relative;width:${pct}%;height:100%;background:${proj.color};"></div>
        </div>
        ${markers}
      </div>
    </div>`;
  }).join('');
  const tlTodayPct = pctOf(TODAY);
  const legendDiamond = (fill, border, glyph) => `<span style="position:relative;display:inline-flex;width:14px;height:14px;align-items:center;justify-content:center;"><span style="width:10px;height:10px;transform:rotate(45deg);box-sizing:border-box;background:${fill};border:2px solid ${border};"></span>${glyph ? '<span style="position:absolute;color:#fff;font-size:8px;font-weight:800;">!</span>' : ''}</span>`;
  const btn = (label, active, extra) => `<button style="padding:4px 10px;font-size:12px;font-family:inherit;border:1px solid ${active ? '#0078D4' : '#C8C6C4'};background:${active ? '#EFF6FC' : '#fff'};color:${active ? '#0078D4' : '#323130'};font-weight:${active ? 600 : 400};cursor:pointer;${extra || ''}">${label}</button>`;
  const timelineBody = `<div style="padding:16px 20px 20px;background:#FAF9F8;">
    <div style="display:flex;align-items:center;gap:12px;padding-bottom:10px;">
      <span style="font-size:12px;color:#605E5C;">Zoom:</span>
      <div style="display:flex;">${btn('Fit', true, 'border-radius:4px 0 0 4px;')}${btn('Months', false, 'margin-left:-1px;')}${btn('Quarters', false, 'margin-left:-1px;border-radius:0 4px 4px 0;')}</div>
      ${btn('Today', false, 'border-radius:4px;')}
      <label style="display:flex;align-items:center;gap:6px;font-size:12px;color:#605E5C;margin-left:8px;">Group: <select style="padding:4px 6px;border-radius:4px;border:1px solid #C8C6C4;font-size:12px;"><option>None</option></select></label>
    </div>
    <div style="border:1px solid #EDEBE9;border-radius:4px;background:#fff;overflow:hidden;">
      <div style="display:flex;height:40px;background:#FAF9F8;border-bottom:1px solid #EDEBE9;">
        <div style="width:${LABEL_W}px;flex-shrink:0;box-sizing:border-box;padding:0 12px;display:flex;align-items:center;font-size:12px;font-weight:600;color:#605E5C;">Project</div>
        <div style="position:relative;flex:1;">${monthHeader}<span style="position:absolute;left:${tlTodayPct}%;top:3px;transform:translateX(-50%);background:${TODAY_COLOR};color:#fff;font-size:10px;font-weight:600;line-height:14px;padding:0 6px;border-radius:7px;z-index:2;">Today</span></div>
      </div>
      <div style="position:relative;">
        <div style="position:absolute;top:0;bottom:0;left:${LABEL_W}px;right:0;">${grid}</div>
        ${tlRows}
        <div style="position:absolute;top:0;bottom:0;width:0;left:calc(${LABEL_W}px + (100% - ${LABEL_W}px) * ${tlTodayPct / 100});border-left:2px solid ${TODAY_COLOR};pointer-events:none;z-index:1;"></div>
      </div>
    </div>
    <div style="display:flex;gap:16px;padding:10px 4px 0;font-size:11px;color:#605E5C;align-items:center;flex-wrap:wrap;">
      <span style="display:inline-flex;align-items:center;gap:6px;">${legendDiamond('#fff', '#605E5C')}Milestone</span>
      <span style="display:inline-flex;align-items:center;gap:6px;">${legendDiamond('#605E5C', '#605E5C')}Completed milestone</span>
      <span style="display:inline-flex;align-items:center;gap:6px;">${legendDiamond('#D13438', '#D13438', true)}Overdue milestone</span>
      <span style="display:inline-flex;align-items:center;gap:6px;"><span style="width:18px;height:10px;box-sizing:border-box;border:2px dashed #605E5C;border-radius:3px;"></span>Planned dates</span>
      <span style="display:inline-flex;align-items:center;gap:6px;"><span style="width:0;height:12px;border-left:2px solid ${TODAY_COLOR};"></span>Today</span>
      <span>Colors follow each project</span><span>Click to open in the Gantt chart</span>
    </div>
  </div>`;

  const layoutToggle = `<div style="display:flex;">${btn('Cards', layout === 'cards', 'border-radius:4px 0 0 4px;')}${btn('Timeline', layout === 'timeline', 'margin-left:-1px;border-radius:0 4px 4px 0;')}</div>`;
  const healthSelect = '<label style="display:flex;align-items:center;gap:6px;font-size:12px;color:#605E5C;">Health: <select style="padding:4px 6px;border-radius:4px;border:1px solid #C8C6C4;font-size:12px;background:#fff;"><option>All health</option></select></label>';

  return page(`
    ${portfolioToolbar}
    <div class="portfolio-header">
      <div style="display:flex;align-items:center;gap:16px;">
        <span style="font-size:15px;font-weight:700;color:#323130;">${PROJECTS_DATA.length} Projects</span>
        <div style="display:flex;gap:8px;">
          ${totalOnTrack > 0 ? `<span style="display:inline-flex;align-items:center;gap:4px;font-size:12px;font-weight:600;color:#0078D4;"><span style="width:6px;height:6px;border-radius:50%;background:#0078D4;display:inline-block;"></span>${totalOnTrack} On Track</span>` : ''}
          ${totalAtRisk > 0  ? `<span style="display:inline-flex;align-items:center;gap:4px;font-size:12px;font-weight:600;color:#CA5010;"><span style="width:6px;height:6px;border-radius:50%;background:#CA5010;display:inline-block;"></span>${totalAtRisk > 3 ? totalAtRisk : 3} At Risk</span>` : ''}
          ${totalOverdue > 0 ? `<span style="display:inline-flex;align-items:center;gap:4px;font-size:12px;font-weight:600;color:#D13438;"><span style="width:6px;height:6px;border-radius:50%;background:#D13438;display:inline-block;"></span>2 Overdue</span>` : ''}
        </div>
      </div>
      <div style="display:flex;align-items:center;gap:8px;">
        ${layoutToggle}
        <input class="filter-search" type="search" placeholder="Search projects…" style="width:170px;"/>
        ${healthSelect}
        <label style="display:flex;align-items:center;gap:5px;font-size:12px;color:#323130;"><input type="checkbox" style="accent-color:${PROJECT.color};"/>Hide completed / canceled</label>
        ${sortBtns}
        <button style="padding:4px 8px;font-size:14px;background:#fff;border:1px solid #EDEBE9;border-radius:4px;cursor:pointer;line-height:1;" title="Refresh">↻</button>
      </div>
    </div>
    ${layout === 'timeline' ? timelineBody : `<div class="portfolio-grid">${cards}</div>`}
  `, portfolioCSS);
}

// ── Screenshot runner ──────────────────────────────────────────────────────
async function main() {
  const browser = await puppeteer.launch({
    executablePath: CHROME,
    headless: 'new',
    args: ['--no-sandbox','--disable-setuid-sandbox','--font-render-hinting=none'],
  });

  const shots = [
    ['screenshot-portfolio.png',          portfolioPage,          { width:1440, height:860 }],
    ['screenshot-portfolio-timeline.png', () => portfolioPage('timeline'), { width:1440, height:470 }],
    ['screenshot-gantt.png',              ganttPage,              { width:1440, height:825 }],
    ['screenshot-list.png',               listPage,               { width:1440, height:725 }],
    ['screenshot-filter-bar.png',         filterActivePage,       { width:1440, height:725 }],
    ['screenshot-kanban.png',             kanbanPage,             { width:1440, height:865 }],
    ['screenshot-task-panel.png',         taskPanelPage,          { width:1440, height:865 }],
    ['screenshot-task-panel-details.png', taskPanelDetailsPage,   { width:1440, height:865 }],
    ['screenshot-task-panel-links.png',   taskPanelLinksPage,     { width:1440, height:865 }],
    ['screenshot-display-settings.png',   displaySettingsPage,    { width:1440, height:1000 }],
    ['screenshot-export-menu.png',        exportMenuPage,         { width:1440, height:605 }],
    ['screenshot-import-dialog.png',      importSourceDialogPage, { width:1440, height:865 }],
    ['screenshot-milestone.png',          milestoneZoomPage,      { width:820,  height:360 }],
    ['screenshot-pptx-export.png',        pptxPreviewPage,        { width:1360, height:2480 }],
  ];

  for (const [filename, htmlFn, vp] of shots) {
    const pg = await browser.newPage();
    await pg.setViewport(vp);
    await pg.setContent(htmlFn(), { waitUntil: 'load' });
    await pg.screenshot({ path: require('path').join(OUT, filename) });
    await pg.close();
    console.log('✓', filename);
  }

  await browser.close();
  console.log('\nAll screenshots saved to docs/screenshots/');
}

main().catch(e => { console.error(e); process.exit(1); });
