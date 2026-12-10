import { addMonths, differenceInCalendarDays, startOfMonth } from 'date-fns';
import { IProject, IProjectTaskStats, ProjectHealth, PROJECT_STATUS_OPTIONS } from '../models';
import { parseDateOnly } from './dateUtils';

// Pure layout/grouping logic for the portfolio timeline. Kept free of React and
// localized strings so the on-screen timeline and the PowerPoint export share
// one implementation (and so it can be exercised outside the browser).

// ─── Types ────────────────────────────────────────────────────────────────────

export type TimelineGroupBy = 'none' | 'status' | 'health' | 'manager';
export type TimelineZoom = 'fit' | 'months' | 'quarters';
export type HealthFilter = 'all' | 'attention' | ProjectHealth;

export const TIMELINE_GROUP_BY_OPTIONS: TimelineGroupBy[] = ['none', 'status', 'health', 'manager'];
export const TIMELINE_ZOOM_OPTIONS: TimelineZoom[] = ['fit', 'months', 'quarters'];
export const HEALTH_FILTER_OPTIONS: HealthFilter[] = ['all', 'attention', 'overdue', 'at-risk', 'on-track', 'complete'];

/** Pixels per month at each fixed zoom; `fit` stretches to the available width. */
export const ZOOM_PX_PER_MONTH: Record<TimelineZoom, number | null> = { fit: null, months: 96, quarters: 32 };

export const HEALTH_ORDER: Record<ProjectHealth, number> = { overdue: 0, 'at-risk': 1, 'on-track': 2, complete: 3 };

export interface IMilestoneMark {
  title: string;
  date: Date;
  done: boolean;
  /** Still open and dated before today. */
  overdue: boolean;
}

/** Milestones that fall on the same day collapse into one marker. */
export interface IMilestoneCluster {
  date: Date;
  items: IMilestoneMark[];
  /** Every milestone in the cluster is done. */
  done: boolean;
  /** At least one milestone in the cluster is open and past due. */
  overdue: boolean;
}

export interface ITimelineRow {
  project: IProject;
  stats: IProjectTaskStats | undefined;
  /** Stats could not be loaded: nothing task-derived is trustworthy. */
  failed: boolean;
  /** Actual task span (earliest start to latest due). */
  start: Date | null;
  end: Date | null;
  /** The project's own planned dates, only when they differ from the task span. */
  plannedStart: Date | null;
  plannedEnd: Date | null;
  milestones: IMilestoneCluster[];
  milestoneCount: number;
  overdueMilestoneCount: number;
  /** Soonest open milestone that is not yet overdue. */
  nextMilestone: IMilestoneMark | null;
}

export interface ITimelineMonth {
  date: Date;
  /** Left edge as a percentage of the axis width. */
  offset: number;
}

export interface ITimelineAxis {
  first: Date;
  last: Date;
  /** Calendar days from `first` to `last`. */
  total: number;
  months: ITimelineMonth[];
}

export interface ITimelineGroup {
  key: string;
  /** Sort position among groups (lower first). */
  order: number;
  rows: ITimelineRow[];
}

export type MonthLabelKind = 'none' | 'month' | 'monthYear';

// ─── Rows ─────────────────────────────────────────────────────────────────────

function sameDay(a: Date | null, b: Date | null): boolean {
  return !!a && !!b && differenceInCalendarDays(a, b) === 0;
}

export function buildTimelineRows(
  projects: IProject[],
  statsMap: Map<number, IProjectTaskStats> | null,
  today: Date,
): ITimelineRow[] {
  return projects.map(project => {
    const stats = statsMap ? statsMap.get(project.id) : undefined;
    const failed = !!(stats && stats.statsError);
    const usable = stats && !failed ? stats : undefined;

    let start = parseDateOnly((usable && usable.earliestStart) || project.startDate);
    let end = parseDateOnly((usable && usable.latestDue) || project.dueDate);
    // One-sided dates still produce a (single-day) bar rather than "no dates".
    if (start && !end) end = start;
    if (end && !start) start = end;
    if (start && end && end < start) { const t = start; start = end; end = t; }

    // Planned dates only matter when they disagree with where the work actually sits.
    let plannedStart = parseDateOnly(project.startDate);
    let plannedEnd = parseDateOnly(project.dueDate);
    if (plannedStart && plannedEnd && plannedEnd < plannedStart) { const t = plannedStart; plannedStart = plannedEnd; plannedEnd = t; }
    if (!plannedStart || !plannedEnd || (sameDay(plannedStart, start) && sameDay(plannedEnd, end))) {
      plannedStart = null;
      plannedEnd = null;
    }

    const marks: IMilestoneMark[] = [];
    ((usable && usable.milestones) || []).forEach(m => {
      const date = parseDateOnly(m.date);
      if (date) marks.push({ title: m.title, date, done: m.done, overdue: !m.done && date < today });
    });
    marks.sort((a, b) => a.date.getTime() - b.date.getTime());

    const milestones = clusterMilestones(marks);
    const upcoming = marks.filter(m => !m.done && !m.overdue);
    return {
      project,
      stats,
      failed,
      start,
      end,
      plannedStart,
      plannedEnd,
      milestones,
      milestoneCount: marks.length,
      overdueMilestoneCount: marks.filter(m => m.overdue).length,
      nextMilestone: upcoming.length ? upcoming[0] : null,
    };
  });
}

/** Group date-sorted milestones that share a calendar day. */
export function clusterMilestones(marks: IMilestoneMark[]): IMilestoneCluster[] {
  const clusters: IMilestoneCluster[] = [];
  marks.forEach(m => {
    const last = clusters.length ? clusters[clusters.length - 1] : null;
    if (last && sameDay(last.date, m.date)) {
      last.items.push(m);
      last.done = last.done && m.done;
      last.overdue = last.overdue || m.overdue;
    } else {
      clusters.push({ date: m.date, items: [m], done: m.done, overdue: m.overdue });
    }
  });
  return clusters;
}

// ─── Axis ─────────────────────────────────────────────────────────────────────

function pct(days: number, total: number): number {
  return Math.max(0, Math.min(100, (days / total) * 100));
}

/**
 * One shared month-aligned axis across every row (bars, planned spans and
 * milestones). Null when nothing has a date.
 */
export function computeAxis(rows: ITimelineRow[]): ITimelineAxis | null {
  let min: Date | null = null;
  let max: Date | null = null;
  const widen = (d: Date | null): void => {
    if (!d) return;
    if (!min || d < min) min = d;
    if (!max || d > max) max = d;
  };
  rows.forEach(r => {
    widen(r.start);
    widen(r.end);
    widen(r.plannedStart);
    widen(r.plannedEnd);
    r.milestones.forEach(c => widen(c.date));
  });
  if (!min || !max) return null;

  const first = startOfMonth(min);
  const last = startOfMonth(addMonths(max, 1));
  const total = Math.max(1, differenceInCalendarDays(last, first));
  const months: ITimelineMonth[] = [];
  for (let m = first; m < last; m = addMonths(m, 1)) {
    months.push({ date: m, offset: pct(differenceInCalendarDays(m, first), total) });
  }
  return { first, last, total, months };
}

/** Left edge of a calendar day as a percentage of the axis (clamped to 0-100). */
export function axisPercent(axis: ITimelineAxis, d: Date, dayOffset = 0): number {
  return pct(differenceInCalendarDays(d, axis.first) + dayOffset, axis.total);
}

/** How many months apart axis labels should be so they don't collide. */
export function monthLabelStep(monthCount: number, zoom: TimelineZoom): number {
  const px = ZOOM_PX_PER_MONTH[zoom];
  if (px) return Math.max(1, Math.ceil(56 / px));
  return monthCount > 24 ? 6 : monthCount > 12 ? 3 : 1;
}

/**
 * Which months get a label, and whether it carries the year. The year appears
 * on the first label and again whenever it changes since the previous label,
 * even when thinning skips January.
 */
export function planMonthLabels(months: ITimelineMonth[], step: number): MonthLabelKind[] {
  let prevYear: number | null = null;
  return months.map((m, i) => {
    if (i % Math.max(1, step) !== 0) return 'none';
    const year = m.date.getFullYear();
    const kind: MonthLabelKind = prevYear === null || year !== prevYear ? 'monthYear' : 'month';
    prevYear = year;
    return kind;
  });
}

// ─── Grouping and filtering ───────────────────────────────────────────────────

const UNKNOWN_HEALTH_ORDER = 4;

export function rowHealth(row: ITimelineRow): ProjectHealth | null {
  return row.stats && !row.failed ? row.stats.health : null;
}

/** Group rows (in their incoming order) for the chosen dimension. */
export function groupTimelineRows(rows: ITimelineRow[], groupBy: TimelineGroupBy): ITimelineGroup[] {
  if (groupBy === 'none') return [{ key: '', order: 0, rows }];

  const groups = new Map<string, ITimelineGroup>();
  rows.forEach(row => {
    let key: string;
    let order: number;
    if (groupBy === 'status') {
      key = row.project.status;
      const idx = PROJECT_STATUS_OPTIONS.indexOf(row.project.status);
      order = idx === -1 ? PROJECT_STATUS_OPTIONS.length : idx;
    } else if (groupBy === 'health') {
      const h = rowHealth(row);
      key = h || 'unknown';
      order = h ? HEALTH_ORDER[h] : UNKNOWN_HEALTH_ORDER;
    } else {
      key = (row.project.projectManager || '').trim();
      order = 0;
    }
    const existing = groups.get(key);
    if (existing) existing.rows.push(row);
    else groups.set(key, { key, order, rows: [row] });
  });

  const list: ITimelineGroup[] = [];
  groups.forEach(g => list.push(g));
  return list.sort((a, b) => {
    if (groupBy === 'manager') {
      // Unassigned (empty key) last, everyone else alphabetical.
      if (!a.key !== !b.key) return a.key ? -1 : 1;
      return a.key.localeCompare(b.key);
    }
    return a.order - b.order;
  });
}

export function matchesHealthFilter(filter: HealthFilter, stats: IProjectTaskStats | undefined): boolean {
  if (filter === 'all') return true;
  if (!stats || stats.statsError) return false;
  if (filter === 'attention') return stats.health === 'at-risk' || stats.health === 'overdue';
  return stats.health === filter;
}

// ─── Slide layout (PowerPoint export) ─────────────────────────────────────────

/** Where the date track sits on a slide, in inches. */
export interface ISlideGeometry {
  trackX: number;
  trackW: number;
  firstRowY: number;
  rowH: number;
}

export interface ISlideRowLayout {
  row: ITimelineRow;
  y: number;
  /** Task-span bar (null when the row has no dates or stats failed). */
  bar: { x: number; w: number; progressW: number } | null;
  planned: { x: number; w: number } | null;
  markers: { x: number; cluster: IMilestoneCluster }[];
}

/** X position (inches) of a day on the slide track. */
export function slideX(axis: ITimelineAxis, geo: ISlideGeometry, d: Date, dayOffset = 0): number {
  return geo.trackX + (geo.trackW * axisPercent(axis, d, dayOffset)) / 100;
}

/** Positions for one slide's worth of rows, in inches. */
export function layoutSlideRows(rows: ITimelineRow[], axis: ITimelineAxis, geo: ISlideGeometry, minBarW = 0.05): ISlideRowLayout[] {
  return rows.map((row, i) => {
    let bar: ISlideRowLayout['bar'] = null;
    if (row.start && row.end && !row.failed) {
      const x = slideX(axis, geo, row.start);
      const w = Math.max(minBarW, slideX(axis, geo, row.end, 1) - x);
      const pctDone = row.stats ? Math.max(0, Math.min(100, row.stats.overallPct)) : 0;
      bar = { x, w, progressW: (w * pctDone) / 100 };
    }
    let planned: ISlideRowLayout['planned'] = null;
    if (bar && row.plannedStart && row.plannedEnd) {
      const x = slideX(axis, geo, row.plannedStart);
      planned = { x, w: Math.max(minBarW, slideX(axis, geo, row.plannedEnd, 1) - x) };
    }
    return {
      row,
      y: geo.firstRowY + i * geo.rowH,
      bar,
      planned,
      markers: row.failed ? [] : row.milestones.map(cluster => ({ x: slideX(axis, geo, cluster.date, 0.5), cluster })),
    };
  });
}

// ─── Colors, week ticks, group spans ──────────────────────────────────────────

const DEFAULT_TIMELINE_COLOR = '#0078D4';

/** Returns `#rrggbb` for a valid #rgb / #rrggbb value, otherwise the fallback. */
export function normalizeColor(color: string | undefined | null, fallback: string = DEFAULT_TIMELINE_COLOR): string {
  const c = (color || '').trim();
  if (/^#[0-9a-fA-F]{6}$/.test(c)) return c.toUpperCase();
  if (/^#[0-9a-fA-F]{3}$/.test(c)) return ('#' + c[1] + c[1] + c[2] + c[2] + c[3] + c[3]).toUpperCase();
  return fallback;
}

/** `rgba()` of a (normalized) color; safe for any input. */
export function colorWithAlpha(color: string | undefined | null, alpha: number): string {
  const c = normalizeColor(color);
  const r = parseInt(c.slice(1, 3), 16);
  const g = parseInt(c.slice(3, 5), 16);
  const b = parseInt(c.slice(5, 7), 16);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

export interface IWeekTick {
  /** Percentage along the axis. */
  offset: number;
  /** Day of the month (8, 15, 22). */
  day: number;
}

/** Minor ticks inside each month (days 8, 15 and 22), for the Months zoom. */
export function weekTicks(axis: ITimelineAxis): IWeekTick[] {
  const ticks: IWeekTick[] = [];
  axis.months.forEach(m => {
    [8, 15, 22].forEach(day => {
      ticks.push({ offset: axisPercent(axis, new Date(m.date.getFullYear(), m.date.getMonth(), day)), day });
    });
  });
  return ticks;
}

/** Earliest start and latest end across rows that have dates; null when none do. */
export function groupSpan(rows: ITimelineRow[]): { start: Date; end: Date } | null {
  let start: Date | null = null;
  let end: Date | null = null;
  rows.forEach(r => {
    if (!r.start || !r.end) return;
    if (!start || r.start < start) start = r.start;
    if (!end || r.end > end) end = r.end;
  });
  return start && end ? { start, end } : null;
}
