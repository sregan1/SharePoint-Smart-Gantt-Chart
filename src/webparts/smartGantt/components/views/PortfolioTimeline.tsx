import * as React from 'react';
import * as ReactDOM from 'react-dom';
import * as strings from 'SmartGanttWebPartStrings';
import { formatString } from '../localeUtils';
import { IProject, IProjectTaskStats, ProjectStatus } from '../../models';
import { HealthBadge } from '../common/HealthBadge';
import { todayLocalMidnight, dateToDateOnlyString } from '../../utils/dateUtils';
import { formatFullDate } from '../../utils/dateFormat';
import { getProjectStatusLabel } from '../../utils/taskDisplayUtils';
import { healthLabel } from '../../utils/healthUtils';
import {
  ITimelineAxis, ITimelineRow, IMilestoneCluster, TimelineGroupBy, TimelineZoom,
  TIMELINE_GROUP_BY_OPTIONS, TIMELINE_ZOOM_OPTIONS, ZOOM_PX_PER_MONTH,
  buildTimelineRows, computeAxis, axisPercent, groupTimelineRows, monthLabelStep, planMonthLabels,
  normalizeColor, colorWithAlpha, weekTicks, groupSpan,
} from '../../utils/portfolioTimeline';

// ─── Types ────────────────────────────────────────────────────────────────────

export interface IPortfolioTimelineProps {
  /** Already filtered and sorted by the portfolio view. */
  projects: IProject[];
  statsMap: Map<number, IProjectTaskStats> | null;
  /** `focusDate` (yyyy-MM-dd) is set when a milestone marker was clicked. */
  onSelectProject: (project: IProject, focusDate?: string) => void;
  zoom: TimelineZoom;
  onZoomChange: (zoom: TimelineZoom) => void;
  groupBy: TimelineGroupBy;
  onGroupByChange: (groupBy: TimelineGroupBy) => void;
}

const LABEL_WIDTH = 220;
const LABEL_WIDTH_NARROW = 150;
/** Below this container width the label column shrinks. */
const NARROW_BREAKPOINT = 520;
const TIMELINE_MIN_WIDTH = 640;
const ROW_HEIGHT = 44;
const GROUP_ROW_HEIGHT = 30;
const HEADER_HEIGHT = 40;
const MIN_BAR_PX = 6;
/** Below this width the progress fill is dropped: it would just be a sliver. */
const MIN_PROGRESS_BAR_PX = 14;
const DIAMOND = 12;
/** Click/touch target for a milestone marker (WCAG 2.5.8 minimum). */
const MARKER_HIT = 24;
// Today and overdue must not share a color: overdue is also marked with a "!" glyph.
const TODAY_COLOR = '#8A3FBF';
const OVERDUE_COLOR = '#D13438';

const TIMELINE_CSS = `
  .sgPtRow { background: transparent; }
  .sgPtRow:hover { background: var(--neutralLighterAlt, #FAF9F8); }
  .sgPtLabel { background: var(--white, #fff); }
  .sgPtRow:hover .sgPtLabel { background: var(--neutralLighterAlt, #FAF9F8); }
  .sgPtGroupRow, .sgPtGroupRow .sgPtLabel { background: var(--neutralLighter, #F3F2F1); }
  .sgPtGroupBtn { background: none; border: none; padding: 0; margin: 0; font: inherit; color: inherit; cursor: pointer; text-align: start; display: flex; align-items: center; gap: 6px; width: 100%; }
  .sgPtFocus:focus-visible, .sgPtGroupBtn:focus-visible { outline: 2px solid var(--themePrimary, #0078D4); outline-offset: 2px; }
  .sgPtName:focus-visible { outline: 2px solid var(--themePrimary, #0078D4); outline-offset: -2px; }
  .sgPtMarker:focus-visible { outline: 2px solid var(--themePrimary, #0078D4); outline-offset: -2px; border-radius: 4px; }
  @media (forced-colors: active) {
    .sgPtFocus:focus-visible, .sgPtGroupBtn:focus-visible, .sgPtName:focus-visible, .sgPtMarker:focus-visible { outline-color: Highlight; }
  }
`;

// ─── Locale-aware date formatting / direction ─────────────────────────────────

type DateFmt = (d: Date) => string;

function makeFormatter(options: Intl.DateTimeFormatOptions): DateFmt {
  const lang = typeof document !== 'undefined' && document.documentElement ? document.documentElement.lang : '';
  let f: Intl.DateTimeFormat;
  try {
    f = new Intl.DateTimeFormat(lang || undefined, options);
  } catch {
    f = new Intl.DateTimeFormat(undefined, options);
  }
  return d => f.format(d);
}

/** True when the page is laid out right-to-left. Layout itself uses logical CSS; this is for scroll math and glyphs. */
function detectRtl(): boolean {
  if (typeof document === 'undefined') return false;
  const dir = (document.body && document.body.dir) || (document.documentElement && document.documentElement.dir);
  if (dir) return dir.toLowerCase() === 'rtl';
  try {
    return window.getComputedStyle(document.body).direction === 'rtl';
  } catch {
    return false;
  }
}

// ─── Markers ──────────────────────────────────────────────────────────────────

function clusterLines(cluster: IMilestoneCluster, fmtDate: DateFmt): string[] {
  return cluster.items.map(m => formatString(
    m.overdue ? strings.Portfolio_Timeline_MilestoneOverdueTooltip : strings.Portfolio_Timeline_MilestoneTooltip,
    { title: m.title, date: fmtDate(m.date) },
  ));
}

interface IMarkerProps {
  cluster: IMilestoneCluster;
  axis: ITimelineAxis;
  color: string;
  fmtDate: DateFmt;
  onClick: (cluster: IMilestoneCluster) => void;
}

interface ITipPos { x: number; top: number; bottom: number; }

const MilestoneMarker: React.FC<IMarkerProps> = ({ cluster, axis, color, fmtDate, onClick }) => {
  const ref = React.useRef<HTMLButtonElement>(null);
  const [tip, setTip] = React.useState<ITipPos | null>(null);

  const lines = clusterLines(cluster, fmtDate);
  const showTip = (): void => {
    const el = ref.current;
    if (!el) return;
    const r = el.getBoundingClientRect();
    setTip({ x: r.left + r.width / 2, top: r.top, bottom: r.bottom });
  };
  const hideTip = (): void => setTip(null);

  // Filled when done, solid red with "!" when overdue (not color alone), hollow while open.
  const background = cluster.done ? color : cluster.overdue ? OVERDUE_COLOR : 'var(--white, #fff)';
  const border = cluster.overdue && !cluster.done ? OVERDUE_COLOR : color;
  const pad = (MARKER_HIT - DIAMOND) / 2;

  const vw = typeof window !== 'undefined' ? window.innerWidth : 1024;
  const above = tip ? tip.top > 90 : true;

  return (
    <button
      ref={ref}
      type="button"
      className="sgPtMarker"
      aria-label={`${lines.join('; ')}. ${strings.Portfolio_Timeline_MilestoneOpenHint}`}
      onClick={e => { e.stopPropagation(); hideTip(); onClick(cluster); }}
      onMouseEnter={showTip}
      onMouseLeave={hideTip}
      onFocus={showTip}
      onBlur={hideTip}
      onKeyDown={e => { if (e.key === 'Escape') hideTip(); }}
      style={{
        position: 'absolute',
        // Center on the day, not its start edge.
        insetInlineStart: `calc(${axisPercent(axis, cluster.date, 0.5)}% - ${MARKER_HIT / 2}px)`,
        top: (ROW_HEIGHT - MARKER_HIT) / 2,
        width: MARKER_HIT,
        height: MARKER_HIT,
        padding: 0,
        margin: 0,
        border: 'none',
        background: 'none',
        cursor: 'pointer',
        zIndex: 1,
      }}
    >
      <span className="sgFill" aria-hidden="true" style={{
        position: 'absolute', top: pad, insetInlineStart: pad, width: DIAMOND, height: DIAMOND,
        transform: 'rotate(45deg)', boxSizing: 'border-box',
        background, border: `2px solid ${border}`, boxShadow: '0 0 0 1px var(--white, #fff)',
      }} />
      {cluster.overdue && !cluster.done && (
        <span aria-hidden="true" style={{
          position: 'absolute', top: 0, insetInlineStart: 0, width: MARKER_HIT, height: MARKER_HIT,
          display: 'flex', alignItems: 'center', justifyContent: 'center',
          color: '#fff', fontSize: 10, fontWeight: 800, lineHeight: 1, pointerEvents: 'none',
        }}>!</span>
      )}
      {cluster.items.length > 1 && (
        <span aria-hidden="true" style={{
          position: 'absolute', top: 0, insetInlineEnd: 0, minWidth: 14, height: 14, padding: '0 3px',
          boxSizing: 'border-box', borderRadius: 7, background: 'var(--white, #fff)',
          border: `1px solid ${border}`, color: 'var(--neutralPrimary, #1B1B1B)',
          fontSize: 10, fontWeight: 700, lineHeight: '12px', textAlign: 'center',
        }}>
          {cluster.items.length}
        </span>
      )}
      {tip && typeof document !== 'undefined' && ReactDOM.createPortal(
        // Portaled and fixed so no scroll container, sticky header or label column can clip or cover it.
        <div role="tooltip" style={{
          position: 'fixed', zIndex: 100000, pointerEvents: 'none', maxWidth: 280,
          left: Math.min(Math.max(tip.x, 150), Math.max(150, vw - 150)),
          top: above ? tip.top - 8 : tip.bottom + 8,
          transform: above ? 'translate(-50%, -100%)' : 'translate(-50%, 0)',
          background: '#323130', color: '#fff', borderRadius: 4, padding: '6px 10px', fontSize: 12, lineHeight: 1.4,
          boxShadow: '0 2px 8px rgba(0,0,0,0.3)', textAlign: 'start',
        }}>
          {lines.map((l, i) => <div key={i} style={{ fontWeight: 600 }}>{l}</div>)}
          <div style={{ opacity: 0.8, fontSize: 11, marginTop: 2 }}>{strings.Portfolio_Timeline_MilestoneOpenHint}</div>
        </div>,
        document.body,
      )}
    </button>
  );
};

// ─── Row ──────────────────────────────────────────────────────────────────────

interface IRowProps {
  row: ITimelineRow;
  axis: ITimelineAxis;
  fmtDate: DateFmt;
  labelWidth: number;
  /** Width of the chart area (excluding labels), for deciding whether a bar can show progress. */
  trackPx: number;
  onSelectProject: (project: IProject, focusDate?: string) => void;
}

const TimelineRow: React.FC<IRowProps> = ({ row, axis, fmtDate, labelWidth, trackPx, onSelectProject }) => {
  const { project, stats, failed, start, end, plannedStart, plannedEnd } = row;
  const color = normalizeColor(project.color);
  const progress = stats && !failed ? stats.overallPct : 0;
  const open = (): void => onSelectProject(project);

  const startText = start ? fmtDate(start) : '';
  const endText = end ? fmtDate(end) : '';
  const plannedText = plannedStart && plannedEnd
    ? formatString(strings.Portfolio_Timeline_PlannedTooltip, { start: fmtDate(plannedStart), end: fmtDate(plannedEnd) })
    : '';

  // Failed stats must not look like a healthy 0% project: no bar, just the notice.
  const showBar = !!start && !!end && !failed;

  let tooltip = '';
  let aria = formatString(strings.View_Portfolio_CardAriaLabel, { projectName: project.title, status: getProjectStatusLabel(project.status) });
  if (showBar) {
    tooltip = formatString(strings.Portfolio_Timeline_RowTooltip, { projectName: project.title, start: startText, end: endText, progress });
    if (plannedText) tooltip += '\n' + plannedText;
    aria = formatString(strings.Portfolio_Timeline_RowAriaLabel, { projectName: project.title, start: startText, end: endText, progress });
    if (plannedText) aria += ' ' + plannedText;
    if (row.milestoneCount > 0) {
      aria += ' ' + formatString(strings.Portfolio_Timeline_MilestoneSummary, { count: row.milestoneCount });
      if (row.overdueMilestoneCount > 0) aria += ' ' + formatString(strings.Portfolio_Timeline_MilestoneSummaryOverdue, { count: row.overdueMilestoneCount });
      if (row.nextMilestone) aria += ' ' + formatString(strings.Portfolio_Timeline_MilestoneSummaryNext, { title: row.nextMilestone.title, date: fmtDate(row.nextMilestone.date) });
    }
  }

  const spanStart = (d: Date): string => `min(${axisPercent(axis, d)}%, calc(100% - ${MIN_BAR_PX}px))`;
  const barWidthPct = start && end ? Math.max(0, axisPercent(axis, end, 1) - axisPercent(axis, start)) : 0;
  const showProgressFill = (trackPx * barWidthPct) / 100 >= MIN_PROGRESS_BAR_PX;

  return (
    // The row itself is a mouse convenience only; keyboard and screen-reader users use the project button,
    // so the milestone buttons inside the row are not nested in another button.
    <div
      className="sgPtRow"
      onClick={open}
      style={{ display: 'flex', height: ROW_HEIGHT, cursor: 'pointer', position: 'relative', borderBottom: '1px solid var(--neutralLighter, #F3F2F1)' }}
    >
      <div className="sgPtLabel" style={{
        width: labelWidth, flexShrink: 0, padding: '0 12px', display: 'flex', alignItems: 'center',
        borderInlineStart: `4px solid ${color}`, minWidth: 0, boxSizing: 'border-box', position: 'sticky', insetInlineStart: 0, zIndex: 3,
      }}>
        <button
          type="button"
          className="sgPtName"
          aria-label={aria}
          onClick={e => { e.stopPropagation(); open(); }}
          style={{
            flex: 1, minWidth: 0, height: '100%', display: 'flex', alignItems: 'center', gap: 8,
            background: 'none', border: 'none', padding: 0, margin: 0, font: 'inherit', textAlign: 'start', cursor: 'pointer',
            color: 'var(--neutralPrimary, #1B1B1B)',
          }}
        >
          <span title={project.title} style={{
            flex: 1, minWidth: 0, fontSize: 13, fontWeight: 600,
            overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap',
          }}>
            {project.title}
          </span>
          {stats && !failed && <HealthBadge health={stats.health} size="sm" />}
        </button>
      </div>

      <div style={{ position: 'relative', flex: 1 }}>
        {showBar && plannedStart && plannedEnd && (
          <div
            aria-hidden="true"
            className="sgFill"
            title={plannedText}
            style={{
              position: 'absolute', insetInlineStart: spanStart(plannedStart),
              width: `${Math.max(0, axisPercent(axis, plannedEnd, 1) - axisPercent(axis, plannedStart))}%`,
              minWidth: MIN_BAR_PX, top: (ROW_HEIGHT - 28) / 2, height: 28, boxSizing: 'border-box',
              border: `2px dashed ${color}`, borderRadius: 6,
            }}
          />
        )}
        {showBar && start && end && (
          <div
            className="sgFill"
            title={tooltip}
            style={{
              position: 'absolute', insetInlineStart: spanStart(start),
              // The bar covers the end day too, so a one-day project is visible.
              width: `${barWidthPct}%`,
              minWidth: MIN_BAR_PX, top: (ROW_HEIGHT - 16) / 2, height: 16, borderRadius: 4, boxSizing: 'border-box',
              background: showProgressFill ? colorWithAlpha(color, 0.3) : color,
              border: `1px solid ${color}`, overflow: 'hidden',
            }}
          >
            {showProgressFill && <div style={{ width: `${progress}%`, height: '100%', background: color }} />}
          </div>
        )}
        {!showBar && (
          <span style={{ position: 'absolute', insetInlineStart: 8, top: 0, bottom: 0, display: 'flex', alignItems: 'center', fontSize: 11, color: 'var(--neutralSecondary, #605E5C)' }}>
            {failed ? strings.Portfolio_Timeline_NoStats : strings.Portfolio_Timeline_NoDates}
          </span>
        )}
        {!failed && row.milestones.map(cluster => (
          <MilestoneMarker
            key={cluster.date.getTime()}
            cluster={cluster}
            axis={axis}
            color={color}
            fmtDate={fmtDate}
            onClick={c => onSelectProject(project, dateToDateOnlyString(c.date))}
          />
        ))}
      </div>
    </div>
  );
};

// ─── Controls / legend ────────────────────────────────────────────────────────

const smallBtn = (active: boolean, position: 'left' | 'mid' | 'right' | 'solo'): React.CSSProperties => ({
  padding: '4px 10px',
  borderStartStartRadius: position === 'solo' || position === 'left' ? 4 : 0,
  borderEndStartRadius: position === 'solo' || position === 'left' ? 4 : 0,
  borderStartEndRadius: position === 'solo' || position === 'right' ? 4 : 0,
  borderEndEndRadius: position === 'solo' || position === 'right' ? 4 : 0,
  marginInlineStart: position === 'left' || position === 'solo' ? 0 : -1,
  border: '1px solid',
  borderColor: active ? 'var(--themePrimary, #0078D4)' : 'var(--neutralQuaternary, #C8C6C4)',
  background: active ? 'var(--themeLighterAlt, #EFF6FC)' : 'var(--white, #fff)',
  color: active ? 'var(--themePrimary, #0078D4)' : 'var(--neutralPrimary, #323130)',
  fontSize: 12,
  fontWeight: active ? 600 : 400,
  cursor: 'pointer',
  position: 'relative',
  zIndex: active ? 1 : 0,
});

const LegendItem: React.FC<{ children: React.ReactNode }> = ({ children }) => (
  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>{children}</span>
);

const LegendDiamond: React.FC<{ fill: string; border: string; glyph?: boolean }> = ({ fill, border, glyph }) => (
  <span style={{ position: 'relative', display: 'inline-flex', width: 14, height: 14, alignItems: 'center', justifyContent: 'center' }}>
    <span aria-hidden="true" className="sgFill" style={{
      width: 10, height: 10, transform: 'rotate(45deg)', boxSizing: 'border-box', background: fill, border: `2px solid ${border}`,
    }} />
    {glyph && (
      <span aria-hidden="true" style={{ position: 'absolute', color: '#fff', fontSize: 8, fontWeight: 800, lineHeight: 1 }}>!</span>
    )}
  </span>
);

// ─── Component ────────────────────────────────────────────────────────────────

export const PortfolioTimeline: React.FC<IPortfolioTimelineProps> = ({
  projects, statsMap, onSelectProject, zoom, onZoomChange, groupBy, onGroupByChange,
}) => {
  const today = todayLocalMidnight();
  const scrollRef = React.useRef<HTMLDivElement>(null);
  // Keyed by "<groupBy>:<group key>" so collapsing "Active" by status doesn't affect a manager called "Active".
  const [collapsed, setCollapsed] = React.useState<Record<string, boolean>>({});
  const [containerWidth, setContainerWidth] = React.useState(0);
  const [moreEnd, setMoreEnd] = React.useState(false);

  const rtl = React.useMemo(detectRtl, []);
  const fmtDate = formatFullDate;   // follows the configured date format
  const fmtMonth = React.useMemo(() => makeFormatter({ month: 'short' }), []);
  const fmtMonthYear = React.useMemo(() => makeFormatter({ month: 'short', year: 'numeric' }), []);

  const rows = React.useMemo(() => buildTimelineRows(projects, statsMap, today),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [projects, statsMap, today.getTime()]);
  const axis = React.useMemo(() => computeAxis(rows), [rows]);
  const groups = React.useMemo(() => groupTimelineRows(rows, groupBy), [rows, groupBy]);

  const labelWidth = containerWidth > 0 && containerWidth < NARROW_BREAKPOINT ? LABEL_WIDTH_NARROW : LABEL_WIDTH;
  const todayPct = axis && today >= axis.first && today <= axis.last ? axisPercent(axis, today) : null;

  const scrollToToday = (): void => {
    const el = scrollRef.current;
    const content = el ? el.firstElementChild as HTMLElement | null : null;
    if (!el || !content || todayPct === null) return;
    const x = labelWidth + (content.offsetWidth - labelWidth) * (todayPct / 100);
    // Center within the part of the viewport not covered by the sticky label column.
    const offset = Math.max(0, x - (labelWidth + (el.clientWidth - labelWidth) / 2));
    // Right-to-left scroll containers use negative scrollLeft.
    el.scrollLeft = rtl ? -offset : offset;
  };

  const syncScrollState = (): void => {
    const el = scrollRef.current;
    if (!el) return;
    setContainerWidth(el.clientWidth);
    setMoreEnd(el.scrollWidth - el.clientWidth > 1 && Math.abs(el.scrollLeft) < el.scrollWidth - el.clientWidth - 1);
  };

  // Track the pane width (responsive label column, track width) and whether more chart lies off-screen.
  React.useEffect(() => {
    syncScrollState();
    const el = scrollRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return undefined;
    const ro = new ResizeObserver(syncScrollState);
    ro.observe(el);
    return () => ro.disconnect();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [!!axis]);

  React.useEffect(syncScrollState, [zoom, rows, groupBy, collapsed, labelWidth]);

  // Re-anchor on today when the zoom changes; a fixed zoom is wider than the pane.
  React.useEffect(() => {
    const el = scrollRef.current;
    if (!el) return;
    if (todayPct !== null) scrollToToday(); else el.scrollLeft = 0;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [zoom]);

  if (!axis) {
    return (
      <div style={{ textAlign: 'center', padding: 40, color: 'var(--neutralSecondary, #605E5C)', fontSize: 13 }}>
        {strings.Portfolio_Timeline_NoDates}
      </div>
    );
  }

  const px = ZOOM_PX_PER_MONTH[zoom];
  const step = monthLabelStep(axis.months.length, zoom);
  const labelPlan = planMonthLabels(axis.months, step);
  const outside = todayPct === null;
  const outsideText = formatString(strings.Portfolio_Timeline_TodayOutside, { date: fmtDate(today) });
  const trackPx = px
    ? axis.months.length * px
    : Math.max(containerWidth - labelWidth, TIMELINE_MIN_WIDTH);
  const ticks = zoom === 'months' ? weekTicks(axis) : [];

  const zoomLabels: Record<TimelineZoom, string> = {
    fit: strings.Portfolio_Timeline_ZoomFit,
    months: strings.Portfolio_Timeline_ZoomMonths,
    quarters: strings.Portfolio_Timeline_ZoomQuarters,
  };
  const groupLabels: Record<TimelineGroupBy, string> = {
    none: strings.Portfolio_Timeline_GroupNone,
    status: strings.Portfolio_Timeline_GroupStatus,
    health: strings.Portfolio_Timeline_GroupHealth,
    manager: strings.Portfolio_Timeline_GroupManager,
  };

  const groupName = (key: string): string => {
    if (groupBy === 'status') return getProjectStatusLabel(key as ProjectStatus);
    if (groupBy === 'health') return key === 'unknown' ? strings.Portfolio_StatsUnavailable : healthLabel(key as 'on-track');
    return key || strings.Portfolio_Timeline_GroupUnassigned;
  };

  const collapseKey = (key: string): string => `${groupBy}:${key}`;
  const setAllCollapsed = (value: boolean): void => {
    const next: Record<string, boolean> = {};
    groups.forEach(g => { next[collapseKey(g.key)] = value; });
    setCollapsed(prev => ({ ...prev, ...next }));
  };

  const contentMinWidth = `max(100%, ${labelWidth + TIMELINE_MIN_WIDTH}px)`;
  const todayTransform = rtl ? 'translateX(50%)' : 'translateX(-50%)';

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: 1, minHeight: 0 }}>
      {/* Controls */}
      <div style={{ display: 'flex', alignItems: 'center', gap: 12, flexWrap: 'wrap', paddingBottom: 10, flexShrink: 0 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
          <span style={{ fontSize: 12, color: 'var(--neutralSecondary, #605E5C)' }}>{strings.Portfolio_Timeline_ZoomLabel}</span>
          <div role="group" aria-label={strings.Portfolio_Timeline_ZoomAriaLabel} style={{ display: 'flex' }}>
            {TIMELINE_ZOOM_OPTIONS.map((z, i) => (
              <button
                key={z}
                type="button"
                className="sgPtFocus"
                onClick={() => onZoomChange(z)}
                aria-pressed={zoom === z}
                title={z === 'fit' ? strings.Portfolio_Timeline_ZoomFitTitle : undefined}
                style={smallBtn(zoom === z, i === 0 ? 'left' : i === TIMELINE_ZOOM_OPTIONS.length - 1 ? 'right' : 'mid')}
              >
                {zoomLabels[z]}
              </button>
            ))}
          </div>
          {/* aria-disabled (not disabled) so the explanation stays reachable by hover and keyboard. */}
          <button
            type="button"
            className="sgPtFocus"
            onClick={() => { if (!outside) scrollToToday(); }}
            aria-disabled={outside}
            title={outside ? outsideText : strings.Portfolio_Timeline_ScrollToTodayTitle}
            style={{ ...smallBtn(false, 'solo'), cursor: outside ? 'default' : 'pointer', opacity: outside ? 0.55 : 1 }}
          >
            {strings.Portfolio_TodayTooltip}
          </button>
          {outside && <span style={{ fontSize: 11, color: 'var(--neutralSecondary, #605E5C)' }}>{outsideText}</span>}
        </div>
        <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 12, color: 'var(--neutralSecondary, #605E5C)' }}>
          {strings.Portfolio_Timeline_GroupLabel}
          <select
            className="sgPtFocus"
            value={groupBy}
            onChange={e => onGroupByChange(e.target.value as TimelineGroupBy)}
            aria-label={strings.Portfolio_Timeline_GroupAriaLabel}
            style={{
              padding: '4px 6px', borderRadius: 4, border: '1px solid var(--neutralQuaternary, #C8C6C4)', fontSize: 12,
              background: 'var(--white, #fff)', color: 'var(--neutralPrimary, #323130)',
            }}
          >
            {TIMELINE_GROUP_BY_OPTIONS.map(g => <option key={g} value={g}>{groupLabels[g]}</option>)}
          </select>
        </label>
        {groupBy !== 'none' && groups.length > 0 && (
          <div style={{ display: 'flex', gap: 6 }}>
            <button type="button" className="sgPtFocus" onClick={() => setAllCollapsed(true)} style={smallBtn(false, 'solo')}>
              {strings.Portfolio_Timeline_CollapseAll}
            </button>
            <button type="button" className="sgPtFocus" onClick={() => setAllCollapsed(false)} style={smallBtn(false, 'solo')}>
              {strings.Portfolio_Timeline_ExpandAll}
            </button>
          </div>
        )}
      </div>

      {/* Scroll area: owns both axes so the header can stay pinned while rows scroll. */}
      <div style={{ position: 'relative', flex: 1, minHeight: 0, display: 'flex', flexDirection: 'column' }}>
        <div
          ref={scrollRef}
          role="region"
          aria-label={strings.Portfolio_Timeline_RegionLabel}
          onScroll={syncScrollState}
          style={{ flex: 1, minHeight: 0, overflow: 'auto', border: '1px solid var(--neutralLight, #EDEBE9)', borderRadius: 4, background: 'var(--white, #fff)' }}
        >
          <div style={{ width: px ? labelWidth + axis.months.length * px : undefined, minWidth: contentMinWidth }}>
            {/* Axis header */}
            <div style={{
              display: 'flex', height: HEADER_HEIGHT, position: 'sticky', top: 0, zIndex: 4,
              background: 'var(--neutralLighterAlt, #FAF9F8)', borderBottom: '1px solid var(--neutralLight, #EDEBE9)',
            }}>
              <div style={{
                width: labelWidth, flexShrink: 0, padding: '0 12px', display: 'flex', alignItems: 'center', boxSizing: 'border-box',
                fontSize: 12, fontWeight: 600, color: 'var(--neutralSecondary, #605E5C)',
                position: 'sticky', insetInlineStart: 0, zIndex: 5, background: 'var(--neutralLighterAlt, #FAF9F8)',
              }}>
                {strings.Portfolio_Timeline_ProjectColumn}
              </div>
              <div style={{ position: 'relative', flex: 1 }}>
                {axis.months.map((m, i) => (
                  <div key={m.date.getTime()} style={{
                    position: 'absolute', insetInlineStart: `${m.offset}%`, top: 0, bottom: 0,
                    borderInlineStart: '1px solid var(--neutralLight, #EDEBE9)',
                  }}>
                    <span style={{
                      position: 'absolute', insetInlineStart: 4, top: 18, fontSize: 11,
                      color: 'var(--neutralSecondary, #605E5C)', whiteSpace: 'nowrap',
                    }}>
                      {labelPlan[i] === 'none' ? '' : labelPlan[i] === 'monthYear' ? fmtMonthYear(m.date) : fmtMonth(m.date)}
                    </span>
                  </div>
                ))}
                {ticks.map(t => (
                  <div key={t.offset} aria-hidden="true" style={{
                    position: 'absolute', insetInlineStart: `${t.offset}%`, bottom: 0, height: 6,
                    borderInlineStart: '1px solid var(--neutralQuaternary, #C8C6C4)',
                  }} />
                ))}
                {todayPct !== null && (
                  <span aria-hidden="true" style={{
                    position: 'absolute', insetInlineStart: `${todayPct}%`, top: 3, transform: todayTransform, zIndex: 1,
                    background: TODAY_COLOR, color: '#fff', fontSize: 10, fontWeight: 600, lineHeight: '14px',
                    padding: '0 6px', borderRadius: 7, whiteSpace: 'nowrap',
                  }}>
                    {strings.Portfolio_TodayTooltip}
                  </span>
                )}
              </div>
            </div>

            {/* Rows */}
            <div style={{ position: 'relative' }}>
              {/* One shared gridline layer rather than a set per row. */}
              <div aria-hidden="true" style={{ position: 'absolute', top: 0, bottom: 0, insetInlineStart: labelWidth, insetInlineEnd: 0, zIndex: 0, pointerEvents: 'none' }}>
                {axis.months.map(m => (
                  <div key={m.date.getTime()} style={{
                    position: 'absolute', insetInlineStart: `${m.offset}%`, top: 0, bottom: 0, borderInlineStart: '1px solid var(--neutralLighter, #F3F2F1)',
                  }} />
                ))}
                {ticks.map(t => (
                  <div key={t.offset} style={{
                    position: 'absolute', insetInlineStart: `${t.offset}%`, top: 0, bottom: 0, borderInlineStart: '1px dotted var(--neutralLighter, #F3F2F1)',
                  }} />
                ))}
              </div>

              {groups.map(group => {
                const isCollapsed = groupBy !== 'none' && !!collapsed[collapseKey(group.key)];
                const span = groupSpan(group.rows);
                return (
                  <React.Fragment key={group.key || '__all'}>
                    {groupBy !== 'none' && (
                      <div className="sgPtGroupRow" style={{ display: 'flex', height: GROUP_ROW_HEIGHT, position: 'relative', borderBottom: '1px solid var(--neutralLight, #EDEBE9)' }}>
                        <div className="sgPtLabel" style={{
                          width: labelWidth, flexShrink: 0, padding: '0 12px', display: 'flex', alignItems: 'center',
                          boxSizing: 'border-box', position: 'sticky', insetInlineStart: 0, zIndex: 3,
                        }}>
                          <button
                            type="button"
                            className="sgPtGroupBtn"
                            aria-expanded={!isCollapsed}
                            aria-label={formatString(strings.Portfolio_Timeline_GroupToggleAriaLabel, { name: groupName(group.key) })}
                            onClick={() => setCollapsed(prev => ({ ...prev, [collapseKey(group.key)]: !prev[collapseKey(group.key)] }))}
                          >
                            <span aria-hidden="true" style={{ fontSize: 10 }}>{isCollapsed ? (rtl ? '◂' : '▸') : '▾'}</span>
                            <span style={{ fontSize: 12, fontWeight: 700, color: 'var(--neutralPrimary, #1B1B1B)', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                              {formatString(strings.Portfolio_Timeline_GroupHeader, { name: groupName(group.key), count: group.rows.length })}
                            </span>
                          </button>
                        </div>
                        {/* Date span of the group's projects, so a collapsed group still says something. */}
                        {span && (
                          <span style={{ alignSelf: 'center', paddingInlineStart: 8, fontSize: 11, color: 'var(--neutralSecondary, #605E5C)', whiteSpace: 'nowrap' }}>
                            {fmtMonthYear(span.start)} – {fmtMonthYear(span.end)}
                          </span>
                        )}
                      </div>
                    )}
                    {!isCollapsed && group.rows.map(row => (
                      <TimelineRow
                        key={row.project.id}
                        row={row}
                        axis={axis}
                        fmtDate={fmtDate}
                        labelWidth={labelWidth}
                        trackPx={trackPx}
                        onSelectProject={onSelectProject}
                      />
                    ))}
                  </React.Fragment>
                );
              })}

              {/* Today line across all rows */}
              {todayPct !== null && (
                <div
                  className="sgFill"
                  aria-hidden="true"
                  style={{
                    position: 'absolute', top: 0, bottom: 0, width: 0, pointerEvents: 'none', zIndex: 1,
                    insetInlineStart: `calc(${labelWidth}px + (100% - ${labelWidth}px) * ${todayPct / 100})`,
                    borderInlineStart: `2px solid ${TODAY_COLOR}`,
                  }}
                />
              )}
            </div>
          </div>
        </div>
        {/* Edge fade: more chart is off-screen in the reading direction. */}
        {moreEnd && (
          <div aria-hidden="true" style={{
            position: 'absolute', top: 1, bottom: 13, insetInlineEnd: 1, width: 28, pointerEvents: 'none', borderRadius: 4,
            background: `linear-gradient(${rtl ? 'to right' : 'to left'}, rgba(0,0,0,0.14), rgba(0,0,0,0))`,
          }} />
        )}
      </div>

      {/* Legend */}
      <div style={{ display: 'flex', gap: 16, padding: '10px 4px 0', fontSize: 11, color: 'var(--neutralSecondary, #605E5C)', alignItems: 'center', flexWrap: 'wrap', flexShrink: 0 }}>
        <LegendItem><LegendDiamond fill="var(--white, #fff)" border="#605E5C" />{strings.Portfolio_Timeline_MilestoneLegend}</LegendItem>
        <LegendItem><LegendDiamond fill="#605E5C" border="#605E5C" />{strings.Portfolio_Timeline_MilestoneDoneLegend}</LegendItem>
        <LegendItem><LegendDiamond fill={OVERDUE_COLOR} border={OVERDUE_COLOR} glyph />{strings.Portfolio_Timeline_MilestoneOverdueLegend}</LegendItem>
        <LegendItem>
          <span aria-hidden="true" className="sgFill" style={{ width: 18, height: 10, boxSizing: 'border-box', border: '2px dashed #605E5C', borderRadius: 3 }} />
          {strings.Portfolio_Timeline_PlannedLegend}
        </LegendItem>
        <LegendItem>
          <span aria-hidden="true" className="sgFill" style={{ width: 0, height: 12, borderInlineStart: `2px solid ${TODAY_COLOR}` }} />
          {strings.Portfolio_TodayTooltip}
        </LegendItem>
        <span>{strings.Portfolio_Timeline_LegendColorNote}</span>
        <span>{strings.Portfolio_Timeline_MilestoneOpenHint}</span>
      </div>
      <style>{TIMELINE_CSS}</style>
    </div>
  );
};
