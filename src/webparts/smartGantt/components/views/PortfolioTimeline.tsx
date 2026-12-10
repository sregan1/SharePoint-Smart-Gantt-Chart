import * as React from 'react';
import { addMonths, differenceInCalendarDays, format, startOfMonth } from 'date-fns';
import * as strings from 'SmartGanttWebPartStrings';
import { formatString } from '../localeUtils';
import { IProject, IProjectTaskStats } from '../../models';
import { HealthBadge } from '../common/HealthBadge';
import { parseDateOnly, todayLocalMidnight } from '../../utils/dateUtils';
import { getProjectStatusLabel } from '../../utils/taskDisplayUtils';
import { onActivate } from '../common/a11y';

// ─── Types ────────────────────────────────────────────────────────────────────

export interface IPortfolioTimelineProps {
  /** Already filtered and sorted by the portfolio view. */
  projects: IProject[];
  statsMap: Map<number, IProjectTaskStats> | null;
  onSelectProject: (project: IProject) => void;
}

interface IRow {
  project: IProject;
  stats: IProjectTaskStats | undefined;
  start: Date | null;
  end: Date | null;
  milestones: { title: string; date: Date; done: boolean }[];
}

const LABEL_WIDTH = 220;
const TIMELINE_MIN_WIDTH = 640;
const ROW_HEIGHT = 44;
const HEADER_HEIGHT = 32;
const MIN_BAR_PX = 6;
const DIAMOND = 12;
const TODAY_COLOR = '#D13438';

function pct(days: number, total: number): number {
  return Math.max(0, Math.min(100, (days / total) * 100));
}

// ─── Component ────────────────────────────────────────────────────────────────

export const PortfolioTimeline: React.FC<IPortfolioTimelineProps> = ({ projects, statsMap, onSelectProject }) => {
  const today = todayLocalMidnight();

  const rows: IRow[] = React.useMemo(() => projects.map(project => {
    const stats = statsMap?.get(project.id);
    const usable = stats && !stats.statsError ? stats : undefined;
    let start = parseDateOnly(usable?.earliestStart || project.startDate);
    let end = parseDateOnly(usable?.latestDue || project.dueDate);
    // One-sided dates still produce a (single-day) bar rather than "No dates".
    if (start && !end) end = start;
    if (end && !start) start = end;
    if (start && end && end < start) { const t = start; start = end; end = t; }
    const milestones = (usable?.milestones || [])
      .map(m => ({ title: m.title, date: parseDateOnly(m.date), done: m.done }))
      .filter((m): m is { title: string; date: Date; done: boolean } => !!m.date);
    return { project, stats, start, end, milestones };
  }), [projects, statsMap]);

  // One shared axis across every project: earliest start to latest end (or
  // milestone), padded a little so edge bars and diamonds aren't clipped.
  const axis = React.useMemo(() => {
    let min: Date | null = null;
    let max: Date | null = null;
    const widen = (d: Date): void => {
      if (!min || d < min) min = d;
      if (!max || d > max) max = d;
    };
    rows.forEach(r => {
      if (r.start) widen(r.start);
      if (r.end) widen(r.end);
      r.milestones.forEach(m => widen(m.date));
    });
    if (!min || !max) return null;
    const first = startOfMonth(min);
    const last = startOfMonth(addMonths(max, 1));
    const total = Math.max(1, differenceInCalendarDays(last, first));
    const months: { date: Date; offset: number }[] = [];
    for (let m = first; m < last; m = addMonths(m, 1)) {
      months.push({ date: m, offset: pct(differenceInCalendarDays(m, first), total) });
    }
    return { first, last, total, months };
  }, [rows]);

  if (!axis) {
    return (
      <div style={{ textAlign: 'center', padding: 40, color: 'var(--neutralSecondary, #605E5C)', fontSize: 13 }}>
        {strings.Portfolio_Timeline_NoDates}
      </div>
    );
  }

  const xOf = (d: Date): number => pct(differenceInCalendarDays(d, axis.first), axis.total);
  const todayX = today >= axis.first && today <= axis.last ? xOf(today) : null;
  // Label every month on short ranges; thin them out on long ones.
  const labelEvery = axis.months.length > 24 ? 6 : axis.months.length > 12 ? 3 : 1;

  return (
    <div style={{ overflowX: 'auto' }}>
      <div style={{ minWidth: LABEL_WIDTH + TIMELINE_MIN_WIDTH }}>
        {/* Axis header */}
        <div style={{
          display: 'flex', height: HEADER_HEIGHT, position: 'sticky', top: 0, zIndex: 2,
          background: 'var(--neutralLighterAlt, #FAF9F8)', borderBottom: '1px solid var(--neutralLight, #EDEBE9)',
        }}>
          <div style={{
            width: LABEL_WIDTH, flexShrink: 0, padding: '0 12px', display: 'flex', alignItems: 'center',
            fontSize: 12, fontWeight: 600, color: 'var(--neutralSecondary, #605E5C)',
          }}>
            {strings.Portfolio_Timeline_ProjectColumn}
          </div>
          <div style={{ position: 'relative', flex: 1 }}>
            {axis.months.map((m, i) => (
              <div key={m.date.getTime()} style={{
                position: 'absolute', left: `${m.offset}%`, top: 0, bottom: 0, paddingLeft: 4,
                borderLeft: '1px solid var(--neutralLight, #EDEBE9)', display: 'flex', alignItems: 'center',
                fontSize: 11, color: 'var(--neutralSecondary, #605E5C)', whiteSpace: 'nowrap',
              }}>
                {i % labelEvery === 0 ? format(m.date, m.date.getMonth() === 0 || i === 0 ? 'MMM yyyy' : 'MMM') : ''}
              </div>
            ))}
          </div>
        </div>

        {/* Rows */}
        <div style={{ position: 'relative' }}>
          {rows.map(({ project, stats, start, end, milestones }) => {
            const color = project.color || '#0078D4';
            const failed = !!stats?.statsError;
            const progress = stats && !failed ? stats.overallPct : 0;
            const startText = start ? format(start, 'MMM d, yyyy') : '';
            const endText = end ? format(end, 'MMM d, yyyy') : '';
            const open = (): void => onSelectProject(project);

            let bar: React.ReactNode = null;
            if (start && end) {
              const left = xOf(start);
              // The bar covers the end day too, so a 1-day project is visible.
              const right = pct(differenceInCalendarDays(end, axis.first) + 1, axis.total);
              bar = (
                <div
                  className="sgFill"
                  title={formatString(strings.Portfolio_Timeline_RowTooltip, {
                    projectName: project.title, start: startText, end: endText, progress,
                  })}
                  style={{
                    position: 'absolute', left: `${left}%`, width: `${Math.max(0, right - left)}%`,
                    minWidth: MIN_BAR_PX, top: (ROW_HEIGHT - 16) / 2, height: 16, borderRadius: 4,
                    background: `${color}40`, overflow: 'hidden',
                  }}
                >
                  <div style={{ width: `${progress}%`, height: '100%', background: color, borderRadius: 4 }} />
                </div>
              );
            }

            return (
              <div
                key={project.id}
                className="sgCard sgFocusable"
                role="button"
                tabIndex={0}
                onClick={open}
                onKeyDown={onActivate(open)}
                aria-label={start && end
                  ? formatString(strings.Portfolio_Timeline_RowAriaLabel, { projectName: project.title, start: startText, end: endText, progress })
                  : formatString(strings.View_Portfolio_CardAriaLabel, { projectName: project.title, status: getProjectStatusLabel(project.status) })}
                style={{
                  display: 'flex', height: ROW_HEIGHT, cursor: 'pointer',
                  borderBottom: '1px solid var(--neutralLighter, #F3F2F1)',
                  background: 'var(--white, #fff)',
                }}
                onMouseEnter={e => { (e.currentTarget as HTMLDivElement).style.background = 'var(--neutralLighterAlt, #FAF9F8)'; }}
                onMouseLeave={e => { (e.currentTarget as HTMLDivElement).style.background = 'var(--white, #fff)'; }}
              >
                <div style={{
                  width: LABEL_WIDTH, flexShrink: 0, padding: '0 12px', display: 'flex', alignItems: 'center', gap: 8,
                  borderLeft: `4px solid ${color}`, minWidth: 0,
                }}>
                  <span style={{
                    flex: 1, minWidth: 0, fontSize: 13, fontWeight: 600, color: 'var(--neutralPrimary, #1B1B1B)',
                    overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap',
                  }} title={project.title}>
                    {project.title}
                  </span>
                  {stats && !failed && <HealthBadge health={stats.health} size="sm" />}
                </div>

                <div style={{ position: 'relative', flex: 1 }}>
                  {axis.months.map(m => (
                    <div key={m.date.getTime()} aria-hidden="true" style={{
                      position: 'absolute', left: `${m.offset}%`, top: 0, bottom: 0,
                      borderLeft: '1px solid var(--neutralLighter, #F3F2F1)',
                    }} />
                  ))}
                  {bar}
                  {!bar && (
                    <span style={{ position: 'absolute', left: 8, top: 0, bottom: 0, display: 'flex', alignItems: 'center', fontSize: 11, color: 'var(--neutralSecondary, #605E5C)' }}>
                      {failed ? strings.Portfolio_Timeline_NoStats : strings.Portfolio_Timeline_NoDates}
                    </span>
                  )}
                  {milestones.map((m, i) => (
                    <div
                      key={i}
                      className="sgFill"
                      title={formatString(strings.Portfolio_Timeline_MilestoneTooltip, { title: m.title, date: format(m.date, 'MMM d, yyyy') })}
                      style={{
                        position: 'absolute',
                        // Center on the day, not its left edge.
                        left: `calc(${pct(differenceInCalendarDays(m.date, axis.first) + 0.5, axis.total)}% - ${DIAMOND / 2}px)`,
                        top: (ROW_HEIGHT - DIAMOND) / 2, width: DIAMOND, height: DIAMOND,
                        transform: 'rotate(45deg)', boxSizing: 'border-box',
                        // Filled when done, hollow while open; the white/colored
                        // pairing keeps it legible over the bar and the track.
                        background: m.done ? color : 'var(--white, #fff)',
                        border: `2px solid ${color}`,
                        boxShadow: '0 0 0 1px var(--white, #fff)',
                      }}
                    />
                  ))}
                </div>
              </div>
            );
          })}

          {/* Today line across all rows */}
          {todayX !== null && (
            <div
              className="sgFill"
              title={strings.Portfolio_TodayTooltip}
              style={{
                position: 'absolute', top: 0, bottom: 0, width: 0, pointerEvents: 'none',
                left: `calc(${LABEL_WIDTH}px + (100% - ${LABEL_WIDTH}px) * ${todayX / 100})`,
                borderLeft: `2px solid ${TODAY_COLOR}`, zIndex: 1,
              }}
            />
          )}
        </div>

        {/* Legend */}
        <div style={{ display: 'flex', gap: 16, padding: '10px 12px', fontSize: 11, color: 'var(--neutralSecondary, #605E5C)', alignItems: 'center', flexWrap: 'wrap' }}>
          <LegendDiamond filled={false} label={strings.Portfolio_Timeline_MilestoneLegend} />
          <LegendDiamond filled label={strings.Portfolio_Timeline_MilestoneDoneLegend} />
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
            <span aria-hidden="true" style={{ width: 0, height: 12, borderLeft: `2px solid ${TODAY_COLOR}` }} />
            {strings.Portfolio_TodayTooltip}
          </span>
        </div>
      </div>
    </div>
  );
};

const LegendDiamond: React.FC<{ filled: boolean; label: string }> = ({ filled, label }) => (
  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
    <span aria-hidden="true" className="sgFill" style={{
      width: 10, height: 10, transform: 'rotate(45deg)', boxSizing: 'border-box',
      background: filled ? '#605E5C' : 'var(--white, #fff)', border: '2px solid #605E5C',
    }} />
    {label}
  </span>
);
