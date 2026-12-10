import * as React from 'react';
import { Spinner, SpinnerSize } from '@fluentui/react';
import { differenceInCalendarDays } from 'date-fns';
import * as strings from 'SmartGanttWebPartStrings';
import { formatString } from '../localeUtils';
import { IProject, IProjectTaskStats, IWorkingCalendar, PROJECT_STATUS_COLORS, PROJECT_STATUS_LIGHT_COLORS, PROJECT_STATUS_OPTIONS } from '../../models';
import { HealthBadge } from '../common/HealthBadge';
import { parseDateOnly, todayLocalMidnight, formatDisplayDate } from '../../utils/dateUtils';
import { getProjectStatusLabel } from '../../utils/taskDisplayUtils';
import { healthLabel } from '../../utils/healthUtils';
import {
  HealthFilter, HEALTH_FILTER_OPTIONS, HEALTH_ORDER, TimelineGroupBy, TimelineZoom,
  TIMELINE_GROUP_BY_OPTIONS, TIMELINE_ZOOM_OPTIONS, matchesHealthFilter,
} from '../../utils/portfolioTimeline';
import { onActivate } from '../common/a11y';
import { readStored, writeStored } from '../common/storage';
import { SHARED_VIEW_CSS } from '../common/theme';
import { PortfolioTimeline } from './PortfolioTimeline';

// ─── Types ────────────────────────────────────────────────────────────────────

export interface IPortfolioViewProps {
  projects: IProject[];
  statsMap: Map<number, IProjectTaskStats> | null;
  loading: boolean;
  /** `focusDate` (yyyy-MM-dd) asks the Gantt to scroll to that day; set when a timeline milestone is clicked. */
  onSelectProject: (project: IProject, focusDate?: string) => void;
  onAddProject: () => void;
  onRefresh: () => void;
  /** Reports the projects as currently filtered and sorted, plus the timeline grouping, so exports match what is on screen. */
  onVisibleChange?: (projects: IProject[], groupBy: TimelineGroupBy) => void;
  /** Layout shown until the viewer picks one (their choice is remembered afterwards). */
  defaultLayout?: 'cards' | 'timeline';
  /** Accepted for parity with the other views; the portfolio has no date-based
   *  calendar logic of its own, so it is currently unused. */
  calendar?: IWorkingCalendar;
}

type SortKey = 'name' | 'health' | 'status' | 'completion' | 'start';
type Layout = 'cards' | 'timeline';

const PREFS_KEY = 'sg.portfolio.prefs';
const SORT_KEYS: SortKey[] = ['name', 'health', 'status', 'completion', 'start'];

interface IPortfolioPrefs {
  sortKey: SortKey;
  layout: Layout;
  zoom: TimelineZoom;
  groupBy: TimelineGroupBy;
  health: HealthFilter;
  hideDone: boolean;
  search: string;
}

function formatDate(s: string): string {
  return formatDisplayDate(s);
}

function initials(name: string): string {
  return name.split(' ').map(w => w[0]).join('').toUpperCase().slice(0, 2);
}

// ─── Mini timeline ────────────────────────────────────────────────────────────

interface IMiniTimelineProps {
  start: string;
  end: string;
  color: string;
}

const MiniTimeline: React.FC<IMiniTimelineProps> = ({ start, end, color }) => {
  if (!start || !end) return null;

  const startDate = parseDateOnly(start);
  const endDate = parseDateOnly(end);
  const today = todayLocalMidnight();

  if (!startDate || !endDate) return null;

  // A single-day project (start === end) is a legitimate 1-day span, not a
  // reason to render nothing — only a genuinely inverted range bails out.
  if (endDate < startDate) return null;
  const total = Math.max(1, differenceInCalendarDays(endDate, startDate));

  const elapsed = Math.max(0, Math.min(total, differenceInCalendarDays(today, startDate)));
  const todayPct = Math.round((elapsed / total) * 100);
  const clampedPct = Math.max(0, Math.min(100, todayPct));

  return (
    <div style={{ marginTop: 12 }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 11, color: 'var(--neutralSecondary, #605E5C)', marginBottom: 4 }}>
        <span>{formatDate(start)}</span>
        <span>{formatDate(end)}</span>
      </div>
      <div style={{ position: 'relative', height: 6, background: 'var(--neutralLight, #EDEBE9)', borderRadius: 3, overflow: 'visible' }}>
        <div className="sgFill" style={{
          position: 'absolute',
          left: 0,
          top: 0,
          height: '100%',
          width: `${clampedPct}%`,
          background: `${color}40`,
          borderRadius: 3,
        }} />
        {clampedPct > 0 && clampedPct < 100 && (
          <div className="sgFill" style={{
            position: 'absolute',
            left: `${clampedPct}%`,
            top: -4,
            width: 2,
            height: 14,
            background: '#D13438',
            borderRadius: 1,
            transform: 'translateX(-50%)',
          }}
            title={strings.Portfolio_TodayTooltip}
          />
        )}
      </div>
    </div>
  );
};

// ─── Project Card ─────────────────────────────────────────────────────────────

interface IProjectCardProps {
  project: IProject;
  stats: IProjectTaskStats | undefined;
  statsLoading: boolean;
  onClick: () => void;
}

const ProjectCard: React.FC<IProjectCardProps> = ({ project, stats, statsLoading, onClick }) => {
  const statusColor = PROJECT_STATUS_COLORS[project.status] || '#8B929A';
  const statusBg = PROJECT_STATUS_LIGHT_COLORS[project.status] || 'var(--neutralLighter, #F3F2F1)';

  return (
    <div
      className="sgCard sgFocusable"
      onClick={onClick}
      role="button"
      tabIndex={0}
      aria-label={formatString(strings.View_Portfolio_CardAriaLabel, { projectName: project.title, status: getProjectStatusLabel(project.status) })}
      onKeyDown={onActivate(onClick)}
      style={{
        background: 'var(--white, #fff)',
        borderRadius: 8,
        boxShadow: '0 1px 4px rgba(0,0,0,0.10)',
        borderLeft: `4px solid ${project.color || '#0078D4'}`,
        padding: '16px 18px',
        cursor: 'pointer',
        transition: 'box-shadow 0.15s, transform 0.1s',
        display: 'flex',
        flexDirection: 'column',
        gap: 0,
      }}
      onMouseEnter={e => {
        (e.currentTarget as HTMLDivElement).style.boxShadow = '0 4px 16px rgba(0,0,0,0.14)';
        (e.currentTarget as HTMLDivElement).style.transform = 'translateY(-1px)';
      }}
      onMouseLeave={e => {
        (e.currentTarget as HTMLDivElement).style.boxShadow = '0 1px 4px rgba(0,0,0,0.10)';
        (e.currentTarget as HTMLDivElement).style.transform = '';
      }}
    >
      {/* Header: title + manager avatar */}
      <div style={{ display: 'flex', alignItems: 'flex-start', gap: 10, marginBottom: 10 }}>
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ fontSize: 15, fontWeight: 600, color: 'var(--neutralPrimary, #1B1B1B)', marginBottom: 4, lineHeight: 1.3 }}>
            {project.title}
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
            <span style={{
              display: 'inline-block',
              padding: '2px 8px',
              borderRadius: 10,
              background: statusBg,
              color: statusColor,
              fontSize: 11,
              fontWeight: 600,
            }}>
              {getProjectStatusLabel(project.status)}
            </span>
            {stats && !stats.statsError && <HealthBadge health={stats.health} size="md" />}
            {stats?.statsError && (
              <span style={{
                display: 'inline-block', padding: '2px 8px', borderRadius: 10,
                background: '#FDF3F4', color: '#D13438', fontSize: 11, fontWeight: 600,
              }}>
                {strings.Portfolio_StatsUnavailable}
              </span>
            )}
          </div>
        </div>
        {project.projectManager && (
          <div
            title={project.projectManager}
            style={{
              width: 32,
              height: 32,
              borderRadius: '50%',
              background: project.color || '#0078D4',
              color: '#fff',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              fontSize: 12,
              fontWeight: 700,
              flexShrink: 0,
            }}
          >
            {initials(project.projectManager)}
          </div>
        )}
      </div>

      {/* Progress bar */}
      {statsLoading && !stats ? (
        <div style={{ height: 32, background: 'var(--neutralLighter, #F3F2F1)', borderRadius: 4, animation: 'pulse 1.5s ease-in-out infinite' }} />
      ) : stats?.statsError ? (
        <div style={{ fontSize: 12, color: 'var(--neutralSecondary, #605E5C)', padding: '8px 0' }}>
          {strings.Portfolio_StatsUnavailableDetail}
        </div>
      ) : stats ? (
        <>
          <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12, color: 'var(--neutralSecondary, #605E5C)', marginBottom: 4 }}>
            <span>{strings.Portfolio_OverallProgressLabel}</span>
            <span style={{ fontWeight: 600, color: 'var(--neutralPrimary, #1B1B1B)' }}>{stats.overallPct}%</span>
          </div>
          <div style={{ height: 8, background: 'var(--neutralLight, #EDEBE9)', borderRadius: 4, overflow: 'hidden', marginBottom: 12 }}>
            <div className="sgFill" style={{
              height: '100%',
              width: `${stats.overallPct}%`,
              background: project.color || '#0078D4',
              borderRadius: 4,
              transition: 'width 0.4s ease',
            }} />
          </div>

          {/* Task count grid */}
          <div style={{
            display: 'grid',
            gridTemplateColumns: 'repeat(4, 1fr)',
            gap: 6,
            marginBottom: 4,
          }}>
            {([
              { label: strings.Portfolio_TaskCountDone, value: stats.completedCount, color: '#107C10' },
              { label: strings.Portfolio_TaskCountActive, value: stats.inProgressCount, color: 'var(--themePrimary, #0078D4)' },
              { label: strings.Portfolio_TaskCountAtRisk, value: stats.atRiskCount, color: '#CA5010' },
              { label: strings.Portfolio_TaskCountOverdue, value: stats.overdueCount, color: '#D13438' },
            ]).map(({ label, value, color }) => (
              <div key={label} style={{ textAlign: 'center', padding: '6px 4px', background: 'var(--neutralLighterAlt, #FAF9F8)', borderRadius: 6 }}>
                <div style={{ fontSize: 18, fontWeight: 700, color, lineHeight: 1 }}>{value}</div>
                <div style={{ fontSize: 10, color: 'var(--neutralSecondary, #605E5C)', marginTop: 2 }}>{label}</div>
              </div>
            ))}
          </div>

          {/* Mini timeline */}
          <MiniTimeline
            start={stats.earliestStart || project.startDate}
            end={stats.latestDue || project.dueDate}
            color={project.color || '#0078D4'}
          />
        </>
      ) : null}

      {/* Footer link */}
      <div style={{ marginTop: 12, paddingTop: 10, borderTop: '1px solid var(--neutralLighter, #F3F2F1)', display: 'flex', justifyContent: 'flex-end' }}>
        <span style={{ fontSize: 12, color: 'var(--themePrimary, #0078D4)', fontWeight: 600 }}>
          {strings.Portfolio_ViewGanttLink}
        </span>
      </div>
    </div>
  );
};

// ─── Portfolio View ───────────────────────────────────────────────────────────

/** A remembered layout wins; otherwise the page owner's default; otherwise cards. */
function resolveLayout(
  stored: unknown,
  fallback: 'cards' | 'timeline' | undefined,
  chosen: React.MutableRefObject<boolean>,
): 'cards' | 'timeline' {
  if (stored === 'timeline' || stored === 'cards') {
    chosen.current = true;
    return stored;
  }
  return fallback === 'timeline' ? 'timeline' : 'cards';
}

export const PortfolioView: React.FC<IPortfolioViewProps> = ({
  onVisibleChange,
  defaultLayout,
  projects,
  statsMap,
  loading,
  onSelectProject,
  onAddProject,
  onRefresh,
}) => {
  // Sort, search and the hide-finished toggle are remembered per viewer. The layout is only
  // remembered once the viewer picks one, so the page owner's default keeps applying until then.
  const layoutChosen = React.useRef<boolean>(false);
  const [prefs, setPrefs] = React.useState<IPortfolioPrefs>(() => {
    const stored = readStored<Partial<IPortfolioPrefs>>(PREFS_KEY, {});
    return {
      sortKey: stored.sortKey && SORT_KEYS.indexOf(stored.sortKey) !== -1 ? stored.sortKey : 'name',
      layout: resolveLayout(stored.layout, defaultLayout, layoutChosen),
      zoom: stored.zoom && TIMELINE_ZOOM_OPTIONS.indexOf(stored.zoom) !== -1 ? stored.zoom : 'fit',
      groupBy: stored.groupBy && TIMELINE_GROUP_BY_OPTIONS.indexOf(stored.groupBy) !== -1 ? stored.groupBy : 'none',
      health: stored.health && HEALTH_FILTER_OPTIONS.indexOf(stored.health) !== -1 ? stored.health : 'all',
      hideDone: !!stored.hideDone,
      search: typeof stored.search === 'string' ? stored.search : '',
    };
  });
  const { sortKey, layout, zoom, groupBy, health, hideDone, search } = prefs;

  // The page owner changed the default layout: show it right away unless the viewer has picked one.
  React.useEffect(() => {
    if (!layoutChosen.current) setPrefs(prev => ({ ...prev, layout: defaultLayout === 'timeline' ? 'timeline' : 'cards' }));
  }, [defaultLayout]);
  const updatePrefs = (patch: Partial<IPortfolioPrefs>): void => {
    setPrefs(prev => {
      if (patch.layout) layoutChosen.current = true;
      const next = { ...prev, ...patch };
      writeStored(PREFS_KEY, layoutChosen.current ? next : { ...next, layout: undefined });
      return next;
    });
  };
  const setSortKey = (k: SortKey): void => updatePrefs({ sortKey: k });

  const filteredProjects = React.useMemo(() => {
    const q = search.trim().toLowerCase();
    return projects.filter(p => {
      if (hideDone && (p.status === 'Completed' || p.status === 'Cancelled')) return false;
      if (!matchesHealthFilter(health, statsMap ? statsMap.get(p.id) : undefined)) return false;
      if (!q) return true;
      return p.title.toLowerCase().indexOf(q) !== -1
        || (p.description || '').toLowerCase().indexOf(q) !== -1
        || (p.projectManager || '').toLowerCase().indexOf(q) !== -1
        || getProjectStatusLabel(p.status).toLowerCase().indexOf(q) !== -1;
    });
  }, [projects, search, hideDone, health, statsMap]);
  const filtersActive = hideDone || health !== 'all' || !!search.trim();

  const sortedProjects = React.useMemo(() => {
    const list = [...filteredProjects];
    switch (sortKey) {
      case 'name':
        return list.sort((a, b) => a.title.localeCompare(b.title));
      case 'health': {
        return list.sort((a, b) => {
          const ha = statsMap?.get(a.id)?.health ?? 'on-track';
          const hb = statsMap?.get(b.id)?.health ?? 'on-track';
          return HEALTH_ORDER[ha] - HEALTH_ORDER[hb];
        });
      }
      case 'status':
        // Lifecycle order (Planning to Cancelled), not alphabetical.
        return list.sort((a, b) =>
          PROJECT_STATUS_OPTIONS.indexOf(a.status) - PROJECT_STATUS_OPTIONS.indexOf(b.status)
          || a.title.localeCompare(b.title));
      case 'start':
        // Projects without dates sort last.
        return list.sort((a, b) => {
          const sa = statsMap?.get(a.id)?.earliestStart || a.startDate || '';
          const sb = statsMap?.get(b.id)?.earliestStart || b.startDate || '';
          if (!sa !== !sb) return sa ? -1 : 1;
          return sa.localeCompare(sb) || a.title.localeCompare(b.title);
        });
      case 'completion': {
        return list.sort((a, b) => {
          const pa = statsMap?.get(a.id)?.overallPct ?? 0;
          const pb = statsMap?.get(b.id)?.overallPct ?? 0;
          return pb - pa;
        });
      }
      default:
        return list;
    }
  }, [filteredProjects, sortKey, statsMap]);

  React.useEffect(() => {
    if (onVisibleChange) onVisibleChange(sortedProjects, groupBy);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sortedProjects, groupBy]);

  // Aggregate health summary across all loaded stats
  const summary = React.useMemo(() => {
    if (!statsMap) return null;
    let onTrack = 0, atRisk = 0, overdue = 0, complete = 0;
    statsMap.forEach(s => {
      if (s.statsError) return;
      if (s.health === 'on-track') onTrack++;
      else if (s.health === 'at-risk') atRisk++;
      else if (s.health === 'overdue') overdue++;
      else if (s.health === 'complete') complete++;
    });
    return { onTrack, atRisk, overdue, complete };
  }, [statsMap]);

  // The timeline is drawn from stats (task dates, milestones). While the first
  // load is still running it would flash "No dates" rows, so show the spinner only.
  const timelineActive = layout === 'timeline' && !(loading && !statsMap);

  const sortOptions: { id: SortKey; label: string }[] = [
    { id: 'name', label: strings.Portfolio_SortAZ },
    { id: 'health', label: strings.Portfolio_SortHealth },
    { id: 'status', label: strings.Portfolio_SortStatus },
    { id: 'completion', label: strings.Portfolio_SortCompletion },
    { id: 'start', label: strings.Portfolio_SortStart },
  ];

  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100%', overflow: 'hidden' }}>
      {/* Header bar */}
      <div style={{
        display: 'flex',
        alignItems: 'center',
        gap: 16,
        padding: '12px 20px',
        borderBottom: '1px solid var(--neutralLight, #EDEBE9)',
        background: 'var(--neutralLighterAlt, #FAF9F8)',
        flexShrink: 0,
        flexWrap: 'wrap',
      }}>
        <div style={{ fontWeight: 600, fontSize: 14, color: 'var(--neutralPrimary, #1B1B1B)' }}>
          {filtersActive
            ? formatString(strings.View_Portfolio_FilteredCount, { shown: filteredProjects.length, total: projects.length })
            : formatString(projects.length === 1 ? strings.View_Portfolio_ProjectCountOne : strings.View_Portfolio_ProjectCountMany, { count: projects.length })}
        </div>

        {summary && (
          <div style={{ display: 'flex', gap: 12, fontSize: 12 }}>
            {summary.onTrack > 0 && (
              <span style={{ color: 'var(--themePrimary, #0078D4)' }}>● {formatString(strings.Portfolio_OnTrackSummary, { count: summary.onTrack })}</span>
            )}
            {summary.atRisk > 0 && (
              <span style={{ color: '#CA5010' }}>● {formatString(strings.Portfolio_AtRiskSummary, { count: summary.atRisk })}</span>
            )}
            {summary.overdue > 0 && (
              <span style={{ color: '#D13438' }}>● {formatString(strings.Portfolio_OverdueSummary, { count: summary.overdue })}</span>
            )}
            {summary.complete > 0 && (
              <span style={{ color: '#107C10' }}>● {formatString(strings.Portfolio_DoneSummary, { count: summary.complete })}</span>
            )}
          </div>
        )}

        <div style={{ marginLeft: 'auto', display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <div role="group" aria-label={strings.View_Portfolio_ViewToggleAriaLabel} style={{ display: 'flex' }}>
            {([
              { id: 'cards' as Layout, label: strings.View_Portfolio_ViewCards },
              { id: 'timeline' as Layout, label: strings.View_Portfolio_ViewTimeline },
            ]).map((o, i) => (
              <button
                key={o.id}
                onClick={() => updatePrefs({ layout: o.id })}
                aria-pressed={layout === o.id}
                style={{
                  padding: '4px 10px',
                  borderRadius: i === 0 ? '4px 0 0 4px' : '0 4px 4px 0',
                  marginLeft: i === 0 ? 0 : -1,
                  border: '1px solid',
                  borderColor: layout === o.id ? 'var(--themePrimary, #0078D4)' : 'var(--neutralQuaternary, #C8C6C4)',
                  background: layout === o.id ? 'var(--themeLighterAlt, #EFF6FC)' : 'var(--white, #fff)',
                  color: layout === o.id ? 'var(--themePrimary, #0078D4)' : 'var(--neutralPrimary, #323130)',
                  fontSize: 12,
                  fontWeight: layout === o.id ? 600 : 400,
                  cursor: 'pointer',
                  position: 'relative',
                  zIndex: layout === o.id ? 1 : 0,
                }}
              >
                {o.label}
              </button>
            ))}
          </div>
          <input
            type="search"
            value={search}
            onChange={e => updatePrefs({ search: e.target.value })}
            placeholder={strings.View_Portfolio_SearchPlaceholder}
            aria-label={strings.View_Portfolio_SearchAriaLabel}
            style={{
              padding: '4px 8px', borderRadius: 4, border: '1px solid var(--neutralQuaternary, #C8C6C4)', fontSize: 12,
              width: 170, background: 'var(--white, #fff)', color: 'var(--neutralPrimary, #323130)',
            }}
          />
          <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 12, color: 'var(--neutralPrimary, #323130)', cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={hideDone}
              onChange={e => updatePrefs({ hideDone: e.target.checked })}
            />
            {strings.View_Portfolio_HideDone}
          </label>
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 12, color: 'var(--neutralSecondary, #605E5C)' }}>
            {strings.View_Portfolio_HealthFilterLabel}
            <select
              value={health}
              onChange={e => updatePrefs({ health: e.target.value as HealthFilter })}
              aria-label={strings.View_Portfolio_HealthFilterAriaLabel}
              style={{
                padding: '4px 6px', borderRadius: 4, border: '1px solid var(--neutralQuaternary, #C8C6C4)', fontSize: 12,
                background: 'var(--white, #fff)', color: 'var(--neutralPrimary, #323130)',
              }}
            >
              {HEALTH_FILTER_OPTIONS.map(h => (
                <option key={h} value={h}>
                  {h === 'all' ? strings.View_Portfolio_HealthAll : h === 'attention' ? strings.View_Portfolio_HealthAttention : healthLabel(h)}
                </option>
              ))}
            </select>
          </label>
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 12, color: 'var(--neutralSecondary, #605E5C)' }}>
            {strings.Portfolio_SortLabel}
            <select
              value={sortKey}
              onChange={e => setSortKey(e.target.value as SortKey)}
              style={{
                padding: '4px 6px', borderRadius: 4, border: '1px solid var(--neutralQuaternary, #C8C6C4)', fontSize: 12,
                background: 'var(--white, #fff)', color: 'var(--neutralPrimary, #323130)',
              }}
            >
              {sortOptions.map(o => <option key={o.id} value={o.id}>{o.label}</option>)}
            </select>
          </label>

          <button
            onClick={onRefresh}
            disabled={loading}
            title={strings.Portfolio_RefreshTitle}
            style={{
              padding: '4px 10px',
              borderRadius: 4,
              border: '1px solid var(--neutralLight, #EDEBE9)',
              background: 'var(--white, #fff)',
              fontSize: 12,
              cursor: loading ? 'default' : 'pointer',
              color: 'var(--neutralSecondary, #605E5C)',
            }}
          >
            {loading ? '⟳' : '↻'} {strings.Portfolio_RefreshButton}
          </button>
        </div>
      </div>

      {/* Cards grid / timeline. The timeline scrolls itself (so its header stays pinned), so the pane must not. */}
      <div style={timelineActive
        ? { flex: 1, minHeight: 0, overflow: 'hidden', padding: 20, display: 'flex', flexDirection: 'column' }
        : { flex: 1, overflowY: 'auto', padding: 20 }}>
        {loading && !statsMap && (
          <div style={{ display: 'flex', justifyContent: 'center', padding: 40 }}>
            <Spinner size={SpinnerSize.large} label={strings.Portfolio_LoadingStats} />
          </div>
        )}

        {!loading && projects.length === 0 && (
          <div style={{ textAlign: 'center', padding: 60 }}>
            <div style={{ fontSize: 48, opacity: 0.3, marginBottom: 12 }}>📋</div>
            <div style={{ fontSize: 16, fontWeight: 600, color: 'var(--neutralPrimary, #323130)', marginBottom: 8 }}>{strings.Portfolio_EmptyTitle}</div>
            <button
              onClick={onAddProject}
              style={{
                background: 'var(--themePrimary, #0078D4)', color: '#fff', border: 'none', borderRadius: 4,
                padding: '8px 16px', fontSize: 13, fontWeight: 600, cursor: 'pointer',
              }}
            >
              {strings.Portfolio_CreateFirstProject}
            </button>
          </div>
        )}

        {projects.length > 0 && filteredProjects.length === 0 && (
          <div style={{ textAlign: 'center', padding: 40, color: 'var(--neutralSecondary, #605E5C)', fontSize: 13 }}>
            <div style={{ marginBottom: 12 }}>{strings.View_Portfolio_NoMatches}</div>
            <button
              onClick={() => updatePrefs({ search: '', hideDone: false, health: 'all' })}
              style={{
                padding: '4px 12px', borderRadius: 4, border: '1px solid var(--neutralQuaternary, #C8C6C4)',
                background: 'var(--white, #fff)', color: 'var(--neutralPrimary, #323130)', fontSize: 12, cursor: 'pointer',
              }}
            >
              {strings.View_Portfolio_ClearFilters}
            </button>
          </div>
        )}

        {timelineActive && filteredProjects.length > 0 && (
          <PortfolioTimeline
            projects={sortedProjects}
            statsMap={statsMap}
            onSelectProject={onSelectProject}
            zoom={zoom}
            onZoomChange={z => updatePrefs({ zoom: z })}
            groupBy={groupBy}
            onGroupByChange={g => updatePrefs({ groupBy: g })}
          />
        )}

        {layout === 'cards' && filteredProjects.length > 0 && (
          <div style={{
            display: 'grid',
            gridTemplateColumns: 'repeat(auto-fill, minmax(300px, 1fr))',
            gap: 16,
          }}>
            {sortedProjects.map(project => (
              <ProjectCard
                key={project.id}
                project={project}
                stats={statsMap?.get(project.id)}
                statsLoading={loading}
                onClick={() => onSelectProject(project)}
              />
            ))}
          </div>
        )}
      </div>

      <style>{`
        @keyframes pulse {
          0%, 100% { opacity: 1; }
          50% { opacity: 0.5; }
        }
        ${SHARED_VIEW_CSS}
      `}</style>
    </div>
  );
};
