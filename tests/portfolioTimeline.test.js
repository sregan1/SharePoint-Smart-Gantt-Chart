'use strict';
const { build } = require('./setup');
const test = require('node:test');
const assert = require('node:assert/strict');
const { project, stats, day } = require('./helpers');
const T = require(build + '/utils/portfolioTimeline');

const TODAY = day('2026-12-09');
const near = (a, b, eps = 1e-9) => assert.ok(Math.abs(a - b) < eps, `${a} !== ${b}`);
const rowsFor = (projects, map) => T.buildTimelineRows(projects, new Map(map), TODAY);

test('buildTimelineRows: stats dates win, project dates are the fallback', () => {
  const [a, b] = rowsFor(
    [project({ id: 1, startDate: '2026-01-01', dueDate: '2026-12-31' }), project({ id: 2, startDate: '2026-05-01', dueDate: '2026-06-01' })],
    [[1, stats({ earliestStart: '2026-03-01', latestDue: '2026-04-01' })]],
  );
  assert.deepEqual([a.start, a.end], [day('2026-03-01'), day('2026-04-01')]);
  assert.deepEqual([b.start, b.end], [day('2026-05-01'), day('2026-06-01')]);
});

test('buildTimelineRows: one-sided dates become a single day; swapped dates are corrected', () => {
  const [onlyStart, onlyEnd, swapped, none] = rowsFor([
    project({ id: 1, startDate: '2026-03-03' }),
    project({ id: 2, dueDate: '2026-03-09' }),
    project({ id: 3, startDate: '2026-04-10', dueDate: '2026-04-01' }),
    project({ id: 4 }),
  ], []);
  assert.deepEqual([onlyStart.start, onlyStart.end], [day('2026-03-03'), day('2026-03-03')]);
  assert.deepEqual([onlyEnd.start, onlyEnd.end], [day('2026-03-09'), day('2026-03-09')]);
  assert.deepEqual([swapped.start, swapped.end], [day('2026-04-01'), day('2026-04-10')]);
  assert.equal(none.start, null);
  assert.equal(none.end, null);
});

test('buildTimelineRows: planned dates appear only when they differ from the task span', () => {
  const rows = rowsFor([
    project({ id: 1, startDate: '2026-03-01', dueDate: '2026-04-01' }),   // same as span
    project({ id: 2, startDate: '2026-02-20', dueDate: '2026-03-31' }),   // differs
    project({ id: 3, startDate: '2026-02-20' }),                          // only one planned date
  ], [
    [1, stats({ earliestStart: '2026-03-01', latestDue: '2026-04-01' })],
    [2, stats({ earliestStart: '2026-03-01', latestDue: '2026-04-01' })],
    [3, stats({ earliestStart: '2026-03-01', latestDue: '2026-04-01' })],
  ]);
  assert.equal(rows[0].plannedStart, null);
  assert.deepEqual([rows[1].plannedStart, rows[1].plannedEnd], [day('2026-02-20'), day('2026-03-31')]);
  assert.equal(rows[2].plannedStart, null);
  assert.equal(rows[2].plannedEnd, null);
});

test('buildTimelineRows: failed stats are flagged and contribute no milestones', () => {
  const [row] = rowsFor([project({ startDate: '2026-03-01', dueDate: '2026-04-01' })],
    [[1, stats({ statsError: true, milestones: [{ title: 'M', date: '2026-03-05', done: false }] })]]);
  assert.equal(row.failed, true);
  assert.equal(row.milestones.length, 0);
  assert.equal(row.milestoneCount, 0);
});

test('buildTimelineRows: milestones are sorted, clustered by day, and flagged overdue/done/next', () => {
  const [row] = rowsFor([project({ startDate: '2026-10-01', dueDate: '2027-01-31' })], [[1, stats({
    earliestStart: '2026-10-01', latestDue: '2027-01-31',
    milestones: [
      { title: 'B', date: '2026-12-20', done: false },
      { title: 'A', date: '2026-12-01', done: false },
      { title: 'C', date: '2026-12-20', done: true },
      { title: 'D', date: '2026-11-01', done: true },
    ],
  })]]);
  assert.equal(row.milestoneCount, 4);
  assert.equal(row.milestones.length, 3);
  const [d, a, bc] = row.milestones;
  assert.deepEqual([d.items[0].title, d.done, d.overdue], ['D', true, false]);
  assert.deepEqual([a.items[0].title, a.done, a.overdue], ['A', false, true]);   // open and in the past
  assert.deepEqual(bc.items.map(m => m.title).sort(), ['B', 'C']);
  assert.equal(bc.done, false);      // not every milestone that day is done
  assert.equal(bc.overdue, false);   // future
  assert.equal(row.overdueMilestoneCount, 1);
  assert.equal(row.nextMilestone.title, 'B');
});

test('buildTimelineRows: nextMilestone is null when nothing is upcoming', () => {
  const [row] = rowsFor([project({ startDate: '2026-10-01', dueDate: '2026-12-31' })], [[1, stats({
    earliestStart: '2026-10-01', latestDue: '2026-12-31',
    milestones: [{ title: 'Done', date: '2026-12-20', done: true }, { title: 'Late', date: '2026-11-20', done: false }],
  })]]);
  assert.equal(row.nextMilestone, null);
});

test('computeAxis: snaps to month boundaries and lays out month offsets', () => {
  const rows = rowsFor([project({ startDate: '2026-02-15', dueDate: '2026-04-10' })], []);
  const axis = T.computeAxis(rows);
  assert.deepEqual([axis.first, axis.last], [day('2026-02-01'), day('2026-05-01')]);
  assert.equal(axis.total, 89);
  assert.equal(axis.months.length, 3);
  near(axis.months[0].offset, 0);
  near(axis.months[1].offset, (28 / 89) * 100);
  near(axis.months[2].offset, (59 / 89) * 100);
});

test('computeAxis: milestones and planned dates widen the axis', () => {
  const rows = rowsFor([project({ startDate: '2026-02-15', dueDate: '2026-06-30' })], [[1, stats({
    earliestStart: '2026-03-01', latestDue: '2026-04-10',
    milestones: [{ title: 'Late', date: '2026-07-04', done: false }],
  })]]);
  const axis = T.computeAxis(rows);
  assert.deepEqual(axis.first, day('2026-02-01'));   // planned start
  assert.deepEqual(axis.last, day('2026-08-01'));    // milestone in July
});

test('computeAxis: null when nothing has a date', () => {
  assert.equal(T.computeAxis([]), null);
  assert.equal(T.computeAxis(rowsFor([project()], [])), null);
});

test('axisPercent: clamps outside the axis and supports day offsets', () => {
  const axis = T.computeAxis(rowsFor([project({ startDate: '2026-02-15', dueDate: '2026-04-10' })], []));
  assert.equal(T.axisPercent(axis, day('2025-01-01')), 0);
  assert.equal(T.axisPercent(axis, day('2027-01-01')), 100);
  near(T.axisPercent(axis, day('2026-03-01')), (28 / 89) * 100);
  near(T.axisPercent(axis, day('2026-03-01'), 1), (29 / 89) * 100);
});

test('monthLabelStep: thins labels as the range grows or the zoom tightens', () => {
  assert.equal(T.monthLabelStep(12, 'fit'), 1);
  assert.equal(T.monthLabelStep(13, 'fit'), 3);
  assert.equal(T.monthLabelStep(25, 'fit'), 6);
  assert.equal(T.monthLabelStep(60, 'months'), 1);
  assert.equal(T.monthLabelStep(60, 'quarters'), 2);
});

test('planMonthLabels: the year shows on the first label and whenever it changes, even if January is skipped', () => {
  const months = [];
  for (let i = 0; i < 14; i++) months.push({ date: new Date(2026, 1 + i, 1), offset: i });   // Feb 2026 .. Mar 2027
  const plan = T.planMonthLabels(months, 3);
  assert.deepEqual(plan.map((k, i) => (k === 'none' ? null : i)).filter(i => i !== null), [0, 3, 6, 9, 12]);
  assert.equal(plan[0], 'monthYear');   // Feb 2026
  assert.equal(plan[3], 'month');       // May
  assert.equal(plan[9], 'month');       // Nov
  assert.equal(plan[12], 'monthYear');  // Feb 2027 — January was skipped but the year still changed
});

test('planMonthLabels: step 1 marks the January rollover', () => {
  const months = [10, 11, 12, 13].map((m, i) => ({ date: new Date(2026, m, 1), offset: i }));
  assert.deepEqual(T.planMonthLabels(months, 1), ['monthYear', 'month', 'monthYear', 'month']);
});

const groupFixture = () => rowsFor([
  project({ id: 1, title: 'a', status: 'Planning', projectManager: 'Zed' }),
  project({ id: 2, title: 'b', status: 'Active', projectManager: 'Amy' }),
  project({ id: 3, title: 'c', status: 'Active', projectManager: '' }),
  project({ id: 4, title: 'd', status: 'Completed', projectManager: 'Amy ' }),
], [
  [1, stats({ health: 'on-track' })],
  [2, stats({ health: 'overdue' })],
  [3, stats({ statsError: true })],
  [4, stats({ health: 'complete' })],
]);

test('groupTimelineRows: none keeps one group with every row', () => {
  const rows = groupFixture();
  const groups = T.groupTimelineRows(rows, 'none');
  assert.equal(groups.length, 1);
  assert.deepEqual(groups[0].rows.map(r => r.project.id), [1, 2, 3, 4]);
});

test('groupTimelineRows: status follows lifecycle order and keeps incoming order inside a group', () => {
  const groups = T.groupTimelineRows(groupFixture(), 'status');
  assert.deepEqual(groups.map(g => g.key), ['Planning', 'Active', 'Completed']);
  assert.deepEqual(groups[1].rows.map(r => r.project.id), [2, 3]);
});

test('groupTimelineRows: health orders worst first with unavailable stats last', () => {
  const groups = T.groupTimelineRows(groupFixture(), 'health');
  assert.deepEqual(groups.map(g => g.key), ['overdue', 'on-track', 'complete', 'unknown']);
});

test('groupTimelineRows: managers are alphabetical (trimmed) with unassigned last', () => {
  const groups = T.groupTimelineRows(groupFixture(), 'manager');
  assert.deepEqual(groups.map(g => g.key), ['Amy', 'Zed', '']);
  assert.deepEqual(groups[0].rows.map(r => r.project.id), [2, 4]);
});

test('matchesHealthFilter', () => {
  const ok = h => stats({ health: h });
  assert.equal(T.matchesHealthFilter('all', undefined), true);
  assert.equal(T.matchesHealthFilter('all', stats({ statsError: true })), true);
  assert.equal(T.matchesHealthFilter('attention', ok('at-risk')), true);
  assert.equal(T.matchesHealthFilter('attention', ok('overdue')), true);
  assert.equal(T.matchesHealthFilter('attention', ok('on-track')), false);
  assert.equal(T.matchesHealthFilter('attention', ok('complete')), false);
  assert.equal(T.matchesHealthFilter('complete', ok('complete')), true);
  assert.equal(T.matchesHealthFilter('on-track', ok('complete')), false);
  assert.equal(T.matchesHealthFilter('overdue', undefined), false);
  assert.equal(T.matchesHealthFilter('overdue', stats({ statsError: true, health: 'overdue' })), false);
});

test('layoutSlideRows: positions bars, progress, planned outline and milestones on the track', () => {
  const rows = rowsFor([
    project({ id: 1, startDate: '2026-02-20', dueDate: '2026-03-31' }),
    project({ id: 2, startDate: '2026-02-01', dueDate: '2026-04-30' }),
  ], [
    [1, stats({ overallPct: 50, earliestStart: '2026-03-01', latestDue: '2026-03-10', milestones: [{ title: 'M', date: '2026-03-05', done: false }] })],
    [2, stats({ statsError: true })],
  ]);
  const axis = T.computeAxis(rows);   // Feb 1 .. May 1 = 89 days
  const geo = { trackX: 3.5, trackW: 8.9, firstRowY: 1.45, rowH: 0.4 };      // 0.1 inch per day
  const [r1, r2] = T.layoutSlideRows(rows, axis, geo);

  near(r1.y, 1.45);
  near(r2.y, 1.85);
  near(r1.bar.x, 3.5 + 2.8);                 // Mar 1 is 28 days in
  near(r1.bar.w, 1.0);                       // through the end of Mar 10 (10 days)
  near(r1.bar.progressW, 0.5);
  near(r1.planned.x, 3.5 + 1.9);             // Feb 20
  near(r1.planned.w, 4.0);                   // through the end of Mar 31 (40 days)
  assert.equal(r1.markers.length, 1);
  near(r1.markers[0].x, 3.5 + 3.25);         // middle of Mar 5

  assert.equal(r2.bar, null);                // failed stats: no bar, no markers
  assert.equal(r2.planned, null);
  assert.equal(r2.markers.length, 0);
});

test('layoutSlideRows: a one-day bar never collapses below the minimum width', () => {
  const rows = rowsFor([project({ startDate: '2026-03-01', dueDate: '2026-03-01' })], []);
  const axis = T.computeAxis(rows);
  const [r] = T.layoutSlideRows(rows, axis, { trackX: 0, trackW: 31, firstRowY: 0, rowH: 1 }, 0.5);
  near(r.bar.w, 1);                          // 1 inch per day beats the 0.5 minimum
  const [tiny] = T.layoutSlideRows(rows, axis, { trackX: 0, trackW: 3.1, firstRowY: 0, rowH: 1 }, 0.5);
  near(tiny.bar.w, 0.5);                     // 0.1 inch per day is clamped up
});

test('normalizeColor accepts #rgb and #rrggbb and rejects everything else', () => {
  const { normalizeColor, colorWithAlpha } = require(build + '/utils/portfolioTimeline');
  assert.equal(normalizeColor('#abc'), '#AABBCC');
  assert.equal(normalizeColor('#12ab34'), '#12AB34');
  ['red', 'rgb(1,2,3)', '#12', '#12345', '', null, undefined].forEach(c => assert.equal(normalizeColor(c), '#0078D4'));
  assert.equal(normalizeColor('nope', '#000000'), '#000000');
  assert.equal(colorWithAlpha('#FF0000', 0.5), 'rgba(255, 0, 0, 0.5)');
  assert.equal(colorWithAlpha('garbage', 0.3), 'rgba(0, 120, 212, 0.3)');
});

test('weekTicks puts three ticks in each month; groupSpan spans dated rows only', () => {
  const m = require(build + '/utils/portfolioTimeline');
  const rows = m.buildTimelineRows(
    [project({ id: 1, title: 'A', startDate: '2026-01-10', dueDate: '2026-02-20' }), project({ id: 2, title: 'B' })],
    new Map([[1, stats({ earliestStart: '2026-01-10', latestDue: '2026-02-20' })], [2, stats()]]),
    new Date(2026, 0, 1));
  const axis = m.computeAxis(rows);
  const ticks = m.weekTicks(axis);
  assert.equal(ticks.length, axis.months.length * 3);
  assert.ok(ticks.every((t, i) => i === 0 || t.offset > ticks[i - 1].offset));
  const span = m.groupSpan(rows);
  assert.equal(span.start.getDate(), 10);
  assert.equal(span.end.getMonth(), 1);
  assert.equal(m.groupSpan([rows[1]]), null);
});
