'use strict';
const { build, strings } = require('./setup');
const test = require('node:test');
const assert = require('node:assert/strict');
const React = require('react');
const { renderToStaticMarkup } = require('react-dom/server');
const { project, stats, iso } = require('./helpers');
const { PortfolioTimeline } = require(build + '/components/views/PortfolioTimeline');

const count = (html, needle) => html.split(needle).length - 1;

function render(projects, statsEntries, overrides = {}) {
  return renderToStaticMarkup(React.createElement(PortfolioTimeline, {
    projects,
    statsMap: new Map(statsEntries),
    onSelectProject: () => undefined,
    zoom: 'fit',
    onZoomChange: () => undefined,
    groupBy: 'none',
    onGroupByChange: () => undefined,
    ...overrides,
  }));
}

// Dates relative to "now" so the today line is predictable.
const span = (id, title, from, to, extra = {}) => ({
  p: project({ id, title, startDate: iso(from), dueDate: iso(to), ...extra }),
  s: stats({ earliestStart: iso(from), latestDue: iso(to), ...(extra.stats || {}) }),
});

test('one clickable row per project, with titles, progress, and a pinned header', () => {
  const a = span(1, 'Alpha', -30, 30);
  const b = span(2, 'Bravo', -10, 60);
  const html = render([a.p, b.p], [[1, a.s], [2, b.s]]);
  assert.equal(count(html, 'class="sgPtName"'), 2);
  assert.match(html, /Alpha/);
  assert.match(html, /Bravo/);
  assert.match(html, /position:sticky;top:0/);       // header stays pinned inside the scroll area
  assert.match(html, /overflow:auto/);               // the timeline owns its own scrolling
  assert.match(html, /width:50%/);                   // 50% progress fill
});

test('today line is drawn when today is in range, and explained when it is not', () => {
  const inRange = span(1, 'Now', -30, 30);
  assert.equal(count(render([inRange.p], [[1, inRange.s]]), 'border-inline-start:2px solid #8A3FBF'), 2);   // line + legend

  const past = span(2, 'Old', -400, -300);
  const html = render([past.p], [[2, past.s]]);
  assert.equal(count(html, 'border-inline-start:2px solid #8A3FBF'), 1);   // legend only
  assert.match(html, /is outside the displayed range/);
});

test('rows without dates say so, and failed stats never look like a healthy 0% bar', () => {
  const dated = span(1, 'Dated', -5, 5);
  const noDates = { p: project({ id: 2, title: 'Undated' }), s: stats() };
  const failed = { p: project({ id: 3, title: 'Broken', startDate: iso(-5), dueDate: iso(5) }), s: stats({ statsError: true }) };
  const html = render([dated.p, noDates.p, failed.p], [[1, dated.s], [2, noDates.s], [3, failed.s]]);
  assert.match(html, new RegExp(strings.Portfolio_Timeline_NoDates));
  assert.match(html, new RegExp(strings.Portfolio_Timeline_NoStats));
  // Only the dated, healthy project gets a bar (its row tooltip names the project).
  assert.equal(count(html, 'Dated: '), 1);
  assert.equal(count(html, 'Broken: '), 0);
});

test('nothing dated at all renders just the empty notice', () => {
  const html = render([project({ id: 1, title: 'X' })], [[1, stats()]]);
  assert.match(html, new RegExp(strings.Portfolio_Timeline_NoDates));
  assert.equal(count(html, 'class="sgPtName"'), 0);
});

test('milestones: tooltip text, overdue wording, same-day count badge, accessible summary', () => {
  const p = span(1, 'MS', -30, 60, { stats: { milestones: [
    { title: 'Kickoff', date: iso(-20), done: true },
    { title: 'Missed', date: iso(-5), done: false },
    { title: 'Beta', date: iso(20), done: false },
    { title: 'Docs', date: iso(20), done: false },
  ] } });
  const html = render([p.p], [[1, p.s]]);
  assert.match(html, /Kickoff — /);
  assert.match(html, /Missed — [^"]*\(overdue\)/);
  assert.match(html, /Beta — [^"]*; Docs — /);        // same day: one marker, both titles
  assert.match(html, />2<\/span>/);                                              // ...with a count badge
  assert.match(html, /Milestones: 4\./);
  assert.match(html, /1 overdue\./);
  assert.match(html, /Next: Beta, /);
  assert.equal(count(html, 'transform:rotate(45deg)'), 3 + 3);                  // 3 markers + 3 legend diamonds
});

test('planned dates render as a dashed outline only when they differ from the task span', () => {
  const same = span(1, 'Same', -10, 10);
  const moved = { p: project({ id: 2, title: 'Moved', startDate: iso(-30), dueDate: iso(40) }), s: stats({ earliestStart: iso(-10), latestDue: iso(10) }) };
  assert.equal(count(render([same.p], [[1, same.s]]), '2px dashed #0078D4'), 0);
  assert.equal(count(render([moved.p], [[2, moved.s]]), '2px dashed #0078D4'), 1);
});

test('grouping adds a collapsible header per group with its count', () => {
  const a = span(1, 'A', -5, 5, { status: 'Active' });
  const b = span(2, 'B', -5, 5, { status: 'Active' });
  const c = span(3, 'C', -5, 5, { status: 'Planning' });
  const html = render([a.p, b.p, c.p], [[1, a.s], [2, b.s], [3, c.s]], { groupBy: 'status' });
  assert.match(html, /Planning \(1\)/);
  assert.match(html, /Active \(2\)/);
  assert.ok(html.indexOf('Planning (1)') < html.indexOf('Active (2)'));   // lifecycle order
  assert.equal(count(html, 'aria-expanded="true"'), 2);
  assert.equal(count(html, 'class="sgPtName"'), 3);
});

test('manager grouping names the unassigned bucket', () => {
  const a = span(1, 'A', -5, 5, { projectManager: 'Amy' });
  const b = span(2, 'B', -5, 5);
  const html = render([a.p, b.p], [[1, a.s], [2, b.s]], { groupBy: 'manager' });
  assert.match(html, /Amy \(1\)/);
  assert.match(html, new RegExp(`${strings.Portfolio_Timeline_GroupUnassigned} \\(1\\)`));
});

test('fixed zoom widens the chart to months x pixels; fit does not set a width', () => {
  const p = { p: project({ id: 1, title: 'Z', startDate: '2026-01-10', dueDate: '2026-03-20' }), s: stats({ earliestStart: '2026-01-10', latestDue: '2026-03-20' }) };
  assert.match(render([p.p], [[1, p.s]], { zoom: 'months' }), new RegExp(`width:${220 + 3 * 96}px`));
  assert.match(render([p.p], [[1, p.s]], { zoom: 'quarters' }), new RegExp(`width:${220 + 3 * 32}px`));
  assert.doesNotMatch(render([p.p], [[1, p.s]], { zoom: 'fit' }), new RegExp(`width:${220 + 3 * 96}px`));
});

test('controls: zoom buttons reflect the selected zoom and the group select lists every option', () => {
  const a = span(1, 'A', -5, 5);
  const html = render([a.p], [[1, a.s]], { zoom: 'quarters', groupBy: 'health' });
  assert.match(html, /aria-pressed="true"[^>]*>Quarters</);
  assert.match(html, /<option selected="" value="health">Health<\/option>/);
  ['none', 'status', 'health', 'manager'].forEach(v => assert.match(html, new RegExp(`<option[^>]*value="${v}"`)));
});

test('accessibility: markers are real buttons, never nested in another button, and the chart is a labeled region', () => {
  const p = span(1, 'A11y', -30, 60, { stats: { milestones: [{ title: 'Beta', date: iso(20), done: false }] } });
  const html = render([p.p], [[1, p.s]]);
  assert.equal(count(html, 'class="sgPtMarker"'), 1);
  assert.equal(count(html, 'class="sgPtName"'), 1);
  assert.match(html, /<button[^>]*class="sgPtMarker"[^>]*aria-label="Beta — [^"]*\. Click to open in the Gantt chart"/);
  assert.match(html, new RegExp(`role="region" aria-label="${strings.Portfolio_Timeline_RegionLabel}"`));
  // No <button> opens inside another <button>.
  assert.doesNotMatch(html, /<button(?:(?!<\/button>)[\s\S])*<button/);
  assert.match(html, /width:24px;height:24px/);   // 24px hit target
});

test('overdue markers are marked with a "!" glyph, not just a color', () => {
  const p = span(1, 'Late', -30, 60, { stats: { milestones: [{ title: 'Missed', date: iso(-5), done: false }] } });
  assert.match(render([p.p], [[1, p.s]]), />!<\/span>/);
  const ok = span(2, 'Fine', -30, 60, { stats: { milestones: [{ title: 'Later', date: iso(30), done: false }] } });
  // Only the legend carries a "!" when nothing is overdue.
  assert.equal(count(render([ok.p], [[2, ok.s]]), '>!</span>'), 1);
});

test('uses logical CSS properties so right-to-left pages mirror correctly', () => {
  const a = span(1, 'A', -5, 5);
  const html = render([a.p], [[1, a.s]]);
  assert.match(html, /inset-inline-start/);
  assert.match(html, /border-inline-start/);
  assert.doesNotMatch(html, /[;"{ ]left:/);
  assert.doesNotMatch(html, /border-left:/);
});

test('a project color that is not valid hex falls back instead of producing broken CSS', () => {
  const a = span(1, 'Odd', -5, 5, { color: 'tomato' });
  const html = render([a.p], [[1, a.s]]);
  assert.doesNotMatch(html, /tomato/);
  assert.match(html, /rgba\(0, 120, 212, 0\.3\)/);
});

test('Today button explains itself when disabled; collapse/expand all appear only when grouped', () => {
  const past = span(1, 'Old', -400, -300);
  const html = render([past.p], [[1, past.s]]);
  assert.match(html, /aria-disabled="true"[^>]*title="Today \([^"]*\) is outside the displayed range\./);
  assert.equal(count(html, strings.Portfolio_Timeline_CollapseAll), 0);
  const grouped = render([past.p], [[1, past.s]], { groupBy: 'status' });
  assert.equal(count(grouped, `>${strings.Portfolio_Timeline_CollapseAll}<`), 1);
  assert.equal(count(grouped, `>${strings.Portfolio_Timeline_ExpandAll}<`), 1);
});

test('Months zoom adds week ticks; group headers show the group date span', () => {
  const p = { p: project({ id: 1, title: 'Z', startDate: '2026-01-10', dueDate: '2026-03-20', status: 'Active' }), s: stats({ earliestStart: '2026-01-10', latestDue: '2026-03-20' }) };
  assert.match(render([p.p], [[1, p.s]], { zoom: 'months' }), /1px dotted/);
  assert.doesNotMatch(render([p.p], [[1, p.s]], { zoom: 'fit' }), /1px dotted/);
  assert.match(render([p.p], [[1, p.s]], { groupBy: 'status' }), /Jan 2026 – Mar 2026/);
});
