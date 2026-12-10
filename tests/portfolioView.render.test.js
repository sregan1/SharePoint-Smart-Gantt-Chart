'use strict';
// Runs in its own process (node --test isolates files), so this fake `window`
// only affects this file. It feeds the view its remembered per-viewer prefs.
let prefs = {};
global.window = { localStorage: { getItem: () => JSON.stringify(prefs), setItem: () => undefined } };

const { build, strings } = require('./setup');
const test = require('node:test');
const assert = require('node:assert/strict');
const React = require('react');
const { renderToStaticMarkup } = require('react-dom/server');
const { project, stats, iso } = require('./helpers');
const { PortfolioView } = require(build + '/components/views/PortfolioView');

const count = (html, needle) => html.split(needle).length - 1;

const projects = [
  project({ id: 1, title: 'Gamma', startDate: iso(30), dueDate: iso(90) }),
  project({ id: 2, title: 'Alpha', startDate: iso(-30), dueDate: iso(30) }),
  project({ id: 3, title: 'Beta', startDate: iso(-90), dueDate: iso(-30) }),
];
const statsMap = new Map([
  [1, stats({ health: 'on-track', earliestStart: iso(30), latestDue: iso(90) })],
  [2, stats({ health: 'at-risk', earliestStart: iso(-30), latestDue: iso(30) })],
  [3, stats({ health: 'overdue', earliestStart: iso(-90), latestDue: iso(-30) })],
]);

function render(p, props = {}) {
  prefs = p;
  return renderToStaticMarkup(React.createElement(PortfolioView, {
    projects, statsMap, loading: false, onSelectProject: () => undefined, onAddProject: () => undefined, onRefresh: () => undefined, ...props,
  }));
}

test('cards layout is the default and shows every project', () => {
  const html = render({});
  assert.equal(count(html, 'sgCard sgFocusable'), 3);
  assert.doesNotMatch(html, new RegExp(`>${strings.Portfolio_Timeline_ProjectColumn}<`));
  assert.match(html, /3 Projects/);
});

test('timeline layout renders the timeline instead of cards', () => {
  const html = render({ layout: 'timeline' });
  assert.match(html, new RegExp(`>${strings.Portfolio_Timeline_ProjectColumn}<`));
  assert.equal(count(html, 'class="sgPtName"'), 3);
  assert.match(html, /aria-pressed="true"[^>]*>Timeline</);
});

test('sorting by start date orders the rows earliest first', () => {
  const html = render({ layout: 'timeline', sortKey: 'start' });
  assert.ok(html.indexOf('Beta') < html.indexOf('Alpha') && html.indexOf('Alpha') < html.indexOf('Gamma'));
});

test('health filter "needs attention" keeps only at-risk and overdue projects', () => {
  const html = render({ layout: 'timeline', health: 'attention' });
  assert.match(html, /2 of 3 Projects/);
  assert.doesNotMatch(html, /Gamma/);
  assert.match(html, /Alpha/);
  assert.match(html, /Beta/);
});

test('a specific health filter applies to the cards too', () => {
  const html = render({ health: 'overdue' });
  assert.match(html, /1 of 3 Projects/);
  assert.equal(count(html, 'sgCard sgFocusable'), 1);
});

test('filters that match nothing offer to clear them', () => {
  const html = render({ health: 'complete' });
  assert.match(html, new RegExp(strings.View_Portfolio_NoMatches));
  assert.match(html, new RegExp(strings.View_Portfolio_ClearFilters));
});

test('while the first stats load is running the timeline shows the spinner, not "No dates" rows', () => {
  const html = render({ layout: 'timeline' }, { loading: true, statsMap: null });
  assert.match(html, new RegExp(strings.Portfolio_LoadingStats));
  assert.equal(count(html, 'class="sgPtName"'), 0);
  assert.doesNotMatch(html, new RegExp(strings.Portfolio_Timeline_NoDates));
});

test('invalid remembered prefs fall back to safe defaults', () => {
  const html = render({ layout: 'bogus', zoom: 'bogus', groupBy: 'bogus', health: 'bogus', sortKey: 'bogus' });
  assert.equal(count(html, 'sgCard sgFocusable'), 3);   // cards, nothing filtered
});

// Importing the Fluent UI barrel (for its Spinner) leaves a timer running that
// would keep this process alive after the tests finish; end it explicitly.
test.after(() => { setTimeout(() => process.exit(process.exitCode || 0), 100); });

test('sort is a dropdown listing every option, with the current one selected', () => {
  const html = render({ sortKey: 'start' });
  assert.match(html, /<option selected="" value="start">Start date<\/option>/);
  ['name', 'health', 'status', 'completion'].forEach(k => assert.match(html, new RegExp('<option[^>]*value="' + k + '"')));
});

test('page owner default layout applies until the viewer has picked one', () => {
  assert.match(render({}, { defaultLayout: 'timeline' }), new RegExp(`>${strings.Portfolio_Timeline_ProjectColumn}<`));   // no remembered choice: default wins
  assert.doesNotMatch(render({ layout: 'cards' }, { defaultLayout: 'timeline' }), new RegExp(`>${strings.Portfolio_Timeline_ProjectColumn}<`));   // remembered cards wins
  assert.match(render({ layout: 'timeline' }, { defaultLayout: 'cards' }), new RegExp(`>${strings.Portfolio_Timeline_ProjectColumn}<`));
  assert.doesNotMatch(render({}, {}), new RegExp(`>${strings.Portfolio_Timeline_ProjectColumn}<`));                          // built-in default stays cards
});
