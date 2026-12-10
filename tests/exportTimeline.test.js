'use strict';
const { build } = require('./setup');
const test = require('node:test');
const assert = require('node:assert/strict');
const PptxGenJS = require('pptxgenjs');
const JSZip = require('jszip');
const { project, stats } = require('./helpers');
const { addPortfolioTimelineSlides } = require(build + '/services/ExportService');

async function slidesOf(pptx) {
  const buf = await pptx.write({ outputType: 'nodebuffer' });
  const zip = await JSZip.loadAsync(buf);
  const names = Object.keys(zip.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n));
  const xml = await Promise.all(names.map(n => zip.files[n].async('string')));
  return { count: names.length, xml: xml.join('\n') };
}

const dated = (n, extra = {}) => ({
  p: project({ id: n, title: `Project ${n}`, startDate: '2026-02-01', dueDate: '2026-08-30', ...extra }),
  s: stats({ earliestStart: '2026-02-01', latestDue: '2026-08-30', overallPct: 40, ...(extra.stats || {}) }),
});

test('no dated projects: no timeline slides are added', async () => {
  const pptx = new PptxGenJS();
  const n = addPortfolioTimelineSlides(pptx, [project({ id: 1 })], new Map([[1, stats()]]), '0078D4');
  assert.equal(n, 0);
  assert.equal((await slidesOf(pptx)).count, 0);
});

test('one slide per 12 projects, titled with a page count when paginated', async () => {
  const items = Array.from({ length: 13 }, (_, i) => dated(i + 1));
  const pptx = new PptxGenJS();
  const n = addPortfolioTimelineSlides(pptx, items.map(i => i.p), new Map(items.map(i => [i.p.id, i.s])), '0078D4');
  assert.equal(n, 2);
  const { count, xml } = await slidesOf(pptx);
  assert.equal(count, 2);
  assert.match(xml, /Project Timeline \(1\/2\)/);
  assert.match(xml, /Project Timeline \(2\/2\)/);
  assert.match(xml, /Project 13/);
});

test('a single slide carries the plain title, project names, milestones, and a legend', async () => {
  const a = dated(1, { stats: { milestones: [{ title: 'M', date: '2026-04-01', done: false }, { title: 'Late', date: '2026-03-01', done: false }] } });
  const pptx = new PptxGenJS();
  const n = addPortfolioTimelineSlides(pptx, [a.p], new Map([[1, a.s]]), '0078D4');
  assert.equal(n, 1);
  const { xml } = await slidesOf(pptx);
  assert.match(xml, /Project Timeline</);
  assert.doesNotMatch(xml, /Project Timeline \(/);
  assert.match(xml, /Project 1/);
  assert.match(xml, /prst="diamond"/);
  assert.match(xml, /Overdue milestone/);
  assert.match(xml, /Feb 2026/);               // month axis label with the year
});

test('failed stats and malformed colors do not break the export', async () => {
  const ok = dated(1, { color: 'not-a-color' });
  const broken = { p: project({ id: 2, title: 'Broken', startDate: '2026-03-01', dueDate: '2026-04-01' }), s: stats({ statsError: true }) };
  const pptx = new PptxGenJS();
  const n = addPortfolioTimelineSlides(pptx, [ok.p, broken.p], new Map([[1, ok.s], [2, broken.s]]), '0078D4');
  assert.equal(n, 1);
  assert.match((await slidesOf(pptx)).xml, /Broken/);
});

test('Gantt export (PNG, PDF, PowerPoint share it) draws right-angle dependency lines, not curves', () => {
  const { renderGanttSVG } = require(build + '/services/ExportService');
  const { DEFAULT_GANTT_SETTINGS } = require(build + '/models');
  const t = (id, start, due, extra = {}) => ({
    id, title: 'T' + id, startDate: start, dueDate: due, percentComplete: 0, status: 'Not Started', priority: 'Medium',
    isMilestone: false, dependencies: [], ...extra,
  });
  const tasks = [
    t(1, '2026-03-02', '2026-03-10'),
    t(2, '2026-03-12', '2026-03-20', { dependencies: [1] }),
    t(3, '2026-03-05', '2026-03-15', { dependencies: [1], dependencyLinks: { 1: { type: 'SS', lag: 0 } } }),
    t(4, '2026-03-22', '2026-03-22', { isMilestone: true, dependencies: [2] }),
  ];
  const svg = renderGanttSVG(project({ id: 1, title: 'P' }), tasks, { ...DEFAULT_GANTT_SETTINGS, showDependencies: true });
  const paths = (svg.match(/<path d="[^"]*"[^>]*marker-end/g) || []).map(p => p.match(/d="([^"]*)"/)[1]);
  assert.equal(paths.length, 3);                                  // one line per dependency, including into a milestone
  paths.forEach(d => assert.doesNotMatch(d, /[CcQqSs]/));         // no Bezier curves
  paths.forEach(d => assert.match(d, /^M[\d. ]+( [HV][\d. ]+| ?[HV][\d.]+)+$/));   // only horizontal/vertical segments
});

test('portfolio timeline SVG (PNG / PDF export): rows, bars, milestones, today line, grouping, and empty case', () => {
  const { renderPortfolioTimelineSVG } = require(build + '/services/ExportService');
  const { iso } = require('./helpers');
  const mk = (id, title, from, to, extra = {}) => ({
    p: project({ id, title, startDate: iso(from), dueDate: iso(to), status: 'Active', ...extra }),
    s: stats({ earliestStart: iso(from), latestDue: iso(to), ...(extra.stats || {}) }),
  });
  const a = mk(1, 'Alpha <&> Co', -30, 30, { stats: { milestones: [{ title: 'Missed', date: iso(-5), done: false }, { title: 'Beta', date: iso(20), done: false }, { title: 'Docs', date: iso(20), done: false }] } });
  const b = mk(2, 'Bravo', -10, 60, { color: 'not-a-color' });
  const none = { p: project({ id: 3, title: 'Undated' }), s: stats() };
  const map = new Map([[1, a.s], [2, b.s], [3, none.s]]);

  const svg = renderPortfolioTimelineSVG([a.p, b.p, none.p], map, 'none');
  assert.match(svg, /^<svg /);
  assert.match(svg, /Alpha &lt;&amp;&gt; Co/);                // titles are escaped
  assert.doesNotMatch(svg, /not-a-color/);                    // bad colors never reach the markup
  assert.match(svg, />!<\/text>/);                            // overdue marker glyph
  assert.match(svg, /stroke="#8A3FBF"/);                      // today line
  assert.match(svg, /No dates/);
  assert.equal((svg.match(/<polygon/g) || []).length, 2 + 3);  // 2 marker clusters (same-day pair merges) + 3 legend diamonds
  assert.match(svg, />2<\/text>/);                                // ...with a count badge

  const grouped = renderPortfolioTimelineSVG([a.p, b.p], new Map([[1, a.s], [2, b.s]]), 'status');
  assert.match(grouped, /Active \(2\)/);

  assert.equal(renderPortfolioTimelineSVG([none.p], new Map([[3, none.s]]), 'none'), null);   // nothing dated: no image
});
