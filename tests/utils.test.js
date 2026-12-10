'use strict';
const { build } = require('./setup');
const test = require('node:test');
const assert = require('node:assert/strict');
const { project, task, day } = require('./helpers');
const D = require(build + '/utils/dateUtils');
const H = require(build + '/utils/healthUtils');
const { formatString } = require(build + '/components/localeUtils');

test('toDateOnly: plain dates pass through; SharePoint instants map to the intended calendar day', () => {
  assert.equal(D.toDateOnly('2026-03-04'), '2026-03-04');
  assert.equal(D.toDateOnly('2026-03-04T10:00:00Z'), '2026-03-04');
  assert.equal(D.toDateOnly('2026-03-04T00:00:00Z'), '2026-03-04');
  assert.equal(D.toDateOnly('2026-03-04T13:00:00Z'), '2026-03-05');   // legacy local-midnight writers
  assert.equal(D.toDateOnly('2026-12-31T23:00:00Z'), '2027-01-01');
  assert.equal(D.toDateOnly(''), '');
  assert.equal(D.toDateOnly(null), '');
  assert.equal(D.toDateOnly('not a date'), '');
});

test('parseDateOnly / formatDateOnly / dateToDateOnlyString', () => {
  assert.deepEqual(D.parseDateOnly('2026-03-04'), new Date(2026, 2, 4));
  assert.equal(D.parseDateOnly('garbage'), null);
  assert.equal(D.parseDateOnly(''), null);
  assert.equal(D.formatDateOnly('2026-03-04', 'MMM d, yyyy'), 'Mar 4, 2026');
  assert.equal(D.formatDateOnly('', 'MMM d, yyyy'), '—');
  assert.equal(D.formatDateOnly('', 'MMM d, yyyy', 'n/a'), 'n/a');
  assert.equal(D.dateToDateOnlyString(new Date(2026, 0, 9)), '2026-01-09');
  const t = D.todayLocalMidnight();
  assert.deepEqual([t.getHours(), t.getMinutes(), t.getSeconds()], [0, 0, 0]);
});

test('computeTaskHealth', () => {
  const today = day('2026-06-15');
  const h = o => H.computeTaskHealth(task(o), today);
  assert.equal(h({ status: 'Completed', dueDate: '2020-01-01' }), 'complete');
  assert.equal(h({ status: 'Cancelled', dueDate: '2020-01-01' }), 'complete');
  assert.equal(h({ dueDate: '2026-06-14' }), 'overdue');
  assert.equal(h({ dueDate: '2026-06-15' }), 'on-track');                                  // due today is not overdue
  assert.equal(h({ startDate: '2026-06-01', dueDate: '2026-06-30' }), 'at-risk');          // should have started
  assert.equal(h({ status: 'In Progress', startDate: '2026-06-01', dueDate: '2026-06-29', percentComplete: 0 }), 'at-risk');   // well behind
  assert.equal(h({ status: 'In Progress', startDate: '2026-06-01', dueDate: '2026-06-29', percentComplete: 60 }), 'on-track');
  assert.equal(h({ startDate: '2026-07-01', dueDate: '2026-07-30' }), 'on-track');
});

test('computeProjectHealth rolls task health up by priority', () => {
  const today = day('2026-06-15');
  const p = project();
  assert.equal(H.computeProjectHealth([], p, today), 'on-track');
  assert.equal(H.computeProjectHealth([task({ status: 'Completed' })], p, today), 'complete');
  assert.equal(H.computeProjectHealth([task({ dueDate: '2026-06-01', priority: 'High' })], p, today), 'overdue');
  assert.equal(H.computeProjectHealth([task({ dueDate: '2026-06-01', priority: 'Low' })], p, today), 'at-risk');
  assert.equal(H.computeProjectHealth([task({ dueDate: '2026-07-01' })], p, today), 'on-track');
});

test('formatString replaces known tokens and leaves unknown ones alone', () => {
  assert.equal(formatString('{a} and {b}', { a: 1, b: 'x' }), '1 and x');
  assert.equal(formatString('{a} {missing}', { a: 'ok' }), 'ok {missing}');
  assert.equal(formatString('{n} items', { n: 0 }), '0 items');
});

test('date format setting: every style, with and without the year, plus fallbacks', () => {
  const df = require(build + '/utils/dateFormat');
  const du = require(build + '/utils/dateUtils');
  const d = new Date(2026, 0, 5);
  const want = {
    'mdy-text': ['Jan 5, 2026', 'Jan 5'],
    'dmy-text': ['5 Jan 2026', '5 Jan'],
    mdy: ['01/05/2026', '01/05'],
    dmy: ['05/01/2026', '05/01'],
    ymd: ['2026-01-05', '01-05'],
  };
  try {
    Object.keys(want).forEach(k => {
      df.setDateFormat(k);
      assert.equal(df.getDateFormat(), k);
      assert.equal(df.formatFullDate(d), want[k][0], k + ' full');
      assert.equal(df.formatShortDate(d), want[k][1], k + ' short');
      assert.equal(du.formatDisplayDate('2026-01-05'), want[k][0]);
      assert.equal(du.formatDisplayDayMonth('2026-01-05'), want[k][1]);
    });
    assert.equal(du.formatDisplayDate(null), '—');
    assert.equal(du.formatDisplayDate('', ''), '');
    df.setDateFormat('bogus');                       // unknown values fall back to the historical style
    assert.equal(df.getDateFormat(), 'mdy-text');
    df.setDateFormat('site');                        // Intl in the page language: just check it carries the day and year
    assert.match(df.formatFullDate(d), /2026/);
    assert.match(df.formatShortDate(d), /5/);
    assert.equal(df.normalizeDateFormat(undefined), 'mdy-text');
  } finally {
    df.setDateFormat('mdy-text');
  }
});

test('spreadsheet exports keep MM/dd/yyyy under the default style and follow any other chosen style', () => {
  const df = require(build + '/utils/dateFormat');
  const du = require(build + '/utils/dateUtils');
  try {
    df.setDateFormat('mdy-text');
    assert.equal(du.formatDataDateOnly('2026-01-05'), '01/05/2026');
    df.setDateFormat('dmy');
    assert.equal(du.formatDataDateOnly('2026-01-05'), '05/01/2026');
    assert.equal(du.formatDataDateOnly(null), '');
  } finally { df.setDateFormat('mdy-text'); }
});
