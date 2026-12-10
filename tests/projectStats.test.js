'use strict';
const { build } = require('./setup');
const test = require('node:test');
const assert = require('node:assert/strict');
const { project, task, day } = require('./helpers');
const { buildProjectTaskStats, emptyProjectStats } = require(build + '/utils/projectStats');

const TODAY = day('2026-06-15');
const P = project({ startDate: '2026-01-01', dueDate: '2026-12-31' });

test('no tasks: empty stats carrying the project dates', () => {
  const s = buildProjectTaskStats(P, [], TODAY);
  assert.deepEqual(s, emptyProjectStats(P));
  assert.equal(s.totalTasks, 0);
  assert.equal(s.earliestStart, '2026-01-01');
  assert.equal(s.latestDue, '2026-12-31');
  assert.equal(s.health, 'on-track');
});

test('counts, average progress, and health', () => {
  const s = buildProjectTaskStats(P, [
    task({ status: 'Completed', percentComplete: 100, startDate: '2026-02-01', dueDate: '2026-03-01' }),
    task({ status: 'In Progress', percentComplete: 50, startDate: '2026-06-01', dueDate: '2026-06-30', priority: 'High' }),
    task({ status: 'Not Started', percentComplete: 0, startDate: '2026-05-01', dueDate: '2026-06-01' }),   // overdue
  ], TODAY);
  assert.equal(s.totalTasks, 3);
  assert.equal(s.overallPct, 50);
  assert.equal(s.completedCount, 1);
  assert.equal(s.inProgressCount, 1);
  assert.equal(s.overdueCount, 1);
  assert.equal(s.health, 'at-risk');   // an overdue task that is not Critical/High
});

test('date range spans tasks, and a task with a single date still counts', () => {
  const s = buildProjectTaskStats(P, [
    task({ startDate: '2026-02-01', dueDate: '2026-03-01' }),
    task({ dueDate: '2026-01-05' }),       // due date only, before the first start
    task({ startDate: '2026-09-09' }),     // start date only, after the last due
  ], TODAY);
  assert.equal(s.earliestStart, '2026-01-05');
  assert.equal(s.latestDue, '2026-09-09');
});

test('falls back to the project dates when no task has a date', () => {
  const s = buildProjectTaskStats(P, [task(), task()], TODAY);
  assert.equal(s.earliestStart, '2026-01-01');
  assert.equal(s.latestDue, '2026-12-31');
});

test('milestones: canceled and undated ones are left out of the list but counted', () => {
  const s = buildProjectTaskStats(P, [
    task({ isMilestone: true, title: 'Gone', status: 'Cancelled', dueDate: '2026-07-01' }),
    task({ isMilestone: true, title: 'Undated' }),
    task({ isMilestone: true, title: 'Ship', dueDate: '2026-08-01' }),
  ], TODAY);
  assert.equal(s.milestoneCount, 3);
  assert.deepEqual(s.milestones.map(m => m.title), ['Ship']);
});

test('milestones: done means Completed or 100%; date falls back to start; sorted by date', () => {
  const s = buildProjectTaskStats(P, [
    task({ isMilestone: true, title: 'Late', dueDate: '2026-09-01' }),
    task({ isMilestone: true, title: 'Full', dueDate: '2026-07-01', percentComplete: 100, status: 'In Progress' }),
    task({ isMilestone: true, title: 'Flagged', startDate: '2026-06-01', status: 'Completed' }),
  ], TODAY);
  assert.deepEqual(s.milestones, [
    { title: 'Flagged', date: '2026-06-01', done: true },
    { title: 'Full', date: '2026-07-01', done: true },
    { title: 'Late', date: '2026-09-01', done: false },
  ]);
});
