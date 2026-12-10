'use strict';
const { addDays, format } = require('date-fns');

const iso = (offsetDays, base) => format(addDays(base || new Date(), offsetDays), 'yyyy-MM-dd');

const project = (o = {}) => ({
  id: 1, title: 'Project', listName: 'List1', description: '', color: '#0078D4',
  startDate: '', dueDate: '', status: 'Active', projectManager: '', projectManagerEmail: '', created: '', ...o,
});

const stats = (o = {}) => ({
  listName: 'List1', totalTasks: 1,
  byStatus: { 'Not Started': 0, 'In Progress': 0, 'Completed': 0, 'On Hold': 0, 'Cancelled': 0 },
  overallPct: 50, health: 'on-track', overdueCount: 0, atRiskCount: 0, inProgressCount: 0, completedCount: 0,
  milestoneCount: 0, milestones: [], earliestStart: '', latestDue: '', ...o,
});

const task = (o = {}) => ({
  id: 0, title: 'Task', description: '', startDate: '', dueDate: '', status: 'Not Started', priority: 'Medium',
  assignedTo: '', assignedToEmail: '', percentComplete: 0, parentTaskId: null, dependencies: [], notes: '', color: '',
  sortOrder: 0, isMilestone: false, phase: '', created: '', modified: '', ...o,
});

/** Local-midnight date from yyyy-MM-dd. */
const day = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };

module.exports = { iso, project, stats, task, day };
