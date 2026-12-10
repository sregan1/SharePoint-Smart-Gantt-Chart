import { IPortfolioMilestone, IProject, IProjectTaskStats, ITask, TaskStatus } from '../models';
import { computeTaskHealth, computeProjectHealth } from './healthUtils';

/** Stats for a project with no readable tasks. */
export function emptyProjectStats(project: IProject): IProjectTaskStats {
  return {
    listName: project.listName,
    totalTasks: 0,
    byStatus: { 'Not Started': 0, 'In Progress': 0, 'Completed': 0, 'On Hold': 0, 'Cancelled': 0 },
    overallPct: 0,
    health: 'on-track',
    overdueCount: 0,
    atRiskCount: 0,
    inProgressCount: 0,
    completedCount: 0,
    milestoneCount: 0,
    milestones: [],
    earliestStart: project.startDate || '',
    latestDue: project.dueDate || '',
  };
}

/** Roll a project's tasks up into the portfolio stats (counts, health, date range, milestones). */
export function buildProjectTaskStats(project: IProject, tasks: ITask[], today: Date = new Date()): IProjectTaskStats {
  if (tasks.length === 0) return emptyProjectStats(project);

  const byStatus = { 'Not Started': 0, 'In Progress': 0, 'Completed': 0, 'On Hold': 0, 'Cancelled': 0 } as Record<TaskStatus, number>;
  let totalPct = 0;
  let overdueCount = 0;
  let atRiskCount = 0;
  let milestoneCount = 0;
  const milestones: IPortfolioMilestone[] = [];
  let earliestStart = '';
  let latestDue = '';

  for (const task of tasks) {
    byStatus[task.status] = (byStatus[task.status] || 0) + 1;
    totalPct += task.percentComplete;
    if (task.isMilestone) {
      milestoneCount++;
      // Canceled milestones are no longer coming; done includes a milestone
      // sitting at 100% even if its status was never flipped to Completed.
      const date = task.dueDate || task.startDate;
      if (date && task.status !== 'Cancelled') {
        milestones.push({ title: task.title, date, done: task.status === 'Completed' || task.percentComplete >= 100 });
      }
    }
    // A task with only one date still occupies that day, so the span (and
    // anything drawn from it, like a milestone dated before the first
    // start) must include it.
    const taskStart = task.startDate || task.dueDate;
    const taskEnd = task.dueDate || task.startDate;
    if (taskStart && (!earliestStart || taskStart < earliestStart)) earliestStart = taskStart;
    if (taskEnd && (!latestDue || taskEnd > latestDue)) latestDue = taskEnd;
    const h = computeTaskHealth(task, today);
    if (h === 'overdue') overdueCount++;
    if (h === 'at-risk') atRiskCount++;
  }

  return {
    listName: project.listName,
    totalTasks: tasks.length,
    byStatus,
    overallPct: Math.round(totalPct / tasks.length),
    health: computeProjectHealth(tasks, project, today),
    overdueCount,
    atRiskCount,
    inProgressCount: byStatus['In Progress'],
    completedCount: byStatus['Completed'],
    milestoneCount,
    milestones: milestones.sort((a, b) => a.date.localeCompare(b.date)),
    earliestStart: earliestStart || project.startDate || '',
    latestDue: latestDue || project.dueDate || '',
  };
}
