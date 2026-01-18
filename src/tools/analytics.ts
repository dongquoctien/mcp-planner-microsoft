import { z } from "zod";
import {
  graphGet,
  ensureAuthenticated,
} from "../graph/index.js";
import type {
  PlannerTask,
  PlannerPlan,
  GraphCollection,
} from "../graph/types.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import {
  createSuccessResponse,
  mapNumberToPriority,
  mapPercentToProgress,
} from "../utils/helpers.js";

// Input schemas
const getOverdueTasksSchema = z.object({
  plan_id: z.string().optional().describe("Filter by plan ID (optional, shows all plans if not specified)"),
  limit: z.number().min(1).max(100).optional().default(50),
});

const getUpcomingTasksSchema = z.object({
  plan_id: z.string().optional().describe("Filter by plan ID"),
  days: z.number().min(1).max(30).optional().default(7).describe("Number of days to look ahead"),
  limit: z.number().min(1).max(100).optional().default(50),
});

const getTasksByPrioritySchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
});

const getAssignmentSummarySchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
});

/**
 * Analytics tool definitions
 */
export const analyticsTools = [
  {
    name: "planner_get_overdue_tasks",
    description: "Get all overdue tasks (past due date and not completed). Can filter by plan.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "Filter by plan ID (optional)" },
        limit: { type: "number", description: "Maximum tasks to return (1-100)" },
      },
      required: [],
    },
  },
  {
    name: "planner_get_upcoming_tasks",
    description: "Get tasks due within a specified number of days. Helps with planning.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "Filter by plan ID (optional)" },
        days: { type: "number", description: "Number of days to look ahead (1-30, default 7)" },
        limit: { type: "number", description: "Maximum tasks to return (1-100)" },
      },
      required: [],
    },
  },
  {
    name: "planner_get_tasks_by_priority",
    description: "Get a breakdown of tasks by priority level for a plan.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "The ID of the plan" },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_get_assignment_summary",
    description: "Get a summary of task assignments per user in a plan.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "The ID of the plan" },
      },
      required: ["plan_id"],
    },
  },
];

/**
 * Handle analytics tool calls
 */
export async function handleAnalyticsTool(
  name: string,
  args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    await ensureAuthenticated();

    switch (name) {
      case "planner_get_overdue_tasks":
        return await handleGetOverdueTasks(args);
      case "planner_get_upcoming_tasks":
        return await handleGetUpcomingTasks(args);
      case "planner_get_tasks_by_priority":
        return await handleGetTasksByPriority(args);
      case "planner_get_assignment_summary":
        return await handleGetAssignmentSummary(args);
      default:
        throw new PlannerError(
          PlannerErrorCode.VALIDATION_ERROR,
          `Unknown analytics tool: ${name}`
        );
    }
  } catch (error) {
    return createErrorResponse(error);
  }
}

function formatTaskSummary(task: PlannerTask) {
  return {
    id: task.id,
    title: task.title,
    planId: task.planId,
    bucketId: task.bucketId,
    priority: mapNumberToPriority(task.priority),
    progress: mapPercentToProgress(task.percentComplete),
    dueDateTime: task.dueDateTime,
    assignedTo: Object.keys(task.assignments || {}),
  };
}

async function handleGetOverdueTasks(args: Record<string, unknown>) {
  const { plan_id, limit } = getOverdueTasksSchema.parse(args);

  let tasks: PlannerTask[] = [];
  const now = new Date();

  if (plan_id) {
    const response = await graphGet<GraphCollection<PlannerTask>>(
      `/planner/plans/${plan_id}/tasks`
    );
    tasks = response.value;
  } else {
    // Get all tasks assigned to current user
    const response = await graphGet<GraphCollection<PlannerTask>>(
      `/me/planner/tasks`
    );
    tasks = response.value;
  }

  // Filter to overdue tasks (has due date, past due, not completed)
  const overdueTasks = tasks
    .filter((task) => {
      if (!task.dueDateTime || task.percentComplete === 100) return false;
      return new Date(task.dueDateTime) < now;
    })
    .sort((a, b) => {
      // Sort by due date (oldest first)
      return new Date(a.dueDateTime!).getTime() - new Date(b.dueDateTime!).getTime();
    })
    .slice(0, limit);

  // Calculate days overdue for each task
  const tasksWithOverdue = overdueTasks.map((task) => {
    const dueDate = new Date(task.dueDateTime!);
    const daysOverdue = Math.ceil((now.getTime() - dueDate.getTime()) / (1000 * 60 * 60 * 24));
    return {
      ...formatTaskSummary(task),
      daysOverdue,
    };
  });

  return createSuccessResponse({
    count: tasksWithOverdue.length,
    totalOverdue: tasks.filter(
      (t) => t.dueDateTime && t.percentComplete < 100 && new Date(t.dueDateTime) < now
    ).length,
    tasks: tasksWithOverdue,
  });
}

async function handleGetUpcomingTasks(args: Record<string, unknown>) {
  const { plan_id, days, limit } = getUpcomingTasksSchema.parse(args);

  let tasks: PlannerTask[] = [];
  const now = new Date();
  const futureDate = new Date(now.getTime() + days * 24 * 60 * 60 * 1000);

  if (plan_id) {
    const response = await graphGet<GraphCollection<PlannerTask>>(
      `/planner/plans/${plan_id}/tasks`
    );
    tasks = response.value;
  } else {
    const response = await graphGet<GraphCollection<PlannerTask>>(
      `/me/planner/tasks`
    );
    tasks = response.value;
  }

  // Filter to upcoming tasks (due within range, not completed, not overdue)
  const upcomingTasks = tasks
    .filter((task) => {
      if (!task.dueDateTime || task.percentComplete === 100) return false;
      const dueDate = new Date(task.dueDateTime);
      return dueDate >= now && dueDate <= futureDate;
    })
    .sort((a, b) => {
      return new Date(a.dueDateTime!).getTime() - new Date(b.dueDateTime!).getTime();
    })
    .slice(0, limit);

  // Calculate days until due for each task
  const tasksWithDaysLeft = upcomingTasks.map((task) => {
    const dueDate = new Date(task.dueDateTime!);
    const daysUntilDue = Math.ceil((dueDate.getTime() - now.getTime()) / (1000 * 60 * 60 * 24));
    return {
      ...formatTaskSummary(task),
      daysUntilDue,
      isDueToday: daysUntilDue === 0,
      isDueTomorrow: daysUntilDue === 1,
    };
  });

  // Group by urgency
  const dueToday = tasksWithDaysLeft.filter((t) => t.isDueToday);
  const dueTomorrow = tasksWithDaysLeft.filter((t) => t.isDueTomorrow);
  const dueThisWeek = tasksWithDaysLeft.filter((t) => t.daysUntilDue > 1 && t.daysUntilDue <= 7);
  const dueLater = tasksWithDaysLeft.filter((t) => t.daysUntilDue > 7);

  return createSuccessResponse({
    count: tasksWithDaysLeft.length,
    summary: {
      dueToday: dueToday.length,
      dueTomorrow: dueTomorrow.length,
      dueThisWeek: dueThisWeek.length,
      dueLater: dueLater.length,
    },
    tasks: tasksWithDaysLeft,
  });
}

async function handleGetTasksByPriority(args: Record<string, unknown>) {
  const { plan_id } = getTasksByPrioritySchema.parse(args);

  const [plan, tasksResponse] = await Promise.all([
    graphGet<PlannerPlan>(`/planner/plans/${plan_id}`),
    graphGet<GraphCollection<PlannerTask>>(`/planner/plans/${plan_id}/tasks`),
  ]);

  const tasks = tasksResponse.value;

  // Group by priority
  const byPriority: Record<string, { total: number; completed: number; inProgress: number; tasks: PlannerTask[] }> = {
    Urgent: { total: 0, completed: 0, inProgress: 0, tasks: [] },
    Important: { total: 0, completed: 0, inProgress: 0, tasks: [] },
    Medium: { total: 0, completed: 0, inProgress: 0, tasks: [] },
    Low: { total: 0, completed: 0, inProgress: 0, tasks: [] },
  };

  for (const task of tasks) {
    const priority = mapNumberToPriority(task.priority);
    byPriority[priority].total++;
    byPriority[priority].tasks.push(task);

    if (task.percentComplete === 100) {
      byPriority[priority].completed++;
    } else if (task.percentComplete > 0) {
      byPriority[priority].inProgress++;
    }
  }

  // Format response
  const priorities = Object.entries(byPriority).map(([priority, data]) => ({
    priority,
    total: data.total,
    completed: data.completed,
    inProgress: data.inProgress,
    notStarted: data.total - data.completed - data.inProgress,
    completionRate: data.total > 0 ? `${Math.round((data.completed / data.total) * 100)}%` : "0%",
    // Include first 5 incomplete tasks for each priority
    incompleteTasks: data.tasks
      .filter((t) => t.percentComplete < 100)
      .slice(0, 5)
      .map((t) => ({ id: t.id, title: t.title, progress: mapPercentToProgress(t.percentComplete) })),
  }));

  return createSuccessResponse({
    plan: { id: plan.id, title: plan.title },
    totalTasks: tasks.length,
    priorities,
  });
}

async function handleGetAssignmentSummary(args: Record<string, unknown>) {
  const { plan_id } = getAssignmentSummarySchema.parse(args);

  const [plan, tasksResponse] = await Promise.all([
    graphGet<PlannerPlan>(`/planner/plans/${plan_id}`),
    graphGet<GraphCollection<PlannerTask>>(`/planner/plans/${plan_id}/tasks`),
  ]);

  const tasks = tasksResponse.value;

  // Track per-user stats
  const userStats: Record<string, { total: number; completed: number; overdue: number }> = {};
  let unassignedCount = 0;
  const now = new Date();

  for (const task of tasks) {
    const assignees = Object.keys(task.assignments || {});

    if (assignees.length === 0) {
      unassignedCount++;
      continue;
    }

    for (const userId of assignees) {
      if (!userStats[userId]) {
        userStats[userId] = { total: 0, completed: 0, overdue: 0 };
      }

      userStats[userId].total++;

      if (task.percentComplete === 100) {
        userStats[userId].completed++;
      } else if (task.dueDateTime && new Date(task.dueDateTime) < now) {
        userStats[userId].overdue++;
      }
    }
  }

  // Format response
  const assignments = Object.entries(userStats)
    .map(([userId, stats]) => ({
      userId,
      total: stats.total,
      completed: stats.completed,
      inProgress: stats.total - stats.completed,
      overdue: stats.overdue,
      completionRate: stats.total > 0 ? `${Math.round((stats.completed / stats.total) * 100)}%` : "0%",
    }))
    .sort((a, b) => b.total - a.total);

  return createSuccessResponse({
    plan: { id: plan.id, title: plan.title },
    totalTasks: tasks.length,
    unassignedTasks: unassignedCount,
    assignees: assignments.length,
    assignments,
    hint: "Use planner_list_group_members to get user names from user IDs",
  });
}
