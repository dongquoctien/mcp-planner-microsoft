import { z } from "zod";
import {
  graphGet,
  graphPost,
  graphPatch,
  graphDelete,
  getWithEtag,
  ensureAuthenticated,
} from "../graph/index.js";
import type {
  PlannerTask,
  PlannerTaskDetails,
  GraphCollection,
} from "../graph/types.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import {
  createSuccessResponse,
  mapPriorityToNumber,
  mapNumberToPriority,
  mapPercentToProgress,
  mapProgressToPercent,
  generateId,
} from "../utils/helpers.js";

// Input schemas
const listTasksSchema = z.object({
  plan_id: z.string().optional().describe("Filter by plan ID"),
  bucket_id: z.string().optional().describe("Filter by bucket ID"),
  limit: z.number().min(1).max(100).optional().default(50),
});

const getTaskSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
});

const createTaskSchema = z.object({
  plan_id: z.string().describe("ID of the plan"),
  title: z.string().min(1).describe("Title of the task"),
  bucket_id: z.string().optional().describe("ID of the bucket"),
  assigned_to: z.array(z.string()).optional().describe("User IDs to assign"),
  due_date: z.string().optional().describe("Due date (YYYY-MM-DD or ISO 8601)"),
  start_date: z.string().optional().describe("Start date (YYYY-MM-DD or ISO 8601)"),
  priority: z.enum(["Urgent", "Important", "Medium", "Low"]).optional(),
  labels: z.array(z.string()).optional().describe("Category labels (category1-category25)"),
});

const updateTaskSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  title: z.string().min(1).optional(),
  bucket_id: z.string().optional(),
  due_date: z.string().nullable().optional(),
  start_date: z.string().nullable().optional(),
  priority: z.enum(["Urgent", "Important", "Medium", "Low"]).optional(),
  progress: z.enum(["Not Started", "In Progress", "Completed"]).optional(),
  labels: z.array(z.string()).optional(),
});

const deleteTaskSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
});

const getTaskDetailsSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
});

const updateTaskDetailsSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  description: z.string().optional(),
  checklist: z.array(z.object({
    title: z.string(),
    is_checked: z.boolean().optional().default(false),
  })).optional().describe("Checklist items to add/replace"),
});

const assignTaskSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  user_id: z.string().describe("User ID to assign"),
});

const unassignTaskSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  user_id: z.string().describe("User ID to unassign"),
});

const completeTaskSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
});

const getMyTasksSchema = z.object({
  limit: z.number().min(1).max(100).optional().default(50),
  include_completed: z.boolean().optional().default(false),
});

/**
 * Task tool definitions
 */
export const taskTools = [
  {
    name: "planner_list_tasks",
    description: "List tasks from a plan or bucket. At least plan_id or bucket_id should be provided.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "Filter by plan ID" },
        bucket_id: { type: "string", description: "Filter by bucket ID" },
        limit: { type: "number", description: "Maximum tasks to return (1-100)" },
      },
      required: [],
    },
  },
  {
    name: "planner_get_task",
    description: "Get details of a specific task by ID.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
      },
      required: ["task_id"],
    },
  },
  {
    name: "planner_create_task",
    description: "Create a new task in a plan. Optionally assign to bucket and users.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "ID of the plan" },
        title: { type: "string", description: "Title of the task" },
        bucket_id: { type: "string", description: "ID of the bucket (optional)" },
        assigned_to: {
          type: "array",
          items: { type: "string" },
          description: "User IDs to assign the task to",
        },
        due_date: { type: "string", description: "Due date (YYYY-MM-DD)" },
        start_date: { type: "string", description: "Start date (YYYY-MM-DD)" },
        priority: {
          type: "string",
          enum: ["Urgent", "Important", "Medium", "Low"],
          description: "Task priority",
        },
        labels: {
          type: "array",
          items: { type: "string" },
          description: "Category labels (category1-category25)",
        },
      },
      required: ["plan_id", "title"],
    },
  },
  {
    name: "planner_update_task",
    description: "Update an existing task. Only provided fields will be updated.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        title: { type: "string", description: "New title" },
        bucket_id: { type: "string", description: "Move to different bucket" },
        due_date: { type: "string", description: "Due date (YYYY-MM-DD or null to clear)" },
        start_date: { type: "string", description: "Start date (YYYY-MM-DD or null to clear)" },
        priority: {
          type: "string",
          enum: ["Urgent", "Important", "Medium", "Low"],
        },
        progress: {
          type: "string",
          enum: ["Not Started", "In Progress", "Completed"],
        },
        labels: {
          type: "array",
          items: { type: "string" },
          description: "Category labels to set",
        },
      },
      required: ["task_id"],
    },
  },
  {
    name: "planner_delete_task",
    description: "Delete a task. This action cannot be undone.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
      },
      required: ["task_id"],
    },
  },
  {
    name: "planner_get_task_details",
    description: "Get detailed information including description, checklist, and references.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
      },
      required: ["task_id"],
    },
  },
  {
    name: "planner_update_task_details",
    description: "Update task description and checklist items.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        description: { type: "string", description: "Task description" },
        checklist: {
          type: "array",
          items: {
            type: "object",
            properties: {
              title: { type: "string" },
              is_checked: { type: "boolean" },
            },
            required: ["title"],
          },
          description: "Checklist items (replaces existing)",
        },
      },
      required: ["task_id"],
    },
  },
  {
    name: "planner_assign_task",
    description: "Assign a task to a user. Use planner_list_group_members to find user IDs.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        user_id: { type: "string", description: "User ID to assign" },
      },
      required: ["task_id", "user_id"],
    },
  },
  {
    name: "planner_unassign_task",
    description: "Remove a user assignment from a task.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        user_id: { type: "string", description: "User ID to unassign" },
      },
      required: ["task_id", "user_id"],
    },
  },
  {
    name: "planner_complete_task",
    description: "Mark a task as completed (100% complete).",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
      },
      required: ["task_id"],
    },
  },
  {
    name: "planner_get_my_tasks",
    description: "Get all tasks assigned to the current user across all plans.",
    inputSchema: {
      type: "object" as const,
      properties: {
        limit: { type: "number", description: "Maximum tasks to return (1-100)" },
        include_completed: { type: "boolean", description: "Include completed tasks" },
      },
      required: [],
    },
  },
];

/**
 * Handle task tool calls
 */
export async function handleTaskTool(
  name: string,
  args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    await ensureAuthenticated();

    switch (name) {
      case "planner_list_tasks":
        return await handleListTasks(args);
      case "planner_get_task":
        return await handleGetTask(args);
      case "planner_create_task":
        return await handleCreateTask(args);
      case "planner_update_task":
        return await handleUpdateTask(args);
      case "planner_delete_task":
        return await handleDeleteTask(args);
      case "planner_get_task_details":
        return await handleGetTaskDetails(args);
      case "planner_update_task_details":
        return await handleUpdateTaskDetails(args);
      case "planner_assign_task":
        return await handleAssignTask(args);
      case "planner_unassign_task":
        return await handleUnassignTask(args);
      case "planner_complete_task":
        return await handleCompleteTask(args);
      case "planner_get_my_tasks":
        return await handleGetMyTasks(args);
      default:
        throw new PlannerError(
          PlannerErrorCode.VALIDATION_ERROR,
          `Unknown task tool: ${name}`
        );
    }
  } catch (error) {
    return createErrorResponse(error);
  }
}

// Helper to format task for response
function formatTask(task: PlannerTask) {
  return {
    id: task.id,
    title: task.title,
    planId: task.planId,
    bucketId: task.bucketId,
    priority: mapNumberToPriority(task.priority),
    progress: mapPercentToProgress(task.percentComplete),
    percentComplete: task.percentComplete,
    startDateTime: task.startDateTime,
    dueDateTime: task.dueDateTime,
    createdDateTime: task.createdDateTime,
    completedDateTime: task.completedDateTime,
    assignedTo: Object.keys(task.assignments || {}),
    labels: Object.keys(task.appliedCategories || {}).filter(
      (k) => task.appliedCategories[k]
    ),
    hasDescription: task.hasDescription,
    checklistItemCount: task.checklistItemCount,
    activeChecklistItemCount: task.activeChecklistItemCount,
  };
}

async function handleListTasks(args: Record<string, unknown>) {
  const { plan_id, bucket_id, limit } = listTasksSchema.parse(args);

  if (!plan_id && !bucket_id) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      "Either plan_id or bucket_id must be provided"
    );
  }

  let tasks: PlannerTask[] = [];

  if (bucket_id) {
    const response = await graphGet<GraphCollection<PlannerTask>>(
      `/planner/buckets/${bucket_id}/tasks?$top=${limit}`
    );
    tasks = response.value;
  } else if (plan_id) {
    const response = await graphGet<GraphCollection<PlannerTask>>(
      `/planner/plans/${plan_id}/tasks?$top=${limit}`
    );
    tasks = response.value;
  }

  return createSuccessResponse({
    count: tasks.length,
    tasks: tasks.map(formatTask),
  });
}

async function handleGetTask(args: Record<string, unknown>) {
  const { task_id } = getTaskSchema.parse(args);

  const task = await graphGet<PlannerTask>(`/planner/tasks/${task_id}`);

  return createSuccessResponse(formatTask(task));
}

async function handleCreateTask(args: Record<string, unknown>) {
  const { plan_id, title, bucket_id, assigned_to, due_date, start_date, priority, labels } =
    createTaskSchema.parse(args);

  const taskData: Record<string, unknown> = {
    planId: plan_id,
    title,
  };

  if (bucket_id) {
    taskData.bucketId = bucket_id;
  }

  if (assigned_to && assigned_to.length > 0) {
    const assignments: Record<string, { "@odata.type": string; orderHint: string }> = {};
    for (const userId of assigned_to) {
      assignments[userId] = {
        "@odata.type": "#microsoft.graph.plannerAssignment",
        orderHint: " !",
      };
    }
    taskData.assignments = assignments;
  }

  if (due_date) {
    taskData.dueDateTime = due_date.includes("T") ? due_date : `${due_date}T00:00:00Z`;
  }

  if (start_date) {
    taskData.startDateTime = start_date.includes("T") ? start_date : `${start_date}T00:00:00Z`;
  }

  if (priority) {
    taskData.priority = mapPriorityToNumber(priority);
  }

  if (labels && labels.length > 0) {
    const appliedCategories: Record<string, boolean> = {};
    for (const label of labels) {
      appliedCategories[label] = true;
    }
    taskData.appliedCategories = appliedCategories;
  }

  const newTask = await graphPost<PlannerTask>("/planner/tasks", taskData);

  return createSuccessResponse({
    status: "success",
    message: `Task "${title}" created successfully`,
    task: formatTask(newTask),
  });
}

async function handleUpdateTask(args: Record<string, unknown>) {
  const { task_id, title, bucket_id, due_date, start_date, priority, progress, labels } =
    updateTaskSchema.parse(args);

  // Get current task with ETag
  const { etag } = await getWithEtag<PlannerTask>(
    `/planner/tasks/${task_id}`
  );

  const updates: Record<string, unknown> = {};

  if (title !== undefined) updates.title = title;
  if (bucket_id !== undefined) updates.bucketId = bucket_id;

  if (due_date !== undefined) {
    updates.dueDateTime = due_date === null ? null :
      (due_date.includes("T") ? due_date : `${due_date}T00:00:00Z`);
  }

  if (start_date !== undefined) {
    updates.startDateTime = start_date === null ? null :
      (start_date.includes("T") ? start_date : `${start_date}T00:00:00Z`);
  }

  if (priority !== undefined) {
    updates.priority = mapPriorityToNumber(priority);
  }

  if (progress !== undefined) {
    updates.percentComplete = mapProgressToPercent(progress);
  }

  if (labels !== undefined) {
    const appliedCategories: Record<string, boolean> = {};
    for (const label of labels) {
      appliedCategories[label] = true;
    }
    updates.appliedCategories = appliedCategories;
  }

  if (Object.keys(updates).length === 0) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      "At least one field to update must be provided"
    );
  }

  await graphPatch(`/planner/tasks/${task_id}`, updates, etag);

  return createSuccessResponse({
    status: "success",
    message: "Task updated successfully",
    taskId: task_id,
  });
}

async function handleDeleteTask(args: Record<string, unknown>) {
  const { task_id } = deleteTaskSchema.parse(args);

  const { data: task, etag } = await getWithEtag<PlannerTask>(
    `/planner/tasks/${task_id}`
  );

  await graphDelete(`/planner/tasks/${task_id}`, etag);

  return createSuccessResponse({
    status: "success",
    message: `Task "${task.title}" deleted successfully`,
  });
}

async function handleGetTaskDetails(args: Record<string, unknown>) {
  const { task_id } = getTaskDetailsSchema.parse(args);

  const [task, details] = await Promise.all([
    graphGet<PlannerTask>(`/planner/tasks/${task_id}`),
    graphGet<PlannerTaskDetails>(`/planner/tasks/${task_id}/details`),
  ]);

  // Format checklist items
  const checklistItems = Object.entries(details.checklist || {}).map(
    ([id, item]) => ({
      id,
      title: item.title,
      isChecked: item.isChecked,
    })
  );

  // Format references
  const references = Object.entries(details.references || {}).map(
    ([url, ref]) => ({
      url: url.replace(/\s/g, "%20"),
      alias: ref.alias,
      type: ref.type,
    })
  );

  return createSuccessResponse({
    ...formatTask(task),
    description: details.description,
    checklist: checklistItems,
    references,
  });
}

async function handleUpdateTaskDetails(args: Record<string, unknown>) {
  const { task_id, description, checklist } = updateTaskDetailsSchema.parse(args);

  const { data: currentDetails, etag } = await getWithEtag<PlannerTaskDetails>(
    `/planner/tasks/${task_id}/details`
  );

  const updates: Record<string, unknown> = {};

  if (description !== undefined) {
    updates.description = description;
  }

  if (checklist !== undefined) {
    // Build new checklist, clearing old items
    const newChecklist: Record<string, unknown> = {};

    // Mark existing items for deletion
    for (const id of Object.keys(currentDetails.checklist || {})) {
      newChecklist[id] = null;
    }

    // Add new items
    for (const item of checklist) {
      const id = generateId();
      newChecklist[id] = {
        "@odata.type": "#microsoft.graph.plannerChecklistItem",
        title: item.title,
        isChecked: item.is_checked || false,
      };
    }

    updates.checklist = newChecklist;
  }

  if (Object.keys(updates).length === 0) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      "At least one field to update must be provided"
    );
  }

  await graphPatch(`/planner/tasks/${task_id}/details`, updates, etag);

  return createSuccessResponse({
    status: "success",
    message: "Task details updated successfully",
  });
}

async function handleAssignTask(args: Record<string, unknown>) {
  const { task_id, user_id } = assignTaskSchema.parse(args);

  const { data: task, etag } = await getWithEtag<PlannerTask>(
    `/planner/tasks/${task_id}`
  );

  // Add new assignment
  const assignments = { ...task.assignments };
  assignments[user_id] = {
    "@odata.type": "#microsoft.graph.plannerAssignment",
    orderHint: " !",
  } as any;

  await graphPatch(`/planner/tasks/${task_id}`, { assignments }, etag);

  return createSuccessResponse({
    status: "success",
    message: `User assigned to task successfully`,
    taskId: task_id,
    userId: user_id,
  });
}

async function handleUnassignTask(args: Record<string, unknown>) {
  const { task_id, user_id } = unassignTaskSchema.parse(args);

  const { data: task, etag } = await getWithEtag<PlannerTask>(
    `/planner/tasks/${task_id}`
  );

  if (!task.assignments[user_id]) {
    throw new PlannerError(
      PlannerErrorCode.NOT_FOUND,
      `User ${user_id} is not assigned to this task`
    );
  }

  // Remove assignment by setting to null
  const assignments: Record<string, null> = {
    [user_id]: null,
  };

  await graphPatch(`/planner/tasks/${task_id}`, { assignments }, etag);

  return createSuccessResponse({
    status: "success",
    message: `User unassigned from task successfully`,
    taskId: task_id,
    userId: user_id,
  });
}

async function handleCompleteTask(args: Record<string, unknown>) {
  const { task_id } = completeTaskSchema.parse(args);

  const { data: task, etag } = await getWithEtag<PlannerTask>(
    `/planner/tasks/${task_id}`
  );

  if (task.percentComplete === 100) {
    return createSuccessResponse({
      status: "already_completed",
      message: "Task is already completed",
      taskId: task_id,
    });
  }

  await graphPatch(`/planner/tasks/${task_id}`, { percentComplete: 100 }, etag);

  return createSuccessResponse({
    status: "success",
    message: `Task "${task.title}" marked as completed`,
    taskId: task_id,
  });
}

async function handleGetMyTasks(args: Record<string, unknown>) {
  const { limit, include_completed } = getMyTasksSchema.parse(args);

  const response = await graphGet<GraphCollection<PlannerTask>>(
    `/me/planner/tasks?$top=${limit}`
  );

  let tasks = response.value;

  if (!include_completed) {
    tasks = tasks.filter((t) => t.percentComplete < 100);
  }

  return createSuccessResponse({
    count: tasks.length,
    tasks: tasks.map(formatTask),
  });
}
