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
  PlannerPlan,
  PlannerPlanDetails,
  PlannerTask,
  PlannerBucket,
  GraphCollection,
  Group,
  User,
} from "../graph/types.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import { createSuccessResponse } from "../utils/helpers.js";

// Input schemas
const listPlansSchema = z.object({
  group_id: z.string().optional().describe("Filter by group ID"),
  limit: z.number().min(1).max(100).optional().default(50).describe("Maximum number of plans to return"),
});

const getPlanSchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
});

const createPlanSchema = z.object({
  title: z.string().min(1).describe("Title of the plan"),
  group_id: z.string().describe("ID of the Microsoft 365 group to contain the plan"),
});

const updatePlanSchema = z.object({
  plan_id: z.string().describe("The ID of the plan to update"),
  title: z.string().min(1).optional().describe("New title for the plan"),
});

const deletePlanSchema = z.object({
  plan_id: z.string().describe("The ID of the plan to delete"),
});

const getPlanDetailsSchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
});

const updatePlanDetailsSchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
  category_descriptions: z
    .record(z.string())
    .optional()
    .describe("Label category descriptions (category1 through category25)"),
});

const listGroupsSchema = z.object({
  search: z.string().optional().describe("Search term to filter groups by name"),
  limit: z.number().min(1).max(100).optional().default(50).describe("Maximum number of groups to return"),
});

const getPlanProgressSchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
});

const listGroupMembersSchema = z.object({
  group_id: z.string().describe("The ID of the group"),
  limit: z.number().min(1).max(100).optional().default(50),
});

/**
 * Plan tool definitions
 */
export const planTools = [
  {
    name: "planner_list_plans",
    description:
      "List all accessible Microsoft Planner plans. Optionally filter by group ID.",
    inputSchema: {
      type: "object" as const,
      properties: {
        group_id: {
          type: "string",
          description: "Filter by Microsoft 365 group ID",
        },
        limit: {
          type: "number",
          description: "Maximum number of plans to return (1-100, default 50)",
        },
      },
      required: [],
    },
  },
  {
    name: "planner_get_plan",
    description: "Get details of a specific Microsoft Planner plan by ID.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: {
          type: "string",
          description: "The ID of the plan",
        },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_create_plan",
    description:
      "Create a new Microsoft Planner plan in a Microsoft 365 group. Use planner_list_groups to find available groups first.",
    inputSchema: {
      type: "object" as const,
      properties: {
        title: {
          type: "string",
          description: "Title of the plan",
        },
        group_id: {
          type: "string",
          description: "ID of the Microsoft 365 group to contain the plan",
        },
      },
      required: ["title", "group_id"],
    },
  },
  {
    name: "planner_update_plan",
    description: "Update an existing Microsoft Planner plan.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: {
          type: "string",
          description: "The ID of the plan to update",
        },
        title: {
          type: "string",
          description: "New title for the plan",
        },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_delete_plan",
    description:
      "Delete a Microsoft Planner plan. This will also delete all tasks and buckets in the plan. This action cannot be undone.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: {
          type: "string",
          description: "The ID of the plan to delete",
        },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_get_plan_details",
    description:
      "Get detailed information about a plan including label categories and sharing settings.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: {
          type: "string",
          description: "The ID of the plan",
        },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_update_plan_details",
    description: "Update plan details such as label category descriptions.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: {
          type: "string",
          description: "The ID of the plan",
        },
        category_descriptions: {
          type: "object",
          description:
            "Label category descriptions. Keys are category1 through category25, values are the label names.",
        },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_list_groups",
    description:
      "List Microsoft 365 groups that you are a member of. Groups are required to create plans.",
    inputSchema: {
      type: "object" as const,
      properties: {
        search: {
          type: "string",
          description: "Search term to filter groups by name",
        },
        limit: {
          type: "number",
          description: "Maximum number of groups to return (1-100, default 50)",
        },
      },
      required: [],
    },
  },
  {
    name: "planner_get_plan_progress",
    description:
      "Get progress statistics for a plan including task counts by status, bucket breakdown, and overdue tasks.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: {
          type: "string",
          description: "The ID of the plan",
        },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_list_group_members",
    description:
      "List members of a Microsoft 365 group. Use this to find user IDs for task assignments.",
    inputSchema: {
      type: "object" as const,
      properties: {
        group_id: {
          type: "string",
          description: "The ID of the group",
        },
        limit: {
          type: "number",
          description: "Maximum number of members to return (1-100, default 50)",
        },
      },
      required: ["group_id"],
    },
  },
];

/**
 * Handle plan tool calls
 */
export async function handlePlanTool(
  name: string,
  args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    await ensureAuthenticated();

    switch (name) {
      case "planner_list_plans":
        return await handleListPlans(args);
      case "planner_get_plan":
        return await handleGetPlan(args);
      case "planner_create_plan":
        return await handleCreatePlan(args);
      case "planner_update_plan":
        return await handleUpdatePlan(args);
      case "planner_delete_plan":
        return await handleDeletePlan(args);
      case "planner_get_plan_details":
        return await handleGetPlanDetails(args);
      case "planner_update_plan_details":
        return await handleUpdatePlanDetails(args);
      case "planner_list_groups":
        return await handleListGroups(args);
      case "planner_get_plan_progress":
        return await handleGetPlanProgress(args);
      case "planner_list_group_members":
        return await handleListGroupMembers(args);
      default:
        throw new PlannerError(
          PlannerErrorCode.VALIDATION_ERROR,
          `Unknown plan tool: ${name}`
        );
    }
  } catch (error) {
    return createErrorResponse(error);
  }
}

async function handleListPlans(args: Record<string, unknown>) {
  const { group_id, limit } = listPlansSchema.parse(args);

  let plans: PlannerPlan[] = [];

  if (group_id) {
    // Get plans for specific group
    const response = await graphGet<GraphCollection<PlannerPlan>>(
      `/groups/${group_id}/planner/plans?$top=${limit}`
    );
    plans = response.value;
  } else {
    // Get all plans for current user
    const response = await graphGet<GraphCollection<PlannerPlan>>(
      `/me/planner/plans?$top=${limit}`
    );
    plans = response.value;
  }

  const simplifiedPlans = plans.map((plan) => ({
    id: plan.id,
    title: plan.title,
    createdDateTime: plan.createdDateTime,
    owner: plan.owner,
    containerType: plan.container?.type,
    containerId: plan.container?.containerId,
  }));

  return createSuccessResponse({
    count: simplifiedPlans.length,
    plans: simplifiedPlans,
  });
}

async function handleGetPlan(args: Record<string, unknown>) {
  const { plan_id } = getPlanSchema.parse(args);

  const plan = await graphGet<PlannerPlan>(`/planner/plans/${plan_id}`);

  return createSuccessResponse({
    id: plan.id,
    title: plan.title,
    createdDateTime: plan.createdDateTime,
    owner: plan.owner,
    container: plan.container,
    createdBy: plan.createdBy,
  });
}

async function handleCreatePlan(args: Record<string, unknown>) {
  const { title, group_id } = createPlanSchema.parse(args);

  const newPlan = await graphPost<PlannerPlan>("/planner/plans", {
    title,
    container: {
      url: `https://graph.microsoft.com/v1.0/groups/${group_id}`,
      type: "group",
    },
  });

  return createSuccessResponse({
    status: "success",
    message: `Plan "${title}" created successfully`,
    plan: {
      id: newPlan.id,
      title: newPlan.title,
      createdDateTime: newPlan.createdDateTime,
      owner: newPlan.owner,
    },
  });
}

async function handleUpdatePlan(args: Record<string, unknown>) {
  const { plan_id, title } = updatePlanSchema.parse(args);

  if (!title) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      "At least one field to update must be provided"
    );
  }

  // Get current plan with ETag
  const { data: currentPlan, etag } = await getWithEtag<PlannerPlan>(
    `/planner/plans/${plan_id}`
  );

  // Update plan
  const updates: Record<string, unknown> = {};
  if (title) updates.title = title;

  await graphPatch(`/planner/plans/${plan_id}`, updates, etag);

  return createSuccessResponse({
    status: "success",
    message: "Plan updated successfully",
    plan: {
      id: plan_id,
      title: title || currentPlan.title,
    },
  });
}

async function handleDeletePlan(args: Record<string, unknown>) {
  const { plan_id } = deletePlanSchema.parse(args);

  // Get current plan with ETag
  const { data: plan, etag } = await getWithEtag<PlannerPlan>(
    `/planner/plans/${plan_id}`
  );

  // Delete plan
  await graphDelete(`/planner/plans/${plan_id}`, etag);

  return createSuccessResponse({
    status: "success",
    message: `Plan "${plan.title}" deleted successfully`,
  });
}

async function handleGetPlanDetails(args: Record<string, unknown>) {
  const { plan_id } = getPlanDetailsSchema.parse(args);

  // Get both plan and plan details
  const [plan, details] = await Promise.all([
    graphGet<PlannerPlan>(`/planner/plans/${plan_id}`),
    graphGet<PlannerPlanDetails>(`/planner/plans/${plan_id}/details`),
  ]);

  // Get active categories (non-null descriptions)
  const activeCategories: Record<string, string> = {};
  if (details.categoryDescriptions) {
    for (const [key, value] of Object.entries(details.categoryDescriptions)) {
      if (value) {
        activeCategories[key] = value;
      }
    }
  }

  return createSuccessResponse({
    id: plan.id,
    title: plan.title,
    createdDateTime: plan.createdDateTime,
    owner: plan.owner,
    container: plan.container,
    sharedWith: details.sharedWith,
    categoryDescriptions: activeCategories,
  });
}

async function handleUpdatePlanDetails(args: Record<string, unknown>) {
  const { plan_id, category_descriptions } = updatePlanDetailsSchema.parse(args);

  if (!category_descriptions) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      "At least one field to update must be provided"
    );
  }

  // Get current details with ETag
  const { etag } = await getWithEtag<PlannerPlanDetails>(
    `/planner/plans/${plan_id}/details`
  );

  // Build update object
  const updates: Record<string, unknown> = {};
  if (category_descriptions) {
    updates.categoryDescriptions = category_descriptions;
  }

  await graphPatch(`/planner/plans/${plan_id}/details`, updates, etag);

  return createSuccessResponse({
    status: "success",
    message: "Plan details updated successfully",
  });
}

async function handleListGroups(args: Record<string, unknown>) {
  const { search, limit } = listGroupsSchema.parse(args);

  let endpoint = `/me/memberOf/microsoft.graph.group?$top=${limit}&$select=id,displayName,description,mail`;

  if (search) {
    endpoint += `&$filter=startswith(displayName,'${search}')`;
  }

  const response = await graphGet<GraphCollection<Group>>(endpoint);

  // Filter to only Microsoft 365 groups (unified groups)
  const groups = response.value.map((group) => ({
    id: group.id,
    displayName: group.displayName,
    description: group.description,
    mail: group.mail,
  }));

  return createSuccessResponse({
    count: groups.length,
    groups,
    hint: "Use the group ID when creating a new plan with planner_create_plan",
  });
}

async function handleGetPlanProgress(args: Record<string, unknown>) {
  const { plan_id } = getPlanProgressSchema.parse(args);

  // Get plan, buckets, and tasks in parallel
  const [plan, bucketsResponse, tasksResponse] = await Promise.all([
    graphGet<PlannerPlan>(`/planner/plans/${plan_id}`),
    graphGet<GraphCollection<PlannerBucket>>(`/planner/plans/${plan_id}/buckets`),
    graphGet<GraphCollection<PlannerTask>>(`/planner/plans/${plan_id}/tasks`),
  ]);

  const buckets = bucketsResponse.value;
  const tasks = tasksResponse.value;
  const now = new Date();

  // Calculate overall stats
  const stats = {
    total: tasks.length,
    completed: 0,
    inProgress: 0,
    notStarted: 0,
    overdue: 0,
  };

  const overdueTasks: Array<{ id: string; title: string; dueDateTime: string; bucketId: string }> = [];

  // Calculate bucket stats
  const bucketStats: Record<string, { name: string; total: number; completed: number }> = {};
  for (const bucket of buckets) {
    bucketStats[bucket.id] = { name: bucket.name, total: 0, completed: 0 };
  }

  for (const task of tasks) {
    // Update bucket stats
    if (bucketStats[task.bucketId]) {
      bucketStats[task.bucketId].total++;
      if (task.percentComplete === 100) {
        bucketStats[task.bucketId].completed++;
      }
    }

    // Update overall stats
    if (task.percentComplete === 100) {
      stats.completed++;
    } else if (task.percentComplete > 0) {
      stats.inProgress++;
    } else {
      stats.notStarted++;
    }

    // Check for overdue
    if (task.dueDateTime && task.percentComplete < 100) {
      const dueDate = new Date(task.dueDateTime);
      if (dueDate < now) {
        stats.overdue++;
        overdueTasks.push({
          id: task.id,
          title: task.title,
          dueDateTime: task.dueDateTime,
          bucketId: task.bucketId,
        });
      }
    }
  }

  const completionRate = stats.total > 0
    ? Math.round((stats.completed / stats.total) * 100)
    : 0;

  return createSuccessResponse({
    plan: {
      id: plan.id,
      title: plan.title,
    },
    progress: {
      ...stats,
      completionRate: `${completionRate}%`,
    },
    buckets: Object.entries(bucketStats).map(([id, data]) => ({
      id,
      name: data.name,
      total: data.total,
      completed: data.completed,
      completionRate: data.total > 0
        ? `${Math.round((data.completed / data.total) * 100)}%`
        : "0%",
    })),
    overdueTasks: overdueTasks.slice(0, 10),
  });
}

async function handleListGroupMembers(args: Record<string, unknown>) {
  const { group_id, limit } = listGroupMembersSchema.parse(args);

  const response = await graphGet<GraphCollection<User>>(
    `/groups/${group_id}/members?$top=${limit}&$select=id,displayName,mail,userPrincipalName`
  );

  const members = response.value.map((member) => ({
    id: member.id,
    displayName: member.displayName,
    email: member.mail || member.userPrincipalName,
  }));

  return createSuccessResponse({
    count: members.length,
    members,
    hint: "Use the member ID when assigning tasks with planner_assign_task",
  });
}
