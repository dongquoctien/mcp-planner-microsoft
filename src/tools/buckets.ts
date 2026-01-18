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
  PlannerBucket,
  PlannerTask,
  GraphCollection,
} from "../graph/types.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import { createSuccessResponse } from "../utils/helpers.js";

// Input schemas
const listBucketsSchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
});

const getBucketSchema = z.object({
  bucket_id: z.string().describe("The ID of the bucket"),
});

const createBucketSchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
  name: z.string().min(1).describe("Name of the bucket"),
  order_hint: z.string().optional().describe("Order hint for bucket position"),
});

const updateBucketSchema = z.object({
  bucket_id: z.string().describe("The ID of the bucket"),
  name: z.string().min(1).optional().describe("New name for the bucket"),
  order_hint: z.string().optional().describe("Order hint for bucket position"),
});

const deleteBucketSchema = z.object({
  bucket_id: z.string().describe("The ID of the bucket"),
});

const getBucketProgressSchema = z.object({
  bucket_id: z.string().describe("The ID of the bucket"),
});

/**
 * Bucket tool definitions
 */
export const bucketTools = [
  {
    name: "planner_list_buckets",
    description: "List all buckets in a plan. Buckets are used to organize tasks.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "The ID of the plan" },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_get_bucket",
    description: "Get details of a specific bucket by ID.",
    inputSchema: {
      type: "object" as const,
      properties: {
        bucket_id: { type: "string", description: "The ID of the bucket" },
      },
      required: ["bucket_id"],
    },
  },
  {
    name: "planner_create_bucket",
    description: "Create a new bucket in a plan to organize tasks.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "The ID of the plan" },
        name: { type: "string", description: "Name of the bucket" },
        order_hint: {
          type: "string",
          description: "Order hint for bucket position (optional)",
        },
      },
      required: ["plan_id", "name"],
    },
  },
  {
    name: "planner_update_bucket",
    description: "Update a bucket's name or position.",
    inputSchema: {
      type: "object" as const,
      properties: {
        bucket_id: { type: "string", description: "The ID of the bucket" },
        name: { type: "string", description: "New name for the bucket" },
        order_hint: { type: "string", description: "Order hint for position" },
      },
      required: ["bucket_id"],
    },
  },
  {
    name: "planner_delete_bucket",
    description:
      "Delete a bucket. All tasks in the bucket will be moved to the plan's 'To Do' bucket or deleted.",
    inputSchema: {
      type: "object" as const,
      properties: {
        bucket_id: { type: "string", description: "The ID of the bucket" },
      },
      required: ["bucket_id"],
    },
  },
  {
    name: "planner_get_bucket_progress",
    description: "Get progress statistics for a bucket including task counts by status.",
    inputSchema: {
      type: "object" as const,
      properties: {
        bucket_id: { type: "string", description: "The ID of the bucket" },
      },
      required: ["bucket_id"],
    },
  },
];

/**
 * Handle bucket tool calls
 */
export async function handleBucketTool(
  name: string,
  args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    await ensureAuthenticated();

    switch (name) {
      case "planner_list_buckets":
        return await handleListBuckets(args);
      case "planner_get_bucket":
        return await handleGetBucket(args);
      case "planner_create_bucket":
        return await handleCreateBucket(args);
      case "planner_update_bucket":
        return await handleUpdateBucket(args);
      case "planner_delete_bucket":
        return await handleDeleteBucket(args);
      case "planner_get_bucket_progress":
        return await handleGetBucketProgress(args);
      default:
        throw new PlannerError(
          PlannerErrorCode.VALIDATION_ERROR,
          `Unknown bucket tool: ${name}`
        );
    }
  } catch (error) {
    return createErrorResponse(error);
  }
}

function formatBucket(bucket: PlannerBucket) {
  return {
    id: bucket.id,
    name: bucket.name,
    planId: bucket.planId,
    orderHint: bucket.orderHint,
  };
}

async function handleListBuckets(args: Record<string, unknown>) {
  const { plan_id } = listBucketsSchema.parse(args);

  const response = await graphGet<GraphCollection<PlannerBucket>>(
    `/planner/plans/${plan_id}/buckets`
  );

  // Sort buckets by orderHint
  const buckets = response.value.sort((a, b) => {
    if (!a.orderHint || !b.orderHint) return 0;
    return a.orderHint.localeCompare(b.orderHint);
  });

  return createSuccessResponse({
    count: buckets.length,
    buckets: buckets.map(formatBucket),
  });
}

async function handleGetBucket(args: Record<string, unknown>) {
  const { bucket_id } = getBucketSchema.parse(args);

  const bucket = await graphGet<PlannerBucket>(`/planner/buckets/${bucket_id}`);

  // Also get task count for this bucket
  const tasks = await graphGet<GraphCollection<PlannerTask>>(
    `/planner/buckets/${bucket_id}/tasks?$select=id,percentComplete`
  );

  const totalTasks = tasks.value.length;
  const completedTasks = tasks.value.filter((t) => t.percentComplete === 100).length;
  const inProgressTasks = tasks.value.filter(
    (t) => t.percentComplete > 0 && t.percentComplete < 100
  ).length;

  return createSuccessResponse({
    ...formatBucket(bucket),
    taskCount: {
      total: totalTasks,
      completed: completedTasks,
      inProgress: inProgressTasks,
      notStarted: totalTasks - completedTasks - inProgressTasks,
    },
  });
}

async function handleCreateBucket(args: Record<string, unknown>) {
  const { plan_id, name, order_hint } = createBucketSchema.parse(args);

  const bucketData: Record<string, unknown> = {
    planId: plan_id,
    name,
    orderHint: order_hint || " !",
  };

  const newBucket = await graphPost<PlannerBucket>("/planner/buckets", bucketData);

  return createSuccessResponse({
    status: "success",
    message: `Bucket "${name}" created successfully`,
    bucket: formatBucket(newBucket),
  });
}

async function handleUpdateBucket(args: Record<string, unknown>) {
  const { bucket_id, name, order_hint } = updateBucketSchema.parse(args);

  if (!name && !order_hint) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      "At least one field to update must be provided"
    );
  }

  const { data: currentBucket, etag } = await getWithEtag<PlannerBucket>(
    `/planner/buckets/${bucket_id}`
  );

  const updates: Record<string, unknown> = {};
  if (name !== undefined) updates.name = name;
  if (order_hint !== undefined) updates.orderHint = order_hint;

  await graphPatch(`/planner/buckets/${bucket_id}`, updates, etag);

  return createSuccessResponse({
    status: "success",
    message: "Bucket updated successfully",
    bucket: {
      id: bucket_id,
      name: name || currentBucket.name,
    },
  });
}

async function handleDeleteBucket(args: Record<string, unknown>) {
  const { bucket_id } = deleteBucketSchema.parse(args);

  const { data: bucket, etag } = await getWithEtag<PlannerBucket>(
    `/planner/buckets/${bucket_id}`
  );

  await graphDelete(`/planner/buckets/${bucket_id}`, etag);

  return createSuccessResponse({
    status: "success",
    message: `Bucket "${bucket.name}" deleted successfully`,
  });
}

async function handleGetBucketProgress(args: Record<string, unknown>) {
  const { bucket_id } = getBucketProgressSchema.parse(args);

  const [bucket, tasksResponse] = await Promise.all([
    graphGet<PlannerBucket>(`/planner/buckets/${bucket_id}`),
    graphGet<GraphCollection<PlannerTask>>(
      `/planner/buckets/${bucket_id}/tasks?$select=id,title,percentComplete,dueDateTime`
    ),
  ]);

  const tasks = tasksResponse.value;
  const now = new Date();

  const stats = {
    total: tasks.length,
    completed: 0,
    inProgress: 0,
    notStarted: 0,
    overdue: 0,
  };

  const overdueTasks: Array<{ id: string; title: string; dueDateTime: string }> = [];

  for (const task of tasks) {
    if (task.percentComplete === 100) {
      stats.completed++;
    } else if (task.percentComplete > 0) {
      stats.inProgress++;
    } else {
      stats.notStarted++;
    }

    if (task.dueDateTime && task.percentComplete < 100) {
      const dueDate = new Date(task.dueDateTime);
      if (dueDate < now) {
        stats.overdue++;
        overdueTasks.push({
          id: task.id,
          title: task.title,
          dueDateTime: task.dueDateTime,
        });
      }
    }
  }

  const completionRate =
    stats.total > 0 ? Math.round((stats.completed / stats.total) * 100) : 0;

  return createSuccessResponse({
    bucket: formatBucket(bucket),
    progress: {
      ...stats,
      completionRate: `${completionRate}%`,
    },
    overdueTasks: overdueTasks.slice(0, 10), // Return first 10 overdue tasks
  });
}
