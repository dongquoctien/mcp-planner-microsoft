import { z } from "zod";
import {
  graphGet,
  graphPatch,
  getWithEtag,
  ensureAuthenticated,
} from "../graph/index.js";
import type {
  PlannerPlanDetails,
  PlannerTask,
} from "../graph/types.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import { createSuccessResponse } from "../utils/helpers.js";

// Input schemas
const getPlanCategoriesSchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
});

const updatePlanCategoriesSchema = z.object({
  plan_id: z.string().describe("The ID of the plan"),
  categories: z
    .record(z.string().nullable())
    .describe("Category descriptions (category1-category25). Set to null to clear."),
});

const setTaskLabelsSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  labels: z
    .array(z.string())
    .describe("Array of category names to apply (category1-category25)"),
});

const addTaskLabelSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  label: z.string().describe("Category name to add (category1-category25)"),
});

const removeTaskLabelSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  label: z.string().describe("Category name to remove"),
});

/**
 * Label tool definitions
 */
export const labelTools = [
  {
    name: "planner_get_plan_categories",
    description:
      "Get the label/category definitions for a plan. Labels are named category1 through category25.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "The ID of the plan" },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_update_plan_categories",
    description:
      "Update label/category names for a plan. Define what each category (category1-category25) represents.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "The ID of the plan" },
        categories: {
          type: "object",
          description:
            "Object with category keys (category1-category25) and their display names. Set value to null to clear.",
          additionalProperties: { type: "string" },
        },
      },
      required: ["plan_id", "categories"],
    },
  },
  {
    name: "planner_set_task_labels",
    description:
      "Set labels on a task. Replaces all existing labels with the provided list.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        labels: {
          type: "array",
          items: { type: "string" },
          description: "Array of category names to apply (category1-category25)",
        },
      },
      required: ["task_id", "labels"],
    },
  },
  {
    name: "planner_add_task_label",
    description: "Add a single label to a task without affecting other labels.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        label: {
          type: "string",
          description: "Category name to add (category1-category25)",
        },
      },
      required: ["task_id", "label"],
    },
  },
  {
    name: "planner_remove_task_label",
    description: "Remove a single label from a task.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        label: { type: "string", description: "Category name to remove" },
      },
      required: ["task_id", "label"],
    },
  },
];

/**
 * Handle label tool calls
 */
export async function handleLabelTool(
  name: string,
  args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    await ensureAuthenticated();

    switch (name) {
      case "planner_get_plan_categories":
        return await handleGetPlanCategories(args);
      case "planner_update_plan_categories":
        return await handleUpdatePlanCategories(args);
      case "planner_set_task_labels":
        return await handleSetTaskLabels(args);
      case "planner_add_task_label":
        return await handleAddTaskLabel(args);
      case "planner_remove_task_label":
        return await handleRemoveTaskLabel(args);
      default:
        throw new PlannerError(
          PlannerErrorCode.VALIDATION_ERROR,
          `Unknown label tool: ${name}`
        );
    }
  } catch (error) {
    return createErrorResponse(error);
  }
}

// Valid category names
const VALID_CATEGORIES = Array.from({ length: 25 }, (_, i) => `category${i + 1}`);

function validateCategoryName(name: string): boolean {
  return VALID_CATEGORIES.includes(name);
}

async function handleGetPlanCategories(args: Record<string, unknown>) {
  const { plan_id } = getPlanCategoriesSchema.parse(args);

  const details = await graphGet<PlannerPlanDetails>(
    `/planner/plans/${plan_id}/details`
  );

  // Build list of defined categories
  const categories: Array<{ name: string; description: string }> = [];
  const allCategories: Record<string, string | null> = {};

  if (details.categoryDescriptions) {
    for (const [key, value] of Object.entries(details.categoryDescriptions)) {
      allCategories[key] = value;
      if (value) {
        categories.push({ name: key, description: value });
      }
    }
  }

  return createSuccessResponse({
    planId: plan_id,
    definedCategories: categories,
    allCategories,
    hint: "Use category names (category1-category25) when setting task labels",
  });
}

async function handleUpdatePlanCategories(args: Record<string, unknown>) {
  const { plan_id, categories } = updatePlanCategoriesSchema.parse(args);

  // Validate category names
  for (const key of Object.keys(categories)) {
    if (!validateCategoryName(key)) {
      throw new PlannerError(
        PlannerErrorCode.VALIDATION_ERROR,
        `Invalid category name: ${key}. Must be category1 through category25.`
      );
    }
  }

  const { etag } = await getWithEtag<PlannerPlanDetails>(
    `/planner/plans/${plan_id}/details`
  );

  await graphPatch(
    `/planner/plans/${plan_id}/details`,
    { categoryDescriptions: categories },
    etag
  );

  return createSuccessResponse({
    status: "success",
    message: "Plan categories updated successfully",
    updatedCategories: Object.keys(categories),
  });
}

async function handleSetTaskLabels(args: Record<string, unknown>) {
  const { task_id, labels } = setTaskLabelsSchema.parse(args);

  // Validate all labels
  for (const label of labels) {
    if (!validateCategoryName(label)) {
      throw new PlannerError(
        PlannerErrorCode.VALIDATION_ERROR,
        `Invalid label name: ${label}. Must be category1 through category25.`
      );
    }
  }

  const { data: task, etag } = await getWithEtag<PlannerTask>(
    `/planner/tasks/${task_id}`
  );

  // Build appliedCategories - first clear all, then set new ones
  const appliedCategories: Record<string, boolean> = {};

  // Clear existing categories
  if (task.appliedCategories) {
    for (const key of Object.keys(task.appliedCategories)) {
      appliedCategories[key] = false;
    }
  }

  // Set new categories
  for (const label of labels) {
    appliedCategories[label] = true;
  }

  await graphPatch(`/planner/tasks/${task_id}`, { appliedCategories }, etag);

  return createSuccessResponse({
    status: "success",
    message: "Task labels updated successfully",
    labels,
  });
}

async function handleAddTaskLabel(args: Record<string, unknown>) {
  const { task_id, label } = addTaskLabelSchema.parse(args);

  if (!validateCategoryName(label)) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      `Invalid label name: ${label}. Must be category1 through category25.`
    );
  }

  const { data: task, etag } = await getWithEtag<PlannerTask>(
    `/planner/tasks/${task_id}`
  );

  // Check if already applied
  if (task.appliedCategories?.[label]) {
    return createSuccessResponse({
      status: "already_applied",
      message: `Label ${label} is already applied to this task`,
    });
  }

  const appliedCategories: Record<string, boolean> = {
    [label]: true,
  };

  await graphPatch(`/planner/tasks/${task_id}`, { appliedCategories }, etag);

  return createSuccessResponse({
    status: "success",
    message: `Label ${label} added to task`,
  });
}

async function handleRemoveTaskLabel(args: Record<string, unknown>) {
  const { task_id, label } = removeTaskLabelSchema.parse(args);

  if (!validateCategoryName(label)) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      `Invalid label name: ${label}. Must be category1 through category25.`
    );
  }

  const { data: task, etag } = await getWithEtag<PlannerTask>(
    `/planner/tasks/${task_id}`
  );

  // Check if applied
  if (!task.appliedCategories?.[label]) {
    return createSuccessResponse({
      status: "not_applied",
      message: `Label ${label} is not applied to this task`,
    });
  }

  const appliedCategories: Record<string, boolean> = {
    [label]: false,
  };

  await graphPatch(`/planner/tasks/${task_id}`, { appliedCategories }, etag);

  return createSuccessResponse({
    status: "success",
    message: `Label ${label} removed from task`,
  });
}
