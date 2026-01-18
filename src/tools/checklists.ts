import { z } from "zod";
import {
  graphGet,
  graphPatch,
  getWithEtag,
  ensureAuthenticated,
} from "../graph/index.js";
import type { PlannerTaskDetails } from "../graph/types.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import { createSuccessResponse, generateId } from "../utils/helpers.js";

// Input schemas
const addChecklistItemSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  title: z.string().min(1).describe("Title of the checklist item"),
  is_checked: z.boolean().optional().default(false).describe("Whether the item is checked"),
});

const updateChecklistItemSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  item_id: z.string().describe("The ID of the checklist item"),
  title: z.string().min(1).optional().describe("New title for the item"),
  is_checked: z.boolean().optional().describe("New checked state"),
});

const deleteChecklistItemSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
  item_id: z.string().describe("The ID of the checklist item to delete"),
});

const listChecklistItemsSchema = z.object({
  task_id: z.string().describe("The ID of the task"),
});

/**
 * Checklist tool definitions
 */
export const checklistTools = [
  {
    name: "planner_add_checklist_item",
    description: "Add a new checklist item to a task.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        title: { type: "string", description: "Title of the checklist item" },
        is_checked: {
          type: "boolean",
          description: "Whether the item is already checked (default: false)",
        },
      },
      required: ["task_id", "title"],
    },
  },
  {
    name: "planner_update_checklist_item",
    description: "Update a checklist item's title or checked state.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        item_id: { type: "string", description: "The ID of the checklist item" },
        title: { type: "string", description: "New title for the item" },
        is_checked: { type: "boolean", description: "New checked state" },
      },
      required: ["task_id", "item_id"],
    },
  },
  {
    name: "planner_delete_checklist_item",
    description: "Delete a checklist item from a task.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
        item_id: { type: "string", description: "The ID of the checklist item" },
      },
      required: ["task_id", "item_id"],
    },
  },
  {
    name: "planner_list_checklist_items",
    description: "List all checklist items in a task.",
    inputSchema: {
      type: "object" as const,
      properties: {
        task_id: { type: "string", description: "The ID of the task" },
      },
      required: ["task_id"],
    },
  },
];

/**
 * Handle checklist tool calls
 */
export async function handleChecklistTool(
  name: string,
  args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    await ensureAuthenticated();

    switch (name) {
      case "planner_add_checklist_item":
        return await handleAddChecklistItem(args);
      case "planner_update_checklist_item":
        return await handleUpdateChecklistItem(args);
      case "planner_delete_checklist_item":
        return await handleDeleteChecklistItem(args);
      case "planner_list_checklist_items":
        return await handleListChecklistItems(args);
      default:
        throw new PlannerError(
          PlannerErrorCode.VALIDATION_ERROR,
          `Unknown checklist tool: ${name}`
        );
    }
  } catch (error) {
    return createErrorResponse(error);
  }
}

async function handleAddChecklistItem(args: Record<string, unknown>) {
  const { task_id, title, is_checked } = addChecklistItemSchema.parse(args);

  const { etag } = await getWithEtag<PlannerTaskDetails>(
    `/planner/tasks/${task_id}/details`
  );

  // Generate new item ID and add to checklist
  const itemId = generateId();
  const checklist: Record<string, unknown> = {
    [itemId]: {
      "@odata.type": "#microsoft.graph.plannerChecklistItem",
      title,
      isChecked: is_checked,
    },
  };

  await graphPatch(`/planner/tasks/${task_id}/details`, { checklist }, etag);

  return createSuccessResponse({
    status: "success",
    message: "Checklist item added successfully",
    item: {
      id: itemId,
      title,
      isChecked: is_checked,
    },
  });
}

async function handleUpdateChecklistItem(args: Record<string, unknown>) {
  const { task_id, item_id, title, is_checked } = updateChecklistItemSchema.parse(args);

  if (title === undefined && is_checked === undefined) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      "At least one field to update must be provided (title or is_checked)"
    );
  }

  const { data: details, etag } = await getWithEtag<PlannerTaskDetails>(
    `/planner/tasks/${task_id}/details`
  );

  const existingItem = details.checklist?.[item_id];
  if (!existingItem) {
    throw new PlannerError(
      PlannerErrorCode.NOT_FOUND,
      `Checklist item ${item_id} not found`
    );
  }

  // Build update with only changed fields
  const itemUpdate: Record<string, unknown> = {
    "@odata.type": "#microsoft.graph.plannerChecklistItem",
  };
  if (title !== undefined) itemUpdate.title = title;
  if (is_checked !== undefined) itemUpdate.isChecked = is_checked;

  const checklist: Record<string, unknown> = {
    [item_id]: itemUpdate,
  };

  await graphPatch(`/planner/tasks/${task_id}/details`, { checklist }, etag);

  return createSuccessResponse({
    status: "success",
    message: "Checklist item updated successfully",
    item: {
      id: item_id,
      title: title ?? existingItem.title,
      isChecked: is_checked ?? existingItem.isChecked,
    },
  });
}

async function handleDeleteChecklistItem(args: Record<string, unknown>) {
  const { task_id, item_id } = deleteChecklistItemSchema.parse(args);

  const { data: details, etag } = await getWithEtag<PlannerTaskDetails>(
    `/planner/tasks/${task_id}/details`
  );

  if (!details.checklist?.[item_id]) {
    throw new PlannerError(
      PlannerErrorCode.NOT_FOUND,
      `Checklist item ${item_id} not found`
    );
  }

  // Set to null to delete
  const checklist: Record<string, null> = {
    [item_id]: null,
  };

  await graphPatch(`/planner/tasks/${task_id}/details`, { checklist }, etag);

  return createSuccessResponse({
    status: "success",
    message: "Checklist item deleted successfully",
  });
}

async function handleListChecklistItems(args: Record<string, unknown>) {
  const { task_id } = listChecklistItemsSchema.parse(args);

  const details = await graphGet<PlannerTaskDetails>(
    `/planner/tasks/${task_id}/details`
  );

  const items = Object.entries(details.checklist || {}).map(([id, item]) => ({
    id,
    title: item.title,
    isChecked: item.isChecked,
    orderHint: item.orderHint,
  }));

  // Sort by orderHint
  items.sort((a, b) => {
    if (!a.orderHint || !b.orderHint) return 0;
    return a.orderHint.localeCompare(b.orderHint);
  });

  const checkedCount = items.filter((i) => i.isChecked).length;

  return createSuccessResponse({
    taskId: task_id,
    count: items.length,
    checkedCount,
    uncheckedCount: items.length - checkedCount,
    progress: items.length > 0 ? `${Math.round((checkedCount / items.length) * 100)}%` : "0%",
    items,
  });
}
