import { PlannerError, PlannerErrorCode } from "../utils/errors.js";

/**
 * Resource definitions
 */
const resources = [
  {
    uri: "planner://templates/tasks-import",
    name: "Tasks Import Template",
    description: "Excel template for importing tasks",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  },
  {
    uri: "planner://templates/plan-export",
    name: "Plan Export Template",
    description: "Excel template for exporting plans",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  },
  {
    uri: "planner://templates/bulk-update",
    name: "Bulk Update Template",
    description: "Excel template for bulk updating tasks",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  },
];

/**
 * Register all available resources
 */
export function registerResources() {
  return resources;
}

/**
 * Handle resource read requests
 */
export async function handleResourceRead(
  uri: string
): Promise<{ contents: Array<{ uri: string; mimeType: string; text?: string; blob?: string }> }> {
  try {
    // Template resources
    if (uri.startsWith("planner://templates/")) {
      return handleTemplateResource(uri);
    }

    // Dynamic resources (plans, tasks, etc.)
    if (uri.startsWith("planner://plans")) {
      // TODO: Implement dynamic plan resources
      throw new PlannerError(
        PlannerErrorCode.NOT_FOUND,
        "Dynamic resources not yet implemented"
      );
    }

    throw new PlannerError(
      PlannerErrorCode.NOT_FOUND,
      `Unknown resource: ${uri}`
    );
  } catch (error) {
    if (error instanceof PlannerError) {
      throw error;
    }
    throw new PlannerError(
      PlannerErrorCode.GRAPH_ERROR,
      `Failed to read resource: ${error instanceof Error ? error.message : String(error)}`
    );
  }
}

/**
 * Handle template resource requests
 */
function handleTemplateResource(
  uri: string
): { contents: Array<{ uri: string; mimeType: string; text: string }> } {
  const templateName = uri.replace("planner://templates/", "");

  // Return template structure as JSON (actual Excel generation would be done by excel tools)
  const templates: Record<string, unknown> = {
    "tasks-import": {
      name: "Tasks Import Template",
      columns: [
        { name: "Title", required: true, type: "string" },
        { name: "Bucket", required: false, type: "string" },
        { name: "Assigned To", required: false, type: "email" },
        { name: "Due Date", required: false, type: "date", format: "YYYY-MM-DD" },
        { name: "Priority", required: false, type: "enum", values: ["Urgent", "Important", "Medium", "Low"] },
        { name: "Progress", required: false, type: "enum", values: ["Not Started", "In Progress", "Completed"] },
        { name: "Description", required: false, type: "string" },
        { name: "Labels", required: false, type: "string", description: "Comma-separated labels" },
        { name: "Checklist", required: false, type: "string", description: "Pipe-separated checklist items" },
        { name: "Start Date", required: false, type: "date", format: "YYYY-MM-DD" },
      ],
    },
    "plan-export": {
      name: "Plan Export Template",
      sheets: [
        { name: "Plan Info", columns: ["Field", "Value"] },
        { name: "Buckets", columns: ["Bucket ID", "Bucket Name", "Order", "Task Count"] },
        { name: "Tasks", columns: ["Task ID", "Title", "Bucket", "Assigned To", "Due Date", "Priority", "Progress", "Labels", "Checklist Progress", "Description"] },
        { name: "Members", columns: ["User ID", "Name", "Email", "Role"] },
      ],
    },
    "bulk-update": {
      name: "Bulk Update Template",
      columns: [
        { name: "Task ID", required: true, type: "string" },
        { name: "Title", required: false, type: "string" },
        { name: "Bucket", required: false, type: "string" },
        { name: "Assigned To", required: false, type: "email" },
        { name: "Due Date", required: false, type: "date", format: "YYYY-MM-DD" },
        { name: "Priority", required: false, type: "enum", values: ["Urgent", "Important", "Medium", "Low"] },
        { name: "Progress", required: false, type: "enum", values: ["Not Started", "In Progress", "Completed"] },
        { name: "Add Labels", required: false, type: "string" },
        { name: "Remove Labels", required: false, type: "string" },
        { name: "Add Checklist", required: false, type: "string" },
      ],
    },
  };

  const template = templates[templateName];
  if (!template) {
    throw new PlannerError(
      PlannerErrorCode.NOT_FOUND,
      `Template not found: ${templateName}`
    );
  }

  return {
    contents: [
      {
        uri,
        mimeType: "application/json",
        text: JSON.stringify(template, null, 2),
      },
    ],
  };
}
