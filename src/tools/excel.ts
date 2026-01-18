import { z } from "zod";
import path from "path";
import { graphGet, ensureAuthenticated } from "../graph/index.js";
import type {
  PlannerTask,
  PlannerBucket,
  GraphCollection,
} from "../graph/types.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import { createSuccessResponse } from "../utils/helpers.js";
import {
  exportPlanToExcel,
  exportTasksToExcel,
  createImportTemplate,
  workbookToBase64,
  saveWorkbook,
  validateImportFile,
  importTasksFromExcel,
  bulkUpdateFromExcel,
} from "../excel/index.js";

// Input schemas
const exportPlanSchema = z.object({
  plan_id: z.string().describe("The ID of the plan to export"),
  output_path: z.string().optional().describe("File path to save the Excel file (optional, returns base64 if not provided)"),
  include_details: z.boolean().optional().default(true).describe("Include task descriptions"),
  include_checklists: z.boolean().optional().default(true).describe("Include checklist items"),
});

const exportTasksSchema = z.object({
  plan_id: z.string().optional().describe("Filter by plan ID"),
  bucket_id: z.string().optional().describe("Filter by bucket ID"),
  output_path: z.string().optional().describe("File path to save the Excel file"),
  include_completed: z.boolean().optional().default(true).describe("Include completed tasks"),
});

const exportMyTasksSchema = z.object({
  output_path: z.string().optional().describe("File path to save the Excel file"),
  include_completed: z.boolean().optional().default(false).describe("Include completed tasks"),
});

const getTemplateSchema = z.object({
  template_type: z.enum(["tasks", "bulk"]).describe("Type of template: 'tasks' for import, 'bulk' for bulk update"),
  output_path: z.string().optional().describe("File path to save the template"),
});

const validateImportSchema = z.object({
  file_path: z.string().describe("Path to the Excel file to validate"),
  template_type: z.enum(["tasks", "bulk"]).describe("Expected template type"),
});

const importTasksSchema = z.object({
  file_path: z.string().describe("Path to the Excel file"),
  plan_id: z.string().describe("ID of the plan to import tasks into"),
  bucket_id: z.string().optional().describe("Default bucket for tasks without bucket specified"),
  dry_run: z.boolean().optional().default(false).describe("Validate without actually creating tasks"),
});

const bulkUpdateSchema = z.object({
  file_path: z.string().describe("Path to the Excel file with updates"),
  dry_run: z.boolean().optional().default(false).describe("Validate without actually updating"),
});

const importPlanStructureSchema = z.object({
  file_path: z.string().describe("Path to the Excel file"),
  group_id: z.string().describe("ID of the Microsoft 365 group to create plan in"),
  plan_title: z.string().optional().describe("Title for the new plan (uses filename if not provided)"),
});

/**
 * Excel tool definitions
 */
export const excelTools = [
  {
    name: "planner_export_plan_to_excel",
    description: "Export a complete plan to Excel with all tasks, buckets, and details.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "The ID of the plan to export" },
        output_path: { type: "string", description: "File path to save (optional)" },
        include_details: { type: "boolean", description: "Include task descriptions" },
        include_checklists: { type: "boolean", description: "Include checklist items" },
      },
      required: ["plan_id"],
    },
  },
  {
    name: "planner_export_tasks_to_excel",
    description: "Export tasks to Excel with optional filtering by plan or bucket.",
    inputSchema: {
      type: "object" as const,
      properties: {
        plan_id: { type: "string", description: "Filter by plan ID" },
        bucket_id: { type: "string", description: "Filter by bucket ID" },
        output_path: { type: "string", description: "File path to save" },
        include_completed: { type: "boolean", description: "Include completed tasks" },
      },
      required: [],
    },
  },
  {
    name: "planner_export_my_tasks_to_excel",
    description: "Export all tasks assigned to me to Excel.",
    inputSchema: {
      type: "object" as const,
      properties: {
        output_path: { type: "string", description: "File path to save" },
        include_completed: { type: "boolean", description: "Include completed tasks" },
      },
      required: [],
    },
  },
  {
    name: "planner_get_export_template",
    description: "Get an empty Excel template for importing tasks or bulk updates.",
    inputSchema: {
      type: "object" as const,
      properties: {
        template_type: {
          type: "string",
          enum: ["tasks", "bulk"],
          description: "Type: 'tasks' for import, 'bulk' for updates",
        },
        output_path: { type: "string", description: "File path to save template" },
      },
      required: ["template_type"],
    },
  },
  {
    name: "planner_validate_import_file",
    description: "Validate an Excel file before importing. Checks structure and data format.",
    inputSchema: {
      type: "object" as const,
      properties: {
        file_path: { type: "string", description: "Path to the Excel file" },
        template_type: {
          type: "string",
          enum: ["tasks", "bulk"],
          description: "Expected template type",
        },
      },
      required: ["file_path", "template_type"],
    },
  },
  {
    name: "planner_import_tasks_from_excel",
    description: "Import tasks from an Excel file into a plan. Use validate first to check the file.",
    inputSchema: {
      type: "object" as const,
      properties: {
        file_path: { type: "string", description: "Path to the Excel file" },
        plan_id: { type: "string", description: "ID of the plan to import into" },
        bucket_id: { type: "string", description: "Default bucket for new tasks" },
        dry_run: { type: "boolean", description: "Preview without creating tasks" },
      },
      required: ["file_path", "plan_id"],
    },
  },
  {
    name: "planner_bulk_update_from_excel",
    description: "Bulk update existing tasks from an Excel file. Requires task IDs in the file.",
    inputSchema: {
      type: "object" as const,
      properties: {
        file_path: { type: "string", description: "Path to the Excel file" },
        dry_run: { type: "boolean", description: "Preview without updating" },
      },
      required: ["file_path"],
    },
  },
  {
    name: "planner_import_plan_structure",
    description: "Create a new plan and import complete structure from Excel including buckets and tasks.",
    inputSchema: {
      type: "object" as const,
      properties: {
        file_path: { type: "string", description: "Path to the Excel file" },
        group_id: { type: "string", description: "Microsoft 365 group ID for the new plan" },
        plan_title: { type: "string", description: "Title for the new plan" },
      },
      required: ["file_path", "group_id"],
    },
  },
];

/**
 * Handle Excel tool calls
 */
export async function handleExcelTool(
  name: string,
  args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    await ensureAuthenticated();

    switch (name) {
      case "planner_export_plan_to_excel":
        return await handleExportPlan(args);
      case "planner_export_tasks_to_excel":
        return await handleExportTasks(args);
      case "planner_export_my_tasks_to_excel":
        return await handleExportMyTasks(args);
      case "planner_get_export_template":
        return await handleGetTemplate(args);
      case "planner_validate_import_file":
        return await handleValidateImport(args);
      case "planner_import_tasks_from_excel":
        return await handleImportTasks(args);
      case "planner_bulk_update_from_excel":
        return await handleBulkUpdate(args);
      case "planner_import_plan_structure":
        return await handleImportPlanStructure(args);
      default:
        throw new PlannerError(
          PlannerErrorCode.VALIDATION_ERROR,
          `Unknown Excel tool: ${name}`
        );
    }
  } catch (error) {
    return createErrorResponse(error);
  }
}

async function handleExportPlan(args: Record<string, unknown>) {
  const { plan_id, output_path, include_details, include_checklists } =
    exportPlanSchema.parse(args);

  const workbook = await exportPlanToExcel(plan_id, {
    includeDetails: include_details,
    includeChecklists: include_checklists,
  });

  if (output_path) {
    await saveWorkbook(workbook, output_path);
    return createSuccessResponse({
      status: "success",
      message: `Plan exported successfully to ${output_path}`,
      filePath: output_path,
    });
  } else {
    const base64 = await workbookToBase64(workbook);
    return createSuccessResponse({
      status: "success",
      message: "Plan exported successfully",
      format: "base64",
      filename: `plan-export-${plan_id}.xlsx`,
      data: base64,
    });
  }
}

async function handleExportTasks(args: Record<string, unknown>) {
  const { plan_id, bucket_id, output_path, include_completed } =
    exportTasksSchema.parse(args);

  if (!plan_id && !bucket_id) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      "Either plan_id or bucket_id must be provided"
    );
  }

  let tasks: PlannerTask[] = [];
  let bucketMap = new Map<string, string>();

  if (bucket_id) {
    const [tasksResponse, bucket] = await Promise.all([
      graphGet<GraphCollection<PlannerTask>>(`/planner/buckets/${bucket_id}/tasks`),
      graphGet<PlannerBucket>(`/planner/buckets/${bucket_id}`),
    ]);
    tasks = tasksResponse.value;
    bucketMap.set(bucket.id, bucket.name);
  } else if (plan_id) {
    const [tasksResponse, bucketsResponse] = await Promise.all([
      graphGet<GraphCollection<PlannerTask>>(`/planner/plans/${plan_id}/tasks`),
      graphGet<GraphCollection<PlannerBucket>>(`/planner/plans/${plan_id}/buckets`),
    ]);
    tasks = tasksResponse.value;
    bucketMap = new Map(bucketsResponse.value.map((b) => [b.id, b.name]));
  }

  if (!include_completed) {
    tasks = tasks.filter((t) => t.percentComplete < 100);
  }

  const workbook = await exportTasksToExcel(tasks, bucketMap);

  if (output_path) {
    await saveWorkbook(workbook, output_path);
    return createSuccessResponse({
      status: "success",
      message: `${tasks.length} tasks exported to ${output_path}`,
      filePath: output_path,
      taskCount: tasks.length,
    });
  } else {
    const base64 = await workbookToBase64(workbook);
    return createSuccessResponse({
      status: "success",
      message: `${tasks.length} tasks exported`,
      format: "base64",
      filename: "tasks-export.xlsx",
      data: base64,
      taskCount: tasks.length,
    });
  }
}

async function handleExportMyTasks(args: Record<string, unknown>) {
  const { output_path, include_completed } = exportMyTasksSchema.parse(args);

  const response = await graphGet<GraphCollection<PlannerTask>>("/me/planner/tasks");
  let tasks = response.value;

  if (!include_completed) {
    tasks = tasks.filter((t) => t.percentComplete < 100);
  }

  // Create empty bucket map (we don't have bucket names for cross-plan view)
  const bucketMap = new Map<string, string>();

  const workbook = await exportTasksToExcel(tasks, bucketMap);

  if (output_path) {
    await saveWorkbook(workbook, output_path);
    return createSuccessResponse({
      status: "success",
      message: `${tasks.length} of your tasks exported to ${output_path}`,
      filePath: output_path,
      taskCount: tasks.length,
    });
  } else {
    const base64 = await workbookToBase64(workbook);
    return createSuccessResponse({
      status: "success",
      message: `${tasks.length} of your tasks exported`,
      format: "base64",
      filename: "my-tasks-export.xlsx",
      data: base64,
      taskCount: tasks.length,
    });
  }
}

async function handleGetTemplate(args: Record<string, unknown>) {
  const { template_type, output_path } = getTemplateSchema.parse(args);

  const workbook = createImportTemplate(template_type);

  if (output_path) {
    await saveWorkbook(workbook, output_path);
    return createSuccessResponse({
      status: "success",
      message: `Template saved to ${output_path}`,
      filePath: output_path,
      templateType: template_type,
    });
  } else {
    const base64 = await workbookToBase64(workbook);
    return createSuccessResponse({
      status: "success",
      message: "Template generated",
      format: "base64",
      filename: `${template_type}-template.xlsx`,
      data: base64,
      templateType: template_type,
    });
  }
}

async function handleValidateImport(args: Record<string, unknown>) {
  const { file_path, template_type } = validateImportSchema.parse(args);

  const result = await validateImportFile(file_path, template_type);

  return createSuccessResponse({
    valid: result.valid,
    rowCount: result.rowCount,
    errors: result.errors,
    warnings: result.warnings,
    summary: result.valid
      ? `File is valid with ${result.rowCount} rows to process`
      : `File has ${result.errors.length} errors that must be fixed`,
  });
}

async function handleImportTasks(args: Record<string, unknown>) {
  const { file_path, plan_id, bucket_id, dry_run } = importTasksSchema.parse(args);

  // Validate first
  const validation = await validateImportFile(file_path, "tasks");
  if (!validation.valid) {
    return createSuccessResponse({
      status: "validation_failed",
      errors: validation.errors,
      message: "File validation failed. Fix errors before importing.",
    });
  }

  const result = await importTasksFromExcel(file_path, plan_id, bucket_id, dry_run);

  return createSuccessResponse({
    status: dry_run ? "dry_run_complete" : "import_complete",
    success: result.success,
    failed: result.failed,
    skipped: result.skipped,
    errors: result.errors,
    createdTasks: result.createdTasks,
    message: dry_run
      ? `Dry run: ${result.success} tasks would be created`
      : `Import complete: ${result.success} created, ${result.failed} failed`,
  });
}

async function handleBulkUpdate(args: Record<string, unknown>) {
  const { file_path, dry_run } = bulkUpdateSchema.parse(args);

  // Validate first
  const validation = await validateImportFile(file_path, "bulk");
  if (!validation.valid) {
    return createSuccessResponse({
      status: "validation_failed",
      errors: validation.errors,
      message: "File validation failed. Fix errors before updating.",
    });
  }

  const result = await bulkUpdateFromExcel(file_path, dry_run);

  return createSuccessResponse({
    status: dry_run ? "dry_run_complete" : "update_complete",
    success: result.success,
    failed: result.failed,
    errors: result.errors,
    message: dry_run
      ? `Dry run: ${result.success} tasks would be updated`
      : `Update complete: ${result.success} updated, ${result.failed} failed`,
  });
}

async function handleImportPlanStructure(args: Record<string, unknown>) {
  const { file_path, group_id, plan_title } = importPlanStructureSchema.parse(args);

  // For plan structure import, we first create the plan, then import tasks
  const { graphPost } = await import("../graph/index.js");

  // Determine plan title from file name if not provided
  const title = plan_title || path.basename(file_path, path.extname(file_path));

  // Create the plan
  const newPlan = await graphPost<{ id: string; title: string }>("/planner/plans", {
    title,
    container: {
      url: `https://graph.microsoft.com/v1.0/groups/${group_id}`,
      type: "group",
    },
  });

  // Now import tasks into the new plan
  const importResult = await importTasksFromExcel(file_path, newPlan.id);

  return createSuccessResponse({
    status: "success",
    message: `Plan "${title}" created and ${importResult.success} tasks imported`,
    plan: {
      id: newPlan.id,
      title: newPlan.title,
    },
    import: {
      success: importResult.success,
      failed: importResult.failed,
      errors: importResult.errors,
    },
  });
}
