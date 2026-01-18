import ExcelJS from "exceljs";
import type {
  PlannerPlan,
  PlannerTask,
  PlannerTaskDetails,
  PlannerBucket,
  PlannerPlanDetails,
  GraphCollection,
} from "../graph/types.js";
import { graphGet } from "../graph/index.js";
import {
  ExportOptions,
  PRIORITY_REVERSE_MAP,
  PROGRESS_REVERSE_MAP,
} from "./types.js";

/**
 * Export a complete plan to Excel with multiple sheets
 */
export async function exportPlanToExcel(
  planId: string,
  options: ExportOptions = {}
): Promise<ExcelJS.Workbook> {
  const { includeDetails = true, includeChecklists = true } = options;

  // Fetch all data in parallel
  const [plan, planDetails, bucketsResponse, tasksResponse] = await Promise.all([
    graphGet<PlannerPlan>(`/planner/plans/${planId}`),
    graphGet<PlannerPlanDetails>(`/planner/plans/${planId}/details`),
    graphGet<GraphCollection<PlannerBucket>>(`/planner/plans/${planId}/buckets`),
    graphGet<GraphCollection<PlannerTask>>(`/planner/plans/${planId}/tasks`),
  ]);

  const buckets = bucketsResponse.value;
  const tasks = tasksResponse.value;

  // Fetch task details if needed
  let taskDetailsMap: Map<string, PlannerTaskDetails> = new Map();
  if (includeDetails || includeChecklists) {
    const detailsPromises = tasks.slice(0, 50).map(async (task) => {
      try {
        const details = await graphGet<PlannerTaskDetails>(
          `/planner/tasks/${task.id}/details`
        );
        return { id: task.id, details };
      } catch {
        return { id: task.id, details: null };
      }
    });
    const results = await Promise.all(detailsPromises);
    for (const result of results) {
      if (result.details) {
        taskDetailsMap.set(result.id, result.details);
      }
    }
  }

  // Create workbook
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "MCP Planner Microsoft";
  workbook.created = new Date();

  // Sheet 1: Plan Info
  const planSheet = workbook.addWorksheet("Plan Info");
  planSheet.columns = [
    { header: "Field", key: "field", width: 20 },
    { header: "Value", key: "value", width: 50 },
  ];
  planSheet.addRows([
    { field: "Plan ID", value: plan.id },
    { field: "Plan Title", value: plan.title },
    { field: "Created Date", value: plan.createdDateTime },
    { field: "Owner", value: plan.owner },
    { field: "Total Tasks", value: tasks.length },
    { field: "Total Buckets", value: buckets.length },
  ]);

  // Add category descriptions
  if (planDetails.categoryDescriptions) {
    planSheet.addRow({ field: "", value: "" });
    planSheet.addRow({ field: "Label Categories", value: "" });
    for (const [key, value] of Object.entries(planDetails.categoryDescriptions)) {
      if (value) {
        planSheet.addRow({ field: key, value });
      }
    }
  }

  // Style headers
  planSheet.getRow(1).font = { bold: true };
  planSheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF4472C4" },
  };
  planSheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };

  // Sheet 2: Buckets
  const bucketSheet = workbook.addWorksheet("Buckets");
  bucketSheet.columns = [
    { header: "Bucket ID", key: "id", width: 40 },
    { header: "Bucket Name", key: "name", width: 30 },
    { header: "Task Count", key: "taskCount", width: 15 },
  ];

  // Create bucket map for task lookup
  const bucketMap = new Map(buckets.map((b) => [b.id, b.name]));

  // Count tasks per bucket
  const taskCountByBucket: Record<string, number> = {};
  for (const task of tasks) {
    taskCountByBucket[task.bucketId] = (taskCountByBucket[task.bucketId] || 0) + 1;
  }

  for (const bucket of buckets) {
    bucketSheet.addRow({
      id: bucket.id,
      name: bucket.name,
      taskCount: taskCountByBucket[bucket.id] || 0,
    });
  }

  bucketSheet.getRow(1).font = { bold: true };
  bucketSheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF4472C4" },
  };
  bucketSheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };

  // Sheet 3: Tasks
  const taskSheet = workbook.addWorksheet("Tasks");
  const taskColumns: Partial<ExcelJS.Column>[] = [
    { header: "Task ID", key: "id", width: 40 },
    { header: "Title", key: "title", width: 40 },
    { header: "Bucket", key: "bucket", width: 25 },
    { header: "Priority", key: "priority", width: 12 },
    { header: "Progress", key: "progress", width: 15 },
    { header: "Due Date", key: "dueDate", width: 15 },
    { header: "Start Date", key: "startDate", width: 15 },
    { header: "Assigned To", key: "assignedTo", width: 30 },
    { header: "Labels", key: "labels", width: 30 },
  ];

  if (includeDetails) {
    taskColumns.push({ header: "Description", key: "description", width: 50 });
  }

  if (includeChecklists) {
    taskColumns.push({ header: "Checklist", key: "checklist", width: 50 });
    taskColumns.push({ header: "Checklist Progress", key: "checklistProgress", width: 20 });
  }

  taskSheet.columns = taskColumns;

  for (const task of tasks) {
    const details = taskDetailsMap.get(task.id);
    const assignees = Object.keys(task.assignments || {}).join(", ");
    const labels = Object.keys(task.appliedCategories || {})
      .filter((k) => task.appliedCategories[k])
      .join(", ");

    let checklistItems = "";
    let checklistProgress = "";
    if (includeChecklists && details?.checklist) {
      const items = Object.values(details.checklist);
      checklistItems = items.map((i) => `${i.isChecked ? "☑" : "☐"} ${i.title}`).join("\n");
      const checked = items.filter((i) => i.isChecked).length;
      checklistProgress = `${checked}/${items.length}`;
    }

    const row: Record<string, unknown> = {
      id: task.id,
      title: task.title,
      bucket: bucketMap.get(task.bucketId) || task.bucketId,
      priority: PRIORITY_REVERSE_MAP[task.priority] || "Medium",
      progress: PROGRESS_REVERSE_MAP[task.percentComplete] || `${task.percentComplete}%`,
      dueDate: task.dueDateTime ? new Date(task.dueDateTime) : "",
      startDate: task.startDateTime ? new Date(task.startDateTime) : "",
      assignedTo: assignees,
      labels,
    };

    if (includeDetails) {
      row.description = details?.description || "";
    }

    if (includeChecklists) {
      row.checklist = checklistItems;
      row.checklistProgress = checklistProgress;
    }

    taskSheet.addRow(row);
  }

  // Style task headers
  taskSheet.getRow(1).font = { bold: true };
  taskSheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF4472C4" },
  };
  taskSheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };

  // Set date format for date columns
  taskSheet.getColumn("dueDate").numFmt = "yyyy-mm-dd";
  taskSheet.getColumn("startDate").numFmt = "yyyy-mm-dd";

  return workbook;
}

/**
 * Export tasks to Excel (filtered)
 */
export async function exportTasksToExcel(
  tasks: PlannerTask[],
  bucketMap: Map<string, string>,
  options: ExportOptions = {}
): Promise<ExcelJS.Workbook> {
  const { includeDetails = false } = options;

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "MCP Planner Microsoft";
  workbook.created = new Date();

  const taskSheet = workbook.addWorksheet("Tasks");
  const columns: Partial<ExcelJS.Column>[] = [
    { header: "Task ID", key: "id", width: 40 },
    { header: "Title", key: "title", width: 40 },
    { header: "Bucket", key: "bucket", width: 25 },
    { header: "Priority", key: "priority", width: 12 },
    { header: "Progress", key: "progress", width: 15 },
    { header: "Due Date", key: "dueDate", width: 15 },
    { header: "Assigned To", key: "assignedTo", width: 30 },
    { header: "Labels", key: "labels", width: 30 },
  ];

  if (includeDetails) {
    columns.push({ header: "Description", key: "description", width: 50 });
  }

  taskSheet.columns = columns;

  for (const task of tasks) {
    const assignees = Object.keys(task.assignments || {}).join(", ");
    const labels = Object.keys(task.appliedCategories || {})
      .filter((k) => task.appliedCategories[k])
      .join(", ");

    taskSheet.addRow({
      id: task.id,
      title: task.title,
      bucket: bucketMap.get(task.bucketId) || task.bucketId,
      priority: PRIORITY_REVERSE_MAP[task.priority] || "Medium",
      progress: PROGRESS_REVERSE_MAP[task.percentComplete] || `${task.percentComplete}%`,
      dueDate: task.dueDateTime ? new Date(task.dueDateTime) : "",
      assignedTo: assignees,
      labels,
    });
  }

  // Style headers
  taskSheet.getRow(1).font = { bold: true };
  taskSheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF4472C4" },
  };
  taskSheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };

  taskSheet.getColumn("dueDate").numFmt = "yyyy-mm-dd";

  return workbook;
}

/**
 * Create an import template
 */
export function createImportTemplate(templateType: "tasks" | "bulk"): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "MCP Planner Microsoft";
  workbook.created = new Date();

  if (templateType === "tasks") {
    const sheet = workbook.addWorksheet("Tasks Import");
    sheet.columns = [
      { header: "Title*", key: "title", width: 40 },
      { header: "Bucket", key: "bucket", width: 25 },
      { header: "Assigned To (Email)", key: "assignedTo", width: 30 },
      { header: "Due Date (YYYY-MM-DD)", key: "dueDate", width: 20 },
      { header: "Start Date (YYYY-MM-DD)", key: "startDate", width: 20 },
      { header: "Priority", key: "priority", width: 15 },
      { header: "Progress", key: "progress", width: 15 },
      { header: "Description", key: "description", width: 50 },
      { header: "Labels (comma-separated)", key: "labels", width: 30 },
      { header: "Checklist (pipe-separated)", key: "checklist", width: 40 },
    ];

    // Add example row
    sheet.addRow({
      title: "Example Task",
      bucket: "To Do",
      assignedTo: "user@example.com",
      dueDate: "2024-12-31",
      startDate: "2024-12-01",
      priority: "Medium",
      progress: "Not Started",
      description: "This is an example task description",
      labels: "category1, category2",
      checklist: "Step 1|Step 2|Step 3",
    });

    // Add instructions sheet
    const instructions = workbook.addWorksheet("Instructions");
    instructions.columns = [
      { header: "Field", key: "field", width: 25 },
      { header: "Description", key: "description", width: 60 },
      { header: "Required", key: "required", width: 10 },
    ];
    instructions.addRows([
      { field: "Title", description: "Task title (max 255 characters)", required: "Yes" },
      { field: "Bucket", description: "Bucket name (will be created if not exists)", required: "No" },
      { field: "Assigned To", description: "User email address", required: "No" },
      { field: "Due Date", description: "Format: YYYY-MM-DD", required: "No" },
      { field: "Start Date", description: "Format: YYYY-MM-DD", required: "No" },
      { field: "Priority", description: "Urgent, Important, Medium, or Low", required: "No" },
      { field: "Progress", description: "Not Started, In Progress, or Completed", required: "No" },
      { field: "Description", description: "Task description", required: "No" },
      { field: "Labels", description: "Labels separated by comma (category1-category25)", required: "No" },
      { field: "Checklist", description: "Checklist items separated by pipe (|)", required: "No" },
    ]);

    // Style headers
    sheet.getRow(1).font = { bold: true };
    sheet.getRow(1).fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF4472C4" },
    };
    sheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };

    instructions.getRow(1).font = { bold: true };
  } else {
    // Bulk update template
    const sheet = workbook.addWorksheet("Bulk Update");
    sheet.columns = [
      { header: "Task ID*", key: "taskId", width: 40 },
      { header: "Title", key: "title", width: 40 },
      { header: "Bucket", key: "bucket", width: 25 },
      { header: "Assigned To", key: "assignedTo", width: 30 },
      { header: "Due Date", key: "dueDate", width: 20 },
      { header: "Priority", key: "priority", width: 15 },
      { header: "Progress", key: "progress", width: 15 },
      { header: "Add Labels", key: "addLabels", width: 30 },
      { header: "Remove Labels", key: "removeLabels", width: 30 },
      { header: "Add Checklist", key: "addChecklist", width: 40 },
    ];

    sheet.getRow(1).font = { bold: true };
    sheet.getRow(1).fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF4472C4" },
    };
    sheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  }

  return workbook;
}

/**
 * Convert workbook to base64 string
 */
export async function workbookToBase64(workbook: ExcelJS.Workbook): Promise<string> {
  const buffer = await workbook.xlsx.writeBuffer();
  return Buffer.from(buffer).toString("base64");
}

/**
 * Save workbook to file
 */
export async function saveWorkbook(workbook: ExcelJS.Workbook, filePath: string): Promise<void> {
  await workbook.xlsx.writeFile(filePath);
}
