import ExcelJS from "exceljs";
import type {
  PlannerTask,
  PlannerBucket,
  GraphCollection,
} from "../graph/types.js";
import { graphGet, graphPost, graphPatch, getWithEtag } from "../graph/index.js";
import {
  TaskRow,
  BulkUpdateRow,
  ImportResult,
  ValidationResult,
  PRIORITY_MAP,
  PROGRESS_MAP,
  RATE_LIMITS,
} from "./types.js";
import { generateId } from "../utils/helpers.js";

/**
 * Validate an import file before processing
 */
export async function validateImportFile(
  filePath: string,
  templateType: "tasks" | "bulk"
): Promise<ValidationResult> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const sheet = workbook.worksheets[0];
  if (!sheet) {
    return {
      valid: false,
      rowCount: 0,
      errors: [{ row: 0, column: "", error: "No worksheet found in file" }],
      warnings: [],
    };
  }

  const errors: ValidationResult["errors"] = [];
  const warnings: ValidationResult["warnings"] = [];

  // Get headers from first row
  const headers: string[] = [];
  sheet.getRow(1).eachCell((cell, colNumber) => {
    headers[colNumber] = String(cell.value || "").toLowerCase().replace("*", "").trim();
  });

  // Validate required columns based on template type
  const requiredColumns = templateType === "tasks" ? ["title"] : ["taskid"];
  for (const required of requiredColumns) {
    if (!headers.includes(required)) {
      errors.push({
        row: 1,
        column: required,
        error: `Required column "${required}" not found`,
      });
    }
  }

  if (errors.length > 0) {
    return { valid: false, rowCount: 0, errors, warnings };
  }

  // Validate data rows
  const titleCol = headers.indexOf("title") + 1;
  const taskIdCol = headers.indexOf("taskid") + 1;
  const dueDateCol = headers.indexOf("duedate") + 1 || headers.indexOf("due date (yyyy-mm-dd)") + 1;
  const priorityCol = headers.indexOf("priority") + 1;
  const progressCol = headers.indexOf("progress") + 1;

  let rowCount = 0;

  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return; // Skip header row

    const rowData: Record<string, unknown> = {};
    row.eachCell((cell, colNumber) => {
      rowData[headers[colNumber]] = cell.value;
    });

    // Check if row is empty
    const hasData = Object.values(rowData).some((v) => v !== null && v !== undefined && v !== "");
    if (!hasData) return;

    rowCount++;

    // Validate required fields
    if (templateType === "tasks") {
      const title = row.getCell(titleCol).value;
      if (!title || String(title).trim() === "") {
        errors.push({ row: rowNumber, column: "Title", error: "Title is required" });
      } else if (String(title).length > 255) {
        errors.push({ row: rowNumber, column: "Title", error: "Title exceeds 255 characters" });
      }
    } else {
      const taskId = row.getCell(taskIdCol).value;
      if (!taskId || String(taskId).trim() === "") {
        errors.push({ row: rowNumber, column: "Task ID", error: "Task ID is required" });
      }
    }

    // Validate date format
    if (dueDateCol > 0) {
      const dueDateValue = row.getCell(dueDateCol).value;
      if (dueDateValue) {
        if (dueDateValue instanceof Date) {
          // Valid date object
        } else {
          const dateStr = String(dueDateValue);
          if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
            warnings.push({
              row: rowNumber,
              column: "Due Date",
              warning: "Date format should be YYYY-MM-DD",
            });
          }
        }
      }
    }

    // Validate priority
    if (priorityCol > 0) {
      const priorityValue = row.getCell(priorityCol).value;
      if (priorityValue) {
        const priority = String(priorityValue).trim();
        if (!["Urgent", "Important", "Medium", "Low"].includes(priority)) {
          warnings.push({
            row: rowNumber,
            column: "Priority",
            warning: `Invalid priority "${priority}". Use: Urgent, Important, Medium, or Low`,
          });
        }
      }
    }

    // Validate progress
    if (progressCol > 0) {
      const progressValue = row.getCell(progressCol).value;
      if (progressValue) {
        const progress = String(progressValue).trim();
        if (!["Not Started", "In Progress", "Completed"].includes(progress)) {
          warnings.push({
            row: rowNumber,
            column: "Progress",
            warning: `Invalid progress "${progress}". Use: Not Started, In Progress, or Completed`,
          });
        }
      }
    }
  });

  // Check row limit
  if (rowCount > RATE_LIMITS.maxRowsPerImport) {
    errors.push({
      row: 0,
      column: "",
      error: `File contains ${rowCount} rows, exceeds maximum of ${RATE_LIMITS.maxRowsPerImport}`,
    });
  }

  return {
    valid: errors.length === 0,
    rowCount,
    errors,
    warnings,
  };
}

/**
 * Import tasks from Excel file
 */
export async function importTasksFromExcel(
  filePath: string,
  planId: string,
  bucketId?: string,
  dryRun: boolean = false
): Promise<ImportResult> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const sheet = workbook.worksheets[0];
  if (!sheet) {
    return {
      success: 0,
      failed: 0,
      skipped: 0,
      errors: [{ row: 0, error: "No worksheet found" }],
    };
  }

  // Get existing buckets
  const bucketsResponse = await graphGet<GraphCollection<PlannerBucket>>(
    `/planner/plans/${planId}/buckets`
  );
  const bucketMap = new Map(bucketsResponse.value.map((b) => [b.name.toLowerCase(), b.id]));

  // Parse headers
  const headers: string[] = [];
  sheet.getRow(1).eachCell((cell, colNumber) => {
    headers[colNumber] = String(cell.value || "").toLowerCase().replace("*", "").replace(/\s*\([^)]*\)/g, "").trim();
  });

  // Parse rows
  const tasks: Array<{ row: number; data: TaskRow }> = [];

  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;

    const rowData: Record<string, unknown> = {};
    row.eachCell((cell, colNumber) => {
      const header = headers[colNumber];
      if (header) {
        rowData[header] = cell.value;
      }
    });

    // Skip empty rows
    if (!rowData.title || String(rowData.title).trim() === "") return;

    const taskRow: TaskRow = {
      title: String(rowData.title).trim(),
      bucket: rowData.bucket ? String(rowData.bucket).trim() : undefined,
      assignedTo: rowData["assigned to"] || rowData.assignedto ? String(rowData["assigned to"] || rowData.assignedto).trim() : undefined,
      dueDate: (rowData["due date"] || rowData.duedate) as string | Date | undefined,
      startDate: (rowData["start date"] || rowData.startdate) as string | Date | undefined,
      priority: rowData.priority as TaskRow["priority"],
      progress: rowData.progress as TaskRow["progress"],
      description: rowData.description ? String(rowData.description) : undefined,
      labels: rowData.labels ? String(rowData.labels) : undefined,
      checklist: rowData.checklist ? String(rowData.checklist) : undefined,
    };

    tasks.push({ row: rowNumber, data: taskRow });
  });

  if (dryRun) {
    return {
      success: tasks.length,
      failed: 0,
      skipped: 0,
      errors: [],
      createdTasks: tasks.map((t) => ({ id: "dry-run", title: t.data.title })),
    };
  }

  // Create tasks with rate limiting
  const result: ImportResult = {
    success: 0,
    failed: 0,
    skipped: 0,
    errors: [],
    createdTasks: [],
  };

  // Create buckets that don't exist
  const bucketsToCreate = new Set<string>();
  for (const task of tasks) {
    if (task.data.bucket && !bucketMap.has(task.data.bucket.toLowerCase())) {
      bucketsToCreate.add(task.data.bucket);
    }
  }

  for (const bucketName of bucketsToCreate) {
    try {
      const newBucket = await graphPost<PlannerBucket>("/planner/buckets", {
        planId,
        name: bucketName,
        orderHint: " !",
      });
      bucketMap.set(bucketName.toLowerCase(), newBucket.id);
      await delay(250); // Rate limit
    } catch (error) {
      // Continue even if bucket creation fails
    }
  }

  // Process tasks in batches
  const batches = chunk(tasks, RATE_LIMITS.batchSize);

  for (const batch of batches) {
    for (const task of batch) {
      try {
        // Build task data
        const taskData: Record<string, unknown> = {
          planId,
          title: task.data.title,
        };

        // Set bucket
        if (task.data.bucket) {
          const taskBucketId = bucketMap.get(task.data.bucket.toLowerCase());
          if (taskBucketId) {
            taskData.bucketId = taskBucketId;
          }
        } else if (bucketId) {
          taskData.bucketId = bucketId;
        }

        // Set dates
        if (task.data.dueDate) {
          const dueDate = task.data.dueDate instanceof Date
            ? task.data.dueDate.toISOString()
            : `${task.data.dueDate}T00:00:00Z`;
          taskData.dueDateTime = dueDate;
        }

        if (task.data.startDate) {
          const startDate = task.data.startDate instanceof Date
            ? task.data.startDate.toISOString()
            : `${task.data.startDate}T00:00:00Z`;
          taskData.startDateTime = startDate;
        }

        // Set priority
        if (task.data.priority && PRIORITY_MAP[task.data.priority]) {
          taskData.priority = PRIORITY_MAP[task.data.priority];
        }

        // Set progress
        if (task.data.progress && PROGRESS_MAP[task.data.progress] !== undefined) {
          taskData.percentComplete = PROGRESS_MAP[task.data.progress];
        }

        // Set labels
        if (task.data.labels) {
          const labels = task.data.labels.split(",").map((l) => l.trim());
          const appliedCategories: Record<string, boolean> = {};
          for (const label of labels) {
            if (label.match(/^category\d+$/)) {
              appliedCategories[label] = true;
            }
          }
          if (Object.keys(appliedCategories).length > 0) {
            taskData.appliedCategories = appliedCategories;
          }
        }

        // Create task
        const newTask = await graphPost<PlannerTask>("/planner/tasks", taskData);
        result.success++;
        result.createdTasks!.push({ id: newTask.id, title: newTask.title });

        // Add description and checklist via task details
        if (task.data.description || task.data.checklist) {
          await delay(100);
          try {
            const { etag } = await getWithEtag<Record<string, unknown>>(
              `/planner/tasks/${newTask.id}/details`
            );

            const updates: Record<string, unknown> = {};
            if (task.data.description) {
              updates.description = task.data.description;
            }

            if (task.data.checklist) {
              const items = task.data.checklist.split("|").map((i) => i.trim());
              const checklist: Record<string, unknown> = {};
              for (const item of items) {
                if (item) {
                  const id = generateId();
                  checklist[id] = {
                    "@odata.type": "#microsoft.graph.plannerChecklistItem",
                    title: item,
                    isChecked: false,
                  };
                }
              }
              updates.checklist = checklist;
            }

            await graphPatch(`/planner/tasks/${newTask.id}/details`, updates, etag);
          } catch {
            // Continue even if details update fails
          }
        }

      } catch (error) {
        result.failed++;
        result.errors.push({
          row: task.row,
          error: error instanceof Error ? error.message : String(error),
        });
      }

      await delay(250); // Rate limit between tasks
    }

    await delay(RATE_LIMITS.delayBetweenBatches);
  }

  return result;
}

/**
 * Bulk update tasks from Excel
 */
export async function bulkUpdateFromExcel(
  filePath: string,
  dryRun: boolean = false
): Promise<ImportResult> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const sheet = workbook.worksheets[0];
  if (!sheet) {
    return {
      success: 0,
      failed: 0,
      skipped: 0,
      errors: [{ row: 0, error: "No worksheet found" }],
    };
  }

  // Parse headers
  const headers: string[] = [];
  sheet.getRow(1).eachCell((cell, colNumber) => {
    headers[colNumber] = String(cell.value || "").toLowerCase().replace("*", "").trim();
  });

  // Parse rows
  const updates: Array<{ row: number; data: BulkUpdateRow }> = [];

  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;

    const rowData: Record<string, unknown> = {};
    row.eachCell((cell, colNumber) => {
      const header = headers[colNumber];
      if (header) {
        rowData[header] = cell.value;
      }
    });

    const taskId = rowData["task id"] || rowData.taskid;
    if (!taskId || String(taskId).trim() === "") return;

    const updateRow: BulkUpdateRow = {
      taskId: String(taskId).trim(),
      title: rowData.title ? String(rowData.title) : undefined,
      bucket: rowData.bucket ? String(rowData.bucket) : undefined,
      assignedTo: rowData["assigned to"] ? String(rowData["assigned to"]) : undefined,
      dueDate: (rowData["due date"] || rowData.duedate) as string | Date | undefined,
      priority: rowData.priority as BulkUpdateRow["priority"],
      progress: rowData.progress as BulkUpdateRow["progress"],
      addLabels: rowData["add labels"] ? String(rowData["add labels"]) : undefined,
      removeLabels: rowData["remove labels"] ? String(rowData["remove labels"]) : undefined,
      addChecklist: rowData["add checklist"] ? String(rowData["add checklist"]) : undefined,
    };

    updates.push({ row: rowNumber, data: updateRow });
  });

  if (dryRun) {
    return {
      success: updates.length,
      failed: 0,
      skipped: 0,
      errors: [],
    };
  }

  const result: ImportResult = {
    success: 0,
    failed: 0,
    skipped: 0,
    errors: [],
  };

  // Process updates
  for (const update of updates) {
    try {
      // Get current task with ETag
      const { etag } = await getWithEtag<PlannerTask>(
        `/planner/tasks/${update.data.taskId}`
      );

      const taskUpdates: Record<string, unknown> = {};

      if (update.data.title) {
        taskUpdates.title = update.data.title;
      }

      if (update.data.dueDate) {
        const dueDate = update.data.dueDate instanceof Date
          ? update.data.dueDate.toISOString()
          : `${update.data.dueDate}T00:00:00Z`;
        taskUpdates.dueDateTime = dueDate;
      }

      if (update.data.priority && PRIORITY_MAP[update.data.priority]) {
        taskUpdates.priority = PRIORITY_MAP[update.data.priority];
      }

      if (update.data.progress && PROGRESS_MAP[update.data.progress] !== undefined) {
        taskUpdates.percentComplete = PROGRESS_MAP[update.data.progress];
      }

      // Handle labels
      if (update.data.addLabels || update.data.removeLabels) {
        const appliedCategories: Record<string, boolean> = {};

        if (update.data.addLabels) {
          const labels = update.data.addLabels.split(",").map((l) => l.trim());
          for (const label of labels) {
            if (label.match(/^category\d+$/)) {
              appliedCategories[label] = true;
            }
          }
        }

        if (update.data.removeLabels) {
          const labels = update.data.removeLabels.split(",").map((l) => l.trim());
          for (const label of labels) {
            if (label.match(/^category\d+$/)) {
              appliedCategories[label] = false;
            }
          }
        }

        if (Object.keys(appliedCategories).length > 0) {
          taskUpdates.appliedCategories = appliedCategories;
        }
      }

      if (Object.keys(taskUpdates).length > 0) {
        await graphPatch(`/planner/tasks/${update.data.taskId}`, taskUpdates, etag);
      }

      // Handle checklist additions
      if (update.data.addChecklist) {
        await delay(100);
        const { etag: detailsEtag } = await getWithEtag<Record<string, unknown>>(
          `/planner/tasks/${update.data.taskId}/details`
        );

        const items = update.data.addChecklist.split("|").map((i) => i.trim());
        const checklist: Record<string, unknown> = {};
        for (const item of items) {
          if (item) {
            const id = generateId();
            checklist[id] = {
              "@odata.type": "#microsoft.graph.plannerChecklistItem",
              title: item,
              isChecked: false,
            };
          }
        }

        await graphPatch(`/planner/tasks/${update.data.taskId}/details`, { checklist }, detailsEtag);
      }

      result.success++;
    } catch (error) {
      result.failed++;
      result.errors.push({
        row: update.row,
        error: error instanceof Error ? error.message : String(error),
      });
    }

    await delay(250);
  }

  return result;
}

// Helper functions
function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function chunk<T>(array: T[], size: number): T[][] {
  const chunks: T[][] = [];
  for (let i = 0; i < array.length; i += size) {
    chunks.push(array.slice(i, i + size));
  }
  return chunks;
}
