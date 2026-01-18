/**
 * Excel module types
 */

export interface TaskRow {
  title: string;
  bucket?: string;
  assignedTo?: string;
  dueDate?: Date | string;
  startDate?: Date | string;
  priority?: "Urgent" | "Important" | "Medium" | "Low";
  progress?: "Not Started" | "In Progress" | "Completed";
  description?: string;
  labels?: string;
  checklist?: string;
  notes?: string;
}

export interface BulkUpdateRow {
  taskId: string;
  title?: string;
  bucket?: string;
  assignedTo?: string;
  dueDate?: Date | string;
  priority?: "Urgent" | "Important" | "Medium" | "Low";
  progress?: "Not Started" | "In Progress" | "Completed";
  addLabels?: string;
  removeLabels?: string;
  addChecklist?: string;
}

export interface ExportOptions {
  includeDetails?: boolean;
  includeChecklists?: boolean;
  includeCompleted?: boolean;
}

export interface ImportResult {
  success: number;
  failed: number;
  skipped: number;
  errors: Array<{ row: number; error: string }>;
  createdTasks?: Array<{ id: string; title: string }>;
}

export interface ValidationResult {
  valid: boolean;
  rowCount: number;
  errors: Array<{ row: number; column: string; error: string }>;
  warnings: Array<{ row: number; column: string; warning: string }>;
}

export const PRIORITY_MAP: Record<string, number> = {
  "Urgent": 1,
  "Important": 3,
  "Medium": 5,
  "Low": 9,
};

export const PRIORITY_REVERSE_MAP: Record<number, string> = {
  1: "Urgent",
  3: "Important",
  5: "Medium",
  9: "Low",
};

export const PROGRESS_MAP: Record<string, number> = {
  "Not Started": 0,
  "In Progress": 50,
  "Completed": 100,
};

export const PROGRESS_REVERSE_MAP: Record<number, string> = {
  0: "Not Started",
  50: "In Progress",
  100: "Completed",
};

// Rate limiting constants
export const RATE_LIMITS = {
  requestsPerSecond: 4,
  requestsPerMinute: 120,
  batchSize: 20,
  delayBetweenBatches: 1000, // ms
  maxRowsPerImport: 500,
};
