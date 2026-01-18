import { authTools, handleAuthTool } from "./auth.js";
import { planTools, handlePlanTool } from "./plans.js";
import { taskTools, handleTaskTool } from "./tasks.js";
import { bucketTools, handleBucketTool } from "./buckets.js";
import { checklistTools, handleChecklistTool } from "./checklists.js";
import { labelTools, handleLabelTool } from "./labels.js";
import { analyticsTools, handleAnalyticsTool } from "./analytics.js";
import { excelTools, handleExcelTool } from "./excel.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";

// Collect all tool definitions
const allTools = [
  ...authTools,
  ...planTools,
  ...taskTools,
  ...bucketTools,
  ...checklistTools,
  ...labelTools,
  ...analyticsTools,
  ...excelTools,
];

/**
 * Register all available tools
 */
export function registerTools() {
  return allTools;
}

// Tool name sets for routing
const authToolNames = new Set(authTools.map((t) => t.name));
const planToolNames = new Set(planTools.map((t) => t.name));
const taskToolNames = new Set(taskTools.map((t) => t.name));
const bucketToolNames = new Set(bucketTools.map((t) => t.name));
const checklistToolNames = new Set(checklistTools.map((t) => t.name));
const labelToolNames = new Set(labelTools.map((t) => t.name));
const analyticsToolNames = new Set(analyticsTools.map((t) => t.name));
const excelToolNames = new Set(excelTools.map((t) => t.name));

/**
 * Handle tool calls
 */
export async function handleToolCall(
  name: string,
  args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    // Auth tools
    if (authToolNames.has(name)) {
      return await handleAuthTool(name, args);
    }

    // Plan tools
    if (planToolNames.has(name)) {
      return await handlePlanTool(name, args);
    }

    // Task tools
    if (taskToolNames.has(name)) {
      return await handleTaskTool(name, args);
    }

    // Bucket tools
    if (bucketToolNames.has(name)) {
      return await handleBucketTool(name, args);
    }

    // Checklist tools
    if (checklistToolNames.has(name)) {
      return await handleChecklistTool(name, args);
    }

    // Label tools
    if (labelToolNames.has(name)) {
      return await handleLabelTool(name, args);
    }

    // Analytics tools
    if (analyticsToolNames.has(name)) {
      return await handleAnalyticsTool(name, args);
    }

    // Excel tools
    if (excelToolNames.has(name)) {
      return await handleExcelTool(name, args);
    }

    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      `Unknown tool: ${name}`
    );
  } catch (error) {
    return createErrorResponse(error);
  }
}
