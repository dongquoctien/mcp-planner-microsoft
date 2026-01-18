/**
 * Delay execution for specified milliseconds
 */
export function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Split array into chunks of specified size
 */
export function chunk<T>(array: T[], size: number): T[][] {
  const chunks: T[][] = [];
  for (let i = 0; i < array.length; i += size) {
    chunks.push(array.slice(i, i + size));
  }
  return chunks;
}

/**
 * Format date to ISO string (YYYY-MM-DD)
 */
export function formatDate(date: Date): string {
  return date.toISOString().split("T")[0];
}

/**
 * Parse date string to Date object
 */
export function parseDate(dateString: string): Date | null {
  const date = new Date(dateString);
  return isNaN(date.getTime()) ? null : date;
}

/**
 * Create a success response for MCP tools
 */
export function createSuccessResponse(data: unknown) {
  return {
    content: [
      {
        type: "text" as const,
        text: typeof data === "string" ? data : JSON.stringify(data, null, 2),
      },
    ],
  };
}

/**
 * Retry function with exponential backoff
 */
export async function retry<T>(
  fn: () => Promise<T>,
  options: {
    maxRetries?: number;
    baseDelay?: number;
    maxDelay?: number;
    shouldRetry?: (error: unknown) => boolean;
  } = {}
): Promise<T> {
  const {
    maxRetries = 3,
    baseDelay = 1000,
    maxDelay = 10000,
    shouldRetry = () => true,
  } = options;

  let lastError: unknown;

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      return await fn();
    } catch (error) {
      lastError = error;

      if (attempt === maxRetries || !shouldRetry(error)) {
        throw error;
      }

      const delayTime = Math.min(baseDelay * Math.pow(2, attempt), maxDelay);
      await delay(delayTime);
    }
  }

  throw lastError;
}

/**
 * Generate a unique ID
 */
export function generateId(): string {
  return `${Date.now()}-${Math.random().toString(36).substring(2, 9)}`;
}

/**
 * Sanitize string for use in file names
 */
export function sanitizeFileName(name: string): string {
  return name
    .replace(/[<>:"/\\|?*]/g, "_")
    .replace(/\s+/g, "_")
    .substring(0, 255);
}

/**
 * Map priority string to Microsoft Planner priority number
 * Planner uses: 0-1 = Urgent, 2-3 = Important, 4-6 = Medium, 7-10 = Low
 */
export function mapPriorityToNumber(priority: string): number {
  switch (priority.toLowerCase()) {
    case "urgent":
      return 1;
    case "important":
      return 3;
    case "medium":
      return 5;
    case "low":
      return 9;
    default:
      return 5;
  }
}

/**
 * Map Microsoft Planner priority number to string
 */
export function mapNumberToPriority(priority: number): string {
  if (priority <= 1) return "Urgent";
  if (priority <= 3) return "Important";
  if (priority <= 6) return "Medium";
  return "Low";
}

/**
 * Map progress percentage to Planner percent complete
 */
export function mapProgressToPercent(progress: string): number {
  switch (progress.toLowerCase()) {
    case "not started":
      return 0;
    case "in progress":
      return 50;
    case "completed":
      return 100;
    default:
      return 0;
  }
}

/**
 * Map Planner percent complete to progress string
 */
export function mapPercentToProgress(percent: number): string {
  if (percent === 0) return "Not Started";
  if (percent === 100) return "Completed";
  return "In Progress";
}
