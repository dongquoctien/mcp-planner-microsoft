import { Client } from "@microsoft/microsoft-graph-client";
import { getAuthManager } from "../auth/index.js";
import { handleGraphError, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import { retry, delay } from "../utils/helpers.js";

// Rate limiting configuration
const RATE_LIMITS = {
  requestsPerSecond: 4,
  requestsPerMinute: 120,
  batchSize: 20,
  delayBetweenBatches: 1000,
};

/**
 * Custom authentication provider for Microsoft Graph
 */
class TokenAuthProvider {
  async getAccessToken(): Promise<string> {
    const authManager = getAuthManager();
    return authManager.getAccessToken();
  }
}

/**
 * Create authenticated Microsoft Graph client
 */
export function createGraphClient(): Client {
  const authProvider = new TokenAuthProvider();

  return Client.initWithMiddleware({
    authProvider: {
      getAccessToken: () => authProvider.getAccessToken(),
    },
  });
}

// Singleton Graph client
let graphClientInstance: Client | null = null;

export function getGraphClient(): Client {
  if (!graphClientInstance) {
    graphClientInstance = createGraphClient();
  }
  return graphClientInstance;
}

/**
 * Reset the Graph client (useful after re-authentication)
 */
export function resetGraphClient(): void {
  graphClientInstance = null;
}

/**
 * Execute Graph API request with retry logic
 */
export async function executeGraphRequest<T>(
  requestFn: () => Promise<T>,
  options: {
    maxRetries?: number;
    retryOn429?: boolean;
  } = {}
): Promise<T> {
  const { maxRetries = 3, retryOn429 = true } = options;

  return retry(requestFn, {
    maxRetries,
    baseDelay: 1000,
    maxDelay: 30000,
    shouldRetry: (error) => {
      if (!retryOn429) return false;

      if (typeof error === "object" && error !== null) {
        const graphError = error as { statusCode?: number };
        // Retry on rate limiting (429) and service unavailable (503)
        return graphError.statusCode === 429 || graphError.statusCode === 503;
      }
      return false;
    },
  });
}

/**
 * Make a GET request to Graph API
 */
export async function graphGet<T>(endpoint: string): Promise<T> {
  const client = getGraphClient();

  try {
    return await executeGraphRequest(() => client.api(endpoint).get());
  } catch (error) {
    handleGraphError(error);
  }
}

/**
 * Make a POST request to Graph API
 */
export async function graphPost<T>(endpoint: string, body: unknown): Promise<T> {
  const client = getGraphClient();

  try {
    return await executeGraphRequest(() => client.api(endpoint).post(body));
  } catch (error) {
    handleGraphError(error);
  }
}

/**
 * Make a PATCH request to Graph API with ETag support
 */
export async function graphPatch<T>(
  endpoint: string,
  body: unknown,
  etag: string
): Promise<T> {
  const client = getGraphClient();

  try {
    return await executeGraphRequest(() =>
      client.api(endpoint).header("If-Match", etag).patch(body)
    );
  } catch (error) {
    handleGraphError(error);
  }
}

/**
 * Make a DELETE request to Graph API with ETag support
 */
export async function graphDelete(endpoint: string, etag: string): Promise<void> {
  const client = getGraphClient();

  try {
    await executeGraphRequest(() =>
      client.api(endpoint).header("If-Match", etag).delete()
    );
  } catch (error) {
    handleGraphError(error);
  }
}

/**
 * Get resource with ETag
 */
export async function getWithEtag<T>(
  endpoint: string
): Promise<{ data: T; etag: string }> {
  const client = getGraphClient();

  try {
    const response = await executeGraphRequest<T>(() => client.api(endpoint).get());

    const data = response as T & { "@odata.etag"?: string };
    const etag = data["@odata.etag"] || "";

    return { data, etag };
  } catch (error) {
    handleGraphError(error);
  }
}

/**
 * Batch multiple Graph API requests
 */
export async function batchRequests<T>(
  requests: Array<{
    id: string;
    method: "GET" | "POST" | "PATCH" | "DELETE";
    url: string;
    body?: unknown;
    headers?: Record<string, string>;
  }>
): Promise<Map<string, T>> {
  const client = getGraphClient();
  const results = new Map<string, T>();

  // Split into batches of max size
  const batches: typeof requests[] = [];
  for (let i = 0; i < requests.length; i += RATE_LIMITS.batchSize) {
    batches.push(requests.slice(i, i + RATE_LIMITS.batchSize));
  }

  for (const batch of batches) {
    const batchRequest = {
      requests: batch,
    };

    try {
      const response = await executeGraphRequest<{
        responses: Array<{
          id: string;
          status: number;
          body: T;
        }>;
      }>(() => client.api("/$batch").post(batchRequest));

      for (const item of response.responses) {
        if (item.status >= 200 && item.status < 300) {
          results.set(item.id, item.body);
        }
      }
    } catch (error) {
      console.error("[Graph] Batch request failed:", error);
    }

    // Delay between batches
    if (batches.length > 1) {
      await delay(RATE_LIMITS.delayBetweenBatches);
    }
  }

  return results;
}

/**
 * Ensure user is authenticated before making requests
 */
export async function ensureAuthenticated(): Promise<void> {
  const authManager = getAuthManager();
  const state = await authManager.getAuthState();

  if (!state.isAuthenticated) {
    throw new PlannerError(
      PlannerErrorCode.AUTH_REQUIRED,
      "Not authenticated. Please use planner_auth_login to authenticate."
    );
  }
}
