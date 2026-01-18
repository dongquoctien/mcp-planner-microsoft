import { getAuthManager, validateConfig } from "../auth/index.js";
import { resetGraphClient } from "../graph/index.js";
import { createErrorResponse, PlannerError, PlannerErrorCode } from "../utils/errors.js";
import { createSuccessResponse } from "../utils/helpers.js";

/**
 * Auth tool definitions
 */
export const authTools = [
  {
    name: "planner_auth_login",
    description:
      "Login to Microsoft Graph using Device Code Flow. This will display a code and URL for authentication. After successful login, you can use other Planner tools.",
    inputSchema: {
      type: "object" as const,
      properties: {},
      required: [],
    },
  },
  {
    name: "planner_auth_status",
    description:
      "Check current authentication status. Returns whether you are logged in, account info, and token expiration.",
    inputSchema: {
      type: "object" as const,
      properties: {},
      required: [],
    },
  },
  {
    name: "planner_auth_logout",
    description:
      "Logout and clear cached tokens. You will need to login again to use Planner tools.",
    inputSchema: {
      type: "object" as const,
      properties: {},
      required: [],
    },
  },
];

/**
 * Handle auth tool calls
 */
export async function handleAuthTool(
  name: string,
  _args: Record<string, unknown>
): Promise<{ content: Array<{ type: "text"; text: string }>; isError?: boolean }> {
  try {
    switch (name) {
      case "planner_auth_login":
        return await handleLogin();
      case "planner_auth_status":
        return await handleStatus();
      case "planner_auth_logout":
        return await handleLogout();
      default:
        throw new PlannerError(
          PlannerErrorCode.VALIDATION_ERROR,
          `Unknown auth tool: ${name}`
        );
    }
  } catch (error) {
    return createErrorResponse(error);
  }
}

async function handleLogin() {
  // Validate configuration first
  const configValidation = validateConfig();
  if (!configValidation.valid) {
    throw new PlannerError(
      PlannerErrorCode.VALIDATION_ERROR,
      `Configuration error: ${configValidation.errors.join(", ")}`
    );
  }

  const authManager = getAuthManager();

  // Check if already authenticated
  const currentState = await authManager.getAuthState();
  if (currentState.isAuthenticated) {
    return createSuccessResponse({
      status: "already_authenticated",
      message: "You are already logged in.",
      account: {
        name: currentState.account?.name,
        username: currentState.account?.username,
      },
      expiresAt: currentState.expiresAt?.toISOString(),
    });
  }

  // Start device code flow
  const result = await authManager.loginWithDeviceCode();

  // Reset graph client to use new token
  resetGraphClient();

  return createSuccessResponse({
    status: "success",
    message: "Successfully authenticated!",
    account: {
      name: result.account?.name,
      username: result.account?.username,
      tenantId: result.account?.tenantId,
    },
    expiresAt: result.expiresOn?.toISOString(),
    scopes: result.scopes,
  });
}

async function handleStatus() {
  // Validate configuration first
  const configValidation = validateConfig();
  if (!configValidation.valid) {
    return createSuccessResponse({
      status: "not_configured",
      message: "Authentication is not configured.",
      errors: configValidation.errors,
      instructions: [
        "1. Create an Azure AD App Registration at https://portal.azure.com",
        "2. Set AZURE_CLIENT_ID in your environment",
        "3. Optionally set AZURE_TENANT_ID (defaults to 'common')",
        "4. Add required API permissions: Tasks.ReadWrite, Group.ReadWrite.All",
      ],
    });
  }

  const authManager = getAuthManager();
  const state = await authManager.getAuthState();

  if (state.isAuthenticated) {
    return createSuccessResponse({
      status: "authenticated",
      message: "You are logged in.",
      account: {
        name: state.account?.name,
        username: state.account?.username,
        tenantId: state.account?.tenantId,
        homeAccountId: state.account?.homeAccountId,
      },
      expiresAt: state.expiresAt?.toISOString(),
    });
  }

  return createSuccessResponse({
    status: "not_authenticated",
    message: "You are not logged in. Use planner_auth_login to authenticate.",
    account: state.account
      ? {
          name: state.account.name,
          username: state.account.username,
        }
      : null,
  });
}

async function handleLogout() {
  const authManager = getAuthManager();
  const state = await authManager.getAuthState();

  if (!state.isAuthenticated && !state.account) {
    return createSuccessResponse({
      status: "not_authenticated",
      message: "You are not logged in.",
    });
  }

  await authManager.logout();
  resetGraphClient();

  return createSuccessResponse({
    status: "success",
    message: "Successfully logged out. Cached tokens have been cleared.",
  });
}
