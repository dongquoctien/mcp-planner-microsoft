import { Configuration, LogLevel } from "@azure/msal-node";
import path from "path";

// Default scopes for Microsoft Graph Planner API
export const DEFAULT_SCOPES = [
  "User.Read",
  "Tasks.Read",
  "Tasks.ReadWrite",
  "Group.Read.All",
  "Group.ReadWrite.All",
];

// Get scopes from environment or use defaults
export function getScopes(): string[] {
  const envScopes = process.env.OAUTH_SCOPES;
  if (envScopes) {
    return envScopes.split(",").map((s) => s.trim());
  }
  return DEFAULT_SCOPES;
}

// Get token cache path
export function getTokenCachePath(): string {
  return (
    process.env.TOKEN_CACHE_PATH ||
    path.join(process.cwd(), ".msal-cache.json")
  );
}

// Get log level
export function getLogLevel(): LogLevel {
  const level = process.env.LOG_LEVEL?.toLowerCase() || "info";
  switch (level) {
    case "error":
      return LogLevel.Error;
    case "warning":
    case "warn":
      return LogLevel.Warning;
    case "info":
      return LogLevel.Info;
    case "verbose":
    case "debug":
      return LogLevel.Verbose;
    case "trace":
      return LogLevel.Trace;
    default:
      return LogLevel.Info;
  }
}

// MSAL Configuration
export function getMsalConfig(): Configuration {
  const clientId = process.env.AZURE_CLIENT_ID;
  const tenantId = process.env.AZURE_TENANT_ID || "common";
  const clientSecret = process.env.AZURE_CLIENT_SECRET;

  if (!clientId) {
    throw new Error(
      "AZURE_CLIENT_ID is required. Please set it in your environment."
    );
  }

  const config: Configuration = {
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      ...(clientSecret && { clientSecret }),
    },
    system: {
      loggerOptions: {
        loggerCallback: (level, message, containsPii) => {
          if (containsPii) return;

          const logLevel = getLogLevel();
          if (level <= logLevel) {
            const prefix = "[MSAL]";
            switch (level) {
              case LogLevel.Error:
                console.error(prefix, message);
                break;
              case LogLevel.Warning:
                console.warn(prefix, message);
                break;
              case LogLevel.Info:
                console.info(prefix, message);
                break;
              case LogLevel.Verbose:
              case LogLevel.Trace:
                console.debug(prefix, message);
                break;
            }
          }
        },
        logLevel: getLogLevel(),
        piiLoggingEnabled: false,
      },
    },
  };

  return config;
}

// Validate required environment variables
export function validateConfig(): { valid: boolean; errors: string[] } {
  const errors: string[] = [];

  if (!process.env.AZURE_CLIENT_ID) {
    errors.push("AZURE_CLIENT_ID is required");
  }

  return {
    valid: errors.length === 0,
    errors,
  };
}
