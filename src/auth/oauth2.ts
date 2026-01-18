import {
  PublicClientApplication,
  ConfidentialClientApplication,
  AuthenticationResult,
  AccountInfo,
  DeviceCodeRequest,
  SilentFlowRequest,
} from "@azure/msal-node";
import { getMsalConfig, getScopes } from "./config.js";
import { getCachePlugin, FileCachePlugin } from "./token-cache.js";
import { PlannerError, PlannerErrorCode } from "../utils/errors.js";

export interface AuthState {
  isAuthenticated: boolean;
  account: AccountInfo | null;
  expiresAt: Date | null;
}

export interface DeviceCodeInfo {
  userCode: string;
  verificationUri: string;
  message: string;
  expiresAt: Date;
}

/**
 * OAuth2 Authentication Manager for Microsoft Graph
 */
export class AuthManager {
  private pca: PublicClientApplication | null = null;
  private cca: ConfidentialClientApplication | null = null;
  private cachePlugin: FileCachePlugin;
  private currentAccount: AccountInfo | null = null;
  private deviceCodeCallback:
    | ((info: DeviceCodeInfo) => void)
    | null = null;

  constructor() {
    this.cachePlugin = getCachePlugin();
    this.initializeClient();
  }

  private initializeClient(): void {
    const config = getMsalConfig();

    // Use ConfidentialClient if client secret is provided, otherwise PublicClient
    if (config.auth.clientSecret) {
      this.cca = new ConfidentialClientApplication({
        ...config,
        cache: {
          cachePlugin: this.cachePlugin,
        },
      });
    } else {
      this.pca = new PublicClientApplication({
        ...config,
        cache: {
          cachePlugin: this.cachePlugin,
        },
      });
    }
  }

  /**
   * Set callback for device code flow
   */
  setDeviceCodeCallback(callback: (info: DeviceCodeInfo) => void): void {
    this.deviceCodeCallback = callback;
  }

  /**
   * Get the active MSAL application
   */
  private getApp(): PublicClientApplication | ConfidentialClientApplication {
    const app = this.pca || this.cca;
    if (!app) {
      throw new PlannerError(
        PlannerErrorCode.AUTH_REQUIRED,
        "MSAL application not initialized"
      );
    }
    return app;
  }

  /**
   * Authenticate using Device Code Flow
   * This is the recommended flow for CLI applications
   */
  async loginWithDeviceCode(): Promise<AuthenticationResult> {
    if (!this.pca) {
      throw new PlannerError(
        PlannerErrorCode.AUTH_REQUIRED,
        "Device Code Flow requires Public Client Application. Remove AZURE_CLIENT_SECRET to use this flow."
      );
    }

    const scopes = getScopes();

    const deviceCodeRequest: DeviceCodeRequest = {
      scopes,
      deviceCodeCallback: (response) => {
        // Send device code info to callback if set
        if (this.deviceCodeCallback) {
          this.deviceCodeCallback({
            userCode: response.userCode,
            verificationUri: response.verificationUri,
            message: response.message,
            expiresAt: new Date(Date.now() + response.expiresIn * 1000),
          });
        } else {
          // Default: log to stderr for MCP compatibility
          console.error("\n" + "=".repeat(60));
          console.error("AUTHENTICATION REQUIRED");
          console.error("=".repeat(60));
          console.error(response.message);
          console.error("=".repeat(60) + "\n");
        }
      },
    };

    try {
      const result = await this.pca.acquireTokenByDeviceCode(deviceCodeRequest);

      if (result) {
        this.currentAccount = result.account;
        return result;
      }

      throw new PlannerError(
        PlannerErrorCode.AUTH_REQUIRED,
        "Authentication failed: No result returned"
      );
    } catch (error) {
      if (error instanceof PlannerError) throw error;

      const errorMessage = error instanceof Error ? error.message : String(error);

      // Provide specific error messages for common failures
      if (errorMessage.includes("invalid_grant")) {
        throw new PlannerError(
          PlannerErrorCode.AUTH_REQUIRED,
          "Authentication failed: The device code expired or was already used. Please try logging in again."
        );
      }

      if (errorMessage.includes("authorization_pending")) {
        throw new PlannerError(
          PlannerErrorCode.AUTH_REQUIRED,
          "Authentication timed out: User did not complete sign-in. Please try again."
        );
      }

      if (errorMessage.includes("authorization_declined")) {
        throw new PlannerError(
          PlannerErrorCode.AUTH_REQUIRED,
          "Authentication denied: User declined the sign-in request."
        );
      }

      if (errorMessage.includes("expired_token")) {
        throw new PlannerError(
          PlannerErrorCode.AUTH_REQUIRED,
          "Authentication failed: The device code expired. Please try logging in again."
        );
      }

      throw new PlannerError(
        PlannerErrorCode.AUTH_REQUIRED,
        `Device code authentication failed: ${errorMessage}`
      );
    }
  }

  /**
   * Get access token silently (from cache or refresh)
   */
  async getAccessToken(): Promise<string> {
    const app = this.getApp();
    const scopes = getScopes();

    // Try to get account from cache
    const accounts = await app.getTokenCache().getAllAccounts();

    if (accounts.length === 0) {
      throw new PlannerError(
        PlannerErrorCode.AUTH_REQUIRED,
        "No authenticated account found. Please login first."
      );
    }

    const account = this.currentAccount || accounts[0];

    const silentRequest: SilentFlowRequest = {
      account,
      scopes,
    };

    try {
      const result = await app.acquireTokenSilent(silentRequest);

      if (result) {
        this.currentAccount = result.account;
        return result.accessToken;
      }

      throw new PlannerError(
        PlannerErrorCode.TOKEN_EXPIRED,
        "Failed to acquire token silently"
      );
    } catch (error) {
      // If silent acquisition fails, user needs to re-authenticate
      throw new PlannerError(
        PlannerErrorCode.TOKEN_EXPIRED,
        "Token expired or invalid. Please login again."
      );
    }
  }

  /**
   * Check current authentication state
   */
  async getAuthState(): Promise<AuthState> {
    try {
      const app = this.getApp();
      const accounts = await app.getTokenCache().getAllAccounts();

      if (accounts.length === 0) {
        return {
          isAuthenticated: false,
          account: null,
          expiresAt: null,
        };
      }

      const account = this.currentAccount || accounts[0];

      // Try to get token to verify it's still valid
      try {
        const scopes = getScopes();
        const result = await app.acquireTokenSilent({
          account,
          scopes,
        });

        if (result) {
          return {
            isAuthenticated: true,
            account: result.account,
            expiresAt: result.expiresOn,
          };
        }
      } catch {
        // Token expired or invalid
      }

      return {
        isAuthenticated: false,
        account,
        expiresAt: null,
      };
    } catch {
      return {
        isAuthenticated: false,
        account: null,
        expiresAt: null,
      };
    }
  }

  /**
   * Logout and clear cached tokens
   */
  async logout(): Promise<void> {
    const app = this.getApp();
    const accounts = await app.getTokenCache().getAllAccounts();

    for (const account of accounts) {
      await app.getTokenCache().removeAccount(account);
    }

    this.cachePlugin.clearCache();
    this.currentAccount = null;
  }

  /**
   * Get current account info
   */
  getCurrentAccount(): AccountInfo | null {
    return this.currentAccount;
  }
}

// Singleton instance
let authManagerInstance: AuthManager | null = null;

export function getAuthManager(): AuthManager {
  if (!authManagerInstance) {
    authManagerInstance = new AuthManager();
  }
  return authManagerInstance;
}
