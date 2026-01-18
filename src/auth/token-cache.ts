import fs from "fs";
import path from "path";
import { ICachePlugin, TokenCacheContext } from "@azure/msal-node";
import { getTokenCachePath } from "./config.js";

/**
 * Custom cache plugin for persisting tokens to file
 */
export class FileCachePlugin implements ICachePlugin {
  private cachePath: string;

  constructor(cachePath?: string) {
    this.cachePath = cachePath || getTokenCachePath();
    this.ensureCacheDirectory();
  }

  private ensureCacheDirectory(): void {
    const dir = path.dirname(this.cachePath);
    if (!fs.existsSync(dir)) {
      fs.mkdirSync(dir, { recursive: true });
    }
  }

  async beforeCacheAccess(cacheContext: TokenCacheContext): Promise<void> {
    try {
      if (fs.existsSync(this.cachePath)) {
        const data = fs.readFileSync(this.cachePath, "utf-8");
        cacheContext.tokenCache.deserialize(data);
      }
    } catch (error) {
      console.error("[TokenCache] Error reading cache:", error);
    }
  }

  async afterCacheAccess(cacheContext: TokenCacheContext): Promise<void> {
    if (cacheContext.cacheHasChanged) {
      try {
        const data = cacheContext.tokenCache.serialize();
        fs.writeFileSync(this.cachePath, data, { mode: 0o600 });
      } catch (error) {
        console.error("[TokenCache] Error writing cache:", error);
      }
    }
  }

  /**
   * Clear the token cache
   */
  clearCache(): void {
    try {
      if (fs.existsSync(this.cachePath)) {
        fs.unlinkSync(this.cachePath);
      }
    } catch (error) {
      console.error("[TokenCache] Error clearing cache:", error);
    }
  }

  /**
   * Check if cache file exists
   */
  cacheExists(): boolean {
    return fs.existsSync(this.cachePath);
  }

  /**
   * Get cache file path
   */
  getCachePath(): string {
    return this.cachePath;
  }
}

// Singleton instance
let cachePluginInstance: FileCachePlugin | null = null;

export function getCachePlugin(): FileCachePlugin {
  if (!cachePluginInstance) {
    cachePluginInstance = new FileCachePlugin();
  }
  return cachePluginInstance;
}
