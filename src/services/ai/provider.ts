import Anthropic from '@anthropic-ai/sdk';

export interface BrowserProviderConfig {
  apiKey: string;
}

/**
 * Direct browser provider used by the local BYOK build.
 *
 * This boundary is intentionally small. A production deployment should replace it
 * with a server-side broker that owns the provider credential and enforces policy.
 */
export function createBrowserProvider(config: BrowserProviderConfig): Anthropic {
  return new Anthropic({
    apiKey: config.apiKey,
    dangerouslyAllowBrowser: true,
  });
}
