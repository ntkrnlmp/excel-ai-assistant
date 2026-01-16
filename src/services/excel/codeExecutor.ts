/**
 * Code Executor Service
 *
 * The main capability - executes arbitrary Office.js code in the Excel context.
 * This gives Claude full access to the Excel JavaScript API.
 */

import { CodeExecutionRequest, CodeExecutionResult } from '../../types/excel';

// Capture console.log calls during execution
class LogCapture {
  logs: string[] = [];

  log = (...args: any[]) => {
    this.logs.push(args.map(a =>
      typeof a === 'object' ? JSON.stringify(a, null, 2) : String(a)
    ).join(' '));
  };

  error = (...args: any[]) => {
    this.logs.push('[ERROR] ' + args.map(a =>
      typeof a === 'object' ? JSON.stringify(a, null, 2) : String(a)
    ).join(' '));
  };

  warn = (...args: any[]) => {
    this.logs.push('[WARN] ' + args.map(a =>
      typeof a === 'object' ? JSON.stringify(a, null, 2) : String(a)
    ).join(' '));
  };
}

/**
 * Execute arbitrary Office.js code in the Excel context.
 *
 * The code should be the body of an async function that receives:
 * - context: Excel.RequestContext
 * - Excel: the Excel namespace
 * - console: a log capture object
 *
 * The code can return a value which will be included in the result.
 *
 * Example code:
 * ```
 * const sheet = context.workbook.worksheets.getActiveWorksheet();
 * const range = sheet.getRange("A1:B10");
 * range.load("values");
 * await context.sync();
 * return range.values;
 * ```
 */
export async function executeCode(request: CodeExecutionRequest): Promise<CodeExecutionResult> {
  const startTime = Date.now();
  const logCapture = new LogCapture();

  try {
    // Validate the code isn't doing anything obviously dangerous
    const validation = validateCode(request.code);
    if (!validation.valid) {
      return {
        success: false,
        error: validation.error,
        logs: logCapture.logs,
        executionTimeMs: Date.now() - startTime
      };
    }

    // Execute within Excel.run
    const result = await Excel.run(async (context) => {
      // Create the async function from the code string
      // The function receives context, Excel namespace, and console
      const AsyncFunction = Object.getPrototypeOf(async function(){}).constructor;

      const userFunction = new AsyncFunction(
        'context',
        'Excel',
        'console',
        `
        "use strict";
        ${request.code}
        `
      );

      // Execute the user's code
      const returnValue = await userFunction(context, Excel, logCapture);

      // Final sync to ensure all operations complete
      await context.sync();

      return returnValue;
    });

    return {
      success: true,
      result: sanitizeResult(result),
      logs: logCapture.logs,
      executionTimeMs: Date.now() - startTime
    };

  } catch (error: any) {
    // Extract useful error information
    let errorMessage = error.message || String(error);

    // Add Office.js specific error details if available
    if (error.code) {
      errorMessage = `[${error.code}] ${errorMessage}`;
    }
    if (error.debugInfo) {
      logCapture.log('Debug info:', error.debugInfo);
    }

    return {
      success: false,
      error: errorMessage,
      logs: logCapture.logs,
      executionTimeMs: Date.now() - startTime
    };
  }
}

/**
 * Validate code before execution.
 * Blocks obviously dangerous patterns.
 */
function validateCode(code: string): { valid: boolean; error?: string } {
  const dangerousPatterns = [
    { pattern: /eval\s*\(/i, reason: 'eval() is not allowed' },
    { pattern: /Function\s*\(/i, reason: 'Function constructor is not allowed' },
    { pattern: /import\s*\(/i, reason: 'Dynamic imports are not allowed' },
    { pattern: /require\s*\(/i, reason: 'require() is not allowed' },
    { pattern: /process\./i, reason: 'process access is not allowed' },
    { pattern: /globalThis/i, reason: 'globalThis access is not allowed' },
    { pattern: /window\./i, reason: 'window access is not allowed (use Excel API)' },
    { pattern: /document\./i, reason: 'document access is not allowed (use Excel API)' },
    { pattern: /fetch\s*\(/i, reason: 'fetch() is not allowed (network access restricted)' },
    { pattern: /XMLHttpRequest/i, reason: 'XMLHttpRequest is not allowed' },
  ];

  for (const { pattern, reason } of dangerousPatterns) {
    if (pattern.test(code)) {
      return { valid: false, error: `Security: ${reason}` };
    }
  }

  // Check for basic syntax errors by attempting to parse as async function
  try {
    // Use AsyncFunction since that's what we execute with (supports await)
    const AsyncFunction = Object.getPrototypeOf(async function(){}).constructor;
    new AsyncFunction('context', 'Excel', 'console', code);
  } catch (e: any) {
    return { valid: false, error: `Syntax error: ${e.message}` };
  }

  return { valid: true };
}

/**
 * Sanitize the result to ensure it's serializable.
 * Handles circular references and large data.
 */
function sanitizeResult(result: any, maxDepth: number = 5, maxArrayLength: number = 100): any {
  if (result === undefined || result === null) {
    return result;
  }

  if (typeof result === 'function') {
    return '[Function]';
  }

  if (typeof result !== 'object') {
    return result;
  }

  // Handle arrays
  if (Array.isArray(result)) {
    if (maxDepth <= 0) return '[Array]';
    const truncated = result.slice(0, maxArrayLength);
    const sanitized = truncated.map(item => sanitizeResult(item, maxDepth - 1, maxArrayLength));
    if (result.length > maxArrayLength) {
      sanitized.push(`... and ${result.length - maxArrayLength} more items`);
    }
    return sanitized;
  }

  // Handle objects
  if (maxDepth <= 0) return '[Object]';

  const sanitized: Record<string, any> = {};
  const keys = Object.keys(result).slice(0, 50); // Limit keys

  for (const key of keys) {
    try {
      sanitized[key] = sanitizeResult(result[key], maxDepth - 1, maxArrayLength);
    } catch {
      sanitized[key] = '[Error reading property]';
    }
  }

  if (Object.keys(result).length > 50) {
    sanitized['...'] = `${Object.keys(result).length - 50} more properties`;
  }

  return sanitized;
}

/**
 * Execute code with automatic retries on transient failures.
 */
export async function executeCodeWithRetry(
  request: CodeExecutionRequest,
  maxRetries: number = 2
): Promise<CodeExecutionResult> {
  let lastError: CodeExecutionResult | null = null;

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    const result = await executeCode(request);

    if (result.success) {
      return result;
    }

    // Check if error is retryable
    const isRetryable = result.error && (
      result.error.includes('Busy') ||
      result.error.includes('timeout') ||
      result.error.includes('GeneralException')
    );

    if (!isRetryable || attempt === maxRetries) {
      return result;
    }

    lastError = result;
    // Wait before retry (exponential backoff)
    await new Promise(resolve => setTimeout(resolve, 1000 * Math.pow(2, attempt)));
  }

  return lastError!;
}
