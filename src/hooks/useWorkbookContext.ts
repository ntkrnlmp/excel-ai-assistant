/**
 * Smart Workbook Context Hook
 *
 * Caches workbook context and only refetches when needed.
 * Tracks sheet changes to minimize API token usage.
 */

import { useState, useCallback, useRef } from 'react';
import { extractWorkbookContext } from '../services/excel/contextExtractor';
import type { WorkbookContext } from '../types/excel';

interface CachedContext {
  context: WorkbookContext;
  timestamp: number;
  activeSheetName: string;
  selectionAddress: string;
}

const CACHE_TTL = 5000; // 5 seconds cache validity

export function useWorkbookContext() {
  const [isLoading, setIsLoading] = useState(false);
  const cacheRef = useRef<CachedContext | null>(null);
  const lastErrorRef = useRef<string | null>(null);

  // Get minimal context (just active sheet name and selection) for cache validation
  const getMinimalContext = useCallback(async (): Promise<{ sheetName: string; selection: string } | null> => {
    try {
      return await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        const selection = context.workbook.getSelectedRange();
        sheet.load('name');
        selection.load('address');
        await context.sync();
        return { sheetName: sheet.name, selection: selection.address };
      });
    } catch {
      return null;
    }
  }, []);

  // Check if cache is still valid
  const isCacheValid = useCallback(async (): Promise<boolean> => {
    if (!cacheRef.current) return false;

    const now = Date.now();
    if (now - cacheRef.current.timestamp > CACHE_TTL) return false;

    // Quick check if sheet/selection changed
    const minimal = await getMinimalContext();
    if (!minimal) return false;

    return (
      minimal.sheetName === cacheRef.current.activeSheetName &&
      minimal.selection === cacheRef.current.selectionAddress
    );
  }, [getMinimalContext]);

  // Get context - uses cache if valid, otherwise refetches
  const getContext = useCallback(async (forceRefresh = false): Promise<WorkbookContext | null> => {
    // Check cache first (unless forced refresh)
    if (!forceRefresh && await isCacheValid()) {
      return cacheRef.current!.context;
    }

    setIsLoading(true);
    lastErrorRef.current = null;

    try {
      const ctx = await extractWorkbookContext();

      // Update cache
      cacheRef.current = {
        context: ctx,
        timestamp: Date.now(),
        activeSheetName: ctx.activeSheet.name,
        selectionAddress: ctx.selection?.address || '',
      };

      return ctx;
    } catch (err) {
      lastErrorRef.current = err instanceof Error ? err.message : 'Unknown error';
      return null;
    } finally {
      setIsLoading(false);
    }
  }, [isCacheValid]);

  // Format context for AI - smart formatting based on what's needed
  const formatContextForAI = useCallback((ctx: WorkbookContext, options?: {
    includeSelection?: boolean;
    includeTableInfo?: boolean;
    maxPreviewRows?: number;
  }): string => {
    const {
      includeSelection = true,
      includeTableInfo = true,
      maxPreviewRows = 5,
    } = options || {};

    const parts: string[] = [];

    // Always include sheet info
    parts.push(`Sheet: ${ctx.activeSheet.name}`);

    if (ctx.activeSheet.usedRange) {
      parts.push(`Used range: ${ctx.activeSheet.usedRange} (${ctx.activeSheet.rowCount} rows x ${ctx.activeSheet.columnCount} cols)`);
    }

    // Table info (compact)
    if (includeTableInfo && ctx.tables.length > 0) {
      const tableInfo = ctx.tables.map(t => `${t.name}(${t.range})`).join(', ');
      parts.push(`Tables: ${tableInfo}`);
    }

    // Selection preview (limited)
    if (includeSelection && ctx.selection?.preview?.length) {
      parts.push(`Selection: ${ctx.selection.address}`);
      const preview = ctx.selection.preview
        .slice(0, maxPreviewRows)
        .map(row => row.map(c => c === null ? '' : String(c).slice(0, 50)).join('\t'))
        .join('\n');
      parts.push('```\n' + preview + '\n```');
    }

    return parts.join('\n');
  }, []);

  // Invalidate cache (call when user makes changes)
  const invalidateCache = useCallback(() => {
    cacheRef.current = null;
  }, []);

  return {
    getContext,
    formatContextForAI,
    invalidateCache,
    isLoading,
    lastError: lastErrorRef.current,
  };
}
