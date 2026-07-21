/**
 * Core types for Excel AI Assistant
 */

// Workbook context provided to Claude
export interface WorkbookContext {
  activeSheet: SheetInfo;
  sheets: SheetInfo[];
  tables: TableInfo[];
  pivotTables: PivotTableInfo[];
  charts: ChartInfo[];
  namedRanges: NamedRangeInfo[];
  selection: SelectionInfo | null;
}

export interface SheetInfo {
  name: string;
  index: number;
  isActive: boolean;
  usedRange: string | null; // e.g., "A1:D100"
  rowCount: number;
  columnCount: number;
}

export interface TableInfo {
  name: string;
  sheet: string;
  range: string;
  columns: string[];
  rowCount: number;
  hasHeaders: boolean;
  hasFilters: boolean;
}

export interface PivotTableInfo {
  name: string;
  sheet: string;
  sourceRange: string;
  rows: string[];
  columns: string[];
  values: string[];
  filters: string[];
}

export interface ChartInfo {
  name: string;
  sheet: string;
  type: string;
  title: string | null;
  dataRange: string | null;
}

export interface NamedRangeInfo {
  name: string;
  range: string;
  scope: 'workbook' | 'sheet';
}

export interface SelectionInfo {
  address: string;
  sheet: string;
  rowCount: number;
  columnCount: number;
  preview: unknown[][] | null; // First few rows of data
}

// Tool types
export interface ToolResult {
  success: boolean;
  data?: Record<string, unknown>;
  error?: string;
  message?: string;
}
