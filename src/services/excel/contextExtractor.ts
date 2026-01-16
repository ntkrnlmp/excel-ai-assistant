/**
 * Context Extractor Service
 *
 * Extracts current workbook state to provide Claude with context
 * about what's in the spreadsheet.
 */

import {
  WorkbookContext,
  SheetInfo,
  TableInfo,
  PivotTableInfo,
  ChartInfo,
  NamedRangeInfo,
  SelectionInfo
} from '../../types/excel';

/**
 * Extract ULTRA-MINIMAL workbook context for Claude.
 * Just enough to know what exists - AI explores with tools.
 */
export async function extractWorkbookContext(): Promise<WorkbookContext> {
  return await Excel.run(async (context) => {
    const workbook = context.workbook;

    const worksheets = workbook.worksheets;
    const tables = workbook.tables;
    const activeSheet = workbook.worksheets.getActiveWorksheet();
    const selection = workbook.getSelectedRange();

    worksheets.load('items/name');
    tables.load('items/name');
    activeSheet.load('name');
    selection.load('address');

    await context.sync();

    // Just sheet names
    const sheetsInfo: SheetInfo[] = worksheets.items.map((sheet, i) => ({
      name: sheet.name,
      index: i,
      isActive: sheet.name === activeSheet.name,
      usedRange: null,
      rowCount: 0,
      columnCount: 0
    }));

    // Just table names
    const tablesInfo: TableInfo[] = tables.items.map(table => ({
      name: table.name,
      sheet: '',
      range: '',
      columns: [],
      rowCount: 0,
      hasHeaders: true,
      hasFilters: false
    }));

    return {
      activeSheet: sheetsInfo.find(s => s.isActive)!,
      sheets: sheetsInfo,
      tables: tablesInfo,
      pivotTables: [],
      charts: [],
      namedRanges: [],
      selection: {
        address: selection.address,
        sheet: activeSheet.name,
        rowCount: 0,
        columnCount: 0,
        preview: null
      }
    };
  });
}

/**
 * Get a quick summary of the workbook for display in UI.
 */
export async function getQuickSummary(): Promise<string> {
  const ctx = await extractWorkbookContext();

  const parts: string[] = [];
  parts.push(`📊 ${ctx.sheets.length} sheet${ctx.sheets.length !== 1 ? 's' : ''}`);

  if (ctx.tables.length > 0) {
    parts.push(`📋 ${ctx.tables.length} table${ctx.tables.length !== 1 ? 's' : ''}`);
  }

  if (ctx.pivotTables.length > 0) {
    parts.push(`📈 ${ctx.pivotTables.length} pivot`);
  }

  if (ctx.charts.length > 0) {
    parts.push(`📉 ${ctx.charts.length} chart${ctx.charts.length !== 1 ? 's' : ''}`);
  }

  if (ctx.selection) {
    parts.push(`✓ Selected: ${ctx.selection.address}`);
  }

  return parts.join(' | ');
}

/**
 * Read data from a specific range for analysis.
 */
export async function readRangeData(
  address: string,
  options: { includeFormulas?: boolean; maxRows?: number } = {}
): Promise<{ values: any[][]; formulas?: any[][]; rowCount: number; columnCount: number }> {
  const { includeFormulas = false, maxRows = 1000 } = options;

  return await Excel.run(async (context) => {
    const range = context.workbook.worksheets.getActiveWorksheet().getRange(address);

    const propsToLoad = ['values', 'rowCount', 'columnCount'];
    if (includeFormulas) propsToLoad.push('formulas');

    range.load(propsToLoad.join(', '));
    await context.sync();

    let values = range.values;
    let formulas = includeFormulas ? range.formulas : undefined;

    // Truncate if too large
    if (values.length > maxRows) {
      values = values.slice(0, maxRows);
      if (formulas) formulas = formulas.slice(0, maxRows);
    }

    return {
      values,
      formulas,
      rowCount: range.rowCount,
      columnCount: range.columnCount
    };
  });
}

/**
 * Get table data by name.
 */
export async function getTableData(
  tableName: string,
  options: { maxRows?: number } = {}
): Promise<{ headers: string[]; data: any[][]; totalRows: number }> {
  const { maxRows = 1000 } = options;

  return await Excel.run(async (context) => {
    const table = context.workbook.tables.getItem(tableName);
    const headerRange = table.getHeaderRowRange();
    const dataRange = table.getDataBodyRange();

    headerRange.load('values');
    dataRange.load('values, rowCount');

    await context.sync();

    let data = dataRange.values;
    if (data.length > maxRows) {
      data = data.slice(0, maxRows);
    }

    return {
      headers: headerRange.values[0],
      data,
      totalRows: dataRange.rowCount
    };
  });
}
