/**
 * Basic Convenience Tools
 *
 * Simple tools for common operations. These don't require Claude to write
 * They provide typed shortcuts for the workbook operations exposed to the model.
 */

import { ToolResult } from '../../types/excel';

/**
 * Read values from a range.
 */
export async function readRange(
  address: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);
      range.load('values, address, rowCount, columnCount');
      await context.sync();

      return {
        success: true,
        data: {
          address: range.address,
          values: range.values,
          rowCount: range.rowCount,
          columnCount: range.columnCount
        }
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Write values to a range.
 */
export async function writeRange(
  address: string,
  values: any[][],
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);
      range.values = values;
      await context.sync();

      return {
        success: true,
        message: `Wrote ${values.length} rows to ${address}`
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Set a formula in a cell or range.
 */
export async function setFormula(
  address: string,
  formula: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);
      range.formulas = [[formula]];
      await context.sync();

      // Read back the calculated value
      range.load('values');
      await context.sync();

      return {
        success: true,
        message: `Set formula in ${address}`,
        data: { calculatedValue: range.values[0][0] }
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Create a table from a range.
 */
export async function createTable(
  address: string,
  tableName: string,
  hasHeaders: boolean = true,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const table = worksheet.tables.add(address, hasHeaders);
      table.name = tableName;

      table.load('name, columns/items/name');
      await context.sync();

      return {
        success: true,
        message: `Created table "${tableName}"`,
        data: {
          name: table.name,
          columns: table.columns.items.map(c => c.name)
        }
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Sort a range or table.
 */
export async function sortRange(
  address: string,
  sortBy: Array<{ column: number; ascending: boolean }>,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);
      range.sort.apply(
        sortBy.map(s => ({
          key: s.column,
          ascending: s.ascending
        }))
      );

      await context.sync();

      return {
        success: true,
        message: `Sorted range ${address}`
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Filter a table by column values.
 */
export async function filterTable(
  tableName: string,
  columnName: string,
  values: string[]
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const table = context.workbook.tables.getItem(tableName);
      const column = table.columns.getItem(columnName);

      column.filter.apply({
        filterOn: Excel.FilterOn.values,
        values: values
      });

      await context.sync();

      return {
        success: true,
        message: `Filtered "${tableName}" by ${columnName}: ${values.join(', ')}`
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Clear all filters from a table.
 */
export async function clearFilters(tableName: string): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const table = context.workbook.tables.getItem(tableName);
      table.clearFilters();
      await context.sync();

      return {
        success: true,
        message: `Cleared filters from "${tableName}"`
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Format a range (basic formatting).
 */
export async function formatRange(
  address: string,
  format: {
    fillColor?: string;
    fontColor?: string;
    bold?: boolean;
    fontSize?: number;
    numberFormat?: string;
    horizontalAlignment?: 'left' | 'center' | 'right';
  },
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);

      if (format.fillColor) {
        range.format.fill.color = format.fillColor;
      }
      if (format.fontColor) {
        range.format.font.color = format.fontColor;
      }
      if (format.bold !== undefined) {
        range.format.font.bold = format.bold;
      }
      if (format.fontSize) {
        range.format.font.size = format.fontSize;
      }
      if (format.numberFormat) {
        range.numberFormat = [[format.numberFormat]];
      }
      if (format.horizontalAlignment) {
        const alignmentMap: Record<string, Excel.HorizontalAlignment> = {
          left: Excel.HorizontalAlignment.left,
          center: Excel.HorizontalAlignment.center,
          right: Excel.HorizontalAlignment.right,
        };
        range.format.horizontalAlignment = alignmentMap[format.horizontalAlignment];
      }

      await context.sync();

      return {
        success: true,
        message: `Formatted range ${address}`
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Create a chart.
 */
export async function createChart(
  dataRange: string,
  chartType: 'column' | 'line' | 'pie' | 'bar' | 'scatter' | 'area',
  title?: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    const chartTypeMap: Record<string, Excel.ChartType> = {
      column: Excel.ChartType.columnClustered,
      line: Excel.ChartType.line,
      pie: Excel.ChartType.pie,
      bar: Excel.ChartType.barClustered,
      scatter: Excel.ChartType.xyscatter,
      area: Excel.ChartType.area
    };

    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(dataRange);
      const chart = worksheet.charts.add(chartTypeMap[chartType], range);

      if (title) {
        chart.title.text = title;
      }

      chart.load('name');
      await context.sync();

      return {
        success: true,
        message: `Created ${chartType} chart`,
        data: { chartName: chart.name }
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Add a new worksheet.
 */
export async function addWorksheet(name?: string): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.add(name);
      sheet.activate();
      sheet.load('name');
      await context.sync();

      return {
        success: true,
        message: `Created worksheet "${sheet.name}"`,
        data: { sheetName: sheet.name }
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Delete rows from a range.
 */
export async function deleteRows(
  address: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);
      range.delete(Excel.DeleteShiftDirection.up);
      await context.sync();

      return {
        success: true,
        message: `Deleted rows at ${address}`
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Insert rows at a position.
 */
export async function insertRows(
  address: string,
  count: number = 1,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      // Get the row range and insert
      const range = worksheet.getRange(address);
      for (let i = 0; i < count; i++) {
        range.insert(Excel.InsertShiftDirection.down);
      }
      await context.sync();

      return {
        success: true,
        message: `Inserted ${count} row(s) at ${address}`
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Auto-fit columns in a range.
 */
export async function autoFitColumns(
  address: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);
      range.format.autofitColumns();
      await context.sync();

      return {
        success: true,
        message: `Auto-fit columns for ${address}`
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Analyze formulas in a range - detect errors, show current formulas.
 */
export async function analyzeFormulas(
  address: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);
      range.load(['formulas', 'values', 'address', 'rowCount', 'columnCount']);
      await context.sync();

      const analysis: {
        address: string;
        formula: string;
        value: unknown;
        hasError: boolean;
        errorType?: string;
      }[] = [];

      const errorPatterns = ['#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#NULL!', '#NUM!', '#N/A', '#SPILL!', '#CALC!'];

      for (let row = 0; row < range.rowCount; row++) {
        for (let col = 0; col < range.columnCount; col++) {
          const formula = range.formulas[row][col];
          const value = range.values[row][col];

          // Only include cells with formulas
          if (typeof formula === 'string' && formula.startsWith('=')) {
            const cellAddress = getCellAddress(range.address, row, col);
            const valueStr = String(value);
            const hasError = errorPatterns.some(err => valueStr.includes(err));

            analysis.push({
              address: cellAddress,
              formula,
              value,
              hasError,
              errorType: hasError ? valueStr : undefined,
            });
          }
        }
      }

      const errorCount = analysis.filter(a => a.hasError).length;
      const formulaCount = analysis.length;

      return {
        success: true,
        data: {
          range: range.address,
          totalFormulas: formulaCount,
          errorCount,
          formulas: analysis,
        },
        message: `Found ${formulaCount} formulas, ${errorCount} with errors`,
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Helper to get cell address from range address and row/col offset.
 */
function getCellAddress(rangeAddress: string, rowOffset: number, colOffset: number): string {
  // Extract sheet name if present
  const parts = rangeAddress.split('!');
  const sheetPrefix = parts.length > 1 ? parts[0] + '!' : '';
  const addr = parts.length > 1 ? parts[1] : parts[0];

  // Get the starting cell (e.g., "A1" from "A1:D10")
  const startCell = addr.split(':')[0];

  // Parse column letters and row number
  const match = startCell.match(/^([A-Z]+)(\d+)$/);
  if (!match) return rangeAddress;

  const startCol = match[1];
  const startRow = parseInt(match[2], 10);

  // Convert column letters to number
  let colNum = 0;
  for (let i = 0; i < startCol.length; i++) {
    colNum = colNum * 26 + (startCol.charCodeAt(i) - 64);
  }

  // Add offsets
  const newColNum = colNum + colOffset;
  const newRowNum = startRow + rowOffset;

  // Convert back to column letters
  let newCol = '';
  let tempCol = newColNum;
  while (tempCol > 0) {
    const remainder = (tempCol - 1) % 26;
    newCol = String.fromCharCode(65 + remainder) + newCol;
    tempCol = Math.floor((tempCol - 1) / 26);
  }

  return `${sheetPrefix}${newCol}${newRowNum}`;
}

/**
 * Get context for formula suggestion - reads data range to help AI suggest formulas.
 */
export async function getFormulaContext(
  targetCell: string,
  dataRange: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(dataRange);
      range.load(['values', 'address', 'rowCount', 'columnCount']);

      const targetRange = worksheet.getRange(targetCell);
      targetRange.load('address');

      await context.sync();

      // Get headers (first row) and sample data
      const headers = range.rowCount > 0 ? range.values[0] : [];
      const sampleData = range.values.slice(0, Math.min(6, range.rowCount));

      // Detect data types in each column
      const columnTypes = headers.map((_, colIndex) => {
        const values = range.values.slice(1).map(row => row[colIndex]);
        const nonEmpty = values.filter(v => v !== '' && v !== null);
        if (nonEmpty.length === 0) return 'empty';

        const isNumeric = nonEmpty.every(v => typeof v === 'number' || !isNaN(Number(v)));
        if (isNumeric) return 'number';

        const isDate = nonEmpty.every(v => {
          if (typeof v === 'number') return true; // Excel serial date
          const parsed = Date.parse(String(v));
          return !isNaN(parsed);
        });
        if (isDate) return 'date';

        return 'text';
      });

      return {
        success: true,
        data: {
          targetCell: targetRange.address,
          dataRange: range.address,
          rowCount: range.rowCount,
          columnCount: range.columnCount,
          headers,
          columnTypes,
          sampleData,
        },
        message: `Context for ${targetRange.address} with data from ${range.address}`,
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Capture a range as an image for visual verification.
 * Returns base64 PNG image of the specified range.
 */
export async function captureRangeImage(
  address: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = worksheet.getRange(address);
      range.load('address');
      await context.sync();

      // Get the image as base64 PNG
      const imageResult = range.getImage();
      await context.sync();

      return {
        success: true,
        data: {
          address: range.address,
          imageBase64: imageResult.value,
          mimeType: 'image/png',
        },
        message: `Captured image of range ${range.address}`,
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Capture a chart as an image for visual verification.
 * Returns base64 PNG image of the specified chart.
 */
export async function captureChartImage(
  chartName: string,
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const chart = worksheet.charts.getItem(chartName);
      chart.load(['name', 'title/text', 'chartType']);
      await context.sync();

      // Get the chart image as base64 PNG
      const imageResult = chart.getImage(
        600, // width
        400, // height
        'Fit' // fittingMode
      );
      await context.sync();

      return {
        success: true,
        data: {
          chartName: chart.name,
          chartTitle: chart.title?.text || 'Untitled',
          chartType: chart.chartType,
          imageBase64: imageResult.value,
          mimeType: 'image/png',
        },
        message: `Captured image of chart "${chart.name}"`,
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * Capture the used range of the active sheet as an image.
 * Useful for getting an overview of the current data.
 */
export async function captureUsedRangeImage(
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const usedRange = worksheet.getUsedRange();
      usedRange.load(['address', 'rowCount', 'columnCount']);
      await context.sync();

      // Limit the range to avoid huge images
      const maxRows = Math.min(usedRange.rowCount, 50);
      const maxCols = Math.min(usedRange.columnCount, 20);

      // Get the limited range
      const limitedRange = worksheet.getRangeByIndexes(0, 0, maxRows, maxCols);
      const imageResult = limitedRange.getImage();
      await context.sync();

      return {
        success: true,
        data: {
          address: usedRange.address,
          rowCount: usedRange.rowCount,
          columnCount: usedRange.columnCount,
          capturedRows: maxRows,
          capturedCols: maxCols,
          imageBase64: imageResult.value,
          mimeType: 'image/png',
          note: usedRange.rowCount > maxRows || usedRange.columnCount > maxCols
            ? `Image limited to ${maxRows}x${maxCols} cells. Full range is ${usedRange.rowCount}x${usedRange.columnCount}.`
            : undefined,
        },
        message: `Captured image of used range ${usedRange.address}`,
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}

/**
 * List all charts in the active sheet for visual verification.
 */
export async function listCharts(
  sheet?: string
): Promise<ToolResult> {
  try {
    return await Excel.run(async (context) => {
      const worksheet = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      worksheet.load('name');
      const charts = worksheet.charts;
      charts.load(['items/name', 'items/title/text', 'items/chartType']);
      await context.sync();

      const chartList = charts.items.map(chart => ({
        name: chart.name,
        title: chart.title?.text || 'Untitled',
        type: chart.chartType,
      }));

      return {
        success: true,
        data: {
          sheetName: worksheet.name,
          charts: chartList,
          count: chartList.length,
        },
        message: `Found ${chartList.length} chart(s) in "${worksheet.name}"`,
      };
    });
  } catch (error: any) {
    return { success: false, error: error.message };
  }
}
