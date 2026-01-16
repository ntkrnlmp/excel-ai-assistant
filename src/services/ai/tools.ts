/**
 * Tool Definitions for Claude
 *
 * These are the tools Claude can use to interact with Excel.
 * The main star is `execute_excel_code` which gives full API access.
 */

import Anthropic from '@anthropic-ai/sdk';
import { executeCodeWithRetry } from '../excel/codeExecutor';
import { extractWorkbookContext, readRangeData, getTableData } from '../excel/contextExtractor';
import * as basicTools from '../excel/basicTools';
import { useUndoStore, captureRangeState } from '../../store/undoStore';

// Helper to get active sheet name
async function getActiveSheetName(): Promise<string> {
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.load('name');
    await context.sync();
    return sheet.name;
  });
}

// Tool definitions for Claude
export const toolDefinitions: Anthropic.Tool[] = [
  // ============================================
  // THE MAIN TOOL - Full Code Execution
  // ============================================
  {
    name: 'execute_excel_code',
    description: `Execute Office.js JavaScript code directly in Excel. This is your main tool for complex operations.

The code runs inside Excel.run() with access to:
- \`context\` - The Excel.RequestContext
- \`Excel\` - The Excel namespace with all enums and types
- \`console\` - For logging (logs are captured and returned)

IMPORTANT PATTERNS:
1. Always use \`await context.sync()\` after queuing operations
2. Use \`range.load("property")\` before reading properties
3. Values are always 2D arrays: [[row1], [row2]]
4. Return data you want to see in the result

Example - Read and transform data:
\`\`\`
const sheet = context.workbook.worksheets.getActiveWorksheet();
const range = sheet.getRange("A1:D100");
range.load("values");
await context.sync();

// Transform data
const filtered = range.values.filter(row => row[1] > 100);
console.log(\`Found \${filtered.length} rows\`);

return filtered;
\`\`\``,
    input_schema: {
      type: 'object' as const,
      properties: {
        code: {
          type: 'string',
          description: 'The Office.js code to execute. Do not include Excel.run() wrapper - it is added automatically.'
        },
        description: {
          type: 'string',
          description: 'Brief description of what this code does (for logging)'
        }
      },
      required: ['code', 'description']
    }
  },

  // ============================================
  // CONTEXT TOOLS - Get workbook information
  // ============================================
  {
    name: 'get_workbook_context',
    description: 'Get full context about the current workbook: sheets, tables, charts, pivot tables, selection, etc. Call this first to understand what you\'re working with.',
    input_schema: {
      type: 'object' as const,
      properties: {},
      required: []
    }
  },
  {
    name: 'read_range',
    description: 'Read values from a specific range. Quick way to get data without writing code.',
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Range address like "A1:D100" or "A:A" for entire column'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional, defaults to active sheet)'
        }
      },
      required: ['address']
    }
  },
  {
    name: 'get_table_data',
    description: 'Read data from a named table. Returns headers and data rows.',
    input_schema: {
      type: 'object' as const,
      properties: {
        tableName: {
          type: 'string',
          description: 'Name of the table'
        },
        maxRows: {
          type: 'number',
          description: 'Maximum rows to return (default 1000)'
        }
      },
      required: ['tableName']
    }
  },

  // ============================================
  // CONVENIENCE TOOLS - Common operations
  // ============================================
  {
    name: 'write_range',
    description: 'Write values to a range. Quick way to write data without code.',
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Starting cell address like "A1"'
        },
        values: {
          type: 'array',
          items: { type: 'array', items: {} },
          description: '2D array of values to write'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['address', 'values']
    }
  },
  {
    name: 'set_formula',
    description: 'Set a formula in a cell. Supports dynamic array formulas like FILTER, SORT, UNIQUE.',
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Cell address like "E1"'
        },
        formula: {
          type: 'string',
          description: 'Formula starting with = like "=SUM(A1:A10)" or "=FILTER(A:D, B:B>100)"'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['address', 'formula']
    }
  },
  {
    name: 'create_table',
    description: 'Create an Excel table from a range.',
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Range address for the table'
        },
        tableName: {
          type: 'string',
          description: 'Name for the new table'
        },
        hasHeaders: {
          type: 'boolean',
          description: 'Whether first row contains headers (default true)'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['address', 'tableName']
    }
  },
  {
    name: 'sort_range',
    description: 'Sort a range by one or more columns.',
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Range to sort'
        },
        sortBy: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              column: { type: 'number', description: 'Column index (0-based)' },
              ascending: { type: 'boolean', description: 'Sort ascending (true) or descending (false)' }
            },
            required: ['column', 'ascending']
          },
          description: 'Sort criteria'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['address', 'sortBy']
    }
  },
  {
    name: 'filter_table',
    description: 'Filter a table by column values.',
    input_schema: {
      type: 'object' as const,
      properties: {
        tableName: {
          type: 'string',
          description: 'Name of the table'
        },
        columnName: {
          type: 'string',
          description: 'Column to filter'
        },
        values: {
          type: 'array',
          items: { type: 'string' },
          description: 'Values to show (others will be hidden)'
        }
      },
      required: ['tableName', 'columnName', 'values']
    }
  },
  {
    name: 'clear_filters',
    description: 'Clear all filters from a table.',
    input_schema: {
      type: 'object' as const,
      properties: {
        tableName: {
          type: 'string',
          description: 'Name of the table'
        }
      },
      required: ['tableName']
    }
  },
  {
    name: 'format_range',
    description: 'Apply formatting to a range.',
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Range to format'
        },
        format: {
          type: 'object',
          properties: {
            fillColor: { type: 'string', description: 'Background color (hex like #FF0000)' },
            fontColor: { type: 'string', description: 'Font color (hex)' },
            bold: { type: 'boolean', description: 'Bold text' },
            fontSize: { type: 'number', description: 'Font size in points' },
            numberFormat: { type: 'string', description: 'Number format like "$#,##0.00" or "0.00%"' },
            horizontalAlignment: { type: 'string', enum: ['left', 'center', 'right'] }
          },
          description: 'Format options'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['address', 'format']
    }
  },
  {
    name: 'create_chart',
    description: 'Create a chart from data.',
    input_schema: {
      type: 'object' as const,
      properties: {
        dataRange: {
          type: 'string',
          description: 'Range containing chart data'
        },
        chartType: {
          type: 'string',
          enum: ['column', 'line', 'pie', 'bar', 'scatter', 'area'],
          description: 'Type of chart'
        },
        title: {
          type: 'string',
          description: 'Chart title (optional)'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['dataRange', 'chartType']
    }
  },
  {
    name: 'add_worksheet',
    description: 'Add a new worksheet.',
    input_schema: {
      type: 'object' as const,
      properties: {
        name: {
          type: 'string',
          description: 'Name for the new sheet (optional, auto-generated if not provided)'
        }
      },
      required: []
    }
  },
  {
    name: 'autofit_columns',
    description: 'Auto-fit column widths to content.',
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Range whose columns to auto-fit'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['address']
    }
  },

  // ============================================
  // FORMULA HELPER - Analyze and fix formulas
  // ============================================
  {
    name: 'analyze_formulas',
    description: `Analyze formulas in a range. Returns current formulas, identifies errors, and provides context for fixing them.
Use this when user asks to:
- Fix formula errors (#REF!, #VALUE!, #NAME?, etc.)
- Check or debug existing formulas
- Understand what formulas are doing`,
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Range to analyze (e.g., "A1:D10" or "B:B" for entire column)'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['address']
    }
  },
  {
    name: 'fix_formula',
    description: `Fix or replace a formula in a cell. Use after analyzing formulas to correct errors.
Supports fixing common issues like:
- Broken references (#REF!)
- Missing functions (#NAME?)
- Type mismatches (#VALUE!)
- Circular references`,
    input_schema: {
      type: 'object' as const,
      properties: {
        address: {
          type: 'string',
          description: 'Cell address to fix'
        },
        newFormula: {
          type: 'string',
          description: 'The corrected formula (must start with =)'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['address', 'newFormula']
    }
  },
  {
    name: 'suggest_formula',
    description: `Suggest a formula based on data and user intent. Use when user describes what calculation they want.
Good for:
- Aggregations (SUM, AVERAGE, COUNT, etc.)
- Lookups (VLOOKUP, XLOOKUP, INDEX/MATCH)
- Conditionals (IF, IFS, SWITCH)
- Text operations (CONCATENATE, LEFT, RIGHT, etc.)
- Date calculations`,
    input_schema: {
      type: 'object' as const,
      properties: {
        targetCell: {
          type: 'string',
          description: 'Where to place the formula'
        },
        intent: {
          type: 'string',
          description: 'What the user wants to calculate (e.g., "sum of column B where column A is Sales")'
        },
        dataRange: {
          type: 'string',
          description: 'Range containing the source data'
        },
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: ['targetCell', 'intent', 'dataRange']
    }
  },

  // ============================================
  // CHART TOOLS
  // ============================================
  {
    name: 'list_charts',
    description: `List all charts in a worksheet.`,
    input_schema: {
      type: 'object' as const,
      properties: {
        sheet: {
          type: 'string',
          description: 'Sheet name (optional)'
        }
      },
      required: []
    }
  }
];

/**
 * Execute a tool call from Claude.
 */
export async function executeTool(
  toolName: string,
  toolInput: Record<string, any>
): Promise<any> {
  switch (toolName) {
    // Main code execution tool
    case 'execute_excel_code':
      return await executeCodeWithRetry({
        code: toolInput.code,
        description: toolInput.description
      });

    // Context tools
    case 'get_workbook_context':
      return await extractWorkbookContext();

    case 'read_range':
      return await basicTools.readRange(toolInput.address, toolInput.sheet);

    case 'get_table_data':
      return await getTableData(toolInput.tableName, { maxRows: toolInput.maxRows });

    // Convenience tools with undo support
    case 'write_range': {
      const sheetName = toolInput.sheet || await getActiveSheetName();
      const prevState = await captureRangeState(sheetName, toolInput.address);
      const result = await basicTools.writeRange(toolInput.address, toolInput.values, toolInput.sheet);
      if (result.success !== false && prevState) {
        useUndoStore.getState().pushUndo({
          description: `Upisao u ${toolInput.address}`,
          type: 'write',
          sheetName,
          address: toolInput.address,
          previousValues: prevState.values,
          previousFormulas: prevState.formulas,
        });
      }
      return result;
    }

    case 'set_formula': {
      const sheetName = toolInput.sheet || await getActiveSheetName();
      const prevState = await captureRangeState(sheetName, toolInput.address);
      const result = await basicTools.setFormula(toolInput.address, toolInput.formula, toolInput.sheet);
      if (result.success !== false && prevState) {
        useUndoStore.getState().pushUndo({
          description: `Postavio formulu na ${toolInput.address}`,
          type: 'formula',
          sheetName,
          address: toolInput.address,
          previousValues: prevState.values,
          previousFormulas: prevState.formulas,
        });
      }
      return result;
    }

    case 'create_table':
      return await basicTools.createTable(
        toolInput.address,
        toolInput.tableName,
        toolInput.hasHeaders ?? true,
        toolInput.sheet
      );

    case 'sort_range':
      return await basicTools.sortRange(toolInput.address, toolInput.sortBy, toolInput.sheet);

    case 'filter_table':
      return await basicTools.filterTable(toolInput.tableName, toolInput.columnName, toolInput.values);

    case 'clear_filters':
      return await basicTools.clearFilters(toolInput.tableName);

    case 'format_range':
      return await basicTools.formatRange(toolInput.address, toolInput.format, toolInput.sheet);

    case 'create_chart': {
      const sheetName = toolInput.sheet || await getActiveSheetName();
      const result = await basicTools.createChart(
        toolInput.dataRange,
        toolInput.chartType,
        toolInput.title,
        toolInput.sheet
      );
      if (result.success && result.data?.chartName) {
        useUndoStore.getState().pushUndo({
          description: `Kreirao ${toolInput.chartType} grafikon`,
          type: 'chart',
          sheetName,
          createdObjectName: result.data.chartName,
          createdObjectType: 'chart',
        });
      }
      return result;
    }

    case 'add_worksheet':
      return await basicTools.addWorksheet(toolInput.name);

    case 'autofit_columns':
      return await basicTools.autoFitColumns(toolInput.address, toolInput.sheet);

    // Formula helper tools
    case 'analyze_formulas':
      return await basicTools.analyzeFormulas(toolInput.address, toolInput.sheet);

    case 'fix_formula':
      return await basicTools.setFormula(toolInput.address, toolInput.newFormula, toolInput.sheet);

    case 'suggest_formula':
      // This tool is mainly for AI to understand intent - it returns context for AI to generate formula
      return await basicTools.getFormulaContext(toolInput.targetCell, toolInput.dataRange, toolInput.sheet);

    case 'list_charts':
      return await basicTools.listCharts(toolInput.sheet);

    default:
      return { success: false, error: `Unknown tool: ${toolName}` };
  }
}
