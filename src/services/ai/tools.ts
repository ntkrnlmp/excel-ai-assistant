import type Anthropic from '@anthropic-ai/sdk';
import { extractWorkbookContext, getTableData } from '../excel/contextExtractor';
import * as basicTools from '../excel/basicTools';
import { useUndoStore, captureRangeState } from '../../store/undoStore';
import {
  describeCapability,
  isWorkbookCapability,
  requiresConfirmation,
  type WorkbookCapability,
} from '../excel/capabilityPolicy';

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
export interface ToolExecutionOptions {
  confirmMutation?: (description: string) => boolean | Promise<boolean>;
}

export interface CapabilityAuthorization {
  allowed: boolean;
  reason?: string;
}

export async function authorizeCapability(
  capability: WorkbookCapability,
  input: Record<string, unknown>,
  options: ToolExecutionOptions = {},
): Promise<CapabilityAuthorization> {
  if (!requiresConfirmation(capability)) {
    return { allowed: true };
  }

  const confirmMutation = options.confirmMutation ?? defaultMutationConfirmation;
  const description = describeCapability(capability, input);
  const approved = await confirmMutation(`Allow Excel Assistant to ${description}?`);
  return approved
    ? { allowed: true }
    : { allowed: false, reason: `User declined: ${description}` };
}

export async function executeTool(
  toolName: string,
  toolInput: Record<string, unknown>,
  options: ToolExecutionOptions = {},
): Promise<unknown> {
  if (!isWorkbookCapability(toolName)) {
    return { success: false, error: `Unknown tool: ${toolName}` };
  }

  const confirmation = await authorizeCapability(toolName, toolInput, options);
  if (!confirmation.allowed) {
    return { success: false, error: confirmation.reason };
  }

  switch (toolName) {
    // Context tools
    case 'get_workbook_context':
      return await extractWorkbookContext();

    case 'read_range':
      return await basicTools.readRange(requiredString(toolInput, 'address'), optionalString(toolInput, 'sheet'));

    case 'get_table_data':
      return await getTableData(requiredString(toolInput, 'tableName'), { maxRows: optionalNumber(toolInput, 'maxRows') });

    // Convenience tools with undo support
    case 'write_range': {
      const address = requiredString(toolInput, 'address');
      const sheet = optionalString(toolInput, 'sheet');
      const values = requiredMatrix(toolInput, 'values');
      const sheetName = sheet || await getActiveSheetName();
      const prevState = await captureRangeState(sheetName, address);
      const result = await basicTools.writeRange(address, values, sheet);
      if (result.success !== false && prevState) {
        useUndoStore.getState().pushUndo({
          description: `Upisao u ${address}`,
          type: 'write',
          sheetName,
          address,
          previousValues: prevState.values,
          previousFormulas: prevState.formulas,
        });
      }
      return result;
    }

    case 'set_formula': {
      const address = requiredString(toolInput, 'address');
      const sheet = optionalString(toolInput, 'sheet');
      const sheetName = sheet || await getActiveSheetName();
      const prevState = await captureRangeState(sheetName, address);
      const result = await basicTools.setFormula(address, requiredString(toolInput, 'formula'), sheet);
      if (result.success !== false && prevState) {
        useUndoStore.getState().pushUndo({
          description: `Postavio formulu na ${address}`,
          type: 'formula',
          sheetName,
          address,
          previousValues: prevState.values,
          previousFormulas: prevState.formulas,
        });
      }
      return result;
    }

    case 'create_table':
      return await basicTools.createTable(
        requiredString(toolInput, 'address'),
        requiredString(toolInput, 'tableName'),
        optionalBoolean(toolInput, 'hasHeaders') ?? true,
        optionalString(toolInput, 'sheet'),
      );

    case 'sort_range':
      return await basicTools.sortRange(
        requiredString(toolInput, 'address'),
        requiredValue(toolInput, 'sortBy') as Parameters<typeof basicTools.sortRange>[1],
        optionalString(toolInput, 'sheet'),
      );

    case 'filter_table':
      return await basicTools.filterTable(
        requiredString(toolInput, 'tableName'),
        requiredString(toolInput, 'columnName'),
        requiredStringArray(toolInput, 'values'),
      );

    case 'clear_filters':
      return await basicTools.clearFilters(requiredString(toolInput, 'tableName'));

    case 'format_range':
      return await basicTools.formatRange(
        requiredString(toolInput, 'address'),
        requiredValue(toolInput, 'format') as Parameters<typeof basicTools.formatRange>[1],
        optionalString(toolInput, 'sheet'),
      );

    case 'create_chart': {
      const sheet = optionalString(toolInput, 'sheet');
      const chartType = requiredString(toolInput, 'chartType') as Parameters<typeof basicTools.createChart>[1];
      const sheetName = sheet || await getActiveSheetName();
      const result = await basicTools.createChart(
        requiredString(toolInput, 'dataRange'),
        chartType,
        optionalString(toolInput, 'title'),
        sheet,
      );
      const chartName = result.data && typeof result.data.chartName === 'string'
        ? result.data.chartName
        : undefined;
      if (result.success && chartName) {
        useUndoStore.getState().pushUndo({
          description: `Kreirao ${chartType} grafikon`,
          type: 'chart',
          sheetName,
          createdObjectName: chartName,
          createdObjectType: 'chart',
        });
      }
      return result;
    }

    case 'add_worksheet':
      return await basicTools.addWorksheet(optionalString(toolInput, 'name'));

    case 'autofit_columns':
      return await basicTools.autoFitColumns(requiredString(toolInput, 'address'), optionalString(toolInput, 'sheet'));

    // Formula helper tools
    case 'analyze_formulas':
      return await basicTools.analyzeFormulas(requiredString(toolInput, 'address'), optionalString(toolInput, 'sheet'));

    case 'fix_formula':
      return await basicTools.setFormula(
        requiredString(toolInput, 'address'),
        requiredString(toolInput, 'newFormula'),
        optionalString(toolInput, 'sheet'),
      );

    case 'suggest_formula':
      // This tool is mainly for AI to understand intent - it returns context for AI to generate formula
      return await basicTools.getFormulaContext(
        requiredString(toolInput, 'targetCell'),
        requiredString(toolInput, 'dataRange'),
        optionalString(toolInput, 'sheet'),
      );

    case 'list_charts':
      return await basicTools.listCharts(optionalString(toolInput, 'sheet'));

    default:
      return { success: false, error: `Unknown tool: ${toolName}` };
  }
}

function defaultMutationConfirmation(description: string): boolean {
  return typeof window !== 'undefined' && window.confirm(description);
}

function requiredValue(input: Record<string, unknown>, key: string): unknown {
  const value = input[key];
  if (value === undefined || value === null) {
    throw new Error(`Missing required tool input: ${key}`);
  }
  return value;
}

function requiredString(input: Record<string, unknown>, key: string): string {
  const value = requiredValue(input, key);
  if (typeof value !== 'string' || value.trim().length === 0) {
    throw new Error(`Tool input ${key} must be a non-empty string`);
  }
  return value;
}

function optionalString(input: Record<string, unknown>, key: string): string | undefined {
  const value = input[key];
  if (value === undefined) return undefined;
  if (typeof value !== 'string') throw new Error(`Tool input ${key} must be a string`);
  return value;
}

function optionalNumber(input: Record<string, unknown>, key: string): number | undefined {
  const value = input[key];
  if (value === undefined) return undefined;
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    throw new Error(`Tool input ${key} must be a finite number`);
  }
  return value;
}

function optionalBoolean(input: Record<string, unknown>, key: string): boolean | undefined {
  const value = input[key];
  if (value === undefined) return undefined;
  if (typeof value !== 'boolean') throw new Error(`Tool input ${key} must be a boolean`);
  return value;
}

function requiredStringArray(input: Record<string, unknown>, key: string): string[] {
  const value = requiredValue(input, key);
  if (!Array.isArray(value) || !value.every((item) => typeof item === 'string')) {
    throw new Error(`Tool input ${key} must be an array of strings`);
  }
  return value;
}

function requiredMatrix(input: Record<string, unknown>, key: string): unknown[][] {
  const value = requiredValue(input, key);
  if (!Array.isArray(value) || !value.every(Array.isArray)) {
    throw new Error(`Tool input ${key} must be a two-dimensional array`);
  }
  return value;
}
