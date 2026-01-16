// Convert tool definitions for Anthropic API

import type Anthropic from '@anthropic-ai/sdk';

type AnthropicTool = Anthropic.Tool;

interface ToolLike {
  name?: string;
  toolName?: string;
  description?: string;
  parameters?: unknown;
}

/**
 * Convert assistant-ui tool definitions to Anthropic format
 */
export function convertToolsToAnthropic(
  tools: readonly ToolLike[] | undefined
): AnthropicTool[] | undefined {
  if (!tools || tools.length === 0) {
    return undefined;
  }

  return tools.map((tool) => ({
    name: tool.name || tool.toolName || 'unknown',
    description: tool.description || '',
    input_schema: convertSchema(tool.parameters),
  }));
}

/**
 * Convert Zod-like schema to JSON Schema for Anthropic
 */
function convertSchema(schema: unknown): AnthropicTool['input_schema'] {
  // If it's already a JSON schema object
  if (schema && typeof schema === 'object' && 'type' in schema) {
    return schema as AnthropicTool['input_schema'];
  }

  // If it's a Zod schema, extract the JSON schema
  if (schema && typeof schema === 'object' && '_def' in schema) {
    return zodToJsonSchema(schema as ZodLikeSchema);
  }

  // Fallback: empty object schema
  return {
    type: 'object',
    properties: {},
    required: [],
  };
}

interface ZodLikeSchema {
  _def: {
    typeName: string;
    shape?: () => Record<string, ZodLikeSchema>;
    innerType?: ZodLikeSchema;
    description?: string;
  };
  description?: string;
}

function zodToJsonSchema(schema: ZodLikeSchema): AnthropicTool['input_schema'] {
  const def = schema._def;
  const typeName = def.typeName;

  switch (typeName) {
    case 'ZodObject': {
      const shape = def.shape?.() || {};
      const properties: Record<string, unknown> = {};
      const required: string[] = [];

      for (const [key, value] of Object.entries(shape)) {
        properties[key] = zodToJsonSchemaProperty(value as ZodLikeSchema);
        // Check if field is required (not optional)
        if (!('_def' in value && (value as ZodLikeSchema)._def.typeName === 'ZodOptional')) {
          required.push(key);
        }
      }

      return {
        type: 'object',
        properties,
        required,
      };
    }

    default:
      return { type: 'object', properties: {}, required: [] };
  }
}

function zodToJsonSchemaProperty(schema: ZodLikeSchema): Record<string, unknown> {
  const def = schema._def;
  const typeName = def.typeName;

  switch (typeName) {
    case 'ZodString':
      return { type: 'string', description: schema.description };

    case 'ZodNumber':
      return { type: 'number', description: schema.description };

    case 'ZodBoolean':
      return { type: 'boolean', description: schema.description };

    case 'ZodArray':
      return {
        type: 'array',
        items: def.innerType ? zodToJsonSchemaProperty(def.innerType) : { type: 'string' },
        description: schema.description,
      };

    case 'ZodOptional':
      return def.innerType ? zodToJsonSchemaProperty(def.innerType) : { type: 'string' };

    case 'ZodEnum':
      return { type: 'string', description: schema.description };

    default:
      return { type: 'string' };
  }
}

/**
 * Get the JSON schema for a specific tool from our tools definition
 */
export function getToolSchema(toolName: string): AnthropicTool['input_schema'] {
  const schemas: Record<string, AnthropicTool['input_schema']> = {
    execute_excel_code: {
      type: 'object',
      properties: {
        code: {
          type: 'string',
          description: 'The JavaScript code to execute using Office.js APIs',
        },
        description: {
          type: 'string',
          description: 'Brief description of what the code does',
        },
      },
      required: ['code', 'description'],
    },
    read_range: {
      type: 'object',
      properties: {
        address: {
          type: 'string',
          description: 'The cell address or range (e.g., "A1", "A1:B10", "Sheet1!A1:C5")',
        },
      },
      required: ['address'],
    },
    write_range: {
      type: 'object',
      properties: {
        address: {
          type: 'string',
          description: 'The starting cell address (e.g., "A1")',
        },
        values: {
          type: 'array',
          description: '2D array of values to write',
          items: {
            type: 'array',
            items: { type: 'string' },
          },
        },
      },
      required: ['address', 'values'],
    },
    create_chart: {
      type: 'object',
      properties: {
        dataRange: {
          type: 'string',
          description: 'The range containing chart data',
        },
        chartType: {
          type: 'string',
          description: 'Type of chart (Line, Column, Bar, Pie, etc.)',
        },
        title: {
          type: 'string',
          description: 'Chart title',
        },
      },
      required: ['dataRange', 'chartType'],
    },
  };

  return schemas[toolName] || { type: 'object', properties: {}, required: [] };
}
