// Runtime type definitions for assistant-ui integration

export interface AnthropicAdapterConfig {
  apiKey: string;
  model: string;
  enableThinking: boolean;
  mode: 'agentic' | 'answer';
}

export interface ProcessedFile {
  type: 'image' | 'text';
  content?: string;
  data?: string;
  mimeType?: string;
  name: string;
}

export interface ThinkingState {
  isThinking: boolean;
  content: string;
  startTime: number | null;
}

export interface ToolExecutionState {
  id: string;
  toolName: string;
  description: string;
  status: 'running' | 'completed' | 'error';
  startTime: number;
  endTime?: number;
  result?: unknown;
  error?: string;
}

// Model definitions
export const MODELS = {
  'claude-opus-4-5': {
    id: 'claude-opus-4-5-20251101',
    name: 'Claude Opus 4.5',
    supportsThinking: true,
    supportsVision: true,
  },
  'claude-sonnet-4-5': {
    id: 'claude-sonnet-4-5-20250929',
    name: 'Claude Sonnet 4.5',
    supportsThinking: true,
    supportsVision: true,
  },
  'claude-haiku-3-5': {
    id: 'claude-3-5-haiku-20241022',
    name: 'Claude Haiku 3.5',
    supportsThinking: false,
    supportsVision: true,
  },
} as const;

export type ModelKey = keyof typeof MODELS;

// Tool descriptions for UI display
export const TOOL_UI_DESCRIPTIONS: Record<string, string> = {
  execute_excel_code: 'Executing Excel operations',
  get_workbook_context: 'Reading workbook context',
  read_range: 'Reading cell data',
  write_range: 'Writing to cells',
  set_formula: 'Setting formula',
  create_table: 'Creating table',
  sort_range: 'Sorting data',
  filter_table: 'Filtering table',
  clear_filters: 'Clearing filters',
  format_range: 'Applying formatting',
  create_chart: 'Creating chart',
  add_worksheet: 'Adding worksheet',
  autofit_columns: 'Auto-fitting columns',
};
