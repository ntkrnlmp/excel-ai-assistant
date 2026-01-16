/**
 * AI Agent Orchestrator
 *
 * Handles the conversation loop with Claude, including tool execution.
 */

import Anthropic from '@anthropic-ai/sdk';
import { toolDefinitions, executeTool } from './tools';
import { buildSystemPrompt } from './systemPrompt';
import { extractWorkbookContext } from '../excel/contextExtractor';
import { WorkbookContext } from '../../types/excel';

export interface Message {
  role: 'user' | 'assistant';
  content: string | Anthropic.ContentBlock[] | Anthropic.ToolResultBlockParam[];
}

export interface AgentConfig {
  apiKey: string;
  model?: string;
  maxTokens?: number;
  onThinking?: (thinking: string) => void;
  onToolCall?: (tool: string, input: any) => void;
  onToolResult?: (tool: string, result: any) => void;
  onText?: (text: string) => void;
}

export interface ConversationConfig {
  apiKey: string;
  model: string;
  onStream?: (text: string) => void;
  onToolStart?: (name: string, code?: string) => void;
  onToolEnd?: (name: string, result?: any, error?: string) => void;
}

// Config for new thinking-enabled conversation
export interface ThinkingConversationConfig {
  apiKey: string;
  model: string;
  signal?: AbortSignal;
  onThinkingStart?: () => void;
  onThinkingDelta?: (text: string) => void;
  onThinkingEnd?: (summary?: string) => void;
  onTextDelta?: (text: string) => void;
  onToolStart?: (description: string) => string; // Returns tool ID
  onToolEnd?: (id: string) => void;
}

// Tool description mapping for user-friendly display
const TOOL_DESCRIPTIONS: Record<string, string> = {
  execute_excel_code: 'Executing Excel operations',
  get_selection: 'Reading selected cells',
  get_sheet_data: 'Reading sheet data',
  create_chart: 'Creating chart',
  create_table: 'Creating table',
  apply_formatting: 'Applying formatting',
  create_pivot_table: 'Creating pivot table',
};

/**
 * Run a conversation with extended thinking support.
 */
export async function runConversationWithThinking(
  messages: Array<{ role: 'user' | 'assistant'; content: string }>,
  images: Array<{ id: string; data: string; type: string }> | undefined,
  config: ThinkingConversationConfig
): Promise<string> {
  const client = new Anthropic({
    apiKey: config.apiKey,
    dangerouslyAllowBrowser: true,
  });

  // Get workbook context
  let workbookContext: WorkbookContext | null = null;
  try {
    workbookContext = await extractWorkbookContext();
  } catch (e) {
    console.warn('Could not extract workbook context:', e);
  }

  // Build the first user message with images if present
  const lastUserMessage = messages[messages.length - 1];
  let userContent: any = lastUserMessage.content;

  if (images && images.length > 0) {
    userContent = [
      ...images.map(img => ({
        type: 'image' as const,
        source: {
          type: 'base64' as const,
          media_type: img.type as 'image/jpeg' | 'image/png' | 'image/gif' | 'image/webp',
          data: img.data.split(',')[1], // Remove data URL prefix
        },
      })),
      { type: 'text' as const, text: lastUserMessage.content },
    ];
  }

  // Convert messages to Anthropic format
  let conversationMessages: Array<{
    role: 'user' | 'assistant';
    content: any;
  }> = messages.slice(0, -1).map(m => ({
    role: m.role,
    content: m.content,
  }));

  // Add the last message with potential images
  conversationMessages.push({
    role: 'user',
    content: userContent,
  });

  let fullText = '';
  let iterations = 0;
  const maxIterations = 20;

  while (iterations < maxIterations) {
    // Check for cancellation
    if (config.signal?.aborted) {
      throw new DOMException('Aborted', 'AbortError');
    }

    iterations++;

    // Stream response from Claude with extended thinking
    const stream = client.messages.stream({
      model: config.model,
      max_tokens: 16000,
      system: buildSystemPrompt(workbookContext || undefined),
      tools: toolDefinitions,
      messages: conversationMessages,
      // Extended thinking - cast to any to bypass SDK type limitations
      ...(config.model.includes('opus') || config.model.includes('sonnet') ? {
        thinking: {
          type: 'enabled',
          budget_tokens: 10000,
        },
      } as any : {}),
    } as any);

    let currentText = '';
    let isInThinking = false;
    const assistantContent: any[] = [];

    // Process stream
    for await (const event of stream) {
      // Check for cancellation
      if (config.signal?.aborted) {
        throw new DOMException('Aborted', 'AbortError');
      }

      if (event.type === 'content_block_start') {
        const block = (event as any).content_block;
        if (block?.type === 'thinking') {
          isInThinking = true;
          config.onThinkingStart?.();
        }
      } else if (event.type === 'content_block_delta') {
        const delta = (event as any).delta;
        if (delta?.type === 'thinking_delta') {
          config.onThinkingDelta?.(delta.thinking || '');
        } else if (delta?.type === 'text_delta') {
          currentText += delta.text || '';
          fullText += delta.text || '';
          config.onTextDelta?.(delta.text || '');
        }
      } else if (event.type === 'content_block_stop') {
        if (isInThinking) {
          isInThinking = false;
          config.onThinkingEnd?.();
        }
      }
    }

    // Get final message
    const finalMessage = await stream.finalMessage();

    // Collect content blocks (excluding thinking for history)
    for (const block of finalMessage.content) {
      if ((block as any).type !== 'thinking') {
        assistantContent.push(block);
      }
    }

    // Add assistant message to history
    conversationMessages.push({ role: 'assistant', content: assistantContent });

    // Check for tool use
    const toolUseBlocks = finalMessage.content.filter(
      (b): b is Anthropic.ToolUseBlock => b.type === 'tool_use'
    );

    // If no tools, we're done
    if (toolUseBlocks.length === 0 || finalMessage.stop_reason === 'end_turn') {
      return fullText;
    }

    // Execute tools
    const toolResults: Anthropic.ToolResultBlockParam[] = [];

    for (const toolUse of toolUseBlocks) {
      // Check for cancellation
      if (config.signal?.aborted) {
        throw new DOMException('Aborted', 'AbortError');
      }

      const input = toolUse.input as Record<string, any>;
      const description = TOOL_DESCRIPTIONS[toolUse.name] || `Running ${toolUse.name}`;
      const toolId = config.onToolStart?.(description) || toolUse.id;

      try {
        const result = await executeTool(toolUse.name, input);
        config.onToolEnd?.(toolId);

        toolResults.push({
          type: 'tool_result',
          tool_use_id: toolUse.id,
          content: JSON.stringify(result, null, 2),
        });
      } catch (error: any) {
        config.onToolEnd?.(toolId);
        const errorMsg = error.message || String(error);

        toolResults.push({
          type: 'tool_result',
          tool_use_id: toolUse.id,
          content: JSON.stringify({ success: false, error: errorMsg }),
          is_error: true,
        });
      }
    }

    // Add tool results
    conversationMessages.push({ role: 'user', content: toolResults });

    // Refresh context after tool execution
    try {
      workbookContext = await extractWorkbookContext();
    } catch (e) {
      // Ignore
    }
  }

  return fullText || 'Maximum iterations reached.';
}

/**
 * Run a conversation with streaming support.
 * This is the main entry point for the new UI.
 */
export async function runConversation(
  messages: Array<{ role: 'user' | 'assistant'; content: string }>,
  config: ConversationConfig
): Promise<string> {
  const client = new Anthropic({
    apiKey: config.apiKey,
    dangerouslyAllowBrowser: true,
  });

  // Get workbook context
  let workbookContext: WorkbookContext | null = null;
  try {
    workbookContext = await extractWorkbookContext();
  } catch (e) {
    console.warn('Could not extract workbook context:', e);
  }

  // Convert messages to Anthropic format
  let conversationMessages: Array<{
    role: 'user' | 'assistant';
    content: string | Anthropic.ContentBlock[] | Anthropic.ToolResultBlockParam[];
  }> = messages.map(m => ({
    role: m.role,
    content: m.content,
  }));

  let fullText = '';
  let iterations = 0;
  const maxIterations = 20;

  while (iterations < maxIterations) {
    iterations++;

    // Stream response from Claude
    const stream = client.messages.stream({
      model: config.model,
      max_tokens: 4096,
      system: buildSystemPrompt(workbookContext || undefined),
      tools: toolDefinitions,
      messages: conversationMessages,
    });

    let currentText = '';
    const assistantContent: Anthropic.ContentBlock[] = [];

    // Process stream
    for await (const event of stream) {
      if (event.type === 'content_block_delta') {
        const delta = event.delta as any;
        if (delta.type === 'text_delta') {
          currentText += delta.text;
          fullText += delta.text;
          config.onStream?.(fullText);
        }
      }
    }

    // Get final message
    const finalMessage = await stream.finalMessage();

    // Collect content blocks
    for (const block of finalMessage.content) {
      assistantContent.push(block);
    }

    // Add assistant message to history
    conversationMessages.push({ role: 'assistant', content: assistantContent });

    // Check for tool use
    const toolUseBlocks = finalMessage.content.filter(
      (b): b is Anthropic.ToolUseBlock => b.type === 'tool_use'
    );

    // If no tools, we're done
    if (toolUseBlocks.length === 0 || finalMessage.stop_reason === 'end_turn') {
      return fullText;
    }

    // Execute tools
    const toolResults: Anthropic.ToolResultBlockParam[] = [];

    for (const toolUse of toolUseBlocks) {
      const input = toolUse.input as Record<string, any>;
      const code = toolUse.name === 'execute_excel_code' ? input.code : undefined;

      config.onToolStart?.(toolUse.name, code);

      try {
        const result = await executeTool(toolUse.name, input);
        config.onToolEnd?.(toolUse.name, result);

        toolResults.push({
          type: 'tool_result',
          tool_use_id: toolUse.id,
          content: JSON.stringify(result, null, 2),
        });
      } catch (error: any) {
        const errorMsg = error.message || String(error);
        config.onToolEnd?.(toolUse.name, undefined, errorMsg);

        toolResults.push({
          type: 'tool_result',
          tool_use_id: toolUse.id,
          content: JSON.stringify({ success: false, error: errorMsg }),
          is_error: true,
        });
      }
    }

    // Add tool results
    conversationMessages.push({ role: 'user', content: toolResults });

    // Refresh context after tool execution
    try {
      workbookContext = await extractWorkbookContext();
    } catch (e) {
      // Ignore
    }
  }

  return fullText || 'Maximum iterations reached.';
}

// Legacy model ID mapping for ExcelAgent class
const MODEL_IDS: Record<string, string> = {
  opus: 'claude-opus-4-20250514',
  sonnet: 'claude-sonnet-4-20250514',
  haiku: 'claude-3-5-haiku-20241022',
};

export class ExcelAgent {
  private client: Anthropic;
  private config: AgentConfig;
  private messages: Message[] = [];
  private workbookContext: WorkbookContext | null = null;

  constructor(config: AgentConfig) {
    this.config = config;
    this.client = new Anthropic({
      apiKey: config.apiKey,
      dangerouslyAllowBrowser: true // Required for browser environment
    });
  }

  /**
   * Send a message to Claude and get a response.
   * Handles the full tool-use loop.
   */
  async chat(userMessage: string): Promise<string> {
    // Refresh workbook context before each chat
    try {
      this.workbookContext = await extractWorkbookContext();
    } catch (e) {
      console.warn('Could not extract workbook context:', e);
    }

    // Add user message
    this.messages.push({ role: 'user', content: userMessage });

    // Run the agent loop
    return await this.runAgentLoop();
  }

  /**
   * The main agent loop - keeps running until Claude gives a final response.
   */
  private async runAgentLoop(): Promise<string> {
    // Support both legacy short names and full model IDs
    const modelKey = this.config.model || 'sonnet';
    const modelId = MODEL_IDS[modelKey] || modelKey;
    let iterations = 0;
    const maxIterations = 20; // Safety limit

    while (iterations < maxIterations) {
      iterations++;

      // Call Claude
      const response = await this.client.messages.create({
        model: modelId,
        max_tokens: this.config.maxTokens || 4096,
        system: buildSystemPrompt(this.workbookContext || undefined),
        tools: toolDefinitions,
        messages: this.messages.map(m => ({
          role: m.role,
          content: m.content
        }))
      });

      // Process the response
      const assistantContent: Anthropic.ContentBlock[] = [];
      let hasToolUse = false;
      let textResponse = '';

      for (const block of response.content) {
        assistantContent.push(block);

        if (block.type === 'text') {
          textResponse += block.text;
          this.config.onText?.(block.text);
        } else if (block.type === 'tool_use') {
          hasToolUse = true;
        }
      }

      // Add assistant message
      this.messages.push({ role: 'assistant', content: assistantContent });

      // If no tool use, we're done
      if (!hasToolUse || response.stop_reason === 'end_turn') {
        return textResponse;
      }

      // Execute tools and add results
      const toolResults: Anthropic.ToolResultBlockParam[] = [];

      for (const block of response.content) {
        if (block.type === 'tool_use') {
          this.config.onToolCall?.(block.name, block.input);

          try {
            const result = await executeTool(block.name, block.input as Record<string, any>);
            this.config.onToolResult?.(block.name, result);

            toolResults.push({
              type: 'tool_result',
              tool_use_id: block.id,
              content: JSON.stringify(result, null, 2)
            });
          } catch (error: any) {
            const errorResult = {
              success: false,
              error: error.message || String(error)
            };
            this.config.onToolResult?.(block.name, errorResult);

            toolResults.push({
              type: 'tool_result',
              tool_use_id: block.id,
              content: JSON.stringify(errorResult),
              is_error: true
            });
          }
        }
      }

      // Add tool results as user message
      this.messages.push({ role: 'user', content: toolResults });

      // Refresh workbook context after tool execution
      try {
        this.workbookContext = await extractWorkbookContext();
      } catch (e) {
        // Ignore - context may not be available
      }
    }

    return 'Maximum iterations reached. Please try a simpler request.';
  }

  /**
   * Stream a response from Claude.
   */
  async *chatStream(userMessage: string): AsyncGenerator<{
    type: 'text' | 'tool_call' | 'tool_result' | 'done';
    data: any;
  }> {
    // Refresh workbook context
    try {
      this.workbookContext = await extractWorkbookContext();
    } catch (e) {
      console.warn('Could not extract workbook context:', e);
    }

    // Add user message
    this.messages.push({ role: 'user', content: userMessage });

    // Support both legacy short names and full model IDs
    const modelKey = this.config.model || 'sonnet';
    const modelId = MODEL_IDS[modelKey] || modelKey;
    let iterations = 0;
    const maxIterations = 20;

    while (iterations < maxIterations) {
      iterations++;

      // Stream response from Claude
      const stream = this.client.messages.stream({
        model: modelId,
        max_tokens: this.config.maxTokens || 4096,
        system: buildSystemPrompt(this.workbookContext || undefined),
        tools: toolDefinitions,
        messages: this.messages.map(m => ({
          role: m.role,
          content: m.content
        }))
      });

      let currentText = '';
      const toolCalls: Array<{ id: string; name: string; input: any }> = [];

      // Process stream events
      for await (const event of stream) {
        if (event.type === 'content_block_delta') {
          const delta = event.delta as any;
          if (delta.type === 'text_delta') {
            currentText += delta.text;
            yield { type: 'text', data: delta.text };
          } else if (delta.type === 'input_json_delta') {
            // Tool input being streamed - we'll process when complete
          }
        } else if (event.type === 'content_block_stop') {
          // Block complete
        }
      }

      // Get final message
      const finalMessage = await stream.finalMessage();

      // Collect all content blocks
      const assistantContent: Anthropic.ContentBlock[] = finalMessage.content;
      this.messages.push({ role: 'assistant', content: assistantContent });

      // Check for tool use
      let hasToolUse = false;
      for (const block of assistantContent) {
        if (block.type === 'tool_use') {
          hasToolUse = true;
          toolCalls.push({
            id: block.id,
            name: block.name,
            input: block.input
          });
        }
      }

      // If no tool use, we're done
      if (!hasToolUse || finalMessage.stop_reason === 'end_turn') {
        yield { type: 'done', data: currentText };
        return;
      }

      // Execute tools
      const toolResults: Anthropic.ToolResultBlockParam[] = [];

      for (const toolCall of toolCalls) {
        yield { type: 'tool_call', data: { name: toolCall.name, input: toolCall.input } };

        try {
          const result = await executeTool(toolCall.name, toolCall.input);
          yield { type: 'tool_result', data: { name: toolCall.name, result } };

          toolResults.push({
            type: 'tool_result',
            tool_use_id: toolCall.id,
            content: JSON.stringify(result, null, 2)
          });
        } catch (error: any) {
          const errorResult = { success: false, error: error.message || String(error) };
          yield { type: 'tool_result', data: { name: toolCall.name, result: errorResult, error: true } };

          toolResults.push({
            type: 'tool_result',
            tool_use_id: toolCall.id,
            content: JSON.stringify(errorResult),
            is_error: true
          });
        }
      }

      // Add tool results
      this.messages.push({ role: 'user', content: toolResults });

      // Refresh context
      try {
        this.workbookContext = await extractWorkbookContext();
      } catch (e) {
        // Ignore
      }
    }

    yield { type: 'done', data: 'Maximum iterations reached.' };
  }

  /**
   * Clear conversation history.
   */
  clearHistory(): void {
    this.messages = [];
  }

  /**
   * Get conversation history.
   */
  getHistory(): Message[] {
    return [...this.messages];
  }
}
