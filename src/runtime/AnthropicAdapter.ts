/**
 * Custom ChatModelAdapter for Anthropic API
 *
 * This adapter allows assistant-ui to use Anthropic's API directly
 * without requiring a backend server.
 */

import type { ChatModelAdapter, ChatModelRunOptions, ChatModelRunResult } from '@assistant-ui/react';
import Anthropic from '@anthropic-ai/sdk';
import { buildSystemPrompt } from '../services/ai/systemPrompt';
import { extractWorkbookContext } from '../services/excel/contextExtractor';
import { toolDefinitions, executeTool } from '../services/ai/tools';
import { convertMessagesToAnthropic } from './messageConverter';
import { AnthropicAdapterConfig, TOOL_UI_DESCRIPTIONS } from './types';

type StreamEvent = {
  type: string;
  index?: number;
  content_block?: {
    type: string;
    id?: string;
    name?: string;
    input?: unknown;
    text?: string;
    thinking?: string;
  };
  delta?: {
    type: string;
    text?: string;
    thinking?: string;
    partial_json?: string;
  };
};

export function createAnthropicAdapter(config: AnthropicAdapterConfig): ChatModelAdapter {
  return {
    async *run(options: ChatModelRunOptions): AsyncGenerator<ChatModelRunResult, void> {
      const { messages, abortSignal } = options;

      const client = new Anthropic({
        apiKey: config.apiKey,
        dangerouslyAllowBrowser: true,
      });

      // Get workbook context for system prompt
      let workbookContext: Awaited<ReturnType<typeof extractWorkbookContext>> | undefined;
      try {
        workbookContext = await extractWorkbookContext();
      } catch (e) {
        console.warn('Could not get workbook context:', e);
      }

      // Convert messages to Anthropic format
      const anthropicMessages = convertMessagesToAnthropic(messages);

      // Determine tools based on mode
      const tools = config.mode === 'agentic' ? toolDefinitions : undefined;

      // Build request options
      const requestOptions: Anthropic.MessageCreateParams = {
        model: config.model,
        max_tokens: 16000,
        system: buildSystemPrompt(workbookContext),
        messages: anthropicMessages,
        tools,
      };

      // Add extended thinking if enabled
      if (config.enableThinking) {
        (requestOptions as any).thinking = {
          type: 'enabled',
          budget_tokens: 10000,
        };
      }

      // Create streaming request
      const stream = client.messages.stream(requestOptions as any);

      let textContent = '';
      let currentToolId = '';
      let currentToolName = '';
      let currentToolInput = '';
      const toolCalls: Array<{
        toolCallId: string;
        toolName: string;
        args: Record<string, unknown>;
      }> = [];

      try {
        for await (const event of stream) {
          if (abortSignal?.aborted) {
            throw new DOMException('Aborted', 'AbortError');
          }

          const streamEvent = event as StreamEvent;

          if (streamEvent.type === 'content_block_start') {
            const block = streamEvent.content_block;

            if (block?.type === 'tool_use') {
              // Tool use block started
              currentToolId = block.id || '';
              currentToolName = block.name || '';
              currentToolInput = '';
            }
          } else if (streamEvent.type === 'content_block_delta') {
            const delta = streamEvent.delta;

            if (delta?.type === 'text_delta' && delta.text) {
              textContent += delta.text;
              // Yield text update
              yield {
                content: [{ type: 'text' as const, text: textContent }],
              };
            } else if (delta?.type === 'input_json_delta' && delta.partial_json) {
              currentToolInput += delta.partial_json;
            }
          } else if (streamEvent.type === 'content_block_stop') {
            if (currentToolId && currentToolName) {
              // Tool block finished, parse the input
              try {
                const args = JSON.parse(currentToolInput || '{}');
                toolCalls.push({
                  toolCallId: currentToolId,
                  toolName: currentToolName,
                  args,
                });
              } catch (e) {
                console.error('Failed to parse tool input:', e);
              }
              currentToolId = '';
              currentToolName = '';
              currentToolInput = '';
            }
          }
        }

        // Build final result
        const result: ChatModelRunResult = {
          content: [{ type: 'text' as const, text: textContent }],
        };

        // Add tool calls if present (agentic mode)
        if (toolCalls.length > 0 && config.mode === 'agentic') {
          (result as any).toolCalls = toolCalls;
        }

        yield result;
      } catch (error: any) {
        if (error.name === 'AbortError') {
          throw error;
        }
        console.error('Anthropic API error:', error);
        yield {
          content: [{ type: 'text' as const, text: `Error: ${error.message || 'An error occurred'}` }],
        };
      }
    },
  };
}

/**
 * Create tool executor that integrates with assistant-ui
 */
export function createToolExecutor(toolName: string, args: Record<string, unknown>): Promise<unknown> {
  return executeTool(toolName, args);
}

/**
 * Get a user-friendly description for a tool
 */
export function getToolDescription(toolName: string): string {
  return TOOL_UI_DESCRIPTIONS[toolName] || `Running ${toolName}`;
}
