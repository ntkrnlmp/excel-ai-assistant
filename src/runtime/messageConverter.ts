// Convert between assistant-ui and Anthropic message formats

import type { ThreadMessage } from '@assistant-ui/react';
import type Anthropic from '@anthropic-ai/sdk';

type AnthropicMessage = Anthropic.MessageParam;
type AnthropicContentBlock = Anthropic.ContentBlockParam;

interface ContentPart {
  type: string;
  text?: string;
  image?: string;
  toolCallId?: string;
  toolName?: string;
  args?: unknown;
  result?: unknown;
}

/**
 * Convert assistant-ui messages to Anthropic API format
 */
export function convertMessagesToAnthropic(
  messages: readonly ThreadMessage[]
): AnthropicMessage[] {
  const result: AnthropicMessage[] = [];

  for (const msg of messages) {
    if (msg.role === 'user') {
      const content = convertUserContent(msg.content as ContentPart[]);
      if (content.length > 0) {
        result.push({ role: 'user', content });
      }
    } else if (msg.role === 'assistant') {
      const content = convertAssistantContent(msg.content as ContentPart[]);
      if (content.length > 0) {
        result.push({ role: 'assistant', content });
      }

      // Handle tool results from user turn
      const toolResults = extractToolResults(msg.content as ContentPart[]);
      if (toolResults.length > 0) {
        result.push({ role: 'user', content: toolResults });
      }
    }
  }

  return result;
}

function convertUserContent(
  content: ContentPart[]
): AnthropicContentBlock[] {
  const blocks: AnthropicContentBlock[] = [];

  for (const part of content) {
    if (part.type === 'text' && part.text) {
      blocks.push({ type: 'text', text: part.text });
    } else if (part.type === 'image' && part.image) {
      // Handle base64 image data
      const imageData = part.image;
      if (typeof imageData === 'string') {
        // Extract base64 data from data URL
        const match = imageData.match(/^data:([^;]+);base64,(.+)$/);
        if (match) {
          blocks.push({
            type: 'image',
            source: {
              type: 'base64',
              media_type: match[1] as 'image/jpeg' | 'image/png' | 'image/gif' | 'image/webp',
              data: match[2],
            },
          });
        }
      }
    }
  }

  return blocks;
}

function convertAssistantContent(
  content: ContentPart[]
): AnthropicContentBlock[] {
  const blocks: AnthropicContentBlock[] = [];

  for (const part of content) {
    if (part.type === 'text' && part.text) {
      blocks.push({ type: 'text', text: part.text });
    } else if (part.type === 'tool-call' && part.toolCallId && part.toolName) {
      blocks.push({
        type: 'tool_use',
        id: part.toolCallId,
        name: part.toolName,
        input: (part.args || {}) as Record<string, unknown>,
      });
    }
  }

  return blocks;
}

function extractToolResults(content: ContentPart[]): AnthropicContentBlock[] {
  const results: AnthropicContentBlock[] = [];

  for (const part of content) {
    if (part.type === 'tool-call' && part.result !== undefined && part.toolCallId) {
      results.push({
        type: 'tool_result',
        tool_use_id: part.toolCallId,
        content: typeof part.result === 'string'
          ? part.result
          : JSON.stringify(part.result, null, 2),
      });
    }
  }

  return results;
}

/**
 * Extract text content from a message
 */
export function extractTextContent(msg: ThreadMessage): string {
  return (msg.content as ContentPart[])
    .filter((part) => part.type === 'text' && part.text)
    .map((part) => part.text || '')
    .join('');
}

/**
 * Check if message has tool calls
 */
export function hasToolCalls(msg: ThreadMessage): boolean {
  return (msg.content as ContentPart[]).some((part) => part.type === 'tool-call');
}
