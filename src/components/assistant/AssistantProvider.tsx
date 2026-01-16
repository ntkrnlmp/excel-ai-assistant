/**
 * AssistantProvider
 *
 * Main provider that wraps the app with assistant-ui runtime.
 */

import React, { useMemo, useEffect } from 'react';
import { AssistantRuntimeProvider, useLocalRuntime } from '@assistant-ui/react';
import { createAnthropicAdapter, createToolExecutor, getToolDescription } from '../../runtime/AnthropicAdapter';
import { useSettingsStore } from '../../store/settingsStore';
import { useModeStore } from '../../store/modeStore';
import { toolDefinitions } from '../../services/ai/tools';

interface AssistantProviderProps {
  children: React.ReactNode;
}

// Define tools for the runtime
function createTools(mode: 'agentic' | 'answer') {
  if (mode !== 'agentic') return [];

  return toolDefinitions.map((tool) => ({
    name: tool.name,
    description: tool.description,
    parameters: tool.input_schema,
    execute: async (args: Record<string, unknown>) => {
      try {
        const result = await createToolExecutor(tool.name, args);
        return result;
      } catch (error: any) {
        return { error: error.message || 'Tool execution failed' };
      }
    },
  }));
}

export function AssistantProvider({ children }: AssistantProviderProps) {
  const { apiKey, getModelId, enableThinking, setSettingsOpen } = useSettingsStore();
  const { mode } = useModeStore();

  // Show settings if no API key
  useEffect(() => {
    if (!apiKey) {
      setSettingsOpen(true);
    }
  }, [apiKey, setSettingsOpen]);

  // Create adapter with current config
  const adapter = useMemo(
    () =>
      createAnthropicAdapter({
        apiKey: apiKey || 'sk-placeholder',
        model: getModelId(),
        enableThinking,
        mode,
      }),
    [apiKey, getModelId, enableThinking, mode]
  );

  // Create tools
  const tools = useMemo(() => createTools(mode), [mode]);

  // Create local runtime
  const runtime = useLocalRuntime(adapter);

  return (
    <AssistantRuntimeProvider runtime={runtime}>
      {children}
    </AssistantRuntimeProvider>
  );
}
