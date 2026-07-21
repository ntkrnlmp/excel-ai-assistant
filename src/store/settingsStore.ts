/**
 * Settings Store
 *
 * Manages API key, model selection, thinking toggle, and theme.
 */

import { create } from 'zustand';
import { persist } from 'zustand/middleware';
import { MODELS, ModelKey } from '../runtime/types';

export type Theme = 'dark' | 'light';

interface SettingsState {
  // API Configuration
  apiKey: string;
  setApiKey: (key: string) => void;

  // Model Selection
  selectedModel: ModelKey;
  setSelectedModel: (model: ModelKey) => void;
  getModelId: () => string;

  // Extended Thinking
  enableThinking: boolean;
  setEnableThinking: (enabled: boolean) => void;

  // Theme
  theme: Theme;
  setTheme: (theme: Theme) => void;
  toggleTheme: () => void;

  // UI State
  sidebarOpen: boolean;
  setSidebarOpen: (open: boolean) => void;
  settingsOpen: boolean;
  setSettingsOpen: (open: boolean) => void;
}

export const useSettingsStore = create<SettingsState>()(
  persist(
    (set, get) => ({
      // API Configuration
      apiKey: '',
      setApiKey: (key) => set({ apiKey: key }),

      // Model Selection
      selectedModel: 'claude-opus-4-5',
      setSelectedModel: (model) => set({ selectedModel: model }),
      getModelId: () => MODELS[get().selectedModel].id,

      // Extended Thinking
      enableThinking: true,
      setEnableThinking: (enabled) => set({ enableThinking: enabled }),

      // Theme
      theme: 'dark',
      setTheme: (theme) => {
        set({ theme });
        // Apply theme to document
        document.documentElement.setAttribute('data-theme', theme);
      },
      toggleTheme: () => {
        const newTheme = get().theme === 'dark' ? 'light' : 'dark';
        set({ theme: newTheme });
        document.documentElement.setAttribute('data-theme', newTheme);
      },

      // UI State
      sidebarOpen: false,
      setSidebarOpen: (open) => set({ sidebarOpen: open }),
      settingsOpen: false,
      setSettingsOpen: (open) => set({ settingsOpen: open }),
    }),
    {
      name: 'excel-ai-settings',
      version: 1,
      migrate: (persistedState) => ({
        ...(persistedState as SettingsState),
        apiKey: '',
      }),
      partialize: (state) => ({
        selectedModel: state.selectedModel,
        enableThinking: state.enableThinking,
        theme: state.theme,
      }),
    }
  )
);

// Apply saved theme on initial load
if (typeof window !== 'undefined') {
  const savedSettings = localStorage.getItem('excel-ai-settings');
  if (savedSettings) {
    try {
      const parsed = JSON.parse(savedSettings);
      if (parsed.state?.theme) {
        document.documentElement.setAttribute('data-theme', parsed.state.theme);
      }
    } catch (e) {
      // Ignore parsing errors
    }
  }
}
