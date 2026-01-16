/**
 * Mode Store
 *
 * Manages Agentic vs Answer mode.
 */

import { create } from 'zustand';
import { persist } from 'zustand/middleware';

export type AssistantMode = 'agentic' | 'answer';

interface ModeState {
  // Current mode
  mode: AssistantMode;
  setMode: (mode: AssistantMode) => void;
  toggleMode: () => void;

  // Mode descriptions
  getModeDescription: () => string;
}

export const useModeStore = create<ModeState>()(
  persist(
    (set, get) => ({
      mode: 'agentic',

      setMode: (mode) => set({ mode }),

      toggleMode: () =>
        set((state) => ({
          mode: state.mode === 'agentic' ? 'answer' : 'agentic',
        })),

      getModeDescription: () => {
        const mode = get().mode;
        if (mode === 'agentic') {
          return 'Agent mode: Can use tools, modify Excel, and perform multi-step tasks';
        }
        return 'Answer mode: Direct responses only, no Excel modifications';
      },
    }),
    {
      name: 'excel-ai-mode',
      partialize: (state) => ({
        mode: state.mode,
      }),
    }
  )
);
