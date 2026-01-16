/**
 * Excel Undo Store
 *
 * Tracks Excel modifications and allows reverting them.
 */

import { create } from 'zustand';

export interface UndoEntry {
  id: string;
  timestamp: number;
  description: string;
  type: 'write' | 'formula' | 'format' | 'chart' | 'code';
  // Data needed to revert
  sheetName: string;
  address?: string;
  previousValues?: unknown[][];
  previousFormulas?: string[][];
  // For format changes
  previousFormat?: Record<string, unknown>;
  // For new objects (charts, tables) - just record the name to delete
  createdObjectName?: string;
  createdObjectType?: 'chart' | 'table';
}

interface UndoState {
  stack: UndoEntry[];
  maxStackSize: number;

  // Add an entry to the undo stack
  pushUndo: (entry: Omit<UndoEntry, 'id' | 'timestamp'>) => void;

  // Perform undo
  undo: () => Promise<{ success: boolean; message: string }>;

  // Clear the stack
  clearStack: () => void;

  // Get the stack
  getStack: () => UndoEntry[];
}

export const useUndoStore = create<UndoState>((set, get) => ({
  stack: [],
  maxStackSize: 20,

  pushUndo: (entry) => {
    const newEntry: UndoEntry = {
      ...entry,
      id: crypto.randomUUID(),
      timestamp: Date.now(),
    };

    set((state) => ({
      stack: [newEntry, ...state.stack].slice(0, state.maxStackSize),
    }));
  },

  undo: async () => {
    const state = get();
    if (state.stack.length === 0) {
      return { success: false, message: 'Nema operacija za poništavanje' };
    }

    const entry = state.stack[0];

    try {
      await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(entry.sheetName);

        switch (entry.type) {
          case 'write':
          case 'formula':
            if (entry.address && entry.previousValues) {
              const range = sheet.getRange(entry.address);
              range.values = entry.previousValues;
              if (entry.previousFormulas) {
                range.formulas = entry.previousFormulas;
              }
            }
            break;

          case 'chart':
            if (entry.createdObjectName && entry.createdObjectType === 'chart') {
              try {
                const chart = sheet.charts.getItem(entry.createdObjectName);
                chart.delete();
              } catch {
                // Chart might have been manually deleted
              }
            }
            break;

          case 'format':
            // Format undo is complex - for now just note it
            // Would need to restore all format properties
            break;

          case 'code':
            // Code execution undo depends on what was done
            if (entry.address && entry.previousValues) {
              const range = sheet.getRange(entry.address);
              range.values = entry.previousValues;
              if (entry.previousFormulas) {
                range.formulas = entry.previousFormulas;
              }
            }
            if (entry.createdObjectName && entry.createdObjectType) {
              try {
                if (entry.createdObjectType === 'chart') {
                  const chart = sheet.charts.getItem(entry.createdObjectName);
                  chart.delete();
                } else if (entry.createdObjectType === 'table') {
                  const table = context.workbook.tables.getItem(entry.createdObjectName);
                  table.delete();
                }
              } catch {
                // Object might have been manually deleted
              }
            }
            break;
        }

        await context.sync();
      });

      // Remove the entry from stack
      set((s) => ({ stack: s.stack.slice(1) }));

      return { success: true, message: `Poništeno: ${entry.description}` };
    } catch (err) {
      console.error('Undo failed:', err);
      return {
        success: false,
        message: `Greška pri poništavanju: ${err instanceof Error ? err.message : 'Unknown'}`,
      };
    }
  },

  clearStack: () => set({ stack: [] }),

  getStack: () => get().stack,
}));

// Helper function to capture range state before modification
export async function captureRangeState(
  sheetName: string,
  address: string
): Promise<{ values: unknown[][]; formulas: string[][] } | null> {
  try {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(sheetName);
      const range = sheet.getRange(address);
      range.load(['values', 'formulas']);
      await context.sync();
      return {
        values: range.values as unknown[][],
        formulas: range.formulas as string[][],
      };
    });
  } catch {
    return null;
  }
}
