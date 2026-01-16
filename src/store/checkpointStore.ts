/**
 * Checkpoint Store
 *
 * Manages named conversation checkpoints for save/restore functionality.
 */

import { create } from 'zustand';
import { persist } from 'zustand/middleware';

export interface Checkpoint {
  id: string;
  name: string;
  threadId: string;
  snapshot: unknown; // Serialized thread state
  createdAt: number;
  metadata: {
    model: string;
    messageCount: number;
    mode: 'agentic' | 'answer';
  };
}

interface CheckpointState {
  // Checkpoints organized by thread
  checkpoints: Record<string, Checkpoint[]>;

  // Create a new checkpoint
  createCheckpoint: (
    name: string,
    threadId: string,
    snapshot: unknown,
    metadata: Checkpoint['metadata']
  ) => string;

  // Get checkpoints for a thread
  getCheckpoints: (threadId: string) => Checkpoint[];

  // Get all checkpoints
  getAllCheckpoints: () => Checkpoint[];

  // Restore a checkpoint (returns the snapshot)
  getCheckpointSnapshot: (checkpointId: string) => unknown | null;

  // Delete a checkpoint
  deleteCheckpoint: (checkpointId: string) => void;

  // Rename a checkpoint
  renameCheckpoint: (checkpointId: string, name: string) => void;

  // Clear all checkpoints for a thread
  clearThreadCheckpoints: (threadId: string) => void;
}

export const useCheckpointStore = create<CheckpointState>()(
  persist(
    (set, get) => ({
      checkpoints: {},

      createCheckpoint: (name, threadId, snapshot, metadata) => {
        const id = crypto.randomUUID();
        const checkpoint: Checkpoint = {
          id,
          name,
          threadId,
          snapshot,
          createdAt: Date.now(),
          metadata,
        };

        set((state) => ({
          checkpoints: {
            ...state.checkpoints,
            [threadId]: [...(state.checkpoints[threadId] || []), checkpoint],
          },
        }));

        return id;
      },

      getCheckpoints: (threadId) => {
        return get().checkpoints[threadId] || [];
      },

      getAllCheckpoints: () => {
        return Object.values(get().checkpoints)
          .flat()
          .sort((a, b) => b.createdAt - a.createdAt);
      },

      getCheckpointSnapshot: (checkpointId) => {
        const allCheckpoints = Object.values(get().checkpoints).flat();
        const checkpoint = allCheckpoints.find((c) => c.id === checkpointId);
        return checkpoint?.snapshot || null;
      },

      deleteCheckpoint: (checkpointId) => {
        set((state) => {
          const newCheckpoints: Record<string, Checkpoint[]> = {};
          for (const [threadId, threadCheckpoints] of Object.entries(state.checkpoints)) {
            const filtered = threadCheckpoints.filter((c) => c.id !== checkpointId);
            if (filtered.length > 0) {
              newCheckpoints[threadId] = filtered;
            }
          }
          return { checkpoints: newCheckpoints };
        });
      },

      renameCheckpoint: (checkpointId, name) => {
        set((state) => {
          const newCheckpoints: Record<string, Checkpoint[]> = {};
          for (const [threadId, threadCheckpoints] of Object.entries(state.checkpoints)) {
            newCheckpoints[threadId] = threadCheckpoints.map((c) =>
              c.id === checkpointId ? { ...c, name } : c
            );
          }
          return { checkpoints: newCheckpoints };
        });
      },

      clearThreadCheckpoints: (threadId) => {
        set((state) => {
          const newCheckpoints = { ...state.checkpoints };
          delete newCheckpoints[threadId];
          return { checkpoints: newCheckpoints };
        });
      },
    }),
    {
      name: 'excel-ai-checkpoints',
      partialize: (state) => ({
        checkpoints: state.checkpoints,
      }),
    }
  )
);
