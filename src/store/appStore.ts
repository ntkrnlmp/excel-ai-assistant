import { create } from 'zustand';
import { persist } from 'zustand/middleware';

// Image attachment
export interface ImageAttachment {
  id: string;
  data: string; // base64
  type: string;
}

// Thinking block
export interface ThinkingBlock {
  id: string;
  content: string;
  summary?: string;
  startTime: number;
  endTime?: number;
  isCollapsed: boolean;
}

// Task in task list
export interface Task {
  id: string;
  description: string;
  status: 'pending' | 'in_progress' | 'completed';
}

// Tool activity (simplified)
export interface ToolActivity {
  id: string;
  description: string;
  status: 'running' | 'completed';
  startTime: number;
  endTime?: number;
  isCollapsed: boolean;
}

// Chat message
export interface ChatMessage {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  timestamp: number;
  images?: ImageAttachment[];
  thinking?: ThinkingBlock[];
  tasks?: Task[];
  toolActivities?: ToolActivity[];
}

// Queued message
export interface QueuedMessage {
  id: string;
  content: string;
  images?: ImageAttachment[];
}

export interface Conversation {
  id: string;
  title: string;
  messages: ChatMessage[];
  createdAt: number;
  updatedAt: number;
}

interface AppState {
  // Settings
  apiKey: string;
  model: string;

  // Chat
  currentConversationId: string | null;
  conversations: Conversation[];

  // Generation state
  isGenerating: boolean;
  canCancel: boolean;
  abortController: AbortController | null;

  // Streaming state
  currentThinking: string;
  currentThinkingStartTime: number | null;
  currentTasks: Task[];

  // Message queue
  messageQueue: QueuedMessage[];

  // Actions
  setApiKey: (key: string) => void;
  setModel: (model: string) => void;

  // Conversation management
  createConversation: () => string;
  setCurrentConversation: (id: string | null) => void;
  getCurrentConversation: () => Conversation | undefined;
  clearCurrentConversation: () => void;

  // Message management
  addMessage: (message: Omit<ChatMessage, 'id' | 'timestamp'>) => void;
  updateLastMessage: (updates: Partial<ChatMessage>) => void;
  appendToLastMessageContent: (text: string) => void;

  // Thinking management
  startThinking: () => void;
  appendThinking: (text: string) => void;
  finishThinking: (summary?: string) => void;
  collapseThinking: (thinkingId: string) => void;

  // Task management
  setTasks: (tasks: Task[]) => void;
  updateTask: (taskId: string, status: Task['status']) => void;

  // Tool activity management
  addToolActivity: (description: string) => void;
  finishToolActivity: (id: string) => void;
  collapseToolActivity: (id: string) => void;

  // Generation control
  setGenerating: (generating: boolean) => void;
  setAbortController: (controller: AbortController | null) => void;
  cancelGeneration: () => void;

  // Queue management
  addToQueue: (content: string, images?: ImageAttachment[]) => void;
  removeFromQueue: (id: string) => void;
  getNextFromQueue: () => QueuedMessage | undefined;
  clearQueue: () => void;
}

export const useAppStore = create<AppState>()(
  persist(
    (set, get) => ({
      // Initial state
      apiKey: '',
      model: 'claude-opus-4-5-20251101',
      currentConversationId: null,
      conversations: [],
      isGenerating: false,
      canCancel: false,
      abortController: null,
      currentThinking: '',
      currentThinkingStartTime: null,
      currentTasks: [],
      messageQueue: [],

      // Actions
      setApiKey: (key) => set({ apiKey: key }),
      setModel: (model) => set({ model }),

      createConversation: () => {
        const id = crypto.randomUUID();
        const now = Date.now();
        const conversation: Conversation = {
          id,
          title: 'New conversation',
          messages: [],
          createdAt: now,
          updatedAt: now,
        };
        set((state) => ({
          conversations: [conversation, ...state.conversations],
          currentConversationId: id,
        }));
        return id;
      },

      setCurrentConversation: (id) => set({ currentConversationId: id }),

      getCurrentConversation: () => {
        const state = get();
        return state.conversations.find(c => c.id === state.currentConversationId);
      },

      clearCurrentConversation: () => set({ currentConversationId: null }),

      addMessage: (message) => set((state) => {
        let conversationId = state.currentConversationId;

        if (!conversationId) {
          conversationId = crypto.randomUUID();
          const now = Date.now();
          const newConversation: Conversation = {
            id: conversationId,
            title: message.role === 'user' ? message.content.slice(0, 50) : 'New conversation',
            messages: [],
            createdAt: now,
            updatedAt: now,
          };

          return {
            conversations: [newConversation, ...state.conversations].map(c =>
              c.id === conversationId
                ? {
                    ...c,
                    messages: [...c.messages, {
                      ...message,
                      id: crypto.randomUUID(),
                      timestamp: Date.now(),
                    }],
                    updatedAt: Date.now(),
                    title: message.role === 'user' ? message.content.slice(0, 50) : c.title,
                  }
                : c
            ),
            currentConversationId: conversationId,
          };
        }

        return {
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: [...c.messages, {
                    ...message,
                    id: crypto.randomUUID(),
                    timestamp: Date.now(),
                  }],
                  updatedAt: Date.now(),
                  title: c.messages.length === 0 && message.role === 'user'
                    ? message.content.slice(0, 50)
                    : c.title,
                }
              : c
          ),
        };
      }),

      updateLastMessage: (updates) => set((state) => {
        const conversationId = state.currentConversationId;
        if (!conversationId) return state;

        return {
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map((m, i) =>
                    i === c.messages.length - 1 ? { ...m, ...updates } : m
                  ),
                  updatedAt: Date.now(),
                }
              : c
          ),
        };
      }),

      appendToLastMessageContent: (text) => set((state) => {
        const conversationId = state.currentConversationId;
        if (!conversationId) return state;

        return {
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map((m, i) =>
                    i === c.messages.length - 1
                      ? { ...m, content: m.content + text }
                      : m
                  ),
                  updatedAt: Date.now(),
                }
              : c
          ),
        };
      }),

      // Thinking management
      startThinking: () => set({
        currentThinking: '',
        currentThinkingStartTime: Date.now(),
      }),

      appendThinking: (text) => set((state) => ({
        currentThinking: state.currentThinking + text,
      })),

      finishThinking: (summary) => set((state) => {
        const conversationId = state.currentConversationId;
        if (!conversationId || !state.currentThinkingStartTime) return state;

        const thinkingBlock: ThinkingBlock = {
          id: crypto.randomUUID(),
          content: state.currentThinking,
          summary: summary || (state.currentThinking.length > 100
            ? state.currentThinking.slice(0, 100) + '...'
            : state.currentThinking),
          startTime: state.currentThinkingStartTime,
          endTime: Date.now(),
          isCollapsed: true, // Auto-collapse when done
        };

        return {
          currentThinking: '',
          currentThinkingStartTime: null,
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map((m, i) =>
                    i === c.messages.length - 1
                      ? { ...m, thinking: [...(m.thinking || []), thinkingBlock] }
                      : m
                  ),
                }
              : c
          ),
        };
      }),

      collapseThinking: (thinkingId) => set((state) => {
        const conversationId = state.currentConversationId;
        if (!conversationId) return state;

        return {
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map(m => ({
                    ...m,
                    thinking: m.thinking?.map(t =>
                      t.id === thinkingId ? { ...t, isCollapsed: !t.isCollapsed } : t
                    ),
                  })),
                }
              : c
          ),
        };
      }),

      // Task management
      setTasks: (tasks) => set((state) => {
        const conversationId = state.currentConversationId;
        if (!conversationId) return { currentTasks: tasks };

        return {
          currentTasks: tasks,
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map((m, i) =>
                    i === c.messages.length - 1 ? { ...m, tasks } : m
                  ),
                }
              : c
          ),
        };
      }),

      updateTask: (taskId, status) => set((state) => {
        const conversationId = state.currentConversationId;
        const newTasks = state.currentTasks.map(t =>
          t.id === taskId ? { ...t, status } : t
        );

        if (!conversationId) return { currentTasks: newTasks };

        return {
          currentTasks: newTasks,
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map((m, i) =>
                    i === c.messages.length - 1 ? { ...m, tasks: newTasks } : m
                  ),
                }
              : c
          ),
        };
      }),

      // Tool activity management
      addToolActivity: (description) => set((state) => {
        const conversationId = state.currentConversationId;
        if (!conversationId) return state;

        const activity: ToolActivity = {
          id: crypto.randomUUID(),
          description,
          status: 'running',
          startTime: Date.now(),
          isCollapsed: false,
        };

        return {
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map((m, i) =>
                    i === c.messages.length - 1
                      ? { ...m, toolActivities: [...(m.toolActivities || []), activity] }
                      : m
                  ),
                }
              : c
          ),
        };
      }),

      finishToolActivity: (id) => set((state) => {
        const conversationId = state.currentConversationId;
        if (!conversationId) return state;

        return {
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map(m => ({
                    ...m,
                    toolActivities: m.toolActivities?.map(a =>
                      a.id === id
                        ? { ...a, status: 'completed' as const, endTime: Date.now(), isCollapsed: true }
                        : a
                    ),
                  })),
                }
              : c
          ),
        };
      }),

      collapseToolActivity: (id) => set((state) => {
        const conversationId = state.currentConversationId;
        if (!conversationId) return state;

        return {
          conversations: state.conversations.map(c =>
            c.id === conversationId
              ? {
                  ...c,
                  messages: c.messages.map(m => ({
                    ...m,
                    toolActivities: m.toolActivities?.map(a =>
                      a.id === id ? { ...a, isCollapsed: !a.isCollapsed } : a
                    ),
                  })),
                }
              : c
          ),
        };
      }),

      // Generation control
      setGenerating: (generating) => set({
        isGenerating: generating,
        canCancel: generating,
      }),

      setAbortController: (controller) => set({ abortController: controller }),

      cancelGeneration: () => {
        const state = get();
        if (state.abortController) {
          state.abortController.abort();
        }
        set({
          isGenerating: false,
          canCancel: false,
          abortController: null,
          currentThinking: '',
          currentThinkingStartTime: null,
        });
      },

      // Queue management
      addToQueue: (content, images) => set((state) => ({
        messageQueue: [...state.messageQueue, {
          id: crypto.randomUUID(),
          content,
          images,
        }],
      })),

      removeFromQueue: (id) => set((state) => ({
        messageQueue: state.messageQueue.filter(m => m.id !== id),
      })),

      getNextFromQueue: () => {
        const state = get();
        return state.messageQueue[0];
      },

      clearQueue: () => set({ messageQueue: [] }),
    }),
    {
      name: 'claude-excel-storage',
      partialize: (state) => ({
        apiKey: state.apiKey,
        model: state.model,
        conversations: state.conversations.slice(0, 20),
      }),
    }
  )
);
