/**
 * Chat Store with Branching Support and Conversation History
 *
 * Messages form a tree structure. Each message has a parentId.
 * The "activePath" tracks which branch is currently visible.
 * Multiple conversations are supported with persistence.
 */

import { create } from 'zustand';
import { persist } from 'zustand/middleware';

export interface ActivityItem {
  id: string;
  type: 'step' | 'thinking' | 'tool' | 'file-read' | 'file-edit';
  title: string;
  status: 'running' | 'completed' | 'error';
  details?: string;
  collapsible?: boolean;
}

export interface TextBlock {
  id: string;
  type: 'text';
  content: string;
}

export type TimelineEntry =
  | { entryType: 'activity'; id: string; type: 'step' | 'thinking' | 'tool' | 'file-read' | 'file-edit'; title: string; status: 'running' | 'completed' | 'error'; details?: string; collapsible?: boolean }
  | { entryType: 'text'; id: string; type: 'text'; content: string };

export interface Attachment {
  id: string;
  type: 'image' | 'pdf' | 'excel' | 'text';
  name: string;
  mimeType: string;
  data: string; // base64 for images, extracted text for others
  preview?: string; // thumbnail or summary
}

export interface Message {
  id: string;
  parentId: string | null; // null for root messages
  role: 'user' | 'assistant';
  content: string;
  timestamp: number;
  status?: 'streaming' | 'complete' | 'error';
  timeline?: TimelineEntry[];
  attachments?: Attachment[];
}

export interface Conversation {
  id: string;
  title: string;
  createdAt: number;
  updatedAt: number;
  messages: Record<string, Message>; // Using Record for JSON serialization
  activePath: string[];
  rootIds: string[];
  pinned?: boolean; // Pinned conversations appear at top
  // Cost tracking (actual values from API responses)
  inputTokens?: number;
  outputTokens?: number;
  totalCostKM?: number; // Total cost in KM, calculated per API call with actual model
}

interface ChatState {
  // All conversations
  conversations: Record<string, Conversation>;
  // Current conversation ID
  currentConversationId: string | null;

  // Current conversation state (computed from currentConversationId)
  allMessages: Map<string, Message>;
  activePath: string[];
  rootIds: string[];

  isGenerating: boolean;

  // Conversation operations
  createNewConversation: () => string;
  switchConversation: (id: string) => void;
  deleteConversation: (id: string) => void;
  updateConversationTitle: (id: string, title: string) => void;
  getConversationList: () => Conversation[];
  togglePin: (id: string) => void;
  searchConversations: (query: string) => Conversation[];

  // Computed: get visible messages
  getVisibleMessages: () => Message[];

  // Get siblings of a message (for branch navigation)
  getSiblings: (messageId: string) => Message[];

  // Get children of a message
  getChildren: (messageId: string) => Message[];

  // Message operations
  addMessage: (message: Message) => void;
  updateMessage: (id: string, updates: Partial<Message>) => void;

  // Timeline operations
  addTimelineEntry: (messageId: string, entry: TimelineEntry) => void;
  updateTimelineActivity: (messageId: string, entryId: string, updates: Partial<Omit<ActivityItem, 'id'>>) => void;
  appendToTextBlock: (messageId: string, textBlockId: string, content: string) => void;
  removeTimelineEntry: (messageId: string, entryId: string) => void;

  // Branching operations
  switchToBranch: (messageId: string) => void;
  editUserMessage: (messageId: string, newContent: string) => string;
  regenerateAssistantMessage: (messageId: string) => string;

  setIsGenerating: (isGenerating: boolean) => void;
  clearMessages: () => void;

  // Cost tracking (actual values from API responses)
  updateConversationCosts: (addInputTokens: number, addOutputTokens: number, addCostKM: number) => void;
  getCurrentCosts: () => { inputTokens: number; outputTokens: number; totalCostKM: number };

  // Internal: sync current conversation to storage
  _syncToConversation: () => void;
}

// Helper to generate conversation title from first message
function generateTitle(messages: Map<string, Message>, rootIds: string[]): string {
  if (rootIds.length === 0) return 'Nova konverzacija';
  const firstMsg = messages.get(rootIds[0]);
  if (!firstMsg) return 'Nova konverzacija';
  const content = firstMsg.content.trim();
  if (content.length <= 40) return content || 'Nova konverzacija';
  return content.slice(0, 40) + '...';
}

export const useChatStore = create<ChatState>()(
  persist(
    (set, get) => ({
      conversations: {},
      currentConversationId: null,
      allMessages: new Map(),
      activePath: [],
      rootIds: [],
      isGenerating: false,

      createNewConversation: () => {
        const state = get();

        // Save current conversation first if it has messages
        if (state.currentConversationId && state.allMessages.size > 0) {
          state._syncToConversation();
        }

        const newId = crypto.randomUUID();
        const newConversation: Conversation = {
          id: newId,
          title: 'Nova konverzacija',
          createdAt: Date.now(),
          updatedAt: Date.now(),
          messages: {},
          activePath: [],
          rootIds: [],
        };

        set({
          conversations: { ...state.conversations, [newId]: newConversation },
          currentConversationId: newId,
          allMessages: new Map(),
          activePath: [],
          rootIds: [],
        });

        return newId;
      },

      switchConversation: (id: string) => {
        const state = get();
        const conversation = state.conversations[id];
        if (!conversation) return;

        // Save current conversation first
        if (state.currentConversationId && state.allMessages.size > 0) {
          state._syncToConversation();
        }

        // Load the selected conversation
        const messagesMap = new Map<string, Message>();
        Object.entries(conversation.messages).forEach(([msgId, msg]) => {
          messagesMap.set(msgId, msg);
        });

        set({
          currentConversationId: id,
          allMessages: messagesMap,
          activePath: conversation.activePath,
          rootIds: conversation.rootIds,
        });
      },

      deleteConversation: (id: string) => {
        const state = get();
        const newConversations = { ...state.conversations };
        delete newConversations[id];

        // If deleting current conversation, switch to another or create new
        if (state.currentConversationId === id) {
          const remainingIds = Object.keys(newConversations);
          if (remainingIds.length > 0) {
            const nextId = remainingIds[0];
            const nextConv = newConversations[nextId];
            const messagesMap = new Map<string, Message>();
            Object.entries(nextConv.messages).forEach(([msgId, msg]) => {
              messagesMap.set(msgId, msg);
            });

            set({
              conversations: newConversations,
              currentConversationId: nextId,
              allMessages: messagesMap,
              activePath: nextConv.activePath,
              rootIds: nextConv.rootIds,
            });
          } else {
            set({
              conversations: newConversations,
              currentConversationId: null,
              allMessages: new Map(),
              activePath: [],
              rootIds: [],
            });
          }
        } else {
          set({ conversations: newConversations });
        }
      },

      updateConversationTitle: (id: string, title: string) => {
        const state = get();
        const conversation = state.conversations[id];
        if (!conversation) return;

        set({
          conversations: {
            ...state.conversations,
            [id]: { ...conversation, title },
          },
        });
      },

      getConversationList: () => {
        const state = get();
        return Object.values(state.conversations).sort((a, b) => {
          // Pinned conversations first
          if (a.pinned && !b.pinned) return -1;
          if (!a.pinned && b.pinned) return 1;
          // Then by updatedAt
          return b.updatedAt - a.updatedAt;
        });
      },

      togglePin: (id: string) => {
        const state = get();
        const conversation = state.conversations[id];
        if (!conversation) return;

        set({
          conversations: {
            ...state.conversations,
            [id]: { ...conversation, pinned: !conversation.pinned },
          },
        });
      },

      searchConversations: (query: string) => {
        const state = get();
        const lowerQuery = query.toLowerCase().trim();
        if (!lowerQuery) return state.getConversationList();

        return Object.values(state.conversations)
          .filter((conv) => {
            // Search in title
            if (conv.title.toLowerCase().includes(lowerQuery)) return true;
            // Search in message content
            return Object.values(conv.messages).some(
              (msg) => msg.content.toLowerCase().includes(lowerQuery)
            );
          })
          .sort((a, b) => {
            // Pinned first
            if (a.pinned && !b.pinned) return -1;
            if (!a.pinned && b.pinned) return 1;
            return b.updatedAt - a.updatedAt;
          });
      },

      getVisibleMessages: () => {
        const { allMessages, activePath } = get();
        return activePath.map(id => allMessages.get(id)!).filter(Boolean);
      },

      getSiblings: (messageId: string) => {
        const { allMessages } = get();
        const message = allMessages.get(messageId);
        if (!message) return [];

        const siblings: Message[] = [];
        allMessages.forEach(m => {
          if (m.parentId === message.parentId && m.role === message.role) {
            siblings.push(m);
          }
        });
        return siblings.sort((a, b) => a.timestamp - b.timestamp);
      },

      getChildren: (messageId: string) => {
        const { allMessages } = get();
        const children: Message[] = [];
        allMessages.forEach(m => {
          if (m.parentId === messageId) {
            children.push(m);
          }
        });
        return children.sort((a, b) => a.timestamp - b.timestamp);
      },

      addMessage: (message) => {
        set((state) => {
          const newMessages = new Map(state.allMessages);
          newMessages.set(message.id, message);

          let newRootIds = state.rootIds;
          if (message.parentId === null) {
            newRootIds = [...state.rootIds, message.id];
          }

          const newActivePath = [...state.activePath, message.id];

          // Auto-generate title from first user message
          let newConversations = state.conversations;
          if (state.currentConversationId && message.role === 'user' && newRootIds.length === 1) {
            const title = message.content.slice(0, 40) + (message.content.length > 40 ? '...' : '');
            const conv = state.conversations[state.currentConversationId];
            if (conv) {
              newConversations = {
                ...state.conversations,
                [state.currentConversationId]: { ...conv, title, updatedAt: Date.now() },
              };
            }
          }

          return {
            allMessages: newMessages,
            activePath: newActivePath,
            rootIds: newRootIds,
            conversations: newConversations,
          };
        });

        // Sync after adding
        get()._syncToConversation();
      },

      updateMessage: (id, updates) => {
        set((state) => {
          const newMessages = new Map(state.allMessages);
          const existing = newMessages.get(id);
          if (existing) {
            newMessages.set(id, { ...existing, ...updates });
          }
          return { allMessages: newMessages };
        });
        get()._syncToConversation();
      },

      addTimelineEntry: (messageId, entry) => {
        set((state) => {
          const newMessages = new Map(state.allMessages);
          const msg = newMessages.get(messageId);
          if (msg) {
            newMessages.set(messageId, {
              ...msg,
              timeline: [...(msg.timeline || []), entry],
            });
          }
          return { allMessages: newMessages };
        });
      },

      updateTimelineActivity: (messageId, entryId, updates) => {
        set((state) => {
          const newMessages = new Map(state.allMessages);
          const msg = newMessages.get(messageId);
          if (msg) {
            newMessages.set(messageId, {
              ...msg,
              timeline: msg.timeline?.map((entry) => {
                if (entry.id !== entryId || entry.entryType !== 'activity') return entry;
                return { ...entry, ...updates };
              }),
            });
          }
          return { allMessages: newMessages };
        });
      },

      appendToTextBlock: (messageId, textBlockId, content) => {
        set((state) => {
          const newMessages = new Map(state.allMessages);
          const msg = newMessages.get(messageId);
          if (msg) {
            newMessages.set(messageId, {
              ...msg,
              timeline: msg.timeline?.map((entry) => {
                if (entry.id !== textBlockId || entry.entryType !== 'text') return entry;
                return { ...entry, content: entry.content + content };
              }),
            });
          }
          return { allMessages: newMessages };
        });
      },

      removeTimelineEntry: (messageId, entryId) => {
        set((state) => {
          const newMessages = new Map(state.allMessages);
          const msg = newMessages.get(messageId);
          if (msg) {
            newMessages.set(messageId, {
              ...msg,
              timeline: msg.timeline?.filter((entry) => entry.id !== entryId),
            });
          }
          return { allMessages: newMessages };
        });
      },

      switchToBranch: (messageId: string) => {
        set((state) => {
          const { allMessages } = state;
          const targetMsg = allMessages.get(messageId);
          if (!targetMsg) return state;

          const newPath: string[] = [];
          let current: Message | undefined = targetMsg;

          while (current) {
            newPath.unshift(current.id);
            current = current.parentId ? allMessages.get(current.parentId) : undefined;
          }

          let lastId = messageId;
          let children = Array.from(allMessages.values())
            .filter(m => m.parentId === lastId)
            .sort((a, b) => b.timestamp - a.timestamp);
          while (children.length > 0) {
            newPath.push(children[0].id);
            lastId = children[0].id;
            children = Array.from(allMessages.values())
              .filter(m => m.parentId === lastId)
              .sort((a, b) => b.timestamp - a.timestamp);
          }

          return { activePath: newPath };
        });
        get()._syncToConversation();
      },

      editUserMessage: (messageId: string, newContent: string) => {
        const state = get();
        const originalMsg = state.allMessages.get(messageId);
        if (!originalMsg || originalMsg.role !== 'user') return messageId;

        const newId = crypto.randomUUID();
        const newMessage: Message = {
          id: newId,
          parentId: originalMsg.parentId,
          role: 'user',
          content: newContent,
          timestamp: Date.now(),
        };

        set((s) => {
          const newMessages = new Map(s.allMessages);
          newMessages.set(newId, newMessage);

          const idx = s.activePath.indexOf(messageId);
          const newPath = idx >= 0 ? [...s.activePath.slice(0, idx), newId] : [...s.activePath, newId];

          return {
            allMessages: newMessages,
            activePath: newPath,
          };
        });

        get()._syncToConversation();
        return newId;
      },

      regenerateAssistantMessage: (messageId: string) => {
        const state = get();
        const originalMsg = state.allMessages.get(messageId);
        if (!originalMsg || originalMsg.role !== 'assistant') return messageId;

        const newId = crypto.randomUUID();
        const newMessage: Message = {
          id: newId,
          parentId: originalMsg.parentId,
          role: 'assistant',
          content: '',
          timestamp: Date.now(),
          status: 'streaming',
          timeline: [],
        };

        set((s) => {
          const newMessages = new Map(s.allMessages);
          newMessages.set(newId, newMessage);

          const idx = s.activePath.indexOf(messageId);
          const newPath = idx >= 0 ? [...s.activePath.slice(0, idx), newId] : [...s.activePath, newId];

          return {
            allMessages: newMessages,
            activePath: newPath,
          };
        });

        return newId;
      },

      setIsGenerating: (isGenerating) => set({ isGenerating }),

      clearMessages: () => {
        const state = get();
        // Save current conversation before clearing if it has messages
        if (state.currentConversationId && state.allMessages.size > 0) {
          state._syncToConversation();
        }
        // Create a new conversation
        state.createNewConversation();
      },

      updateConversationCosts: (addInputTokens: number, addOutputTokens: number, addCostKM: number) => {
        const state = get();
        if (!state.currentConversationId) return;

        const conv = state.conversations[state.currentConversationId];
        if (!conv) return;

        set({
          conversations: {
            ...state.conversations,
            [state.currentConversationId]: {
              ...conv,
              inputTokens: (conv.inputTokens || 0) + addInputTokens,
              outputTokens: (conv.outputTokens || 0) + addOutputTokens,
              totalCostKM: (conv.totalCostKM || 0) + addCostKM,
            },
          },
        });
      },

      getCurrentCosts: () => {
        const state = get();
        if (!state.currentConversationId) return { inputTokens: 0, outputTokens: 0, totalCostKM: 0 };
        const conv = state.conversations[state.currentConversationId];
        return {
          inputTokens: conv?.inputTokens || 0,
          outputTokens: conv?.outputTokens || 0,
          totalCostKM: conv?.totalCostKM || 0,
        };
      },

      _syncToConversation: () => {
        const state = get();
        if (!state.currentConversationId) return;

        // Convert Map to Record for JSON serialization
        const messagesRecord: Record<string, Message> = {};
        state.allMessages.forEach((msg, id) => {
          // Don't save attachments data to localStorage (too large)
          const msgToSave = { ...msg };
          if (msgToSave.attachments) {
            msgToSave.attachments = msgToSave.attachments.map(att => ({
              ...att,
              data: att.type === 'image' ? '' : att.data.slice(0, 1000), // Truncate for storage
            }));
          }
          messagesRecord[id] = msgToSave;
        });

        // Preserve existing costs
        const existingConv = state.conversations[state.currentConversationId];

        const updatedConversation: Conversation = {
          ...(existingConv || {
            id: state.currentConversationId,
            title: generateTitle(state.allMessages, state.rootIds),
            createdAt: Date.now(),
          }),
          updatedAt: Date.now(),
          messages: messagesRecord,
          activePath: state.activePath,
          rootIds: state.rootIds,
          // Keep costs
          inputTokens: existingConv?.inputTokens || 0,
          outputTokens: existingConv?.outputTokens || 0,
          totalCostKM: existingConv?.totalCostKM || 0,
        };

        set({
          conversations: {
            ...state.conversations,
            [state.currentConversationId]: updatedConversation,
          },
        });
      },
    }),
    {
      name: 'excel-ai-chat-storage',
      partialize: (state) => ({
        conversations: state.conversations,
        currentConversationId: state.currentConversationId,
      }),
    }
  )
);

// Rehydrate on load - restore current conversation from storage
if (typeof window !== 'undefined') {
  const stored = localStorage.getItem('excel-ai-chat-storage');
  if (stored) {
    try {
      const parsed = JSON.parse(stored);
      const state = parsed.state;
      if (state?.currentConversationId && state?.conversations) {
        const conv = state.conversations[state.currentConversationId];
        if (conv) {
          const messagesMap = new Map<string, Message>();
          Object.entries(conv.messages).forEach(([msgId, msg]) => {
            messagesMap.set(msgId, msg as Message);
          });
          useChatStore.setState({
            allMessages: messagesMap,
            activePath: conv.activePath,
            rootIds: conv.rootIds,
          });
        }
      }
    } catch (e) {
      console.error('Failed to rehydrate chat store:', e);
    }
  }
}
