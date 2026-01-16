/**
 * Main App Component
 *
 * Timeline-based message rendering with branching support
 */

import React, { useState, useCallback, useRef, useEffect } from 'react';
import { motion, AnimatePresence } from 'framer-motion';
import Anthropic from '@anthropic-ai/sdk';
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import {
  Settings,
  History,
  X,
  Loader2,
  ChevronRight,
  ChevronLeft,
  CheckCircle2,
  AlertCircle,
  FileText,
  Zap,
  Brain,
  Bot,
  Square,
  Copy,
  RefreshCw,
  Pencil,
  Check,
  Plus,
  Image,
  FileSpreadsheet,
  File,
  Trash2,
  MessageSquare,
  MessageSquarePlus,
  Table,
  ArrowUpDown,
  BarChart3,
  Sparkles,
  Calculator,
  Sun,
  Moon,
  Search,
  Pin,
  Grid3X3,
  ClipboardPaste,
} from 'lucide-react';
import { TextShimmer } from './ui/TextShimmer';
import { CodeBlock, InlineCode } from './ui/CodeBlock';
import { SheetsBar } from './SheetsBar';
import { useSettingsStore } from '../store/settingsStore';
import { useModeStore } from '../store/modeStore';
import { useChatStore, Message, TimelineEntry, ActivityItem, Attachment, Conversation } from '../store/chatStore';
import { MODELS } from '../runtime/types';
import { extractWorkbookContext } from '../services/excel/contextExtractor';
import { toolDefinitions, executeTool } from '../services/ai/tools';
import type { WorkbookContext } from '../types/excel';
import * as XLSX from 'xlsx';

type ThinkingMode = 'nisko' | 'srednje' | 'visoko';

function formatWorkbookContext(ctx: WorkbookContext): string {
  // Ultra-minimal context - just what exists, AI explores with tools
  const parts: string[] = [];

  // Sheets (just names)
  const sheetNames = ctx.sheets.map(s => s.isActive ? `[${s.name}]` : s.name).join(', ');
  parts.push(`Sheets: ${sheetNames}`);

  // Tables (just names)
  if (ctx.tables.length > 0) {
    parts.push(`Tables: ${ctx.tables.map(t => t.name).join(', ')}`);
  }

  // Selection (just address)
  if (ctx.selection?.address) {
    parts.push(`Selection: ${ctx.selection.address}`);
  }

  return parts.join(' | ');
}

function SpreadsheetIcon() {
  return (
    <div className="center-logo">
      <Grid3X3 size={48} strokeWidth={1.5} />
    </div>
  );
}

// Activity Item Component
type ActivityEntry = Extract<TimelineEntry, { entryType: 'activity' }>;

function ActivityItemView({ activity, isLast, isGenerating }: { activity: ActivityEntry; isLast: boolean; isGenerating: boolean }) {
  const [expanded, setExpanded] = useState(false);
  const isCollapsible = activity.collapsible || activity.type === 'thinking';

  // Only show running state if actually generating
  const isRunning = activity.status === 'running' && isGenerating;

  const getIcon = () => {
    if (activity.type === 'thinking') {
      return <Brain size={14} className={`activity-icon ${isRunning ? 'thinking-pulse' : 'completed'}`} />;
    }
    if (isRunning) {
      return <Loader2 size={14} className="spinner activity-icon" />;
    }
    if (activity.status === 'error') {
      return <AlertCircle size={14} className="activity-icon error" />;
    }
    switch (activity.type) {
      case 'tool':
        return <Zap size={14} className="activity-icon completed" />;
      case 'file-read':
      case 'file-edit':
        return <FileText size={14} className="activity-icon completed" />;
      default:
        return <CheckCircle2 size={14} className="activity-icon completed" />;
    }
  };

  return (
    <div className="activity-item">
      <div className="activity-timeline">
        <div className="activity-icon-wrapper">{getIcon()}</div>
        {!isLast && <div className="activity-line" />}
      </div>
      <div className="activity-content">
        <div
          className={`activity-text ${isCollapsible ? 'collapsible' : ''}`}
          onClick={() => isCollapsible && setExpanded(!expanded)}
        >
          {isCollapsible && (
            <ChevronRight size={12} className={`expand-icon ${expanded ? 'expanded' : ''}`} />
          )}
          {isRunning ? (
            <TextShimmer duration={1.2}>{activity.title}</TextShimmer>
          ) : (
            <span>{activity.title}</span>
          )}
        </div>
        {expanded && activity.details && (
          <div className="activity-details">
            <pre>{activity.details}</pre>
          </div>
        )}
      </div>
    </div>
  );
}

// Table wrapper with copy button
function MarkdownTable({ children }: { children: React.ReactNode }) {
  const tableRef = useRef<HTMLTableElement>(null);
  const [copied, setCopied] = useState(false);

  const copyTable = () => {
    if (!tableRef.current) return;
    const text = tableRef.current.innerText;
    navigator.clipboard.writeText(text);
    setCopied(true);
    setTimeout(() => setCopied(false), 1500);
  };

  return (
    <div className="table-wrapper">
      <button className="table-copy-btn" onClick={copyTable} title="Kopiraj tabelu">
        {copied ? <CheckCircle2 size={12} /> : <Copy size={12} />}
      </button>
      <table ref={tableRef}>{children}</table>
    </div>
  );
}

// Text Block Component with syntax highlighting
function TextBlockView({ content, isStreaming }: { content: string; isStreaming?: boolean }) {
  if (!content.trim()) return null;
  return (
    <div className={`markdown-content timeline-text ${isStreaming ? 'streaming-text' : ''}`}>
      <ReactMarkdown
        remarkPlugins={[remarkGfm]}
        components={{
          code({ node, inline, className, children, ...props }: any) {
            const match = /language-(\w+)/.exec(className || '');
            const language = match ? match[1] : undefined;
            const codeString = String(children).replace(/\n$/, '');

            if (!inline && (match || codeString.includes('\n'))) {
              return (
                <CodeBlock language={language}>
                  {codeString}
                </CodeBlock>
              );
            }

            return <InlineCode>{children}</InlineCode>;
          },
          table({ children }: any) {
            return <MarkdownTable>{children}</MarkdownTable>;
          },
        }}
      >
        {content}
      </ReactMarkdown>
    </div>
  );
}

// Timeline-based message content
function MessageContent({ msg, isGenerating }: { msg: Message; isGenerating: boolean }) {
  const timeline = msg.timeline || [];
  const isStreaming = msg.status === 'streaming';

  if (timeline.length === 0) {
    return null;
  }

  const rendered: React.ReactNode[] = [];
  let activityGroup: ActivityEntry[] = [];

  // Find the last text entry to apply streaming cursor
  const lastTextIndex = timeline.reduce((lastIdx, entry, idx) =>
    entry.entryType === 'text' ? idx : lastIdx, -1);

  const flushActivities = () => {
    if (activityGroup.length > 0) {
      const isLastGroup = timeline[timeline.length - 1]?.entryType === 'activity';
      rendered.push(
        <div key={`activities-${rendered.length}`} className="activity-feed">
          {activityGroup.map((activity, i) => (
            <ActivityItemView
              key={activity.id}
              activity={activity}
              isLast={isLastGroup && i === activityGroup.length - 1}
              isGenerating={isGenerating}
            />
          ))}
        </div>
      );
      activityGroup = [];
    }
  };

  for (let i = 0; i < timeline.length; i++) {
    const entry = timeline[i];
    if (entry.entryType === 'activity') {
      activityGroup.push(entry);
    } else if (entry.entryType === 'text') {
      flushActivities();
      // Apply streaming cursor to the last text block when streaming
      const isLastTextBlock = i === lastTextIndex && isStreaming;
      rendered.push(
        <TextBlockView
          key={entry.id}
          content={entry.content}
          isStreaming={isLastTextBlock}
        />
      );
    }
  }
  flushActivities();

  return <>{rendered}</>;
}

// Branch Navigator Component
function BranchNavigator({ messageId, siblings, onSwitch }: {
  messageId: string;
  siblings: Message[];
  onSwitch: (id: string) => void;
}) {
  if (siblings.length <= 1) return null;

  const currentIndex = siblings.findIndex(s => s.id === messageId);

  return (
    <div className="branch-nav">
      <button
        className="branch-btn"
        disabled={currentIndex <= 0}
        onClick={() => onSwitch(siblings[currentIndex - 1].id)}
      >
        <ChevronLeft size={14} />
      </button>
      <span className="branch-count">{currentIndex + 1}/{siblings.length}</span>
      <button
        className="branch-btn"
        disabled={currentIndex >= siblings.length - 1}
        onClick={() => onSwitch(siblings[currentIndex + 1].id)}
      >
        <ChevronRight size={14} />
      </button>
    </div>
  );
}

// Message Actions Component
function MessageActions({ msg, onCopy, onRegenerate, onEdit, isGenerating }: {
  msg: Message;
  onCopy: () => void;
  onRegenerate?: () => void;
  onEdit?: () => void;
  isGenerating: boolean;
}) {
  const [copied, setCopied] = useState(false);

  const handleCopy = () => {
    onCopy();
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  return (
    <div className="message-actions">
      <button className="action-btn" onClick={handleCopy} title="Kopiraj">
        {copied ? <Check size={14} /> : <Copy size={14} />}
      </button>
      {msg.role === 'assistant' && onRegenerate && (
        <button
          className="action-btn"
          onClick={onRegenerate}
          disabled={isGenerating}
          title="Regeneriši od ovog mjesta"
        >
          <RefreshCw size={14} />
        </button>
      )}
      {msg.role === 'user' && onEdit && (
        <button
          className="action-btn"
          onClick={onEdit}
          disabled={isGenerating}
          title="Uredi"
        >
          <Pencil size={14} />
        </button>
      )}
    </div>
  );
}

// Context management
const MAX_CONTEXT_TOKENS = 200000;
const COMPACTION_THRESHOLD = 100000; // Trigger compaction at 50% to be safe
const MAX_ATTACHMENT_CHARS = 50000; // ~15k tokens max per attachment

// Estimate tokens (conservative: ~3 chars per token)
function estimateTokens(text: string): number {
  return Math.ceil(text.length / 3);
}

function estimateMessageTokens(msg: Anthropic.MessageParam): number {
  if (typeof msg.content === 'string') {
    return estimateTokens(msg.content);
  }
  let total = 0;
  for (const block of msg.content) {
    if (block.type === 'text') {
      total += estimateTokens(block.text);
    } else if (block.type === 'image') {
      // Images can be 1500-5000+ tokens depending on size/resolution
      total += 3000;
    } else if (block.type === 'tool_result') {
      // Tool results can contain images
      total += 2000;
    }
  }
  return total;
}

// Compaction summary prompt
const COMPACTION_PROMPT = `You are summarizing a conversation to allow continuation in a new context window.

Create a concise summary that preserves:
1. **Task Overview** - What the user wanted to accomplish
2. **Current State** - What's been completed, Excel changes made, key outputs
3. **Important Context** - User preferences, constraints, decisions made
4. **Next Steps** - Any pending actions or follow-ups mentioned

Be concise but preserve essential details. Write in the same language as the conversation.
Wrap your summary in <summary></summary> tags.`;

// Bosnian tool names for display
const TOOL_NAMES_BS: Record<string, string> = {
  'execute_excel_code': 'Izvršavanje koda',
  'get_workbook_context': 'Čitanje konteksta',
  'read_range': 'Čitanje podataka',
  'get_table_data': 'Čitanje tabele',
  'write_range': 'Upisivanje podataka',
  'set_formula': 'Postavljanje formule',
  'create_table': 'Kreiranje tabele',
  'sort_range': 'Sortiranje podataka',
  'filter_table': 'Filtriranje tabele',
  'clear_filters': 'Brisanje filtera',
  'format_range': 'Formatiranje',
  'create_chart': 'Kreiranje grafikona',
  'add_worksheet': 'Dodavanje lista',
  'autofit_columns': 'Prilagođavanje kolona',
  'analyze_formulas': 'Analiza formula',
  'fix_formula': 'Ispravljanje formule',
  'suggest_formula': 'Prijedlog formule',
  'list_charts': 'Lista grafikona',
};

function getToolDisplayName(toolName: string, input?: Record<string, unknown>): string {
  const baseName = TOOL_NAMES_BS[toolName] || toolName.replace(/_/g, ' ');

  // Add context based on input
  if (input?.address) return `${baseName}: ${input.address}`;
  if (input?.tableName) return `${baseName}: ${input.tableName}`;
  if (input?.chartType) return `${baseName}: ${input.chartType}`;
  if (input?.sheetName) return `${baseName}: ${input.sheetName}`;

  return baseName;
}

// System prompt
const SYSTEM_PROMPT_BASE = `You are an expert Excel AI assistant. Be decisive and agentic.

## AGENTIC APPROACH
You receive minimal context (just sheet/table names). Use tools to explore:
1. If you need table structure → get_table_data (reads headers + few rows)
2. If you need cell values → read_range (only what you need)
3. For operations (format, chart, formula) → execute directly, no reading needed

NEVER read data unless analysis requires it. Formatting, charts, formulas work with addresses.

## CODE RULES
Code runs in async function with: context, Excel, console, await.
Pattern: get range → load props → await context.sync() → read/modify.
Use getRange("A1:B10") not getRange("A1", "B10").

## EFFICIENCY
- Format table? Just format the range address
- Create chart? Use data range address
- Add formula? Set it directly
- Only read when: analyzing data, lookups, user asks to see values

## BEHAVIOR
- Execute immediately
- Use Excel formulas over manual calculation
- Write brief summary before each tool
- Respond in user's language
- End with **Sažetak** and **Sljedeći koraci**`;

// ============================================
// MAIN APP
// ============================================
// Attachment Preview Component
function AttachmentPreview({ attachment, onRemove }: { attachment: Attachment; onRemove: () => void }) {
  const getIcon = () => {
    switch (attachment.type) {
      case 'image': return <Image size={14} />;
      case 'excel': return <FileSpreadsheet size={14} />;
      case 'pdf': return <FileText size={14} />;
      default: return <File size={14} />;
    }
  };

  return (
    <div className="attachment-chip">
      {attachment.type === 'image' && attachment.data ? (
        <img src={`data:${attachment.mimeType};base64,${attachment.data}`} alt={attachment.name} className="attachment-thumb" />
      ) : (
        getIcon()
      )}
      <span className="attachment-name">{attachment.name}</span>
      <button className="attachment-remove" onClick={onRemove}>
        <X size={12} />
      </button>
    </div>
  );
}

// Message Attachments Display
function MessageAttachments({ attachments }: { attachments: Attachment[] }) {
  if (!attachments || attachments.length === 0) return null;

  return (
    <div className="message-attachments">
      {attachments.map(att => (
        <div key={att.id} className="message-attachment">
          {att.type === 'image' ? (
            <img src={`data:${att.mimeType};base64,${att.data}`} alt={att.name} className="message-image" />
          ) : (
            <div className="message-file">
              {att.type === 'excel' ? <FileSpreadsheet size={16} /> : att.type === 'pdf' ? <FileText size={16} /> : <File size={16} />}
              <span>{att.name}</span>
            </div>
          )}
        </div>
      ))}
    </div>
  );
}

// Model pricing (USD per 1M tokens) - 2025 prices
const MODEL_PRICING: Record<string, { input: number; output: number }> = {
  'claude-opus-4-5-20251101': { input: 15, output: 75 },
  'claude-sonnet-4-5-20250929': { input: 3, output: 15 },
  'claude-haiku-4-5-20251022': { input: 1, output: 5 },
  'claude-3-5-haiku-20241022': { input: 1, output: 5 },
};
const USD_TO_KM = 1.8; // Bosnian Convertible Mark exchange rate

// Calculate cost in KM for a specific API call
function calculateCallCostKM(modelId: string, inputTokens: number, outputTokens: number): number {
  const pricing = MODEL_PRICING[modelId] || MODEL_PRICING['claude-sonnet-4-5-20250929'];
  const inputCostUSD = (inputTokens / 1000000) * pricing.input;
  const outputCostUSD = (outputTokens / 1000000) * pricing.output;
  return (inputCostUSD + outputCostUSD) * USD_TO_KM;
}

// Cost indicator component - shows actual cost from API responses
function CostIndicator({ totalCostKM, inputTokens, outputTokens }: {
  totalCostKM: number;
  inputTokens: number;
  outputTokens: number;
}) {
  return (
    <div
      className="cost-indicator"
      title={`Cijena chata: ${totalCostKM.toFixed(3)} KM\nUkupno ulaz: ${inputTokens.toLocaleString()} tokena\nUkupno izlaz: ${outputTokens.toLocaleString()} tokena`}
    >
      <span className="cost-display">
        {totalCostKM.toFixed(3)} KM
      </span>
    </div>
  );
}

// Track uploaded Excel files for SheetsBar
interface UploadedExcelFile {
  name: string;
  sheets: string[];
}

export function App() {
  const [input, setInput] = useState('');
  const [showModelMenu, setShowModelMenu] = useState(false);
  const [showModeMenu, setShowModeMenu] = useState(false);
  const [showThinkingMenu, setShowThinkingMenu] = useState(false);
  const [thinkingMode, setThinkingMode] = useState<ThinkingMode>('srednje');
  const [attachments, setAttachments] = useState<Attachment[]>([]);
  const [isCompacting, setIsCompacting] = useState(false);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [historySearch, setHistorySearch] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [uploadedExcelFiles, setUploadedExcelFiles] = useState<UploadedExcelFile[]>([]);
  const [currentSelection, setCurrentSelection] = useState('A1');
  const [selectionSize, setSelectionSize] = useState('1×1');
  const abortControllerRef = useRef<AbortController | null>(null);
  const messagesEndRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  const {
    activePath,
    isGenerating,
    setIsGenerating,
    addMessage,
    updateMessage,
    addTimelineEntry,
    updateTimelineActivity,
    appendToTextBlock,
    removeTimelineEntry,
    getVisibleMessages,
    getSiblings,
    switchToBranch,
    regenerateAssistantMessage,
    clearMessages,
    createNewConversation,
    switchConversation,
    deleteConversation,
    getConversationList,
    currentConversationId,
    togglePin,
    searchConversations,
    updateConversationCosts,
    getCurrentCosts,
  } = useChatStore();

  // Get costs from store for current conversation
  const { inputTokens, outputTokens, totalCostKM } = getCurrentCosts();

  const { apiKey, selectedModel, setSelectedModel, setSidebarOpen, sidebarOpen, theme, toggleTheme } = useSettingsStore();
  const { mode, setMode } = useModeStore();
  const [editingMessageId, setEditingMessageId] = useState<string | null>(null);
  const [originalInput, setOriginalInput] = useState<string>('');
  const [originalAttachments, setOriginalAttachments] = useState<Attachment[]>([]);

  const messages = getVisibleMessages();

  // Only auto-scroll when a new message is added
  const prevPathLengthRef = useRef(activePath.length);
  useEffect(() => {
    if (activePath.length > prevPathLengthRef.current) {
      messagesEndRef.current?.scrollIntoView({ behavior: 'smooth' });
    }
    prevPathLengthRef.current = activePath.length;
  }, [activePath.length]);

  // Auto-resize textarea
  useEffect(() => {
    if (textareaRef.current) {
      textareaRef.current.style.height = 'auto';
      textareaRef.current.style.height = Math.min(textareaRef.current.scrollHeight, 200) + 'px';
    }
  }, [input]);

  // File handling
  const processFile = useCallback(async (file: File): Promise<Attachment | null> => {
    const id = crypto.randomUUID();
    const name = file.name;
    const mimeType = file.type;

    // Image files
    if (mimeType.startsWith('image/')) {
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onload = () => {
          const base64 = (reader.result as string).split(',')[1];
          resolve({ id, type: 'image', name, mimeType, data: base64 });
        };
        reader.readAsDataURL(file);
      });
    }

    // Text files
    if (mimeType === 'text/plain' || name.endsWith('.txt') || name.endsWith('.csv') || name.endsWith('.json')) {
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onload = () => {
          let text = reader.result as string;
          // Truncate if too large
          if (text.length > MAX_ATTACHMENT_CHARS) {
            text = text.slice(0, MAX_ATTACHMENT_CHARS) + '\n\n[... skraćeno zbog veličine ...]';
          }
          resolve({ id, type: 'text', name, mimeType: mimeType || 'text/plain', data: text, preview: text.slice(0, 200) });
        };
        reader.readAsText(file);
      });
    }

    // Excel files - import into current workbook (not sent to API)
    if (mimeType.includes('spreadsheet') || name.endsWith('.xlsx') || name.endsWith('.xls')) {
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onerror = () => {
          resolve({
            id,
            type: 'excel',
            name,
            mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            data: `[Greška pri čitanju fajla: ${name}]`,
            preview: `Excel: ${name} (greška)`
          });
        };
        reader.onload = () => {
          const importExcel = async () => {
            try {
              const data = new Uint8Array(reader.result as ArrayBuffer);
              const workbook = XLSX.read(data, { type: 'array' });
              const sheetNames = workbook.SheetNames;

              // Track actual sheet names created (may differ from original due to renaming)
              const createdSheetNames: string[] = [];

              // Import sheets into current Excel workbook via Office.js
              await Excel.run(async (context) => {
                const currentWorkbook = context.workbook;
                const existingSheets = currentWorkbook.worksheets;
                existingSheets.load('items/name');
                await context.sync();

                const existingNames = existingSheets.items.map(s => s.name.toLowerCase());

                for (const sheetName of sheetNames) {
                  const sheet = workbook.Sheets[sheetName];
                  const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 }) as unknown[][];

                  if (jsonData.length === 0) continue;

                  // Create unique sheet name (max 31 chars for Excel)
                  let baseName = sheetName.slice(0, 28);
                  let newSheetName = baseName;
                  let counter = 1;
                  while (existingNames.includes(newSheetName.toLowerCase())) {
                    newSheetName = `${baseName}_${counter++}`;
                  }
                  existingNames.push(newSheetName.toLowerCase());
                  createdSheetNames.push(newSheetName); // Track actual name

                  const newSheet = currentWorkbook.worksheets.add(newSheetName);

                  // Write data to the new sheet
                  const numRows = jsonData.length;
                  const numCols = Math.max(...jsonData.map(row => (row as unknown[]).length), 1);

                  // Pad rows to have equal columns and handle null/undefined
                  const paddedData = jsonData.map(row => {
                    const r = (row as unknown[]).map(cell => cell ?? '');
                    while (r.length < numCols) r.push('');
                    return r;
                  });

                  if (numRows > 0 && numCols > 0) {
                    const range = newSheet.getRangeByIndexes(0, 0, numRows, numCols);
                    range.values = paddedData;
                  }
                }
                await context.sync();
              });

              // Track uploaded Excel file with ACTUAL created sheet names
              setUploadedExcelFiles(prev => {
                // Don't add duplicates
                if (prev.some(f => f.name === name)) return prev;
                return [...prev, { name, sheets: createdSheetNames }];
              });

              resolve({
                id,
                type: 'excel',
                name,
                mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                data: `[Excel fajl "${name}" uvezen u radnu knjigu. Novi listovi: ${createdSheetNames.join(', ')}. Koristi Excel alate za rad s podacima.]`,
                preview: `Uvezeno: ${name} (${createdSheetNames.length} listova)`
              });
            } catch (err) {
              console.error('Failed to import Excel file:', err);
              resolve({
                id,
                type: 'excel',
                name,
                mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                data: `[Greška pri uvozu: ${err instanceof Error ? err.message : 'Unknown error'}]`,
                preview: `Excel: ${name} (greška)`
              });
            }
          };
          importExcel();
        };
        reader.readAsArrayBuffer(file);
      });
    }

    // PDF files - just note them for now
    if (mimeType === 'application/pdf' || name.endsWith('.pdf')) {
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onload = () => {
          const base64 = (reader.result as string).split(',')[1];
          resolve({ id, type: 'pdf', name, mimeType, data: base64, preview: `PDF: ${name}` });
        };
        reader.readAsDataURL(file);
      });
    }

    return null;
  }, []);

  const handleFileSelect = useCallback(async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files) return;

    for (const file of Array.from(files)) {
      const attachment = await processFile(file);
      if (attachment) {
        setAttachments(prev => [...prev, attachment]);
      }
    }
    // Reset input
    if (fileInputRef.current) fileInputRef.current.value = '';
  }, [processFile]);

  const handlePaste = useCallback(async (e: React.ClipboardEvent) => {
    const items = e.clipboardData.items;
    for (const item of Array.from(items)) {
      if (item.type.startsWith('image/')) {
        e.preventDefault();
        const file = item.getAsFile();
        if (file) {
          const attachment = await processFile(file);
          if (attachment) {
            setAttachments(prev => [...prev, attachment]);
          }
        }
      }
    }
  }, [processFile]);

  // Drag counter to handle nested elements
  const dragCounterRef = useRef(0);

  const handleDrop = useCallback(async (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    dragCounterRef.current = 0;
    setIsDragging(false);

    const files = e.dataTransfer.files;
    if (!files || files.length === 0) return;

    const newAttachments: Attachment[] = [];
    for (const file of Array.from(files)) {
      const attachment = await processFile(file);
      if (attachment) {
        newAttachments.push(attachment);
      }
    }

    if (newAttachments.length > 0) {
      setAttachments(prev => [...prev, ...newAttachments]);
    }
  }, [processFile]);

  const handleDragOver = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    e.dataTransfer.dropEffect = 'copy';
  }, []);

  const handleDragEnter = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    dragCounterRef.current++;
    if (e.dataTransfer.types.includes('Files')) {
      setIsDragging(true);
    }
  }, []);

  const handleDragLeave = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    dragCounterRef.current--;
    if (dragCounterRef.current === 0) {
      setIsDragging(false);
    }
  }, []);

  // Remove uploaded Excel file and delete its sheets from workbook
  const handleRemoveFile = useCallback(async (fileName: string) => {
    const file = uploadedExcelFiles.find(f => f.name === fileName);
    if (!file) return;

    try {
      await Excel.run(async (context) => {
        const worksheets = context.workbook.worksheets;
        worksheets.load('items/name');
        await context.sync();

        // Delete each sheet that was imported from this file
        for (const sheetName of file.sheets) {
          try {
            const sheet = worksheets.getItemOrNullObject(sheetName);
            sheet.load('isNullObject');
            await context.sync();
            if (!sheet.isNullObject) {
              sheet.delete();
            }
          } catch (err) {
            console.warn(`Could not delete sheet ${sheetName}:`, err);
          }
        }
        await context.sync();
      });
    } catch (err) {
      console.error('Failed to remove file sheets:', err);
    }

    // Remove from tracked files
    setUploadedExcelFiles(prev => prev.filter(f => f.name !== fileName));
  }, [uploadedExcelFiles]);

  const removeAttachment = useCallback((id: string) => {
    // Find the attachment to check if it's an Excel file
    const attachment = attachments.find(a => a.id === id);
    if (attachment && attachment.type === 'excel') {
      // Also remove the file from workbook
      handleRemoveFile(attachment.name);
    }
    setAttachments(prev => prev.filter(a => a.id !== id));
  }, [attachments, handleRemoveFile]);

  // Thinking budgets - these come OUT of max_tokens (64k total)
  // So budget of 16k leaves 48k for actual output
  const getThinkingConfig = () => {
    if (thinkingMode === 'visoko') {
      return { type: 'enabled' as const, budget_tokens: 16000 }; // Leaves 48k for output
    }
    if (thinkingMode === 'srednje') {
      return { type: 'enabled' as const, budget_tokens: 8000 }; // Leaves 56k for output
    }
    // 'nisko' - minimal thinking
    return { type: 'enabled' as const, budget_tokens: 1024 }; // Minimum, leaves ~63k for output
  };

  // Core send function that can be reused for new messages and regeneration
  const sendMessage = useCallback(async (userContent: string, parentId: string | null, existingAssistantId?: string, messageAttachments?: Attachment[]) => {
    if (!apiKey) {
      setSidebarOpen(true);
      return;
    }

    setIsGenerating(true);

    // If no existing assistant ID, create user message first
    if (!existingAssistantId) {
      const userMessage: Message = {
        id: crypto.randomUUID(),
        parentId,
        role: 'user',
        content: userContent,
        timestamp: Date.now(),
        attachments: messageAttachments,
      };
      addMessage(userMessage);
      parentId = userMessage.id;
    }

    const assistantId = existingAssistantId || crypto.randomUUID();
    if (!existingAssistantId) {
      addMessage({
        id: assistantId,
        parentId,
        role: 'assistant',
        content: '',
        timestamp: Date.now(),
        status: 'streaming',
        timeline: [],
      });
    }

    try {
      let workbookContext = '';
      try {
        const ctx = await extractWorkbookContext();
        workbookContext = formatWorkbookContext(ctx);
      } catch {
        workbookContext = '(Excel context unavailable)';
      }

      const client = new Anthropic({ apiKey, dangerouslyAllowBrowser: true });
      const modelConfig = MODELS[selectedModel];
      const useTools = mode === 'agentic';
      const thinkingConfig = modelConfig.supportsThinking ? getThinkingConfig() : null;

      // Build conversation history from visible messages
      const visibleMsgs = getVisibleMessages();
      const conversationHistory: Anthropic.MessageParam[] = visibleMsgs
        .filter((m: Message) => m.id !== assistantId)
        .filter((m: Message) => {
          if (m.role === 'user') return m.content.trim() || m.attachments?.length;
          return m.timeline?.some(e => e.entryType === 'text');
        })
        .map((m: Message) => {
          if (m.role === 'user') {
            // Build content array for user messages with attachments
            const contentParts: Anthropic.ContentBlockParam[] = [];

            // Add attachments first (filter out empty images)
            if (m.attachments) {
              for (const att of m.attachments) {
                if (att.type === 'image') {
                  // Only add image if data is not empty
                  if (att.data && att.data.trim()) {
                    contentParts.push({
                      type: 'image',
                      source: { type: 'base64', media_type: att.mimeType as 'image/jpeg' | 'image/png' | 'image/gif' | 'image/webp', data: att.data }
                    });
                  }
                } else {
                  // Text/Excel/PDF - include as text (only if has data)
                  if (att.data) {
                    contentParts.push({
                      type: 'text',
                      text: `[Attached file: ${att.name}]\n${att.data}`
                    });
                  }
                }
              }
            }

            // Add text content
            if (m.content.trim()) {
              contentParts.push({ type: 'text', text: m.content });
            }

            return { role: 'user' as const, content: contentParts.length === 1 && contentParts[0].type === 'text' ? m.content : contentParts };
          }
          const textContent = m.timeline
            ?.filter(e => e.entryType === 'text')
            .map(e => (e as { content: string }).content)
            .join('\n') || '';
          return { role: 'assistant' as const, content: textContent };
        })
        .filter(m => {
          if (typeof m.content === 'string') return m.content.trim();
          return (m.content as Anthropic.ContentBlockParam[]).length > 0;
        });

      // For regeneration, we already have the user message in history
      // For new messages, add the user content with attachments
      if (!existingAssistantId && messageAttachments?.length) {
        const contentParts: Anthropic.ContentBlockParam[] = [];
        for (const att of messageAttachments) {
          if (att.type === 'image') {
            // Only add image if data is not empty
            if (att.data && att.data.trim()) {
              contentParts.push({
                type: 'image',
                source: { type: 'base64', media_type: att.mimeType as 'image/jpeg' | 'image/png' | 'image/gif' | 'image/webp', data: att.data }
              });
            }
          } else if (att.data) {
            contentParts.push({ type: 'text', text: `[Attached file: ${att.name}]\n${att.data}` });
          }
        }
        if (userContent) {
          contentParts.push({ type: 'text', text: userContent });
        }
        // Only push if we have content
        if (contentParts.length > 0) {
          conversationHistory.push({ role: 'user', content: contentParts });
        }
      } else if (!existingAssistantId) {
        conversationHistory.push({ role: 'user', content: userContent });
      }

      const systemPrompt = `${SYSTEM_PROMPT_BASE}\n\n## Current Workbook\n${workbookContext}`;
      const systemTokens = estimateTokens(systemPrompt);

      // Estimate total tokens for compaction decision (not for cost)
      let estimatedTokens = systemTokens;
      for (const msg of conversationHistory) {
        estimatedTokens += estimateMessageTokens(msg);
      }

      // Compact context if approaching limit
      if (estimatedTokens > COMPACTION_THRESHOLD && conversationHistory.length > 2) {
        setIsCompacting(true);
        const compactActivityId = crypto.randomUUID();
        addTimelineEntry(assistantId, {
          id: compactActivityId,
          entryType: 'activity',
          type: 'tool',
          title: 'Kompaktiranje konteksta...',
          status: 'running',
          collapsible: true,
        });

        try {
          // Use Haiku for fast, cheap summarization
          const compactionModel = 'claude-3-5-haiku-20241022';
          const summaryResponse = await client.messages.create({
            model: compactionModel,
            max_tokens: 4096,
            messages: [
              ...conversationHistory,
              { role: 'user', content: COMPACTION_PROMPT }
            ],
          });

          // Track cost of compaction call
          if (summaryResponse.usage) {
            const compactCost = calculateCallCostKM(compactionModel, summaryResponse.usage.input_tokens, summaryResponse.usage.output_tokens);
            updateConversationCosts(summaryResponse.usage.input_tokens, summaryResponse.usage.output_tokens, compactCost);
          }

          const summaryText = summaryResponse.content
            .filter(b => b.type === 'text')
            .map(b => (b as { type: 'text'; text: string }).text)
            .join('');

          // Extract summary from tags
          const summaryMatch = summaryText.match(/<summary>([\s\S]*?)<\/summary>/);
          const summary = summaryMatch ? summaryMatch[1].trim() : summaryText;

          // Replace conversation history with summary
          conversationHistory.length = 0;
          conversationHistory.push({
            role: 'user',
            content: `[Previous conversation summary]\n${summary}\n\n[Continuing conversation]\n${userContent}`
          });

          updateTimelineActivity(assistantId, compactActivityId, {
            title: 'Kontekst kompaktiran',
            status: 'completed',
            details: `Sažetak: ${summary.slice(0, 200)}...`,
          });
        } catch (err) {
          console.error('Compaction failed:', err);
          updateTimelineActivity(assistantId, compactActivityId, {
            title: 'Kompaktiranje neuspjelo',
            status: 'error',
          });
          // Fall back to simple truncation
          const truncatedHistory: Anthropic.MessageParam[] = [];
          let truncatedTokens = systemTokens;
          for (let i = conversationHistory.length - 1; i >= 0; i--) {
            const msgTokens = estimateMessageTokens(conversationHistory[i]);
            if (truncatedTokens + msgTokens > MAX_CONTEXT_TOKENS) break;
            truncatedTokens += msgTokens;
            truncatedHistory.unshift(conversationHistory[i]);
          }
          conversationHistory.length = 0;
          conversationHistory.push(...truncatedHistory);
        } finally {
          setIsCompacting(false);
        }
      }

      abortControllerRef.current = new AbortController();

      let continueLoop = true;
      let loopCount = 0;

      while (continueLoop && loopCount < 10) {
        loopCount++;
        if (abortControllerRef.current?.signal.aborted) break;

        let currentThinkingId: string | null = null;
        let currentTextBlockId: string | null = null;
        let thinkingContent = '';
        let lastTextContent = ''; // Track last text content to associate with tool calls
        let lastTextBlockId: string | null = null; // Track the text block ID to remove if used for tool summary
        const pendingToolCalls: Array<{ id: string; activityId: string; name: string; reasoning?: string }> = [];

        // Always use maximum output tokens (64k for Opus 4.5)
        const maxTokens = 64000;

        const stream = client.messages.stream({
          model: modelConfig.id,
          max_tokens: maxTokens,
          system: systemPrompt,
          messages: conversationHistory,
          ...(useTools && { tools: toolDefinitions }),
          ...(thinkingConfig && { thinking: thinkingConfig }),
        });

        for await (const event of stream) {
          if (abortControllerRef.current?.signal.aborted) break;

          if (event.type === 'content_block_start') {
            const block = event.content_block;
            if (block.type === 'thinking') {
              currentThinkingId = crypto.randomUUID();
              thinkingContent = '';
              addTimelineEntry(assistantId, {
                id: currentThinkingId,
                entryType: 'activity',
                type: 'thinking',
                title: 'Razmišljam...',
                status: 'running',
                collapsible: true,
              });
            } else if (block.type === 'text') {
              currentTextBlockId = crypto.randomUUID();
              lastTextBlockId = currentTextBlockId; // Track for removal if used as tool summary
              addTimelineEntry(assistantId, {
                id: currentTextBlockId,
                entryType: 'text',
                type: 'text',
                content: '',
              });
            } else if (block.type === 'tool_use') {
              const toolBlock = block as { type: 'tool_use'; id: string; name: string };
              const activityId = crypto.randomUUID();
              // Use last text content as reasoning summary if available
              const reasoning = lastTextContent.trim();
              const reasoningSummary = reasoning
                ? reasoning.split('\n')[0].slice(0, 100) + (reasoning.length > 100 ? '...' : '')
                : 'Pripremam...';

              // Remove the text block since we're using it as tool summary (avoid duplicate)
              if (lastTextBlockId && reasoning) {
                removeTimelineEntry(assistantId, lastTextBlockId);
              }

              addTimelineEntry(assistantId, {
                id: activityId,
                entryType: 'activity',
                type: 'tool',
                title: reasoningSummary,
                status: 'running',
                collapsible: true,
              });
              pendingToolCalls.push({ id: toolBlock.id, activityId, name: toolBlock.name, reasoning });
              lastTextContent = ''; // Reset after associating with tool call
              lastTextBlockId = null; // Reset
            }
          } else if (event.type === 'content_block_delta') {
            const delta = event.delta;
            if ('thinking' in delta) {
              thinkingContent += delta.thinking;
              if (currentThinkingId) {
                const lines = thinkingContent.split('\n').filter(l => l.trim());
                const summary = lines[0]?.slice(0, 60) || 'Analiziram...';
                updateTimelineActivity(assistantId, currentThinkingId, {
                  title: summary + (summary.length >= 60 ? '...' : ''),
                  details: thinkingContent,
                });
              }
            } else if ('text' in delta && currentTextBlockId) {
              appendToTextBlock(assistantId, currentTextBlockId, delta.text);
              lastTextContent += delta.text; // Track for tool call reasoning
            }
          } else if (event.type === 'content_block_stop') {
            if (currentThinkingId && thinkingContent) {
              const lines = thinkingContent.split('\n').filter(l => l.trim() && l.length > 10);
              const summary = lines[0]?.slice(0, 80) || 'Analizirao zahtjev';
              updateTimelineActivity(assistantId, currentThinkingId, {
                title: summary,
                status: 'completed',
                details: thinkingContent,
              });
              currentThinkingId = null;
            }
            if (currentTextBlockId) {
              currentTextBlockId = null;
            }
          }
        }

        const finalMessage = await stream.finalMessage();

        // Track actual token usage from API response
        // Track actual cost from API response using the model that was used
        if (finalMessage.usage) {
          const callCost = calculateCallCostKM(modelConfig.id, finalMessage.usage.input_tokens, finalMessage.usage.output_tokens);
          updateConversationCosts(finalMessage.usage.input_tokens, finalMessage.usage.output_tokens, callCost);
        }

        let hasToolUse = false;
        const toolResults: Anthropic.ToolResultBlockParam[] = [];

        for (const block of finalMessage.content) {
          if (block.type === 'tool_use') {
            hasToolUse = true;
            const toolInput = block.input as Record<string, unknown>;
            const pending = pendingToolCalls.find(t => t.id === block.id);
            const activityId = pending?.activityId || crypto.randomUUID();

            // Priority: 1) AI's reasoning text, 2) nice Bosnian tool name
            const aiReasoning = pending?.reasoning?.split('\n')[0]?.slice(0, 100);
            const niceToolName = getToolDisplayName(block.name, toolInput);
            const actionDesc = aiReasoning || niceToolName;

            updateTimelineActivity(assistantId, activityId, {
              title: actionDesc,
              status: 'running',
              details: JSON.stringify(toolInput, null, 2),
            });

            try {
              const result = await executeTool(block.name, toolInput);
              // Use AI reasoning as summary, fallback to nice Bosnian name
              const summary = aiReasoning || niceToolName;

              updateTimelineActivity(assistantId, activityId, {
                title: summary,
                status: 'completed',
                details: JSON.stringify(toolInput, null, 2) + '\n\n→ ' + JSON.stringify(result, null, 2).slice(0, 300),
              });

              // Truncate large results to save context
              const resultStr = JSON.stringify(result);
              const truncated = resultStr.length > 2000 ? resultStr.slice(0, 2000) + '...[truncated]' : resultStr;
              toolResults.push({ type: 'tool_result', tool_use_id: block.id, content: truncated });
            } catch (err) {
              const errorMsg = err instanceof Error ? err.message : 'Error';
              updateTimelineActivity(assistantId, activityId, { title: `Greška: ${niceToolName}`, status: 'error', details: errorMsg });
              toolResults.push({ type: 'tool_result', tool_use_id: block.id, content: `Error: ${errorMsg}`, is_error: true });
            }
          }
        }

        if (hasToolUse && toolResults.length > 0) {
          conversationHistory.push({ role: 'assistant', content: finalMessage.content });
          conversationHistory.push({ role: 'user', content: toolResults });
        } else {
          continueLoop = false;
        }

        if (finalMessage.stop_reason === 'end_turn' && !hasToolUse) {
          continueLoop = false;
        }
      }

      updateMessage(assistantId, { status: 'complete' });
    } catch (error: unknown) {
      // Don't show error if user cancelled the request
      const isAborted = error instanceof Error && (
        error.name === 'AbortError' ||
        error.message.includes('aborted') ||
        error.message.includes('cancelled') ||
        abortControllerRef.current?.signal.aborted
      );

      if (!isAborted) {
        console.error('API Error:', error);
        addTimelineEntry(assistantId, {
          id: crypto.randomUUID(),
          entryType: 'text',
          type: 'text',
          content: `Greška: ${error instanceof Error ? error.message : 'Nepoznata greška'}`,
        });
        updateMessage(assistantId, { status: 'error' });
      } else {
        // User cancelled - just mark as complete with what we have
        updateMessage(assistantId, { status: 'complete' });
      }
    } finally {
      setIsGenerating(false);
      abortControllerRef.current = null;
    }
  }, [apiKey, selectedModel, mode, thinkingMode, addMessage, updateMessage, addTimelineEntry, updateTimelineActivity, appendToTextBlock, setIsGenerating, setSidebarOpen, getVisibleMessages]);

  const handleSend = useCallback(async () => {
    if (!input.trim() && attachments.length === 0) return;
    const lastMessage = messages[messages.length - 1];
    const parentId = lastMessage?.id || null;
    const currentInput = input.trim();
    const currentAttachments = [...attachments];
    setInput('');
    setAttachments([]);
    await sendMessage(currentInput, parentId, undefined, currentAttachments.length > 0 ? currentAttachments : undefined);
  }, [input, attachments, messages, sendMessage]);

  const handleRegenerate = useCallback(async (messageId: string) => {
    const newAssistantId = regenerateAssistantMessage(messageId);
    // Find the user message that preceded this assistant message
    const msgIndex = messages.findIndex(m => m.id === messageId);
    if (msgIndex > 0) {
      const userMsg = messages[msgIndex - 1];
      if (userMsg.role === 'user') {
        await sendMessage(userMsg.content, userMsg.id, newAssistantId);
      }
    }
  }, [messages, regenerateAssistantMessage, sendMessage]);

  // When clicking edit, store original state and populate input (don't switch branch yet)
  const handleEditStart = useCallback((msg: Message) => {
    // Store original state so user can cancel
    setOriginalInput(input);
    setOriginalAttachments([...attachments]);
    setEditingMessageId(msg.id);

    // Populate input with the message content
    setInput(msg.content);

    // Restore attachments if any
    if (msg.attachments && msg.attachments.length > 0) {
      setAttachments([...msg.attachments]);
    } else {
      setAttachments([]);
    }
  }, [input, attachments]);

  // Cancel editing - restore original state
  const handleEditCancel = useCallback(() => {
    setInput(originalInput);
    setAttachments(originalAttachments);
    setEditingMessageId(null);
    setOriginalInput('');
    setOriginalAttachments([]);
  }, [originalInput, originalAttachments]);

  // Confirm edit - create new branch with edited message
  const handleEditConfirm = useCallback(async () => {
    if (!editingMessageId) return;

    const msg = messages.find(m => m.id === editingMessageId);
    if (!msg) return;

    // Find parent of the message being edited
    const msgIndex = messages.findIndex(m => m.id === editingMessageId);
    const parentMsg = msgIndex > 0 ? messages[msgIndex - 1] : null;

    // Switch to parent branch (this truncates after the parent)
    if (parentMsg) {
      switchToBranch(parentMsg.id);
    } else {
      clearMessages();
    }

    // Clear editing state
    setEditingMessageId(null);
    setOriginalInput('');
    setOriginalAttachments([]);

    // Send the edited message
    const currentInput = input.trim();
    const currentAttachments = [...attachments];
    setInput('');
    setAttachments([]);
    await sendMessage(currentInput, parentMsg?.id || null, undefined, currentAttachments.length > 0 ? currentAttachments : undefined);
  }, [editingMessageId, messages, input, attachments, switchToBranch, clearMessages, sendMessage]);

  // Rollback to before this assistant message (go to the preceding user message)
  const handleRollback = useCallback((msg: Message) => {
    // Find the index of this assistant message
    const msgIndex = messages.findIndex(m => m.id === msg.id);
    if (msgIndex < 0) return;

    // Get the user message that preceded this assistant message
    // The parent is the message before this one in the conversation
    const parentMsg = msgIndex > 0 ? messages[msgIndex - 1] : null;

    if (parentMsg && parentMsg.role === 'user') {
      // Switch to the parent of the user message (grand-parent of assistant)
      const grandParentIndex = msgIndex - 2;
      if (grandParentIndex >= 0) {
        switchToBranch(messages[grandParentIndex].id);
      } else {
        // The user message was the first, clear all
        clearMessages();
      }
    } else if (parentMsg) {
      // Parent is not a user message (shouldn't happen normally)
      switchToBranch(parentMsg.id);
    }
  }, [messages, switchToBranch, clearMessages]);

  const handleCopy = (msg: Message) => {
    let textToCopy = msg.content;
    if (msg.role === 'assistant' && msg.timeline) {
      textToCopy = msg.timeline
        .filter(e => e.entryType === 'text')
        .map(e => (e as { content: string }).content)
        .join('\n');
    }
    navigator.clipboard.writeText(textToCopy);
  };

  const handleCancel = useCallback(() => {
    abortControllerRef.current?.abort();
    setIsGenerating(false);
  }, [setIsGenerating]);

  // Paste current Excel selection into chat
  const handlePasteSelection = useCallback(async () => {
    try {
      await Excel.run(async (context) => {
        const selectedRange = context.workbook.getSelectedRange();
        selectedRange.load(['address', 'values', 'rowCount', 'columnCount']);
        await context.sync();

        // Format the selection as a table for the chat
        const values = selectedRange.values;
        const address = selectedRange.address;

        // Create markdown-like table representation
        let tableText = `**Selekcija: ${address}** (${selectedRange.rowCount}×${selectedRange.columnCount})\n\`\`\`\n`;
        for (const row of values.slice(0, 20)) { // Limit to 20 rows
          tableText += row.map(cell => String(cell ?? '')).join('\t') + '\n';
        }
        if (values.length > 20) {
          tableText += `... i još ${values.length - 20} redova\n`;
        }
        tableText += '```\n';

        setInput(prev => prev + (prev ? '\n' : '') + tableText);
      });
    } catch (err) {
      console.error('Failed to paste selection:', err);
    }
  }, []);

  const handleKeyDown = (e: React.KeyboardEvent) => {
    // Enter to send (without shift)
    if (e.key === 'Enter' && !e.shiftKey && !isGenerating) {
      e.preventDefault();
      handleSend();
    }
    // Ctrl+Enter to send even while generating (force new message)
    if (e.key === 'Enter' && e.ctrlKey && !isGenerating) {
      e.preventDefault();
      handleSend();
    }
    // Escape to cancel generation
    if (e.key === 'Escape' && isGenerating) {
      e.preventDefault();
      handleCancel();
    }
  };

  // Quick action handler - sends predefined prompts
  const handleQuickAction = useCallback((prompt: string) => {
    setInput(prompt);
    // Auto-send after a small delay to let state update
    setTimeout(() => {
      const lastMessage = messages[messages.length - 1];
      const parentId = lastMessage?.id || null;
      sendMessage(prompt, parentId);
    }, 50);
  }, [messages, sendMessage]);

  // Quick actions list
  const quickActions = [
    { icon: Table, label: 'Formatiraj kao tabelu', prompt: 'Formatiraj selektirane podatke kao Excel tabelu sa filterima' },
    { icon: ArrowUpDown, label: 'Sortiraj podatke', prompt: 'Sortiraj selektirane podatke po prvoj koloni' },
    { icon: BarChart3, label: 'Kreiraj grafikon', prompt: 'Kreiraj grafikon od selektiranih podataka' },
    { icon: Calculator, label: 'Dodaj sumu', prompt: 'Dodaj formulu za sumu na dnu selektirane kolone' },
    { icon: Sparkles, label: 'Analiziraj formule', prompt: 'Analiziraj formule u selektiranom rasponu i pronađi greške' },
  ];

  const hasMessages = messages.length > 0;
  const modelShortName = selectedModel === 'claude-opus-4-5' ? 'Opus' : selectedModel === 'claude-sonnet-4-5' ? 'Sonnet' : 'Haiku';
  const hasInput = input.trim().length > 0 || attachments.length > 0;

  return (
    <div
      className={`app ${isDragging ? 'is-dragging' : ''}`}
      onDrop={handleDrop}
      onDragOver={handleDragOver}
      onDragEnter={handleDragEnter}
      onDragLeave={handleDragLeave}
    >
      {/* Full-screen drop overlay */}
      {isDragging && (
        <div className="fullscreen-drop-overlay">
          <div className="drop-content">
            <Plus size={48} />
            <span>Ispusti fajlove ovdje</span>
            <span className="drop-hint">Slike, PDF, Excel, tekst...</span>
          </div>
        </div>
      )}
      <header className="header">
        <div className="header-title">EXCEL AI</div>
        <div className="header-actions">
          <button className="header-btn-labeled" onClick={toggleTheme}>
            {theme === 'dark' ? <Sun size={14} /> : <Moon size={14} />}
            <span>{theme === 'dark' ? 'Svijetlo' : 'Tamno'}</span>
          </button>
          <button className="header-btn-labeled" onClick={() => setHistoryOpen(true)}>
            <History size={14} />
            <span>Historija</span>
          </button>
          <button className="header-btn-labeled" onClick={() => setSidebarOpen(true)}>
            <Settings size={14} />
            <span>Postavke</span>
          </button>
          <button className="header-btn-labeled primary" onClick={() => createNewConversation()}>
            <MessageSquarePlus size={14} />
            <span>Novi</span>
          </button>
        </div>
      </header>

      {/* Sheets Bar */}
      <SheetsBar
        uploadedFiles={uploadedExcelFiles}
        currentSelection={currentSelection}
        onSelectionChange={(sel, size) => {
          setCurrentSelection(sel);
          setSelectionSize(size);
        }}
        onRemoveFile={handleRemoveFile}
      />

      <main className="main">
        {!hasMessages && (
          <div className="empty-state">
            <div className="empty-state-header">
              <SpreadsheetIcon />
              <h2>Kako vam mogu pomoći, Lejla?</h2>
            </div>
            <div className="quick-actions-empty">
              {quickActions.map((action, index) => (
                <button
                  key={index}
                  className="quick-action-card"
                  onClick={() => handleQuickAction(action.prompt)}
                  disabled={isGenerating}
                >
                  <action.icon size={20} />
                  <span>{action.label}</span>
                </button>
              ))}
            </div>
          </div>
        )}
        {hasMessages && (
          <div className="messages">
            {messages.map((msg: Message) => {
              const siblings = getSiblings(msg.id);

              return (
                <div key={msg.id} className={`message ${msg.role}`}>
                  {msg.role === 'user' ? (
                    <div className="user-message-wrapper">
                      <div className="user-bubble">
                        {msg.attachments && <MessageAttachments attachments={msg.attachments} />}
                        {msg.content}
                      </div>
                      <div className="user-actions">
                        <BranchNavigator
                          messageId={msg.id}
                          siblings={siblings}
                          onSwitch={switchToBranch}
                        />
                        <MessageActions
                          msg={msg}
                          onCopy={() => handleCopy(msg)}
                          onEdit={() => handleEditStart(msg)}
                          isGenerating={isGenerating}
                        />
                      </div>
                    </div>
                  ) : (
                    <div className="assistant-message-wrapper">
                      <div className="assistant-content">
                        <MessageContent msg={msg} isGenerating={isGenerating} />
                      </div>
                      {msg.status !== 'streaming' && (
                        <div className="assistant-actions">
                          <BranchNavigator
                            messageId={msg.id}
                            siblings={siblings}
                            onSwitch={switchToBranch}
                          />
                          <MessageActions
                            msg={msg}
                            onCopy={() => handleCopy(msg)}
                            onRegenerate={() => handleRegenerate(msg.id)}
                            isGenerating={isGenerating}
                          />
                        </div>
                      )}
                    </div>
                  )}
                </div>
              );
            })}
            <div ref={messagesEndRef} />
          </div>
        )}
      </main>

      {/* Input Box with Controls Inside */}
      <div className="input-wrapper">
        <div className="input-box-v3">
          {/* Attachment Preview */}
          {attachments.length > 0 && (
            <div className="attachments-preview">
              {attachments.map(att => (
                <AttachmentPreview key={att.id} attachment={att} onRemove={() => removeAttachment(att.id)} />
              ))}
            </div>
          )}

          <textarea
            ref={textareaRef}
            className="input-field-v3"
            placeholder="Kako vam mogu pomoći, Lejla?"
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={handleKeyDown}
            onPaste={handlePaste}
            disabled={isGenerating}
            rows={1}
          />

          {/* Hidden file input */}
          <input
            ref={fileInputRef}
            type="file"
            className="hidden-file-input"
            onChange={handleFileSelect}
            multiple
            accept="image/*,.pdf,.txt,.csv,.json,.xlsx,.xls"
          />

          <div className="input-bottom-row">
            {/* Upload Button */}
            <button
              className="upload-btn"
              onClick={() => fileInputRef.current?.click()}
              title="Dodaj fajlove"
            >
              <Plus size={16} />
            </button>

            {/* Agent Mode Selector */}
            <div className="mode-selector">
              <button
                className={`mode-trigger ${mode === 'agentic' ? 'agent' : 'answer'}`}
                onClick={() => setShowModeMenu(!showModeMenu)}
                title={mode === 'agentic' ? 'Agent mode - može mijenjati Excel' : 'Odgovor mode - samo tekst'}
              >
                <Zap size={12} />
                <span>{mode === 'agentic' ? 'Agent' : 'Odgovor'}</span>
              </button>

              {showModeMenu && (
                <div className="mode-popup">
                  <button
                    className={`mode-item ${mode === 'agentic' ? 'active' : ''}`}
                    onClick={() => { setMode('agentic'); setShowModeMenu(false); }}
                  >
                    <div className="mode-item-title">Agent</div>
                    <div className="mode-item-desc">Može koristiti alate i mijenjati Excel</div>
                  </button>
                  <button
                    className={`mode-item ${mode === 'answer' ? 'active' : ''}`}
                    onClick={() => { setMode('answer'); setShowModeMenu(false); }}
                  >
                    <div className="mode-item-title">Odgovor</div>
                    <div className="mode-item-desc">Samo tekstualni odgovori</div>
                  </button>
                </div>
              )}
            </div>

            {/* Think Level Dropdown */}
            <div className="thinking-selector">
              <button
                className={`thinking-trigger ${thinkingMode}`}
                onClick={() => setShowThinkingMenu(!showThinkingMenu)}
              >
                <Brain size={12} />
                <span>{thinkingMode === 'nisko' ? 'Nisko' : thinkingMode === 'srednje' ? 'Srednje' : 'Visoko'}</span>
              </button>

              {showThinkingMenu && (
                <div className="thinking-popup">
                  <button
                    className={`thinking-item ${thinkingMode === 'nisko' ? 'active' : ''}`}
                    onClick={() => { setThinkingMode('nisko'); setShowThinkingMenu(false); }}
                  >
                    <div className="thinking-item-title">Nisko</div>
                    <div className="thinking-item-desc">Brži odgovori, manje razmišljanja</div>
                  </button>
                  <button
                    className={`thinking-item ${thinkingMode === 'srednje' ? 'active' : ''}`}
                    onClick={() => { setThinkingMode('srednje'); setShowThinkingMenu(false); }}
                  >
                    <div className="thinking-item-title">Srednje</div>
                    <div className="thinking-item-desc">Uravnoteženo razmišljanje</div>
                  </button>
                  <button
                    className={`thinking-item ${thinkingMode === 'visoko' ? 'active' : ''}`}
                    onClick={() => { setThinkingMode('visoko'); setShowThinkingMenu(false); }}
                  >
                    <div className="thinking-item-title">Visoko</div>
                    <div className="thinking-item-desc">Dublje razmišljanje, složeniji zadaci</div>
                  </button>
                </div>
              )}
            </div>

            {/* Paste Selection Button */}
            <button
              className="paste-selection-btn"
              onClick={handlePasteSelection}
              title="Zalijepi trenutnu selekciju u chat"
            >
              <ClipboardPaste size={12} />
              <span className="selection-label">{currentSelection}</span>
              <span className="selection-size">{selectionSize}</span>
            </button>

            {/* Cost indicator - shows actual cost from API responses */}
            <CostIndicator
              totalCostKM={totalCostKM}
              inputTokens={inputTokens}
              outputTokens={outputTokens}
            />

            <div className="input-spacer" />

            {/* Model Selector */}
            <div className="model-selector-v3">
              <button className="model-trigger" onClick={() => setShowModelMenu(!showModelMenu)}>
                <Bot size={14} />
                <span>{modelShortName}</span>
              </button>

              {showModelMenu && (
                <div className="model-popup">
                  <button
                    className={`model-item ${selectedModel === 'claude-opus-4-5' ? 'active' : ''}`}
                    onClick={() => { setSelectedModel('claude-opus-4-5'); setShowModelMenu(false); }}
                  >
                    Opus 4.5
                  </button>
                  <button
                    className={`model-item ${selectedModel === 'claude-sonnet-4-5' ? 'active' : ''}`}
                    onClick={() => { setSelectedModel('claude-sonnet-4-5'); setShowModelMenu(false); }}
                  >
                    Sonnet 4.5
                  </button>
                </div>
              )}
            </div>

            {/* Cancel Edit Button */}
            {editingMessageId && (
              <button className="cancel-edit-btn" onClick={handleEditCancel} title="Otkaži uređivanje">
                <X size={14} />
              </button>
            )}

            {/* Send Button */}
            {isGenerating ? (
              <button className="send-btn-v3 cancel" onClick={handleCancel}>
                <Square size={12} fill="currentColor" />
              </button>
            ) : editingMessageId ? (
              <button className={`send-btn-v3 ${hasInput ? 'active' : ''}`} onClick={handleEditConfirm} disabled={!hasInput} title="Potvrdi uređivanje">
                <Check size={14} />
              </button>
            ) : (
              <button className={`send-btn-v3 ${hasInput ? 'active' : ''}`} onClick={handleSend} disabled={!hasInput}>
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none">
                  <path d="M12 19V5M5 12l7-7 7 7" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"/>
                </svg>
              </button>
            )}
          </div>
        </div>
      </div>

      {/* History Sidebar */}
      <AnimatePresence>
        {historyOpen && (
          <>
            <motion.div className="overlay" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }} onClick={() => setHistoryOpen(false)} />
            <motion.div className="sidebar sidebar-left" initial={{ x: '-100%' }} animate={{ x: 0 }} exit={{ x: '-100%' }} transition={{ type: 'spring', damping: 30, stiffness: 300 }}>
              <div className="sidebar-header">
                <span>Historija</span>
                <button className="close-btn" onClick={() => setHistoryOpen(false)}><X size={18} /></button>
              </div>
              {/* Search Input */}
              <div className="history-search">
                <Search size={14} className="search-icon" />
                <input
                  type="text"
                  placeholder="Pretraži konverzacije..."
                  value={historySearch}
                  onChange={(e) => setHistorySearch(e.target.value)}
                  className="history-search-input"
                />
                {historySearch && (
                  <button className="search-clear" onClick={() => setHistorySearch('')}>
                    <X size={12} />
                  </button>
                )}
              </div>
              <div className="sidebar-body history-body">
                {(() => {
                  const conversations = historySearch ? searchConversations(historySearch) : getConversationList();
                  if (conversations.length === 0) {
                    return (
                      <div className="history-empty">
                        {historySearch ? 'Nema rezultata pretrage' : 'Nema sačuvanih konverzacija'}
                      </div>
                    );
                  }
                  return (
                    <div className="history-list">
                      {conversations.map((conv: Conversation) => (
                        <div
                          key={conv.id}
                          className={`history-item ${conv.id === currentConversationId ? 'active' : ''} ${conv.pinned ? 'pinned' : ''}`}
                          onClick={() => {
                            switchConversation(conv.id);
                            setHistoryOpen(false);
                          }}
                        >
                          {conv.pinned ? (
                            <Pin size={14} className="history-icon pinned" />
                          ) : (
                            <MessageSquare size={14} className="history-icon" />
                          )}
                          <div className="history-item-content">
                            <div className="history-title">{conv.title}</div>
                            <div className="history-date">
                              {new Date(conv.updatedAt).toLocaleDateString('bs-BA', {
                                day: 'numeric',
                                month: 'short',
                                hour: '2-digit',
                                minute: '2-digit',
                              })}
                            </div>
                          </div>
                          <div className="history-actions">
                            <button
                              className={`history-pin ${conv.pinned ? 'active' : ''}`}
                              onClick={(e) => {
                                e.stopPropagation();
                                togglePin(conv.id);
                              }}
                              title={conv.pinned ? 'Ukloni pin' : 'Zakači'}
                            >
                              <Pin size={14} />
                            </button>
                            <button
                              className="history-delete"
                              onClick={(e) => {
                                e.stopPropagation();
                                deleteConversation(conv.id);
                              }}
                              title="Obriši"
                            >
                              <Trash2 size={14} />
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  );
                })()}
              </div>
            </motion.div>
          </>
        )}
      </AnimatePresence>

      {/* Settings Sidebar */}
      <AnimatePresence>
        {sidebarOpen && (
          <>
            <motion.div className="overlay" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }} onClick={() => setSidebarOpen(false)} />
            <motion.div className="sidebar" initial={{ x: '100%' }} animate={{ x: 0 }} exit={{ x: '100%' }} transition={{ type: 'spring', damping: 30, stiffness: 300 }}>
              <div className="sidebar-header">
                <span>Postavke</span>
                <button className="close-btn" onClick={() => setSidebarOpen(false)}><X size={18} /></button>
              </div>
              <div className="sidebar-body">
                <div className="field">
                  <label>API Ključ</label>
                  <input type="password" placeholder="sk-ant-..." value={apiKey} onChange={(e) => useSettingsStore.getState().setApiKey(e.target.value)} />
                </div>
              </div>
            </motion.div>
          </>
        )}
      </AnimatePresence>
    </div>
  );
}

export default App;
