/**
 * ThreadView
 *
 * Main chat thread component using assistant-ui primitives.
 */

import React from 'react';
import {
  ThreadPrimitive,
  ComposerPrimitive,
  MessagePrimitive,
  BranchPickerPrimitive,
  ActionBarPrimitive,
} from '@assistant-ui/react';
import { useSettingsStore } from '../../store/settingsStore';

export function ThreadView() {
  const { apiKey, setSettingsOpen } = useSettingsStore();

  return (
    <ThreadPrimitive.Root className="thread-root">
      <ThreadPrimitive.Viewport className="thread-viewport">
        {/* Welcome screen when empty */}
        <ThreadPrimitive.Empty>
          <WelcomeScreen onOpenSettings={() => setSettingsOpen(true)} hasApiKey={!!apiKey} />
        </ThreadPrimitive.Empty>

        {/* Messages */}
        <ThreadPrimitive.Messages
          components={{
            UserMessage,
            AssistantMessage,
          }}
        />
      </ThreadPrimitive.Viewport>

      {/* Scroll to bottom button */}
      <ThreadPrimitive.ScrollToBottom className="scroll-to-bottom">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M12 5v14M19 12l-7 7-7-7" />
        </svg>
      </ThreadPrimitive.ScrollToBottom>

      {/* Composer */}
      <Composer />
    </ThreadPrimitive.Root>
  );
}

function WelcomeScreen({ onOpenSettings, hasApiKey }: { onOpenSettings: () => void; hasApiKey: boolean }) {
  return (
    <div className="welcome-screen">
      <div className="welcome-icon">
        <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5">
          <path d="M12 2L2 7l10 5 10-5-10-5zM2 17l10 5 10-5M2 12l10 5 10-5" />
        </svg>
      </div>
      <h1 className="welcome-title">Excel AI Assistant</h1>
      <p className="welcome-subtitle">
        {hasApiKey
          ? 'Ask me to analyze data, create charts, format cells, or perform any Excel operation.'
          : 'Configure your API key to get started.'}
      </p>

      {!hasApiKey && (
        <button className="welcome-button" onClick={onOpenSettings}>
          Configure API Key
        </button>
      )}

      {hasApiKey && (
        <div className="welcome-prompts">
          <SuggestionButton prompt="Analyze the data in this spreadsheet" />
          <SuggestionButton prompt="Create a chart from the selected data" />
          <SuggestionButton prompt="Format the header row with bold text" />
          <SuggestionButton prompt="Sort the data by the first column" />
        </div>
      )}
    </div>
  );
}

function SuggestionButton({ prompt }: { prompt: string }) {
  return (
    <ThreadPrimitive.Suggestion prompt={prompt} method="replace" autoSend className="suggestion-button">
      {prompt}
    </ThreadPrimitive.Suggestion>
  );
}

function UserMessage() {
  return (
    <MessagePrimitive.Root className="message user-message">
      <div className="message-avatar user">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2" />
          <circle cx="12" cy="7" r="4" />
        </svg>
      </div>
      <div className="message-content">
        <MessagePrimitive.Content
          components={{
            Text: ({ text }) => <p className="message-text">{text}</p>,
          }}
        />
        <BranchPicker />
        <ActionBar />
      </div>
    </MessagePrimitive.Root>
  );
}

function AssistantMessage() {
  return (
    <MessagePrimitive.Root className="message assistant-message">
      <div className="message-avatar assistant">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M12 3l1.5 4.5H18l-3.75 2.75L15.75 15 12 12.25 8.25 15l1.5-4.75L6 7.5h4.5L12 3z" />
        </svg>
      </div>
      <div className="message-content">
        {/* Message content */}
        <MessagePrimitive.Content
          components={{
            Text: ({ text }) => <div className="message-text">{text}</div>,
          }}
        />

        <BranchPicker />
        <ActionBar isAssistant />
      </div>
    </MessagePrimitive.Root>
  );
}

function BranchPicker() {
  return (
    <BranchPickerPrimitive.Root hideWhenSingleBranch className="branch-picker">
      <BranchPickerPrimitive.Previous className="branch-button">
        <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M15 18l-6-6 6-6" />
        </svg>
      </BranchPickerPrimitive.Previous>
      <span className="branch-count">
        <BranchPickerPrimitive.Number /> / <BranchPickerPrimitive.Count />
      </span>
      <BranchPickerPrimitive.Next className="branch-button">
        <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M9 18l6-6-6-6" />
        </svg>
      </BranchPickerPrimitive.Next>
    </BranchPickerPrimitive.Root>
  );
}

function ActionBar({ isAssistant = false }: { isAssistant?: boolean }) {
  return (
    <ActionBarPrimitive.Root hideWhenRunning autohide="not-last" className="action-bar">
      {isAssistant && (
        <>
          <ActionBarPrimitive.Copy className="action-button" />
          <ActionBarPrimitive.Reload className="action-button" />
        </>
      )}
      {!isAssistant && (
        <ActionBarPrimitive.Edit className="action-button" />
      )}
    </ActionBarPrimitive.Root>
  );
}

function Composer() {
  return (
    <ComposerPrimitive.Root className="composer">
      <div className="composer-input-row">
        <ComposerPrimitive.Input
          placeholder="What can I help you with?"
          className="composer-input"
          autoFocus
        />
        <ComposerPrimitive.Send className="composer-send">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <path d="M12 19V5M5 12l7-7 7 7" />
          </svg>
        </ComposerPrimitive.Send>
        <ComposerPrimitive.Cancel className="composer-cancel">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <rect x="3" y="3" width="18" height="18" rx="2" />
          </svg>
        </ComposerPrimitive.Cancel>
      </div>
    </ComposerPrimitive.Root>
  );
}
