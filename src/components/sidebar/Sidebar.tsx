/**
 * Sidebar
 *
 * Main sidebar with history and settings.
 */

import React from 'react';
import { useSettingsStore } from '../../store/settingsStore';
import { useModeStore } from '../../store/modeStore';
import { MODELS, ModelKey } from '../../runtime/types';

export function Sidebar() {
  const {
    sidebarOpen,
    setSidebarOpen,
    apiKey,
    setApiKey,
    selectedModel,
    setSelectedModel,
    enableThinking,
    setEnableThinking,
  } = useSettingsStore();

  const { mode, toggleMode, getModeDescription } = useModeStore();

  if (!sidebarOpen) return null;

  return (
    <div className="sidebar-overlay" onClick={() => setSidebarOpen(false)}>
      <div className="sidebar" onClick={(e) => e.stopPropagation()}>
        <div className="sidebar-header">
          <h2>Settings</h2>
          <button className="sidebar-close" onClick={() => setSidebarOpen(false)}>
            <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <path d="M18 6L6 18M6 6l12 12" />
            </svg>
          </button>
        </div>

        <div className="sidebar-content">
          {/* API Key */}
          <div className="settings-section">
            <label className="settings-label">API Key</label>
            <input
              type="password"
              className="settings-input"
              value={apiKey}
              onChange={(e) => setApiKey(e.target.value)}
              placeholder="sk-ant-..."
            />
            <p className="settings-hint">Your Anthropic API key</p>
          </div>

          {/* Model Selection */}
          <div className="settings-section">
            <label className="settings-label">Model</label>
            <select
              className="settings-select"
              value={selectedModel}
              onChange={(e) => setSelectedModel(e.target.value as ModelKey)}
            >
              {Object.entries(MODELS).map(([key, model]) => (
                <option key={key} value={key}>
                  {model.name}
                </option>
              ))}
            </select>
          </div>

          {/* Mode Toggle */}
          <div className="settings-section">
            <label className="settings-label">Mode</label>
            <button
              className={`mode-toggle ${mode}`}
              onClick={toggleMode}
            >
              <span className={`mode-option ${mode === 'agentic' ? 'active' : ''}`}>
                Agent
              </span>
              <span className={`mode-option ${mode === 'answer' ? 'active' : ''}`}>
                Answer
              </span>
            </button>
            <p className="settings-hint">{getModeDescription()}</p>
          </div>

          {/* Extended Thinking */}
          <div className="settings-section">
            <label className="settings-label">Extended Thinking</label>
            <button
              className={`toggle-button ${enableThinking ? 'on' : 'off'}`}
              onClick={() => setEnableThinking(!enableThinking)}
            >
              <span className="toggle-track">
                <span className="toggle-thumb" />
              </span>
              <span className="toggle-label">
                {enableThinking ? 'Enabled' : 'Disabled'}
              </span>
            </button>
            <p className="settings-hint">
              Let Claude think through complex problems step by step
            </p>
          </div>
        </div>

        <div className="sidebar-footer">
          <p className="sidebar-version">Excel AI Assistant v1.0</p>
        </div>
      </div>
    </div>
  );
}
