import React from 'react';
import { X } from './Icons';
import { useAppStore } from '../../store/appStore';

interface SettingsPanelProps {
  isOpen: boolean;
  onClose: () => void;
}

export const SettingsPanel: React.FC<SettingsPanelProps> = ({ isOpen, onClose }) => {
  const { apiKey, setApiKey, model, setModel } = useAppStore();

  if (!isOpen) return null;

  return (
    <>
      <div className="settings-overlay" onClick={onClose} />
      <div className="settings-panel">
        <div className="settings-header">
          <h2 className="settings-title">Settings</h2>
          <button className="icon-btn" onClick={onClose}>
            <X />
          </button>
        </div>

        <div className="settings-content">
          <div className="settings-section">
            <label className="settings-label">Anthropic API Key</label>
            <input
              type="password"
              className="settings-input"
              value={apiKey}
              onChange={(e) => setApiKey(e.target.value)}
              placeholder="sk-ant-..."
            />
            <p className="settings-hint">
              Your API key is stored locally and never sent to any server except Anthropic.
            </p>
          </div>

          <div className="settings-section">
            <label className="settings-label">Model</label>
            <select
              className="settings-input"
              value={model}
              onChange={(e) => setModel(e.target.value)}
              style={{ cursor: 'pointer' }}
            >
              <option value="claude-opus-4-5-20251101">Claude Opus 4.5</option>
              <option value="claude-sonnet-4-5-20250929">Claude Sonnet 4.5</option>
            </select>
            <p className="settings-hint">
              Opus 4.5 is the most intelligent model. Sonnet 4.5 is best for coding and complex agents.
            </p>
          </div>

          <div className="settings-section">
            <label className="settings-label">About</label>
            <p className="settings-hint" style={{ marginTop: 0 }}>
              Claude for Excel is an AI assistant that helps you work with spreadsheets.
              It can read and modify your workbook, create formulas, build charts, and more.
            </p>
          </div>

          <div className="settings-section">
            <label className="settings-label">Keyboard Shortcuts</label>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8, marginTop: 4 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 13 }}>
                <span style={{ color: 'hsl(var(--muted-foreground))' }}>Send message</span>
                <kbd style={{
                  background: 'hsl(var(--secondary))',
                  padding: '2px 8px',
                  borderRadius: 4,
                  fontSize: 12,
                  fontFamily: 'var(--font-mono)'
                }}>Enter</kbd>
              </div>
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 13 }}>
                <span style={{ color: 'hsl(var(--muted-foreground))' }}>New line</span>
                <kbd style={{
                  background: 'hsl(var(--secondary))',
                  padding: '2px 8px',
                  borderRadius: 4,
                  fontSize: 12,
                  fontFamily: 'var(--font-mono)'
                }}>Shift + Enter</kbd>
              </div>
            </div>
          </div>
        </div>
      </div>
    </>
  );
};
