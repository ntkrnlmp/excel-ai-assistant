import React, { useState, useRef, useEffect } from 'react';
import { motion, AnimatePresence } from 'framer-motion';
import { ChevronDown, Check, History, Settings } from './Icons';
import { useAppStore } from '../../store/appStore';

interface Model {
  id: string;
  name: string;
  label: string;
}

const MODELS: Model[] = [
  { id: 'claude-opus-4-5-20251101', name: 'Opus 4.5', label: 'Opus 4.5' },
  { id: 'claude-sonnet-4-5-20250929', name: 'Sonnet 4.5', label: 'Sonnet 4.5' },
];

interface HeaderProps {
  onOpenHistory: () => void;
  onOpenSettings: () => void;
}

export const Header: React.FC<HeaderProps> = ({ onOpenHistory, onOpenSettings }) => {
  const [isOpen, setIsOpen] = useState(false);
  const { model, setModel } = useAppStore();
  const dropdownRef = useRef<HTMLDivElement>(null);

  const selectedModel = MODELS.find(m => m.id === model) || MODELS[1]; // Default to Opus

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (dropdownRef.current && !dropdownRef.current.contains(event.target as Node)) {
        setIsOpen(false);
      }
    };

    if (isOpen) {
      document.addEventListener('mousedown', handleClickOutside);
    }

    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
    };
  }, [isOpen]);

  const handleSelectModel = (modelId: string) => {
    setModel(modelId);
    setIsOpen(false);
  };

  return (
    <header className="header">
      <div className="header-left">
        <div className="model-selector" ref={dropdownRef}>
          <button
            className="model-selector-trigger"
            onClick={() => setIsOpen(!isOpen)}
            data-open={isOpen}
          >
            <span className="model-name">{selectedModel.label}</span>
            <span className="beta-tag">Beta</span>
            <ChevronDown size={14} className="chevron-icon" />
          </button>

          <AnimatePresence>
            {isOpen && (
              <motion.div
                className="dropdown-menu"
                initial={{ opacity: 0, y: -4, scale: 0.98 }}
                animate={{ opacity: 1, y: 0, scale: 1 }}
                exit={{ opacity: 0, y: -4, scale: 0.98 }}
                transition={{ duration: 0.15 }}
              >
                {MODELS.map((m) => (
                  <button
                    key={m.id}
                    className={`dropdown-item ${model === m.id ? 'selected' : ''}`}
                    onClick={() => handleSelectModel(m.id)}
                  >
                    <span>{m.label}</span>
                    {model === m.id && <Check size={16} className="check-icon" />}
                  </button>
                ))}
              </motion.div>
            )}
          </AnimatePresence>
        </div>
      </div>

      <div className="header-right">
        <button className="icon-btn" onClick={onOpenHistory} title="History">
          <History />
        </button>
        <button className="icon-btn" onClick={onOpenSettings} title="Settings">
          <Settings />
        </button>
      </div>
    </header>
  );
};
