import React from 'react';
import { X, MessageSquare } from './Icons';

interface HistoryItem {
  id: string;
  title: string;
  date: Date;
}

interface HistoryPanelProps {
  isOpen: boolean;
  onClose: () => void;
  items: HistoryItem[];
  onSelectItem: (id: string) => void;
}

export const HistoryPanel: React.FC<HistoryPanelProps> = ({
  isOpen,
  onClose,
  items,
  onSelectItem,
}) => {
  const formatDate = (date: Date) => {
    const now = new Date();
    const diff = now.getTime() - date.getTime();
    const days = Math.floor(diff / (1000 * 60 * 60 * 24));

    if (days === 0) return 'Today';
    if (days === 1) return 'Yesterday';
    if (days < 7) return `${days} days ago`;
    return date.toLocaleDateString();
  };

  if (!isOpen) return null;

  return (
    <>
      <div className="history-overlay" onClick={onClose} />
      <div className="history-panel">
        <div className="history-header">
          <h2 className="history-title">History</h2>
          <button className="icon-btn" onClick={onClose}>
            <X />
          </button>
        </div>

        <div className="history-content">
          {items.length === 0 ? (
            <div className="history-empty">
              <MessageSquare className="empty-icon" />
              <p>No conversations yet</p>
              <p style={{ fontSize: 12, marginTop: 4 }}>
                Start a conversation and it will appear here
              </p>
            </div>
          ) : (
            items.map((item) => (
              <div
                key={item.id}
                className="history-item"
                onClick={() => {
                  onSelectItem(item.id);
                  onClose();
                }}
              >
                <div className="history-item-title">{item.title}</div>
                <div className="history-item-date">{formatDate(item.date)}</div>
              </div>
            ))
          )}
        </div>
      </div>
    </>
  );
};
