import React, { useState, useRef, useEffect } from 'react';
import { ArrowUp, X, Loader } from './Icons';
import { ImageAttachment } from '../../store/appStore';

interface ChatInputProps {
  value: string;
  onChange: (value: string) => void;
  onSend: (images?: ImageAttachment[]) => void;
  onCancel: () => void;
  isGenerating: boolean;
  queueLength: number;
  placeholder?: string;
}

export const ChatInput: React.FC<ChatInputProps> = ({
  value,
  onChange,
  onSend,
  onCancel,
  isGenerating,
  queueLength,
  placeholder = 'What can I help you with?',
}) => {
  const [images, setImages] = useState<ImageAttachment[]>([]);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Auto-resize textarea
  useEffect(() => {
    if (textareaRef.current) {
      textareaRef.current.style.height = 'auto';
      textareaRef.current.style.height = `${Math.min(textareaRef.current.scrollHeight, 120)}px`;
    }
  }, [value]);

  // Handle paste event for images
  useEffect(() => {
    const handlePaste = async (e: ClipboardEvent) => {
      const items = e.clipboardData?.items;
      if (!items) return;

      for (const item of items) {
        if (item.type.startsWith('image/')) {
          e.preventDefault();
          const file = item.getAsFile();
          if (file) {
            await addImageFromFile(file);
          }
        }
      }
    };

    document.addEventListener('paste', handlePaste);
    return () => document.removeEventListener('paste', handlePaste);
  }, []);

  const addImageFromFile = async (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = e.target?.result as string;
      if (data) {
        setImages((prev) => [
          ...prev,
          {
            id: crypto.randomUUID(),
            data,
            type: file.type,
          },
        ]);
      }
    };
    reader.readAsDataURL(file);
  };

  const removeImage = (id: string) => {
    setImages((prev) => prev.filter((img) => img.id !== id));
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      handleSend();
    }
  };

  const handleSend = () => {
    if (!value.trim() && images.length === 0) return;
    onSend(images.length > 0 ? images : undefined);
    setImages([]);
  };

  const canSend = (value.trim().length > 0 || images.length > 0);

  return (
    <div className="chat-input-container">
      {/* Queue indicator */}
      {queueLength > 0 && (
        <div className="queue-indicator">
          <Loader size={12} className="tool-activity-icon running" />
          <span>{queueLength} message{queueLength > 1 ? 's' : ''} queued</span>
        </div>
      )}

      <div className="chat-input-wrapper">
        {/* Image previews */}
        {images.length > 0 && (
          <div className="image-preview-container">
            {images.map((img) => (
              <div key={img.id} className="image-preview">
                <img src={img.data} alt="Preview" />
                <button
                  className="image-preview-remove"
                  onClick={() => removeImage(img.id)}
                >
                  <X size={10} />
                </button>
              </div>
            ))}
          </div>
        )}

        {/* Input row */}
        <div className="chat-input-row">
          <textarea
            ref={textareaRef}
            className="chat-input"
            value={value}
            onChange={(e) => onChange(e.target.value)}
            onKeyDown={handleKeyDown}
            placeholder={placeholder}
            rows={1}
          />

          {/* Hidden file input for image upload */}
          <input
            type="file"
            ref={fileInputRef}
            accept="image/*"
            style={{ display: 'none' }}
            onChange={(e) => {
              const file = e.target.files?.[0];
              if (file) addImageFromFile(file);
            }}
          />

          {/* Send or Cancel button */}
          {isGenerating ? (
            <button className="cancel-btn" onClick={onCancel} title="Cancel generation">
              <X size={16} />
            </button>
          ) : (
            <button
              className="send-btn"
              onClick={handleSend}
              disabled={!canSend}
              title="Send message"
            >
              <ArrowUp size={16} />
            </button>
          )}
        </div>
      </div>
    </div>
  );
};
