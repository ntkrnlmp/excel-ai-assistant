import React, { useState, useEffect, useRef } from 'react';
import { useAppStore, ImageAttachment } from '../../store/appStore';
import { runConversationWithThinking } from '../../services/ai/agent';
import { Header } from './Header';
import { WelcomeScreen } from './WelcomeScreen';
import { ChatInput } from './ChatInput';
import { Message, ThinkingIndicator, StreamingThinking } from './Message';
import { SettingsPanel } from './SettingsPanel';
import { HistoryPanel } from './HistoryPanel';

const App: React.FC = () => {
  const {
    apiKey,
    model,
    currentConversationId,
    conversations,
    isGenerating,
    messageQueue,
    currentThinking,
    currentThinkingStartTime,
    addMessage,
    updateLastMessage,
    setGenerating,
    setAbortController,
    cancelGeneration,
    addToQueue,
    removeFromQueue,
    startThinking,
    appendThinking,
    finishThinking,
    addToolActivity,
    finishToolActivity,
    setCurrentConversation,
    clearCurrentConversation,
  } = useAppStore();

  const [inputValue, setInputValue] = useState('');
  const [showSettings, setShowSettings] = useState(false);
  const [showHistory, setShowHistory] = useState(false);
  const messagesEndRef = useRef<HTMLDivElement>(null);
  const processingRef = useRef(false);

  // Get current conversation messages
  const currentConversation = conversations.find(c => c.id === currentConversationId);
  const messages = currentConversation?.messages || [];

  // Auto-scroll to bottom
  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [messages, currentThinking, isGenerating]);

  // Show settings if no API key
  useEffect(() => {
    if (!apiKey) {
      setShowSettings(true);
    }
  }, [apiKey]);

  // Process queue
  useEffect(() => {
    const processQueue = async () => {
      if (processingRef.current || isGenerating || messageQueue.length === 0) return;

      processingRef.current = true;
      const nextMessage = messageQueue[0];
      if (nextMessage) {
        removeFromQueue(nextMessage.id);
        await processMessage(nextMessage.content, nextMessage.images);
      }
      processingRef.current = false;
    };

    processQueue();
  }, [messageQueue, isGenerating]);

  const handleSelectPrompt = (prompt: string) => {
    setInputValue(prompt);
  };

  const processMessage = async (content: string, images?: ImageAttachment[]) => {
    if (!apiKey) {
      setShowSettings(true);
      return;
    }

    // Add user message
    addMessage({ role: 'user', content, images });

    // Add empty assistant message
    addMessage({ role: 'assistant', content: '' });

    // Create abort controller
    const abortController = new AbortController();
    setAbortController(abortController);
    setGenerating(true);

    try {
      // Build conversation history
      const conversationMessages = [...messages, { role: 'user' as const, content }];

      await runConversationWithThinking(
        conversationMessages.map(m => ({
          role: m.role,
          content: m.content,
        })),
        images,
        {
          apiKey,
          model,
          signal: abortController.signal,
          onThinkingStart: () => {
            startThinking();
          },
          onThinkingDelta: (text) => {
            appendThinking(text);
          },
          onThinkingEnd: (summary) => {
            finishThinking(summary);
          },
          onTextDelta: (text) => {
            updateLastMessage({ content: (currentConversation?.messages.at(-1)?.content || '') + text });
          },
          onToolStart: (description) => {
            addToolActivity(description);
            return crypto.randomUUID();
          },
          onToolEnd: (id) => {
            finishToolActivity(id);
          },
        }
      );
    } catch (error: any) {
      if (error.name === 'AbortError') {
        updateLastMessage({ content: 'Generation cancelled.' });
      } else {
        console.error('Error:', error);
        updateLastMessage({ content: `Error: ${error.message || 'Something went wrong'}` });
      }
    } finally {
      setGenerating(false);
      setAbortController(null);
    }
  };

  const handleSend = (images?: ImageAttachment[]) => {
    if (!inputValue.trim() && (!images || images.length === 0)) return;

    const content = inputValue.trim();
    setInputValue('');

    if (isGenerating) {
      // Add to queue if already generating
      addToQueue(content, images);
    } else {
      processMessage(content, images);
    }
  };

  const handleCancel = () => {
    cancelGeneration();
  };

  const handleNewConversation = () => {
    clearCurrentConversation();
    setInputValue('');
  };

  const historyItems = conversations.map(c => ({
    id: c.id,
    title: c.title,
    date: new Date(c.updatedAt),
  }));

  const hasMessages = messages.length > 0;

  return (
    <div className="app-container">
      <Header
        onOpenHistory={() => setShowHistory(true)}
        onOpenSettings={() => setShowSettings(true)}
      />

      <div className="main-content">
        {!hasMessages ? (
          <WelcomeScreen onSelectPrompt={handleSelectPrompt} />
        ) : (
          <div className="messages-container">
            {messages.map((msg, index) => {
              const isLastMessage = index === messages.length - 1;
              const showStreamingThinking = isLastMessage &&
                msg.role === 'assistant' &&
                isGenerating &&
                currentThinkingStartTime;

              return (
                <React.Fragment key={msg.id}>
                  <Message
                    role={msg.role}
                    content={msg.content}
                    timestamp={new Date(msg.timestamp)}
                    images={msg.images}
                    thinking={msg.thinking}
                    tasks={msg.tasks}
                    toolActivities={msg.toolActivities}
                  />
                  {showStreamingThinking && (
                    <StreamingThinking
                      content={currentThinking}
                      startTime={currentThinkingStartTime}
                    />
                  )}
                </React.Fragment>
              );
            })}
            {isGenerating && messages.length > 0 && !currentThinkingStartTime && (
              <ThinkingIndicator />
            )}
            <div ref={messagesEndRef} />
          </div>
        )}
      </div>

      <ChatInput
        value={inputValue}
        onChange={setInputValue}
        onSend={handleSend}
        onCancel={handleCancel}
        isGenerating={isGenerating}
        queueLength={messageQueue.length}
      />

      <SettingsPanel
        isOpen={showSettings}
        onClose={() => setShowSettings(false)}
      />

      <HistoryPanel
        isOpen={showHistory}
        onClose={() => setShowHistory(false)}
        items={historyItems}
        onSelectItem={(id) => setCurrentConversation(id)}
      />
    </div>
  );
};

export default App;
