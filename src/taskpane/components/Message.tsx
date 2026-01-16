import React, { useState } from 'react';
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import { User, Sparkles, ChevronDown, Check, Loader } from './Icons';
import { ThinkingBlock as ThinkingBlockType, Task, ToolActivity as ToolActivityType, ImageAttachment } from '../../store/appStore';

interface MessageProps {
  role: 'user' | 'assistant';
  content: string;
  timestamp?: Date;
  images?: ImageAttachment[];
  thinking?: ThinkingBlockType[];
  tasks?: Task[];
  toolActivities?: ToolActivityType[];
}

export const Message: React.FC<MessageProps> = ({
  role,
  content,
  timestamp,
  images,
  thinking,
  tasks,
  toolActivities,
}) => {
  const isUser = role === 'user';

  return (
    <div className="message">
      <div className={`message-avatar ${role}`}>
        {isUser ? <User size={14} /> : <Sparkles size={14} />}
      </div>
      <div className="message-content">
        <div className="message-header">
          <span className="message-role">{isUser ? 'You' : 'Claude'}</span>
          {timestamp && (
            <span className="message-time">
              {timestamp.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}
            </span>
          )}
        </div>

        {/* User images */}
        {images && images.length > 0 && (
          <div className="message-images">
            {images.map((img) => (
              <img
                key={img.id}
                src={img.data}
                alt="Attached"
                className="message-image"
              />
            ))}
          </div>
        )}

        {/* Thinking blocks */}
        {thinking && thinking.map((block) => (
          <ThinkingBlock key={block.id} block={block} />
        ))}

        {/* Task list */}
        {tasks && tasks.length > 0 && <TaskList tasks={tasks} />}

        {/* Tool activities */}
        {toolActivities && toolActivities.map((activity) => (
          <ToolActivityBlock key={activity.id} activity={activity} />
        ))}

        {/* Message content */}
        {content && (
          <div className="message-text">
            {isUser ? (
              <p>{content}</p>
            ) : (
              <ReactMarkdown
                remarkPlugins={[remarkGfm]}
                components={{
                  table: ({ children }) => (
                    <div className="table-wrapper">
                      <table>{children}</table>
                    </div>
                  ),
                  th: ({ children }) => <th>{children}</th>,
                  td: ({ children }) => <td>{children}</td>,
                  a: ({ href, children }) => (
                    <a href={href} target="_blank" rel="noopener noreferrer">
                      {children}
                    </a>
                  ),
                }}
              >
                {content}
              </ReactMarkdown>
            )}
          </div>
        )}
      </div>
    </div>
  );
};

// Thinking Block Component
interface ThinkingBlockProps {
  block: ThinkingBlockType;
}

const ThinkingBlock: React.FC<ThinkingBlockProps> = ({ block }) => {
  const [isExpanded, setIsExpanded] = useState(!block.isCollapsed);

  const duration = block.endTime
    ? Math.round((block.endTime - block.startTime) / 1000)
    : null;

  return (
    <div className="thinking-block">
      <div
        className="thinking-header"
        onClick={() => setIsExpanded(!isExpanded)}
      >
        <span className="thinking-label">
          <Sparkles size={14} />
          {duration !== null ? `Thought for ${duration}s` : 'Thinking...'}
        </span>
        <ChevronDown
          size={16}
          className={`chevron ${isExpanded ? 'expanded' : ''}`}
        />
      </div>
      {isExpanded && (
        <div className="thinking-content">
          {block.content || block.summary}
        </div>
      )}
    </div>
  );
};

// Streaming Thinking Component
interface StreamingThinkingProps {
  content: string;
  startTime: number;
}

export const StreamingThinking: React.FC<StreamingThinkingProps> = ({
  content,
  startTime,
}) => {
  const elapsed = Math.round((Date.now() - startTime) / 1000);

  return (
    <div className="thinking-block">
      <div className="thinking-header">
        <span className="thinking-label">
          <Loader size={14} className="tool-activity-icon running" />
          <span className="text-shimmer">Thinking ({elapsed}s)</span>
        </span>
      </div>
      {content && (
        <div className="thinking-streaming">
          {content.slice(-500)}
        </div>
      )}
    </div>
  );
};

// Task List Component
interface TaskListProps {
  tasks: Task[];
}

const TaskList: React.FC<TaskListProps> = ({ tasks }) => {
  const [isExpanded, setIsExpanded] = useState(true);
  const completed = tasks.filter((t) => t.status === 'completed').length;

  return (
    <div className="task-list">
      <div
        className="task-list-header"
        onClick={() => setIsExpanded(!isExpanded)}
      >
        <span className="task-list-title">
          {completed} of {tasks.length} Tasks
        </span>
        <ChevronDown
          size={16}
          className={`chevron ${isExpanded ? 'expanded' : ''}`}
        />
      </div>
      {isExpanded && (
        <div className="task-list-items">
          {tasks.map((task) => (
            <div
              key={task.id}
              className={`task-item ${task.status}`}
            >
              <div className={`task-icon ${task.status}`}>
                {task.status === 'completed' && <Check size={12} />}
                {task.status === 'in_progress' && <Loader size={12} />}
              </div>
              <span className="task-description">{task.description}</span>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

// Tool Activity Block Component
interface ToolActivityBlockProps {
  activity: ToolActivityType;
}

const ToolActivityBlock: React.FC<ToolActivityBlockProps> = ({ activity }) => {
  const [isExpanded, setIsExpanded] = useState(!activity.isCollapsed);

  const duration = activity.endTime
    ? Math.round((activity.endTime - activity.startTime) / 1000)
    : null;

  return (
    <div className="tool-activity">
      <div
        className="tool-activity-header"
        onClick={() => setIsExpanded(!isExpanded)}
      >
        {activity.status === 'running' ? (
          <Loader size={14} className="tool-activity-icon running" />
        ) : (
          <Check size={14} className="tool-activity-icon" />
        )}
        <span className="tool-activity-text">
          {activity.description}
        </span>
        {duration !== null && (
          <span className="tool-activity-duration">{duration}s</span>
        )}
      </div>
    </div>
  );
};

// Thinking Indicator (simple)
export const ThinkingIndicator: React.FC = () => {
  return (
    <div className="message">
      <div className="message-avatar assistant">
        <Sparkles size={14} />
      </div>
      <div className="message-content">
        <div className="thinking-block">
          <div className="thinking-header">
            <span className="thinking-label">
              <Loader size={14} className="tool-activity-icon running" />
              <span className="text-shimmer">Thinking...</span>
            </span>
          </div>
        </div>
      </div>
    </div>
  );
};
