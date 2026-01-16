/**
 * Code Block Component with Syntax Highlighting
 *
 * Features:
 * - Syntax highlighting for multiple languages
 * - Copy to clipboard button
 * - Language label
 * - Dark/Light theme support
 */

import React, { useState, useCallback } from 'react';
import { Prism as SyntaxHighlighter } from 'react-syntax-highlighter';
import { oneDark, oneLight } from 'react-syntax-highlighter/dist/esm/styles/prism';
import { Copy, Check } from 'lucide-react';
import { useSettingsStore } from '../../store/settingsStore';

interface CodeBlockProps {
  children: string;
  language?: string;
  inline?: boolean;
}

// Custom dark theme
const darkTheme = {
  ...oneDark,
  'pre[class*="language-"]': {
    ...oneDark['pre[class*="language-"]'],
    background: '#1a1a1a',
    margin: 0,
    padding: '12px',
    borderRadius: '0 0 8px 8px',
    fontSize: '13px',
    lineHeight: '1.5',
  },
  'code[class*="language-"]': {
    ...oneDark['code[class*="language-"]'],
    background: 'transparent',
    fontSize: '13px',
    lineHeight: '1.5',
  },
};

// Custom light theme
const lightTheme = {
  ...oneLight,
  'pre[class*="language-"]': {
    ...oneLight['pre[class*="language-"]'],
    background: '#f3f4f6',
    margin: 0,
    padding: '12px',
    borderRadius: '0 0 8px 8px',
    fontSize: '13px',
    lineHeight: '1.5',
  },
  'code[class*="language-"]': {
    ...oneLight['code[class*="language-"]'],
    background: 'transparent',
    fontSize: '13px',
    lineHeight: '1.5',
  },
};

// Language display names
const languageNames: Record<string, string> = {
  js: 'JavaScript',
  javascript: 'JavaScript',
  ts: 'TypeScript',
  typescript: 'TypeScript',
  tsx: 'TSX',
  jsx: 'JSX',
  python: 'Python',
  py: 'Python',
  sql: 'SQL',
  json: 'JSON',
  html: 'HTML',
  css: 'CSS',
  bash: 'Bash',
  shell: 'Shell',
  powershell: 'PowerShell',
  vba: 'VBA',
  excel: 'Excel Formula',
  markdown: 'Markdown',
  md: 'Markdown',
  yaml: 'YAML',
  yml: 'YAML',
  xml: 'XML',
  csharp: 'C#',
  cs: 'C#',
  java: 'Java',
  cpp: 'C++',
  c: 'C',
  go: 'Go',
  rust: 'Rust',
  ruby: 'Ruby',
  php: 'PHP',
  swift: 'Swift',
  kotlin: 'Kotlin',
};

export function CodeBlock({ children, language, inline }: CodeBlockProps) {
  const [copied, setCopied] = useState(false);
  const { theme } = useSettingsStore();

  const handleCopy = useCallback(async () => {
    try {
      await navigator.clipboard.writeText(children);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch (err) {
      console.error('Failed to copy:', err);
    }
  }, [children]);

  // Inline code
  if (inline) {
    return (
      <code className="inline-code">
        {children}
      </code>
    );
  }

  const displayLanguage = language ? (languageNames[language.toLowerCase()] || language) : 'Code';
  const syntaxLanguage = language?.toLowerCase() || 'text';
  const currentTheme = theme === 'dark' ? darkTheme : lightTheme;
  const bgColor = theme === 'dark' ? '#1a1a1a' : '#f3f4f6';
  const lineNumberColor = theme === 'dark' ? '#555' : '#9ca3af';

  return (
    <div className="code-block">
      <div className="code-header">
        <span className="code-language">{displayLanguage}</span>
        <button className="code-copy-btn" onClick={handleCopy} title="Kopiraj">
          {copied ? <Check size={14} /> : <Copy size={14} />}
          <span>{copied ? 'Kopirano!' : 'Kopiraj'}</span>
        </button>
      </div>
      <SyntaxHighlighter
        language={syntaxLanguage}
        style={currentTheme}
        customStyle={{
          margin: 0,
          background: bgColor,
        }}
        showLineNumbers={children.split('\n').length > 3}
        lineNumberStyle={{
          minWidth: '2.5em',
          paddingRight: '1em',
          color: lineNumberColor,
          userSelect: 'none',
        }}
      >
        {children.trim()}
      </SyntaxHighlighter>
    </div>
  );
}

// Inline code component for simple code snippets
export function InlineCode({ children }: { children: React.ReactNode }) {
  return <code className="inline-code">{children}</code>;
}

export default CodeBlock;
