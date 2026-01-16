/**
 * TextShimmer Component
 *
 * Animated shimmer text effect for loading states
 */

import React from 'react';

interface TextShimmerProps {
  children: React.ReactNode;
  className?: string;
  duration?: number;
}

export function TextShimmer({ children, className = '', duration = 1.5 }: TextShimmerProps) {
  return (
    <span
      className={`text-shimmer ${className}`}
      style={{
        '--shimmer-duration': `${duration}s`,
      } as React.CSSProperties}
    >
      {children}
    </span>
  );
}

export default TextShimmer;
