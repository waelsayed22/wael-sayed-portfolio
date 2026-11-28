import React from 'react';
import { X, RefreshCw } from 'lucide-react';

export interface ToastItem {
  id: string;
  message: string;
  actionLabel?: string;
  onAction?: () => void;
}

interface ToastStackProps {
  toasts: ToastItem[];
  onDismiss: (id: string) => void;
}

export const ToastStack: React.FC<ToastStackProps> = ({ toasts, onDismiss }) => {
  if (toasts.length === 0) return null;

  return (
    <div className="toast-stack no-print" role="status" aria-live="polite">
      {toasts.map((toast) => (
        <div key={toast.id} className="toast-item">
          <span className="wrap-anywhere">{toast.message}</span>
          <div style={{ display: 'flex', alignItems: 'center', gap: '0.35rem', flexShrink: 0 }}>
            {toast.actionLabel && toast.onAction && (
              <button
                type="button"
                className="btn btn-primary"
                style={{ minHeight: '36px', paddingInline: '0.65rem', fontSize: '0.8rem' }}
                onClick={toast.onAction}
              >
                <RefreshCw size={14} aria-hidden="true" />
                {toast.actionLabel}
              </button>
            )}
            <button
              type="button"
              className="btn btn-ghost btn-icon"
              style={{ minWidth: '36px', minHeight: '36px' }}
              onClick={() => onDismiss(toast.id)}
              aria-label="Dismiss notification"
            >
              <X size={16} aria-hidden="true" />
            </button>
          </div>
        </div>
      ))}
    </div>
  );
};
