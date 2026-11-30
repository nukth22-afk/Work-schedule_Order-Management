import React from 'react';
import { Check, AlertCircle } from 'lucide-react';

export interface ToastState {
  id: number;
  message: string;
  variant: 'success' | 'error';
}

interface ToastProps {
  toast: ToastState | null;
}

export const Toast: React.FC<ToastProps> = ({ toast }) => {
  if (!toast) return null;

  return (
    <div
      role="status"
      aria-live="polite"
      className="fixed bottom-6 right-6 z-50 flex items-center gap-2.5 rounded-xl bg-slate-900 px-4 py-3 text-sm font-medium text-white shadow-lg transition-opacity duration-200"
    >
      {toast.variant === 'error' ? (
        <AlertCircle className="h-4 w-4 shrink-0 text-red-400" />
      ) : (
        <Check className="h-4 w-4 shrink-0 text-emerald-400" />
      )}
      <span>{toast.message}</span>
    </div>
  );
};
