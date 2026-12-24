import { AlertCircle, CheckCircle2, Info } from 'lucide-react';

export interface ToastItem {
  id: number;
  message: string;
  tone: 'info' | 'success' | 'error';
}

export function ToastList({ toasts }: { toasts: ToastItem[] }) {
  if (toasts.length === 0) return null;
  return (
    <div className="no-print fixed bottom-18 md:bottom-5 left-1/2 -translate-x-1/2 z-[100] flex flex-col items-center gap-2 pointer-events-none px-4">
      {toasts.map((t) => {
        const toneCls =
          t.tone === 'success'
            ? 'bg-[#0B5A2F] text-white'
            : t.tone === 'error'
              ? 'bg-[#991B1B] text-white'
              : 'bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900';
        const Icon = t.tone === 'success' ? CheckCircle2 : t.tone === 'error' ? AlertCircle : Info;
        return (
          <div
            key={t.id}
            className={`px-4 py-2 rounded-lg shadow-lg text-xs font-medium flex items-center gap-2 whitespace-nowrap ${toneCls}`}
          >
            <Icon className="w-3.5 h-3.5 shrink-0" />
            <span>{t.message}</span>
          </div>
        );
      })}
    </div>
  );
}
