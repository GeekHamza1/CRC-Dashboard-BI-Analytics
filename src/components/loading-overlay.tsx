export function LoadingOverlay({ label }: { label: string }) {
  return (
    <div
      role="status"
      aria-live="polite"
      aria-busy="true"
      className="fixed inset-0 z-[100] flex items-center justify-center bg-slate-950/25 p-4 backdrop-blur-md"
    >
      <div className="flex items-center gap-3 rounded-2xl border border-white/50 bg-white/90 px-5 py-4 shadow-xl backdrop-blur-xl dark:border-slate-700 dark:bg-slate-900/90">
        <div
          aria-hidden="true"
          className="h-5 w-5 animate-spin rounded-full border-2 border-slate-300 border-t-sky-600 dark:border-slate-600 dark:border-t-sky-400"
        />
        <span className="text-sm font-medium text-slate-700 dark:text-slate-200">{label}</span>
      </div>
    </div>
  );
}
