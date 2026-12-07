// Small shared pieces: the error box, the pop-up message ("toast"), and the page header.
import { createContext, useCallback, useContext, useEffect, useState } from "react";
import type { ReactNode } from "react";

import { Icon } from "./icons";

export function Alert({ children }: { children: ReactNode }) {
  return (
    <div className="alert" role="alert">
      <Icon name="alert" />
      <span>{children}</span>
    </div>
  );
}

// --------------------------------------------------------------------------
// Toast: a short message at the bottom of the window ("Saved quiz.xlsx to Exams")
// --------------------------------------------------------------------------
type Notify = (message: string, error?: boolean) => void;
const ToastContext = createContext<Notify>(() => {});

export const useToast = () => useContext(ToastContext);

export function ToastProvider({ children }: { children: ReactNode }) {
  const [toast, setToast] = useState<{ message: string; error: boolean; id: number } | null>(null);
  const notify = useCallback<Notify>((message, error = false) => {
    if (message) setToast({ message, error, id: Date.now() });
  }, []);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), toast.error ? 6000 : 4000);
    return () => clearTimeout(t);
  }, [toast]);

  return (
    <ToastContext.Provider value={notify}>
      {children}
      {toast && <div key={toast.id} className={`toast show${toast.error ? " error" : ""}`} role="status">{toast.message}</div>}
    </ToastContext.Provider>
  );
}

export function PageHead({ title, intro, children }: { title: string; intro?: ReactNode; children?: ReactNode }) {
  return (
    <header className="page-head">
      <div className="page-title">
        <h1>{title}</h1>
        {intro && <p className="sub">{intro}</p>}
      </div>
      {children}
    </header>
  );
}
