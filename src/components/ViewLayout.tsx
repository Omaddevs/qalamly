import type { ReactNode } from "react";

export function ViewLayout({ title, children }: { title: string; children: ReactNode }) {
  return (
    <section className="qa-view" aria-label={title}>
      <h2 className="qa-view-title">{title}</h2>
      {children}
    </section>
  );
}
