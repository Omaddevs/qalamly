// The pane's scroll box. Office 2016/2019 host the IE11 pane without page scrolling (the window
// itself never scrolls there), so #root is the box that scrolls: main.ts's CSS gives html and body
// overflow: hidden and #root overflow-y: auto. Scroll through these, never through window.

export const pane = (): HTMLElement => document.getElementById("root") || document.documentElement;

/** Scroll the pane to y (0 = top; a large number = the end). */
export function scrollPane(y: number) {
  const p = pane();
  p.scrollTop = Math.max(0, Math.min(y, p.scrollHeight));
}

export const scrollPaneEnd = () => scrollPane(pane().scrollHeight);

/** Whether the pane is scrolled to (near) its end. */
export function paneAtEnd(slack = 80): boolean {
  const p = pane();
  return p.scrollHeight - p.clientHeight - p.scrollTop < slack;
}
