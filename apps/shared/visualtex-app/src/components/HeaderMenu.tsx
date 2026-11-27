// A category button of a toolbar (2026-11-27, the user's rule: similar features under one button that says what it
// is): icon, short label and ▾; its menu holds the category's actions, switches and choices. The menu floats on the
// body (no toolbar clips it) and opens below the button, or above it in the lower half of the window (the docks).
import { useEffect, useLayoutEffect, useRef, useState, type CSSProperties, type ReactNode } from "react";
import { createPortal } from "react-dom";
import { ArrowLeft, Check, ChevronDown, ChevronRight } from "lucide-react";

export type HeaderMenuItem =
  | { kind: "action"; id: string; label: string; icon?: ReactNode; shortcut?: string; disabled?: boolean; onSelect: () => void }
  | { kind: "check"; id: string; label: string; icon?: ReactNode; shortcut?: string; checked: boolean; disabled?: boolean; onSelect: () => void }
  | { kind: "radio"; id: string; label: string; icon?: ReactNode; shortcut?: string; checked: boolean; disabled?: boolean; onSelect: () => void }
  /** opens a panel in the menu (a picker, a form), with a way back to the list */
  | { kind: "panel"; id: string; label: string; icon?: ReactNode; value?: string; render: (close: () => void) => ReactNode }
  | { kind: "section"; id: string; label: string }
  | { kind: "divider"; id: string };

export function HeaderMenu({
  id,
  icon,
  label,
  title,
  items,
  active = false,
  align = "end",
  className,
}: {
  /** data-header-menu value (tests, styles); the menu carries data-header-menu-popover */
  id: string;
  icon: ReactNode;
  label: string;
  /** tooltip: the label, and a shortcut if the category has one */
  title?: string;
  items: HeaderMenuItem[];
  /** something of the category is on (a mode, a panel): the button shows it */
  active?: boolean;
  /** which edge of the button the menu lines up with */
  align?: "start" | "end";
  className?: string;
}) {
  const [open, setOpen] = useState(false);
  const [place, setPlace] = useState<CSSProperties | null>(null);
  const [panel, setPanel] = useState<string | null>(null);
  const rootRef = useRef<HTMLDivElement>(null);
  const popoverRef = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    if (!open) {
      setPlace(null);
      setPanel(null);
      return;
    }
    const update = () => {
      const rect = rootRef.current?.getBoundingClientRect();
      if (!rect) return;
      const above = rect.top > window.innerHeight / 2;
      const next: CSSProperties = { position: "fixed" };
      if (above) next.bottom = Math.max(8, window.innerHeight - rect.top + 6);
      else next.top = rect.bottom + 6;
      if (align === "end") next.right = Math.max(8, window.innerWidth - rect.right);
      else next.left = Math.max(8, rect.left);
      next.maxHeight = Math.max(120, (above ? rect.top : window.innerHeight - rect.bottom) - 16);
      setPlace(next);
    };
    update();
    window.addEventListener("resize", update);
    return () => window.removeEventListener("resize", update);
  }, [open, align, panel]);

  useEffect(() => {
    if (!open) return;
    const close = (event: PointerEvent) => {
      const target = event.target;
      if (target instanceof Node && (rootRef.current?.contains(target) || popoverRef.current?.contains(target))) return;
      setOpen(false);
    };
    const closeFromKey = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      event.stopPropagation();
      if (panel) setPanel(null);
      else setOpen(false);
    };
    document.addEventListener("pointerdown", close, true);
    document.addEventListener("keydown", closeFromKey, true);
    return () => {
      document.removeEventListener("pointerdown", close, true);
      document.removeEventListener("keydown", closeFromKey, true);
    };
  }, [open, panel]);

  const close = () => setOpen(false);
  const select = (run: () => void) => {
    setOpen(false);
    run();
  };

  const renderItem = (item: HeaderMenuItem) => {
    if (item.kind === "divider") return <div key={item.id} className="header-menu-divider" role="separator" />;
    if (item.kind === "section") return <div key={item.id} className="header-menu-section">{item.label}</div>;
    if (item.kind === "panel") {
      return (
        <button
          key={item.id}
          type="button"
          role="menuitem"
          aria-haspopup="true"
          className="header-menu-item is-panel"
          data-header-menu-item={item.id}
          onMouseDown={(event) => event.preventDefault()}
          onClick={() => setPanel(item.id)}
        >
          <span className="header-menu-item-icon" aria-hidden="true">{item.icon}</span>
          <span className="header-menu-item-label">{item.label}</span>
          {item.value ? <span className="header-menu-item-value">{item.value}</span> : <span />}
          <ChevronRight className="header-menu-item-check" size={14} aria-hidden="true" />
        </button>
      );
    }
    const checkable = item.kind !== "action";
    // a radio without an icon shows its check where the icon goes
    const checkInIconSlot = item.kind === "radio" && !item.icon;
    return (
      <button
        key={item.id}
        type="button"
        role={item.kind === "radio" ? "menuitemradio" : checkable ? "menuitemcheckbox" : "menuitem"}
        aria-checked={checkable ? item.checked : undefined}
        className={
          "header-menu-item" +
          (item.kind === "radio" ? " is-radio" : "") +
          (checkInIconSlot ? " has-check-in-icon" : "") +
          (checkable && item.checked ? " is-checked" : "")
        }
        disabled={item.disabled}
        data-header-menu-item={item.id}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => select(item.onSelect)}
      >
        <span className="header-menu-item-icon" aria-hidden="true">
          {checkInIconSlot ? (item.checked ? <Check size={14} /> : null) : item.icon}
        </span>
        <span className="header-menu-item-label">{item.label}</span>
        {item.shortcut ? <kbd className="header-menu-item-shortcut">{item.shortcut}</kbd> : null}
        {checkable && !checkInIconSlot ? (
          <span className="header-menu-item-check" aria-hidden="true">{item.checked ? <Check size={14} /> : null}</span>
        ) : null}
      </button>
    );
  };

  const openPanel = panel ? items.find((item) => item.id === panel) : undefined;
  return (
    <div ref={rootRef} className={"header-menu" + (className ? " " + className : "")} data-header-menu={id}>
      <button
        type="button"
        className={"header-menu-trigger" + (open ? " is-open" : "") + (active ? " is-active" : "")}
        aria-haspopup="menu"
        aria-expanded={open}
        title={title ?? label}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => setOpen((value) => !value)}
      >
        <span className="header-menu-icon" aria-hidden="true">{icon}</span>
        <span className="header-menu-label">{label}</span>
        <ChevronDown className="header-menu-caret" size={12} strokeWidth={2.2} aria-hidden="true" />
      </button>
      {open && place
        ? createPortal(
            <div
              ref={popoverRef}
              className="header-menu-popover"
              role="menu"
              aria-label={label}
              data-header-menu-popover={id}
              style={place}
              // the editor keeps its caret: only the panels' fields take the focus
              onMouseDown={(event) => {
                if (!(event.target instanceof HTMLElement) || !event.target.closest("input, select, textarea")) event.preventDefault();
              }}
            >
              {openPanel && openPanel.kind === "panel" ? (
                <div className="header-menu-panel" data-header-menu-panel={openPanel.id}>
                  <button
                    type="button"
                    className="header-menu-panel-back"
                    onClick={() => setPanel(null)}
                  >
                    <ArrowLeft size={14} aria-hidden="true" />
                    <span>{openPanel.label}</span>
                  </button>
                  {openPanel.render(close)}
                </div>
              ) : (
                items.map(renderItem)
              )}
            </div>,
            document.body,
          )
        : null}
    </div>
  );
}
