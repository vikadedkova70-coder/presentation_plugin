/** Общие элементы интерфейса панели: бейджи, блоки статуса, диалоги, форматирование. */

export type StatusTone = "info" | "success" | "error" | "warning";

export function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  className?: string,
  text?: string
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

export function button(
  label: string,
  className: string,
  onClick: (control: HTMLButtonElement) => void,
  options: { type?: "button" | "submit"; ariaLabel?: string } = {}
): HTMLButtonElement {
  const control = el("button", className, label);
  control.type = options.type ?? "button";
  if (options.ariaLabel) control.setAttribute("aria-label", options.ariaLabel);
  control.onclick = () => onClick(control);
  return control;
}

export function spinner(className = "spinner"): HTMLSpanElement {
  const node = el("span", className);
  node.setAttribute("aria-hidden", "true");
  return node;
}

export interface StatusBox {
  root: HTMLDivElement;
  set(tone: StatusTone, text: string, extra?: Node | null): void;
  clear(): void;
}

/** Блок статуса/ошибки. Ошибки озвучиваются как alert, остальное — как status. */
export function statusBox(className = "status-box"): StatusBox {
  const root = el("div", `${className} hidden`);
  const message = el("p");
  root.append(message);
  const set: StatusBox["set"] = (tone, text, extra) => {
    root.className = `${className} ${tone}`;
    root.setAttribute("role", tone === "error" ? "alert" : "status");
    message.textContent = text;
    if (extra) message.append(extra);
    root.classList.remove("hidden");
  };
  const clear = () => {
    message.textContent = "";
    root.className = `${className} hidden`;
  };
  return { root, set, clear };
}

export function badge(
  text: string,
  tone: "neutral" | "accent" | "success" | "error" | "warning"
): HTMLSpanElement {
  return el("span", `badge badge-${tone}`, text);
}

export function formatDateTime(value: string | null | undefined): string {
  if (!value) return "";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "";
  return date.toLocaleString("ru-RU", {
    day: "2-digit",
    month: "2-digit",
    year: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

export function formatSize(bytes: number | null | undefined): string {
  if (bytes == null || bytes <= 0) return "";
  if (bytes < 1024) return `${bytes} Б`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(1)} КБ`;
  return `${(kb / 1024).toFixed(1)} МБ`;
}

export function roleLabel(role: "member" | "admin"): string {
  return role === "admin" ? "Администратор" : "Участник";
}

const FOCUSABLE =
  'button:not(:disabled), [href], input:not(:disabled), textarea:not(:disabled), select:not(:disabled), [tabindex]:not([tabindex="-1"])';

export interface ConfirmOptions {
  title: string;
  message: string;
  confirmLabel: string;
  cancelLabel?: string;
  tone?: "danger" | "default";
  /** Дополнительное действие в теле диалога (например, «Повторить» после ошибки). */
  body?: Node;
}

/**
 * Модальное подтверждение. Возвращает промис: true — подтверждено.
 * Фокус переводится в диалог и возвращается на элемент-источник.
 */
export function confirmDialog(options: ConfirmOptions): Promise<boolean> {
  const previouslyFocused = document.activeElement as HTMLElement | null;
  const overlay = el("div", "dialog-overlay");
  const dialog = el("div", "dialog");
  dialog.setAttribute("role", "dialog");
  dialog.setAttribute("aria-modal", "true");
  dialog.setAttribute("aria-labelledby", "dialog-title");

  const title = el("h3", "dialog-title", options.title);
  title.id = "dialog-title";
  const message = el("p", "dialog-message", options.message);

  const actions = el("div", "dialog-actions");
  const cancel = button(options.cancelLabel ?? "Отмена", "ms-button-secondary", () =>
    closeDialog(false)
  );
  const confirm = button(
    options.confirmLabel,
    options.tone === "danger" ? "ms-button-danger" : "ms-button-primary dialog-primary",
    () => closeDialog(true)
  );

  dialog.append(title, message);
  if (options.body) dialog.append(options.body);
  actions.append(cancel, confirm);
  dialog.append(actions);
  overlay.append(dialog);
  document.body.append(overlay);

  const focusables = () => Array.from(dialog.querySelectorAll<HTMLElement>(FOCUSABLE));

  let closeDialog: (answer: boolean) => void = () => undefined;

  const onKeyDown = (event: KeyboardEvent) => {
    if (event.key === "Escape") {
      event.preventDefault();
      closeDialog(false);
      return;
    }
    if (event.key !== "Tab") return;
    const items = focusables();
    if (items.length === 0) return;
    const first = items[0];
    const last = items[items.length - 1];
    if (event.shiftKey && document.activeElement === first) {
      event.preventDefault();
      last.focus();
    } else if (!event.shiftKey && document.activeElement === last) {
      event.preventDefault();
      first.focus();
    }
  };

  return new Promise<boolean>((resolve) => {
    closeDialog = (answer: boolean) => {
      document.removeEventListener("keydown", onKeyDown, true);
      overlay.remove();
      previouslyFocused?.focus?.();
      resolve(answer);
    };

    document.addEventListener("keydown", onKeyDown, true);
    overlay.addEventListener("mousedown", (event) => {
      if (event.target === overlay) closeDialog(false);
    });
    (options.tone === "danger" ? cancel : confirm).focus();
  });
}

/** Скелетон списка карточек во время загрузки. */
export function skeletonCards(count = 3): HTMLElement {
  const list = el("div", "skeleton-list");
  list.setAttribute("aria-hidden", "true");
  for (let index = 0; index < count; index += 1) {
    const card = el("div", "skeleton-card");
    card.append(
      el("div", "skeleton-line skeleton-title"),
      el("div", "skeleton-line skeleton-text"),
      el("div", "skeleton-line skeleton-button")
    );
    list.append(card);
  }
  return list;
}

/** Пустое состояние: иконка, заголовок, подсказка и, при необходимости, действие. */
export function emptyState(title: string, hint?: string, action?: HTMLElement): HTMLElement {
  const box = el("div", "empty-state");
  const icon = el("div", "empty-icon");
  icon.setAttribute("aria-hidden", "true");
  icon.textContent = "▦";
  box.append(icon, el("p", "empty-title", title));
  if (hint) box.append(el("p", "empty-hint", hint));
  if (action) box.append(action);
  return box;
}

/** Группа кнопок «Повторить» + дополнительное действие для ошибок. */
export function errorActions(
  onRetry: () => void,
  extra?: { label: string; onClick: () => void }
): HTMLElement {
  const wrap = el("div", "inline-actions");
  wrap.append(button("Повторить", "ms-button-secondary", () => onRetry()));
  if (extra) wrap.append(button(extra.label, "ms-button-tertiary", extra.onClick));
  return wrap;
}
