import type { UserProfile } from "../api/auth_api";
import { createAdminPanel, createVersionHistory } from "./versions";
import {
  deletePresentation,
  LibraryError,
  listLibrary,
  type LibraryItem,
} from "../api/library_api";
import { openLibraryPresentation } from "../office/open_presentation";

const PAGE_SIZE = 20;

function button(label: string, action: () => void): HTMLButtonElement {
  const element = document.createElement("button");
  element.type = "button";
  element.textContent = label;
  element.onclick = action;
  return element;
}

export function initializeLibrary(main: HTMLElement) {
  const panel = document.createElement("section");
  panel.hidden = true;
  const title = document.createElement("h2");
  title.textContent = "Библиотека";
  const filters = document.createElement("form");
  const search = document.createElement("input");
  search.type = "search";
  search.placeholder = "Название или описание";
  search.setAttribute("aria-label", "Поиск по библиотеке");
  const tag = document.createElement("input");
  tag.placeholder = "Тег";
  tag.setAttribute("aria-label", "Фильтр по тегу");
  const submit = document.createElement("button");
  submit.textContent = "Найти";
  filters.append(search, tag, submit);

  const status = document.createElement("p");
  status.setAttribute("role", "status");
  const list = document.createElement("ul");
  const previous = button("Назад", () => {
    offset -= PAGE_SIZE;
    void refresh();
  });
  const next = button("Далее", () => {
    offset += PAGE_SIZE;
    void refresh();
  });
  const reload = button("Обновить", () => void refresh());
  const admin = document.createElement("div");
  panel.append(title, filters, status, list, previous, next, reload, admin);
  main.append(panel);

  let role: UserProfile["role"] | null = null;
  let offset = 0;
  let query = "";
  let selectedTag = "";
  let request: AbortController | undefined;
  let accessGeneration = 0;

  filters.onsubmit = (event) => {
    event.preventDefault();
    query = search.value.trim();
    selectedTag = tag.value.trim();
    offset = 0;
    void refresh();
  };

  function renderItem(item: LibraryItem): HTMLLIElement {
    const row = document.createElement("li");
    const text = document.createElement("p");
    text.textContent = [item.title, item.description, item.tags.join(", ")]
      .filter(Boolean)
      .join(" · ");
    const open = button(
      "Открыть в PowerPoint",
      () =>
        void runAction(open, async () => {
          const result = await openLibraryPresentation(item);
          return result === "opened" ? "Открыта редактируемая копия." : "Началось скачивание PPTX.";
        })
    );
    row.append(text, open);
    if (item.can_delete) {
      const remove = button("Удалить", () => {
        if (!window.confirm(`Удалить «${item.title}» со всеми версиями?`)) return;
        void runAction(remove, async () => {
          await deletePresentation(item.presentation_id);
          await refresh();
          return "Презентация удалена.";
        });
      });
      row.append(remove);
    }
    row.append(createVersionHistory(item, role === "admin", refresh));
    return row;
  }

  async function runAction(
    control: HTMLButtonElement,
    action: () => Promise<string>
  ): Promise<void> {
    const generation = accessGeneration;
    control.disabled = true;
    try {
      const message = await action();
      if (generation === accessGeneration) status.textContent = message;
    } catch (error) {
      if (generation !== accessGeneration) return;
      if (error instanceof LibraryError && error.status === 404) await refresh();
      if (generation === accessGeneration) {
        status.textContent =
          error instanceof Error ? error.message : "Не удалось выполнить действие.";
      }
    } finally {
      control.disabled = false;
    }
  }

  async function refresh(): Promise<void> {
    if (panel.hidden) return;
    request?.abort();
    const current = new AbortController();
    request = current;
    previous.disabled = next.disabled = true;
    status.textContent = "Загрузка каталога…";
    try {
      const result = await listLibrary(query, selectedTag, PAGE_SIZE, offset, current.signal);
      if (current.signal.aborted) return;
      if (offset > 0 && result.items.length === 0) {
        offset = Math.max(0, Math.ceil(result.total / PAGE_SIZE) - 1) * PAGE_SIZE;
        return refresh();
      }
      list.replaceChildren(...result.items.map(renderItem));
      previous.disabled = offset === 0;
      next.disabled = offset + PAGE_SIZE >= result.total;
      status.textContent = result.total ? `Найдено: ${result.total}` : "Презентаций не найдено.";
    } catch (error) {
      if (!current.signal.aborted) {
        status.textContent =
          error instanceof Error ? error.message : "Не удалось загрузить каталог.";
      }
    }
  }

  function setAvailable(nextRole: UserProfile["role"] | null): void {
    accessGeneration++;
    role = nextRole;
    panel.hidden = role === null;
    admin.replaceChildren(...(role === "admin" ? [createAdminPanel(refresh)] : []));
    request?.abort();
    list.replaceChildren();
    offset = 0;
    if (role) void refresh();
  }

  return { refresh, setAvailable };
}
