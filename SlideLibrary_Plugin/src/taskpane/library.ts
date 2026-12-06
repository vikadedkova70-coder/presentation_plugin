import type { UserProfile } from "../api/auth_api";
import {
  deletePresentation,
  LibraryError,
  listLibrary,
  type LibraryItem,
} from "../api/library_api";
import { openLibraryPresentation } from "../office/open_presentation";
import { createAdminPanel } from "./admin";
import { createVersionHistory } from "./versions";
import {
  badge,
  button,
  confirmDialog,
  el,
  emptyState,
  formatSize,
  spinner,
  statusBox,
  skeletonCards,
} from "./ui";

const PAGE_SIZE = 20;

type ListState = "idle" | "loading" | "ready" | "empty" | "no-results" | "error";

export interface LibrarySection {
  setAvailable(role: UserProfile["role"] | null): void;
  refresh(): Promise<void>;
}

function tagChips(tags: string[], onPick?: (tag: string) => void): HTMLElement {
  const wrap = el("div", "tag-list");
  for (const tag of tags) {
    if (onPick) {
      const chip = button(tag, "tag-chip tag-chip-button", () => onPick(tag), {
        ariaLabel: `Фильтр по тегу ${tag}`,
      });
      wrap.append(chip);
    } else {
      wrap.append(el("span", "tag-chip", tag));
    }
  }
  return wrap;
}

function cardActions(
  item: LibraryItem,
  isAdmin: boolean,
  handlers: {
    onOpen: (control: HTMLButtonElement) => void;
    onDelete: () => void;
    refresh: () => Promise<void>;
  }
): HTMLElement {
  const actions = el("div", "card-actions");
  const open = button("Открыть в PowerPoint", "ms-button-primary card-primary", handlers.onOpen);
  open.disabled = Boolean(item.drive_unavailable_at);
  actions.append(open);

  const footer = el("div", "card-footer");
  footer.append(createVersionHistory(item, isAdmin, handlers.refresh));

  if (item.can_delete) {
    footer.append(
      button("Удалить", "card-delete", () => handlers.onDelete(), {
        ariaLabel: `Удалить презентацию ${item.title}`,
      })
    );
  }
  actions.append(footer);
  return actions;
}

function requestDelete(item: LibraryItem): Promise<boolean> {
  return confirmDialog({
    title: "Удалить презентацию?",
    message: `«${item.title}» вместе со всеми версиями будет перемещена в корзину Google Drive. Восстановить её в библиотеке из корзины нельзя.`,
    confirmLabel: "Удалить",
    cancelLabel: "Отмена",
    tone: "danger",
  });
}

/**
 * Раздел «Библиотека»: поиск, тег, карточки, история, удаление,
 * администрирование для admin.
 */
export function initializeLibrary(main: HTMLElement): LibrarySection {
  const panel = el("section", "library-section hidden");

  // Поиск и фильтр
  const searchForm = el("form", "library-search");
  searchForm.setAttribute("role", "search");
  const searchInput = el("input", "ms-input search-input");
  searchInput.type = "search";
  searchInput.placeholder = "Название или описание";
  searchInput.setAttribute("aria-label", "Поиск по названию и описанию");

  const tagSelect = el("select", "ms-input tag-select");
  tagSelect.setAttribute("aria-label", "Фильтр по тегу");
  const tagAllOption = el("option", "", "Все теги");
  tagAllOption.value = "";
  tagSelect.append(tagAllOption);

  const searchActions = el("div", "search-actions");
  const submit = button(
    "Найти",
    "ms-button-secondary",
    () => {
      offset = 0;
      void refresh();
    },
    { type: "submit" }
  );
  const reset = button("Сбросить", "ms-button-tertiary", () => {
    searchInput.value = "";
    tagSelect.value = "";
    offset = 0;
    void refresh();
  });
  reset.hidden = true;
  searchActions.append(submit, reset);
  searchForm.append(searchInput, tagSelect, searchActions);
  searchForm.onsubmit = (event) => {
    event.preventDefault();
    offset = 0;
    void refresh();
  };
  searchInput.addEventListener("input", () => {
    reset.hidden = !(searchInput.value || tagSelect.value);
  });
  tagSelect.addEventListener("change", () => {
    reset.hidden = !(searchInput.value || tagSelect.value);
    offset = 0;
    void refresh();
  });

  const listStatus = statusBox("library-status");
  const listEl = el("ul", "card-list");
  const results = el("div", "library-results");
  const pager = el("div", "pager");
  const previous = button("Назад", "ms-button-secondary", () => {
    offset = Math.max(0, offset - PAGE_SIZE);
    void refresh();
  });
  const next = button("Далее", "ms-button-secondary", () => {
    offset += PAGE_SIZE;
    void refresh();
  });
  const counter = el("span", "pager-counter");
  pager.append(previous, counter, next);
  results.append(listEl, pager);

  const adminHost = el("div", "admin-host");
  panel.append(searchForm, listStatus.root, results, adminHost);
  main.append(panel);

  let role: UserProfile["role"] | null = null;
  let offset = 0;
  let query = "";
  let selectedTag = "";
  let request: AbortController | undefined;
  let accessGeneration = 0;
  let lastPage: { items: LibraryItem[]; total: number } | null = null;
  let adminRendered = false;
  let deleting = false;

  function setState(next: ListState): void {
    panel.dataset.state = next;
  }

  function setSearchEnabled(enabled: boolean): void {
    searchForm.classList.toggle("hidden", !enabled);
    results.classList.toggle("hidden", !enabled);
    listStatus.root.classList.toggle("hidden", enabled);
    if (!enabled) listStatus.clear();
  }

  function syncTags(items: LibraryItem[]): void {
    const tags = new Set<string>();
    for (const item of items) for (const tag of item.tags) tags.add(tag);
    if (selectedTag) tags.add(selectedTag);
    const options = [...tags].sort((a, b) => a.localeCompare(b, "ru"));
    tagSelect.replaceChildren(tagAllOption);
    tagAllOption.textContent = options.length ? "Все теги" : "Нет тегов";
    for (const tag of options) {
      const option = el("option", "", tag);
      option.value = tag;
      tagSelect.append(option);
    }
    tagSelect.value = selectedTag;
    reset.hidden = !(searchInput.value || tagSelect.value);
  }

  function renderCard(item: LibraryItem): HTMLLIElement {
    const card = el("li", "card");
    card.dataset.presentationId = String(item.presentation_id);

    const head = el("div", "card-head");
    const title = el("h3", "card-title", item.title);
    title.title = item.title;
    head.append(title, el("span", "version-badge", `v${item.version_number}`));
    card.append(head);

    if (item.description) card.append(el("p", "card-description", item.description));
    if (item.tags.length > 0) {
      card.append(
        tagChips(item.tags, (tag) => {
          selectedTag = tag;
          offset = 0;
          void refresh();
        })
      );
    }

    const meta = el("div", "card-meta");
    const size = formatSize(item.size_bytes);
    if (size) meta.append(el("span", "", size));
    if (item.drive_unavailable_at) meta.append(badge("Файл недоступен", "warning"));
    if (meta.childElementCount > 0) card.append(meta);

    const actions = cardActions(item, role === "admin", {
      refresh,
      onOpen: (control) => void openItem(control, item),
      onDelete: () => void removeItem(item),
    });
    card.append(actions);
    return card;
  }

  async function openItem(control: HTMLButtonElement, item: LibraryItem): Promise<void> {
    control.disabled = true;
    const label = control.textContent;
    control.textContent = "Открываем…";
    listStatus.clear();
    try {
      const result = await openLibraryPresentation(item);
      listStatus.set(
        "success",
        result === "opened"
          ? `«${item.title}» открыта редактируемой копией.`
          : `«${item.title}» скачивается как PPTX.`
      );
    } catch (error) {
      if (error instanceof LibraryError && error.status === 404) {
        await refresh();
        listStatus.set(
          "warning",
          "Файл больше недоступен: активная версия удалена из Drive. Список обновлён.",
          button("Обновить список", "ms-button-secondary", () => void refresh())
        );
      } else if (error instanceof LibraryError && error.status === 502) {
        listStatus.set(
          "error",
          "Google Drive временно недоступен. Повторите позже.",
          button("Повторить", "ms-button-secondary", () => void openItem(control, item))
        );
      } else {
        listStatus.set(
          "error",
          error instanceof Error ? error.message : "Не удалось открыть презентацию."
        );
      }
    } finally {
      control.disabled = false;
      control.textContent = label;
    }
  }

  async function removeItem(item: LibraryItem): Promise<void> {
    if (deleting || role === null) return;
    deleting = true;
    const generation = accessGeneration;
    try {
      if (!(await requestDelete(item)) || generation !== accessGeneration) return;
      listStatus.set("info", "Удаляем презентацию…", spinner("spinner spinner-inline"));
      await deletePresentation(item.presentation_id);
      await refresh();
      if (generation === accessGeneration) {
        listStatus.set(
          "success",
          `«${item.title}» удалена. Все версии перенесены в корзину Drive.`
        );
      }
    } catch (error) {
      if (generation !== accessGeneration) return;
      listStatus.set(
        "error",
        error instanceof LibraryError && error.status === 403
          ? "Удалять эту презентацию может только администратор."
          : "Не удалось удалить презентацию. Попробуйте позже.",
        button("Повторить", "ms-button-secondary", () => void removeItem(item))
      );
    } finally {
      deleting = false;
    }
  }

  function renderEmpty(emptyKind: "empty" | "no-results"): void {
    listEl.replaceChildren();
    pager.hidden = true;
    if (emptyKind === "no-results") {
      listEl.append(
        emptyState(
          "Ничего не нашлось",
          "Измените запрос или сбросьте фильтры.",
          button("Сбросить фильтры", "ms-button-secondary", () => {
            searchInput.value = "";
            tagSelect.value = selectedTag;
            selectedTag = "";
            offset = 0;
            void refresh();
          })
        )
      );
      setState("no-results");
    } else {
      listEl.append(
        emptyState(
          "Библиотека пока пуста",
          "Экспортируйте открытую презентацию или загрузите файлы — они появятся здесь."
        )
      );
      setState("empty");
    }
  }

  async function refresh(): Promise<void> {
    if (role === null) return;
    request?.abort();
    const current = new AbortController();
    request = current;
    const generation = accessGeneration;
    query = searchInput.value.trim();
    previous.disabled = next.disabled = true;

    setState("loading");
    listStatus.clear();
    listEl.replaceChildren(skeletonCards(3));
    pager.hidden = true;
    syncTags(lastPage?.items ?? []);

    try {
      const page = await listLibrary(query, selectedTag, PAGE_SIZE, offset, current.signal);
      if (current.signal.aborted || generation !== accessGeneration) return;
      lastPage = page;

      if (offset > 0 && page.items.length === 0) {
        offset = Math.max(0, Math.ceil(page.total / PAGE_SIZE) - 1) * PAGE_SIZE;
        return refresh();
      }

      syncTags(page.items);

      if (page.total === 0) {
        renderEmpty(query || selectedTag ? "no-results" : "empty");
        return;
      }

      listEl.replaceChildren(...page.items.map(renderCard));
      pager.hidden = page.total <= PAGE_SIZE;
      previous.disabled = offset === 0;
      next.disabled = offset + PAGE_SIZE >= page.total;
      const from = offset + 1;
      const to = offset + page.items.length;
      counter.textContent = `${from}–${to} из ${page.total}`;
      setState("ready");
    } catch (error) {
      if (current.signal.aborted || generation !== accessGeneration) return;
      setState("error");
      listEl.replaceChildren();
      listStatus.set(
        "error",
        error instanceof Error ? error.message : "Не удалось загрузить библиотеку.",
        button("Повторить", "ms-button-secondary", () => void refresh())
      );
      if (error instanceof LibraryError && error.status === 401) setAvailable(null);
    }
  }

  function setAvailable(nextRole: UserProfile["role"] | null): void {
    accessGeneration++;
    role = nextRole;
    panel.hidden = nextRole === null;
    panel.classList.remove("hidden");
    request?.abort();
    listEl.replaceChildren();
    listStatus.clear();
    offset = 0;
    lastPage = null;

    if (nextRole === null) {
      setState("idle");
      setSearchEnabled(false);
      adminHost.replaceChildren();
      adminRendered = false;
      return;
    }

    setSearchEnabled(true);
    if (nextRole === "admin") {
      if (!adminRendered) {
        adminHost.replaceChildren(createAdminPanel(refresh));
        adminRendered = true;
      }
    } else {
      adminHost.replaceChildren();
      adminRendered = false;
    }

    void refresh();
  }

  return { refresh, setAvailable };
}
