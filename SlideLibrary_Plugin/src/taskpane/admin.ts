import {
  describeSyncError,
  listJournal,
  syncDrive,
  type JournalEntry,
  type SyncResult,
} from "../api/versions_api";
import { button, el, formatDateTime, formatSize, spinner, statusBox } from "./ui";
import { statusBadge } from "./versions";

const PAGE_SIZE = 20;

/** Бейджи журнала: отметка удаления важнее исторического статуса загрузки. */
function journalBadges(entry: JournalEntry): HTMLSpanElement[] {
  const badges: HTMLSpanElement[] = [];
  if (entry.deleted_at) badges.push(el("span", "badge badge-deleted", "Удалена"));
  if (entry.drive_unavailable_at) badges.push(el("span", "badge badge-warning", "Файл в корзине"));
  if (badges.length === 0) badges.push(statusBadge(entry.status));
  return badges;
}

function journalRow(entry: JournalEntry): HTMLLIElement {
  const row = el("li", `journal-row status-${entry.status}`);
  if (entry.deleted_at) row.classList.add("is-deleted");

  const head = el("div", "journal-head");
  const title = el("span", "journal-title", entry.title || entry.filename || "Без названия");
  const version = el("span", "version-number", `v${entry.version_number}`);
  head.append(title, version);
  row.append(head);

  const meta = el("div", "journal-meta");
  meta.append(el("span", "version-date", formatDateTime(entry.created_at)));
  const badges = el("span", "journal-badges");
  badges.append(...journalBadges(entry));
  meta.append(badges);
  const size = formatSize(entry.size_bytes);
  if (size) meta.append(el("span", "version-size", size));
  if ((entry.retry_count ?? 0) > 0)
    meta.append(el("span", "version-size", `повторов: ${entry.retry_count}`));
  row.append(meta);

  if (entry.error) {
    row.append(el("p", "journal-error", entry.error));
  }
  if (entry.drive_url && !entry.deleted_at) {
    const link = el("a", "link", "Открыть в Drive ↗");
    link.href = entry.drive_url;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    row.append(link);
  }
  return row;
}

function syncSummary(result: SyncResult): HTMLElement {
  const wrap = el("div", "sync-summary");
  const stats: Array<[string, number, string]> = [
    ["Импортировано", result.imported, "ok"],
    ["Дубликатов", result.duplicates, "neutral"],
    ["Недоступно", result.unavailable, "warn"],
    ["Ошибок", result.failed, "bad"],
  ];
  for (const [label, value, tone] of stats) {
    const cell = el("div", `sync-stat sync-${tone}`);
    cell.append(el("span", "sync-value", String(value)), el("span", "sync-label", label));
    wrap.append(cell);
  }
  return wrap;
}

/**
 * Раздел администрирования: синхронизация Drive и журнал загрузок.
 * Рендерится только для роли admin.
 */
export function createAdminPanel(refresh: () => Promise<void>): HTMLElement {
  const panel = el("section", "admin-panel");
  const title = el("h3", "section-title", "Администрирование");

  // --- Синхронизация Drive ---
  const syncCard = el("div", "admin-card");
  const syncHead = el("div", "admin-card-head");
  syncHead.append(el("h4", "admin-card-title", "Google Drive"));
  const syncHint = el(
    "p",
    "admin-card-hint",
    "Импортирует .pptx из серверной папки, которых ещё нет в библиотеке."
  );
  const syncBox = statusBox("admin-status");
  const syncButton = button(
    "Синхронизировать Drive",
    "ms-button-secondary",
    (control) => void runSync(control)
  );
  const syncActions = el("div", "sync-actions");
  syncActions.hidden = true;
  syncActions.append(
    button(
      "Ок",
      "ms-button-secondary",
      () => {
        syncBox.clear();
        syncActions.hidden = true;
        syncButton.focus();
      },
      { ariaLabel: "Закрыть сообщение о синхронизации" }
    )
  );
  syncCard.append(syncHead, syncHint, syncButton, syncBox.root, syncActions);

  async function runSync(control: HTMLButtonElement): Promise<void> {
    control.disabled = true;
    syncActions.hidden = true;
    syncBox.set("info", "Сканируем папку Drive…", spinner("spinner spinner-inline"));
    try {
      const result = await syncDrive();
      syncBox.set(
        "success",
        `Готово: всего ${result.total}, импортировано ${result.imported}, дубликатов ${result.duplicates}, недоступно ${result.unavailable}, ошибок ${result.failed}.`,
        syncSummary(result)
      );
      if (result.errors.length > 0) {
        const details = el("details", "sync-errors");
        details.append(el("summary", "", `Файлы с ошибками (${result.errors.length})`));
        const list = el("ul", "sync-error-list");
        for (const item of result.errors) {
          list.append(el("li", "", `${item.filename}: ${item.error}`));
        }
        details.append(list);
        syncBox.root.querySelector("p")?.append(details);
      }
      await refresh();
      await loadJournal(reloadButton, 0);
    } catch (error) {
      syncBox.set(
        "error",
        describeSyncError(error),
        button("Повторить", "ms-button-secondary", (retry) => void runSync(retry))
      );
    } finally {
      syncActions.hidden = false;
      control.disabled = false;
    }
  }

  // --- Журнал загрузок ---
  const journalCard = el("div", "admin-card journal-card");
  const journalHead = el("div", "admin-card-head journal-head");
  journalHead.append(el("h4", "admin-card-title", "Журнал загрузок"));

  const filters = el("div", "journal-filters");
  filters.setAttribute("role", "group");
  filters.setAttribute("aria-label", "Фильтр журнала по статусу");
  const STATUS_FILTERS: Array<{ value: "" | "success" | "failed" | "pending"; label: string }> = [
    { value: "", label: "Все" },
    { value: "success", label: "Загружены" },
    { value: "failed", label: "Ошибки" },
    { value: "pending", label: "В обработке" },
  ];
  let statusFilter: "" | "success" | "failed" | "pending" = "";

  const journalStatus = statusBox("admin-status");
  const journalList = el("ul", "journal-list");
  journalList.hidden = true;
  const pager = el("div", "pager");
  const previous = button(
    "Назад",
    "ms-button-secondary",
    (control) => void loadJournal(control, offset - PAGE_SIZE)
  );
  const next = button(
    "Далее",
    "ms-button-secondary",
    (control) => void loadJournal(control, offset + PAGE_SIZE)
  );
  const counter = el("span", "pager-counter");
  const reloadButton = button(
    "Обновить",
    "ms-button-tertiary",
    (control) => void loadJournal(control, offset)
  );
  pager.append(previous, counter, next);

  let offset = 0;
  let loading = false;

  for (const filter of STATUS_FILTERS) {
    const chip = button(filter.label, "filter-chip", (control) => {
      statusFilter = filter.value;
      for (const node of Array.from(filters.querySelectorAll(".filter-chip"))) {
        node.classList.remove("active");
        node.setAttribute("aria-pressed", "false");
      }
      control.classList.add("active");
      control.setAttribute("aria-pressed", "true");
      void loadJournal(reloadButton, 0);
    });
    chip.setAttribute("aria-pressed", String(filter.value === ""));
    if (filter.value === "") chip.classList.add("active");
    filters.append(chip);
  }

  async function loadJournal(control: HTMLButtonElement, target: number): Promise<void> {
    if (loading) return;
    loading = true;
    control.disabled = true;
    journalStatus.set("info", "Загрузка журнала…", spinner("spinner spinner-inline"));
    try {
      const page = await listJournal(PAGE_SIZE, Math.max(0, target), {
        status: statusFilter || undefined,
      });
      offset = page.offset;
      journalList.replaceChildren(...page.items.map(journalRow));
      journalList.hidden = page.items.length === 0;
      previous.disabled = offset === 0;
      next.disabled = offset + PAGE_SIZE >= page.total;
      counter.textContent = `Записей: ${page.total}`;
      if (page.items.length === 0) {
        journalStatus.set("info", "Записей по выбранному фильтру нет.");
      } else {
        journalStatus.clear();
      }
    } catch (error) {
      journalStatus.set(
        "error",
        error instanceof Error ? error.message : "Не удалось загрузить журнал.",
        button("Повторить", "ms-button-secondary", (retry) => void loadJournal(retry, target))
      );
    } finally {
      loading = false;
      control.disabled = false;
    }
  }

  journalHead.append(reloadButton);
  journalCard.append(journalHead, filters, journalStatus.root, journalList, pager);

  panel.append(title, syncCard, journalCard);
  void loadJournal(reloadButton, 0);
  return panel;
}
