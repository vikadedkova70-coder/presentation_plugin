import {
  activateVersion,
  listJournal,
  listVersions,
  syncDrive,
  uploadVersion,
  type VersionEntry,
} from "../api/versions_api";
import type { LibraryItem } from "../api/library_api";
import { validatePresentationFile } from "../validation/validation";

function button(label: string, handler: (control: HTMLButtonElement) => void): HTMLButtonElement {
  const control = document.createElement("button");
  control.type = "button";
  control.textContent = label;
  control.onclick = () => handler(control);
  return control;
}

function statusLine(): HTMLParagraphElement {
  const status = document.createElement("p");
  status.setAttribute("role", "status");
  return status;
}

async function run(
  control: HTMLButtonElement,
  status: HTMLElement,
  action: () => Promise<void>
): Promise<void> {
  control.disabled = true;
  status.textContent = "Выполняется…";
  try {
    await action();
  } catch (error) {
    status.textContent = error instanceof Error ? error.message : "Не удалось выполнить действие.";
  } finally {
    control.disabled = false;
  }
}

function describe(entry: VersionEntry): string {
  const label = { success: "загружена", failed: "ошибка", pending: "в обработке" }[entry.status];
  return [
    `Версия ${entry.version_number} · ${entry.title}`,
    entry.drive_unavailable_at ? "файл недоступен" : label,
    entry.is_active ? "активная" : "",
    new Date(entry.created_at).toLocaleString("ru-RU"),
    entry.error,
  ]
    .filter(Boolean)
    .join(" · ");
}

export function createVersionHistory(
  item: LibraryItem,
  isAdmin: boolean,
  refresh: () => Promise<void>
): HTMLElement {
  const details = document.createElement("details");
  const summary = document.createElement("summary");
  summary.textContent = "История версий";
  const status = statusLine();
  const entries = document.createElement("ul");
  let busy = false;

  async function perform(control: HTMLButtonElement, action: () => Promise<void>): Promise<void> {
    if (busy) return;
    busy = true;
    try {
      await run(control, status, action);
    } finally {
      busy = false;
    }
  }

  async function load(): Promise<void> {
    const { versions } = await listVersions(item.presentation_id);
    entries.replaceChildren(
      ...versions.map((version) => {
        const row = document.createElement("li");
        row.textContent = describe(version);
        if (
          isAdmin &&
          version.status === "success" &&
          !version.is_active &&
          !version.drive_unavailable_at
        ) {
          row.append(
            button(
              "Сделать активной",
              (control) =>
                void perform(control, async () => {
                  await activateVersion(item.presentation_id, version.id);
                  await refresh();
                  if (details.isConnected) await load();
                })
            )
          );
        }
        return row;
      })
    );
    status.textContent = versions.length ? "" : "Версий пока нет.";
  }

  const reload = button("Обновить историю", (control) => void perform(control, load));
  details.append(summary, status, entries, reload);
  details.ontoggle = () => {
    if (details.open) void perform(reload, load);
  };
  if (isAdmin) {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = ".pptx";
    input.setAttribute("aria-label", "Файл новой версии PPTX");
    const upload = button(
      "Загрузить новую версию",
      (control) =>
        void perform(control, async () => {
          const file = input.files?.[0];
          if (!file || !/\.pptx$/i.test(file.name)) throw new Error("Выберите файл .pptx.");
          await validatePresentationFile(file);
          await uploadVersion(item.presentation_id, file);
          input.value = "";
          await refresh();
          if (details.isConnected) await load();
        })
    );
    details.append(input, upload);
  }
  return details;
}

export function createAdminPanel(refresh: () => Promise<void>): HTMLElement {
  const panel = document.createElement("section");
  const title = document.createElement("h3");
  title.textContent = "Администрирование";
  const journal = document.createElement("details");
  const summary = document.createElement("summary");
  summary.textContent = "Журнал загрузок";
  const journalStatus = statusLine();
  const entries = document.createElement("ul");
  const limit = 20;
  let offset = 0;
  let loading = false;

  async function load(control: HTMLButtonElement, target: number): Promise<void> {
    if (loading) return;
    loading = true;
    await run(control, journalStatus, async () => {
      const { items, total } = await listJournal(limit, target);
      offset = target;
      entries.replaceChildren(
        ...items.map((entry) => {
          const row = document.createElement("li");
          row.textContent = describe(entry);
          return row;
        })
      );
      previous.hidden = offset === 0;
      next.hidden = offset + limit >= total;
      journalStatus.textContent = total ? `Записей: ${total}` : "Записей пока нет.";
    });
    loading = false;
  }

  const reload = button("Обновить журнал", (control) => void load(control, offset));
  const previous = button(
    "Предыдущая страница журнала",
    (control) => void load(control, offset - limit)
  );
  const next = button(
    "Следующая страница журнала",
    (control) => void load(control, offset + limit)
  );
  previous.hidden = next.hidden = true;
  journal.append(summary, journalStatus, entries, reload, previous, next);
  journal.ontoggle = () => {
    if (journal.open) void load(reload, offset);
  };

  const syncStatus = statusLine();
  const sync = button(
    "Синхронизировать с Google Drive",
    (control) =>
      void run(control, syncStatus, async () => {
        const result = await syncDrive();
        syncStatus.textContent = `Импортировано: ${result.imported}. Дубликатов: ${result.duplicates}. Недоступно: ${result.unavailable}. Ошибок: ${result.failed}.`;
        const errors = result.errors.map(({ filename, error }) => `${filename}: ${error}`);
        if (errors.length) syncStatus.append(" ", errors.join(" · "));
        await refresh();
        if (panel.isConnected && journal.open) await load(reload, 0);
      })
  );
  panel.append(title, journal, sync, syncStatus);
  return panel;
}
