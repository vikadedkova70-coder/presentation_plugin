import {
  activateVersion,
  listVersions,
  uploadVersion,
  type VersionEntry,
  type VersionStatus,
} from "../api/versions_api";
import type { LibraryItem } from "../api/library_api";
import { validatePresentationFile } from "../validation/validation";
import { badge, button, el, formatDateTime, formatSize, spinner, statusBox } from "./ui";

export const STATUS_LABEL: Record<VersionStatus, string> = {
  success: "Загружена",
  failed: "Ошибка",
  pending: "В обработке",
};

export const STATUS_TONE: Record<VersionStatus, "success" | "error" | "warning"> = {
  success: "success",
  failed: "error",
  pending: "warning",
};

/** Бейдж статуса, учитывает недоступный файл (удалён из Drive). */
export function statusBadge(
  status: VersionStatus,
  driveUnavailableAt?: string | null
): HTMLSpanElement {
  if (driveUnavailableAt) return badge("Файл недоступен", "warning");
  return badge(STATUS_LABEL[status], STATUS_TONE[status]);
}

/**
 * Раскрывающаяся история версий карточки.
 * Участник только смотрит; администратор загружает новые версии и меняет активную.
 */
export function createVersionHistory(
  item: LibraryItem,
  isAdmin: boolean,
  refresh: () => Promise<void>
): HTMLDetailsElement {
  const details = el("details", "versions");
  const summary = el("summary", "versions-summary");
  summary.append(el("span", "versions-label", "История версий"), el("span", "chevron", "▾"));

  const status = statusBox("versions-status");
  const list = el("ul", "version-list");
  list.hidden = true;
  let busy = false;
  let loaded = false;

  function setBusy(value: boolean): void {
    busy = value;
    details.setAttribute("aria-busy", String(value));
  }

  function renderRow(version: VersionEntry): HTMLLIElement {
    const row = el("li", "version-row");
    if (version.is_active) row.classList.add("is-active");

    const head = el("div", "version-head");
    const number = el("span", "version-number", `v${version.version_number}`);
    const date = el("span", "version-date", formatDateTime(version.created_at));
    head.append(number, date);
    if (version.is_active) head.append(badge("Активная", "accent"));
    row.append(head);

    const meta = el("div", "version-meta");
    const unavailable = Boolean(version.drive_unavailable_at);
    if (!version.is_active || unavailable)
      meta.append(statusBadge(version.status, version.drive_unavailable_at));
    if (unavailable) {
      meta.append(
        el(
          "span",
          "version-note",
          `Удалена из Drive ${formatDateTime(version.drive_unavailable_at)}`
        )
      );
    } else if (version.status === "failed" && version.error) {
      meta.append(el("span", "version-note error-text", version.error));
    }
    const size = formatSize(version.size_bytes);
    if (size) meta.append(el("span", "version-size", size));
    if ((version.retry_count ?? 0) > 0) {
      meta.append(el("span", "version-size", `повторов: ${version.retry_count}`));
    }
    if (meta.childElementCount > 0) row.append(meta);

    const actions = el("div", "version-actions");
    if (version.drive_url && !unavailable) {
      const link = el("a", "link", "Открыть в Drive ↗");
      link.href = version.drive_url;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      actions.append(link);
    }
    if (isAdmin && version.status === "success" && !version.is_active && !unavailable) {
      actions.append(
        button(
          "Сделать активной",
          "ms-button-secondary",
          (control) =>
            void perform(control, async () => {
              await activateVersion(item.presentation_id, version.id);
              await refresh();
              if (details.isConnected) await load();
              status.set("success", `Активной сделана версия v${version.version_number}.`);
            })
        )
      );
    }
    if (actions.childElementCount > 0) row.append(actions);
    return row;
  }

  async function render(): Promise<void> {
    const { versions } = await listVersions(item.presentation_id);
    loaded = true;
    const sorted = [...versions].sort((a, b) => b.version_number - a.version_number);
    list.replaceChildren(...sorted.map(renderRow));
    list.hidden = sorted.length === 0;
    status.clear();
    if (sorted.length === 0) status.set("info", "Версий пока нет.");
  }

  async function load(): Promise<void> {
    status.clear();
    status.set("info", "Загрузка истории…", spinner("spinner spinner-inline"));
    try {
      await render();
    } catch (error) {
      status.set(
        "error",
        error instanceof Error ? error.message : "Не удалось загрузить историю версий.",
        button("Повторить", "ms-button-secondary", (control) => void perform(control, load))
      );
    }
  }

  async function perform(control: HTMLButtonElement, action: () => Promise<void>): Promise<void> {
    if (busy) return;
    setBusy(true);
    control.disabled = true;
    try {
      await action();
    } catch (error) {
      status.set(
        "error",
        error instanceof Error ? error.message : "Не удалось выполнить действие."
      );
    } finally {
      control.disabled = false;
      setBusy(false);
    }
  }

  details.append(summary, status.root, list);

  if (isAdmin) {
    const uploader = el("div", "version-upload");
    const input = el("input", "ms-file-input");
    input.type = "file";
    input.accept = ".pptx";
    input.id = `version-file-${item.presentation_id}`;
    input.setAttribute("aria-label", "Файл новой версии PPTX");

    const chosen = el("p", "version-upload-file");
    input.addEventListener("change", () => {
      const file = input.files?.[0];
      chosen.textContent = file ? `${file.name} · ${formatSize(file.size)}` : "";
      upload.disabled = !file;
    });

    const upload = button(
      "Загрузить новую версию",
      "ms-button-secondary",
      (control) =>
        void perform(control, async () => {
          const file = input.files?.[0];
          if (!file) throw new Error("Выберите файл .pptx.");
          await validatePresentationFile(file);
          status.set("info", `Загрузка «${file.name}»…`, spinner("spinner spinner-inline"));
          await uploadVersion(item.presentation_id, file);
          input.value = "";
          chosen.textContent = "";
          control.disabled = true;
          await refresh();
          if (details.isConnected) await render();
          status.set("success", `Версия загружена: ${file.name}.`);
        })
    );
    upload.disabled = true;

    uploader.append(input, chosen, upload);
    details.append(uploader);
  }

  details.addEventListener("toggle", () => {
    if (details.open && !loaded && !busy) void load();
  });

  return details;
}
