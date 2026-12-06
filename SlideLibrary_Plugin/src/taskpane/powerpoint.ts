import { createAdminPanel } from "./admin";
import { initializeLibrary } from "./library";
import { initializeAuth } from "./auth";
import { getPresentationBlob, getSavedBaseName } from "../office/presentation";
import type { PresentationFileData } from "../office/presentation";
import {
  uploadPresentation,
  uploadPresentations,
  buildExportFormData,
  ExportApiError,
} from "../api/export_api";
import {
  validateExportForm,
  validatePresentationFile,
  parseTags,
  normalizeFormData,
  hasErrors,
} from "../validation/validation";
import { CONFIG } from "../types/config";
import type { BatchExportItemResult, BatchExportResult } from "../types/export";
import { button, el, formatSize, spinner } from "./ui";

const MAX_BATCH_FILES = 10;

type SectionId = "library" | "export" | "upload" | "admin";

const SECTIONS: Array<{ id: SectionId; label: string; icon: string }> = [
  { id: "library", label: "Библиотека", icon: "▦" },
  { id: "export", label: "Экспортировать открытую", icon: "⬆" },
  { id: "upload", label: "Загрузить файлы", icon: "＋" },
  { id: "admin", label: "Администрирование", icon: "⚙" },
];

interface SelectedBatchFile {
  id: string;
  data: PresentationFileData;
}

let batchFiles: SelectedBatchFile[] = [];
let isBatchUploading = false;

let activeSection: SectionId = "library";
let signedIn = false;
let booted = false;
const tabButtons = new Map<SectionId, HTMLButtonElement>();
const sectionPanels = new Map<SectionId, HTMLElement>();

// ---------------------------------------------------------------------------
// Навигация и вход
// ---------------------------------------------------------------------------

function switchSection(id: SectionId, options: { focus?: boolean } = {}): void {
  if (!sectionPanels.has(id) || tabButtons.get(id)?.hidden) return;
  activeSection = id;
  for (const [sectionId, control] of tabButtons) {
    const active = sectionId === id;
    control.classList.toggle("active", active);
    control.setAttribute("aria-selected", String(active));
    control.tabIndex = active ? 0 : -1;
  }
  for (const [sectionId, panel] of sectionPanels) {
    panel.hidden = !signedIn || sectionId !== id;
  }
  if (activeSection === "export" || activeSection === "upload") safePrefillTitle();
  if (options.focus) tabButtons.get(id)?.focus();
}

function shortLabel(id: SectionId): string {
  return {
    library: "Библиотека",
    export: "Экспорт",
    upload: "Файлы",
    admin: "Администрирование",
  }[id];
}

function setSignedIn(value: boolean): void {
  signedIn = value;
  for (const control of tabButtons.values()) control.disabled = !signedIn;
  switchSection(activeSection);
}

function startApp(): void {
  if (booted) return;
  const shell = document.querySelector<HTMLElement>("[data-shell]");
  if (!shell) return;

  const nav = shell.querySelector<HTMLElement>("[data-nav]");
  const authHost = shell.querySelector<HTMLElement>("[data-auth]");
  const main = shell.querySelector<HTMLElement>("main");
  const libraryPanel = shell.querySelector<HTMLElement>("[data-section='library']");
  const exportPanel = shell.querySelector<HTMLElement>("[data-section='export']");
  const uploadPanel = shell.querySelector<HTMLElement>("[data-section='upload']");

  const adminPanel = shell.querySelector<HTMLElement>("[data-section='admin']");

  if (!nav || !authHost || !main || !libraryPanel || !exportPanel || !uploadPanel || !adminPanel) {
    return;
  }
  booted = true;

  sectionPanels.set("library", libraryPanel);
  sectionPanels.set("export", exportPanel);
  sectionPanels.set("upload", uploadPanel);
  sectionPanels.set("admin", adminPanel);

  nav.setAttribute("role", "tablist");
  nav.setAttribute("aria-label", "Разделы панели");
  for (const section of SECTIONS) {
    const control = button("", "nav-tab", () => switchSection(section.id));
    control.id = `nav-${section.id}`;
    control.hidden = section.id === "admin";
    control.setAttribute("role", "tab");
    control.setAttribute("aria-controls", `section-${section.id}`);
    control.setAttribute("aria-label", section.label);
    control.title = section.label;
    const icon = el("span", "nav-icon", section.icon);
    icon.setAttribute("aria-hidden", "true");
    const caption = el("span", "nav-caption", shortLabel(section.id));
    control.append(icon, caption);
    tabButtons.set(section.id, control);
    nav.append(control);
  }
  nav.addEventListener("keydown", (event) => {
    if (event.key !== "ArrowRight" && event.key !== "ArrowLeft") return;
    const order = SECTIONS.map((section) => section.id).filter((id) => !tabButtons.get(id)?.hidden);
    const index = order.indexOf(activeSection);
    const delta = event.key === "ArrowRight" ? 1 : -1;
    switchSection(order[(index + delta + order.length) % order.length], { focus: true });
    event.preventDefault();
  });

  const library = initializeLibrary(libraryPanel);
  const adminTab = tabButtons.get("admin")!;

  function setAdminAccess(allowed: boolean): void {
    adminTab.hidden = !allowed;
    if (allowed) {
      if (!adminPanel!.firstChild) adminPanel!.append(createAdminPanel(library.refresh));
    } else {
      adminPanel!.replaceChildren();
      if (activeSection === "admin") switchSection("library");
    }
  }

  initializeAuth(authHost, {
    onSignedIn(profile) {
      tabButtons.get("library")!.hidden = false;
      setSignedIn(true);
      switchSection("library");
      library.setAvailable(profile.role);
      setAdminAccess(profile.role === "admin");
    },
    onLegacy() {
      setAdminAccess(false);
      switchSection("export");
      tabButtons.get("library")!.hidden = true;
      setSignedIn(true);
    },
    onSignedOut() {
      setAdminAccess(false);
      setSignedIn(false);
      library.setAvailable(null);
    },
  });

  initForms();
  setSignedIn(false);
}

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  try {
    Office.onReady(() => startApp());
  } catch {
    /* Вне PowerPoint панель открывается сразу. */
  }
  // Фолбэк на случай, если хост не вызовет onReady: сработает только если
  // bootstrap ещё не выполнялся.
  if (document.readyState !== "loading") {
    window.setTimeout(startApp, 0);
  } else {
    document.addEventListener("DOMContentLoaded", () => window.setTimeout(startApp, 0));
  }
} else if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", startApp);
} else {
  startApp();
}

// ---------------------------------------------------------------------------
// Формы экспорта и пакетной загрузки
// ---------------------------------------------------------------------------

function initForms(): void {
  const exportForm = document.getElementById("export-form");
  exportForm?.addEventListener("submit", handleExportSubmit);
  exportForm?.addEventListener("reset", () => {
    document.getElementById("status-message")?.replaceChildren();
    document.getElementById("status")?.classList.add("hidden");
    hideResultLink();
  });
  document.getElementById("batch-upload-form")?.addEventListener("submit", handleBatchUploadSubmit);
  document
    .getElementById("batch-files-input")
    ?.addEventListener("change", handleBatchFilesSelected);
  document.getElementById("batch-clear-btn")?.addEventListener("click", handleClearBatchFiles);
  document.getElementById("batch-reset-btn")?.addEventListener("click", handleResetBatchForm);

  renderBatchFileList();
  safePrefillTitle();
}

function hasOfficeDocument(): boolean {
  return (
    typeof Office !== "undefined" &&
    Boolean(Office.context?.document) &&
    Boolean(Office.context?.document?.url !== undefined)
  );
}

function safePrefillTitle(): void {
  try {
    if (!hasOfficeDocument()) return;
    const titleInput = document.getElementById("title") as HTMLInputElement | null;
    const name = getSavedBaseName();
    if (titleInput && name && !titleInput.value) titleInput.value = name;
  } catch {
    /* Вне контекста открытой презентации имя файла может быть недоступно. */
  }
}

function hasPptxExtension(fileName: string): boolean {
  return /\.pptx$/i.test(fileName.trim());
}

function handleBatchFilesSelected(event: Event): void {
  const input = event.target as HTMLInputElement;
  const picked = input.files ? Array.from(input.files) : [];
  hideBatchValidationError();
  if (picked.length === 0) return;

  const skippedDuplicates: string[] = [];
  const skippedOverLimit: string[] = [];

  for (const file of picked) {
    const normalizedName = file.name.trim().toLowerCase();
    const isDuplicate = batchFiles.some(
      (existing) =>
        existing.data.fileName.trim().toLowerCase() === normalizedName &&
        existing.data.blob.size === file.size
    );
    if (isDuplicate) {
      skippedDuplicates.push(file.name);
      continue;
    }
    if (batchFiles.length >= MAX_BATCH_FILES) {
      skippedOverLimit.push(file.name);
      continue;
    }
    batchFiles.push({
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 9)}`,
      data: { blob: file, fileName: file.name },
    });
  }

  input.value = "";
  renderBatchFileList();

  const notices: string[] = [];
  if (skippedOverLimit.length > 0) {
    notices.push(
      `Можно выбрать не более ${MAX_BATCH_FILES} файлов за один пакет. Не добавлено: ${skippedOverLimit.join(", ")}.`
    );
  }
  if (skippedDuplicates.length > 0) {
    notices.push(`Повторно выбранные файлы пропущены: ${skippedDuplicates.join(", ")}.`);
  }
  if (notices.length > 0) showBatchValidationError(notices.join(" "));
}

function handleRemoveBatchFile(fileId: string): void {
  if (isBatchUploading) return;
  batchFiles = batchFiles.filter((item) => item.id !== fileId);
  hideBatchValidationError();
  renderBatchFileList();
}

function handleClearBatchFiles(): void {
  if (isBatchUploading) return;
  batchFiles = [];
  const fileInput = document.getElementById("batch-files-input") as HTMLInputElement | null;
  if (fileInput) fileInput.value = "";
  hideBatchValidationError();
  hideBatchResults();
  hideBatchGlobalStatus();
  renderBatchFileList();
}

function handleResetBatchForm(): void {
  if (isBatchUploading) return;
  document.querySelector<HTMLFormElement>("#batch-upload-form")?.reset();
  handleClearBatchFiles();
}

function renderBatchFileList(): void {
  const listEl = document.getElementById("batch-file-list") as HTMLUListElement | null;
  const summaryEl = document.getElementById("batch-summary") as HTMLParagraphElement | null;
  const clearBtn = document.getElementById("batch-clear-btn") as HTMLButtonElement | null;
  if (!listEl || !summaryEl || !clearBtn) return;

  const totalBytes = batchFiles.reduce((sum, item) => sum + item.data.blob.size, 0);
  const limitMb = (CONFIG.MAX_FILE_SIZE / (1024 * 1024)).toFixed(0);
  const totalMb = (totalBytes / (1024 * 1024)).toFixed(2);
  summaryEl.textContent = `Выбрано файлов: ${batchFiles.length} из ${MAX_BATCH_FILES} · Общий размер: ${totalMb} МБ из ${limitMb} МБ`;
  clearBtn.classList.toggle("hidden", batchFiles.length === 0);
  listEl.replaceChildren();

  if (batchFiles.length === 0) {
    listEl.classList.add("hidden");
    return;
  }
  listEl.classList.remove("hidden");

  for (const item of batchFiles) {
    const li = el("li", "batch-file-item");
    const info = el("div", "batch-file-info");
    info.append(
      el("span", "batch-file-name", item.data.fileName),
      el("span", "batch-file-size", formatSize(item.data.blob.size))
    );
    const remove = button("Удалить", "batch-remove-btn", () => handleRemoveBatchFile(item.id), {
      ariaLabel: `Удалить файл ${item.data.fileName}`,
    });
    remove.disabled = isBatchUploading;
    li.append(info, remove);
    listEl.append(li);
  }
}

function validateBatchBeforeUpload(
  items: SelectedBatchFile[],
  form: { description: string; tags: string[] }
): string | null {
  if (items.length === 0) return "Выберите хотя бы один файл .pptx для загрузки.";
  if (items.length > MAX_BATCH_FILES) {
    return `Можно загрузить не более ${MAX_BATCH_FILES} файлов за один пакет (сейчас выбрано: ${items.length}).`;
  }
  const invalidExt = items
    .map((item) => item.data.fileName)
    .filter((name) => !hasPptxExtension(name));
  if (invalidExt.length > 0) {
    return `Неподдерживаемый формат файла: ${invalidExt.join(", ")}. Допускаются только файлы .pptx.`;
  }
  const totalSize = items.reduce((sum, item) => sum + item.data.blob.size, 0);
  if (totalSize > CONFIG.MAX_FILE_SIZE) {
    const currentMb = (totalSize / (1024 * 1024)).toFixed(2);
    const maxMb = (CONFIG.MAX_FILE_SIZE / (1024 * 1024)).toFixed(0);
    return `Превышен лимит общего размера пакета (${currentMb} МБ из ${maxMb} МБ). Удалите часть файлов.`;
  }
  const formErrors = validateExportForm({
    title: items[0].data.fileName.replace(/\.pptx$/i, "") || "presentation",
    description: form.description,
    tags: form.tags,
  });
  return formErrors.description ?? formErrors.tags ?? null;
}

function setBatchUploadingState(uploading: boolean): void {
  isBatchUploading = uploading;
  const uploadBtn = document.getElementById("batch-upload-btn") as HTMLButtonElement | null;
  const fileInput = document.getElementById("batch-files-input") as HTMLInputElement | null;
  const clearBtn = document.getElementById("batch-clear-btn") as HTMLButtonElement | null;
  const descInput = document.getElementById("batch-description") as HTMLTextAreaElement | null;
  const tagsInput = document.getElementById("batch-tags") as HTMLInputElement | null;

  if (uploadBtn) {
    uploadBtn.disabled = uploading;
    uploadBtn.replaceChildren();
    if (uploading) {
      uploadBtn.append(
        spinner("spinner spinner-inline"),
        document.createTextNode(` Загружаем ${batchFiles.length}…`)
      );
    } else {
      uploadBtn.textContent = "Загрузить";
    }
  }
  if (fileInput) fileInput.disabled = uploading;
  if (clearBtn) clearBtn.disabled = uploading;
  const resetBtn = document.querySelector<HTMLButtonElement>("#batch-reset-btn");
  if (resetBtn) resetBtn.disabled = uploading;
  if (descInput) descInput.disabled = uploading;
  if (tagsInput) tagsInput.disabled = uploading;
  // Пока идёт пакетная загрузка, навигация заблокирована и не зависит от входа.
  for (const control of tabButtons.values()) control.disabled = uploading;
  renderBatchFileList();
}

async function handleBatchUploadSubmit(event: Event): Promise<void> {
  event.preventDefault();
  if (isBatchUploading) return;

  hideBatchValidationError();
  hideBatchGlobalStatus();
  hideBatchResults();

  const descInput = document.getElementById("batch-description") as HTMLTextAreaElement;
  const tagsInput = document.getElementById("batch-tags") as HTMLInputElement;
  const normalized = normalizeFormData({
    title: "",
    description: descInput.value,
    tags: parseTags(tagsInput.value),
  });

  const validationError = validateBatchBeforeUpload(batchFiles, {
    description: normalized.description,
    tags: normalized.tags,
  });
  if (validationError) {
    showBatchValidationError(validationError);
    return;
  }

  const filesToUpload = batchFiles.map((item) => item.data);
  setBatchUploadingState(true);
  showBatchGlobalStatus(`Загружаем ${filesToUpload.length} файлов…`, "info");

  try {
    const result = await uploadPresentations(filesToUpload, {
      description: normalized.description,
      tags: normalized.tags,
    });
    renderBatchResults(filesToUpload, result);
    if (result.failed === 0 && result.duplicates === 0) {
      showBatchGlobalStatus(
        `Все файлы загружены (${result.succeeded} из ${result.total}).`,
        "success"
      );
    } else {
      showBatchGlobalStatus(
        `Обработано: ${result.total}. Загружено: ${result.succeeded}, дубликатов: ${result.duplicates}, с ошибкой: ${result.failed}.`,
        result.succeeded > 0 ? "info" : "error"
      );
    }
  } catch (error) {
    console.error("Пакетная загрузка не удалась:", error);
    const base =
      error instanceof Error
        ? error.message
        : "Не удалось выполнить пакетную загрузку. Попробуйте позже.";
    const risky =
      error instanceof ExportApiError &&
      (error.cancelled || error.status === 0 || error.status === 504);
    const note = risky
      ? "\nВнимание: запрос мог быть прерван после отправки — не отправляйте пакет повторно, проверьте каталог, чтобы не создать дубликаты. Список файлов сохранён."
      : "\nСписок файлов сохранён — проверьте данные и повторите отправку.";
    showBatchGlobalStatus(
      `${base}${note}`,
      "error",
      () => void handleBatchUploadSubmit(new Event("submit"))
    );
  } finally {
    setBatchUploadingState(false);
  }
}

function renderBatchResults(sentFiles: PresentationFileData[], result: BatchExportResult): void {
  const section = document.getElementById("batch-results-section");
  const list = document.getElementById("batch-results-list") as HTMLUListElement | null;
  if (!section || !list) return;
  list.replaceChildren();

  const byIndex = new Map<number, BatchExportItemResult>();
  for (const item of result.results) byIndex.set(item.index, item);

  sentFiles.forEach((sentFile, index) => {
    const itemResult = byIndex.get(index);
    const li = el("li", `batch-result-card ${itemResult?.status ?? "failed"}`);

    const header = el("div", "batch-result-header");
    const name = el("span", "batch-result-filename", itemResult?.filename || sentFile.fileName);
    const resultBadge = el("span", "batch-result-badge");
    header.append(name, resultBadge);
    li.append(header);

    if (!itemResult) {
      resultBadge.textContent = "Не загружен";
      li.append(el("p", "batch-result-detail", "Результат по этому файлу не получен."));
    } else if (itemResult.status === "success") {
      resultBadge.textContent = "Загружен";
      if (itemResult.drive_url)
        li.append(batchLink("Открыть в Google Drive ↗", itemResult.drive_url));
    } else if (itemResult.status === "duplicate") {
      resultBadge.textContent = "Уже загружен";
      if (itemResult.error) li.append(el("p", "batch-result-detail", itemResult.error));
      if (itemResult.drive_url) {
        li.append(batchLink("Открыть существующий файл ↗", itemResult.drive_url));
      }
    } else {
      resultBadge.textContent = "Не загружен";
      li.append(el("p", "batch-result-detail", itemResult.error || "Ошибка при загрузке файла."));
    }
    list.append(li);
  });
  section.classList.remove("hidden");
}

function batchLink(text: string, url: string): HTMLAnchorElement {
  const anchor = el("a", "batch-result-link", text);
  anchor.href = url;
  anchor.target = "_blank";
  anchor.rel = "noopener noreferrer";
  return anchor;
}

function hideBatchResults(): void {
  document.getElementById("batch-results-list")?.replaceChildren();
  document.getElementById("batch-results-section")?.classList.add("hidden");
}

function showBatchValidationError(message: string): void {
  const node = document.getElementById("batch-validation-error");
  if (!node) return;
  node.textContent = message;
  node.classList.remove("hidden");
}

function hideBatchValidationError(): void {
  const node = document.getElementById("batch-validation-error");
  if (!node) return;
  node.textContent = "";
  node.classList.add("hidden");
}

function showBatchGlobalStatus(
  message: string,
  tone: "info" | "success" | "error",
  retry?: () => void
): void {
  const box = document.getElementById("batch-global-status");
  const msg = document.getElementById("batch-global-message");
  if (!box || !msg) return;
  box.className = `status-box ${tone}`;
  box.setAttribute("role", tone === "error" ? "alert" : "status");
  msg.textContent = message;
  if (retry) {
    const actions = el("div", "inline-actions");
    actions.append(button("Повторить", "ms-button-secondary", () => retry()));
    msg.append(actions);
  }
  box.classList.remove("hidden");
}

function hideBatchGlobalStatus(): void {
  document.getElementById("batch-global-message")?.replaceChildren();
  document.getElementById("batch-global-status")?.classList.add("hidden");
}

async function handleExportSubmit(event: Event): Promise<void> {
  event.preventDefault();
  const titleInput = document.getElementById("title") as HTMLInputElement;
  const descInput = document.getElementById("description") as HTMLTextAreaElement;
  const tagsInput = document.getElementById("tags") as HTMLInputElement;
  const exportBtn = document.getElementById("export-btn") as HTMLButtonElement;

  hideResultLink();
  const form = normalizeFormData({
    title: titleInput.value,
    description: descInput.value,
    tags: parseTags(tagsInput.value),
  });

  const errors = validateExportForm(form);
  if (hasErrors(errors)) {
    updateStatus(Object.values(errors)[0] ?? "Проверьте заполнение формы.", "error");
    return;
  }

  const clearBtn = document.getElementById("export-clear-btn") as HTMLButtonElement | null;
  exportBtn.disabled = true;
  if (clearBtn) clearBtn.disabled = true;
  setControlBusy(exportBtn, "Экспортируем…");
  try {
    updateStatus("Извлечение презентации из PowerPoint…", "info");
    const file = await getPresentationBlob(form.title);
    await validatePresentationFile(file.blob);

    updateStatus("Отправка презентации в Google Drive…", "info");
    const result = await uploadPresentation(buildExportFormData(file, form));

    updateStatus("Презентация сохранена в Google Drive.", "success");
    showResultLink(result.drive_url, "Открыть в Google Drive ↗");
  } catch (error) {
    console.error("Экспорт не удался:", error);
    const message =
      error instanceof Error ? error.message : "Не удалось экспортировать презентацию.";
    updateStatus(`Ошибка: ${message}`, "error", () => void handleExportSubmit(event));
    if (error instanceof ExportApiError && error.driveUrl) {
      showResultLink(error.driveUrl, "Открыть существующую презентацию ↗");
    }
  } finally {
    exportBtn.disabled = false;
    if (clearBtn) clearBtn.disabled = false;
    setControlBusy(exportBtn, null);
  }
}

function setControlBusy(control: HTMLButtonElement, label: string | null): void {
  if (label === null) {
    control.textContent = control.dataset.label ?? "Экспортировать";
    return;
  }
  control.dataset.label = control.textContent ?? "";
  control.replaceChildren(spinner("spinner spinner-inline"), document.createTextNode(` ${label}`));
}

function updateStatus(
  message: string,
  tone: "info" | "success" | "error",
  retry?: () => void
): void {
  const box = document.getElementById("status");
  const msg = document.getElementById("status-message");
  if (!box || !msg) return;
  box.className = `status-box ${tone}`;
  box.setAttribute("role", tone === "error" ? "alert" : "status");
  msg.textContent = message;
  if (retry) {
    const actions = el("div", "inline-actions");
    actions.append(button("Повторить", "ms-button-secondary", () => retry()));
    msg.append(actions);
  }
  box.classList.remove("hidden");
}

function showResultLink(url: string, text: string): void {
  const anchor = document.getElementById("result-link") as HTMLAnchorElement | null;
  if (!anchor || !url) return;
  anchor.href = url;
  anchor.target = "_blank";
  anchor.rel = "noopener noreferrer";
  anchor.textContent = text;
  anchor.classList.remove("hidden");
}

function hideResultLink(): void {
  document.getElementById("result-link")?.classList.add("hidden");
}
