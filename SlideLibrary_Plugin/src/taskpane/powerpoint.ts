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

const MAX_BATCH_FILES = 10;

interface SelectedBatchFile {
  id: string;
  data: PresentationFileData;
}

let batchFiles: SelectedBatchFile[] = [];
let isBatchUploading = false;
let isUiInitialized = false;
let library: ReturnType<typeof initializeLibrary> | undefined;

function bootstrapTaskpane(): void {
  if (isUiInitialized) {
    return;
  }
  isUiInitialized = true;

  const main = document.querySelector<HTMLElement>("main");
  if (main) {
    library = initializeLibrary(main);
    void initializeAuth(main, library.setAvailable);
  }

  document.getElementById("export-form")?.addEventListener("submit", handleExportSubmit);
  initModeTabs();
  initBatchUpload();
  safePrefillTitle();
}

function startApp(): void {
  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    try {
      Office.onReady((info) => {
        if (info.host === Office.HostType.PowerPoint) {
          bootstrapTaskpane();
        }
      });
    } catch {
      // Игнорируем ошибку хоста вне PowerPoint
    }

    if (document.readyState !== "loading") {
      setTimeout(bootstrapTaskpane, 0);
    } else {
      document.addEventListener("DOMContentLoaded", () => setTimeout(bootstrapTaskpane, 0));
    }
  } else if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", bootstrapTaskpane);
  } else {
    bootstrapTaskpane();
  }
}

startApp();

function switchMode(mode: "single" | "batch"): void {
  if (isBatchUploading) {
    return;
  }

  const singleTab = document.getElementById("tab-single-export");
  const batchTab = document.getElementById("tab-batch-upload");
  const singlePanel = document.getElementById("panel-single-export");
  const batchPanel = document.getElementById("panel-batch-upload");

  if (!singleTab || !batchTab || !singlePanel || !batchPanel) {
    return;
  }

  const isSingle = mode === "single";

  singleTab.classList.toggle("active", isSingle);
  singleTab.setAttribute("aria-selected", String(isSingle));
  singlePanel.classList.toggle("hidden", !isSingle);

  batchTab.classList.toggle("active", !isSingle);
  batchTab.setAttribute("aria-selected", String(!isSingle));
  batchPanel.classList.toggle("hidden", isSingle);
}

function initModeTabs(): void {
  document.addEventListener("click", (event) => {
    const target = event.target as HTMLElement | null;
    if (!target) {
      return;
    }

    if (target.closest("#tab-single-export")) {
      switchMode("single");
    } else if (target.closest("#tab-batch-upload")) {
      switchMode("batch");
    }
  });
}

function initBatchUpload(): void {
  const fileInput = document.getElementById("batch-files-input") as HTMLInputElement | null;
  const clearBtn = document.getElementById("batch-clear-btn") as HTMLButtonElement | null;
  const form = document.getElementById("batch-upload-form") as HTMLFormElement | null;

  fileInput?.addEventListener("change", handleBatchFilesSelected);
  clearBtn?.addEventListener("click", handleClearBatchFiles);
  form?.addEventListener("submit", handleBatchUploadSubmit);

  renderBatchFileList();
}

function hasPptxExtension(fileName: string): boolean {
  return /\.pptx$/i.test(fileName.trim());
}

function formatFileSize(bytes: number): string {
  if (bytes < 1024) {
    return `${bytes} Б`;
  }
  const kb = bytes / 1024;
  if (kb < 1024) {
    return `${kb.toFixed(1)} КБ`;
  }
  const mb = kb / 1024;
  return `${mb.toFixed(1)} МБ`;
}

function getTotalBatchSize(items: SelectedBatchFile[]): number {
  return items.reduce((sum, item) => sum + item.data.blob.size, 0);
}

function handleBatchFilesSelected(event: Event): void {
  const input = event.target as HTMLInputElement;
  const picked = input.files ? Array.from(input.files) : [];

  hideBatchValidationError();

  if (picked.length === 0) {
    return;
  }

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
      data: {
        blob: file,
        fileName: file.name,
      },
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

  if (notices.length > 0) {
    showBatchValidationError(notices.join(" "));
  }
}

function handleRemoveBatchFile(fileId: string): void {
  if (isBatchUploading) {
    return;
  }

  batchFiles = batchFiles.filter((item) => item.id !== fileId);
  hideBatchValidationError();
  renderBatchFileList();
}

function handleClearBatchFiles(): void {
  if (isBatchUploading) {
    return;
  }

  batchFiles = [];
  const fileInput = document.getElementById("batch-files-input") as HTMLInputElement | null;
  if (fileInput) {
    fileInput.value = "";
  }
  hideBatchValidationError();
  hideBatchResults();
  hideBatchGlobalStatus();
  renderBatchFileList();
}

function renderBatchFileList(): void {
  const listEl = document.getElementById("batch-file-list") as HTMLUListElement | null;
  const summaryEl = document.getElementById("batch-summary") as HTMLParagraphElement | null;
  const clearBtn = document.getElementById("batch-clear-btn") as HTMLButtonElement | null;

  if (!listEl || !summaryEl || !clearBtn) {
    return;
  }

  const totalBytes = getTotalBatchSize(batchFiles);
  const limitMb = (CONFIG.MAX_FILE_SIZE / (1024 * 1024)).toFixed(0);
  const totalMb = (totalBytes / (1024 * 1024)).toFixed(2);

  summaryEl.textContent = `Выбрано файлов: ${batchFiles.length} из ${MAX_BATCH_FILES} · Общий размер: ${totalMb} МБ из ${limitMb} МБ`;
  clearBtn.classList.toggle("hidden", batchFiles.length === 0);

  listEl.innerHTML = "";

  if (batchFiles.length === 0) {
    listEl.classList.add("hidden");
    return;
  }

  listEl.classList.remove("hidden");

  for (const item of batchFiles) {
    const li = document.createElement("li");
    li.className = "batch-file-item";

    const infoDiv = document.createElement("div");
    infoDiv.className = "batch-file-info";

    const nameSpan = document.createElement("span");
    nameSpan.className = "batch-file-name";
    nameSpan.textContent = item.data.fileName;

    const sizeSpan = document.createElement("span");
    sizeSpan.className = "batch-file-size";
    sizeSpan.textContent = formatFileSize(item.data.blob.size);

    infoDiv.appendChild(nameSpan);
    infoDiv.appendChild(sizeSpan);

    const removeBtn = document.createElement("button");
    removeBtn.type = "button";
    removeBtn.className = "batch-remove-btn";
    removeBtn.textContent = "Удалить";
    removeBtn.disabled = isBatchUploading;
    removeBtn.setAttribute("aria-label", `Удалить файл ${item.data.fileName}`);
    removeBtn.addEventListener("click", () => handleRemoveBatchFile(item.id));

    li.appendChild(infoDiv);
    li.appendChild(removeBtn);
    listEl.appendChild(li);
  }
}

function validateBatchBeforeUpload(
  items: SelectedBatchFile[],
  form: { description: string; tags: string[] }
): string | null {
  if (items.length === 0) {
    return "Выберите хотя бы один файл .pptx для загрузки.";
  }

  if (items.length > MAX_BATCH_FILES) {
    return `Можно загрузить не более ${MAX_BATCH_FILES} файлов за один пакет (сейчас выбрано: ${items.length}).`;
  }

  const invalidExtFiles = items
    .map((item) => item.data.fileName)
    .filter((name) => !hasPptxExtension(name));

  if (invalidExtFiles.length > 0) {
    return `Неподдерживаемый формат файла: ${invalidExtFiles.join(", ")}. Допускаются только файлы с расширением .pptx.`;
  }

  const totalSize = getTotalBatchSize(items);
  if (totalSize > CONFIG.MAX_FILE_SIZE) {
    const currentMb = (totalSize / (1024 * 1024)).toFixed(2);
    const maxMb = (CONFIG.MAX_FILE_SIZE / (1024 * 1024)).toFixed(0);
    return `Превышен лимит общего размера пакета (${currentMb} МБ из ${maxMb} МБ). Удалите часть файлов или уменьшите их размер.`;
  }

  const formErrors = validateExportForm({
    title: items[0].data.fileName.replace(/\.pptx$/i, "") || "presentation",
    description: form.description,
    tags: form.tags,
  });

  if (formErrors.description) {
    return formErrors.description;
  }
  if (formErrors.tags) {
    return formErrors.tags;
  }

  return null;
}

function setBatchUploadingState(uploading: boolean): void {
  isBatchUploading = uploading;

  const uploadBtn = document.getElementById("batch-upload-btn") as HTMLButtonElement | null;
  const fileInput = document.getElementById("batch-files-input") as HTMLInputElement | null;
  const clearBtn = document.getElementById("batch-clear-btn") as HTMLButtonElement | null;
  const descInput = document.getElementById("batch-description") as HTMLTextAreaElement | null;
  const tagsInput = document.getElementById("batch-tags") as HTMLInputElement | null;
  const singleTab = document.getElementById("tab-single-export") as HTMLButtonElement | null;
  const batchTab = document.getElementById("tab-batch-upload") as HTMLButtonElement | null;

  if (uploadBtn) {
    uploadBtn.disabled = uploading;
    uploadBtn.textContent = uploading ? `Загружаем ${batchFiles.length} файлов…` : "Загрузить";
  }
  if (fileInput) fileInput.disabled = uploading;
  if (clearBtn) clearBtn.disabled = uploading;
  if (descInput) descInput.disabled = uploading;
  if (tagsInput) tagsInput.disabled = uploading;
  if (singleTab) singleTab.disabled = uploading;
  if (batchTab) batchTab.disabled = uploading;

  renderBatchFileList();
}

async function handleBatchUploadSubmit(event: Event): Promise<void> {
  event.preventDefault();

  if (isBatchUploading) {
    return;
  }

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

    if (result.succeeded > 0) void library?.refresh();
    renderBatchResults(filesToUpload, result);

    if (result.failed === 0 && result.duplicates === 0) {
      showBatchGlobalStatus(
        `Все файлы загружены (${result.succeeded} из ${result.total}).`,
        "success"
      );
    } else {
      showBatchGlobalStatus(
        `Обработано файлов: ${result.total}. Загружено: ${result.succeeded}, дубликатов: ${result.duplicates}, с ошибкой: ${result.failed}.`,
        result.succeeded > 0 ? "info" : "error"
      );
    }
  } catch (error) {
    console.error("Пакетная загрузка не удалась:", error);

    const baseMessage =
      error instanceof Error
        ? error.message
        : "Не удалось выполнить пакетную загрузку. Попробуйте позже.";

    const isTimeoutOrCancelled =
      error instanceof ExportApiError &&
      (error.cancelled || error.status === 0 || error.status === 504);

    const warningNote = isTimeoutOrCancelled
      ? "\nВнимание: запрос мог быть прерван после отправки данных — не отправляйте пакет автоматически повторно и проверьте каталог перед повторной загрузкой, чтобы не создать дубликаты. Список файлов сохранён."
      : "\nСписок файлов сохранён — вы можете проверить данные и решить, как поступить дальше.";

    showBatchGlobalStatus(`${baseMessage}${warningNote}`, "error");
  } finally {
    setBatchUploadingState(false);
  }
}

function renderBatchResults(sentFiles: PresentationFileData[], result: BatchExportResult): void {
  const section = document.getElementById("batch-results-section");
  const list = document.getElementById("batch-results-list") as HTMLUListElement | null;

  if (!section || !list) {
    return;
  }

  list.innerHTML = "";

  const byIndex = new Map<number, BatchExportItemResult>();
  for (const item of result.results) {
    byIndex.set(item.index, item);
  }

  sentFiles.forEach((sentFile, idx) => {
    const itemResult = byIndex.get(idx);
    const li = document.createElement("li");

    if (!itemResult) {
      li.className = "batch-result-card failed";
      li.innerHTML = `
        <div class="batch-result-header">
          <span class="batch-result-filename"></span>
          <span class="batch-result-badge">Не загружен</span>
        </div>
        <p class="batch-result-detail">Результат по этому файлу не получен в ответе сервера.</p>
      `;
      const nameEl = li.querySelector(".batch-result-filename");
      if (nameEl) nameEl.textContent = sentFile.fileName;
      list.appendChild(li);
      return;
    }

    const displayName = itemResult.filename || sentFile.fileName;
    li.className = `batch-result-card ${itemResult.status}`;

    const headerDiv = document.createElement("div");
    headerDiv.className = "batch-result-header";

    const nameSpan = document.createElement("span");
    nameSpan.className = "batch-result-filename";
    nameSpan.textContent = displayName;

    const badgeSpan = document.createElement("span");
    badgeSpan.className = "batch-result-badge";

    headerDiv.appendChild(nameSpan);
    headerDiv.appendChild(badgeSpan);
    li.appendChild(headerDiv);

    if (itemResult.status === "success") {
      badgeSpan.textContent = "Загружен";

      if (itemResult.drive_url) {
        const link = document.createElement("a");
        link.className = "batch-result-link";
        link.href = itemResult.drive_url;
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        link.textContent = "Открыть в Google Drive ↗";
        li.appendChild(link);
      }
    } else if (itemResult.status === "duplicate") {
      badgeSpan.textContent = "Уже загружен";

      if (itemResult.error) {
        const detailP = document.createElement("p");
        detailP.className = "batch-result-detail";
        detailP.textContent = itemResult.error;
        li.appendChild(detailP);
      }

      if (itemResult.drive_url) {
        const link = document.createElement("a");
        link.className = "batch-result-link";
        link.href = itemResult.drive_url;
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        link.textContent = "Открыть существующий файл ↗";
        li.appendChild(link);
      }
    } else {
      badgeSpan.textContent = "Не загружен";

      const detailP = document.createElement("p");
      detailP.className = "batch-result-detail";
      detailP.textContent = itemResult.error || "Ошибка при загрузке файла.";
      li.appendChild(detailP);
    }

    list.appendChild(li);
  });

  section.classList.remove("hidden");
}

function hideBatchResults(): void {
  const section = document.getElementById("batch-results-section");
  const list = document.getElementById("batch-results-list");
  if (list) list.innerHTML = "";
  section?.classList.add("hidden");
}

function showBatchValidationError(message: string): void {
  const el = document.getElementById("batch-validation-error");
  if (!el) return;
  el.textContent = message;
  el.classList.remove("hidden");
}

function hideBatchValidationError(): void {
  const el = document.getElementById("batch-validation-error");
  if (!el) return;
  el.textContent = "";
  el.classList.add("hidden");
}

function showBatchGlobalStatus(message: string, type: "info" | "success" | "error"): void {
  const box = document.getElementById("batch-global-status");
  const msg = document.getElementById("batch-global-message");
  if (!box || !msg) return;

  box.className = `status-box ${type}`;
  msg.textContent = message;
  box.classList.remove("hidden");
}

function hideBatchGlobalStatus(): void {
  const box = document.getElementById("batch-global-status");
  const msg = document.getElementById("batch-global-message");
  if (msg) msg.textContent = "";
  box?.classList.add("hidden");
}

function safePrefillTitle(): void {
  try {
    if (typeof Office === "undefined" || !Office.context) {
      return;
    }
    const titleInput = document.getElementById("title") as HTMLInputElement | null;
    const name = getSavedBaseName();
    if (titleInput && name && !titleInput.value) {
      titleInput.value = name;
    }
  } catch {
    // Вне контекста открытой презентации PowerPoint имя файла может быть недоступно
  }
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
    const firstError = Object.values(errors)[0] ?? "Проверьте заполнение формы.";
    updateStatus(firstError, "error");
    return;
  }

  exportBtn.disabled = true;

  try {
    updateStatus("Извлечение презентации из PowerPoint...", "info");
    const file = await getPresentationBlob(form.title);
    await validatePresentationFile(file.blob);

    updateStatus("Отправка презентации в Google Drive...", "info");
    const result = await uploadPresentation(buildExportFormData(file, form));
    void library?.refresh();

    updateStatus("Презентация успешно сохранена в Google Drive.", "success");
    showResultLink(result.drive_url, "Открыть в Google Drive");
  } catch (error) {
    console.error("Экспорт не удался:", error);

    const message =
      error instanceof Error ? error.message : "Не удалось экспортировать презентацию.";

    updateStatus(`Ошибка: ${message}`, "error");

    if (error instanceof ExportApiError && error.driveUrl) {
      showResultLink(error.driveUrl, "Открыть существующую презентацию");
    }
  } finally {
    exportBtn.disabled = false;
  }
}

function updateStatus(message: string, type: "info" | "success" | "error"): void {
  const statusBox = document.getElementById("status");
  const statusMsg = document.getElementById("status-message");

  if (!statusBox || !statusMsg) {
    return;
  }

  statusBox.className = `status-box ${type}`;
  statusMsg.textContent = message;
  statusBox.classList.remove("hidden");
}

function showResultLink(url: string, text: string): void {
  const link = document.getElementById("result-link") as HTMLAnchorElement | null;

  if (link && url) {
    link.href = url;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    link.textContent = text;
    link.classList.remove("hidden");
  }
}

function hideResultLink(): void {
  document.getElementById("result-link")?.classList.add("hidden");
}
