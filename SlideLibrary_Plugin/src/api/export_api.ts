import { sessionFetch } from "./auth_api";
import { CONFIG } from "../types/config";
import type {
  BatchExportItemResult,
  BatchExportResult,
  ExportFormData,
  ExportResult,
} from "../types/export";
import type { PresentationFileData } from "../office/presentation";

export class ExportApiError extends Error {
  constructor(
    message: string,
    public readonly status: number,
    public readonly driveUrl?: string,
    public readonly cancelled = false
  ) {
    super(message);
    this.name = "ExportApiError";
    Object.setPrototypeOf(this, ExportApiError.prototype);
  }
}

const STATUS_MESSAGES: Record<number, string> = {
  400: "Файл пустой или повреждён.",
  409: "Такая презентация уже загружена.",
  413: "Превышен максимальный размер файла.",
  415: "Поддерживаются только файлы PPTX.",
  422: "Проверьте заполнение обязательных полей.",
  502: "Ошибка сохранения в Google Drive.",
  503: "Сервер временно недоступен. Попробуйте позже.",
  504: "Сервер не ответил вовремя. Попробуйте позже.",
};

function isHttpUrl(value: unknown): value is string {
  if (typeof value !== "string") return false;
  try {
    const { protocol } = new URL(value);
    return protocol === "http:" || protocol === "https:";
  } catch {
    return false;
  }
}

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isInteger = (value: unknown): value is number =>
  typeof value === "number" && Number.isInteger(value);

const isAbortError = (error: unknown): boolean =>
  (error as { name?: string } | null)?.name === "AbortError";

function isExportResult(value: unknown): value is ExportResult {
  return (
    isRecord(value) &&
    isInteger(value.id) &&
    isInteger(value.presentation_id) &&
    isInteger(value.version_number) &&
    typeof value.is_active === "boolean" &&
    typeof value.title === "string" &&
    value.status === "success" &&
    typeof value.sha256 === "string" &&
    typeof value.drive_file_id === "string" &&
    isHttpUrl(value.drive_url)
  );
}

function isBatchExportItemResult(value: unknown): value is BatchExportItemResult {
  if (!isRecord(value) || !isInteger(value.index) || typeof value.filename !== "string") {
    return false;
  }

  if (value.status === "success") {
    return isExportResult(value);
  }

  if (value.status === "duplicate") {
    return (
      value.code === 409 &&
      typeof value.error === "string" &&
      (value.drive_url == null || isHttpUrl(value.drive_url))
    );
  }

  return (
    value.status === "failed" &&
    isInteger(value.code) &&
    typeof value.error === "string" &&
    (value.drive_url == null || isHttpUrl(value.drive_url))
  );
}

function isBatchExportResult(value: unknown): value is BatchExportResult {
  if (!isRecord(value) || !Array.isArray(value.results)) {
    return false;
  }

  const total = value.total;
  const succeededCount = value.succeeded;
  const duplicateCount = value.duplicates;
  const failedCount = value.failed;
  const results = value.results.filter(isBatchExportItemResult);
  if (
    !isInteger(total) ||
    !isInteger(succeededCount) ||
    !isInteger(duplicateCount) ||
    !isInteger(failedCount) ||
    total !== value.results.length ||
    results.length !== value.results.length
  ) {
    return false;
  }

  const indexes = results.map((result) => result.index);
  if (
    new Set(indexes).size !== indexes.length ||
    indexes.some((index) => index >= total || index < 0)
  ) {
    return false;
  }

  const succeeded = results.filter((result) => result.status === "success").length;
  const duplicates = results.filter((result) => result.status === "duplicate").length;
  const failed = results.filter((result) => result.status === "failed").length;
  return succeededCount === succeeded && duplicateCount === duplicates && failedCount === failed;
}

export function buildExportFormData(file: PresentationFileData, form: ExportFormData): FormData {
  const formData = new FormData();
  formData.append("file", file.blob, file.fileName);
  formData.append("title", form.title);
  formData.append("description", form.description);
  formData.append("tags", form.tags.join(", "));
  return formData;
}

export function buildBatchExportFormData(
  files: PresentationFileData[],
  form: Pick<ExportFormData, "description" | "tags">
): FormData {
  const formData = new FormData();
  for (const file of files) {
    formData.append("files", file.blob, file.fileName);
  }
  formData.append("description", form.description);
  formData.append("tags", form.tags.join(", "));
  return formData;
}

function buildHttpError(status: number, detail: unknown): ExportApiError {
  if (status === 409 && isRecord(detail)) {
    return new ExportApiError(
      typeof detail.message === "string" ? detail.message : STATUS_MESSAGES[409],
      status,
      isHttpUrl(detail.drive_url) ? detail.drive_url : undefined
    );
  }

  const message =
    STATUS_MESSAGES[status] ?? (typeof detail === "string" ? detail : `Ошибка сервера: ${status}`);

  return new ExportApiError(message, status);
}

async function postMultipart(
  path: string,
  formData: FormData,
  signal?: AbortSignal
): Promise<{ status: number; body: unknown }> {
  const controller = new AbortController();
  let timedOut = false;

  const timeout = window.setTimeout(() => {
    timedOut = true;
    controller.abort();
  }, CONFIG.REQUEST_TIMEOUT_MS);

  const onExternalAbort = () => controller.abort();
  if (signal?.aborted) controller.abort();
  signal?.addEventListener("abort", onExternalAbort);

  try {
    const response = await sessionFetch(path, {
      method: "POST",
      body: formData,
      signal: controller.signal,
    });

    const responseText = await response.text();
    let body: unknown;
    if (responseText) {
      try {
        body = JSON.parse(responseText);
      } catch {
        if (response.ok) {
          throw new ExportApiError("Сервер вернул некорректный ответ.", response.status);
        }
      }
    }

    if (!response.ok) {
      throw buildHttpError(response.status, isRecord(body) ? body.detail : undefined);
    }

    return { status: response.status, body };
  } catch (error) {
    if (error instanceof ExportApiError) throw error;

    if (isAbortError(error)) {
      if (timedOut) {
        throw new ExportApiError("Превышено время ожидания ответа сервера.", 0);
      }
      throw new ExportApiError("Экспорт отменён.", 0, undefined, true);
    }

    throw new ExportApiError("Не удалось подключиться к серверу. Проверьте подключение.", 0);
  } finally {
    window.clearTimeout(timeout);
    signal?.removeEventListener("abort", onExternalAbort);
  }
}

export async function uploadPresentation(
  formData: FormData,
  signal?: AbortSignal
): Promise<ExportResult> {
  const response = await postMultipart("/api/exports", formData, signal);
  if (!isExportResult(response.body)) {
    throw new ExportApiError(
      "Сервер не вернул информацию о загруженной презентации.",
      response.status
    );
  }

  return response.body;
}

export async function uploadPresentations(
  files: PresentationFileData[],
  form: Pick<ExportFormData, "description" | "tags">,
  signal?: AbortSignal
): Promise<BatchExportResult> {
  const response = await postMultipart(
    "/api/exports/batch",
    buildBatchExportFormData(files, form),
    signal
  );

  if (
    (response.status !== 201 && response.status !== 207) ||
    !isBatchExportResult(response.body) ||
    response.body.total !== files.length
  ) {
    throw new ExportApiError(
      "Сервер вернул некорректный результат пакетной загрузки.",
      response.status
    );
  }

  return response.body;
}
