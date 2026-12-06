import { AuthError, sessionFetch } from "./auth_api";
import { LibraryError } from "./library_api";

export type VersionStatus = "success" | "failed" | "pending";

export interface VersionEntry {
  id: number;
  presentation_id: number;
  version_number: number;
  title: string;
  filename?: string | null;
  status: VersionStatus;
  is_active: boolean;
  sha256?: string;
  size_bytes?: number | null;
  drive_url?: string | null;
  drive_unavailable_at?: string | null;
  error?: string | null;
  retry_count?: number;
  created_at: string;
}

/** Запись журнала загрузок: она же версия, плюс метаданные и отметка удаления. */
export interface JournalEntry extends VersionEntry {
  description?: string | null;
  tags?: string | null;
  deleted_at?: string | null;
}

export interface JournalPage {
  items: JournalEntry[];
  total: number;
  limit: number;
  offset: number;
}

export interface SyncResult {
  total: number;
  imported: number;
  duplicates: number;
  unavailable: number;
  failed: number;
  errors: { filename: string; error: string }[];
}

async function exportsRequest(path: string, init?: RequestInit): Promise<Response> {
  let response: Response;
  try {
    response = await sessionFetch(`/api/exports${path}`, init);
  } catch (error) {
    if (error instanceof AuthError || (error as { name?: string } | null)?.name === "AbortError") {
      throw error;
    }
    throw new LibraryError(0);
  }
  if (response.status === 503) {
    throw new LibraryError(503);
  }
  if (response.status === 409) {
    const body: unknown = await response.json().catch(() => null);
    const detail = (body as { detail?: unknown } | null)?.detail;
    throw new Error(
      typeof detail === "string" ? detail : "Версия недоступна или конфликтует с существующей."
    );
  }
  if (!response.ok) throw new LibraryError(response.status);
  return response;
}

export async function listVersions(id: number): Promise<{ versions: VersionEntry[] }> {
  return (await exportsRequest(`/${id}/versions`)).json();
}

export async function uploadVersion(id: number, file: File): Promise<void> {
  const body = new FormData();
  body.append("file", file);
  await exportsRequest(`/${id}/versions`, { method: "POST", body });
}

export async function activateVersion(id: number, versionId: number): Promise<void> {
  await exportsRequest(`/${id}/versions/${versionId}/activate`, { method: "POST" });
}

export async function listJournal(
  limit: number,
  offset: number,
  options: { status?: VersionStatus; availableOnly?: boolean } = {}
): Promise<JournalPage> {
  const params = new URLSearchParams({ limit: String(limit), offset: String(offset) });
  if (options.status) params.set("status", options.status);
  if (options.availableOnly) params.set("available_only", "true");
  return (await exportsRequest(`?${params}`)).json();
}

export async function syncDrive(): Promise<SyncResult> {
  return (await exportsRequest("/sync-drive", { method: "POST" })).json();
}

/** Понятный текст для ошибки синхронизации Drive. */
export function describeSyncError(error: unknown): string {
  if (error instanceof LibraryError && error.status === 503) {
    return "Синхронизация не настроена: сервер не подключён к Google Drive.";
  }
  if (error instanceof LibraryError && error.status === 502) {
    return "Google Drive временно недоступен. Повторите синхронизацию.";
  }
  if (error instanceof LibraryError && error.status === 403) {
    return "Синхронизация доступна только администратору.";
  }
  return error instanceof Error ? error.message : "Не удалось синхронизировать Drive.";
}
