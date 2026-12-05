import { sessionFetch } from "./auth_api";
import { LibraryError } from "./library_api";

export interface VersionEntry {
  id: number;
  version_number: number;
  title: string;
  status: "success" | "failed" | "pending";
  is_active: boolean;
  drive_unavailable_at?: string | null;
  error?: string | null;
  created_at: string;
}

async function exportsRequest(path: string, init?: RequestInit): Promise<Response> {
  const response = await sessionFetch(`/api/exports${path}`, init);
  if (response.status === 503) throw new Error("Синхронизация Google Drive недоступна на сервере.");
  if (response.status === 409) {
    const { detail } = await response.json().catch(() => ({}));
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
  offset: number
): Promise<{ items: VersionEntry[]; total: number }> {
  return (await exportsRequest(`?limit=${limit}&offset=${offset}`)).json();
}

export async function syncDrive(): Promise<{
  imported: number;
  duplicates: number;
  unavailable: number;
  failed: number;
  errors: { filename: string; error: string }[];
}> {
  return (await exportsRequest("/sync-drive", { method: "POST" })).json();
}
