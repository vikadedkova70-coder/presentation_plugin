import { sessionFetch } from "./auth_api";

export interface LibraryItem {
  presentation_id: number;
  title: string;
  description: string;
  tags: string[];
  size_bytes: number;
  can_delete: boolean;
}

export class LibraryError extends Error {
  constructor(public readonly status: number) {
    super(
      status === 403
        ? "У вас нет прав на это действие."
        : status === 502
          ? "Google Drive временно недоступен. Повторите действие."
          : status === 404
            ? "Файл больше недоступен."
            : `Запрос к библиотеке завершился ошибкой (HTTP ${status}).`
    );
  }
}

async function libraryRequest(path: string, init?: RequestInit): Promise<Response> {
  const response = await sessionFetch(`/api/library${path}`, init);
  if (!response.ok) throw new LibraryError(response.status);
  return response;
}

export async function listLibrary(
  q: string,
  tag: string,
  limit: number,
  offset: number,
  signal: AbortSignal
): Promise<{ items: LibraryItem[]; total: number }> {
  const query = new URLSearchParams({ q, tag, limit: String(limit), offset: String(offset) });
  return (await libraryRequest(`?${query}`, { signal })).json();
}

export async function deletePresentation(id: number): Promise<void> {
  await libraryRequest(`/${id}`, { method: "DELETE" });
}

export async function getPresentationFile(id: number) {
  const response = await libraryRequest(`/${id}/file`);
  return {
    blob: await response.blob(),
    disposition: response.headers.get("Content-Disposition") || "",
  };
}
