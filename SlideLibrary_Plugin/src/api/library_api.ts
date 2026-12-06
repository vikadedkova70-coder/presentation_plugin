import { sessionFetch } from "./auth_api";

export interface LibraryItem {
  presentation_id: number;
  version_id: number;
  version_number: number;
  title: string;
  description: string | null;
  tags: string[];
  size_bytes: number | null;
  created_at: string;
  can_delete: boolean;
  drive_unavailable_at?: string | null;
}

export interface LibraryPage {
  items: LibraryItem[];
  total: number;
  limit: number;
  offset: number;
}

export class LibraryError extends Error {
  constructor(public readonly status: number) {
    super(
      status === 403
        ? "У вас нет прав на это действие."
        : status === 404
          ? "Презентация больше недоступна."
          : status === 502
            ? "Google Drive временно недоступен. Повторите действие."
            : status === 0
              ? "Не удалось подключиться к серверу. Проверьте подключение."
              : `Запрос к библиотеке завершился ошибкой (HTTP ${status}).`
    );
    this.name = "LibraryError";
    Object.setPrototypeOf(this, LibraryError.prototype);
  }
}

async function libraryRequest(path: string, init?: RequestInit): Promise<Response> {
  let response: Response;
  try {
    response = await sessionFetch(`/api/library${path}`, init);
  } catch (error) {
    if ((error as { name?: string } | null)?.name === "AbortError") throw error;
    throw new LibraryError(0);
  }
  if (!response.ok) throw new LibraryError(response.status);
  return response;
}

export async function listLibrary(
  q: string,
  tag: string,
  limit: number,
  offset: number,
  signal: AbortSignal
): Promise<LibraryPage> {
  const query = new URLSearchParams({
    q,
    tag,
    limit: String(limit),
    offset: String(offset),
    include_unavailable: "true",
  });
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
