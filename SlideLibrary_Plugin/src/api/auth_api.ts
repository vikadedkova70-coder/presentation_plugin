import { CONFIG } from "../types/config";

export type AuthMode = "legacy" | "google";
export interface UserProfile {
  sub: string;
  email: string;
  role: "member" | "admin";
}

/**
 * Ошибка входа или сессии. Код нужен, чтобы экран входа показал
 * ровно одно понятное сообщение и уместное действие.
 */
export type AuthErrorCode =
  | "cancelled"
  | "timeout"
  | "closed"
  | "origin"
  | "exchange"
  | "denied"
  | "not-configured"
  | "network"
  | "server"
  | "expired";

const FALLBACK_MESSAGES: Record<AuthErrorCode, string> = {
  cancelled: "Вход отменён. Окно закрылось раньше завершения.",
  timeout: "Время ожидания входа истекло. Попробуйте снова.",
  closed: "Окно входа было закрыто. Вход не завершён.",
  origin: "Сервер вернул недопустимый адрес входа. Попробуйте позже.",
  exchange: "Google не подтвердил вход. Попробуйте снова.",
  denied: "Этот аккаунт не имеет доступа к библиотеке.",
  "not-configured": "Вход через Google не настроен на сервере.",
  network: "Не удалось подключиться к серверу. Проверьте подключение.",
  server: "Сервер временно недоступен. Попробуйте позже.",
  expired: "Сессия истекла. Войдите снова.",
};

export class AuthError extends Error {
  constructor(
    public readonly code: AuthErrorCode,
    message?: string
  ) {
    super(message || FALLBACK_MESSAGES[code]);
    this.name = "AuthError";
    Object.setPrototypeOf(this, AuthError.prototype);
  }
}

const STATUS_TO_CODE: Record<number, AuthErrorCode> = {
  401: "exchange",
  403: "denied",
  503: "not-configured",
};

function errorCodeForStatus(status: number): AuthErrorCode {
  return STATUS_TO_CODE[status] ?? "server";
}

let accessToken: string | undefined;
export const authEvents = new EventTarget();

/** Текущая роль из последнего ответа сервера. Нужна для перерисовки разделов. */
let currentUser: UserProfile | null = null;

function sessionStorageKey(): string {
  const partition = typeof Office !== "undefined" ? Office.context?.partitionKey : undefined;
  return partition ? `${partition}:slidoteka-session` : "slidoteka-session";
}

function getSessionToken(): string | undefined {
  if (accessToken) return accessToken;
  try {
    accessToken = window.localStorage.getItem(sessionStorageKey()) ?? undefined;
  } catch {
    // Office can restrict access to local storage in some environments.
  }
  return accessToken;
}

function clearSession(token: string | undefined): void {
  if (!token || accessToken !== token) return;
  accessToken = undefined;
  currentUser = null;
  try {
    const key = sessionStorageKey();
    if (window.localStorage.getItem(key) === token) window.localStorage.removeItem(key);
  } catch {
    // A session without persistent storage is already cleared.
  }
}

export function getCurrentUser(): UserProfile | null {
  return currentUser;
}

export function isSignedIn(): boolean {
  return getSessionToken() !== undefined;
}

export async function sessionFetch(path: string, init?: RequestInit): Promise<Response> {
  const requestToken = getSessionToken();
  const headers = new Headers(init?.headers);
  if (requestToken) headers.set("Authorization", `Bearer ${requestToken}`);

  let response: Response;
  try {
    response = await fetch(`${CONFIG.API_BASE_URL}${path}`, { ...init, headers });
  } catch (error) {
    if ((error as { name?: string } | null)?.name === "AbortError") throw error;
    throw new AuthError("network");
  }

  if (response.status === 401 && requestToken && accessToken === requestToken) {
    clearSession(requestToken);
    authEvents.dispatchEvent(new Event("expired"));
  }
  return response;
}

async function readDetail(response: Response): Promise<string | undefined> {
  try {
    const body: unknown = await response.json();
    const detail = (body as { detail?: unknown } | null)?.detail;
    return typeof detail === "string" ? detail : undefined;
  } catch {
    return undefined;
  }
}

async function requireSuccess(response: Response): Promise<Response> {
  if (response.ok) return response;
  const detail = await readDetail(response);
  throw new AuthError(errorCodeForStatus(response.status), detail);
}

export async function getAuthMode(): Promise<AuthMode> {
  const response = await requireSuccess(await sessionFetch("/api/auth/config"));
  const { mode } = await response.json();
  if (mode !== "legacy" && mode !== "google") {
    throw new AuthError("server", "Неизвестный режим входа.");
  }
  return mode;
}

async function postJson<T>(path: string, data: object): Promise<T> {
  const response = await requireSuccess(
    await sessionFetch(path, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(data),
    })
  );
  return response.json();
}

export function startGoogleLogin(challenge: string) {
  return postJson<{ state: string; dialog_url: string }>("/api/auth/google/start", {
    code_challenge: challenge,
  });
}

export async function exchangeGoogleCode(
  code: string,
  state: string,
  verifier: string
): Promise<UserProfile> {
  const session = await postJson<{ access_token: string; user: UserProfile }>("/api/auth/session", {
    code,
    state,
    code_verifier: verifier,
  });
  accessToken = session.access_token;
  currentUser = session.user;
  try {
    window.localStorage.setItem(sessionStorageKey(), session.access_token);
  } catch {
    // Keep an in-memory session if this Office client blocks local storage.
  }
  return session.user;
}

export async function getProfile(): Promise<UserProfile> {
  const token = getSessionToken();
  const response = await sessionFetch("/api/auth/me");
  if (response.status === 401) throw new AuthError("expired");
  if (response.status === 403) clearSession(token);
  await requireSuccess(response);
  const profile: UserProfile = await response.json();
  currentUser = profile;
  return profile;
}

export async function logout(): Promise<void> {
  const token = getSessionToken();
  const response = await sessionFetch("/api/auth/logout", { method: "POST" });
  if (response.status !== 401 && !response.ok) {
    throw new AuthError(errorCodeForStatus(response.status));
  }
  clearSession(token);
}
