import { CONFIG } from "../types/config";

export type AuthMode = "legacy" | "google";
export interface UserProfile {
  sub: string;
  email: string;
  role: "member" | "admin";
}

let accessToken: string | undefined;
export const authEvents = new EventTarget();

export async function sessionFetch(path: string, init?: RequestInit): Promise<Response> {
  const requestToken = accessToken;
  const headers = new Headers(init?.headers);
  if (requestToken) headers.set("Authorization", `Bearer ${requestToken}`);

  const response = await fetch(`${CONFIG.API_BASE_URL}${path}`, { ...init, headers });
  if (response.status === 401 && requestToken && accessToken === requestToken) {
    accessToken = undefined;
    authEvents.dispatchEvent(new Event("expired"));
  }
  return response;
}

async function requireSuccess(response: Response): Promise<Response> {
  if (response.ok) return response;
  throw new Error(`Ошибка авторизации (HTTP ${response.status}).`);
}

export async function getAuthMode(): Promise<AuthMode> {
  const response = await requireSuccess(await sessionFetch("/api/auth/config"));
  const { mode } = await response.json();
  if (mode !== "legacy" && mode !== "google") throw new Error("Неизвестный режим входа.");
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

export async function exchangeGoogleCode(code: string, state: string, verifier: string) {
  const session = await postJson<{ access_token: string; user: UserProfile }>("/api/auth/session", {
    code,
    state,
    code_verifier: verifier,
  });
  accessToken = session.access_token;
  return session.user;
}

export async function getProfile(): Promise<UserProfile> {
  const response = await requireSuccess(await sessionFetch("/api/auth/me"));
  return response.json();
}

export async function logout(): Promise<void> {
  const response = await sessionFetch("/api/auth/logout", { method: "POST" });
  if (response.status !== 401) await requireSuccess(response);
  accessToken = undefined;
}
