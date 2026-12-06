import {
  AuthError,
  authEvents,
  getAuthMode,
  getProfile,
  isSignedIn,
  logout,
  type UserProfile,
} from "../api/auth_api";
import { signInWithGoogle, type SignInHandle } from "../office/google_login";
import { button, el, roleLabel, spinner, statusBox } from "./ui";

export interface AuthCallbacks {
  /** Пользователь авторизован; причина — для первого показа библиотеки. */
  onSignedIn(profile: UserProfile, reason: "login" | "restored"): void;
  onLegacy(): void;
  /** Сессии нет: разделы закрываются, показывается экран входа. */
  onSignedOut(message?: string): void;
}

type AuthView = "checking" | "login" | "pending" | "profile" | "error" | "unavailable";

/**
 * Панель входа: кнопка «Войти с Google», ожидание, ошибки, истёкшая сессия
 * и профиль (почта, роль, «Выйти»).
 */
export function initializeAuth(root: HTMLElement, callbacks: AuthCallbacks): void {
  const panel = el("section", "auth-panel");
  panel.setAttribute("aria-label", "Вход в Слайдотеку");

  const mainContent = el("div", "auth-main");
  const message = el("p", "auth-message");
  message.setAttribute("role", "status");
  const errorArea = statusBox("auth-error");
  const actionArea = el("div", "auth-actions");
  mainContent.append(message, errorArea.root, actionArea);
  panel.append(mainContent);
  root.append(panel);

  const handle: { current?: SignInHandle } = {};
  let view: AuthView = "checking";
  let hasUser = false;

  function setView(next: AuthView): void {
    view = next;
    panel.dataset.view = next;
    actionArea.replaceChildren();
    actionArea.removeAttribute("aria-busy");
    errorArea.clear();
  }

  function renderChecking(): void {
    setView("checking");
    message.hidden = true;
    const row = el("div", "auth-loading");
    row.append(spinner(), el("span", "", "Проверка режима входа…"));
    actionArea.append(row);
  }

  function renderLogin(notice?: string): void {
    setView("login");
    message.hidden = false;
    message.textContent = notice ?? "Войдите, чтобы работать с библиотекой.";
    if (notice) {
      panel.dataset.notice = "expired";
    } else {
      delete panel.dataset.notice;
    }
    actionArea.append(
      button("Войти с Google", "ms-button-primary auth-primary", () => void startLogin(), {
        ariaLabel: "Войти с Google",
      })
    );
    actionArea.append(el("p", "auth-hint", "Для входа нужен Google-аккаунт."));
  }

  function renderPending(): void {
    setView("pending");
    message.textContent = "Ожидаем завершения входа в открывшемся окне…";
    const row = el("div", "auth-loading");
    row.append(spinner(), el("span", "", "Окно входа открыто"));
    actionArea.append(row);
    actionArea.append(
      button("Отменить", "ms-button-secondary", () => {
        handle.current?.cancel();
      })
    );
    actionArea.setAttribute("aria-busy", "true");
  }

  function renderProfile(user: UserProfile): void {
    setView("profile");
    actionArea.removeAttribute("aria-busy");
    delete panel.dataset.notice;
    message.hidden = true;
    message.textContent = "";

    const card = el("div", "profile");
    const info = el("div", "profile-info");

    const email = el("p", "profile-email", user.email);
    email.title = user.email;

    const meta = el("div", "profile-meta");
    const roleBadge = el("span", `role-badge role-${user.role}`, roleLabel(user.role));
    meta.append(roleBadge);

    const signOut = button(
      "Выйти",
      "ms-button-tertiary profile-signout",
      (control) => void performLogout(control),
      { ariaLabel: `Выйти из аккаунта ${user.email}` }
    );

    info.append(email, meta);
    card.append(info, signOut);
    actionArea.append(card);
  }

  function renderError(text: string, retry: (() => void) | null, extraLabel?: string): void {
    setView("error");
    message.hidden = true;
    errorArea.set("error", text);
    if (retry) {
      actionArea.append(
        button(extraLabel ?? "Попробовать снова", "ms-button-primary auth-primary", retry)
      );
    }
  }

  function describeAuthError(error: unknown): string {
    if (error instanceof AuthError) return error.message;
    return "Не удалось завершить вход. Попробуйте снова.";
  }

  function retryFor(error: unknown): (() => void) | null {
    if (!(error instanceof AuthError)) return () => void startLogin();
    switch (error.code) {
      case "denied":
        return () => void startLogin();
      case "not-configured":
      case "origin":
        return null;
      default:
        return () => void startLogin();
    }
  }

  async function startLogin(): Promise<void> {
    if (view === "pending") return;
    renderPending();
    try {
      const user = await signInWithGoogle(handle);
      hasUser = true;
      renderProfile(user);
      callbacks.onSignedIn(user, "login");
    } catch (error) {
      handle.current = undefined;
      const text = describeAuthError(error);
      if (
        error instanceof AuthError &&
        (error.code === "not-configured" || error.code === "denied")
      ) {
        renderError(
          text,
          retryFor(error),
          error.code === "denied" ? "Войти другим аккаунтом" : undefined
        );
      } else {
        renderError(text, retryFor(error));
      }
      if (!hasUser) callbacks.onSignedOut();
    }
  }

  async function performLogout(control: HTMLButtonElement): Promise<void> {
    control.disabled = true;
    try {
      await logout();
      hasUser = false;
      renderLogin("Вы вышли из аккаунта.");
      callbacks.onSignedOut("Вы вышли из аккаунта.");
    } catch (error) {
      control.disabled = false;
      errorArea.set(
        "error",
        error instanceof AuthError ? error.message : "Не удалось выйти. Попробуйте ещё раз."
      );
    }
  }

  authEvents.addEventListener("expired", () => {
    if (!hasUser) return;
    hasUser = false;
    renderLogin("Сессия истекла. Войдите снова.");
    callbacks.onSignedOut("Сессия истекла. Войдите снова.");
  });

  async function loadMode(): Promise<void> {
    renderChecking();
    try {
      const mode = await getAuthMode();
      if (mode === "legacy") {
        panel.hidden = true;
        callbacks.onLegacy();
        return;
      }
      if (isSignedIn()) {
        const profile = await getProfile();
        hasUser = true;
        renderProfile(profile);
        callbacks.onSignedIn(profile, "restored");
        return;
      }
      renderLogin();
      callbacks.onSignedOut();
    } catch (error) {
      if (error instanceof AuthError && (error.code === "expired" || error.code === "denied")) {
        renderLogin(error.message);
        callbacks.onSignedOut(error.message);
        return;
      }
      setView("error");
      errorArea.set(
        "error",
        error instanceof AuthError ? error.message : "Не удалось получить режим входа."
      );
      actionArea.append(
        button("Повторить", "ms-button-primary auth-primary", () => void loadMode())
      );
      callbacks.onSignedOut();
    }
  }

  void loadMode();
}
