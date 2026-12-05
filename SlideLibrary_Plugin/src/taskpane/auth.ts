import { authEvents, getAuthMode, getProfile, logout, type UserProfile } from "../api/auth_api";
import { signInWithGoogle } from "../office/google_login";

export async function initializeAuth(
  main: HTMLElement,
  onAccess: (role: UserProfile["role"] | null) => void
): Promise<void> {
  const panel = document.createElement("section");
  const status = document.createElement("p");
  status.setAttribute("role", "status");
  const action = document.createElement("button");
  action.type = "button";
  panel.append(status, action);
  main.before(panel);

  let signedIn = false;
  let sessionExpired = false;
  function showLogin(message = "Войдите, чтобы экспортировать презентации."): void {
    signedIn = false;
    main.inert = true;
    onAccess(null);
    status.textContent = message;
    action.textContent = "Войти с Google";
  }

  authEvents.addEventListener("expired", () => {
    sessionExpired = true;
    showLogin("Сессия истекла. Войдите снова.");
  });

  async function loadMode(): Promise<void> {
    main.inert = true;
    status.textContent = "Проверка режима входа…";
    action.disabled = true;
    try {
      if ((await getAuthMode()) === "legacy") {
        panel.remove();
        main.inert = false;
        return;
      }
      showLogin();
      action.onclick = handleGoogleAction;
    } catch {
      status.textContent = "Не удалось получить режим входа.";
      action.textContent = "Повторить";
      action.onclick = loadMode;
    } finally {
      action.disabled = false;
    }
  }

  async function handleGoogleAction(): Promise<void> {
    sessionExpired = false;
    action.disabled = true;
    try {
      if (signedIn) {
        await logout();
        showLogin();
      } else {
        const sessionUser = await signInWithGoogle();
        signedIn = true;
        status.textContent = sessionUser.email;
        action.textContent = "Выйти";
        main.inert = false;
        onAccess(sessionUser.role);
        const profile = await getProfile();
        if (profile.role !== sessionUser.role) onAccess(profile.role);
        status.textContent = profile.email;
      }
    } catch (error) {
      if (sessionExpired) return;
      status.textContent =
        error instanceof Error ? error.message : "Не удалось завершить действие.";
    } finally {
      action.disabled = false;
    }
  }

  await loadMode();
}
