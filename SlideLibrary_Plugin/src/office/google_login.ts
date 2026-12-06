import { AuthError, exchangeGoogleCode, startGoogleLogin, type UserProfile } from "../api/auth_api";

const LOGIN_TIMEOUT_MS = 10 * 60 * 1000;

/** Управление открытым окном входа. Нужен кнопке «Отменить». */
export interface SignInHandle {
  cancel(): void;
}

function base64Url(bytes: Uint8Array): string {
  let binary = "";
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

interface DialogMessage {
  type?: unknown;
  state?: unknown;
  code?: unknown;
  error?: unknown;
}

function parseMessage(raw: string): DialogMessage {
  try {
    const parsed: unknown = JSON.parse(raw);
    return typeof parsed === "object" && parsed !== null ? (parsed as DialogMessage) : {};
  } catch {
    return {};
  }
}

function readLoginCode(
  url: URL,
  state: string,
  onCancel: (cancel: () => void) => void
): Promise<string> {
  return new Promise((resolve, reject) => {
    if (typeof Office === "undefined" || !Office.context?.ui?.displayDialogAsync) {
      reject(new AuthError("closed", "Окно входа доступно только из панели PowerPoint."));
      return;
    }

    Office.context.ui.displayDialogAsync(
      url.href,
      { displayInIframe: false, height: 60, width: 40 },
      (result) => {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new AuthError("closed", "Не удалось открыть окно входа PowerPoint."));
          return;
        }

        const dialog = result.value;
        let settled = false;
        let timeout = 0;
        const finish = (action: () => void) => {
          if (settled) return;
          settled = true;
          window.clearTimeout(timeout);
          onCancel(() => undefined);
          try {
            dialog.close();
          } catch {
            /* Окно могло закрыться само. */
          }
          action();
        };

        timeout = window.setTimeout(
          () => finish(() => reject(new AuthError("timeout"))),
          LOGIN_TIMEOUT_MS
        );

        onCancel(() => finish(() => reject(new AuthError("cancelled"))));

        dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
          finish(() => reject(new AuthError("closed")));
        });

        dialog.addEventHandler(Office.EventType.DialogMessageReceived, (args) => {
          if (!("message" in args)) return;
          const message = parseMessage(args.message);
          const originMismatch =
            "origin" in args && Boolean(args.origin) && args.origin !== url.origin;

          if (originMismatch || message.type !== "google-login" || message.state !== state) {
            finish(() =>
              reject(new AuthError("exchange", "Вход отменён или получен неверный ответ."))
            );
            return;
          }
          if (message.error || typeof message.code !== "string" || !message.code) {
            finish(() => reject(new AuthError("cancelled", "Google не подтвердил вход.")));
            return;
          }

          const code = message.code;
          finish(() => resolve(code));
        });
      }
    );
  });
}

async function makePkcePair(): Promise<{ verifier: string; challenge: string }> {
  if (!globalThis.crypto?.subtle || typeof crypto.getRandomValues !== "function") {
    throw new AuthError("server", "Браузер не поддерживает вход через Google (нужен Web Crypto).");
  }
  const bytes = crypto.getRandomValues(new Uint8Array(32));
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(base64Url(bytes)));
  return {
    verifier: base64Url(bytes),
    challenge: base64Url(new Uint8Array(digest)),
  };
}

/** Полный цикл входа. Выбрасывает AuthError с кодом состояния. */
export async function signInWithGoogle(handle: { current?: SignInHandle }): Promise<UserProfile> {
  const { verifier, challenge } = await makePkcePair();
  const { state, dialog_url } = await startGoogleLogin(challenge);
  // Сервер отдаёт относительный путь: окно входа обязано открыться на origin панели.
  const url = new URL(dialog_url, window.location.origin);
  if (url.protocol !== "https:" || url.origin !== window.location.origin) {
    throw new AuthError("origin");
  }

  const code = await readLoginCode(url, state, (cancel) => {
    handle.current = { cancel };
  });
  handle.current = undefined;
  return exchangeGoogleCode(code, state, verifier);
}
