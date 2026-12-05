import { exchangeGoogleCode, startGoogleLogin } from "../api/auth_api";

function base64Url(bytes: Uint8Array): string {
  return btoa(String.fromCharCode(...bytes))
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
}

function readLoginCode(url: URL, state: string): Promise<string> {
  return new Promise((resolve, reject) => {
    Office.context.ui.displayDialogAsync(url.href, { displayInIframe: false }, (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        reject(new Error("Не удалось открыть окно входа PowerPoint."));
        return;
      }

      const dialog = result.value;
      const timeout = window.setTimeout(
        () => {
          dialog.close();
          reject(new Error("Время ожидания входа истекло."));
        },
        10 * 60 * 1000
      );

      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
        window.clearTimeout(timeout);
        reject(new Error("Окно входа было закрыто."));
      });

      dialog.addEventHandler(Office.EventType.DialogMessageReceived, (args) => {
        if (!("message" in args)) return;
        window.clearTimeout(timeout);
        try {
          const message = JSON.parse(args.message);
          if (
            (args.origin && args.origin !== url.origin) ||
            message.type !== "google-login" ||
            message.state !== state ||
            message.error ||
            typeof message.code !== "string" ||
            !message.code
          ) {
            throw new Error("Вход отменён или получен неверный ответ.");
          }
          resolve(message.code);
        } catch {
          reject(new Error("Вход отменён или получен неверный ответ."));
        } finally {
          dialog.close();
        }
      });
    });
  });
}

export async function signInWithGoogle() {
  const verifier = base64Url(crypto.getRandomValues(new Uint8Array(32)));
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier));
  const { state, dialog_url } = await startGoogleLogin(base64Url(new Uint8Array(digest)));
  const url = new URL(dialog_url, window.location.origin);
  if (url.protocol !== "https:" || url.origin !== window.location.origin) {
    throw new Error("Сервер вернул недопустимый адрес входа.");
  }
  const code = await readLoginCode(url, state);
  return exchangeGoogleCode(code, state, verifier);
}
