/**
 * Сценарии предпросмотра панели: ?scenario=login | pending | error | member | admin |
 * empty | no-results | delete-dialog | sections
 * Панель открывается в mock/preview.html без PowerPoint и без бэкенда.
 */
import { initializeLibrary } from "../taskpane/library";
import { initializeAuth } from "../taskpane/auth";
import { installMockServer } from "./mock-server";
import { runtimeScenario } from "./preview-runtime";
import { confirmDialog } from "../taskpane/ui";

const SECTIONS = [
  { id: "library", label: "Библиотека" },
  { id: "export", label: "Экспортировать открытую" },
  { id: "upload", label: "Загрузить файлы" },
] as const;

type SectionId = (typeof SECTIONS)[number]["id"];

// Ошибки предпросмотра видны в снимке и DOM: удобно для отладки макетов.
function reportError(message: string): void {
  const errors = document.getElementById("preview-errors") ?? document.createElement("pre");
  errors.id = "preview-errors";
  errors.style.cssText =
    "position:fixed;bottom:0;left:0;right:0;background:#a80000;color:#fff;font:11px monospace;padding:4px;z-index:9999;white-space:pre-wrap";
  errors.textContent += `${message}\n`;
  document.body.append(errors);
}

window.addEventListener("error", (event) =>
  reportError(`error: ${event.message} @ ${event.filename}:${event.lineno}`)
);
window.addEventListener("unhandledrejection", (event) =>
  reportError(`rejection: ${(event.reason as Error)?.message ?? String(event.reason)}`)
);

function scenario(): string {
  return runtimeScenario();
}

function switchSection(id: SectionId): void {
  for (const tab of Array.from(document.querySelectorAll<HTMLButtonElement>(".nav-tab"))) {
    const active = tab.dataset.section === id;
    tab.classList.toggle("active", active);
    tab.setAttribute("aria-selected", String(active));
  }
  // Только панели разделов: у кнопок навигации тоже есть data-section.
  // Управляем атрибутом hidden, а не классом: .hidden — тумблер для всех панелей.
  for (const section of Array.from(
    document.querySelectorAll<HTMLElement>(".main-content > [data-section]")
  )) {
    section.hidden = section.dataset.section !== id;
  }
  document.body.dataset.section = id;
}

function buildNav(): void {
  const nav = document.querySelector<HTMLElement>("[data-nav]");
  if (!nav) return;
  nav.replaceChildren();
  for (const section of SECTIONS) {
    const tab = document.createElement("button");
    tab.type = "button";
    tab.className = "nav-tab";
    tab.textContent = section.label;
    tab.dataset.section = section.id;
    tab.setAttribute("role", "tab");
    tab.onclick = () => switchSection(section.id);
    nav.append(tab);
  }
  switchSection("library");
}

function jsonResponse(body: unknown): Response {
  return new Response(JSON.stringify(body), {
    status: 200,
    headers: { "Content-Type": "application/json" },
  });
}

function overrideFetchForScenario(name: string): void {
  const realFetch = window.fetch.bind(window);
  window.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const raw = typeof input === "string" ? input : input.toString();
    const url = new URL(raw, location.origin);

    if (name === "error" && url.pathname === "/api/auth/config") {
      return new Response(JSON.stringify({ detail: "Не удалось получить режим входа." }), {
        status: 500,
      });
    }
    // «Ожидание входа»: окно диалога в браузере не открывается — показываем
    // сообщение, которое пользователь увидел бы при неудачном вызове Dialog API.
    if (name === "pending" && url.pathname === "/api/auth/google/start") {
      const error = { message: "Окно входа доступно только из панели PowerPoint." };
      (window as unknown as { Office?: unknown }).Office = {
        AsyncResultStatus: { Succeeded: "succeeded" },
        EventType: { DialogEventReceived: "DialogEventReceived" },
        context: {
          ui: {
            displayDialogAsync: (
              _url: string,
              _options: unknown,
              callback: (result: { status: string; error: typeof error }) => void
            ) => callback({ status: "failed", error }),
          },
        },
      };
      return jsonResponse({ state: "S".repeat(43), dialog_url: "/api/auth/google/open?x=1" });
    }
    if (name === "empty" && url.pathname === "/api/library") {
      return jsonResponse({ items: [], total: 0, limit: 20, offset: 0 });
    }
    if (name === "no-results" && url.pathname === "/api/library") {
      return jsonResponse({ items: [], total: 0, limit: 20, offset: 0 });
    }
    return realFetch(input, init);
  };
}

function renderStaticProfile(host: HTMLElement, name: string): void {
  const member = name === "member";
  const email = member ? "ivan.smirnov@company.ru" : "anna.petrova@company.ru";
  const section = document.createElement("section");
  section.className = "auth-panel";
  section.dataset.view = "profile";
  section.innerHTML = `
    <div class="auth-main"><div class="auth-actions">
      <div class="profile">
        <div class="profile-info">
          <p class="profile-email">${email}</p>
          <div class="profile-meta">
            <span class="role-badge role-${member ? "member" : "admin"}">${member ? "Участник" : "Администратор"}</span>
          </div>
        </div>
        <button type="button" class="ms-button-tertiary profile-signout">Выйти</button>
      </div>
    </div></div>`;
  host.replaceChildren(section);
}

function fillExportForm(): void {
  (document.getElementById("title") as HTMLInputElement).value = "Отчёт Q3 по продажам";
  (document.getElementById("description") as HTMLTextAreaElement).value =
    "Итоги третьего квартала: воронка, конверсия каналов и план на Q4.";
  (document.getElementById("tags") as HTMLInputElement).value = "продажи, q3, финансы";
}

async function main(): Promise<void> {
  installMockServer();
  const name = scenario();
  overrideFetchForScenario(name);

  buildNav();
  // initializeLibrary добавляет панель в переданный контейнер, поэтому даём ей
  // отдельный блок внутри .main-content (как в taskpane.html).
  const main = document.querySelector<HTMLElement>("[data-main]");
  const host = document.createElement("div");
  main?.append(host);
  const libraryHost = host;
  const authHost = document.querySelector<HTMLElement>("[data-auth]");
  if (!libraryHost || !authHost) return;

  const library = initializeLibrary(libraryHost);

  const signedInScenarios = [
    "member",
    "admin",
    "empty",
    "no-results",
    "delete-dialog",
    "sections",
    "history",
    "history-member",
  ];
  if (signedInScenarios.includes(name)) {
    renderStaticProfile(authHost, name);
    if (name === "no-results") {
      const search = document.querySelector<HTMLInputElement>(".search-input");
      if (search) search.value = "годовой";
    }
    library.setAvailable(name === "member" || name === "history-member" ? "member" : "admin");
  } else {
    initializeAuth(authHost, {
      onSignedIn(profile) {
        library.setAvailable(profile.role);
      },
      onLegacy() {
        switchSection("export");
      },
      onSignedOut() {
        library.setAvailable(null);
      },
    });
    if (name === "pending") {
      // Ждём экран входа: иначе клик попадает в «Повторить» при проверке режима.
      const timer = window.setInterval(() => {
        const login = authHost.querySelector<HTMLButtonElement>(".auth-primary");
        if (!login) return;
        window.clearInterval(timer);
        login.click();
      }, 100);
    }
  }

  if (name === "delete-dialog") {
    window.setTimeout(() => {
      void confirmDialog({
        title: "Удалить презентацию?",
        message:
          "«Отчёт Q3 по продажам» вместе со всеми версиями будет перемещена в корзину Google Drive. Восстановить её в библиотеке из корзины нельзя.",
        confirmLabel: "Удалить",
        cancelLabel: "Отмена",
        tone: "danger",
      });
    }, 400);
  }

  if (name === "sections") {
    fillExportForm();
    switchSection("export");
  }

  if (name === "history" || name === "history-member") {
    window.setTimeout(() => {
      const summary = document.querySelector<HTMLElement>(".card .versions-summary");
      summary?.click();
    }, 300);
  }
}

void main();
