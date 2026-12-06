/**
 * Демо-данные и фейковый сервер для предпросмотра панели без бэкенда.
 * Используется только страницей mock/preview.html и npm run mock:preview.
 */
import { runtimeScenario } from "./preview-runtime";

const VERSIONS = [
  {
    id: 32,
    presentation_id: 12,
    version_number: 3,
    title: "Отчёт Q3 по продажам (версия 3)",
    status: "success",
    is_active: true,
    size_bytes: 6_400_000,
    drive_url: "https://drive.google.com/file/d/1AbC/view",
    drive_unavailable_at: null,
    error: null,
    retry_count: 0,
    created_at: "2026-12-05T09:20:00Z",
  },
  {
    id: 21,
    presentation_id: 12,
    version_number: 2,
    title: "Отчёт Q3 по продажам (версия 2)",
    status: "success",
    is_active: false,
    size_bytes: 5_900_000,
    drive_url: "https://drive.google.com/file/d/1DeF/view",
    drive_unavailable_at: null,
    error: null,
    retry_count: 0,
    created_at: "2026-11-18T14:05:00Z",
  },
  {
    id: 14,
    presentation_id: 12,
    version_number: 1,
    title: "Отчёт Q3 по продажам",
    status: "success",
    is_active: false,
    size_bytes: 5_200_000,
    drive_url: null,
    drive_unavailable_at: "2026-11-20T08:00:00Z",
    error: null,
    retry_count: 0,
    created_at: "2026-11-02T10:15:00Z",
  },
  {
    id: 9,
    presentation_id: 12,
    version_number: 0,
    title: "Отчёт Q3 по продажам",
    status: "failed",
    is_active: false,
    size_bytes: null,
    drive_url: null,
    drive_unavailable_at: null,
    error: "Ошибка сохранения в Google Drive",
    retry_count: 2,
    created_at: "2026-11-02T10:10:00Z",
  },
];

const LIBRARY = [
  {
    presentation_id: 12,
    version_id: 32,
    version_number: 3,
    title: "Отчёт Q3 по продажам",
    description: "Итоги третьего квартала: воронка, конверсия каналов и план на Q4.",
    tags: ["продажи", "q3", "финансы"],
    size_bytes: 6_400_000,
    created_at: "2026-12-05T09:20:00Z",
    can_delete: true,
  },
  {
    presentation_id: 7,
    version_id: 18,
    version_number: 1,
    title: "Брендбук 2026",
    description: "Логотип, палитра, типографика и правила использования фирменного стиля.",
    tags: ["дизайн", "бренд"],
    size_bytes: 18_200_000,
    created_at: "2026-11-24T11:40:00Z",
    can_delete: false,
  },
  {
    presentation_id: 4,
    version_id: 11,
    version_number: 2,
    title: "Онбординг новых сотрудников",
    description: null,
    tags: ["hr", "обучение"],
    size_bytes: 3_100_000,
    created_at: "2026-11-11T08:00:00Z",
    can_delete: false,
  },
];

const JOURNAL = [
  {
    id: 40,
    presentation_id: 12,
    version_number: 3,
    is_active: true,
    retry_count: 0,
    title: "Отчёт Q3 по продажам",
    description: "Итоги третьего квартала",
    tags: "продажи,q3",
    filename: "report-q3-v3.pptx",
    sha256: "ab12",
    size_bytes: 6_400_000,
    status: "success",
    drive_url: "https://drive.google.com/file/d/1AbC/view",
    drive_unavailable_at: null,
    deleted_at: null,
    error: null,
    created_at: "2026-12-05T09:20:00Z",
  },
  {
    id: 39,
    presentation_id: 8,
    version_number: 1,
    is_active: true,
    retry_count: 0,
    title: "Шаблон КП",
    description: null,
    tags: "продажи",
    filename: "kp-template.pptx",
    sha256: "cd34",
    size_bytes: 2_400_000,
    status: "success",
    drive_url: null,
    drive_unavailable_at: "2026-12-03T17:00:00Z",
    deleted_at: "2026-12-03T16:55:00Z",
    error: null,
    created_at: "2026-11-30T12:00:00Z",
  },
  {
    id: 38,
    presentation_id: 7,
    version_number: 1,
    is_active: false,
    retry_count: 2,
    title: "Брендбук 2026",
    description: null,
    tags: "дизайн",
    filename: "brandbook.pptx",
    sha256: "ef56",
    size_bytes: null,
    status: "failed",
    drive_url: null,
    drive_unavailable_at: null,
    deleted_at: null,
    error: "Ошибка сохранения в Google Drive",
    created_at: "2026-11-24T11:40:00Z",
  },
  {
    id: 37,
    presentation_id: 6,
    version_number: 2,
    is_active: false,
    retry_count: 0,
    title: "Маркетинг-план",
    description: null,
    tags: "маркетинг",
    filename: "marketing.pptx",
    sha256: "90ab",
    size_bytes: 1_200_000,
    status: "pending",
    drive_url: null,
    drive_unavailable_at: null,
    deleted_at: null,
    error: null,
    created_at: "2026-11-22T09:05:00Z",
  },
];

const PROFILE = { sub: "123", email: "anna.petrova@company.ru", role: "admin" };

function json(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "Content-Type": "application/json" },
  });
}

function filterLibrary(url: URL) {
  const q = (url.searchParams.get("q") || "").toLowerCase();
  const tag = (url.searchParams.get("tag") || "").toLowerCase();
  return LIBRARY.filter((item) => {
    const matchesQuery = !q || `${item.title} ${item.description ?? ""}`.toLowerCase().includes(q);
    const matchesTag = !tag || item.tags.some((value) => value.toLowerCase() === tag);
    return matchesQuery && matchesTag;
  });
}

export function installMockServer(): void {
  const scenario = runtimeScenario();
  window.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const raw = typeof input === "string" ? input : input.toString();
    const url = new URL(raw, location.origin);
    const path = url.pathname.replace(/^\/api/, "");
    const method = init?.method ?? "GET";

    if (path === "/auth/config") return json({ mode: "google" });
    if (path === "/auth/google/start") {
      return json({ state: "S".repeat(43), dialog_url: "/api/auth/google/open?state=1" });
    }
    if (path === "/auth/session") return json({ access_token: "mock", user: PROFILE });
    if (path === "/auth/me") return json(PROFILE);
    if (path === "/auth/logout") return new Response(null, { status: 204 });

    if (path === "/library" && method === "GET") {
      const items = filterLibrary(url);
      return json({ items, total: items.length, limit: 20, offset: 0 });
    }
    if (/^\/library\/\d+$/.test(path) && method === "DELETE") {
      return new Response(null, { status: 204 });
    }
    if (/^\/library\/\d+\/file$/.test(path)) return new Response("PK", { status: 404 });

    if (/^\/exports\/\d+\/versions$/.test(path)) {
      if (method === "GET") {
        const items =
          scenario === "member"
            ? VERSIONS.filter((version) => version.status === "success")
            : VERSIONS;
        return json({ presentation_id: 12, versions: items });
      }
      return json({});
    }
    if (/^\/exports\/\d+\/versions\/\d+\/activate$/.test(path)) {
      return json({
        presentation_id: 12,
        active_version_id: 21,
        drive_file_id: "x",
        drive_url: "y",
      });
    }
    if (path === "/exports" && method === "GET") {
      const status = url.searchParams.get("status");
      const items = status ? JOURNAL.filter((entry) => entry.status === status) : JOURNAL;
      return json({ items, total: items.length, limit: 20, offset: 0 });
    }
    if (path === "/exports/sync-drive") {
      return json({
        total: 12,
        imported: 10,
        duplicates: 1,
        unavailable: 2,
        failed: 1,
        errors: [{ filename: "broken.pptx", error: "Файл повреждён" }],
      });
    }
    if (path === "/exports") return json({});
    return json({ detail: "not found" }, 404);
  };
}
