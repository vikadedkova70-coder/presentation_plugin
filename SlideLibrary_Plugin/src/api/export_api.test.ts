import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  buildBatchExportFormData,
  ExportApiError,
  uploadPresentation,
  uploadPresentations,
} from "./export_api";
import type { PresentationFileData } from "../office/presentation";
import { CONFIG } from "../types/config";

const fetchMock = vi.fn<typeof fetch>();

function makeFile(fileName: string): PresentationFileData {
  return {
    blob: new Blob([fileName], {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    }),
    fileName,
  };
}

function makeSuccessfulItem(index: number, filename: string) {
  const driveFileId = `drive-id-${index}`;
  return {
    index,
    filename,
    id: index + 1,
    presentation_id: index + 1,
    version_number: 1,
    is_active: true,
    title: filename.replace(/\.pptx$/i, ""),
    status: "success",
    sha256: `hash-${index}`,
    drive_file_id: driveFileId,
    drive_url: `https://drive.google.com/file/d/${driveFileId}/view`,
  };
}

function response(body: unknown, status: number): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "Content-Type": "application/json" },
  });
}

beforeEach(() => {
  vi.useFakeTimers();
  vi.stubGlobal("window", {
    setTimeout: globalThis.setTimeout.bind(globalThis),
    clearTimeout: globalThis.clearTimeout.bind(globalThis),
  });
  vi.stubGlobal("fetch", fetchMock);
  fetchMock.mockReset();
});

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe("batch export API", () => {
  it("builds multipart data with repeated files and shared metadata", () => {
    const formData = buildBatchExportFormData([makeFile("first.pptx"), makeFile("second.pptx")], {
      description: "Quarterly report",
      tags: ["finance", "2026"],
    });

    const uploadedFiles = formData.getAll("files");
    expect(uploadedFiles).toHaveLength(2);
    if (!(uploadedFiles[0] instanceof File) || !(uploadedFiles[1] instanceof File)) {
      throw new Error("Expected uploaded files in multipart form data");
    }
    expect(uploadedFiles[0].name).toBe("first.pptx");
    expect(uploadedFiles[1].name).toBe("second.pptx");
    expect(formData.get("description")).toBe("Quarterly report");
    expect(formData.get("tags")).toBe("finance, 2026");
  });

  it("accepts HTTP 201 when every batch item succeeds", async () => {
    fetchMock.mockResolvedValueOnce(
      response(
        {
          results: [makeSuccessfulItem(0, "first.pptx"), makeSuccessfulItem(1, "second.pptx")],
          total: 2,
          succeeded: 2,
          duplicates: 0,
          failed: 0,
        },
        201
      )
    );

    const result = await uploadPresentations([makeFile("first.pptx"), makeFile("second.pptx")], {
      description: "Quarterly report",
      tags: ["finance"],
    });

    expect(result.results.map((item) => item.status)).toEqual(["success", "success"]);
    expect(result.succeeded).toBe(2);
  });

  it("returns per-file success, duplicate, and failure results from HTTP 207", async () => {
    fetchMock.mockResolvedValueOnce(
      response(
        {
          results: [
            {
              index: 0,
              filename: "first.pptx",
              id: 11,
              presentation_id: 7,
              version_number: 1,
              is_active: true,
              title: "first",
              status: "success",
              sha256: "hash",
              drive_file_id: "drive-id",
              drive_url: "https://drive.google.com/file/d/drive-id/view",
            },
            {
              index: 1,
              filename: "duplicate.pptx",
              status: "duplicate",
              code: 409,
              error: "Already uploaded",
              drive_url: "https://drive.google.com/file/d/existing/view",
            },
            {
              index: 2,
              filename: "invalid.pdf",
              status: "failed",
              code: 415,
              error: "Only PPTX files are supported",
              drive_url: null,
            },
          ],
          total: 3,
          succeeded: 1,
          duplicates: 1,
          failed: 1,
        },
        207
      )
    );

    const result = await uploadPresentations(
      [makeFile("first.pptx"), makeFile("duplicate.pptx"), makeFile("invalid.pdf")],
      { description: "", tags: [] }
    );

    expect(result.results.map((item) => item.status)).toEqual(["success", "duplicate", "failed"]);
    expect(result.results[1].drive_url).toBe("https://drive.google.com/file/d/existing/view");
    expect(result.duplicates).toBe(1);
    expect(fetchMock).toHaveBeenCalledOnce();
    expect(fetchMock.mock.calls[0][0]).toBe("/api/exports/batch");

    const requestBody = fetchMock.mock.calls[0][1]?.body;
    if (!(requestBody instanceof FormData)) {
      throw new Error("Batch request body was not FormData");
    }
    expect(requestBody.getAll("files")).toHaveLength(3);
  });

  it("rejects malformed batch summaries instead of treating them as successful", async () => {
    fetchMock.mockResolvedValueOnce(
      response(
        {
          results: [],
          total: 1,
          succeeded: 1,
          duplicates: 0,
          failed: 0,
        },
        207
      )
    );

    await expect(
      uploadPresentations([makeFile("first.pptx")], { description: "", tags: [] })
    ).rejects.toMatchObject({
      name: "ExportApiError",
      status: 207,
    });
  });
});

describe("export API transport errors", () => {
  it.each([
    { status: 413, message: "Превышен максимальный размер файла." },
    { status: 502, message: "Ошибка сохранения в Google Drive." },
  ])("maps HTTP $status to an export error", async ({ status, message }) => {
    fetchMock.mockResolvedValueOnce(response({ detail: "server detail" }, status));

    await expect(uploadPresentation(new FormData())).rejects.toMatchObject({
      name: "ExportApiError",
      status,
      message,
    });
  });

  it("reports timeout without retrying the upload", async () => {
    fetchMock.mockImplementation(
      (_input, init) =>
        new Promise((_resolve, reject) => {
          const signal = init?.signal;
          if (!signal) {
            reject(new Error("Missing abort signal"));
            return;
          }

          const abortError = new Error("Request aborted");
          abortError.name = "AbortError";
          signal.addEventListener("abort", () => reject(abortError), { once: true });
        })
    );

    const request = uploadPresentation(new FormData());
    const timedOut = expect(request).rejects.toMatchObject({
      name: "ExportApiError",
      status: 0,
      message: "Превышено время ожидания ответа сервера.",
    });
    await vi.advanceTimersByTimeAsync(CONFIG.REQUEST_TIMEOUT_MS);

    await timedOut;
    expect(fetchMock).toHaveBeenCalledOnce();
  });

  it("reports user cancellation without retrying the upload", async () => {
    fetchMock.mockImplementation(
      (_input, init) =>
        new Promise((_resolve, reject) => {
          const signal = init?.signal;
          if (!signal) {
            reject(new Error("Missing abort signal"));
            return;
          }

          const abortError = new Error("Request aborted");
          abortError.name = "AbortError";
          signal.addEventListener("abort", () => reject(abortError), { once: true });
        })
    );

    const externalController = new AbortController();
    const request = uploadPresentation(new FormData(), externalController.signal);
    const cancelled = expect(request).rejects.toMatchObject({
      name: "ExportApiError",
      status: 0,
      cancelled: true,
    });
    externalController.abort();

    await cancelled;
    expect(fetchMock).toHaveBeenCalledOnce();
  });
});

describe("single export API response", () => {
  it("accepts the expanded backend response containing version metadata", async () => {
    const result = {
      id: 11,
      presentation_id: 7,
      version_number: 1,
      is_active: true,
      title: "presentation",
      status: "success",
      sha256: "hash",
      drive_file_id: "drive-id",
      drive_url: "https://drive.google.com/file/d/drive-id/view",
    };
    fetchMock.mockResolvedValueOnce(response(result, 201));

    await expect(uploadPresentation(new FormData())).resolves.toEqual(result);
  });

  it("preserves the existing duplicate error link", async () => {
    fetchMock.mockResolvedValueOnce(
      response(
        {
          detail: {
            message: "Already uploaded",
            drive_url: "https://drive.google.com/file/d/existing/view",
          },
        },
        409
      )
    );

    const request = uploadPresentation(new FormData());
    await expect(request).rejects.toBeInstanceOf(ExportApiError);
    await expect(request).rejects.toMatchObject({
      name: "ExportApiError",
      driveUrl: "https://drive.google.com/file/d/existing/view",
    });
  });
});
