/* global Blob, File, FormData, Response, fetch, globalThis */

import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  buildBatchExportFormData,
  ExportApiError,
  uploadPresentation,
  uploadPresentations,
} from "./export_api";
import type { PresentationFileData } from "../office/presentation";

const fetchMock = vi.fn<typeof fetch>();

function makeFile(fileName: string): PresentationFileData {
  return {
    blob: new Blob([fileName], {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    }),
    fileName,
  };
}

function response(body: unknown, status: number): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "Content-Type": "application/json" },
  });
}

beforeEach(() => {
  vi.stubGlobal("window", {
    setTimeout: globalThis.setTimeout.bind(globalThis),
    clearTimeout: globalThis.clearTimeout.bind(globalThis),
  });
  vi.stubGlobal("fetch", fetchMock);
  fetchMock.mockReset();
});

afterEach(() => {
  vi.unstubAllGlobals();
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
