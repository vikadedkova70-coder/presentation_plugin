import { getPresentationFile, type LibraryItem } from "../api/library_api";

const MAX_OPEN_BYTES = 53_760_000;

function download(blob: Blob, disposition: string, title: string): void {
  const encoded = /filename\*=UTF-8''([^;]+)/i.exec(disposition)?.[1];
  let name = /filename="([^"]+)"/i.exec(disposition)?.[1] || `${title}.pptx`;
  if (encoded) {
    try {
      name = decodeURIComponent(encoded);
    } catch {
      /* Use the fallback filename. */
    }
  }
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

function toBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result).split(",", 2)[1]);
    reader.onerror = () => reject(new Error("Не удалось прочитать PPTX."));
    reader.readAsDataURL(blob);
  });
}

export async function openLibraryPresentation(item: LibraryItem): Promise<"opened" | "downloaded"> {
  const { blob, disposition } = await getPresentationFile(item.presentation_id);
  if (
    blob.size <= MAX_OPEN_BYTES &&
    typeof PowerPoint !== "undefined" &&
    typeof Office !== "undefined" &&
    Office.context?.requirements?.isSetSupported("PowerPointApi", "1.1") &&
    typeof PowerPoint.createPresentation === "function"
  ) {
    await PowerPoint.createPresentation(await toBase64(blob));
    return "opened";
  }
  download(blob, disposition, item.title);
  return "downloaded";
}
