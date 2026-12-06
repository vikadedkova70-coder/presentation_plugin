import officeAddins from "eslint-plugin-office-addins";
import tsParser from "@typescript-eslint/parser";

const browserGlobals = {
  AbortController: "readonly",
  AbortSignal: "readonly",
  Blob: "readonly",
  Event: "readonly",
  EventTarget: "readonly",
  File: "readonly",
  FileReader: "readonly",
  FormData: "readonly",
  Headers: "readonly",
  HTMLAnchorElement: "readonly",
  HTMLButtonElement: "readonly",
  HTMLDetailsElement: "readonly",
  HTMLDivElement: "readonly",
  HTMLElement: "readonly",
  HTMLElementTagNameMap: "readonly",
  HTMLFormElement: "readonly",
  HTMLInputElement: "readonly",
  HTMLLIElement: "readonly",
  HTMLParagraphElement: "readonly",
  HTMLSpanElement: "readonly",
  HTMLTextAreaElement: "readonly",
  HTMLUListElement: "readonly",
  KeyboardEvent: "readonly",
  Node: "readonly",
  Office: "readonly",
  RequestInit: "readonly",
  RequestInfo: "readonly",
  Response: "readonly",
  TextEncoder: "readonly",
  URL: "readonly",
  URLSearchParams: "readonly",
  btoa: "readonly",
  console: "readonly",
  crypto: "readonly",
  document: "readonly",
  fetch: "readonly",
  globalThis: "readonly",
  location: "readonly",
  setTimeout: "readonly",
  window: "readonly",
};

export default [
  ...officeAddins.configs.recommended,
  {
    files: ["src/**/*.{js,mjs,cjs,ts,cts,mts}"],
    plugins: {
      "office-addins": officeAddins,
    },
    languageOptions: {
      parser: tsParser,
      globals: browserGlobals,
    },
  },
  {
    files: ["src/office/open_presentation.ts"],
    languageOptions: { globals: { PowerPoint: "readonly" } },
  },
];