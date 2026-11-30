import officeAddins from "eslint-plugin-office-addins";
import tsParser from "@typescript-eslint/parser";

const browserGlobals = {
  AbortController: "readonly",
  AbortSignal: "readonly",
  Blob: "readonly",
  Event: "readonly",
  File: "readonly",
  FormData: "readonly",
  HTMLAnchorElement: "readonly",
  HTMLButtonElement: "readonly",
  HTMLElement: "readonly",
  HTMLFormElement: "readonly",
  HTMLInputElement: "readonly",
  HTMLParagraphElement: "readonly",
  HTMLTextAreaElement: "readonly",
  HTMLUListElement: "readonly",
  Office: "readonly",
  Response: "readonly",
  URL: "readonly",
  console: "readonly",
  document: "readonly",
  fetch: "readonly",
  globalThis: "readonly",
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
];