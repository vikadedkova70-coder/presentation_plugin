import { afterEach, expect, it, vi } from "vitest";

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
});

it("restores a session in a new panel and clears it when the server expires it", async () => {
  const saved = new Map<string, string>();
  const user = { sub: "example-account", role: "admin", email: "example@gmail.com" };
  let expires = false;
  vi.stubGlobal("window", {
    localStorage: {
      getItem: (key: string) => saved.get(key) ?? null,
      setItem: (key: string, value: string) => saved.set(key, value),
      removeItem: (key: string) => saved.delete(key),
    },
  });
  vi.stubGlobal("fetch", (path: string, init?: RequestInit) => {
    if (path === "/api/auth/session") {
      return Response.json({ user, access_token: "slidoteka-token" });
    }
    if (expires || new Headers(init?.headers).get("Authorization") !== "Bearer slidoteka-token") {
      return new Response(null, { status: 401 });
    }
    return Response.json(user);
  });

  const firstPane = await import("./auth_api.js");
  await firstPane.exchangeGoogleCode("google-code", "state", "verifier");
  vi.resetModules();
  const newPane = await import("./auth_api.js");
  expect(newPane.isSignedIn()).toBe(true);
  expect(await newPane.getProfile()).toEqual(user);

  expires = true;
  await expect(newPane.getProfile()).rejects.toMatchObject({ code: "expired" });
  vi.resetModules();
  const freshPane = await import("./auth_api.js");
  expect(freshPane.isSignedIn()).toBe(false);
  expect(saved.size).toBe(0);
});
