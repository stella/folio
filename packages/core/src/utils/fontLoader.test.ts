import { expect, test } from "bun:test";

import { isLoading, loadFont, onFontsLoaded } from "./fontLoader";

test("system font probes share only pending work and retry after unsuccessful attempts", async () => {
  const previous = Object.getOwnPropertyDescriptor(globalThis, "document");
  const host = {};
  const family = "Retryable Test Face";
  const notifications: string[][] = [];
  const unsubscribe = onFontsLoaded((names) => notifications.push(names));
  try {
    Object.defineProperty(globalThis, "document", {
      configurable: true,
      value: host,
    });
    expect(await loadFont(family)).toBe(false);
    expect(isLoading()).toBe(false);

    let attempts = 0;
    Object.assign(host, {
      fonts: {
        load() {
          attempts++;
          if (attempts === 1) throw new TypeError("Invalid font descriptor");
          if (attempts === 2)
            return Promise.reject(new TypeError("Unavailable font"));
          return Promise.resolve([]);
        },
        check: () => attempts === 4,
      },
    });
    for (const reason of ["Invalid font descriptor", "Unavailable font"]) {
      const pending = loadFont(family);
      expect(loadFont(` ${family} `)).toBe(pending);
      expect(isLoading()).toBe(true);
      await expect(pending).rejects.toThrow(reason);
      expect(isLoading()).toBe(false);
    }
    expect(await loadFont(family)).toBe(false);
    expect(notifications).toEqual([]);
    expect(await loadFont(family)).toBe(true);
    expect(await loadFont(family)).toBe(true);
    expect(attempts).toBe(4);
    expect(notifications).toEqual([[family]]);
    expect(isLoading()).toBe(false);
  } finally {
    unsubscribe();
    if (previous) Object.defineProperty(globalThis, "document", previous);
    else Reflect.deleteProperty(globalThis, "document");
  }
});
