import { describe, expect, test } from "bun:test";

import {
  bindRefWithViewPolicy,
  DOCX_EDITOR_REF_NO_VIEW_KEYS,
  FOLIO_EDITOR_NO_VIEW_KEYS,
  PAGED_EDITOR_REF_NO_VIEW_KEYS,
} from "./refViewPolicy";

describe("bindRefWithViewPolicy", () => {
  test("ensures view by default for every unlisted method and nested object, skipping only noViewKeys", () => {
    type SampleRef = {
      mutate: (value: string) => string;
      unlistedFutureMethod: () => string;
      nested: { start: (id: string) => string };
      readOnly: () => number;
    };
    const noView = new Set<string>(["readOnly"]);
    const order: string[] = [];
    const raw: SampleRef = {
      mutate: (value) => {
        order.push(`mutate:${value}`);
        return `ok:${value}`;
      },
      unlistedFutureMethod: () => {
        order.push("unlisted");
        return "safe";
      },
      nested: {
        start: (id) => {
          order.push(`nested:${id}`);
          return id;
        },
      },
      readOnly: () => {
        order.push("readOnly");
        return 42;
      },
    };
    const bound = bindRefWithViewPolicy(raw, noView, () => {
      order.push("ensureView");
    });

    expect(bound.readOnly()).toBe(42);
    expect(order).toEqual(["readOnly"]);

    expect(bound.mutate("x")).toBe("ok:x");
    expect(bound.unlistedFutureMethod()).toBe("safe");
    expect(bound.nested.start("a")).toBe("a");
    expect(order).toEqual([
      "readOnly",
      "ensureView",
      "mutate:x",
      "ensureView",
      "unlisted",
      "ensureView",
      "nested:a",
    ]);
  });

  test.each([
    ["DOCX_EDITOR_REF_NO_VIEW_KEYS", DOCX_EDITOR_REF_NO_VIEW_KEYS],
    ["PAGED_EDITOR_REF_NO_VIEW_KEYS", PAGED_EDITOR_REF_NO_VIEW_KEYS],
    ["FOLIO_EDITOR_NO_VIEW_KEYS", FOLIO_EDITOR_NO_VIEW_KEYS],
  ])(
    "skips ensureView only for keys in %s and ensures for any other method",
    (_name, noViewKeys) => {
      const raw: Record<string, () => string> = {
        __arbitraryUnlistedMethod__: () => "unlisted",
      };
      for (const key of noViewKeys) {
        raw[key] = () => key;
      }
      let ensureCalls = 0;
      const bound = bindRefWithViewPolicy(raw, noViewKeys, () => {
        ensureCalls += 1;
      });

      for (const key of noViewKeys) {
        const before = ensureCalls;
        expect(bound[key]?.()).toBe(key);
        expect(ensureCalls).toBe(before);
      }

      const beforeUnlisted = ensureCalls;
      expect(bound["__arbitraryUnlistedMethod__"]?.()).toBe("unlisted");
      expect(ensureCalls).toBe(beforeUnlisted + 1);
    },
  );
});
