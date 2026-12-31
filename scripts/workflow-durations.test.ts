import { describe, expect, test } from "bun:test";
import { mkdtempSync, readdirSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { githubFetchJson } from "./workflow-durations";

const URL = "https://api.github.com/graphql";

const withCacheDir = async (run: (dir: string) => Promise<void>) => {
  const dir = mkdtempSync(path.join(tmpdir(), "workflow-durations-"));
  try {
    await run(dir);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
};

const okJson = (value: unknown) =>
  new Response(JSON.stringify(value), {
    status: 200,
    headers: { "content-type": "application/json" },
  });

const brokenBodyResponse = (cause: Error): Response => {
  const response = new Response("", { status: 200 });
  response.json = () => Promise.reject(cause);
  return response;
};

describe("githubFetchJson retries", () => {
  test("retries a dropped connection and succeeds on the next try", async () => {
    await withCacheDir(async (cache) => {
      const pauses: number[] = [];
      let calls = 0;
      const fetchJson = githubFetchJson({
        cache,
        token: "test-token",
        pause: async (ms) => {
          pauses.push(ms);
        },
        request: async () => {
          calls += 1;
          if (calls === 1) throw new Error("socket closed");
          return okJson({ ok: true });
        },
      });

      const result = await fetchJson(URL, '{"query":"{ viewer { login } }"}');
      expect(result).toEqual({ ok: true });
      expect(calls).toBe(2);
      expect(pauses).toEqual([1_000, 10_000]);
      expect(readdirSync(cache)).toHaveLength(1);
    });
  });

  test("retries a connection drop while reading the response body", async () => {
    await withCacheDir(async (cache) => {
      const pauses: number[] = [];
      let calls = 0;
      const fetchJson = githubFetchJson({
        cache,
        token: "test-token",
        pause: async (ms) => {
          pauses.push(ms);
        },
        request: async () => {
          calls += 1;
          if (calls === 1)
            return brokenBodyResponse(new Error("unexpected EOF"));
          return okJson({ recovered: true });
        },
      });

      const result = await fetchJson(URL);
      expect(result).toEqual({ recovered: true });
      expect(calls).toBe(2);
      expect(pauses).toEqual([1_000, 10_000]);
      expect(readdirSync(cache)).toHaveLength(1);
    });
  });

  test("retries gateway errors and succeeds on the next try", async () => {
    const pauses: number[] = [];
    let calls = 0;
    const fetchJson = githubFetchJson({
      token: "test-token",
      pause: async (ms) => {
        pauses.push(ms);
      },
      request: async () => {
        calls += 1;
        if (calls === 1) return new Response("bad gateway", { status: 502 });
        return okJson({ status: "ok" });
      },
    });

    expect(await fetchJson(URL)).toEqual({ status: "ok" });
    expect(calls).toBe(2);
    expect(pauses).toEqual([1_000, 10_000]);
  });

  test("stops after a fixed number of tries with URL and last cause, leaving no cache file", async () => {
    await withCacheDir(async (cache) => {
      const pauses: number[] = [];
      let calls = 0;
      const fetchJson = githubFetchJson({
        cache,
        token: "test-token",
        pause: async (ms) => {
          pauses.push(ms);
        },
        request: async () => {
          calls += 1;
          throw new Error(`connection reset #${String(calls)}`);
        },
      });

      await expect(fetchJson(URL)).rejects.toThrow(
        `GitHub request failed after 3 tries (connection reset #3): ${URL}`,
      );
      expect(calls).toBe(3);
      expect(pauses).toEqual([1_000, 10_000, 10_000]);
      expect(readdirSync(cache)).toEqual([]);
    });
  });

  test("stops after repeated body read drops with URL and last cause, leaving no cache file", async () => {
    await withCacheDir(async (cache) => {
      let calls = 0;
      const fetchJson = githubFetchJson({
        cache,
        token: "test-token",
        pause: async () => {},
        request: async () => {
          calls += 1;
          return brokenBodyResponse(
            new Error(`stream aborted #${String(calls)}`),
          );
        },
      });

      await expect(fetchJson(URL)).rejects.toThrow(
        `GitHub response read failed after 3 tries (stream aborted #3): ${URL}`,
      );
      expect(calls).toBe(3);
      expect(readdirSync(cache)).toEqual([]);
    });
  });

  for (const status of [401, 404]) {
    test(`does not retry HTTP ${String(status)} and leaves no cache file`, async () => {
      await withCacheDir(async (cache) => {
        const pauses: number[] = [];
        let calls = 0;
        const fetchJson = githubFetchJson({
          cache,
          token: "test-token",
          pause: async (ms) => {
            pauses.push(ms);
          },
          request: async () => {
            calls += 1;
            return new Response("error", { status });
          },
        });

        await expect(fetchJson(URL)).rejects.toThrow(
          `GitHub request failed with ${String(status)}: ${URL}`,
        );
        expect(calls).toBe(1);
        expect(pauses).toEqual([1_000]);
        expect(readdirSync(cache)).toEqual([]);
      });
    });
  }
});
