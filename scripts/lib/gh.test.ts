import { describe, expect, test } from "bun:test";

import { gh, GH_RETRY, GH_TIMEOUT_MS, type GhOutcome } from "./gh";

const ok = (stdout: string): GhOutcome => ({
  type: "exited",
  exitCode: 0,
  stdout,
  stderr: "",
});
const failed = (stderr: string): GhOutcome => ({
  type: "exited",
  exitCode: 1,
  stdout: "",
  stderr,
});
const SERVER = failed("HTTP 502: Bad Gateway (https://api.github.com/...)");
const RATE = failed("HTTP 403: API rate limit exceeded for installation");
const TIMED_OUT = { type: "timed-out" } as const satisfies GhOutcome;

const scripted = (outcomes: GhOutcome[]) => {
  const calls: { args: readonly string[]; timeoutMs: number }[] = [];
  const waits: number[] = [];
  return {
    calls,
    waits,
    options: {
      run: async (args: readonly string[], timeoutMs: number) => {
        calls.push({ args, timeoutMs });
        const next = outcomes.shift();
        if (next === undefined) throw new Error("No scripted outcome left");
        return next;
      },
      sleep: async (ms: number) => {
        waits.push(ms);
      },
    },
  };
};

describe("gh", () => {
  test("every call carries the timeout", async () => {
    const fake = scripted([ok("[]")]);
    expect(await gh(["api", "repos/{owner}/{repo}/issues"], fake.options)).toBe(
      "[]",
    );
    expect(fake.calls).toEqual([
      {
        args: ["api", "repos/{owner}/{repo}/issues"],
        timeoutMs: GH_TIMEOUT_MS,
      },
    ]);
  });

  test("a read retries after a 5xx, a timeout and a rate limit", async () => {
    const fake = scripted([SERVER, TIMED_OUT, RATE, ok("done")]);
    expect(await gh(["issue", "edit"], fake.options)).toBe("done");
    expect(fake.calls).toHaveLength(4);
    expect(fake.waits).toHaveLength(3);
    // A rate limit waits longer than a server error.
    expect(fake.waits[2]).toBeGreaterThan(fake.waits[0] ?? 0);
  });

  test("a create retries only after a rate limit, never after a 5xx or a timeout", async () => {
    const limited = scripted([RATE, ok("https://github.com/o/r/issues/1")]);
    expect(
      await gh(["issue", "create"], {
        ...limited.options,
        retry: GH_RETRY.rateLimitOnly,
      }),
    ).toBe("https://github.com/o/r/issues/1");
    for (const outcome of [SERVER, TIMED_OUT]) {
      const fake = scripted([outcome, ok("duplicate")]);
      // oxlint-disable-next-line no-await-in-loop -- one case at a time
      await expect(
        gh(["issue", "create"], {
          ...fake.options,
          retry: GH_RETRY.rateLimitOnly,
        }),
      ).rejects.toThrow("gh issue create failed after 1 attempts");
      expect(fake.calls).toHaveLength(1);
    }
  });

  test("a client error fails at once, and retries stop after the last backoff", async () => {
    const notFound = scripted([failed("HTTP 404: Not Found")]);
    await expect(gh(["api", "x"], notFound.options)).rejects.toThrow(
      "HTTP 404: Not Found",
    );
    expect(notFound.calls).toHaveLength(1);
    const down = scripted([SERVER, SERVER, SERVER, SERVER, SERVER]);
    await expect(gh(["api", "x"], down.options)).rejects.toThrow(
      "failed after 4 attempts",
    );
    expect(down.calls).toHaveLength(4);
  });
});
