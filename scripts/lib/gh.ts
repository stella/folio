import { TaggedError } from "better-result";

/** How long one `gh` call may run before it is killed. */
export const GH_TIMEOUT_MS = 60_000;
/** Waits before each retry; a rate limit waits longer. */
const BACKOFF_MS = [2_000, 10_000, 30_000] as const;
const RATE_LIMIT_BACKOFF_MS = [30_000, 60_000, 120_000] as const;

/**
 * Which failures a call may be retried after. A read or an idempotent write
 * (`edit`, `label`, `reopen`) retries after a timeout, a 5xx or a rate limit.
 * A create or a comment retries only after a rate limit, which GitHub refuses
 * before doing anything: after a timeout or a 5xx it may already exist.
 */
export const GH_RETRY = {
  always: "always",
  rateLimitOnly: "rate-limit-only",
} as const;
export type GhRetry = (typeof GH_RETRY)[keyof typeof GH_RETRY];

export type GhOutcome =
  | { type: "exited"; exitCode: number; stdout: string; stderr: string }
  | { type: "timed-out" };

export class GhError extends TaggedError("GhError")<{ message: string }> {}

const RATE_LIMITED = /rate limit|HTTP 429|abuse detection/iu;
const SERVER_ERROR =
  /HTTP 5\d\d|connection reset|unexpected EOF|i\/o timeout|TLS handshake timeout/iu;

const spawnGh = async (
  args: readonly string[],
  timeoutMs: number,
): Promise<GhOutcome> => {
  const child = Bun.spawn(["gh", ...args], {
    stdout: "pipe",
    stderr: "pipe",
    timeout: timeoutMs,
    killSignal: "SIGKILL",
  });
  const [stdout, stderr, exitCode] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
    child.exited,
  ]);
  // Only the timeout kills it.
  if (child.signalCode !== null) return { type: "timed-out" };
  return { type: "exited", exitCode, stdout, stderr };
};

export type GhOptions = {
  retry?: GhRetry;
  timeoutMs?: number;
  run?: (args: readonly string[], timeoutMs: number) => Promise<GhOutcome>;
  sleep?: (ms: number) => Promise<void>;
};

/** Run `gh` with a timeout, retrying what `retry` allows; its stdout. */
export const gh = async (
  args: readonly string[],
  {
    retry = GH_RETRY.always,
    timeoutMs = GH_TIMEOUT_MS,
    run = spawnGh,
    sleep = Bun.sleep,
  }: GhOptions = {},
): Promise<string> => {
  for (let attempt = 0; ; attempt += 1) {
    // oxlint-disable-next-line no-await-in-loop -- attempts follow each other
    const outcome = await run(args, timeoutMs);
    if (outcome.type === "exited" && outcome.exitCode === 0)
      return outcome.stdout;
    const rateLimited =
      outcome.type === "exited" && RATE_LIMITED.test(outcome.stderr);
    const transient =
      outcome.type === "timed-out" || SERVER_ERROR.test(outcome.stderr);
    const wait = (rateLimited ? RATE_LIMIT_BACKOFF_MS : BACKOFF_MS).at(attempt);
    if (
      wait === undefined ||
      !(rateLimited || (retry === GH_RETRY.always && transient))
    ) {
      const failure =
        outcome.type === "timed-out"
          ? `timed out after ${timeoutMs} ms`
          : outcome.stderr.trim() || `exit code ${outcome.exitCode}`;
      throw new GhError({
        message: `gh ${args.slice(0, 2).join(" ")} failed after ${attempt + 1} attempts: ${failure}`,
      });
    }
    // oxlint-disable-next-line no-await-in-loop -- backoff before the next attempt
    await sleep(wait);
  }
};
