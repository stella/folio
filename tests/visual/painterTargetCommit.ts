import { Result } from "better-result";

/** What painted-target readiness reads of the page's font loading. */
export type PainterFontSet = {
  readonly status: FontFaceSetLoadStatus;
  /** Settles once nothing is loading; only waited on, never read. */
  readonly ready: Promise<unknown>;
};

type PainterTargetOptions<T> = {
  commit: () => void;
  read: () => T | null;
  subscribe: (listener: () => void) => () => void;
  /** The page's font set; `document.fonts` unless a test supplies one. */
  fonts?: PainterFontSet | null;
  timeoutMs?: number;
};

const PAINTED_TARGET_TIMEOUT_MS = 10_000;

const pageFonts = (): PainterFontSet | null =>
  typeof document === "undefined" ? null : document.fonts;

const loading = (fonts: PainterFontSet | null): fonts is PainterFontSet =>
  fonts !== null && fonts.status === "loading";

/** Commit current document paint before reading; numeric hit tests can match stale pages. */
const committedRead = <T>(
  {
    commit,
    read,
    subscribe,
  }: Omit<PainterTargetOptions<T>, "fonts" | "timeoutMs">,
  signal: AbortSignal,
): Promise<T> =>
  new Promise((resolve, reject) => {
    let phase: "committing" | "ready" | "settled" = "committing";
    const cleanup = () => {
      phase = "settled";
      unsubscribe();
      signal.removeEventListener("abort", onAbort);
    };
    const onAbort = () => {
      cleanup();
      reject(signal.reason);
    };
    const check = () => {
      if (phase !== "ready") return;
      const result = Result.try({
        try: () => ({ target: read() }),
        catch: (error: unknown) => error,
      });
      if (result.isErr()) {
        cleanup();
        reject(result.error);
        return;
      }
      if (result.value.target === null) return;
      cleanup();
      resolve(result.value.target);
    };
    const unsubscribe = subscribe(check);
    signal.addEventListener("abort", onAbort, { once: true });
    const committed = Result.try({
      try: commit,
      catch: (error: unknown) => error,
    });
    if (committed.isErr()) {
      cleanup();
      reject(committed.error);
      return;
    }
    phase = "ready";
    check();
  });

/**
 * A target read from paint that no font load can move.
 *
 * The editor measures text in the faces loaded when it lays out, and lays out
 * again when a face that changes a width loads later. Painting text can start
 * loading the `unicode-range` subsets it needs, so coordinates read while a
 * face loads name glyphs that the next layout moves, and a drag lands one
 * position off. So the paint is committed with nothing loading, the target is
 * read from it, and the read stands only when the layout it forces starts no
 * load; otherwise the fonts settle and the paint is committed and read again.
 */
export const resolvePainterTarget = <T>({
  fonts = pageFonts(),
  timeoutMs = PAINTED_TARGET_TIMEOUT_MS,
  ...options
}: PainterTargetOptions<T>): Promise<T> => {
  const controller = new AbortController();
  const { signal } = controller;
  const deadline = Promise.withResolvers<never>();
  const timeout = setTimeout(() => {
    const error = new Error("Timed out waiting for a painted browser target");
    controller.abort(error);
    deadline.reject(error);
  }, timeoutMs);
  // Settled fonts commit at once, so the subscription exists when this returns.
  const attempt = async (): Promise<T> => {
    signal.throwIfAborted();
    return loading(fonts)
      ? fonts.ready.then(attempt)
      : committedRead(options, signal).then((target) => {
          // Style and layout start the loads the painted text needs.
          if (typeof document !== "undefined")
            document.documentElement.getBoundingClientRect();
          return loading(fonts) ? attempt() : target;
        });
  };
  return Promise.race([attempt(), deadline.promise]).finally(() =>
    clearTimeout(timeout),
  );
};
