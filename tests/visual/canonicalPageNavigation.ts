import type { Page, Request } from "@playwright/test";

import type {} from "../parity/canonicalBridge";

type NavigationState =
  | { status: "settled" }
  | {
      status: "loading";
      request: Request;
      commitment: "pending" | "committed";
      load: {
        promise: Promise<void>;
        complete: () => void;
        fail: (reason: string) => void;
      } | null;
    }
  | { status: "failed"; reason: string };

const owners = new WeakMap<Page, { current: NavigationState }>();

/** Observe requests before a navigation commits and destroys the old context. */
export const observeCanonicalPageNavigation = (page: Page) => {
  const existing = owners.get(page);
  if (existing) return existing;
  const owner: { current: NavigationState } = {
    current: { status: "settled" },
  };
  owners.set(page, owner);
  page.on("request", (request) => {
    if (request.isNavigationRequest() && request.frame() === page.mainFrame())
      owner.current = {
        status: "loading",
        request,
        commitment: "pending",
        load: owner.current.status === "loading" ? owner.current.load : null,
      };
  });
  page.on("requestfailed", (request) => {
    if (owner.current.status !== "loading" || owner.current.request !== request)
      return;
    const reason = request.failure()?.errorText ?? "unknown";
    owner.current.load?.fail(reason);
    owner.current = { status: "failed", reason };
  });
  page.on("load", () => {
    if (
      owner.current.status !== "loading" ||
      owner.current.commitment !== "committed"
    )
      return;
    owner.current.load?.complete();
    owner.current = { status: "settled" };
  });
  page.on("framenavigated", (frame) => {
    if (frame === page.mainFrame() && owner.current.status === "loading")
      owner.current.commitment = "committed";
  });
  return owner;
};

/** Wait for the current document, including standalone instrumentation fixtures. */
const waitForCanonicalDocumentReady = async (
  page: Page,
  requirement: "document" | "bridge" | "snapshot",
) => {
  const owner = observeCanonicalPageNavigation(page);
  for (;;) {
    if (owner.current.status === "failed")
      throw new TypeError(
        `Canonical playground navigation failed: ${owner.current.reason}`,
      );
    if (owner.current.status === "loading") {
      // Concurrent oracle reads share the same navigation barrier.
      if (owner.current.load === null) {
        let complete: () => void = () => {};
        let fail: (reason: string) => void = () => {};
        const promise = new Promise<void>((resolve, reject) => {
          complete = resolve;
          fail = (reason) =>
            reject(
              new TypeError(
                `Canonical playground navigation failed: ${reason}`,
              ),
            );
        });
        owner.current.load = { promise, complete, fail };
      }
      await owner.current.load.promise;
    }
    await page.waitForLoadState("load");
    // Check the whole precondition in one browser turn. Separate probes
    // can observe different documents or different composition states.
    await page.waitForFunction((required) => {
      if (document.readyState !== "complete") return false;
      if (required === "document") return true;
      if (globalThis.__folioCanonicalReady !== true) return false;
      return (
        required === "bridge" ||
        globalThis.__folioCanonical?.canSnapshot() === true
      );
    }, requirement);
    // A request may start while readiness is being awaited. Observe its load
    // before invoking the callback; never retry an interrupted evaluation.
    if (owner.current.status === "settled") return;
  }
};

/** Wait for both the current document and the playground's mounted bridge. */
export const waitForCanonicalPageReady = (page: Page) =>
  waitForCanonicalDocumentReady(page, "bridge");

/** Instrumentation preconditions do not depend on the playground bridge. */
export const evaluateCanonicalDocument = async <T>(
  page: Page,
  evaluate: () => Promise<T>,
) => {
  await waitForCanonicalDocumentReady(page, "document");
  return evaluate();
};

/** The oracle's entry into a mounted playground context, after navigation settles. */
export const evaluateCanonicalPage = async <T>(
  page: Page,
  evaluate: () => Promise<T>,
  requirement: "bridge" | "snapshot" = "bridge",
) => {
  await waitForCanonicalDocumentReady(page, requirement);
  return evaluate();
};
