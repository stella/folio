import { Result } from "better-result";
import { expect, spyOn } from "bun:test";
import { TextSelection } from "prosemirror-state";

import type { FolioEditor } from "@stll/folio-core/controller/folioEditor";
import { openOwnedCanonicalDocx } from "@stll/folio-core/docx/canonicalSessionInput";
import {
  DOCX_ENCRYPTION_ERROR_CODES as codes,
  DocxEncryptionError,
} from "@stll/folio-core/docx/encryption/errors";
import * as loading from "@stll/folio-core/docx/openEditorDocx";
import { protectDocument } from "@stll/folio-core/docx/protectedDocument";
import { createDocx } from "@stll/folio-core/docx/rezip";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

type Adapter = {
  render: (buffer: ArrayBuffer, password?: string) => Promise<void>;
  flush: (work: () => Promise<void>) => Promise<void>;
  view: () => NonNullable<ReturnType<FolioEditor["getView"]>>;
  errors: Error[];
};

// The real encrypted fixture is tested separately. Here each adapter gets
// the same controllable opening results and the same edits between renders.
export const checkPasswordRetries = async ({
  render,
  flush,
  view,
  errors,
}: Adapter) => {
  const plain = await createDocx(createEmptyDocument({ initialText: "Start" }));
  const locked = await createDocx(
    createEmptyDocument({ initialText: "Protected" }),
  );
  let pending: Promise<void> | undefined;
  const open = spyOn(loading, "openEditorDocx").mockImplementation(
    async (input, options) => {
      if (pending) await pending;
      if (input === locked && options?.password !== "correct")
        return Result.err(
          new DocxEncryptionError({
            code: options?.password
              ? codes.PASSWORD_INVALID
              : codes.PASSWORD_REQUIRED,
            message: "Password needed",
          }),
        );
      const result = await openOwnedCanonicalDocx(input);
      if (input === locked && result.isOk())
        protectDocument(result.value.document);
      return result;
    },
  );
  const counts: number[] = [];
  const show = async (buffer: ArrayBuffer, password?: string) => {
    const before = open.mock.calls.length;
    await render(buffer, password);
    await flush(async () => {
      for (const result of open.mock.results.slice(before)) await result.value;
    });
    counts.push(open.mock.calls.length - before);
  };
  const changeDuringLoad = async ({
    buffer,
    initial,
    replacement,
  }: {
    buffer: ArrayBuffer;
    initial?: string;
    replacement?: string;
  }) => {
    const gate = Promise.withResolvers<void>();
    pending = gate.promise;
    const before = open.mock.calls.length;
    await render(buffer, initial);
    expect(open.mock.calls.length - before).toBe(1);
    await render(buffer, replacement);
    expect(open.mock.calls.length - before).toBe(1);
    await flush(async () => {
      pending = undefined;
      gate.resolve();
      for (let i = before; i < open.mock.results.length; i++)
        await open.mock.results[i]?.value;
    });
    return {
      loads: open.mock.calls.length - before,
      text: view().state.doc.textContent,
    };
  };
  try {
    const malformed = new ArrayBuffer(4);
    await show(malformed);
    await show(malformed, "updated");
    expect(errors).toHaveLength(1);
    errors.length = 0;
    await show(plain, "old");
    await flush(() => {
      const current = view();
      current.dispatch(
        current.state.tr.setSelection(
          TextSelection.create(current.state.doc, 6),
        ),
      );
      current.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: " edited",
        }),
      );
      return Promise.resolve();
    });
    expect(view().state.doc.textContent).toBe("Start edited");
    await show(plain, "new");
    const edited = view().state.doc.textContent;
    await show(locked);
    expect(errors.at(-1)).toMatchObject({ code: codes.PASSWORD_REQUIRED });
    await show(locked, "wrong");
    expect(errors.at(-1)).toMatchObject({ code: codes.PASSWORD_INVALID });
    await show(locked, "correct");
    expect(view().editable).toBe(false);
    expect(view().state.doc.textContent).toBe("Protected");
    await show(locked);
    const errorCount = errors.length;
    await show(plain, "next");
    expect(view().editable).toBe(true);
    expect({ counts, edited, errorCount }).toEqual({
      counts: [1, 0, 1, 0, 1, 1, 1, 0, 1],
      edited: "Start edited",
      errorCount: 2,
    });
    errors.length = 0;
    const required = await changeDuringLoad({
      buffer: locked,
      replacement: "correct",
    });
    const ordinary = await changeDuringLoad({
      buffer: plain,
      initial: "old",
      replacement: "correct",
    });
    const invalid = await changeDuringLoad({
      buffer: locked,
      initial: "wrong",
      replacement: "correct",
    });
    expect({ required, ordinary, invalid, errors }).toEqual({
      required: { loads: 2, text: "Protected" },
      ordinary: { loads: 1, text: "Start" },
      invalid: { loads: 2, text: "Protected" },
      errors: [],
    });
    await show(plain);
    const cleared = await changeDuringLoad({
      buffer: locked,
      initial: "wrong",
    });
    expect(cleared).toEqual({ loads: 1, text: "Start" });
    expect(errors).toHaveLength(1);
    expect(errors.at(0)).toMatchObject({ code: codes.PASSWORD_INVALID });
  } finally {
    open.mockRestore();
  }
};

export const delayedPasswordFixture = async () => {
  const locked = await createDocx(
    createEmptyDocument({ initialText: "Previous protected file" }),
  );
  const next = await createDocx(
    createEmptyDocument({ initialText: "New document" }),
  );
  const previous = await createDocx(
    createEmptyDocument({ initialText: "Earlier work" }),
  );
  const unsupported = new ArrayBuffer(7);
  const other = locked.slice(0);
  const gate = Promise.withResolvers<void>();
  const started = Promise.withResolvers<void>();
  const finished = Promise.withResolvers<void>();
  const secret = "  long secret phrase  ";
  const open = spyOn(loading, "openEditorDocx").mockImplementation(
    async (input, opts) => {
      const password = opts?.password;
      if (input === unsupported || password === "over-limit") {
        const code =
          input === unsupported
            ? codes.ENCRYPTION_UNSUPPORTED
            : codes.RESOURCE_LIMIT;
        return Result.err(
          new DocxEncryptionError({ code, message: "Cannot open this file" }),
        );
      }
      if (input !== locked && input !== other)
        return openOwnedCanonicalDocx(input);
      if (password !== secret) {
        let code: DocxEncryptionError["code"] = password
          ? codes.PASSWORD_INVALID
          : codes.PASSWORD_REQUIRED;
        if (password === "slow") code = codes.TIME_LIMIT;
        return Result.err(new DocxEncryptionError({ code, message: "Prompt" }));
      }
      const result = await openOwnedCanonicalDocx(input);
      protectDocument(result.unwrap().document);
      started.resolve();
      await gate.promise;
      finished.resolve();
      return result;
    },
  );
  return {
    locked,
    unsupported,
    other,
    next,
    previous,
    started: started.promise,
    secret,
    open,
    finish: async () => {
      gate.resolve();
      await finished.promise;
    },
    dispose: () => {
      gate.resolve();
      open.mockRestore();
    },
  };
};

// Scheduling contention is covered by the separate active-budget tests.
export async function openFixtureWithFixedClock(work: () => Promise<unknown>) {
  const clock = spyOn(performance, "now").mockReturnValue(0);
  try {
    await work();
  } finally {
    clock.mockRestore();
  }
}

const containsSecret = (value: unknown, secret: string): boolean => {
  const seen = new WeakSet<object>();
  const walk = (node: unknown): boolean => {
    if (typeof node === "string") return node.includes(secret);
    if (node === null || typeof node !== "object") return false;
    if (seen.has(node)) return false;
    seen.add(node);
    if (node instanceof Error) {
      if (
        node.message.includes(secret) ||
        (node.stack?.includes(secret) ?? false) ||
        node.name.includes(secret)
      )
        return true;
      if (walk(node.cause)) return true;
    }
    if (Array.isArray(node)) return node.some(walk);
    for (const key of Object.keys(node)) {
      if (key.includes(secret)) return true;
      if (walk(Reflect.get(node, key))) return true;
    }
    return false;
  };
  return walk(value);
};

type LeakageAdapter = {
  render: (
    buffer: ArrayBuffer,
    options?: {
      password?: string;
      requestPassword?: (request: {
        reason: "required" | "incorrect" | "timeout";
        signal: AbortSignal;
      }) => string | null | Promise<string | null>;
    },
  ) => Promise<void>;
  flush: (work: () => Promise<void>) => Promise<void>;
  errors: Error[];
};

export const checkPasswordNoLeakage = async ({
  render,
  flush,
  errors,
}: LeakageAdapter) => {
  const secret = "FOLIO-DISTINCTIVE-PASS-9f8e7d6c5b4a";
  const rightDoc = await createDocx(
    createEmptyDocument({ initialText: "Unlocked" }),
  );
  const wrongDoc = await createDocx(
    createEmptyDocument({ initialText: "Wrong target" }),
  );
  const unsupportedDoc = new ArrayBuffer(9);
  const corruptDoc = new ArrayBuffer(4);

  const logs: unknown[] = [];
  const storageWrites: unknown[] = [];
  const roomMessages: unknown[] = [];
  const consoleSpies = (
    ["log", "info", "warn", "error", "debug"] as const
  ).map((level) =>
    spyOn(console, level).mockImplementation((...args: unknown[]) => {
      logs.push(args);
    }),
  );
  const storageSpies = [
    spyOn(Storage.prototype, "setItem").mockImplementation(
      (key: string, value: string) => {
        storageWrites.push([key, value]);
      },
    ),
  ];
  const bcSpy =
    typeof BroadcastChannel !== "undefined"
      ? spyOn(BroadcastChannel.prototype, "postMessage").mockImplementation(
          (message: unknown) => {
            roomMessages.push(message);
          },
        )
      : undefined;

  const open = spyOn(loading, "openEditorDocx").mockImplementation(
    async (input, options) => {
      if (input === rightDoc) {
        if (options?.password !== secret)
          return Result.err(
            new DocxEncryptionError({
              code: options?.password
                ? codes.PASSWORD_INVALID
                : codes.PASSWORD_REQUIRED,
              message: "Password required",
            }),
          );
        const result = await openOwnedCanonicalDocx(input);
        if (result.isOk()) protectDocument(result.value.document);
        return result;
      }
      if (input === wrongDoc) {
        return Result.err(
          new DocxEncryptionError({
            code: options?.password
              ? codes.PASSWORD_INVALID
              : codes.PASSWORD_REQUIRED,
            message: "Incorrect password",
          }),
        );
      }
      if (input === unsupportedDoc) {
        return Result.err(
          new DocxEncryptionError({
            code: codes.ENCRYPTION_UNSUPPORTED,
            message: "Unsupported encryption",
          }),
        );
      }
      return openOwnedCanonicalDocx(input);
    },
  );

  const drain = async (
    buffer: ArrayBuffer,
    options?: Parameters<LeakageAdapter["render"]>[1],
  ) => {
    const before = open.mock.calls.length;
    await render(buffer, options);
    await flush(async () => {
      for (const result of open.mock.results.slice(before)) await result.value;
    });
  };

  try {
    // 1. Right password
    await drain(rightDoc, { password: secret });
    // 2. Wrong password
    await drain(wrongDoc, { password: secret });
    // 3. Cancelled (callback returns null) and callback rejects with secret
    await drain(wrongDoc, { requestPassword: () => null });
    await drain(wrongDoc, {
      requestPassword: () => Promise.reject(new Error(secret)),
    });
    // 4. Unsupported encryption
    await drain(unsupportedDoc, { password: secret });
    // 5. Corrupt file
    await drain(corruptDoc, { password: secret });

    expect(containsSecret(logs, secret)).toBe(false);
    expect(containsSecret(errors, secret)).toBe(false);
    expect(containsSecret(storageWrites, secret)).toBe(false);
    expect(containsSecret(roomMessages, secret)).toBe(false);
    for (const store of [globalThis.localStorage, globalThis.sessionStorage]) {
      if (!store) continue;
      for (let i = 0; i < store.length; i++) {
        const key = store.key(i);
        expect(key?.includes(secret) ?? false).toBe(false);
        expect((key ? store.getItem(key) : null)?.includes(secret) ?? false).toBe(
          false,
        );
      }
    }
  } finally {
    open.mockRestore();
    bcSpy?.mockRestore();
    for (const spy of storageSpies) spy.mockRestore();
    for (const spy of consoleSpies) spy.mockRestore();
  }
};

type PreservationAdapter = {
  render: (
    buffer: ArrayBuffer,
    options?: {
      password?: string;
      requestPassword?: (request: {
        reason: "required" | "incorrect" | "timeout";
        signal: AbortSignal;
      }) => string | null | Promise<string | null>;
    },
  ) => Promise<void>;
  flush: (work: () => Promise<void>) => Promise<void>;
  view: () => NonNullable<ReturnType<FolioEditor["getView"]>>;
  undo: () => Promise<void>;
};

export const checkPasswordPreservesEditingState = async ({
  render,
  flush,
  view,
  undo,
}: PreservationAdapter) => {
  const plain = await createDocx(createEmptyDocument({ initialText: "Start" }));
  const locked = await createDocx(
    createEmptyDocument({ initialText: "Protected" }),
  );
  const locked1 = locked.slice(0);
  const locked2 = locked.slice(0);
  const locked3 = locked.slice(0);
  const locked4 = locked.slice(0);
  const lockedInputs = new Set<ArrayBuffer>([
    locked1,
    locked2,
    locked3,
    locked4,
  ]);
  const open = spyOn(loading, "openEditorDocx").mockImplementation(
    (input, options) => {
      if (input instanceof ArrayBuffer && lockedInputs.has(input)) {
        return Promise.resolve(
          Result.err(
            new DocxEncryptionError({
              code: options?.password
                ? codes.PASSWORD_INVALID
                : codes.PASSWORD_REQUIRED,
              message: "Password required",
            }),
          ),
        );
      }
      return openOwnedCanonicalDocx(input);
    },
  );

  const drain = async (
    buffer: ArrayBuffer,
    options?: Parameters<PreservationAdapter["render"]>[1],
  ) => {
    const before = open.mock.calls.length;
    await render(buffer, options);
    await flush(async () => {
      for (const result of open.mock.results.slice(before)) await result.value;
    });
  };

  const assertIntact = () => {
    const current = view();
    expect(current.state.doc.textContent).toBe("Start edited");
    expect(current.state.selection.from).toBe(3);
    expect(current.state.selection.to).toBe(7);
    expect(current.editable).toBe(true);
  };

  try {
    await drain(plain);
    await flush(() => {
      const current = view();
      current.dispatch(
        current.state.tr.setSelection(
          TextSelection.create(current.state.doc, 6),
        ),
      );
      current.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          bubbles: true,
          cancelable: true,
          inputType: "insertText",
          data: " edited",
        }),
      );
      return Promise.resolve();
    });
    await flush(() => {
      const current = view();
      current.dispatch(
        current.state.tr.setSelection(
          TextSelection.create(current.state.doc, 3, 7),
        ),
      );
      return Promise.resolve();
    });
    assertIntact();

    // 1. Wrong password
    await drain(locked1, { password: "wrong", requestPassword: () => null });
    assertIntact();

    // 2. Cancel
    await drain(locked2, { requestPassword: () => null });
    assertIntact();

    // 3. File change while prompt is open (switching to another protected file that cancels)
    const prompted = Promise.withResolvers<void>();
    const pendingAnswer = Promise.withResolvers<string | null>();
    let promptSignal: AbortSignal | undefined;
    await render(locked3, {
      requestPassword: ({ signal }) => {
        promptSignal = signal;
        prompted.resolve();
        return pendingAnswer.promise;
      },
    });
    await prompted.promise;
    expect(promptSignal?.aborted).toBe(false);
    await drain(locked4, { requestPassword: () => null });
    expect(promptSignal?.aborted).toBe(true);
    pendingAnswer.resolve(null);
    assertIntact();

    // Undo still reverts the unsaved typing from before all three interruptions.
    await undo();
    expect(view().state.doc.textContent).toBe("Start");
  } finally {
    open.mockRestore();
  }
};

export const checkRepeatingWrongPasswordStopsOnSourceChange = async ({
  render,
  flush,
  view,
}: Omit<PreservationAdapter, "undo">) => {
  const locked = await createDocx(
    createEmptyDocument({ initialText: "Protected" }),
  );
  const replacement = await createDocx(
    createEmptyDocument({ initialText: "Replacement" }),
  );
  const open = spyOn(loading, "openEditorDocx").mockImplementation(
    (input, options) => {
      if (input === locked) {
        return Promise.resolve(
          Result.err(
            new DocxEncryptionError({
              code: options?.password
                ? codes.PASSWORD_INVALID
                : codes.PASSWORD_REQUIRED,
              message: "Incorrect password",
            }),
          ),
        );
      }
      return openOwnedCanonicalDocx(input);
    },
  );
  const reasons: string[] = [];
  const signals: AbortSignal[] = [];
  const thirdRound = Promise.withResolvers<void>();
  const holdThird = Promise.withResolvers<string | null>();
  try {
    await render(locked, {
      requestPassword: ({ reason, signal }) => {
        reasons.push(reason);
        signals.push(signal);
        if (reasons.length < 3) return "stored-wrong";
        thirdRound.resolve();
        return holdThird.promise;
      },
    });
    await thirdRound.promise;
    expect(reasons).toEqual(["required", "incorrect", "incorrect"]);
    const callsBeforeSwitch = open.mock.calls.length;
    await render(replacement);
    await flush(async () => {
      for (const result of open.mock.results.slice(callsBeforeSwitch))
        await result.value;
    });
    expect(signals.at(-1)?.aborted).toBe(true);
    holdThird.resolve("stored-wrong");
    await flush(() => Promise.resolve());
    const lockedCallsAfter = open.mock.calls
      .slice(callsBeforeSwitch)
      .filter(([input]) => input === locked);
    expect(lockedCallsAfter).toHaveLength(0);
    expect(view().state.doc.textContent).toBe("Replacement");
  } finally {
    holdThird.resolve(null);
    open.mockRestore();
  }
};

export const checkRepeatedWrongPasswordCap = async ({
  render,
  flush,
  errors,
}: LeakageAdapter) => {
  const locked = await createDocx(
    createEmptyDocument({ initialText: "Protected" }),
  );
  const locked2 = locked.slice(0);
  const lockedTimeout = locked.slice(0);
  const open = spyOn(loading, "openEditorDocx").mockImplementation(
    (input, options) => {
      if (input === lockedTimeout) {
        if (options?.password === "right") return openOwnedCanonicalDocx(input);
        return Promise.resolve(
          Result.err(
            new DocxEncryptionError({
              code: options?.password
                ? codes.TIME_LIMIT
                : codes.PASSWORD_REQUIRED,
              message: "Opening took too long",
            }),
          ),
        );
      }
      if (input === locked || input === locked2) {
        if (options?.password === "right") return openOwnedCanonicalDocx(input);
        return Promise.resolve(
          Result.err(
            new DocxEncryptionError({
              code: options?.password
                ? codes.PASSWORD_INVALID
                : codes.PASSWORD_REQUIRED,
              message: "Incorrect password",
            }),
          ),
        );
      }
      return openOwnedCanonicalDocx(input);
    },
  );
  try {
    // Same wrong password 5 times in a row stops automatically with PASSWORD_INVALID.
    let sameCalls = 0;
    const beforeSame = open.mock.calls.length;
    await render(locked, {
      requestPassword: () => {
        sameCalls += 1;
        return "same-wrong";
      },
    });
    await flush(async () => {
      for (let round = 0; round < 12; round++) {
        for (let i = beforeSame; i < open.mock.results.length; i++)
          await open.mock.results[i]?.value;
        await Promise.resolve();
        if (errors.length > 0) break;
      }
    });
    expect(sameCalls).toBe(5);
    expect(errors.at(-1)).toMatchObject({ code: codes.PASSWORD_INVALID });

    // Point 4: after hitting the cap, supplying a new password prop retries and succeeds.
    errors.length = 0;
    const beforePropRetry = open.mock.calls.length;
    await render(locked, { password: "right" });
    await flush(async () => {
      for (let i = beforePropRetry; i < open.mock.results.length; i++)
        await open.mock.results[i]?.value;
    });
    expect(open.mock.calls.length).toBe(beforePropRetry + 1);
    expect(errors).toEqual([]);

    // Point 5: same password 5 times in a row on timeout stops automatically with TIME_LIMIT.
    let timeoutCalls = 0;
    const beforeTimeout = open.mock.calls.length;
    await render(lockedTimeout, {
      requestPassword: () => {
        timeoutCalls += 1;
        return "slow-same";
      },
    });
    await flush(async () => {
      for (let round = 0; round < 12; round++) {
        for (let i = beforeTimeout; i < open.mock.results.length; i++)
          await open.mock.results[i]?.value;
        await Promise.resolve();
        if (errors.length > 0) break;
      }
    });
    expect(timeoutCalls).toBe(5);
    expect(errors.at(-1)).toMatchObject({ code: codes.TIME_LIMIT });

    // A different password resets the count and can still succeed on the 7th attempt.
    errors.length = 0;
    const sequence = [
      "a",
      "a",
      "a",
      "a",
      "b",
      "b",
      "right",
    ];
    let idx = 0;
    const beforeMixed = open.mock.calls.length;
    await render(locked2, {
      requestPassword: () => sequence[idx++] ?? null,
    });
    await flush(async () => {
      for (let round = 0; round < 16; round++) {
        for (let i = beforeMixed; i < open.mock.results.length; i++)
          await open.mock.results[i]?.value;
        await Promise.resolve();
        if (idx >= sequence.length) break;
      }
    });
    expect(idx).toBe(7);
    expect(errors).toEqual([]);
  } finally {
    open.mockRestore();
  }
};

export const checkDecryptionChunkFailure = async ({
  render,
  flush,
  view,
  errors,
}: Omit<PreservationAdapter, "undo"> & { errors: Error[] }) => {
  const plain = await createDocx(createEmptyDocument({ initialText: "Open" }));
  const locked = await createDocx(
    createEmptyDocument({ initialText: "Protected" }),
  );
  const open = spyOn(loading, "openEditorDocx").mockImplementation((input) => {
    if (input === locked) {
      return Promise.resolve(
        Result.err(
          new DocxEncryptionError({
            code: codes.DECRYPTION_FAILED,
            message: "Could not open this document.",
          }),
        ),
      );
    }
    return openOwnedCanonicalDocx(input);
  });
  try {
    const beforePlain = open.mock.calls.length;
    await render(plain);
    await flush(async () => {
      for (const r of open.mock.results.slice(beforePlain)) await r.value;
    });
    expect(view().state.doc.textContent).toBe("Open");

    const beforeLocked = open.mock.calls.length;
    await render(locked, { requestPassword: () => "any" });
    await flush(async () => {
      for (const r of open.mock.results.slice(beforeLocked)) await r.value;
    });
    expect(errors.at(-1)).toMatchObject({ code: codes.DECRYPTION_FAILED });
    expect(view().state.doc.textContent).toBe("Open");
  } finally {
    open.mockRestore();
  }
};
