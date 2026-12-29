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
