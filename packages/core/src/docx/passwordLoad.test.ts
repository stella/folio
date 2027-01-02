import { Result } from "better-result";
import { expect, spyOn, test } from "bun:test";

import {
  DOCX_ENCRYPTION_ERROR_CODES as codes,
  DocxEncryptionError,
} from "./encryption/errors";
import * as opening from "./openEditorDocx";
import { PasswordLoad } from "./passwordLoad";

test.each([codes.PASSWORD_INVALID, codes.TIME_LIMIT])(
  "a password given during an attempt that ends in %s is tried next",
  async (code) => {
    const tried: (string | undefined)[] = [];
    const load = new PasswordLoad();
    const open = spyOn(opening, "openEditorDocx").mockImplementation(
      (_input, options) => {
        tried.push(options?.password);
        load.update?.("second");
        return Promise.resolve(
          Result.err(new DocxEncryptionError({ code, message: "Not opened" })),
        );
      },
    );
    try {
      await load.open(new ArrayBuffer(1), { password: "first" });
      expect(tried).toEqual(["first", "second"]);
    } finally {
      open.mockRestore();
    }
  },
);
