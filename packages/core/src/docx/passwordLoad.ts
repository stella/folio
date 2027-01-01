import type { DocxInput } from "../utils/docxInput";
import * as errors from "./encryption/errors";
import { openEditorDocx } from "./openEditorDocx";
import type { ParseOptions } from "./parser";

export type RequestPassword = (request: {
  reason: "required" | "incorrect" | "timeout";
  signal: AbortSignal;
}) => string | null | Promise<string | null>;

function passwordReason(error: unknown) {
  if (!errors.isDocxEncryptionError(error)) return undefined;
  const codes = errors.DOCX_ENCRYPTION_ERROR_CODES;
  if (error.code === codes.PASSWORD_REQUIRED) return "required";
  if (error.code === codes.PASSWORD_INVALID) return "incorrect";
  if (error.code === codes.TIME_LIMIT) return "timeout";
  return undefined;
}

type Options = ParseOptions & { requestPassword?: RequestPassword | undefined };

const MAX_REPEATED_WRONG_PASSWORDS = 5;

export class PasswordLoad {
  private active?: AbortController;
  waiting?: DocxInput;
  update?: (value: string | undefined) => void;
  cancel() {
    const stopped = Boolean(this.active ?? this.waiting);
    this.active?.abort();
    delete this.active;
    delete this.update;
    delete this.waiting;
    return stopped;
  }

  async open(buffer: DocxInput, { requestPassword, ...options }: Options) {
    this.cancel();
    this.active = new AbortController();
    const { signal } = this.active;
    const current = () => this.active?.signal === signal;
    let latest = options.password;
    let lastWrong: string | undefined;
    let repeatedWrong = 0;
    const update = (value: string | undefined) => {
      latest = value;
    };
    try {
      for (;;) {
        this.update = update;
        const opened = await openEditorDocx(buffer, { ...options });
        if (!current()) return undefined;
        if (opened.isOk()) return opened;
        const reason = passwordReason(opened.error);
        if (!reason) return opened;
        if (reason === "incorrect" || reason === "timeout") {
          if (options.password === lastWrong) repeatedWrong += 1;
          else {
            lastWrong = options.password;
            repeatedWrong = 1;
          }
          if (repeatedWrong >= MAX_REPEATED_WRONG_PASSWORDS) {
            this.waiting = buffer;
            return opened;
          }
        }
        if (reason !== "timeout" && latest !== options.password) {
          options.password = latest;
          continue;
        }
        delete this.update;
        this.waiting = buffer;
        if (!requestPassword || !current()) return opened;
        // A host rejection may contain a password. Treat it as cancellation.
        const answer = await Promise.resolve()
          .then(() => requestPassword({ reason, signal }))
          .catch(() => null);
        if (!current()) return undefined;
        delete this.waiting;
        if (answer == null) return undefined;
        latest = options.password = answer;
      }
    } finally {
      if (current()) {
        delete this.update;
        delete this.active;
      }
    }
  }
}
