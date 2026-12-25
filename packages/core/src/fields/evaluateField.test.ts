import { describe, expect, spyOn, test } from "bun:test";

import { parseFieldInstruction } from "../docx/fieldParser";
import { evaluateField, evaluateFieldInstruction } from "./evaluateField";
import { environmentFieldClock, UTC_TIME_ZONE } from "./fieldClock";
import type { FieldContext } from "./fieldContext";

const baseContext = (overrides: Partial<FieldContext> = {}): FieldContext => ({
  pageNumber: 3,
  totalPages: 12,
  sectionPages: 5,
  bookmarkPages: new Map(),
  bookmarkText: new Map(),
  seqValues: new Map(),
  // Fixed clock so DATE/TIME assertions are deterministic.
  clock: {
    instant: new Date("2026-06-08T14:30:00Z"),
    timeZone: UTC_TIME_ZONE,
    locale: "en-US",
  },
  ...overrides,
});

const evalInstr = (
  instruction: string,
  ctx: FieldContext,
  instanceId?: number,
) =>
  evaluateField(parseFieldInstruction(instruction), ctx, {
    fallback: "FB",
    ...(instanceId === undefined ? {} : { instanceId }),
  });

test("only calendar fields resolve the environment, once per layout clock", () => {
  const english = new Intl.DateTimeFormat("en-US", { timeZone: "UTC" });
  const czech = new Intl.DateTimeFormat("cs-CZ", { timeZone: "Europe/Prague" });
  const utc = english.resolvedOptions();
  const prague = czech.resolvedOptions();
  const resolved = spyOn(Intl.DateTimeFormat.prototype, "resolvedOptions")
    .mockReturnValueOnce(utc)
    .mockReturnValue(prague);
  try {
    const first = baseContext({ clock: environmentFieldClock() });
    expect(evalInstr("PAGE", first)).toBe("3");
    expect(resolved).toHaveBeenCalledTimes(0);

    expect(evalInstr("DATE", first)).toBe(english.format(first.clock.instant));
    expect(evalInstr("TIME", first)).toBe(
      first.clock.instant.toLocaleTimeString(utc.locale, {
        timeZone: utc.timeZone,
      }),
    );
    expect(resolved).toHaveBeenCalledTimes(1);

    const second = baseContext({ clock: environmentFieldClock() });
    expect(evalInstr("DATE", second)).toBe(czech.format(second.clock.instant));
    expect(resolved).toHaveBeenCalledTimes(2);
  } finally {
    resolved.mockRestore();
  }
});

describe("evaluateField page-number family", () => {
  test("PAGE / NUMPAGES / SECTIONPAGES read their context counts", () => {
    const ctx = baseContext();
    expect(evalInstr("PAGE", ctx)).toBe("3");
    expect(evalInstr("NUMPAGES", ctx)).toBe("12");
    expect(evalInstr("SECTIONPAGES", ctx)).toBe("5");
  });

  test("PAGE uses the section format unless its field instruction overrides it", () => {
    const ctx = baseContext({ pageNumber: 13, pageNumberFormat: "lowerRoman" });

    expect(evalInstr("PAGE", ctx)).toBe("xiii");
    expect(evalInstr("PAGE \\* MERGEFORMAT", ctx)).toBe("xiii");
    expect(evalInstr("PAGE \\* ROMAN", ctx)).toBe("XIII");
  });

  test("PAGE uses the complete OOXML section-number format contract", () => {
    const ctx = baseContext({ pageNumber: 3, pageNumberFormat: "arabicAbjad" });

    expect(evalInstr("PAGE", ctx)).toBe("\u200cج");
    expect(evalInstr("PAGE \\* MERGEFORMAT", ctx)).toBe("\u200cج");
  });

  test("locked fields preserve their cached fallback", () => {
    const ctx = baseContext();
    expect(
      evaluateField(parseFieldInstruction("PAGEREF _Ref1"), ctx, {
        fallback: "cached",
        locked: true,
      }),
    ).toBe("cached");
  });

  test("numeric format switches apply", () => {
    const ctx = baseContext();
    expect(evalInstr("PAGE \\* ROMAN", ctx)).toBe("III");
    expect(evalInstr("PAGE \\* ALPHABETIC", ctx)).toBe("C");
    expect(evalInstr("NUMPAGES \\* MERGEFORMAT", ctx)).toBe("12");
  });

  test("general format switches are case-sensitive per ECMA-376 §17.16.4.3", () => {
    const ctx = baseContext();
    expect(evalInstr("PAGE \\* roman", ctx)).toBe("iii");
    expect(evalInstr("PAGE \\* ROMAN", ctx)).toBe("III");
    expect(evalInstr("PAGE \\* alphabetic", ctx)).toBe("c");
    expect(evalInstr("PAGE \\* ALPHABETIC", ctx)).toBe("C");
  });

  test("the \\# numeric picture switch zero-pads and passes through literals", () => {
    const ctx = baseContext({ pageNumber: 2 });
    expect(evalInstr("PAGE \\# 0#", ctx)).toBe("02");
    expect(evalInstr("PAGE \\# 00", ctx)).toBe("02");
    expect(evalInstr('PAGE \\# "0#"', ctx)).toBe("02");
    expect(evalInstr("PAGE \\# #", ctx)).toBe("2");

    const wideCtx = baseContext({ pageNumber: 234 });
    expect(evalInstr("PAGE \\# 0#", wideCtx)).toBe("234");
    expect(
      evalInstr("NUMPAGES \\# #,##0", baseContext({ totalPages: 1234 })),
    ).toBe("1,234");
  });
});

describe("evaluateField references", () => {
  test("PAGEREF resolves a bookmark to its page, formatted", () => {
    const ctx = baseContext({
      bookmarkPages: new Map([["_ref1", { number: 7 }]]),
    });
    expect(evalInstr("PAGEREF _Ref1 \\h", ctx)).toBe("7");
    expect(evalInstr("PAGEREF _Ref1 \\* ROMAN", ctx)).toBe("VII");
  });

  test("PAGEREF position switches preserve the cached result", () => {
    const ctx = baseContext({
      bookmarkPages: new Map([["_ref1", { number: 7 }]]),
    });
    expect(evalInstr("PAGEREF _Ref1 \\p", ctx)).toBe("FB");
    expect(evalInstr("PAGEREF _Ref1 \\h \\p", ctx)).toBe("FB");
  });

  test("REF resolves a bookmark to its text", () => {
    const ctx = baseContext({
      bookmarkText: new Map([["_Ref1", "Schedule A"]]),
    });
    expect(evalInstr("REF _Ref1", ctx)).toBe("Schedule A");
  });

  test("REF numbering and position switches preserve the cached result", () => {
    const ctx = baseContext({
      bookmarkText: new Map([["_Ref1", "Definitions"]]),
    });
    expect(evalInstr("REF _Ref1 \\r", ctx)).toBe("FB");
    expect(evalInstr("REF _Ref1 \\n", ctx)).toBe("FB");
    expect(evalInstr("REF _Ref1 \\w", ctx)).toBe("FB");
    expect(evalInstr("REF _Ref1 \\t", ctx)).toBe("FB");
    expect(evalInstr("REF _Ref1 \\p", ctx)).toBe("FB");
    expect(evalInstr("REF _Ref1 \\h", ctx)).toBe("Definitions");
  });

  test("unresolved references fall back", () => {
    const ctx = baseContext();
    expect(evalInstr("PAGEREF _Missing \\h", ctx)).toBe("FB");
    expect(evalInstr("REF _Missing", ctx)).toBe("FB");
  });
});

describe("evaluateField SEQ", () => {
  test("looks up the precomputed value by instance id and formats it", () => {
    const ctx = baseContext({ seqValues: new Map([[42, 4]]) });
    expect(evalInstr("SEQ Figure", ctx, 42)).toBe("4");
    expect(evalInstr("SEQ Figure \\* ROMAN", ctx, 42)).toBe("IV");
  });

  test("hidden SEQ fields preserve the cached result", () => {
    const ctx = baseContext({ seqValues: new Map([[42, 4]]) });
    expect(evalInstr("SEQ Figure \\h", ctx, 42)).toBe("FB");
  });

  test("falls back when no precomputed value exists for the instance", () => {
    const ctx = baseContext();
    expect(evalInstr("SEQ Figure", ctx, 99)).toBe("FB");
  });

  test("SEQ's \\* alphabetic switch is lowercase, unlike \\* ALPHABETIC", () => {
    const ctx = baseContext({ seqValues: new Map([[42, 1]]) });
    expect(evalInstr("SEQ Table \\* alphabetic", ctx, 42)).toBe("a");
    expect(evalInstr("SEQ Table \\* ALPHABETIC", ctx, 42)).toBe("A");
  });
});

describe("evaluateField dates and unsupported types", () => {
  test("DATE honours the \\@ format switch against the context clock", () => {
    const ctx = baseContext();
    expect(evalInstr('DATE \\@ "yyyy-MM-dd"', ctx)).toBe("2026-06-08");
  });

  test("DATE/TIME pictures do not re-tokenize formatted literals", () => {
    const ctx = baseContext();
    expect(evalInstr('TIME \\@ "h:mm AM/PM"', ctx)).toBe("2:30 PM");
    expect(evalInstr('DATE \\@ "dddd, MMMM d, yyyy"', ctx)).toBe(
      "Monday, June 8, 2026",
    );
  });

  test("DATE \\* MERGEFORMAT (no date picture) uses the locale date, not the switch", () => {
    const ctx = baseContext();
    // \* is a general format switch, not a date picture: must fall back to the
    // locale date instead of formatting the literal "MERGEFORMAT".
    expect(evalInstr("DATE \\* MERGEFORMAT", ctx)).toBe("6/8/2026");
  });

  test("DATE and TIME read the instant in the clock's zone, not the process's", () => {
    // 14:30 UTC is 04:30 the next day at UTC+14.
    const ctx = baseContext({
      clock: {
        instant: new Date("2026-06-08T14:30:00Z"),
        timeZone: "Pacific/Kiritimati",
        locale: "en-US",
      },
    });
    expect(evalInstr('DATE \\@ "dddd yyyy-MM-dd HH:mm"', ctx)).toBe(
      "Tuesday 2026-06-09 04:30",
    );
  });

  test("DATE and TIME without a picture are written in the clock's locale", () => {
    const ctx = baseContext({
      clock: {
        instant: new Date("2026-06-08T14:30:00Z"),
        timeZone: UTC_TIME_ZONE,
        locale: "cs-CZ",
      },
    });
    expect(evalInstr("DATE", ctx)).toBe("8. 6. 2026");
    expect(evalInstr("TIME", ctx)).toBe("14:30:00");
  });

  test("document metadata date fields preserve cached fallback values", () => {
    const ctx = baseContext();
    expect(evalInstr('CREATEDATE \\@ "yyyy-MM-dd"', ctx)).toBe("FB");
    expect(evalInstr('SAVEDATE \\@ "yyyy-MM-dd"', ctx)).toBe("FB");
    expect(evalInstr('PRINTDATE \\@ "yyyy-MM-dd"', ctx)).toBe("FB");
  });

  test("unsupported field types return the fallback", () => {
    const ctx = baseContext();
    expect(evalInstr("MERGEFIELD client_name", ctx)).toBe("FB");
    expect(evalInstr('TOC \\o "1-3"', ctx)).toBe("FB");
  });

  test("evaluateFieldInstruction parses then evaluates", () => {
    const ctx = baseContext();
    expect(evaluateFieldInstruction("PAGE", ctx)).toBe("3");
  });
});
