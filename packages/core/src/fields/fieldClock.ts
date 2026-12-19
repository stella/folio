/**
 * The moment and the place `DATE` and `TIME` fields are read at.
 *
 * A field's text depends on the instant, on the time zone its calendar fields
 * are read in, and, for a field with no `\@` picture, on the locale it is
 * written in. All three are inputs: laying out one package twice with one
 * clock paints the same text, whatever machine or zone the process runs in.
 */

import { Result, TaggedError, type TaggedErrorClass } from "better-result";

export type FieldClock = {
  readonly instant: Date;
  /** IANA time zone, e.g. `Europe/Prague`. */
  readonly timeZone: string;
  /** BCP 47 locale, e.g. `cs-CZ`. */
  readonly locale: string;
};

/** Coordinated Universal Time, as `Intl` names it. */
export const UTC_TIME_ZONE = "UTC";

/** The zone a headless caller that names none reads fields in. */
export const DEFAULT_FIELD_TIME_ZONE = UTC_TIME_ZONE;

/** The locale a headless caller that names none writes fields in. */
export const DEFAULT_FIELD_LOCALE = "en-US";

/**
 * The clock a headless layout that is given none reads fields with: the Unix
 * epoch, in UTC, in US English. Fixed rather than read from the process, so
 * an omitted clock is a stated input and never the machine's.
 */
export const DEFAULT_FIELD_CLOCK: FieldClock = {
  instant: new Date(0),
  timeZone: DEFAULT_FIELD_TIME_ZONE,
  locale: DEFAULT_FIELD_LOCALE,
};

const FieldClockErrorBase: TaggedErrorClass<"FieldClockError"> =
  TaggedError("FieldClockError");

export class FieldClockError extends FieldClockErrorBase<{
  message: string;
  cause?: unknown;
}> {}

/** A clock whose instant, zone and locale all read, or the one that does not. */
export const createFieldClock = (
  clock: FieldClock,
): Result<FieldClock, FieldClockError> => {
  if (Number.isNaN(clock.instant.getTime())) {
    return Result.err(
      new FieldClockError({ message: "the field clock's instant is invalid" }),
    );
  }
  return Result.try({
    try: () => {
      // Throws a RangeError for a zone or locale the runtime cannot read.
      new Intl.DateTimeFormat(clock.locale, { timeZone: clock.timeZone });
      return clock;
    },
    catch: (cause: unknown) =>
      new FieldClockError({
        message: `the field clock's time zone ${JSON.stringify(clock.timeZone)} or locale ${JSON.stringify(clock.locale)} is not one this runtime reads`,
        cause,
      }),
  });
};

/**
 * The clock of the environment a document is being edited in: now, in the
 * zone and locale the runtime reports. The one place an editing host reads
 * them; everything below takes the clock it is handed.
 */
export const environmentFieldClock = (): FieldClock => {
  // Capture the instant at layout start. Only calendar fields need the
  // runtime's locale and zone, and both must come from the same observation.
  let options: Intl.ResolvedDateTimeFormatOptions | undefined;
  const resolve = () =>
    (options ??= new Intl.DateTimeFormat().resolvedOptions());
  return {
    instant: new Date(),
    get timeZone() {
      return resolve().timeZone;
    },
    get locale() {
      return resolve().locale;
    },
  };
};

type ZonedTime = {
  readonly year: number;
  /** 1 to 12. */
  readonly month: number;
  readonly day: number;
  /** 0 for Sunday to 6 for Saturday. */
  readonly weekday: number;
  /** 0 to 23. */
  readonly hour: number;
  readonly minute: number;
  readonly second: number;
};

const ZONED_PARTS = {
  year: "numeric",
  month: "numeric",
  day: "numeric",
  hour: "numeric",
  minute: "numeric",
  second: "numeric",
  hourCycle: "h23",
} as const satisfies Intl.DateTimeFormatOptions;

/** The clock's instant as a wall clock in its zone shows it. */
export const zonedTime = ({ instant, timeZone }: FieldClock): ZonedTime => {
  const parts = new Intl.DateTimeFormat("en-US", {
    ...ZONED_PARTS,
    timeZone,
  }).formatToParts(instant);
  const read = (type: Intl.DateTimeFormatPartTypes): number =>
    Number(parts.find((part) => part.type === type)?.value);
  const year = read("year");
  const month = read("month");
  const day = read("day");
  return {
    year,
    month,
    day,
    weekday: new Date(Date.UTC(year, month - 1, day)).getUTCDay(),
    hour: read("hour"),
    minute: read("minute"),
    second: read("second"),
  };
};

/** A `DATE` field with no `\@` picture, as the clock's locale writes a date. */
export const localeDate = ({ instant, timeZone, locale }: FieldClock): string =>
  instant.toLocaleDateString(locale, { timeZone });

/** A `TIME` field with no `\@` picture, as the clock's locale writes a time. */
export const localeTime = ({ instant, timeZone, locale }: FieldClock): string =>
  instant.toLocaleTimeString(locale, { timeZone });
