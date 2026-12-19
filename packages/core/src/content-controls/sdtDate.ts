/**
 * The body text a date content control shows for its bound ISO date.
 *
 * The `w:dateFormat` tokens (yyyy/MM/dd/MMMM/HH/mm/ss/AM/PM, etc.) are the
 * ones `formatDate` implements for the fields engine; reusing it keeps both
 * surfaces consistent. One owner for the headless helpers and the editor
 * command, so the two cannot write different bodies for one date.
 */

import { formatDate } from "../docx/fieldParser";
import { DEFAULT_FIELD_LOCALE, UTC_TIME_ZONE } from "../fields/fieldClock";

/**
 * The components of an OOXML SDT date. The trailing `Z` / offset is accepted
 * and ignored: for a date SDT, what the user picked is the displayed wall
 * time, not a moment in UTC.
 *
 * Anchored at the end so a malformed input that starts with a valid prefix
 * (e.g. `2026-06-02abc`, `2026-06-02T`) does not succeed on the prefix,
 * which would render a body that disagrees with the bound `dateValueISO`.
 * The optional fractional-seconds group matters: `toISOString()` always
 * emits `.SSS`, and a value round-tripped through it must still take the
 * component path.
 */
const SDT_DATE_RE =
  // oxlint-disable-next-line sonarjs/regex-complexity -- ISO 8601 shape; see comment block above
  /^(?<year>\d{4})-(?<month>\d{2})-(?<day>\d{2})(?:[Tt](?<hours>\d{2}):(?<minutes>\d{2})(?::(?<seconds>\d{2})(?:\.\d+)?)?)?(?:[Zz]|[+-]\d{2}:?\d{2})?$/u;

/**
 * The picked wall time as a UTC instant, read back in UTC: the same calendar
 * date and clock time in every process zone. Another string `Date` parses is
 * read as the instant it names, also in UTC.
 */
const parseSdtDate = (iso: string): Date | null => {
  const groups = SDT_DATE_RE.exec(iso)?.groups;
  if (groups === undefined) {
    const parsed = new Date(iso);
    return Number.isNaN(parsed.getTime()) ? null : parsed;
  }
  const year = Number(groups["year"]);
  const month = Number(groups["month"]);
  const day = Number(groups["day"]);
  const hours = groups["hours"] ? Number(groups["hours"]) : 0;
  const minutes = groups["minutes"] ? Number(groups["minutes"]) : 0;
  const seconds = groups["seconds"] ? Number(groups["seconds"]) : 0;
  const candidate = new Date(
    Date.UTC(year, month - 1, day, hours, minutes, seconds),
  );
  // `Date` normalizes overflow ("2026-99-99" becomes a distant real date),
  // which would render a misleading body; reject a parse that disagrees.
  return candidate.getUTCFullYear() === year &&
    candidate.getUTCMonth() === month - 1 &&
    candidate.getUTCDate() === day &&
    candidate.getUTCHours() === hours &&
    candidate.getUTCMinutes() === minutes &&
    candidate.getUTCSeconds() === seconds
    ? candidate
    : null;
};

/**
 * `isoDate` written in `dateFormat`, or `isoDate` unchanged when it does not
 * parse or there is no format: degrading is better than corrupting the body.
 */
export const formatSdtDateBody = (
  isoDate: string,
  dateFormat: string | undefined,
): string => {
  if (!dateFormat) {
    return isoDate;
  }
  const parsed = parseSdtDate(isoDate);
  return parsed === null
    ? isoDate
    : formatDate(
        {
          instant: parsed,
          timeZone: UTC_TIME_ZONE,
          locale: DEFAULT_FIELD_LOCALE,
        },
        dateFormat,
      );
};
