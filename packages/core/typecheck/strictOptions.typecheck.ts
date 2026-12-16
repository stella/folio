import {
  type FolioOptionFields,
  optionalOption,
  requiredOption,
  STRING_OPTION_RULE,
} from "../src/strict-options";

type ProbeOptions = { name: string; label?: string };

export const COMPLETE_PROBE_FIELDS = {
  name: requiredOption(STRING_OPTION_RULE),
  label: optionalOption(STRING_OPTION_RULE),
} as const satisfies FolioOptionFields<ProbeOptions>;

export const MISSING_PROBE_FIELD = {
  name: requiredOption(STRING_OPTION_RULE),
  // @ts-expect-error A field list must name every key of its type.
} as const satisfies FolioOptionFields<ProbeOptions>;

export const EXTRA_PROBE_FIELD = {
  name: requiredOption(STRING_OPTION_RULE),
  label: optionalOption(STRING_OPTION_RULE),
  // @ts-expect-error A field list names no key its type lacks.
  mode: optionalOption(STRING_OPTION_RULE),
} as const satisfies FolioOptionFields<ProbeOptions>;

export const OPTIONAL_REQUIRED_FIELD = {
  // @ts-expect-error A required key cannot be declared optional.
  name: optionalOption(STRING_OPTION_RULE),
  label: optionalOption(STRING_OPTION_RULE),
} as const satisfies FolioOptionFields<ProbeOptions>;

export const REQUIRED_OPTIONAL_FIELD = {
  name: requiredOption(STRING_OPTION_RULE),
  // @ts-expect-error An optional key cannot be declared required.
  label: requiredOption(STRING_OPTION_RULE),
} as const satisfies FolioOptionFields<ProbeOptions>;
