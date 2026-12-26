import { Result } from "better-result";

import {
  resolveSectionChanges,
  REVISION_DECISIONS,
  type SectionPropertiesState,
} from "@stll/docx-core/ops";

import {
  mintSectionProperties,
  type SectionBreakType,
} from "../prosemirror/sectionCarrier";
import type {
  PropertyChangeInfo,
  SectionProperties,
  SectionPropertyChange,
} from "../types/document";
import { sameCanonicalJson } from "../utils/canonicalJson";

type SuggestSectionBreakOptions = {
  /** The section record the paragraph holds now. */
  current: SectionProperties | undefined;
  breakType: SectionBreakType;
  revision: PropertyChangeInfo;
};

/**
 * The record of a break added where no section ended: it names no previous
 * section (`w:sectPrChange` holds an optional `w:sectPr`, CT_SectPrChange) and
 * an empty reference selection, so rejecting it leaves the paragraph without
 * a section whatever headers the added section has gained since.
 */
const addedSectionChange = (
  info: PropertyChangeInfo,
): SectionPropertyChange => ({
  type: "sectionPropertyChange",
  info,
  previousReferences: {},
});

/** Whether every pending change of `changes` is the author's own. */
const areOwnChanges = (
  changes: readonly SectionPropertyChange[],
  author: string,
): boolean => changes.every(({ info }) => info.author === author);

const withoutChanges = ({
  propertyChanges: _propertyChanges,
  ...properties
}: SectionProperties): SectionProperties => properties;

/**
 * The section record a paragraph holds once its break is suggested as
 * `breakType`, following ECMA-376 Part 1, §17.13.5.32. A section holds one
 * `w:sectPrChange` (CT_SectPr), so a further suggestion by the same author
 * amends the pending change, whose previous state stays the original one, and
 * one by another author is refused. The error says why no revision can record
 * the change.
 */
export const suggestSectionBreak = ({
  current,
  breakType,
  revision,
}: SuggestSectionBreakOptions): Result<SectionPropertiesState, string> => {
  if (current === undefined)
    return Result.ok({
      type: "present",
      value: {
        ...mintSectionProperties(breakType),
        propertyChanges: [addedSectionChange(revision)],
      },
    });
  if (current.sectionStart === breakType)
    return Result.ok({ type: "present", value: current });
  const live = { ...withoutChanges(current), sectionStart: breakType };
  const changes = current.propertyChanges ?? [];
  if (changes.length === 0) {
    // An empty previous record is how an added break is stored, so rejecting
    // a change to a break that states nothing would remove that break.
    if (Object.keys(current).length === 0)
      return Result.err(
        "A section break that states no properties has no previous state a revision can hold.",
      );
    // CT_SectPrBase holds no header or footer references; they stay live.
    const {
      headerReferences: _headerReferences,
      footerReferences: _footerReferences,
      ...previousProperties
    } = withoutChanges(current);
    return Result.ok({
      type: "present",
      value: {
        ...live,
        propertyChanges: [
          { type: "sectionPropertyChange", info: revision, previousProperties },
        ],
      },
    });
  }
  if (!areOwnChanges(changes, revision.author))
    return Result.err(
      "The section already holds another author's tracked change, and a section holds one.",
    );
  const amended: SectionProperties = {
    ...live,
    propertyChanges: changes.map(
      ({ currentProperties: _currentProperties, ...change }) => change,
    ),
  };
  // A break set back to what it was is no change.
  return Result.ok({
    type: "present",
    value: sameCanonicalJson(
      resolveSectionChanges(amended, REVISION_DECISIONS.REJECT),
      live,
    )
      ? live
      : amended,
  });
};

/**
 * The section record a paragraph holds once its break is removed in
 * suggesting mode. `w:sectPrChange` stands inside the `w:sectPr` it changes,
 * so no revision records that a section is gone: only the author's own
 * pending added break can go, which takes the suggestion back.
 */
export const suggestSectionBreakRemoval = ({
  current,
  author,
}: {
  current: SectionProperties | undefined;
  author: string;
}): Result<SectionPropertiesState, string> => {
  if (current === undefined) return Result.ok({ type: "omitted" });
  const changes = current.propertyChanges ?? [];
  const original = resolveSectionChanges(current, REVISION_DECISIONS.REJECT);
  const isPendingAddition =
    original !== null && Object.keys(original).length === 0;
  return isPendingAddition && areOwnChanges(changes, author)
    ? Result.ok({ type: "omitted" })
    : Result.err("No revision records a removed section break.");
};
