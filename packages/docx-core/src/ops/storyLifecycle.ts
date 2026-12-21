import { panic, Result } from "better-result";

import {
  DEFAULT_TAB_STOP_TWIPS,
  setDocumentBodyComments,
} from "../model/document";
import type {
  BlockContent,
  Document,
  DocumentBody,
  HeaderFooter,
  Paragraph,
  SectionProperties,
} from "../model/document";
import {
  captureSectionViewState,
  restoreSectionViewState,
  type SectionViewError,
  storyParagraphs,
  withBodyContent,
} from "./blocks";
import { contractViolation } from "./contract";
import type { DocumentEdit } from "./edits";
import { structurallyEqual } from "./equality";
/** Explicit story lifecycle and section property edits, with exact JSON-safe inverses. */
import { cloneModel } from "./modelClone";
import { packageResourcesOpOf } from "./packageResources";
import { applyFormattingPatch } from "./patch";
import { DOCUMENT_OP_REFUSAL_REASONS, DocumentOpRefusal } from "./refusal";
import {
  type CreateHeaderFooterOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type RemoveHeaderFooterOp,
  type RestoreStoryPartsOp,
  type SetSectionPropsOp,
  STORY_UNOWNED_SETTINGS,
  type StoryParts,
  type TouchedBlocks,
} from "./types";

type LifecycleOp =
  | CreateHeaderFooterOp
  | RemoveHeaderFooterOp
  | SetSectionPropsOp
  | RestoreStoryPartsOp;
const refuse = (op: DocumentOp, message: string) =>
  Result.err(
    new DocumentOpRefusal({
      opType: op.type,
      reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
      message,
    }),
  );

/** This total projection forces an ownership decision when the body model gains a field. */
const bodyValues = (body: DocumentBody) =>
  ({
    content: body.content,
    background: body.background ?? null,
    finalSectionProperties: body.finalSectionProperties ?? null,
    comments: body.comments ?? null,
    commentsPreserved: body.commentsPreserved ?? null,
  }) satisfies Required<NonNullable<StoryParts["body"]>>;

/** Capture only fields owned by the lifecycle delta; absent values survive JSON as null. */
export const captureStoryParts = (
  document: Document,
  owned: StoryParts,
): StoryParts => {
  const body = document.package.document;
  const values = bodyValues(body);
  const pkg = document.package;
  const parts: StoryParts =
    owned.sectionView === undefined
      ? {}
      : { sectionView: captureSectionViewState(body) };
  if (owned.body !== undefined) {
    const fields: NonNullable<StoryParts["body"]> = {};
    if (owned.body.content !== undefined) fields.content = values.content;
    if (owned.body.background !== undefined)
      fields.background = values.background;
    if (owned.body.finalSectionProperties !== undefined)
      fields.finalSectionProperties = values.finalSectionProperties;
    if (owned.body.comments !== undefined) fields.comments = values.comments;
    if (owned.body.commentsPreserved !== undefined)
      fields.commentsPreserved = values.commentsPreserved;
    parts.body = fields;
  }
  if (owned.sections !== undefined && parts.sectionView === undefined)
    parts.sections = owned.sections.map(
      ({ index, properties, headers, footers }) => {
        const fields: NonNullable<StoryParts["sections"]>[number] = { index };
        const section = body.sections?.at(index);
        // Missing owned fields must differ from the expected capture and refuse as stale.
        if (!section) return fields;
        if (properties !== undefined) fields.properties = section.properties;
        if (headers !== undefined)
          fields.headers = section.headers ? [...section.headers] : null;
        if (footers !== undefined)
          fields.footers = section.footers ? [...section.footers] : null;
        return fields;
      },
    );
  if (owned.headers !== undefined)
    parts.headers = pkg.headers ? [...pkg.headers] : null;
  if (owned.footers !== undefined)
    parts.footers = pkg.footers ? [...pkg.footers] : null;
  if (owned.footnotes !== undefined) parts.footnotes = pkg.footnotes ?? null;
  if (owned.endnotes !== undefined) parts.endnotes = pkg.endnotes ?? null;
  if (owned.settings !== undefined) {
    const settings = pkg.settings ? { ...pkg.settings } : null;
    if (settings) {
      delete settings.noExtraLineSpacing;
      delete settings.suppressTopSpacing;
    }
    parts.settings = settings;
  }
  const undefinedFields: NonNullable<StoryParts["undefinedFields"]>[number][] =
    [];
  const bodyKeys = Object.keys(owned.body ?? {})
    .filter(
      (key): key is keyof NonNullable<StoryParts["body"]> => key in values,
    )
    .filter(
      (key) => Object.hasOwn(body, key) && Reflect.get(body, key) === undefined,
    );
  if (bodyKeys.length > 0)
    undefinedFields.push({ target: "body", keys: bodyKeys });
  const packageKeys = Object.keys(owned)
    .filter(
      (
        key,
      ): key is keyof Omit<
        StoryParts,
        "body" | "sections" | "sectionView" | "undefinedFields"
      > =>
        key !== "body" &&
        key !== "sections" &&
        key !== "sectionView" &&
        key !== "undefinedFields",
    )
    .filter(
      (key) => Object.hasOwn(pkg, key) && Reflect.get(pkg, key) === undefined,
    );
  if (packageKeys.length > 0)
    undefinedFields.push({ target: "package", keys: packageKeys });
  for (const fields of owned.sections ?? []) {
    const section = body.sections?.at(fields.index);
    if (!section) continue;
    const keys = Object.keys(fields)
      .filter(
        (
          key,
        ): key is keyof Omit<
          NonNullable<StoryParts["sections"]>[number],
          "index"
        > => key !== "index",
      )
      .filter(
        (key) =>
          Object.hasOwn(section, key) &&
          Reflect.get(section, key) === undefined,
      );
    if (keys.length > 0)
      undefinedFields.push({ target: "section", index: fields.index, keys });
  }
  if (undefinedFields.length > 0) parts.undefinedFields = undefinedFields;
  return parts;
};

/** Immutable operations share unowned fields; section content is a derived mirror. */
const changedParts = (
  before: Document,
  after: Document,
  semantic = false,
): StoryParts => {
  const changed = (left: unknown, right: unknown) =>
    semantic ? !structurallyEqual(left, right) : left !== right;
  const oldBody = before.package.document;
  const newBody = after.package.document;
  const body: NonNullable<StoryParts["body"]> = {};
  if (changed(oldBody.content, newBody.content)) body.content = oldBody.content;
  if (changed(oldBody.background, newBody.background))
    body.background = oldBody.background ?? null;
  if (changed(oldBody.finalSectionProperties, newBody.finalSectionProperties))
    body.finalSectionProperties = oldBody.finalSectionProperties ?? null;
  if (changed(oldBody.comments, newBody.comments))
    body.comments = oldBody.comments ?? null;
  if (changed(oldBody.commentsPreserved, newBody.commentsPreserved))
    body.commentsPreserved = oldBody.commentsPreserved ?? null;
  const sections: NonNullable<StoryParts["sections"]>[number][] = [];
  const viewTopologyChanged =
    Object.hasOwn(oldBody, "sections") !== Object.hasOwn(newBody, "sections") ||
    (oldBody.sections === undefined) !== (newBody.sections === undefined) ||
    oldBody.sections?.length !== newBody.sections?.length;
  if (!viewTopologyChanged && oldBody.sections !== newBody.sections)
    for (const [index, section] of (oldBody.sections ?? []).entries()) {
      const next = newBody.sections?.at(index);
      if (section === next) continue;
      const changes: NonNullable<StoryParts["sections"]>[number] = { index };
      if (changed(section.properties, next?.properties))
        changes.properties = section.properties;
      if (changed(section.headers, next?.headers))
        changes.headers = section.headers ? [...section.headers] : null;
      if (changed(section.footers, next?.footers))
        changes.footers = section.footers ? [...section.footers] : null;
      if (Object.keys(changes).length > 1) sections.push(changes);
    }
  const narrowSections = sections.length > 0 ? { sections } : {};
  const parts: StoryParts = viewTopologyChanged
    ? { sectionView: captureSectionViewState(oldBody) }
    : narrowSections;
  if (Object.keys(body).length > 0) parts.body = body;
  if (before.package.headers !== after.package.headers)
    parts.headers = before.package.headers ? [...before.package.headers] : null;
  if (before.package.footers !== after.package.footers)
    parts.footers = before.package.footers ? [...before.package.footers] : null;
  if (changed(before.package.footnotes, after.package.footnotes))
    parts.footnotes = before.package.footnotes ?? null;
  if (changed(before.package.endnotes, after.package.endnotes))
    parts.endnotes = before.package.endnotes ?? null;
  if (changed(before.package.settings, after.package.settings))
    parts.settings = before.package.settings ?? null;
  return captureStoryParts(before, parts);
};

const restoreParts = (
  document: Document,
  parts: StoryParts,
): Result<Document, SectionViewError> => {
  const pkg = { ...document.package };
  let body = document.package.document;
  if (parts.body !== undefined) {
    body = { ...body };
    const fields = parts.body;
    if (fields.content !== undefined) {
      const existingBlocks = body.content;
      body = withBodyContent(
        body,
        fields.content.map((block, index) => {
          const previous = existingBlocks.at(index);
          return previous && structurallyEqual(block, previous)
            ? previous
            : block;
        }),
      );
    }
    if (fields.background !== undefined) {
      if (fields.background === null) delete body.background;
      else body.background = fields.background;
    }
    if (fields.finalSectionProperties !== undefined) {
      if (fields.finalSectionProperties === null)
        delete body.finalSectionProperties;
      else body.finalSectionProperties = fields.finalSectionProperties;
    }
    if (fields.comments !== undefined) {
      if (fields.comments === null) delete body.comments;
      else setDocumentBodyComments(body, fields.comments);
    }
    if (fields.commentsPreserved !== undefined) {
      if (fields.commentsPreserved === null) delete body.commentsPreserved;
      else body.commentsPreserved = fields.commentsPreserved;
    }
  }
  if (parts.headers !== undefined) {
    if (parts.headers === null) delete pkg.headers;
    else
      pkg.headers = new Map(
        parts.headers.map(([rId, part]) => {
          const previous = pkg.headers?.get(rId);
          return [
            rId,
            previous && structurallyEqual(previous, part) ? previous : part,
          ] as const;
        }),
      );
  }
  if (parts.footers !== undefined) {
    if (parts.footers === null) delete pkg.footers;
    else
      pkg.footers = new Map(
        parts.footers.map(([rId, part]) => {
          const previous = pkg.footers?.get(rId);
          return [
            rId,
            previous && structurallyEqual(previous, part) ? previous : part,
          ] as const;
        }),
      );
  }
  if (parts.sections !== undefined && body.sections !== undefined) {
    const sections = [...body.sections];
    for (const fields of parts.sections) {
      const previous = sections.at(fields.index);
      if (!previous)
        return panic(
          "Owned lifecycle section is missing after staleness validation.",
        );
      const section = { ...previous };
      if (fields.properties !== undefined)
        section.properties = fields.properties;
      if (fields.headers !== undefined) {
        if (fields.headers === null) delete section.headers;
        else
          section.headers = new Map(
            fields.headers.map(([variant, part]) => {
              const rId = section.properties.headerReferences?.find(
                ({ type }) => type === variant,
              )?.rId;
              const owned =
                rId === undefined ? undefined : pkg.headers?.get(rId);
              return [
                variant,
                owned && structurallyEqual(owned, part) ? owned : part,
              ] as const;
            }),
          );
      }
      if (fields.footers !== undefined) {
        if (fields.footers === null) delete section.footers;
        else
          section.footers = new Map(
            fields.footers.map(([variant, part]) => {
              const rId = section.properties.footerReferences?.find(
                ({ type }) => type === variant,
              )?.rId;
              const owned =
                rId === undefined ? undefined : pkg.footers?.get(rId);
              return [
                variant,
                owned && structurallyEqual(owned, part) ? owned : part,
              ] as const;
            }),
          );
      }
      sections[fields.index] = section;
    }
    body = { ...body, sections };
  }
  if (parts.sectionView !== undefined) {
    const restored = restoreSectionViewState(body, parts.sectionView);
    if (restored.isErr()) return restored;
    body = restored.value;
  }
  pkg.document = body;
  if (parts.footnotes !== undefined) {
    if (parts.footnotes === null) delete pkg.footnotes;
    else {
      const current = new Map(pkg.footnotes?.map((note) => [note.id, note]));
      pkg.footnotes = parts.footnotes.map((note) => {
        const previous = current.get(note.id);
        return previous && structurallyEqual(previous, note) ? previous : note;
      });
    }
  }
  if (parts.endnotes !== undefined) {
    if (parts.endnotes === null) delete pkg.endnotes;
    else {
      const current = new Map(pkg.endnotes?.map((note) => [note.id, note]));
      pkg.endnotes = parts.endnotes.map((note) => {
        const previous = current.get(note.id);
        return previous && structurallyEqual(previous, note) ? previous : note;
      });
    }
  }
  if (parts.settings !== undefined) {
    if (parts.settings === null) delete pkg.settings;
    else {
      const current = pkg.settings;
      pkg.settings = { ...parts.settings };
      for (const name of STORY_UNOWNED_SETTINGS) {
        if (current?.[name]) pkg.settings[name] = true;
      }
    }
  }
  for (const fields of parts.undefinedFields ?? []) {
    switch (fields.target) {
      case "body":
        for (const key of fields.keys) {
          if (
            !parts.body ||
            !Object.hasOwn(parts.body, key) ||
            Reflect.get(parts.body, key) !== null
          )
            return panic("Undefined body metadata names an unowned field.");
          Reflect.set(pkg.document, key, undefined);
        }
        break;
      case "package":
        for (const key of fields.keys) {
          if (!Object.hasOwn(parts, key) || Reflect.get(parts, key) !== null)
            return panic("Undefined package metadata names an unowned field.");
          Reflect.set(pkg, key, undefined);
        }
        break;
      case "section": {
        const owned = parts.sections?.find(
          ({ index }) => index === fields.index,
        );
        const section = pkg.document.sections?.at(fields.index);
        if (!owned || !section)
          return panic("Undefined section metadata names an unowned section.");
        for (const key of fields.keys) {
          if (!Object.hasOwn(owned, key) || Reflect.get(owned, key) !== null)
            return panic("Undefined section metadata names an unowned field.");
          Reflect.set(section, key, undefined);
        }
        break;
      }
    }
  }
  return Result.ok({ ...document, package: pkg });
};

/** Traverse changed blocks only; shared records cannot add, remove or modify an ID. */
const changedParagraphs = (before: Document, after: Document) => {
  const oldParagraphs = new Map<string, Paragraph>();
  const newParagraphs = new Map<string, Paragraph>();
  const collect = (
    oldContent: readonly BlockContent[] = [],
    newContent: readonly BlockContent[] = [],
  ) => {
    if (oldContent === newContent) return;
    const oldBlocks = new Set(oldContent);
    const newBlocks = new Set(newContent);
    for (const [blocks, shared, output] of [
      [oldContent, newBlocks, oldParagraphs],
      [newContent, oldBlocks, newParagraphs],
    ] as const) {
      for (const block of blocks) {
        if (shared.has(block)) continue;
        for (const { paragraph } of storyParagraphs({ content: [block] }))
          output.set(paragraph.paraId ?? "", paragraph);
      }
    }
  };
  collect(before.package.document.content, after.package.document.content);
  for (const key of ["headers", "footers"] as const) {
    const oldParts = before.package[key];
    const newParts = after.package[key];
    if (oldParts === newParts) continue;
    for (const rId of new Set([
      ...(oldParts?.keys() ?? []),
      ...(newParts?.keys() ?? []),
    ]))
      collect(oldParts?.get(rId)?.content, newParts?.get(rId)?.content);
  }
  for (const key of ["footnotes", "endnotes"] as const) {
    const oldNotes = before.package[key];
    const newNotes = after.package[key];
    if (oldNotes === newNotes) continue;
    const oldParts = new Map(oldNotes?.map((note) => [note.id, note]));
    const newParts = new Map(newNotes?.map((note) => [note.id, note]));
    for (const id of new Set([...oldParts.keys(), ...newParts.keys()]))
      collect(oldParts.get(id)?.content, newParts.get(id)?.content);
  }
  return { oldParagraphs, newParagraphs };
};

type StoryLifecycleTouchedOptions = { before: Document; after: Document };
/** Net paragraph ownership, excluding records an intermediate edit restored. */
export const storyLifecycleTouched = ({
  before,
  after,
}: StoryLifecycleTouchedOptions): TouchedBlocks => {
  const { oldParagraphs, newParagraphs } = changedParagraphs(before, after);
  const oldIds = new Set(oldParagraphs.keys());
  const newIds = new Set(newParagraphs.keys());
  return {
    // A paragraph is touched when its record is replaced, even by an equal
    // one: callers keep every untouched record and reuse no replaced one.
    modified: [...newIds].filter(
      (id) => oldIds.has(id) && oldParagraphs.get(id) !== newParagraphs.get(id),
    ),
    inserted: [...newIds].filter((id) => !oldIds.has(id)),
    removed: [...oldIds].filter((id) => !newIds.has(id)),
  };
};

type StoryPartsOpOptions = { before: Document; after: Document };
/**
 * The operation that turns `before`'s story parts (body, sections, headers,
 * footers, notes and settings) into `after`'s, for an edit computed on the
 * whole document; it is stale-checked against `before`.
 */
export const storyPartsOpOf = ({
  before,
  after,
}: StoryPartsOpOptions): RestoreStoryPartsOp => {
  const prior = changedParts(before, after, true);
  return {
    type: DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS,
    expected: cloneModel(prior),
    parts: cloneModel(captureStoryParts(after, prior)),
  };
};

/** A header's or footer's part relationships key: `header:<rId>`, `footer:<rId>`. */
const HEADER_FOOTER_TABLE = /^(?<kind>header|footer):(?<rId>.+)$/u;

/**
 * `document` without the part relationships of each header or footer it no
 * longer holds: a removed story's part goes with it, so a later header that
 * takes its relationship id starts with no relationships of its own.
 */
const withoutRemovedStoryTables = (document: Document): Document => {
  const tables = document.package.annotationRelationships;
  if (tables === undefined) return document;
  const kept = [...tables].filter(([key]) => {
    const groups = HEADER_FOOTER_TABLE.exec(key)?.groups;
    if (groups?.["rId"] === undefined) return true;
    const stories =
      groups["kind"] === "header"
        ? document.package.headers
        : document.package.footers;
    return stories?.has(groups["rId"]) === true;
  });
  if (kept.length === tables.size) return document;
  const pkg = { ...document.package };
  if (kept.length === 0) delete pkg.annotationRelationships;
  else pkg.annotationRelationships = new Map(kept);
  return { ...document, package: pkg };
};

export const storyLifecycleEdit = (
  before: Document,
  edited: Document,
  op: DocumentOp,
  semantic = false,
): Result<DocumentEdit, DocumentOpRefusal> => {
  const after = withoutRemovedStoryTables(edited);
  const invalid = contractViolation(after);
  if (invalid)
    return Result.err(
      new DocumentOpRefusal({
        opType: op.type,
        reason: invalid.reason,
        message: invalid.message,
      }),
    );
  const prior = changedParts(before, after, semantic);
  const next = captureStoryParts(after, prior);
  return Result.ok({
    document: after,
    inverse: [
      {
        type: DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS,
        expected: cloneModel(next),
        parts: cloneModel(prior),
      },
      // The removed stories' part relationships come back with them.
      ...(after === edited
        ? []
        : [
            packageResourcesOpOf({
              before: after,
              after: {
                ...after,
                package: {
                  ...after.package,
                  annotationRelationships:
                    edited.package.annotationRelationships,
                },
              },
            }),
          ]),
    ],
    touched: storyLifecycleTouched({ before, after }),
  });
};

/** Ordered section breaks; the final section follows every paragraph sectPr. */
type SectionEnd = { index: number; properties: SectionProperties };

/** The body paragraphs that end a section, with that section's properties. */
export const sectionEnds = (body: DocumentBody): SectionEnd[] =>
  body.content.flatMap((block, index) =>
    block.type === "paragraph" && block.sectionProperties !== undefined
      ? [{ index, properties: block.sectionProperties }]
      : [],
  );
export const sectionPropertiesAt = (
  document: Document,
  sectionIndex: number,
): SectionProperties | undefined => {
  if (!Number.isInteger(sectionIndex) || sectionIndex < 0) return undefined;
  const ends = sectionEnds(document.package.document);
  if (sectionIndex > ends.length) return undefined;
  return (
    ends.at(sectionIndex)?.properties ??
    document.package.document.finalSectionProperties ??
    document.package.document.sections?.at(sectionIndex)?.properties ??
    {}
  );
};

const withSectionProperties = (
  document: Document,
  sectionIndex: number,
  properties: SectionProperties,
): Document => {
  const body = document.package.document;
  const end = sectionEnds(body).at(sectionIndex);
  let next = { ...body };
  if (end) {
    const content = [...body.content];
    const paragraph = content.at(end.index);
    if (paragraph?.type === "paragraph")
      content[end.index] = { ...paragraph, sectionProperties: properties };
    next = withBodyContent(body, content);
  } else next.finalSectionProperties = properties;
  if (next.sections)
    next.sections = next.sections.map((section, index) =>
      index === sectionIndex ? { ...section, properties } : section,
    );
  return { ...document, package: { ...document.package, document: next } };
};

const undefinedFieldsIssue = (parts: StoryParts): string | undefined => {
  if (parts.sections !== undefined && parts.sectionView !== undefined)
    return "Story lifecycle section ownership must be either narrow metadata or a complete view.";
  for (const fields of parts.undefinedFields ?? []) {
    switch (fields.target) {
      case "body":
        if (
          fields.keys.some(
            (key) =>
              !parts.body ||
              !Object.hasOwn(parts.body, key) ||
              Reflect.get(parts.body, key) !== null,
          )
        )
          return "Undefined body metadata must name owned null fields.";
        break;
      case "package":
        if (
          fields.keys.some(
            (key) =>
              !Object.hasOwn(parts, key) || Reflect.get(parts, key) !== null,
          )
        )
          return "Undefined package metadata must name owned null fields.";
        break;
      case "section": {
        const owned = parts.sections?.find(
          ({ index }) => index === fields.index,
        );
        if (
          !owned ||
          fields.keys.some(
            (key) =>
              !Object.hasOwn(owned, key) || Reflect.get(owned, key) !== null,
          )
        )
          return "Undefined section metadata must name owned null fields.";
        break;
      }
    }
  }
  return undefined;
};

export const applyStoryLifecycle = (
  document: Document,
  op: LifecycleOp,
): Result<DocumentEdit, DocumentOpRefusal> => {
  if (op.type === DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS) {
    const metadataIssue =
      undefinedFieldsIssue(op.parts) ?? undefinedFieldsIssue(op.expected);
    if (metadataIssue) return refuse(op, metadataIssue);
    if (
      !structurallyEqual(captureStoryParts(document, op.expected), op.expected)
    )
      return Result.err(
        new DocumentOpRefusal({
          opType: op.type,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STALE,
          message: "Story lifecycle inverse is stale.",
        }),
      );
    const restored = restoreParts(document, cloneModel(op.parts));
    if (restored.isErr())
      return Result.err(
        new DocumentOpRefusal({
          opType: op.type,
          reason: restored.error.reason,
          message: restored.error.message,
        }),
      );
    return storyLifecycleEdit(document, restored.value, op);
  }
  const properties = sectionPropertiesAt(document, op.sectionIndex);
  if (!properties) return refuse(op, "The section does not exist.");
  if (op.type === DOCUMENT_OP_TYPES.SET_SECTION_PROPS) {
    const nextProps = applyFormattingPatch(properties, op.patch) ?? {};
    let next = withSectionProperties(document, op.sectionIndex, nextProps);
    if (
      op.patch.evenAndOddHeaders !== undefined &&
      (op.patch.evenAndOddHeaders !== null ||
        next.package.settings !== undefined)
    ) {
      const settings = {
        ...(next.package.settings ?? {
          defaultTabStop: DEFAULT_TAB_STOP_TWIPS,
        }),
      };
      if (op.patch.evenAndOddHeaders === null)
        delete settings.evenAndOddHeaders;
      else settings.evenAndOddHeaders = op.patch.evenAndOddHeaders;
      next = { ...next, package: { ...next.package, settings } };
    }
    return storyLifecycleEdit(document, next, op);
  }
  const kind = op.story.kind;
  const refs =
    kind === "header"
      ? properties.headerReferences
      : properties.footerReferences;
  const parts =
    kind === "header" ? document.package.headers : document.package.footers;
  const nextParts = new Map(parts);
  let nextRefs = [...(refs ?? [])];
  const nextProps = { ...properties };
  if (op.type === DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER) {
    if (
      !op.story.rId ||
      document.package.relationships?.has(op.story.rId) ||
      document.package.headers?.has(op.story.rId) ||
      document.package.footers?.has(op.story.rId) ||
      refs?.some(({ type }) => type === op.referenceType)
    )
      return refuse(
        op,
        "The header/footer identity or section variant is already used.",
      );
    if (
      op.content.length === 0 ||
      storyParagraphs({ content: op.content }).length === 0
    )
      return refuse(op, "A header/footer needs an addressable paragraph.");
    const part: HeaderFooter = {
      type: kind,
      hdrFtrType: op.referenceType,
      content: cloneModel(op.content),
    };
    nextParts.set(op.story.rId, part);
    nextRefs.push({ type: op.referenceType, rId: op.story.rId });
    if (op.referenceType === "first") nextProps.titlePg = true;
    if (op.referenceType === "even") nextProps.evenAndOddHeaders = true;
  } else {
    if (
      !parts?.has(op.story.rId) ||
      !refs?.some(
        ({ type, rId }) => type === op.referenceType && rId === op.story.rId,
      )
    )
      return refuse(op, "The section does not own this header/footer variant.");
    nextRefs = nextRefs.filter(({ type }) => type !== op.referenceType);
    // Shared parts survive while another section still references them.
    const usedElsewhere = [
      ...sectionEnds(document.package.document).map(
        ({ properties: sectionProps }) => sectionProps,
      ),
      document.package.document.finalSectionProperties ?? {},
    ].some(
      (sectionProps, index) =>
        index !== op.sectionIndex &&
        (kind === "header"
          ? sectionProps.headerReferences
          : sectionProps.footerReferences
        )?.some(({ rId }) => rId === op.story.rId),
    );
    if (!usedElsewhere && !nextRefs.some(({ rId }) => rId === op.story.rId))
      nextParts.delete(op.story.rId);
  }
  if (kind === "header") nextProps.headerReferences = nextRefs;
  else nextProps.footerReferences = nextRefs;
  let next = withSectionProperties(document, op.sectionIndex, nextProps);
  next =
    kind === "header"
      ? { ...next, package: { ...next.package, headers: nextParts } }
      : { ...next, package: { ...next.package, footers: nextParts } };
  if (
    op.type === DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER &&
    op.referenceType === "even"
  )
    next = {
      ...next,
      package: {
        ...next.package,
        settings: {
          ...(next.package.settings ?? {
            defaultTabStop: DEFAULT_TAB_STOP_TWIPS,
          }),
          evenAndOddHeaders: true,
        },
      },
    };
  if (next.package.document.sections) {
    const sections = next.package.document.sections.map((section, index) => {
      if (index !== op.sectionIndex) return section;
      const bound = new Map(
        kind === "header" ? section.headers : section.footers,
      );
      const part = nextParts.get(op.story.rId);
      if (op.type === DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER && part)
        bound.set(op.referenceType, part);
      else bound.delete(op.referenceType);
      return kind === "header"
        ? { ...section, headers: bound }
        : { ...section, footers: bound };
    });
    next = {
      ...next,
      package: {
        ...next.package,
        document: { ...next.package.document, sections },
      },
    };
  }
  return storyLifecycleEdit(document, next, op);
};
