import type { ParsedFieldInstruction } from "../docx/fieldParser";
import type { FlowBlock, Page, ParagraphBlock } from "../layout-engine/types";
import type { StyleDefinitions } from "../types/document";
import type { DeepReadonly } from "../types/documentModel";

type StyleReferencePage = { page: number; first: string; last: string };

/** Matching paragraphs in physical page order, by case-insensitive style name. */
export type RunningStyleReferences = ReadonlyMap<
  string,
  readonly StyleReferencePage[]
>;

export type RunningStyleContext = {
  page: number;
  references: RunningStyleReferences;
};

const styleKey = (name: string): string => name.trim().toLowerCase();

type CollectStyleReferencesInput = {
  pages: readonly Page[];
  blocks: readonly FlowBlock[];
  styles: DeepReadonly<StyleDefinitions> | undefined;
};

export function collectRunningStyleReferences({
  pages,
  blocks,
  styles,
}: CollectStyleReferencesInput): RunningStyleReferences {
  const paragraphStyles = styles?.styles.filter(
    (style) => style.type === "paragraph",
  );
  const namesById = new Map(
    paragraphStyles?.map((style) => [style.styleId, style.name]),
  );
  const defaultId = paragraphStyles?.find((style) => style.default)?.styleId;
  const blocksById = new Map(blocks.map((block) => [block.id, block]));
  const references = new Map<string, StyleReferencePage[]>();

  const record = (key: string, page: number, text: string) => {
    let matches = references.get(key);
    if (matches === undefined) {
      matches = [];
      references.set(key, matches);
    }
    const samePage = matches.at(-1);
    if (samePage?.page === page) {
      samePage.last = text;
    } else {
      matches.push({ page, first: text, last: text });
    }
  };

  const collectParagraph = (paragraph: ParagraphBlock, page: number) => {
    const id = paragraph.attrs?.styleId ?? defaultId;
    if (id === undefined) {
      return;
    }
    let text = "";
    for (const run of paragraph.runs) {
      switch (run.kind) {
        case "text":
          if (!run.hidden) {
            text += run.text;
          }
          break;
        case "field":
          if (!run.hidden) {
            text += run.fallback ?? "";
          }
          break;
        case "tab":
          text += "\t";
          break;
        default:
          break;
      }
    }
    text = text.trim();
    if (text === "") {
      return;
    }
    const idKey = styleKey(id);
    const nameKey = styleKey(namesById.get(id) ?? id);
    record(nameKey, page, text);
    if (idKey !== nameKey) {
      record(idKey, page, text);
    }
  };

  const collectCellBlock = (block: FlowBlock, page: number) => {
    if (block.kind === "paragraph") {
      collectParagraph(block, page);
    } else if (block.kind === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          for (const child of cell.blocks) {
            collectCellBlock(child, page);
          }
        }
      }
    }
  };

  for (const page of pages) {
    for (const fragment of page.fragments) {
      const block = blocksById.get(fragment.blockId);
      if (fragment.kind === "paragraph" && block?.kind === "paragraph") {
        collectParagraph(block, page.number);
      } else if (fragment.kind === "table" && block?.kind === "table") {
        for (const row of block.rows.slice(fragment.fromRow, fragment.toRow)) {
          for (const cell of row.cells) {
            for (const child of cell.blocks) {
              collectCellBlock(child, page.number);
            }
          }
        }
      }
    }
  }
  return references;
}

function matchingPages(
  field: ParsedFieldInstruction,
  references: RunningStyleReferences | undefined,
): readonly StyleReferencePage[] | undefined {
  if (
    field.type !== "STYLEREF" ||
    field.argument === undefined ||
    field.switches.some(({ switch: name }) => /^[nprtw]$/iu.test(name))
  ) {
    return undefined;
  }
  return references?.get(styleKey(field.argument));
}

/** Search this page, then preceding pages, then the first following match. */
export function resolveRunningStyleReference(
  field: ParsedFieldInstruction,
  { page, references }: RunningStyleContext,
): string | undefined {
  const matches = matchingPages(field, references);
  if (matches === undefined) {
    return undefined;
  }
  let low = 0;
  let high = matches.length;
  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    const match = matches[mid]!; // SAFETY: low <= mid < high <= matches.length
    if (match.page < page) {
      low = mid + 1;
    } else {
      high = mid;
    }
  }
  const next = matches[low];
  if (next?.page === page) {
    return field.switches.some(({ switch: name }) => /^l$/iu.test(name))
      ? next.last
      : next.first;
  }
  return low > 0 ? matches[low - 1]?.last : next?.first;
}

/** Reserve the longest running heading when one story is measured for all pages. */
export function runningStyleReferenceMeasureText(
  field: ParsedFieldInstruction,
  references: RunningStyleReferences | undefined,
): string | undefined {
  let longest: string | undefined;
  for (const { first, last } of matchingPages(field, references) ?? []) {
    for (const value of [first, last]) {
      if (longest === undefined || value.length > longest.length) {
        longest = value;
      }
    }
  }
  return longest;
}
