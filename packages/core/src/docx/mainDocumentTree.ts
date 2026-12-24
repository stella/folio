import type { XmlElement } from "./xmlParser";

/**
 * The main part's tree on its way from the reading to the body parse. It is the
 * largest object of an opening, so it has this one holder, which lets it go
 * when it is taken and when a repair replaces the text it was read from.
 */
export const mainDocumentTree = () => {
  let held: { xml: string; tree: XmlElement } | undefined;
  return {
    hold: (xml: string, tree: XmlElement): void => {
      held = { xml, tree };
    },
    drop: (): void => {
      held = undefined;
    },
    /** Drop the tree unless one of `parts` still is its text. */
    keepOnlyIn: (parts: ReadonlyMap<string, string>): void => {
      if (held === undefined) return;
      for (const xml of parts.values()) if (xml === held.xml) return;
      held = undefined;
    },
    /** The tree of `xml`, if it is held. Either way none is held after. */
    take: (xml: string): XmlElement | undefined => {
      const taken = held?.xml === xml ? held.tree : undefined;
      held = undefined;
      return taken;
    },
  };
};

export type MainDocumentTree = ReturnType<typeof mainDocumentTree>;
