import { CANONICAL_GAP, type CanonicalGap } from "./canonicalCapabilities";

// Read by the cutover scripts and tests only. Its computed keys keep the
// whole map in any bundle that imports the module, so the runtime vocabulary
// lives apart in canonicalCapabilities.
type CanonicalCapability = {
  kind: "routing" | "refusal";
  adapters: readonly ("react" | "vue")[];
  summary: string;
  owner: "document-operations" | "controller" | "adapters" | "ai-edits";
};

export const CANONICAL_CAPABILITIES: {
  readonly "tracked-table-structure": {
    readonly owner: "controller";
    readonly kind: "refusal";
    readonly adapters: readonly ["react", "vue"];
    readonly summary: "Suggested table changes refuse markup the tracked table records cannot express: a row insertion or deletion in a table holding captured markup, wrapper stacks or row content controls; a column or cell edit in a table whose rows keep captured markup between their cells; a table inserted or deleted with captured markup, bookmarks, wrapper stacks or property revisions; a column deletion through a cell spanning other columns.";
  };
  readonly "picture-replacement": {
    readonly owner: "document-operations";
    readonly kind: "refusal";
    readonly adapters: readonly ["react", "vue"];
    readonly summary: "No document operation replaces a picture's image yet, so replacing one from a file is refused in a session.";
  };
  readonly "content-control-content": {
    readonly owner: "document-operations";
    readonly kind: "refusal";
    readonly adapters: readonly ["react", "vue"];
    readonly summary: "No document operation fills a content control with new text or blocks yet, so filling one through the editor's ref is refused in a session.";
  };
  readonly "content-control-removal": {
    readonly owner: "document-operations";
    readonly kind: "refusal";
    readonly adapters: readonly ["react", "vue"];
    readonly summary: "No document operation removes a content control yet, so removing one through the editor's ref is refused in a session.";
  };
} = {
  [CANONICAL_GAP.trackedTableStructure]: {
    owner: "controller",
    kind: "refusal",
    adapters: ["react", "vue"],
    summary:
      "Suggested table changes refuse markup the tracked table records cannot express: a row insertion or deletion in a table holding captured markup, wrapper stacks or row content controls; a column or cell edit in a table whose rows keep captured markup between their cells; a table inserted or deleted with captured markup, bookmarks, wrapper stacks or property revisions; a column deletion through a cell spanning other columns.",
  },
  [CANONICAL_GAP.pictureReplacement]: {
    owner: "document-operations",
    kind: "refusal",
    adapters: ["react", "vue"],
    summary:
      "No document operation replaces a picture's image yet, so replacing one from a file is refused in a session.",
  },
  [CANONICAL_GAP.contentControlContent]: {
    owner: "document-operations",
    kind: "refusal",
    adapters: ["react", "vue"],
    summary:
      "No document operation fills a content control with new text or blocks yet, so filling one through the editor's ref is refused in a session.",
  },
  [CANONICAL_GAP.contentControlRemoval]: {
    owner: "document-operations",
    kind: "refusal",
    adapters: ["react", "vue"],
    summary:
      "No document operation removes a content control yet, so removing one through the editor's ref is refused in a session.",
  },
} as const satisfies Record<CanonicalGap, CanonicalCapability>;
