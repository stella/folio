/**
 * What an adapter does with the comments its host controls.
 *
 * The document owns its comments. The first list a host passes for a loaded
 * document says nothing about that document: the host cannot have read it yet.
 * So that list is never written; the document's own is reported instead. A
 * list the host sets afterwards is a request to change the comments.
 *
 * This holds as well for a host that passes its first list only after it was
 * told of an edit. The list can be one it fetched before the load, and writing
 * it would remove the document's comments; reporting back removes nothing.
 */
export type ControlledCommentsStep =
  /** Nothing to do. */
  | { type: "unchanged" }
  /** Tell the host which comments the loaded document has. */
  | { type: "report" }
  /** Make the document's comments match the host's list. */
  | { type: "write" };

export type ControlledCommentsInput = {
  /** The session's committed version, `epoch:version`; its epoch names the load. */
  committedVersion: string;
  /** The document's comments, serialized. */
  current: string;
  /** The host's list, serialized. */
  requested: string;
};

export type ControlledComments = {
  next: (input: ControlledCommentsInput) => ControlledCommentsStep;
  /** The host's list was written: the same value is not a request again. */
  written: (requested: string) => void;
  /** The host passes no list for now; the next one is a request again. */
  absent: () => void;
  /** Nothing the host holds counts: no document is loaded, or a room owns the comments. */
  reset: () => void;
};

/** Names the load a committed version belongs to; every load has another. */
export const loadOf = (committedVersion: string): string =>
  committedVersion.slice(0, committedVersion.indexOf(":"));

export const createControlledComments = (): ControlledComments => {
  let seen: { load: string; requested: string | null } | null = null;
  return {
    next: ({ committedVersion, current, requested }) => {
      const load = loadOf(committedVersion);
      if (seen === null || seen.load !== load) {
        seen = { load, requested };
        return { type: current === requested ? "unchanged" : "report" };
      }
      // Journal changes and same-value host renders cannot replay a stale list.
      if (seen.requested === requested) return { type: "unchanged" };
      if (current === requested) {
        seen = { load, requested };
        return { type: "unchanged" };
      }
      return { type: "write" };
    },
    written: (requested) => {
      if (seen !== null) seen = { load: seen.load, requested };
    },
    absent: () => {
      if (seen !== null) seen = { load: seen.load, requested: null };
    },
    reset: () => {
      seen = null;
    },
  };
};
