import {
  getLocalName,
  getNamespaceUri,
  NAMESPACES,
  selectAlternateContentBranch,
  type XmlElement,
} from "./xmlParser";

type Alternative = {
  element: XmlElement;
  /** Its child elements so far; complete once the part is read. */
  children: XmlElement[];
  /** The child a reader takes, chosen once, at the first question. */
  choice: { child: XmlElement | undefined } | undefined;
};

const chosenChild = (alternative: Alternative): XmlElement | undefined => {
  alternative.choice ??= {
    child: selectAlternateContentBranch({
      ...alternative.element,
      elements: alternative.children,
    }),
  };
  return alternative.choice.child;
};

/** The innermost `mc:AlternateContent` branch an element stands in. */
export type AlternateBranch = {
  alternative: Alternative;
  /** The child of the alternative that holds the element. */
  child: XmlElement;
  outer: AlternateBranch | undefined;
};

/**
 * Follows the `mc:AlternateContent` branches of a part as its start tags are
 * visited. Which branch a reader takes is known only once every branch was
 * seen, so facts keep their branch and are filtered after the read.
 */
export const alternateBranches = () => {
  const alternatives = new WeakMap<XmlElement, Alternative>();
  const branches = new WeakMap<XmlElement, AlternateBranch>();
  const read = new Map<AlternateBranch, boolean>();
  let found = false;

  const enter = (
    element: XmlElement,
    parent: XmlElement | undefined,
  ): AlternateBranch | undefined => {
    let branch: AlternateBranch | undefined;
    if (found && parent !== undefined) {
      const alternative = alternatives.get(parent);
      const outer = branches.get(parent);
      if (alternative === undefined) branch = outer;
      else {
        alternative.children.push(element);
        branch = { alternative, child: element, outer };
      }
      if (branch !== undefined) branches.set(element, branch);
    }
    if (
      getLocalName(element.name) === "AlternateContent" &&
      getNamespaceUri(element) === NAMESPACES.mc
    ) {
      found = true;
      alternatives.set(element, { element, children: [], choice: undefined });
    }
    return branch;
  };

  /** Whether the parser reads what stands in `branch`, under its own choice of branches. */
  const isRead = (branch: AlternateBranch): boolean => {
    // Outwards to the first branch already answered, then back in.
    const unanswered: AlternateBranch[] = [];
    let known: AlternateBranch | undefined = branch;
    while (known !== undefined && !read.has(known)) {
      unanswered.push(known);
      known = known.outer;
    }
    let answer = known === undefined || read.get(known) === true;
    for (const inner of unanswered.toReversed()) {
      answer &&= chosenChild(inner.alternative) === inner.child;
      read.set(inner, answer);
    }
    return answer;
  };

  return { enter, isRead };
};
