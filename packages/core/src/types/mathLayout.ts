/** The visible parts of a typeset equation, projected from its rendering. */
export type MathLayoutNode =
  | {
      readonly kind: "token";
      readonly text: string;
      readonly bold: boolean;
      readonly italic: boolean;
      readonly operator: boolean;
    }
  | { readonly kind: "space" }
  | {
      readonly kind: "group";
      readonly tag: string;
      readonly children: readonly MathLayoutNode[];
    };
