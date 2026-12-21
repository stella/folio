type RuntimeManifest = {
  readonly dependencies?: Readonly<Record<string, string>>;
  readonly peerDependencies?: Readonly<Record<string, string>>;
};

/** The packages a published build leaves to its consumer's install. */
export const runtimePackages = ({
  dependencies = {},
  peerDependencies = {},
}: RuntimeManifest): ReadonlySet<string> =>
  new Set([...Object.keys(dependencies), ...Object.keys(peerDependencies)]);

/**
 * The package a bare import specifier names, or null for a relative, absolute,
 * protocol or virtual one.
 */
export const specifierPackage = (specifier: string): string | null => {
  if (!/^[@a-z0-9]/u.test(specifier) || specifier.includes(":")) return null;
  const [scope = "", name = ""] = specifier.split("/");
  if (!scope.startsWith("@")) return scope;
  return scope === "@" || name === "" ? null : `${scope}/${name}`;
};
