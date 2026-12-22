import { statSync } from "node:fs";
import path from "node:path";

import { expectExited, runChild } from "../../test/subprocess";

/** Include new scripts before staging, but exclude ignored build outputs. */
export const consumerScenarioFiles = (cwd: string, ...paths: string[]) => {
  const listed = expectExited(
    runChild(
      ["git", "ls-files", "-co", "--exclude-standard", "-z", "--", ...paths],
      { cwd },
    ),
  );
  if (listed.exitCode !== 0) throw new TypeError(listed.stderr);
  return listed.stdout
    .split("\0")
    .filter(
      (file) =>
        file !== "" &&
        statSync(path.join(cwd, file), { throwIfNoEntry: false })?.isFile() ===
          true,
    );
};
