/** The code of the packages that a deck goes through, for tests that ask something of the code itself. */
import * as fs from "node:fs";

/** Everything that the packages do with a deck, without comments and tests. */
export const SOURCES: ReadonlyArray<{
  readonly name: string;
  readonly text: string;
}> = ["packages/opc/src", "packages/pptx/src"].flatMap((folder) =>
  fs
    .readdirSync(folder)
    .filter((name) => /(?<!_tests)\.blood$/.test(name))
    .map((name) => ({
      name: `${folder}/${name}`,
      text: fs
        .readFileSync(`${folder}/${name}`, "utf8")
        .replaceAll(/^\s*\/\/.*$/gm, ""),
    })),
);
