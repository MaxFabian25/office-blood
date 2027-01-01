/**
 * Fetches the public files that the tests read: `bun scripts/files.ts`.
 *
 * They stay in a cache folder outside the checkout and never go into this repository. Git checks each file against the
 * commit, so what is there is what the project published.
 */
import * as fs from "node:fs";
import { homedir } from "node:os";
import * as path from "node:path";
import { Console, Effect, Schema } from "effect";

interface Source {
  readonly name: string;
  readonly url: string;
  readonly commit: string;
  /** Folders, or patterns such as `*.pptx`, as `git sparse-checkout` takes them. */
  readonly take: ReadonlyArray<string>;
  readonly licence: string;
  readonly kind: "book" | "deck";
  readonly count: number;
}

const KINDS = { book: /\.xls[xm]$/i, deck: /\.(?:pp[ts]|pot)[xm]$/i };
const DECKS = ["*.pptx", "*.pptm", "*.potx", "*.potm", "*.ppsx", "*.ppsm"];

/** These projects test their own readers with the files, and many of them are damaged on purpose. */
const SOURCES: ReadonlyArray<Source> = [
  {
    name: "poi",
    url: "https://github.com/apache/poi.git",
    commit: "a621a6d00469a75ebd3d4bf25567c5422f2ae93f",
    take: ["test-data/spreadsheet"],
    licence: "Apache-2.0",
    kind: "book",
    count: 368,
  },
  {
    name: "calamine",
    url: "https://github.com/tafia/calamine.git",
    commit: "0e0c3bfac3eafd6ec2f709b3ece0f9f5e0c8d9cc",
    take: ["tests"],
    licence: "MIT",
    kind: "book",
    count: 103,
  },
  {
    name: "libreoffice",
    url: "https://github.com/LibreOffice/core.git",
    commit: "3a7f6466a5e0a78109ae5b55555a121eb7477c9f",
    take: ["sd/qa/unit/data/pptx"],
    licence: "MPL-2.0",
    kind: "deck",
    count: 431,
  },
  {
    name: "open-xml-sdk",
    url: "https://github.com/dotnet/Open-XML-SDK.git",
    commit: "431ab05cf160248cc3885a4a766026d4f8243792",
    take: DECKS,
    licence: "MIT",
    kind: "deck",
    count: 227,
  },
  {
    name: "poi-slides",
    url: "https://github.com/apache/poi.git",
    commit: "1a32ee59ac4156d8c5eb74cfb6d90e579f425b33",
    take: ["test-data/slideshow"],
    licence: "Apache-2.0",
    kind: "deck",
    count: 102,
  },
  {
    name: "python-pptx",
    url: "https://github.com/scanny/python-pptx.git",
    commit: "278b47b1dedd5b46ee84c286e77cdfb0bf4594be",
    take: DECKS,
    licence: "MIT",
    kind: "deck",
    count: 68,
  },
  {
    name: "shapecrawler",
    url: "https://github.com/ShapeCrawler/ShapeCrawler.git",
    commit: "ef63c5fd93058298e1719cd3fc425c11d7c12dba",
    take: DECKS,
    licence: "MIT",
    kind: "deck",
    count: 100,
  },
];

const CACHE = path.join(
  [process.env["RUNNER_TOOL_CACHE"], process.env["XDG_CACHE_HOME"]].find(
    Boolean,
  ) ?? path.join(homedir(), ".cache"),
  "office-blood-files",
);

const folderOf = (source: Source) =>
  path.join(CACHE, `${source.name}-${source.commit.slice(0, 12)}`);

const filesOf = (source: Source) => {
  const folder = folderOf(source);
  return fs.existsSync(folder)
    ? fs
        .readdirSync(folder, { recursive: true, encoding: "utf8" })
        .filter(
          (name) => KINDS[source.kind].test(name) && !name.startsWith(".git"),
        )
        .toSorted()
        .map((name) => path.join(folder, name))
    : [];
};

/** The paths of all 471 workbooks or all 928 decks. `bun run files` has to run first. */
export function publicFiles(
  kind: Source["kind"] = "book",
): ReadonlyArray<string> {
  return SOURCES.filter((source) => source.kind === kind).flatMap((source) => {
    const files = filesOf(source);
    if (files.length !== source.count)
      throw new Error(
        `${folderOf(source)} has ${String(files.length)} of ${String(source.count)} files. Run \`bun run files\`.`,
      );
    return files;
  });
}

class FetchError extends Schema.TaggedError<
  FetchError,
  { readonly brand: unique symbol }
>()("FetchError", {
  message: Schema.String,
}) {}

const git = (folder: string, ...args: ReadonlyArray<string>) =>
  Effect.tryPromise({
    try: async (signal) => {
      const child = Bun.spawn(["git", ...args], {
        cwd: folder,
        signal,
        env: { ...process.env, GIT_TERMINAL_PROMPT: "0" },
        stdio: ["ignore", "ignore", "pipe"],
      });
      const text = await new Response(child.stderr).text();
      if ((await child.exited) !== 0) throw new Error(text.trim());
    },
    catch: (cause) =>
      new FetchError({
        message: `git ${args.join(" ")}: ${cause instanceof Error ? cause.message : String(cause)}`,
      }),
  });

/** Takes only the one folder of the one commit. An interrupted try leaves no folder that looks complete. */
const fetchSource = Effect.fn("fetchSource")(function* (source: Source) {
  const target = folderOf(source);
  if (filesOf(source).length === source.count) return;
  yield* Console.error(
    `Fetching ${source.url} (${source.licence}) at ${source.commit}`,
  );
  fs.mkdirSync(CACHE, { recursive: true });
  const work = fs.mkdtempSync(`${target}-`);
  yield* Effect.gen(function* () {
    yield* git(work, "init", "--quiet");
    yield* git(work, "remote", "add", "origin", source.url);
    yield* git(work, "sparse-checkout", "set", "--no-cone", ...source.take);
    yield* git(
      work,
      "fetch",
      "--quiet",
      "--depth=1",
      "--filter=blob:none",
      "origin",
      source.commit,
    );
    // Without this, a setting of the computer could change the line ends of a file.
    yield* git(
      work,
      "-c",
      "core.autocrlf=false",
      "checkout",
      "--quiet",
      "FETCH_HEAD",
    );
    fs.rmSync(target, { recursive: true, force: true });
    fs.renameSync(work, target);
  }).pipe(
    Effect.ensuring(
      Effect.sync(() => {
        fs.rmSync(work, { recursive: true, force: true });
      }),
    ),
  );
});

if (import.meta.main)
  await Effect.runPromise(
    Effect.forEach(SOURCES, fetchSource, {
      concurrency: 2,
      discard: true,
    }).pipe(
      Effect.andThen(
        Effect.suspend(() =>
          Console.log(
            `${String(publicFiles().length)} workbooks and ${String(publicFiles("deck").length)} decks are in ${CACHE}`,
          ),
        ),
      ),
      Effect.catch((error) =>
        Console.error(error.message).pipe(
          Effect.andThen(
            Effect.sync(() => {
              process.exitCode = 1;
            }),
          ),
        ),
      ),
    ),
  );
