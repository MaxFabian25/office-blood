/**
 * The npm package as another program gets it, from `dist/npm`: the same calls give the same bytes in the native program, in Bun, in
 * Node, in Chrome and in Cloudflare's runtime, and every example of its README runs.
 */
import {
  afterAll,
  beforeAll,
  expect,
  setDefaultTimeout,
  spyOn,
  test,
} from "bun:test";
import * as fs from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { Effect, Schema } from "effect";
import { Office } from "office-blood";
import * as Kernel from "../npm/src/kernel.ts";
import { run } from "./checks.ts";
import {
  LOOK,
  NEW_DECK,
  NEW_WORKBOOK,
  PIXEL,
  runRecipe,
  STYLES,
} from "./npm/recipe.ts";

const ROOT = path.resolve(import.meta.dirname, "..");
const PACKAGE = path.join(ROOT, "dist/npm");
const WASM = path.join(PACKAGE, "office.wasm");
/** Google makes no Chrome for Linux on ARM. */
const HAS_CHROME = !(process.platform === "linux" && process.arch === "arm64");
/** What the same work gives in a program in Blood, as `same-bytes.test.ts` has it. */
const NEW_DECK_SHA =
  "c1b39e2f36e28d8986197c601f0a420cbfc5e03830b6cc6f16a399c52c505b15";
const NEW_WORKBOOK_SHA =
  "cd8e2fddaf1580e2bef806e08623e15958b9ce405b20cd8c495b378be84ad569";

// Most tests here start other programs, and a busy computer takes its time for that.
setDefaultTimeout(60_000);

type Answers = Record<string, string>;
const answersOf = Schema.decodeUnknownSync(
  Schema.fromJsonString(Schema.Record(Schema.String, Schema.String)),
  { onExcessProperty: "error" },
);

/** A program outside of this repository that has the package. */
let project = "";
let expected: Answers = {};
interface Asked {
  readonly request: string;
  readonly files: ReadonlyArray<Uint8Array>;
  readonly reply: Kernel.Reply;
}
const asked: Array<Asked> = [];

beforeAll(async () => {
  project = fs.mkdtempSync(path.join(tmpdir(), "office-blood-npm-"));
  fs.cpSync(PACKAGE, path.join(project, "node_modules/office-blood"), {
    recursive: true,
  });
  for (const name of ["effect", "@types"])
    fs.symlinkSync(
      path.join(ROOT, "node_modules", name),
      path.join(project, "node_modules", name),
    );
  fs.cpSync(path.join(import.meta.dirname, "npm"), project, {
    recursive: true,
  });
  fs.writeFileSync(path.join(project, "package.json"), '{"type":"module"}');
  const original = Kernel.call;
  const spy = spyOn(Kernel, "call").mockImplementation(
    (module, request, files) =>
      Effect.tap(original(module, request, files), (reply) =>
        Effect.sync(() => asked.push({ request, files, reply })),
      ),
  );
  expected = await runRecipe(Office.layer({ module: fs.readFileSync(WASM) }));
  spy.mockRestore();
});
afterAll(() => {
  fs.rmSync(project, { recursive: true, force: true });
});

const inProject = async (...command: ReadonlyArray<string>) => {
  const child = Bun.spawn([...command], {
    cwd: project,
    stdout: "pipe",
    stderr: "pipe",
  });
  const [out, err, code] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
    child.exited,
  ]);
  if (code !== 0) throw new Error(`${command.join(" ")}: ${out}${err}`);
  return out + err;
};

/** One file with everything in it besides what the host brings. */
const bundle = async (entry: string, target: "browser" | "node") => {
  const built = await Bun.build({
    entrypoints: [path.join(project, entry)],
    external: ["*.wasm", "*.bin", "node:*"],
    target,
    outdir: path.join(project, "built", path.basename(entry, ".ts")),
  });
  expect(built.logs).toEqual([]);
  return built.outputs[0]?.path ?? "";
};

/** Runs a Worker of Cloudflare and gives what it printed. */
const inWorker = async (entry: string, input: Uint8Array) => {
  const worker = await bundle(entry, "browser");
  const folder = path.dirname(worker);
  fs.copyFileSync(WASM, path.join(folder, "office.wasm"));
  fs.writeFileSync(path.join(folder, "input.bin"), input);
  fs.writeFileSync(
    path.join(folder, "config.capnp"),
    `using Workerd = import "/workerd/workerd.capnp";
const config :Workerd.Config = (
  services = [(name = "main", worker = (
    modules = [
      (name = "worker.js", esModule = embed "${path.basename(worker)}"),
      (name = "office-blood/office.wasm", wasm = embed "office.wasm"),
      (name = "./input.bin", data = embed "input.bin"),
    ],
    compatibilityDate = "2026-12-01",
  ))],
);
`,
  );
  return inProject(
    path.join(ROOT, "node_modules/.bin/workerd"),
    "test",
    path.join(folder, "config.capnp"),
  );
};

test("a deck and a workbook are the ones of a program in Blood", () => {
  expect(expected["new deck"]).toBe(NEW_DECK_SHA);
  expect(expected["new workbook"]).toBe(NEW_WORKBOOK_SHA);
});

test("the native program answers each call with the same bytes", async () => {
  const folder = path.join(project, "native");
  fs.mkdirSync(folder);
  const jobs = asked.map(({ request, files }, i) => ({
    request,
    files: files.map((bytes, n) => {
      const file = path.join(folder, `in-${String(i)}-${String(n)}`);
      fs.writeFileSync(file, bytes);
      return file;
    }),
  }));
  const list = path.join(folder, "jobs.json");
  fs.writeFileSync(list, JSON.stringify(jobs));
  const { code, err } = await run("call", folder, list);
  expect([code, err]).toEqual([0, ""]);
  expect(asked.length).toBeGreaterThan(15);
  for (const [i, { reply }] of asked.entries()) {
    const at = path.join(folder, String(i));
    expect(fs.readFileSync(`${at}.json`, "utf8")).toBe(reply.text);
    expect(fs.readFileSync(at).equals(reply.bytes)).toBe(true);
  }
});

test("Bun", async () => {
  expect(answersOf(await inProject(process.execPath, "node.ts"))).toEqual(
    expected,
  );
});

test("Node", async () => {
  const file = await bundle("node.ts", "node");
  // The package looks for its module beside its code, so the bundle has to find it there too.
  fs.copyFileSync(WASM, path.join(path.dirname(file), "office.wasm"));
  expect(answersOf(await inProject("node", file))).toEqual(expected);
}, 30_000);

test.skipIf(!HAS_CHROME)("the main thread of Chrome", async () => {
  expect(answersOf(await inChrome("browser.ts"))).toEqual(expected);
});

test("a Worker of Cloudflare", async () => {
  const out = await inWorker("worker.ts", new Uint8Array());
  expect(answersOf(/^answer (.*)$/m.exec(out)?.[1])).toEqual(expected);
});

/** Opens a page with this program, and gives the `answer` that it leaves in `globalThis`. */
const inChrome = async (entry: string) => {
  const page = await bundle(entry, "browser");
  using server = Bun.serve({
    hostname: "127.0.0.1",
    port: 0,
    routes: {
      "/": new Response(
        '<!doctype html><script type="module" src="/page.js"></script>',
        { headers: { "content-type": "text/html" } },
      ),
      "/page.js": () => new Response(Bun.file(page)),
      "/office.wasm": () => new Response(Bun.file(WASM)),
    },
  });
  await using view = new Bun.WebView({
    backend: { type: "chrome", url: false },
  });
  await view.navigate(server.url.href);
  // The page counts as loaded while its program still waits for the module. Without the `await`, the page would close first.
  return await view.evaluate<string>(
    `new Promise((done) => { const look = () => "answer" in globalThis ? done(globalThis.answer) : setTimeout(look, 10); look(); })`,
  );
};

// ---- The README

const README = fs.readFileSync(path.join(PACKAGE, "README.md"), "utf8");
const EXAMPLES = [...README.matchAll(/```ts\n(.*?)```/gs)].map(
  ([, code = ""], i) => ({ name: `readme-${String(i)}.ts`, code }),
);
const [offer, report, joined, orders, refused, browser, worker] = EXAMPLES;

test("every example of the README has the right types", async () => {
  expect(EXAMPLES).toHaveLength(7);
  for (const { name, code } of EXAMPLES)
    fs.writeFileSync(path.join(project, name), code);
  fs.writeFileSync(
    path.join(project, "tsconfig.json"),
    JSON.stringify({
      compilerOptions: {
        strict: true,
        exactOptionalPropertyTypes: true,
        noEmit: true,
        target: "ESNext",
        module: "ESNext",
        moduleResolution: "bundler",
        lib: ["ESNext", "DOM", "DOM.Iterable"],
        types: ["node"],
        skipLibCheck: true,
      },
      files: EXAMPLES.map(({ name }) => name),
    }),
  );
  await inProject(
    process.execPath,
    path.join(ROOT, "node_modules/.bin/effect-tsgo"),
    "tsc",
    "-p",
    ".",
  );
});

/** Runs an example in a folder of its own that has these files. */
const example = async (
  it: { readonly name: string; readonly code: string } | undefined,
  files: Readonly<Record<string, Uint8Array>>,
) => {
  if (it === undefined) throw new Error("The README lost an example.");
  const folder = path.join(project, `run-${it.name}`);
  fs.mkdirSync(folder, { recursive: true });
  for (const [name, bytes] of Object.entries(files))
    fs.writeFileSync(path.join(folder, name), bytes);
  fs.writeFileSync(path.join(folder, it.name), it.code);
  const child = Bun.spawn([process.execPath, it.name], {
    cwd: folder,
    stdout: "pipe",
    stderr: "pipe",
  });
  const out =
    (await new Response(child.stdout).text()) +
    (await new Response(child.stderr).text());
  expect([await child.exited, out]).toEqual([0, out]);
  return {
    out,
    read: (name: string) => fs.readFileSync(path.join(folder, name)),
  };
};
const office = <A, E>(
  use: (office: Office["Service"]) => Effect.Effect<A, E>,
) =>
  Effect.runPromise(
    Effect.provide(
      Office.use(use),
      Office.layer({ module: fs.readFileSync(WASM) }),
    ),
  );
const deckWith = async (title: string) =>
  (
    await office((it) =>
      it.makeDeck(
        LOOK,
        [
          ...NEW_DECK,
          {
            type: "setText",
            shape: { slide: { number: 1 }, name: "Title" },
            text: title,
          },
        ],
        { pictures: { mark: PIXEL } },
      ),
    )
  ).file;

test("the README fills in a template", async () => {
  const { read } = await example(offer, {
    "offer.pptx": await deckWith("For {{customer}}"),
  });
  const deck = await office((it) => it.readDeck(read("offer for Blåbær.pptx")));
  expect(JSON.stringify(deck)).toContain('"For Blåbær & Co"');
});

test("the README changes a deck", async () => {
  const { read } = await example(report, {
    "report.pptx": await deckWith("Sales"),
    "logo.png": PIXEL,
  });
  const { slides } = await office((it) => it.readDeck(read("report 2.pptx")));
  expect(slides).toHaveLength(3);
  expect(JSON.stringify(slides[0])).toContain('"Sales, in short"');
  expect(slides[1]?.shapes.map(({ name }) => name).slice(-2)).toEqual([
    "Sales",
    "Logo",
  ]);
  expect(JSON.stringify(slides[1]?.notes)).toContain("Start with the north.");
});

test("the README takes a slide from another deck", async () => {
  const { read, out } = await example(joined, {
    "report.pptx": await deckWith("Sales"),
    "offer.pptx": await deckWith("For you"),
  });
  const { slides } = await office((it) =>
    it.readDeck(read("report with offer.pptx")),
  );
  expect(slides).toHaveLength(3);
  expect(JSON.stringify(slides[0])).toContain('"For you"');
  expect(JSON.stringify(slides[1])).toContain('"Sales"');
  expect(out).toContain("section");
});

test("the README writes a workbook, and says why another change is refused", async () => {
  const written = await example(orders, {});
  const file = written.read("orders.xlsx");
  expect(written.out).toContain("99.5");
  const cells = await office((it) => it.readCells(file, "Orders"));
  expect(cells.map(({ cell }) => cell)).toEqual([
    "A1",
    "B1",
    "A2",
    "B2",
    "A3",
    "B3",
  ]);
  const { out } = await example(refused, { "orders.xlsx": file });
  expect(out).toMatch(/^BAD_FORMULA at Orders!C2, change 1: .{20,}\n$/);
});

test.skipIf(!HAS_CHROME)("the README reads a deck in a page", async () => {
  fs.writeFileSync(path.join(project, "example.ts"), browser?.code ?? "");
  fs.writeFileSync(
    path.join(project, "page.ts"),
    `import { read } from "./example.ts";
globalThis.answer = read(new File([Uint8Array.from(atob("${Buffer.from(await deckWith("In a page")).toString("base64")}"), (c) => c.charCodeAt(0))], "a.pptx")).then(JSON.stringify, String);`,
  );
  expect(await inChrome("page.ts")).toContain('"In a page"');
});

test("the README answers a request in a Worker", async () => {
  fs.writeFileSync(path.join(project, "example.ts"), worker?.code ?? "");
  fs.writeFileSync(
    path.join(project, "answers.ts"),
    `import input from "./input.bin";
import worker from "./example.ts";
const ask = async (body) => {
  const answer = await worker.fetch(new Request("http://localhost/", { method: "POST", body }));
  console.log("answer", answer.status, await answer.text());
};
export default { async test() { await ask(input); await ask("no file"); } };`,
  );
  const book = await office((it) =>
    it.writeWorkbook(NEW_WORKBOOK, { styles: STYLES }),
  );
  const out = await inWorker("answers.ts", book);
  expect(out).toMatch(/answer 200 \{"dateSystem":"from1900"/);
  expect(out).toMatch(/answer 422 \{"code":"NOT_A_WORKBOOK","message":"/);
});
