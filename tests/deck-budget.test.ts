/**
 * One file of the package for decks, `part_xml.blood`, walks through XML, copies from it and puts new XML together, and takes what that
 * costs from the budget of the call. The others go through its functions, so none of them can forget it. These tests read the code of the
 * others and find what does it alone. Each rule also gets a line that breaks it, put into a file that is there, and has to find that line.
 */
import { expect, test } from "bun:test";
import { SOURCES } from "./decks/sources.ts";

const HOME = "packages/pptx/src/part_xml.blood";
const FILES = SOURCES.filter(({ name }) => name.includes("/pptx/"));
type Source = (typeof FILES)[number];

/** What a match is called in `except`: the file, and the word that the rule caught. */
type Rule = {
  readonly says: string;
  readonly find: (source: Source) => ReadonlyArray<string>;
  /** Lines that break the rule. */
  readonly planted: ReadonlyArray<string>;
  /** What the rule finds although it is right, with the reason. */
  readonly except?: Readonly<Record<string, string>>;
};

const all =
  (pattern: RegExp) =>
  ({ text }: Source) =>
    [...text.matchAll(pattern)].map(([found, word]) => (word ?? found).trim());

/** The text literals of a file. What stands in `${...}` in one is left out. */
const literals = ({ text }: Source) =>
  [...text.matchAll(/"((?:[^"\\\n]|\\.)*)"/g)].map(([, inside = ""]) => inside);

/** These settle the budget that they get, or end with one of the others that does. */
const SETTLING = [
  "settle",
  "changed_part",
  "finish_work",
  "keep_main",
  "enter",
  "enter_all",
  "put_transition",
  "write_notes",
  "fill_notes",
  "add_slide_parts",
  "read_slide",
];
const SETTLES = new RegExp(`\\b(?:${SETTLING.join("|")})\\(`);

const RULES: Readonly<Record<string, Rule>> = {
  "a tree or its changes": {
    says: "Read a part with `xml_of`, and change it with `Changes`.",
    find: all(/\bopc\.(?:Tree|Cuts|Elements|push_text)\b/g),
    planted: [
      "let t = checked(try opc.Tree.read(name, xml, d.spaces, d.limits.package))?",
      "let cuts = opc.Cuts.new()",
      "opc.push_text(mut out, value)",
    ],
  },
  "the XML of a part": {
    says: "Copy from a part with `Draft.paste`, and look for words with `part_says`.",
    find: all(/\.(?:into_xml|xml)\(\)|\bchange\.xml\(|\bopen\.lookup\(/g),
    planted: [
      "let xml = w.t.t.xml()",
      "let xml = checked(try d.change.xml(name))?",
      "let xml = d.open.lookup(part) ?? []",
    ],
    except: {
      "change.blood: open.lookup(": "It takes only the length.",
      "finish.blood: open.lookup(": "Each part goes into the file once.",
      "take.blood: open.lookup(":
        "A part of another deck goes once into this one, and `walk` has charged for it.",
      "notes.blood: open.lookup(":
        "A copy of a slide copies each part that is the slide's alone once.",
    },
  },
  "a buffer": {
    says: "Put new XML together in a `Draft`.",
    find: all(/\bstd\.bytes\.Bytes\b/g),
    planted: ["let out = std.bytes.Bytes.new()"],
    except: {
      "slide.blood: std.bytes.Bytes":
        "`Text.words` gives back what the caller has in its hands already.",
    },
  },
  "a text that grows": {
    says: "Put new XML together in a `Draft`, and repeat attributes with `PartXml.attributes_again`.",
    find: ({ text }) =>
      [...text.matchAll(/\blet (\w+)(?:: str)? = "/g)]
        .map(([, name = ""]) => name)
        .filter((name) => new RegExp(`\\b${name}\\.push\\(`).test(text)),
    planted: [
      'let copied = ""\n    for e in runs { copied.push(t.text(e)) }',
      'let copied: str = "<x>"\n    while true { copied.push(value) }',
    ],
    except: {
      "blank.blood: layouts": "A new deck, from what the caller gave.",
      "blank.blood: palette": "A new deck, from what the caller gave.",
      "blank.blood: lines": "A new deck, from what the caller gave.",
      "blank.blood: places": "A new deck, from what the caller gave.",
      "blank.blood: looks": "A new deck, from what the caller gave.",
      "edit.blood: text":
        "The words of one paragraph, each of which `PartXml.text` has charged.",
      "new_shape.blood: extensions": "Two at most, from what the caller gave.",
      "new_shape.blood: xml": "The tags that the caller gave.",
      "paragraph.blood: inside": "One for each field of a `Look`.",
      "paragraph.blood: values": "One for each field of a `Look`.",
      "table.blood: values": "The margins that the caller gave for a cell.",
    },
  },
  "the inside of a budget, a part or a draft": {
    says: "Use the functions of `part_xml.blood`, which charge for it.",
    find: all(
      /\.(?:steps|ended|bytes|part)\.(?:get|set)\(|\.cuts\.cuts\b|\.t\.t\b|(?<!-> |struct )\b(?:Budget|PartXml|Steps|Draft|Changes|Pen|Excerpt) \{/g,
    ),
    planted: [
      "b.steps.set(1000)",
      "b.bytes.set(d.limits.repeated)",
      "w.cuts.cuts.replace(from, to, new)",
      "let kids = w.t.t.children(e)",
      "let b = Budget { ..old }",
      "let pen = Pen { at: .None, ..pen }",
    ],
  },
  "a prefix that the file may not have": {
    says: "Take prefixes from `PartXml.pen`, because a file can give `a`, `p` and `r` any meaning.",
    find: (source) =>
      literals(source).flatMap((text) =>
        [...text.matchAll(/(?:<\/?|[ >])(?!xmlns:)([a-z]\w*):[a-zA-Z]+/g)].map(
          ([, prefix = ""]) => prefix,
        ),
      ),
    planted: [
      'x.put(b, "<a:br/>")',
      'x.put(b, "</p:sldIdLst>")',
      'x.put(b, " r:id=\\"$id\\"")',
      'x.put(b, "<${p}sldId r:id=\\"$id\\"/>")',
    ],
    except: Object.fromEntries([
      ...["a", "p", "r", "cp", "dc", "dcterms", "xsi"].map(
        (prefix) => [`blank.blood: ${prefix}`, "Whole new parts."] as const,
      ),
      ...["a", "p"].map(
        (prefix) => [`notes.blood: ${prefix}`, "Whole new parts."] as const,
      ),
      ...["a", "p"].map(
        (prefix) => [`new_slide.blood: ${prefix}`, "A new slide."] as const,
      ),
      ...["a", "c", "r"].map(
        (prefix) =>
          [
            `new_chart.blood: ${prefix}`,
            "The whole part of a new chart.",
          ] as const,
      ),
      ["workbook.blood: r", "The first part of a new workbook."],
      ["new_shape.blood: p", "The part for tags, which is new."],
      ["picture.blood: asvg", "Its element declares it."],
      ["take.blood: a", "The whole part for styles of tables."],
      ["transition.blood: mc", "Its element declares it."],
      ["transition.blood: p14", "Its element declares it."],
      ["transition.blood: p159", "The element around it declares it."],
    ]),
  },
  "a budget that nobody settles": {
    says: "End with `settle` or with a function that does, because nothing of a call that has used up its budget may leave it.",
    find: ({ text }) =>
      text.split(/^(?=(?:pub |priv )?fn )/m).flatMap((part) => {
        const [, name = ""] = /fn ([\w.]+)/.exec(part) ?? [];
        return part.includes("new_budget(") && !SETTLES.test(part)
          ? [name]
          : [];
      }),
    planted: [
      "}\n\npub fn Deck.count(d: Deck) -> u64 {\n    let b = new_budget(d.limits)\n    count_in(d, b)",
    ],
  },
};

const found = (rule: Rule, source: Source) => {
  const file = source.name.replace(/.*\//, "");
  return rule
    .find(source)
    .map((word) => `${file}: ${word}`)
    .filter((name) => rule.except?.[name] === undefined);
};

test("what counts as settling a budget does so, or ends with a function that does", () => {
  const all = FILES.map(({ text }) => text).join("\n");
  for (const name of SETTLING.slice(1)) {
    const body = new RegExp(`^priv fn ${name}\\([^]*?\\n\\}`, "m").exec(
      all,
    )?.[0];
    expect(body?.replace(`fn ${name}(`, ""), name).toMatch(SETTLES);
  }
});

for (const [name, rule] of Object.entries(RULES)) {
  const others = FILES.filter((source) => source.name !== HOME);

  test(`no other file has ${name}`, () => {
    expect(others.length).toBeGreaterThan(15);
    expect(
      others.flatMap((source) => found(rule, source)),
      rule.says,
    ).toEqual([]);
  });

  test(`each line with ${name} is found wherever it stands`, () => {
    for (const source of others) {
      // The planted line comes into the last function.
      const at = source.text.lastIndexOf("}");
      if (at < 0) continue;
      const missed = rule.planted.filter((line) => {
        const text = `${source.text.slice(0, at)}\n    ${line}\n}\n`;
        const before = rule.find(source).length;
        return rule.find({ ...source, text }).length === before;
      });
      expect(missed, source.name).toEqual([]);
    }
  });

  test(`what is right although it has ${name} is still there`, () => {
    const there = new Set(
      others.flatMap((source) =>
        rule
          .find(source)
          .map((word) => `${source.name.replace(/.*\//, "")}: ${word}`),
      ),
    );
    expect(
      Object.keys(rule.except ?? {}).filter((known) => !there.has(known)),
    ).toEqual([]);
  });
}
