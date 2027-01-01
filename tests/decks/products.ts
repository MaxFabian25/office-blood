/**
 * Decks in which one thing is there very often, and another one is very long or there very often too. A reader that does
 * work for each pair of them, or keeps bytes for it, needs hours or gigabytes for a file of a few kilobytes. The tests
 * make every pair, so nobody has to think of the bad ones.
 */
import type { Part } from "../zip.ts";
import { letters, workbook } from "./workbook.ts";

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const TYPE = "application/vnd.openxmlformats-officedocument";
const NAMES = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${OFFICE}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"`;

/** How often each thing is there when it is the one that repeats. */
export const REPEATED = {
  slides: 1500,
  layouts: 1500,
  places: 40_000,
  shapes: 40_000,
  paragraphs: 60_000,
  runs: 60_000,
  "linked shapes": 40_000,
  "chart frames": 20_000,
  "chart points": 30_000,
  "chart series": 5000,
  cells: 60_000,
  pictures: 40_000,
  "second forms": 20_000,
  members: 60_000,
  "slides in a show": 60_000,
  relations: 20_000,
  declarations: 240,
  groups: 200,
  "runs with an action": 60_000,
  "paragraphs in a form": 60_000,
  "other forms": 60_000,
  "relations of the file": 20_000,
  "words in a run": 9000,
  "fills of a picture": 60_000,
  "paragraphs with a prefix": 60_000,
  // These stand inside each other, and the used IDs stand in the innermost.
  "nested forms": 100,
  "nested links": 200,
  "nested extensions": 200,
  "nested pictures": 100,
  "nested looks": 80,
  "used IDs": 60_000,
  // Words that a file writes once can count for each of these.
  parts: 20_000,
  "parts of a slide": 15_000,
  "links of a slide": 12_000,
  "parts with relations": 3000,
  sections: 60_000,
  "slides listed again": 40_000,
  "zooms on a section": 60_000,
} as const;
export type Repeated = keyof typeof REPEATED;

/** What the package takes as the name of a part. */
const NAME = 1024;

/** How long each value is when it is the long one. Names of parts have less room. */
export const LONG = {
  "layout name": 1_000_000,
  "place name": 1_000_000,
  "shape name": 1_000_000,
  description: 1_000_000,
  "address of a link": 1_000_000,
  "action of a link": 1_000_000,
  font: 1_000_000,
  words: 1_000_000,
  "look of a paragraph": 1_000_000,
  "look of a run": 1_000_000,
  "look inside all looks": 1_000_000,
  // Every new element of its kind repeats these.
  "tag of a paragraph": 1_000_000,
  "tag of a run": 1_000_000,
  // The names of all open elements together may have 1 MB, and four of them carry it.
  prefix: 200_000,
  "prefix around a section": 1_000_000,
  category: 1_000_000,
  "series name": 1_000_000,
  // No honest one has more than 255 bytes, and a longer one is refused.
  "ID of a relation": 255 - "link".length,
  "kind of a relation": 255 - `${OFFICE}/x`.length,
  "type of a part": 255 - "a/b".length,
  "ID of a section": 1_000_000,
  // Each short target in such a folder leads to a long name.
  "folder of a part": NAME - "ppt/f/_rels/p.xml.rels".length,
  // The list of relations beside a part has a longer name than the part.
  "name of a layout part": NAME - "ppt/slideLayouts/_rels/l.xml.rels".length,
  "name of a chart part": NAME - "ppt/charts/_rels/c.xml.rels".length,
  "name of a slide part": NAME - "ppt/slides/_rels/s3.xml.rels".length,
  "name of a picture": NAME - "ppt/media/i.png".length,
  comment: 1_000_000,
} as const;
/** The names that the relations of one part lead to together. With more, the deck is refused for its long folder. */
const NAMES_OF_LIST = 10_000_000;
export type Long = keyof typeof LONG;

/** Words that are too long, in a deck with many of what they count for. Each one ends with a refusal, or nobody reads it. */
export const TOO_LONG = [
  "type of a part",
  "kind of a relation",
  "ID of a relation",
  "ID of a section",
  "name of a slide part",
  "folder of a part",
] as const satisfies ReadonlyArray<Long>;

/** The slide that stands in the list again and again. It has no chart, because reading that each time would be refused at once. */
const AGAIN = 3;

const times = (n: number, make: (i: number) => string) =>
  Array.from({ length: n }, (_, i) => make(i)).join("");

/**
 * A deck where each of `many` is repeated and `long` is long, and everything else is there once or twice and short.
 * With a `share` of 0.5, a thing is there half as often. A `length` makes the long value longer or shorter.
 */
export function deck(
  many: ReadonlyArray<Repeated>,
  long: Long | undefined,
  share = 1,
  length?: number,
): ReadonlyArray<Part> {
  const n = (what: Repeated, usual: number) =>
    many.includes(what) ? Math.ceil(REPEATED[what] * share) : usual;
  const s = (what: Long, usual: string) =>
    long === what ? usual + "x".repeat(length ?? LONG[what]) : usual;
  const parts: Array<Part> = [];
  const types: Array<string> = [];
  const add = (name: string, type: string, data: Part["data"]) => {
    parts.push({ name, data });
    types.push(
      `<Override PartName="/${name}" ContentType="${type.includes("/") ? type : `${TYPE}.${type}+xml`}"/>`,
    );
  };
  const relate = (
    source: string,
    list: ReadonlyArray<readonly [id: string, kind: string, target: string]>,
  ) => {
    const at = source.lastIndexOf("/") + 1;
    parts.push({
      name: `${source.slice(0, at)}_rels/${source.slice(at)}.rels`,
      data: `<Relationships xmlns="${PACKAGE}/relationships">${list.map(([id, kind, target]) => `<Relationship Id="${id}" Type="${kind.includes(":") ? kind : `${OFFICE}/${kind}`}" Target="${target}"${target.startsWith("https:") ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`,
    });
  };

  const slideName = (i: number) =>
    `ppt/slides/${i === 0 ? s("name of a slide part", "s") : i === AGAIN ? s("name of a slide part", `s${String(i)}`) : `s${String(i)}`}.xml`;
  const layoutName = (i: number) =>
    `ppt/slideLayouts/${i === 0 ? s("name of a layout part", "l") : `l${String(i)}`}.xml`;
  const imageName = `ppt/media/${s("name of a picture", "i")}.png`;
  const folder = `ppt/${s("folder of a part", "f")}`;
  const kind = s("kind of a relation", `${OFFICE}/x`);
  /** What stands in the file many times, so not the word that is far too long. */
  const usual = kind.length > 1000 ? `${OFFICE}/x` : kind;
  const link = s("ID of a relation", "link");
  const listed = `s${String(AGAIN)}`;
  /** The relation of the slide that the list names again and again. */
  const again = link.length > 1000 ? listed : s("ID of a relation", listed);
  const section = s("ID of a section", "{i}");
  const chartName = `ppt/charts/${s("name of a chart part", "c")}.xml`;
  const declared = times(
    n("declarations", 0),
    (i) => ` xmlns:n${String(i)}="n${String(i)}"`,
  );
  const used = times(n("used IDs", 0), () => '<a:u r:embed="image"/>');
  /** `inside` in as many elements as `what` says, each in the one before. */
  const nested = (
    what: Repeated,
    open: string,
    inside: string,
    close: string,
  ) => open.repeat(n(what, 1)) + inside + close.repeat(n(what, 1));
  const comment = `<!--${s("comment", "")}-->`;

  const about = (i: number) =>
    `<p:cNvPr id="${String(i + 2)}" name="${s("shape name", "S")}" descr="${s("description", "d")}"/>`;
  /** The prefix of the first text, which is `a` unless it is the long value. */
  const q = s("prefix", "a");
  const spaces = (what: Long) => " ".repeat(s(what, "").length);
  const run = (text: string) =>
    `<${q}:r${spaces("tag of a run")}><${q}:rPr lang="en-GB" b="1"><a:latin typeface="${s("font", "F")}"/><a:hlinkClick r:id="${link}" action="${s("action of a link", "")}"/>${long === "look of a run" ? `<a:extLst><a:ext uri="${s("look of a run", "u")}"/></a:extLst>` : ""}</${q}:rPr><${q}:t>${text}</${q}:t></${q}:r>`;
  const paragraph = (inside: string) =>
    `<${q}:p${spaces("tag of a paragraph")}><a:pPr algn="ctr">${long === "look of a paragraph" ? `<a:buChar char="${s("look of a paragraph", "-")}"/>` : ""}</a:pPr>${inside}</${q}:p>`;
  // A long value stands once, and a repeated thing is short, unless both are asked for in one place.
  const first = paragraph(
    run(
      `{{x}}${" {{x}}".repeat(n("words in a run", 1) - 1)}${s("words", "w")}`,
    ) +
      times(
        n("runs", 1),
        () => "<a:r><a:t>{{x</a:t></a:r><a:r><a:t>}}</a:t></a:r>",
      ) +
      times(
        n("runs with an action", 1),
        () =>
          '<a:r><a:rPr><a:hlinkClick r:id="l2" action="a"/></a:rPr><a:t>a</a:t></a:r>',
      ) +
      (many.includes("runs")
        ? times(
            REPEATED.runs / 4,
            () =>
              `<a:r><a:rPr><a:hlinkClick r:id="${link.length > 1000 ? "l2" : link}"/></a:rPr><a:t>a</a:t></a:r>`,
          )
        : ""),
  );
  const text = (paragraphs: string) =>
    `<p:txBody><a:bodyPr/>${paragraphs}</p:txBody>`;
  const shape = (i: number, body: string, mark = "") =>
    `<p:sp${i === 0 && q !== "a" ? ` xmlns:${q}="http://schemas.openxmlformats.org/drawingml/2006/main"` : ""}><p:nvSpPr>${i === 0 ? about(i) : `<p:cNvPr id="${String(i + 2)}" name="n"/>`}<p:cNvSpPr/><p:nvPr>${mark}</p:nvPr></p:nvSpPr><p:spPr/>${body}</p:sp>`;
  const frame = (inside: string) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="F"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></p:xfrm><a:graphic><a:graphicData uri="u">${inside}</a:graphicData></a:graphic></p:graphicFrame>`;
  const pictureOf = (fill: string) =>
    `<p:pic><p:nvPicPr><p:cNvPr id="8" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>${fill}<p:spPr/></p:pic>`;
  const picture = pictureOf(
    '<p:blipFill><a:blip r:embed="image"/></p:blipFill>',
  );
  const shapes = [
    shape(
      0,
      text(
        first +
          times(
            n("paragraphs", 1),
            () => "<a:p><a:r><a:t>{{x}}</a:t></a:r></a:p>",
          ) +
          times(
            n("paragraphs with a prefix", 1),
            () => '<a:p xmlns:y="y"><a:r><a:t>{{x}}</a:t></a:r></a:p>',
          ),
      ),
      '<p:ph type="body" idx="1"/>',
    ),
    times(n("shapes", 1), (i) =>
      shape(i + 1, "", `<p:ph idx="${String(i + 5)}"/>`),
    ),
    times(
      n("linked shapes", 1),
      () =>
        `<p:sp><p:nvSpPr><p:cNvPr id="4" name="L"><a:hlinkClick r:id="next"/></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>`,
    ),
    times(n("chart frames", 1), () => frame('<c:chart r:id="chart"/>')),
    frame('<c:chart r:id="own"/>'),
    frame(
      `<a:tbl><a:tblGrid/><a:tr h="1">${times(n("cells", 1), () => `<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>{{x}}</a:t></a:r></a:p></a:txBody></a:tc>`)}</a:tr></a:tbl>`,
    ),
    pictureOf(
      nested(
        "nested pictures",
        '<p:blipFill><a:blip r:embed="image">',
        used,
        "</a:blip></p:blipFill>",
      ),
    ),
    times(n("pictures", 1), () => picture),
    pictureOf(
      times(
        n("fills of a picture", 1),
        () => '<p:blipFill><a:blip r:embed="image"/></p:blipFill>',
      ),
    ),
    shape(
      9,
      text(
        nested(
          "nested looks",
          "<a:p><a:r><a:rPr>",
          `<a:extLst><a:ext uri="${s("look inside all looks", "u")}"/></a:extLst>`,
          "</a:rPr><a:t>{{x}}</a:t></a:r></a:p>",
        ),
      ),
    ),
    `<p:sp><p:nvSpPr><p:cNvPr id="5" name="N">${nested("nested links", '<a:hlinkClick r:id="next">', used, "</a:hlinkClick>")}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>`,
    // The others stand beside the outermost one.
    `<mc:AlternateContent><mc:Choice Requires="q">${nested(
      "nested forms",
      '<mc:AlternateContent><mc:Choice Requires="q">',
      shape(
        8,
        text(
          times(
            n("paragraphs in a form", 1),
            () => "<a:p><a:r><a:t>{{x}}</a:t></a:r></a:p>",
          ) + used,
        ),
      ),
      "</mc:Choice></mc:AlternateContent>",
    )}</mc:Choice>${times(n("other forms", 1), () => '<mc:Choice Requires="q"><a:u r:embed="image"/></mc:Choice>')}<mc:Fallback>${picture}</mc:Fallback></mc:AlternateContent>`,
    times(
      n("second forms", 1),
      () =>
        `<mc:AlternateContent><mc:Choice Requires="p14">${shape(7, text("<a:p><a:r><a:t>{{x}}</a:t></a:r></a:p>"))}</mc:Choice><mc:Fallback>${picture}</mc:Fallback></mc:AlternateContent>`,
    ),
    `<p:zooms xmlns:pz="z">${times(n("zooms on a section", 1), () => `<pz:sectionZmObj sectionId="${section.length > 1000 ? "{j}" : section}"/>`)}<pz:sectionZmObj sectionId="${section}"/></p:zooms>`,
    "<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/>".repeat(n("groups", 1)) +
      shape(6, "") +
      "</p:grpSp>".repeat(n("groups", 1)),
  ].join("");
  const head = "<p:nvGrpSpPr/><p:grpSpPr/>";

  const extensions = `<p:extLst>${nested("nested extensions", '<p:ext uri="u">', used, "</p:ext>")}<p:ext uri="c"><a:u r:id="comment"/></p:ext></p:extLst>`;

  const slides = Math.max(n("slides", 4), 4);
  const layouts = n("layouts", 2);
  /** Relations to parts beside the slides, which nobody but the first slide has. */
  const own = (count: number, name: (k: number) => string) =>
    Array.from(
      { length: count },
      (_, k) => [name(k), usual, `/ppt/b/${name(k)}`] as const,
    );
  const image = Buffer.from("iVBORw0KGgo=", "base64").toString("latin1");
  for (let i = 0; i < slides; i++) {
    add(
      slideName(i),
      "presentationml.slide",
      `<p:sld ${NAMES}${i === 0 ? declared : ""}>${i === 0 ? comment : ""}<p:cSld><p:spTree>${head}${i === 0 ? shapes : frame('<c:chart r:id="chart"/>')}</p:spTree></p:cSld>${i === 0 ? extensions : ""}</p:sld>`,
    );
    relate(slideName(i), [
      ["layout", "slideLayout", `/${layoutName(0)}`],
      // Not every slide has the chart, because sharing it that often is refused at once.
      ...(i < 3 ? ([["chart", "chart", `/${chartName}`]] as const) : []),
      [
        "next",
        "slide",
        `/${slideName(long === "name of a slide part" ? 0 : (i + 1) % slides)}`,
      ],
      ...(i === 0
        ? ([
            [link, "hyperlink", s("address of a link", "https://example.com/")],
            ["l2", "hyperlink", s("address of a link", "https://example.com/")],
            ["image", "image", `/${imageName}`],
            ["comment", "comments", "/ppt/comments/c.xml"],
            ["own", "chart", "/ppt/charts/own.xml"],
            ["part", kind, `/${folder}/p.xml`],
            ...own(n("parts of a slide", 0), (k) => `o${String(k)}.b`),
            ...own(n("parts with relations", 1), (k) => `w${String(k)}.b`),
          ] as const)
        : []),
      ...(i === 0 || i === AGAIN
        ? [
            ...Array.from(
              { length: n("relations", 0) },
              (_, k) => [`k${String(k)}`, "slide", `/${slideName(1)}`] as const,
            ),
            // Each address has room for 400 letters, as those of some programs do.
            ...Array.from(
              { length: n("links of a slide", 0) },
              (_, k) =>
                [
                  `h${String(k)}`,
                  "hyperlink",
                  `https://example.com/${"b".repeat(400)}${String(k)}`,
                ] as const,
            ),
          ]
        : []),
    ]);
  }
  // These have the type that the list gives to every `b`.
  const plain = (name: string) =>
    parts.push({ name: `ppt/b/${name}`, data: "" });
  for (let i = 0; i < n("parts", 1); i++) plain(`n${String(i)}.b`);
  for (let i = 0; i < n("parts of a slide", 0); i++) plain(`o${String(i)}.b`);
  for (let i = 0; i < n("parts with relations", 1); i++) {
    plain(`w${String(i)}.b`);
    relate(`ppt/b/w${String(i)}.b`, [["i", usual, "/ppt/b/n0.b"]]);
  }
  // In the long folder, one short word leads to a long name each time.
  add(`${folder}/p.xml`, "x", "<x/>");
  relate(
    `${folder}/p.xml`,
    Array.from(
      {
        length: Math.min(
          n("relations", 200),
          Math.floor(NAMES_OF_LIST / folder.length),
        ),
      },
      (_, k) => [`p${String(k)}`, usual, "p.xml"] as const,
    ),
  );
  for (let i = 0; i < layouts; i++) {
    add(
      layoutName(i),
      "presentationml.slideLayout",
      `<p:sldLayout ${NAMES}><p:cSld name="${i === 0 ? s("layout name", "L") : "M"}"><p:spTree>${head}${times(i === 0 ? n("places", 2) : 1, (k) => `<p:sp><p:nvSpPr><p:cNvPr id="${String(k + 2)}" name="${i + k === 0 ? s("place name", "P") : "Q"}"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="${String(k + 1)}"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>`)}</p:spTree></p:cSld></p:sldLayout>`,
    );
    relate(layoutName(i), [["m", "slideMaster", "/ppt/slideMasters/m.xml"]]);
  }
  const cached = (kind: string, values: string, cells = "A!A1") =>
    `<c:${kind}Ref><c:f>${cells}</c:f><c:${kind}Cache>${values}</c:${kind}Cache></c:${kind}Ref>`;
  const points = n("chart points", 2);
  add(
    chartName,
    "drawingml.chart",
    `<c:chartSpace ${NAMES}><c:chart><c:plotArea><c:barChart>${times(n("chart series", 2), (i) => `<c:ser><c:order val="${String(i)}"/><c:tx>${cached("str", `<c:pt idx="0"><c:v>${i === 0 ? s("series name", "S") : "T"}</c:v></c:pt>`)}</c:tx>${i === 0 ? `<c:cat>${cached("str", `<c:ptCount val="${String(points)}"/><c:pt idx="0"><c:v>${s("category", "C")}</c:v></c:pt>`)}</c:cat>` : ""}<c:val>${cached("num", `<c:ptCount val="${String(i === 0 ? points : 1)}"/>${times(i === 0 ? points : 1, (k) => `<c:pt idx="${String(k)}"><c:v>1</c:v></c:pt>`)}`)}</c:val></c:ser>`)}</c:barChart></c:plotArea></c:chart></c:chartSpace>`,
  );
  // This one is the first slide's alone and has a workbook, so it can get other numbers. Its first series has all the points.
  const all = (column: number, i: number) =>
    `S1!$${letters(column)}$2:$${letters(column)}$${String(i === 0 ? points + 1 : 2)}`;
  const names = Array.from({ length: n("chart series", 2) }, (_, i) =>
    i === 0 ? s("series name", "S") : `T${String(i)}`,
  );
  add(
    "ppt/charts/own.xml",
    "drawingml.chart",
    `<c:chartSpace ${NAMES}><c:chart><c:plotArea><c:barChart>${names.map((name, i) => `<c:ser><c:idx val="${String(i)}"/><c:order val="${String(i)}"/><c:tx>${cached("str", `<c:pt idx="0"><c:v>${name}</c:v></c:pt>`, `S1!$${letters(i + 1)}$1`)}</c:tx><c:cat>${cached("str", `<c:ptCount val="${String(i === 0 ? points : 1)}"/><c:pt idx="0"><c:v>${i === 0 ? s("category", "C") : "C"}</c:v></c:pt>`, all(0, 0))}</c:cat><c:val>${cached("num", `<c:ptCount val="${String(i === 0 ? points : 1)}"/>${times(i === 0 ? points : 1, (k) => `<c:pt idx="${String(k)}"><c:v>1</c:v></c:pt>`)}`, all(i + 1, i))}</c:val></c:ser>`).join("")}</c:barChart></c:plotArea></c:chart><c:externalData r:id="book"/></c:chartSpace>`,
  );
  relate("ppt/charts/own.xml", [
    ["book", "package", "/ppt/embeddings/own.xlsx"],
  ]);
  add(
    "ppt/embeddings/own.xlsx",
    `${TYPE}.spreadsheetml.sheet`,
    workbook([
      [
        ["Name", "S"],
        ["C", 1],
      ],
    ]),
  );
  add(imageName, "image/png", image);
  add("ppt/comments/c.xml", "presentationml.comments", "<c/>");
  add("ppt/theme/t.xml", "theme", `<a:theme ${NAMES}/>`);
  add(
    "ppt/slideMasters/m.xml",
    "presentationml.slideMaster",
    `<p:sldMaster ${NAMES}><p:cSld><p:spTree>${head}</p:spTree></p:cSld><p:sldLayoutIdLst>${times(layouts, (i) => `<p:sldLayoutId r:id="l${String(i)}"/>`)}</p:sldLayoutIdLst></p:sldMaster>`,
  );
  relate("ppt/slideMasters/m.xml", [
    ["t", "theme", "/ppt/theme/t.xml"],
    ...Array.from(
      { length: layouts },
      (_, i) => [`l${String(i)}`, "slideLayout", `/${layoutName(i)}`] as const,
    ),
  ]);
  add(
    "ppt/p.xml",
    "presentationml.presentation.main",
    `<p:presentation ${NAMES}><p:sldMasterIdLst><p:sldMasterId r:id="m"/></p:sldMasterIdLst><p:sldIdLst>${times(slides, (i) => `<p:sldId id="${String(i + 256)}" r:id="s${String(i)}"/>`)}${times(n("slides listed again", 0), (i) => `<p:sldId id="${String(i + 100_000)}" r:id="${again}"/>`)}</p:sldIdLst><p:custShowLst><p:custShow name="C" id="0"><p:sldLst>${times(n("slides in a show", 1), () => '<p:sld r:id="s0"/>')}</p:sldLst></p:custShow></p:custShowLst><p:extLst><p:ext uri="u"><p14:sectionLst><p14:section name="A" id="${section}"><p14:sldIdLst${long === "prefix around a section" ? ` xmlns:${s("prefix around a section", "y")}="y"` : ""}>${times(slides, (i) => `<p14:sldId id="${String(i + 256)}"/>`)}${times(n("members", 0), () => '<p14:sldId id="256"/>')}</p14:sldIdLst></p14:section>${times(n("sections", 0), (i) => `<p14:section name="B" id="{${String(i)}}"/>`)}</p14:sectionLst></p:ext></p:extLst></p:presentation>`,
  );
  relate("ppt/p.xml", [
    ["m", "slideMaster", "/ppt/slideMasters/m.xml"],
    ...Array.from(
      { length: slides },
      (_, i) => [`s${String(i)}`, "slide", `/${slideName(i)}`] as const,
    ),
    ...(again === listed
      ? []
      : ([[again, "slide", `/${slideName(AGAIN)}`]] as const)),
  ]);
  return [
    {
      name: "[Content_Types].xml",
      data: `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="b" ContentType="${s("type of a part", "a/b")}"/>${types.join("")}</Types>`,
    },
    {
      name: "_rels/.rels",
      data: `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="p" Type="${OFFICE}/officeDocument" Target="/ppt/p.xml"/>${times(n("relations of the file", 0), (i) => `<Relationship Id="f${String(i)}" Type="${OFFICE}/x" Target="ppt/theme/t.xml"/>`)}</Relationships>`,
    },
    ...parts,
  ];
}
