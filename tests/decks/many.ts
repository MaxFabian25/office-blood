/**
 * Decks that have very many of one thing: each element of the model, first as it is and then with other values in every copy, and parts
 * that lead to each other in each way that the package follows.
 */
import { elementsOf, valuesOf } from "../model.ts";
import type { Spot } from "../model.ts";
import { writeZip } from "../zip.ts";
import { DECK, MEDIA, numbered } from "./model.ts";
import { letters, workbook } from "./workbook.ts";
import type { Rows } from "./workbook.ts";

export interface Many {
  readonly name: string;
  /** The deck with so many of it. */
  readonly make: (times: number) => Buffer;
  /** Whether a pull request leaves it to the daily run, because the same element is there with more values that differ. */
  readonly daily?: boolean;
  /** As many as the limits of the package leave room for, about. */
  readonly most: number;
  /** As many as leave room for what a change adds, too. Without it, `most` do. */
  readonly mostChanged?: number;
}

/** What a part of a deck may have by the limits, with some room for what a change adds. */
const ELEMENTS_OF_PART = 800_000;
const BYTES_OF_PART = 60_000_000;
const RELATIONS_OF_PART = 24_900;
const BYTES_OF_TYPES = 32_000_000;
/** A chart of the model has room for so many more points or series. */
const POINTS_OF_CHART = 30_000;
/** An archive of 1 MB has room for fewer parts, and one can have 65,534. */
const PARTS = 10_000;

const deck = (
  parts: Iterable<readonly [string, string]>,
  media: typeof MEDIA = MEDIA,
) =>
  writeZip([
    ...[...parts].map(([name, data]) => ({ name, data })),
    ...media.map(([name, data]) => ({ name, data })),
  ]);

const xmlOf = ({ part, from, to }: Spot) => (DECK[part] ?? "").slice(from, to);
const ALL = elementsOf(DECK);
/**
 * Those with `{n}` in them differ in each copy as they are. How many points a list of a chart has, and which each of them is, stays, because
 * the limit for a chart counts its series times its points. Its points have a list of their own below.
 */
const VALUES = valuesOf(DECK)
  .filter(
    (value) =>
      !/\{n\}|\+n\}/.test(xmlOf(value)) &&
      !/<c:(ptCount val|pt idx)="$/.test(
        xmlOf({ ...value, from: 0, to: value.from }),
      ),
  )
  .toSorted((a, b) => a.from - b.from);
const within = (inner: Spot, outer: Spot) =>
  inner.part === outer.part && inner.from >= outer.from && inner.to <= outer.to;

/**
 * The elements of the model without those that are like another one: in the same part, inside elements with the same names, and for a
 * relation of the same kind. The one with the most in it stands for the others.
 */
const SPOTS: ReadonlyArray<Spot> = [
  ...ALL.reduce((found, spot) => {
    const path = ALL.filter((other) => within(spot, other)).map(
      ({ name }) => name,
    );
    const kind = / Type="[^"]*"|\{n\}/.exec(xmlOf(spot))?.[0] ?? "";
    const key = [spot.part, ...path, spot.name.startsWith("R") ? kind : ""];
    const other = found.get(key.join(" "));
    if (other === undefined || other.to - other.from < spot.to - spot.from)
      found.set(key.join(" "), spot);
    return found;
  }, new Map<string, Spot>()).values(),
];

/** The deck with an element that is there `times` times, and with the number of the copy behind the values that differ. */
const repeated =
  (element: Spot, different: ReadonlyArray<Spot>) =>
  (times: number): Buffer =>
    deck(
      Object.entries(DECK).map(([name, xml]) => {
        if (name !== element.part) return [name, numbered(xml, 0)] as const;
        const pieces: Array<string> = [];
        let at = element.from;
        for (const value of different) {
          pieces.push(xml.slice(at, value.to));
          at = value.to;
        }
        const end = xml.slice(at, element.to);
        let copies = "";
        for (let n = 1; n < times; n++)
          copies += numbered(
            pieces.map((piece) => piece + String(n)).join("") + end,
            n,
          );
        return [
          name,
          numbered(xml.slice(0, element.to), 0) +
            copies +
            numbered(xml.slice(element.to), 0),
        ] as const;
      }),
    );

const countOf = (xml: string) => xml.match(/<\w| [\w:]+="/g)?.length ?? 0;
const WORD = "{{x}}";
const PARAGRAPHS = ALL.filter(
  (element) => element.name === "a:p" && xmlOf(element).includes(WORD),
);
/** What `fill` adds to each copy, because it puts two paragraphs in place of one with the word. */
const addedBy = (spot: Spot) =>
  PARAGRAPHS.reduce((sum, paragraph) => {
    if (within(paragraph, spot)) return sum + countOf(xmlOf(paragraph));
    if (!within(spot, paragraph) || !xmlOf(spot).includes(WORD)) return sum;
    const [look = ""] = xmlOf(paragraph).split("</a:pPr>");
    return sum + countOf(look) + countOf(xmlOf(spot));
  }, 0);

/** What reading a slide unpacks at most: the slide with its notes and charts. One that the list has again unpacks it again. */
const READ_AGAIN = Object.entries(DECK).reduce(
  (sum, [name, xml]) =>
    /^ppt\/(slides\/s|notesSlides\/n|charts\/c)[^/]*$/.test(name)
      ? sum + xml.length + 1
      : sum,
  0,
);
/** A new slide gets a shape for each place of its layout, and reading it looks through all places for each one. With 5,600, nobody could read it. */
const PLACES_OF_LAYOUT = 4000;
/** With more of them, taking all slides at once would look through more than `Limits.elements`. The first slide of the model is a large one. */
const SLIDES_OF_CALL = 1000;
/** `Limits.repeated`. */
const REPEATED = 67_108_864;

const room = (spot: Spot, added = 0) => {
  const [xml, { part }] = [xmlOf(spot), spot];
  const count = Math.max(1, countOf(xml) + added);
  const bytes = part.startsWith("[") ? BYTES_OF_TYPES : BYTES_OF_PART;
  return Math.floor(
    Math.min(
      part.endsWith(".rels") ? RELATIONS_OF_PART : Infinity,
      part.startsWith("ppt/charts/") ? POINTS_OF_CHART : Infinity,
      ELEMENTS_OF_PART / count,
      spot.name === "p:sldId" ? REPEATED / READ_AGAIN : Infinity,
      bytes / (xml.length + 8),
    ),
  );
};

/** What a program can look something up by. */
const KEYS =
  /^(Id|Target|PartName|Extension|id|name|idx|sldId|sectionId|spid|r:\w+)$/;

/** With all values of these different, the package refuses some calls. So a pull request tries their other lists too. */
const NEVER_LEFT_TO_DAILY =
  /^ppt\/(?:presentation\.xml p:sldId|slides\/slide1\.xml a:r|slides\/_rels\/slide1\.xml\.rels Relationship|charts\/chart2\.xml c:(?:barChart|ser))$/;

/** Each element, as it is, with all its values different, and with one of its own different by which something is found. */
export const ELEMENTS: ReadonlyArray<Many> = SPOTS.flatMap((element) => {
  const inside = VALUES.filter((value) => within(value, element));
  const nested = ALL.filter(
    (other) => other !== element && within(other, element),
  );
  const own = inside.filter(
    (value) =>
      KEYS.test(value.name) && !nested.some((other) => within(value, other)),
  );
  return [
    [],
    ...(inside.length > 0 ? [inside] : []),
    ...(inside.length > 1 ? own.map((one) => [one]) : []),
  ].map((different) => ({
    daily:
      different.length < inside.length &&
      !NEVER_LEFT_TO_DAILY.test(`${element.part} ${element.name}`),
    name: `${element.part} <${element.name}> at ${String(element.from)}, different ${different.map(({ name }) => name).join(" ") || "in nothing"}`,
    make: repeated(element, different),
    most: room(element),
    mostChanged: Math.min(
      room(element, addedBy(element)),
      element.name === "p:sp" && element.part.startsWith("ppt/slideLayouts/")
        ? PLACES_OF_LAYOUT
        : element.name === "p:sldId"
          ? SLIDES_OF_CALL
          : Infinity,
    ),
  }));
});

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TYPE = "application/vnd.openxmlformats-officedocument.";
const MAIN = "ppt/presentation.xml";
const FIRST = "ppt/slides/slide1.xml";
const LAST_SECTION = "</p14:sldIdLst></p14:section></p14:sectionLst>";
const LAYOUT = "/ppt/slideLayouts/slideLayout1.xml";

const listOf = (part: string) =>
  part.replace(/([^/]+)$/, "_rels/$1.rels").replace(/^\/|^$/, "");

/** A deck that gets more parts. Each place takes its texts in the order in which they come. */
class Growing {
  readonly #parts = new Map(
    Object.entries(DECK).map(([name, xml]) => [name, numbered(xml, 0)]),
  );
  readonly #more = new Map<string, Array<string>>();

  /** Puts text before the first `mark` of a part. */
  put(part: string, mark: string, text: string) {
    const place = `${part}\n${mark}`;
    const there = this.#more.get(place);
    if (there) there.push(text);
    else this.#more.set(place, [text]);
  }

  part(name: string, type: string, xml: string) {
    this.#parts.set(name, xml);
    this.put(
      "[Content_Types].xml",
      "</Types>",
      `<Override PartName="/${name}" ContentType="${type.includes("/") ? type : `${TYPE}${type}+xml`}"/>`,
    );
  }

  /** An entry of the archive that no list names. */
  entry(name: string, xml: string) {
    this.#parts.set(name, xml);
  }

  relate(part: string, id: string, kind: string, to: string) {
    const list = listOf(part);
    if (!this.#parts.has(list))
      this.#parts.set(
        list,
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`,
      );
    this.put(
      list,
      "</Relationships>",
      `<Relationship Id="${id}" Type="${OFFICE}/${kind}" Target="${to}"/>`,
    );
  }

  /** Gives every count of points in a part another value, because a list that grows says so itself. */
  count(part: string, points: number) {
    this.#parts.set(
      part,
      (this.#parts.get(part) ?? "").replaceAll(
        /(?<=<c:ptCount val=")\d+/g,
        String(points),
      ),
    );
  }

  /** A slide behind the others, with this in it, and in the last section unless it gets one of its own. */
  slide(i: number, shapes = "", section = "") {
    const name = `ppt/slides/many${String(i)}.xml`;
    this.part(name, "presentationml.slide", like("slide2.xml", shapes));
    this.relate(name, "rId1", "slideLayout", LAYOUT);
    this.relate(MAIN, `m${String(i)}`, "slide", `/${name}`);
    this.put(
      MAIN,
      "</p:sldIdLst>",
      `<p:sldId id="${String(5000 + i)}" r:id="m${String(i)}"/>`,
    );
    const member = `<p14:sldId id="${String(5000 + i)}"/>`;
    if (section === "") this.put(MAIN, LAST_SECTION, member);
    else
      this.put(
        MAIN,
        "</p14:sectionLst>",
        `<p14:section name="S" id="${section}"><p14:sldIdLst>${member}</p14:sldIdLst></p14:section>`,
      );
    return name;
  }

  file() {
    const marks = new Map<string, Array<readonly [string, string]>>();
    for (const [place, texts] of this.#more) {
      const [part = "", mark = ""] = place.split("\n");
      marks.set(part, [...(marks.get(part) ?? []), [mark, texts.join("")]]);
    }
    for (const [part, texts] of marks) {
      let xml = this.#parts.get(part) ?? "";
      for (const [mark, text] of texts) {
        const at = xml.indexOf(mark);
        if (at < 0) throw new Error(`${part} has no ${mark}`);
        xml = xml.slice(0, at) + text + xml.slice(at);
      }
      this.#parts.set(part, xml);
    }
    return deck(this.#parts);
  }
}

/** The XML of a slide of the model with more shapes. */
const like = (slide: string, shapes: string) =>
  (DECK[`ppt/slides/${slide}`] ?? "").replace("</p:spTree>", (end) =>
    numbered(shapes, 0).concat(end),
  );
const text = (inside: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="50" name="Many"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>${inside}</p:txBody></p:sp>`;
const link = (id: string) =>
  `<a:p><a:r><a:rPr><a:hlinkClick r:id="${id}" action="ppaction://hlinksldjump"/></a:rPr><a:t>{{x}}</a:t></a:r></a:p>`;
const picture = (id: string) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="51" name="Many"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${id}"/></p:blipFill><p:spPr/></p:pic>`;
const chart = (id: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="52" name="Many"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm/><a:graphic><a:graphicData uri="c/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${id}"/></a:graphicData></a:graphic></p:graphicFrame>`;
const zoom = (number: number) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="53" name="Many"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm/><a:graphic><a:graphicData uri="z/slidezoom"><z:sldZm xmlns:z="z"><z:sldZmObj sldId="${String(number)}"/></z:sldZm></a:graphicData></a:graphic></p:graphicFrame>`;

const CHART_PART = "ppt/charts/chart1.xml";
const CHART = numbered(DECK[CHART_PART] ?? "", 0);
/** One that takes new numbers without a workbook. */
const PLAIN_CHART = numbered(DECK["ppt/charts/chart2.xml"] ?? "", 0).replace(
  /<c:externalData[^>]*>/,
  "",
);
const NOTES = numbered(DECK["ppt/notesSlides/notesSlide1.xml"] ?? "", 0);
const NOTES_TYPE = "presentationml.notesSlide";
const CHART_TYPE = "drawingml.chart";

/** What each more of it adds. */
const WAYS: Readonly<Record<string, (d: Growing, i: number) => void>> = {
  slides: (d, i) => {
    d.slide(i);
  },
  "slides that link to the second one": (d, i) => {
    d.relate(d.slide(i, text(link("rId2"))), "rId2", "slide", "slide2.xml");
  },
  "slides that link to the next one": (d, i) => {
    const next = i === 1 ? "slide2.xml" : `many${String(i - 1)}.xml`;
    d.relate(d.slide(i, text(link("rId2"))), "rId2", "slide", next);
  },
  "slides that the first one links to": (d, i) => {
    const name = d.slide(i);
    d.relate(FIRST, `m${String(i)}`, "slide", `/${name}`);
    d.put(FIRST, "</p:spTree>", text(link(`m${String(i)}`)));
  },
  "slides with one chart and one page of notes for all": (d, i) => {
    const name = d.slide(i, chart("rId2"));
    d.relate(name, "rId2", "chart", `/${CHART_PART}`);
    d.relate(name, "rId3", "notesSlide", "/ppt/notesSlides/notesSlide1.xml");
  },
  "slides with a chart and notes each": (d, i) => {
    const name = d.slide(i, chart("rId2"));
    const [own, notes] = [
      `ppt/charts/many${String(i)}.xml`,
      `ppt/notesSlides/many${String(i)}.xml`,
    ];
    d.part(own, CHART_TYPE, CHART);
    d.part(notes, NOTES_TYPE, NOTES);
    d.relate(name, "rId2", "chart", `/${own}`);
    d.relate(name, "rId3", "notesSlide", `/${notes}`);
  },
  "slides with a section each": (d, i) => {
    d.slide(i, "", `{${String(i)}}`);
  },
  "slides that show the third one in a zoom": (d, i) => {
    d.slide(i, zoom(258));
  },
  "slides that show the one before in a zoom": (d, i) => {
    d.slide(i, zoom(i === 1 ? 258 : 4999 + i));
  },
  "slides in a show": (d, i) => {
    d.slide(i);
    d.put(MAIN, "</p:sldLst>", `<p:sld r:id="m${String(i)}"/>`);
  },
  layouts: (d, i) => {
    const name = `ppt/slideLayouts/many${String(i)}.xml`;
    d.part(
      name,
      "presentationml.slideLayout",
      numbered(DECK["ppt/slideLayouts/slideLayout1.xml"] ?? "", 0),
    );
    d.relate(name, "rId1", "slideMaster", "/ppt/slideMasters/slideMaster1.xml");
    d.relate(
      "ppt/slideMasters/slideMaster1.xml",
      `m${String(i)}`,
      "slideLayout",
      `/${name}`,
    );
    d.put(
      "ppt/slideMasters/slideMaster1.xml",
      "</p:sldLayoutIdLst>",
      `<p:sldLayoutId id="${String(5000 + i)}" r:id="m${String(i)}"/>`,
    );
  },
  masters: (d, i) => {
    const name = `ppt/slideMasters/many${String(i)}.xml`;
    d.part(
      name,
      "presentationml.slideMaster",
      DECK["ppt/slideMasters/slideMaster1.xml"] ?? "",
    );
    d.relate(name, "rId1", "slideLayout", LAYOUT);
    d.relate(MAIN, `m${String(i)}`, "slideMaster", `/${name}`);
    d.put(
      MAIN,
      "</p:sldMasterIdLst>",
      `<p:sldMasterId id="${String(5000 + i)}" r:id="m${String(i)}"/>`,
    );
  },
  "pictures of the first slide": (d, i) => {
    const name = `ppt/media/many${String(i)}.png`;
    d.part(name, "image/png", `Picture ${String(i)}`);
    d.relate(FIRST, `m${String(i)}`, "image", `/${name}`);
    d.put(FIRST, "</p:spTree>", picture(`m${String(i)}`));
  },
  "charts of the first slide": (d, i) => {
    const name = `ppt/charts/many${String(i)}.xml`;
    d.part(name, CHART_TYPE, PLAIN_CHART);
    d.relate(FIRST, `m${String(i)}`, "chart", `/${name}`);
    d.put(FIRST, "</p:spTree>", chart(`m${String(i)}`));
  },
  "points of a chart": (d, i) => {
    d.count(CHART_PART, i + 1);
    for (const mark of ["</c:lvl>", "</c:strCache></c:strRef></c:cat>"])
      d.put(
        CHART_PART,
        mark,
        `<c:pt idx="${String(i)}"><c:v>a${String(i)}</c:v></c:pt>`,
      );
    for (const mark of ["</c:numCache>", "</c:numLit>"])
      d.put(
        CHART_PART,
        mark,
        `<c:pt idx="${String(i)}"><c:v>${String(i)}</c:v></c:pt>`,
      );
  },
  "comments of the first slide": (d, i) => {
    const name = `ppt/comments/many${String(i)}.xml`;
    d.part(name, "presentationml.comments", "<a/>");
    d.relate(FIRST, `m${String(i)}`, "comments", `/${name}`);
    d.put(
      FIRST,
      "</p:cSld>",
      `<p:ext uri="q"><q:commentRel xmlns:q="q" r:id="m${String(i)}"/></p:ext>`,
    );
  },
  "parts behind the first slide that lead to each other": (d, i) => {
    const name = `ppt/diagrams/many${String(i)}.xml`;
    d.part(name, "drawingml.diagramData", "<a/>");
    d.relate(
      i === 1 ? FIRST : `ppt/diagrams/many${String(i - 1)}.xml`,
      "m",
      "diagramData",
      `/${name}`,
    );
  },
  "entries of the list that name the third slide again": (d, i) => {
    d.put(
      MAIN,
      '<p:sldId id="259"',
      `<p:sldId id="${String(5000 + i)}" r:id="rId5"/>`,
    );
    d.put(MAIN, LAST_SECTION, `<p14:sldId id="${String(5000 + i)}"/>`);
  },
  "parts that nothing leads to": (d, i) => {
    d.part(
      `ppt/diagrams/many${String(i)}.xml`,
      "drawingml.diagramData",
      "<a/>",
    );
  },
  "entries whose name no part can have": (d, i) => {
    d.entry(`ppt/media//many${String(i)}.bin`, "<a/>");
  },
};

const RELATIONS: Readonly<Record<string, (d: Growing, i: number) => void>> = {
  "links of the first slide to the second, each with its own relation": (
    d,
    i,
  ) => {
    d.relate(FIRST, `m${String(i)}`, "slide", "slide2.xml");
    d.put(FIRST, "</p:txBody>", link(`m${String(i)}`));
  },
  "links of the first slide to parts that aren't there": (d, i) => {
    d.relate(FIRST, `m${String(i)}`, "slide", `none${String(i)}.xml`);
    d.put(FIRST, "</p:spTree>", text(link(`m${String(i)}`)));
  },
};

const grown =
  (add: (d: Growing, i: number) => void) =>
  (times: number): Buffer => {
    const d = new Growing();
    for (let i = 1; i < times; i++) add(d, i);
    return d.file();
  };

/** Elements inside each other. The package takes 256 of them. */
const nested =
  (open: string, inside: string, close: string) =>
  (times: number): Buffer =>
    deck(
      Object.entries(DECK).map(([name, xml]) => [
        name,
        numbered(
          name === FIRST
            ? xml.replace(
                "</p:spTree>",
                (end) =>
                  (open.repeat(60) + inside + close.repeat(60)).repeat(
                    Math.ceil(times / 60),
                  ) + end,
              )
            : xml,
          0,
        ),
      ]),
    );
const NESTED: Readonly<Record<string, readonly [string, string, string]>> = {
  "groups inside each other": [
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="G"/></p:nvGrpSpPr>`,
    text(link("rId6")),
    "</p:grpSp>",
  ],
  "forms inside each other": [
    `<mc:AlternateContent><mc:Choice Requires="a">`,
    text(link("rId6")),
    `</mc:Choice><mc:Fallback><p:sp/></mc:Fallback></mc:AlternateContent>`,
  ],
};

/**
 * What a call finds in several large parts: four more slides with a word to fill, a link to the second slide, and a fourth of `piece` each.
 * The limits for one call and for the whole deck count here, and not only those for a part.
 */
const spread =
  (piece: string, [before, behind] = ["", ""]) =>
  (times: number): Buffer => {
    const d = new Growing();
    const most = before + piece.repeat(Math.ceil(times / 4)) + behind;
    for (let i = 1; i < 5; i++)
      d.relate(
        d.slide(i, text(`${link("rId2")}${most}`)),
        "rId2",
        "slide",
        "slide2.xml",
      );
    return d.file();
  };

/** The same with elements that declare a prefix each, below one that declares 240. The new one is the first of them by name. */
const declared = spread(`<a:q xmlns:A="A"/>`, [
  `<a:p${Array.from({ length: 240 }, (_, i) => ` xmlns:b${String(i)}="b"`).join("")}>`,
  "</a:p>",
]);

/** Prefixes of the first slide that are too long to be used again, so that each place needs a list of its own. */
const FAR: Readonly<Record<string, string>> = {
  a: "abcdefghijklmnopqrstuvwxyz",
  p: "zyxwvutsrqponmlkjihgfedcba",
};
const far = (times: number): Buffer => {
  const d = new Growing();
  const paragraph = '<a:p xmlns:z="u"><a:r><a:t>{{x}}</a:t></a:r></a:p>';
  d.entry(
    FIRST,
    numbered(DECK[FIRST] ?? "", 0)
      .replace("</p:spTree>", (end) => text(paragraph.repeat(times)) + end)
      .replaceAll(
        /(<\/?|xmlns:)([ap])(?=[:=])/g,
        (_, before: string, prefix: string) => before + (FAR[prefix] ?? prefix),
      ),
  );
  return d.file();
};

/** The same with relations: five slides that lead to the second one a fifth of `times` each, and to nothing as often. */
const related = (times: number): Buffer => {
  const d = new Growing();
  for (let i = 1; i < 6; i++) {
    const name = d.slide(i, text(link("m1")));
    for (let k = 1; k <= Math.ceil(times / 10); k++) {
      d.relate(name, `m${String(k)}`, "slide", "slide2.xml");
      d.relate(name, `n${String(k)}`, "slide", `none${String(k)}.xml`);
    }
  }
  return d.file();
};

const cells = (
  sheet: number,
  column: number,
  [from, to]: readonly [number, number],
) =>
  `S${String(sheet)}!$${letters(column)}$${String(from)}${from === to ? "" : `:$${letters(column)}$${String(to)}`}`;
/** The deck whose last chart has these sheets behind it, with the categories in the first column of each and a series in each other one. */
const charted = (sheets: ReadonlyArray<Rows>) => {
  const values = (kind: string, where: string, all: ReadonlyArray<unknown>) =>
    `<c:${kind}Ref><c:f>${where}</c:f><c:${kind}Cache><c:ptCount val="${String(all.length)}"/>${all.map((value, i) => `<c:pt idx="${String(i)}"><c:v>${String(value)}</c:v></c:pt>`).join("")}</c:${kind}Cache></c:${kind}Ref>`;
  const series = sheets
    .flatMap((rows, s) =>
      (rows[0] ?? []).slice(1).map((name, i) => {
        const column = (at: number) => rows.slice(1).map((row) => row[at]);
        const all = [2, rows.length] as const;
        return `<c:tx>${values("str", cells(s + 1, i + 1, [1, 1]), [name])}</c:tx><c:cat>${values("str", cells(1, 0, all), column(0))}</c:cat><c:val>${values("num", cells(s + 1, i + 1, all), column(i + 1))}</c:val>`;
      }),
    )
    .map(
      (inside, i) =>
        `<c:ser><c:idx val="${String(i)}"/><c:order val="${String(i)}"/>${inside}</c:ser>`,
    );
  return deck(
    Object.entries(DECK).map(([name, xml]) => [
      name,
      name === "ppt/charts/chart2.xml"
        ? numbered(xml, 0).replace(/<c:ser>.*<\/c:ser>/, () => series.join(""))
        : numbered(xml, 0),
    ]),
    MEDIA.map(([name, data]) => [
      name,
      name.endsWith("book2.xlsx") ? workbook(sheets) : data,
    ]),
  );
};
const upTo = <A>(times: number, make: (i: number) => A) =>
  Array.from({ length: times }, (_, i) => make(i));

/** Charts with a workbook in which something is there very often. */
const CHARTED: ReadonlyArray<Many> = [
  {
    name: "rows of a workbook behind a chart",
    make: (times) =>
      charted([
        [["Name", "North"], ...upTo(times, (i) => [`Row ${String(i)}`, i])],
      ]),
    most: POINTS_OF_CHART,
  },
  {
    name: "columns of a workbook behind a chart",
    make: (times) =>
      charted([
        [
          ["Name", ...upTo(times, (i) => `Column ${String(i)}`)],
          ["a", ...upTo(times, (i) => i)],
        ],
      ]),
    // A sheet has 16,384 of them.
    most: 16_000,
  },
  {
    name: "sheets of a workbook behind a chart",
    make: (times) =>
      charted(
        upTo(times, (i) => [
          ["Name", "North"],
          ["a", i],
        ]),
      ),
    most: PARTS / 4,
  },
];

export const LINKED: ReadonlyArray<Many> = [
  ...CHARTED,
  {
    name: "paragraphs in four slides",
    make: spread("<a:p/>"),
    most: 4 * ELEMENTS_OF_PART,
  },
  {
    name: "words in four slides",
    make: spread("<a:p><a:r><a:t>ab</a:t></a:r></a:p>"),
    most: 120_000_000 / 35,
  },
  {
    name: "letters in four slides",
    make: spread(`<a:p><a:r><a:t>${"abcdefg ".repeat(1250)}</a:t></a:r></a:p>`),
    most: 120_000_000 / 10_035,
    // Taking its slides makes the deck twice as large.
    mostChanged: 60_000_000 / 10_035,
  },
  {
    name: "relations of five slides",
    make: related,
    most: 5 * RELATIONS_OF_PART,
  },
  ...Object.entries(WAYS).map(([name, add]) => ({
    name,
    make: grown(add),
    most: PARTS / (name.includes(" each") ? 2 : 1),
    // Each slide that is taken gets a chart, a workbook and notes of its own, and the parts for their relations.
    mostChanged: PARTS / (name.includes(" chart ") ? 2 : 1),
  })),
  ...Object.entries(RELATIONS).map(([name, add]) => ({
    name,
    make: grown(add),
    most: RELATIONS_OF_PART,
  })),
  ...Object.entries(NESTED).map(([name, parts]) => ({
    name,
    make: nested(...parts),
    most: 150_000,
  })),
  {
    name: "paragraphs with a prefix of their own in a slide with long prefixes",
    make: far,
    // Three elements and an attribute each.
    most: ELEMENTS_OF_PART / 4,
  },
  {
    name: "elements with a prefix of their own in four slides",
    make: declared,
    // Each has an attribute, which counts too.
    most: 2 * ELEMENTS_OF_PART,
  },
];

/** The deck as it is. */
export const AS_IT_IS = deck(
  Object.entries(DECK).map(([name, xml]) => [name, numbered(xml, 0)]),
);
