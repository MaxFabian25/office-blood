/**
 * Decks as a program sees them. Every length is in points, of which an inch has 72. A colour is written as `#0f716d` or
 * as one of the theme, such as `accent1`.
 */
import { Schema } from "effect";

const { Array: List, Boolean: Truth, Finite, Literals, String: Words } = Schema;
const { Struct, Union, optionalKey: may } = Schema;
const type = Schema.Literal;

// ---- What a change is about

/** What an earlier change of the same call made under this name. */
export const Named = Struct({ named: Words });
export type Named = typeof Named.Type;

/** A slide by its ID, by its number as PowerPoint shows it, or as an earlier change named it. */
export const SlideRef = Union([Words, Named, Struct({ number: Finite })]);
export type SlideRef = typeof SlideRef.Type;

/** A shape by its ID, by its name on a slide, or as an earlier change named it. */
export const ShapeRef = Union([
  Words,
  Named,
  Struct({ slide: SlideRef, name: Words }),
]);
export type ShapeRef = typeof ShapeRef.Type;

/** A layout by its ID or its name. */
export const LayoutRef = Union([Words, Struct({ name: Words })]);
export type LayoutRef = typeof LayoutRef.Type;

/** What a place of a layout is for. */
export const PlaceKind = Literals([
  "title",
  "subtitle",
  "body",
  "any",
  "picture",
  "table",
  "chart",
  "media",
  "date",
  "footer",
  "slideNumber",
  "other",
]);
export type PlaceKind = typeof PlaceKind.Type;

/** A place of the slide's layout by its ID, its name or what it is for. */
export const PlaceRef = Union([
  Words,
  Struct({ name: may(Words), kind: may(PlaceKind) }),
]);
export type PlaceRef = typeof PlaceRef.Type;

/** A picture by its ID, or by its name in the `pictures` of the call. */
export const PictureRef = Union([Words, Named]);
export type PictureRef = typeof PictureRef.Type;

// ---- Text

const linkOf = <S extends Schema.Top>(slide: S) =>
  Union([
    Struct({ type: type("web"), address: Words }),
    Struct({ type: type("slide"), slide }),
    /** A link that the package can't write. */
    Struct({ type: type("other"), name: Words }),
  ]);

const lookOf = <S extends Schema.Top>(slide: S) =>
  Struct({
    size: may(Finite),
    bold: may(Truth),
    italic: may(Truth),
    color: may(Words),
    font: may(Words),
    language: may(Words),
    link: may(linkOf(slide)),
    /** The size from which pairs of letters stand closer, or 0 for never. */
    kerning: may(Finite),
  });

const pieceOf = <S extends Schema.Top>(slide: S) =>
  Union([
    Struct({ type: type("run"), text: Words, look: may(lookOf(slide)) }),
    Struct({ type: type("break"), look: may(lookOf(slide)) }),
    Struct({
      type: type("slideNumber"),
      look: may(lookOf(slide)),
      id: may(Words),
    }),
    /** Something that the package only reads, such as a formula. */
    Struct({ type: type("other"), name: Words, text: Words }),
  ]);

/** The height of a line or the room beside a paragraph, in percent of a line or in points. */
export const Spacing = Union([
  Struct({ type: type("lines"), percent: Finite }),
  Struct({ type: type("exact"), points: Finite }),
]);
export type Spacing = typeof Spacing.Type;

const paragraph = {
  align: may(
    Literals(["left", "center", "right", "justified", "distributed", "other"]),
  ),
  /** From 1 to 9. The first level has none. */
  level: may(Finite),
  bullet: may(
    Union([Literals(["none", "numbers", "other"]), Struct({ sign: Words })]),
  ),
  left: may(Finite),
  right: may(Finite),
  firstLine: may(Finite),
  lineSpacing: may(Spacing),
  before: may(Spacing),
  after: may(Spacing),
};

/** How a text stands in its shape. */
export const Frame = Struct({
  left: may(Finite),
  top: may(Finite),
  right: may(Finite),
  bottom: may(Finite),
  anchor: may(Literals(["top", "middle", "bottom"])),
  wraps: may(Truth),
  fit: may(
    Union([
      Struct({ type: type("overflow") }),
      Struct({ type: type("shrink"), letters: Finite, closer: Finite }),
      Struct({ type: type("grow") }),
    ]),
  ),
});
export type Frame = typeof Frame.Type;

/** How a piece of text looks. What isn't there comes from the layout. */
export const Look = lookOf(Words);
export type Look = typeof Look.Type;
export const Piece = pieceOf(Words);
export type Piece = typeof Piece.Type;
export const Paragraph = Struct({
  pieces: List(Piece),
  ...paragraph,
  end: may(Look),
});
export type Paragraph = typeof Paragraph.Type;
/** A text of a slide. {@link wordsOf} gives its words alone. */
export interface Text {
  readonly paragraphs: ReadonlyArray<Paragraph>;
  readonly frame?: Frame;
}
export const Text: Schema.Codec<Text> = Struct({
  paragraphs: List(Paragraph),
  frame: may(Frame),
});

/** A paragraph that a program writes. A string is a piece without a look of its own. */
export const NewParagraph = Struct({
  pieces: List(Union([Words, pieceOf(SlideRef)])),
  ...paragraph,
  end: may(lookOf(SlideRef)),
});
export type NewParagraph = typeof NewParagraph.Type;
/** A text with a look of its own. A {@link Text} that a program read is one too. */
export interface NewText {
  readonly paragraphs: ReadonlyArray<NewParagraph>;
  readonly frame?: Frame;
}
export const NewText: Schema.Codec<NewText> = Struct({
  paragraphs: List(NewParagraph),
  frame: may(Frame),
});
/** Words with the look of their place, in which each line is a paragraph, or a text with a look of its own. */
export const WordsOrText = Union([Words, NewText]);
export type WordsOrText = typeof WordsOrText.Type;

/** The words of a text, with a line for each paragraph and after each break. */
export const wordsOf = (text: Text): string =>
  text.paragraphs
    .map(({ pieces }) =>
      pieces
        .map((piece) =>
          piece.type === "break" ? "\n" : "text" in piece ? piece.text : "",
        )
        .join(""),
    )
    .join("\n");

// ---- Reading

export const Area = Struct({
  x: Finite,
  y: Finite,
  width: Finite,
  height: Finite,
});
export type Area = typeof Area.Type;

/** The numbers of a chart. Each series has a value for each category, and `null` where the chart shows none. */
export const ChartData = Struct({
  categories: List(Words),
  series: List(
    Struct({
      name: Words,
      values: List(Schema.NullOr(Finite)),
      fill: may(Words),
    }),
  ),
});
export type ChartData = typeof ChartData.Type;

export const Transition = Literals([
  "fade",
  "push",
  "wipe",
  "cut",
  "morph",
  "other",
]);
export type Transition = typeof Transition.Type;

/** What a shape holds. */
export type Holds =
  | { readonly type: "text"; readonly text: Text }
  /** The ID of a picture, for `readPictures`. */
  | { readonly type: "picture"; readonly picture: string }
  | {
      readonly type: "table";
      readonly rows: ReadonlyArray<ReadonlyArray<Text>>;
    }
  /** A chart of a kind that the package doesn't read has no `data`. */
  | { readonly type: "chart"; readonly data?: ChartData }
  | { readonly type: "group"; readonly shapes: ReadonlyArray<Shape> }
  /** Something that the package only names, such as SmartArt. */
  | { readonly type: "other"; readonly name: string };

export interface Shape {
  readonly id: string;
  readonly name: string;
  /** What a screen reader says instead of showing it. */
  readonly description?: string;
  /** Without one, the shape stands where its layout says. */
  readonly area?: Area;
  /** What its place in the layout is for. */
  readonly kind?: PlaceKind;
  /** The ID of its place in the layout. */
  readonly place?: string;
  readonly holds: Holds;
}
export const Shape: Schema.Codec<Shape> = Schema.suspend(() =>
  Struct({
    id: Words,
    name: Words,
    description: may(Words),
    area: may(Area),
    kind: may(PlaceKind),
    place: may(Words),
    holds: Union([
      Struct({ type: type("text"), text: Text }),
      Struct({ type: type("picture"), picture: Words }),
      Struct({ type: type("table"), rows: List(List(Text)) }),
      Struct({ type: type("chart"), data: may(ChartData) }),
      Struct({ type: type("group"), shapes: List(Shape) }),
      Struct({ type: type("other"), name: Words }),
    ]),
  }),
);

export const Slide = Struct({
  id: Words,
  /** As PowerPoint shows it, so 1 for the first. */
  number: Finite,
  /** The ID of its layout. */
  layout: may(Words),
  isHidden: Truth,
  shapes: List(Shape),
  notes: may(Text),
  transition: may(Transition),
  hasAnimation: Truth,
});
export type Slide = typeof Slide.Type;

export const Layout = Struct({
  id: Words,
  name: Words,
  places: List(
    Struct({ id: Words, name: Words, kind: PlaceKind, area: may(Area) }),
  ),
});
export type Layout = typeof Layout.Type;

/** A deck. Its IDs hold for this file. After a change, read the new file for new ones. */
export const Deck = Struct({ slides: List(Slide), layouts: List(Layout) });
export type Deck = typeof Deck.Type;

// ---- Adding

const Tags = List(Struct({ name: Words, value: Words }));

/** A line, whose width is in points. */
export const Stroke = Struct({
  color: Words,
  width: Finite,
  dash: may(Literals(["solid", "dash", "dot", "dashDot"])),
});
export type Stroke = typeof Stroke.Type;

export const NewChart = Struct({
  kind: Literals(["columns", "bars", "lines", "pie"]),
  /** Only for columns and bars, which stand beside each other without it. */
  stacking: may(Literals(["beside", "stacked", "shares"])),
  data: ChartData,
  /** The format of the numbers in Excel's code, such as `0.0%`. */
  format: may(Words),
  hasLabels: may(Truth),
  legend: may(Literals(["above", "below", "left", "right"])),
  /** Of the letters. */
  size: may(Finite),
  scale: may(Struct({ min: may(Finite), max: may(Finite), step: may(Finite) })),
  color: may(Words),
  font: may(Words),
  /** The colour of the lines behind the chart. Without one, there are none. */
  gridlines: may(Words),
});
export type NewChart = typeof NewChart.Type;

export const NewCell = Union([
  Words,
  Struct({ text: WordsOrText, fill: may(Words) }),
]);
export type NewCell = typeof NewCell.Type;

export const Preset = Literals([
  "rectangle",
  "roundedRectangle",
  "ellipse",
  "triangle",
  "diamond",
  "rightArrow",
  "chevron",
]);
export type Preset = typeof Preset.Type;

/** How much of a picture is cut off on each side, in percent. */
export const Crop = Struct({
  left: may(Finite),
  top: may(Finite),
  right: may(Finite),
  bottom: may(Finite),
});
export type Crop = typeof Crop.Type;

const NewTable = Struct({
  type: type("table"),
  columns: List(Struct({ width: Finite, id: may(Finite) })),
  rows: List(Struct({ cells: List(NewCell), height: Finite, id: may(Finite) })),
  hasHeader: Truth,
});

export type NewHolds =
  | { readonly type: "text"; readonly text: WordsOrText }
  | {
      readonly type: "preset";
      readonly preset: Preset;
      readonly fill?: string;
      readonly line?: Stroke;
      readonly text?: WordsOrText;
    }
  | { readonly type: "line"; readonly line: Stroke }
  | {
      readonly type: "picture";
      readonly picture: PictureRef;
      readonly crop?: Crop;
    }
  | typeof NewTable.Type
  | { readonly type: "chart"; readonly chart: NewChart }
  | { readonly type: "group"; readonly shapes: ReadonlyArray<NewShape> };

export interface NewShape {
  readonly name: string;
  /** What a screen reader says instead of showing it. A shape is `decorative`, or a text or table that speaks for `itself`. */
  readonly description:
    string | { readonly type: "decorative" } | { readonly type: "itself" };
  /** A shape without an area needs a `place` that has one. */
  readonly area?: Area;
  readonly holds: NewHolds;
  /** The place of the layout that it fills. */
  readonly place?: PlaceRef;
  /** In degrees, clockwise. */
  readonly angle?: number;
  readonly isMirrored?: boolean;
  readonly isUpsideDown?: boolean;
  /** Names and values for programs. PowerPoint keeps them and shows them nowhere. */
  readonly tags?: ReadonlyArray<{
    readonly name: string;
    readonly value: string;
  }>;
  /** A UUID that PowerPoint knows the shape by. */
  readonly id?: string;
}
export const NewShape: Schema.Codec<NewShape> = Schema.suspend(() =>
  Struct({
    name: Words,
    description: Union([
      Words,
      Struct({ type: type("decorative") }),
      Struct({ type: type("itself") }),
    ]),
    area: may(Area),
    holds: Union([
      Struct({ type: type("text"), text: WordsOrText }),
      Struct({
        type: type("preset"),
        preset: Preset,
        fill: may(Words),
        line: may(Stroke),
        text: may(WordsOrText),
      }),
      Struct({ type: type("line"), line: Stroke }),
      Struct({ type: type("picture"), picture: PictureRef, crop: may(Crop) }),
      NewTable,
      Struct({ type: type("chart"), chart: NewChart }),
      Struct({ type: type("group"), shapes: List(NewShape) }),
    ]),
    place: may(PlaceRef),
    angle: may(Finite),
    isMirrored: may(Truth),
    isUpsideDown: may(Truth),
    tags: may(Tags),
    id: may(Words),
  }),
);

export const NewSlide = Struct({
  layout: LayoutRef,
  /** Texts for places of the layout. */
  fills: may(List(Struct({ place: PlaceRef, text: WordsOrText }))),
  shapes: may(List(NewShape)),
  notes: may(WordsOrText),
  transition: may(Transition),
  tags: may(Tags),
});
export type NewSlide = typeof NewSlide.Type;

/** How a later change of the same call names what this one makes, as `{ named: "…" }`. */
const as = may(Words);

/**
 * A slide of another deck, by its ID or its number there. Nothing that the call named is in that deck.
 */
export const SourceSlideRef = Union([Words, Struct({ number: Finite })]);
export type SourceSlideRef = typeof SourceSlideRef.Type;

/** What PowerPoint calls "Keep Source Formatting" and "Use Destination Theme". */
export const Formatting = Literals(["keepSource", "useDestination"]);
export type Formatting = typeof Formatting.Type;

/** One change of a deck. Each sees the ones before it. */
export const DeckChange = Union([
  /** New words with the look of the old ones. */
  Struct({ type: type("setText"), shape: ShapeRef, text: Words }),
  /** `row` and `column` count from 0. */
  Struct({
    type: type("setCell"),
    table: ShapeRef,
    row: Finite,
    column: Finite,
    text: Words,
  }),
  /** Puts `text` wherever `word` stands, on one slide or on all. */
  Struct({
    type: type("fill"),
    slide: may(SlideRef),
    word: Words,
    text: Words,
  }),
  Struct({ type: type("setParagraphs"), shape: ShapeRef, text: NewText }),
  Struct({ type: type("setPicture"), shape: ShapeRef, picture: PictureRef }),
  Struct({ type: type("setChart"), shape: ShapeRef, data: ChartData }),
  Struct({ type: type("addShape"), slide: SlideRef, shape: NewShape, as }),
  Struct({ type: type("removeShape"), shape: ShapeRef }),
  Struct({ type: type("setNotes"), slide: SlideRef, text: WordsOrText }),
  /** `null` takes the transition away. */
  Struct({
    type: type("setTransition"),
    slide: SlideRef,
    transition: Schema.NullOr(Transition),
  }),
  Struct({ type: type("deleteSlide"), slide: SlideRef }),
  /** The copy stands behind its slide. */
  Struct({ type: type("copySlide"), slide: SlideRef, as }),
  /** `to` is the number that the slide has afterwards, as PowerPoint shows it. */
  Struct({ type: type("moveSlide"), slide: SlideRef, to: Finite }),
  /** The new slide is the last one. */
  Struct({ type: type("addSlide"), slide: NewSlide, as }),
  /** `id` is a UUID. */
  Struct({
    type: type("startSection"),
    slide: SlideRef,
    name: Words,
    id: may(Words),
  }),
  /**
   * Puts slides of another deck behind the last one. `from` is its name in the `decks` of the call. Without `slides`, all of them come,
   * and otherwise those in the list in its order. `as` has a name for each.
   */
  Struct({
    type: type("takeSlides"),
    from: Words,
    slides: may(List(SourceSlideRef)),
    formatting: Formatting,
    as: may(List(Words)),
  }),
]);
export type DeckChange = typeof DeckChange.Type;

/** How a new deck looks. Its colours are written as `#0f716d`. */
export const DeckLook = Struct({
  /** Of its theme. */
  name: may(Words),
  width: Finite,
  height: Finite,
  colors: Struct({
    text1: Words,
    background1: Words,
    text2: Words,
    background2: Words,
    accents: Schema.Tuple([Words, Words, Words, Words, Words, Words]),
    link: Words,
    followedLink: Words,
  }),
  titleFont: Words,
  bodyFont: Words,
  layouts: List(
    Struct({
      name: Words,
      places: List(
        Struct({
          kind: PlaceKind,
          area: Area,
          name: may(Words),
          /** How the words of the place look. */
          pattern: may(WordsOrText),
        }),
      ),
    }),
  ),
  about: Struct({
    title: may(Words),
    creator: Words,
    /** When it is made, such as `2026-12-24T12:00:00Z`. The same time gives the same bytes. */
    time: Words,
    program: may(Words),
  }),
  /** Whether slides can have notes. */
  hasNotes: may(Truth),
  packing: may(Literals(["deflated", "stored"])),
});
export type DeckLook = typeof DeckLook.Type;

/** What can stay behind when slides come from another deck. A number is that of a slide in the other deck. */
export const LeftThing = Union([
  /** A link to a slide that didn't come. `to` isn't there when the other deck lacks that slide too. */
  Struct({ type: type("link"), to: may(Finite) }),
  /** A zoom on a slide that didn't come, or on a section. Its picture stays. */
  Struct({ type: type("zoom") }),
  Struct({ type: type("comments"), count: Finite }),
  /** The section that the slide was in. */
  Struct({ type: type("section"), name: Words }),
  /** A custom show that the slide was part of. */
  Struct({ type: type("customShow"), name: Words }),
  /** A click that starts a macro or a custom show, as the file writes it. */
  Struct({ type: type("action"), action: Words }),
  Struct({ type: type("tableStyle"), name: Words }),
  /** A font that the other deck has in its file. */
  Struct({ type: type("font"), name: Words }),
  /** The look of the page for notes, because the deck has one already. */
  Struct({ type: type("notesMaster") }),
  /** A picture or another part that the other deck lacks already. */
  Struct({ type: type("missingPart"), name: Words }),
]);
export type LeftThing = typeof LeftThing.Type;

/** Something that `takeSlides` couldn't bring along. */
export const LeftBehind = Struct({
  /** The place of that change in the list of the call, counted from 0. */
  change: Finite,
  /** The number of the slide in the other deck. It isn't there for what belongs to a layout or to the whole deck. */
  slide: may(Finite),
  /** The name of the shape that had it, or `""`. */
  shape: Words,
  what: LeftThing,
});
export type LeftBehind = typeof LeftBehind.Type;

export const ChangedDeck = Struct({
  file: Schema.instanceOf(Uint8Array<ArrayBuffer>),
  /** The parts that aren't as they were, such as `ppt/slides/slide1.xml`. */
  changedParts: List(Words),
  /** How many words each `fill` replaced, in their order. */
  filled: List(Finite),
  /** What didn't come along with slides from other decks. */
  left: List(LeftBehind),
});
export type ChangedDeck = typeof ChangedDeck.Type;
