# The design of pptx-blood

`pptx-blood` reads, changes and writes PowerPoint decks without losing anything. This document says how it is built and why, for people who change it. What a function does stands beside the function.

## Who uses it

| Who                           | Job                                                                                      |
| ----------------------------- | ---------------------------------------------------------------------------------------- |
| A program with data           | One slide for each region, in the company's own layout                                   |
| Somebody who owns a template  | Fill in words, a logo and a chart, and keep the master, animations and notes as they are |
| A program that reads          | Every text, table, note and chart number of a deck that people have changed              |
| A program that makes its deck | Write its own decks, and read them back after people have edited them                    |

These are left out on purpose:

| Left out                                                        | Why                                                                                  |
| --------------------------------------------------------------- | ------------------------------------------------------------------------------------ |
| Making animations, SmartArt, video, 3D models and effects       | Make them once in PowerPoint. They survive every change here.                        |
| Turning slides into pictures, and measuring whether a text fits | That needs a text engine, which is a package of its own                              |
| Changing masters, layouts and themes                            | One change there moves every slide                                                   |
| `.ppt`, `.odp` and passwords                                    | Other formats. The refusal says which one it is.                                     |
| Running macros                                                  | They are kept byte for byte                                                          |
| Counts in `docProps/app.xml`, such as the number of slides      | They describe the file as its last program saw it, and a change here leaves them old |

## The split

`pptx-blood` stands on two packages. `opc` has everything that all files of Office share: the archive, parts, relations, types, XML and limits. `xlsx-blood` writes the workbook behind a chart. Nothing about slides belongs in either of them.

**One deck, two ways to begin.** `Deck.open` reads a file, and `Deck.blank` starts without slides. Everything after that is the same, so a chart goes into a new deck and into a company's template with one function. `Deck.finish` gives the file and the names of the parts that changed.

## The shapes of the data

A value that only its maker can build rules out a wrong one.

| Shape                                                             | What it rules out                                                                  |
| ----------------------------------------------------------------- | ---------------------------------------------------------------------------------- |
| `Length`, `Area`, `Angle`, `FontSize`                             | A negative width, a letter of 0 points, a wrong unit                               |
| `Finite`                                                          | NaN in a chart                                                                     |
| `SlideId`, `LayoutId`, `PlaceId`, `MediaId`, given only by a deck | A slide, layout, placeholder or picture that isn't there, or one of another deck   |
| `ShapeId`, the shape's place and not its number in the file       | A change to the wrong shape. 11 of 904 public decks give one number to two shapes. |
| `Table.of`, `ChartData.of`                                        | Rows of different lengths, or a series without a value for each category           |

- **Text** is paragraphs of runs, line breaks and slide numbers. A size or colour that is `.None` comes from the layout.
- **`Other` stands for what this version doesn't know,** such as SmartArt, a video, a shade of a colour or a new transition. It is read, kept and never written, so nobody takes it for something else.
- **Refusals come in two groups,** as in `xlsx-blood`. `FileRefusal` means that the file is at fault, and `ChangeRefusal` that the request is. Each has a code, a place and a sentence.
- **A sentence never repeats the whole path of a linked file.** Public decks link to workbooks by paths that name folders of their authors.

## Editing without loss

A `Tree` of `opc` holds only places: where each tag and value of a part starts and ends. A change notes which bytes go and what comes instead, and `Cuts` cuts them in. The new XML is read once more before the deck takes it, so nothing that can't be read gets in. A change to the list of slides, a new shape and a new transition are also looked for in what came out, and a change that nobody would find again isn't made. `finish` packs the changed parts again and copies every other record as it is.

| Change                        | Old parts that change                                                                                                 |
| ----------------------------- | --------------------------------------------------------------------------------------------------------------------- |
| A text, also over split runs  | The slide                                                                                                             |
| A picture                     | The slide and its relations, and the list of types when the kind is new                                               |
| A chart's numbers             | The chart and its workbook                                                                                            |
| Delete a slide                | The presentation, its relations and the list of types, and other slides only if they linked to it                     |
| Copy a slide                  | The same three                                                                                                        |
| Add a slide from a layout     | The same three                                                                                                        |
| Take slides from another deck | The same three, the style list of the tables when one comes, and the slide master of this deck when a layout joins it |

**A slide's own parts** are those that nothing reaches from the start of the file without passing through that slide. Deleting removes them, and copying copies them. Notes and charts are copied even when another slide shows them too, because a change to one slide would show on both.

| Question                                                 | Answer                                                                                                                                                                                                                       |
| -------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| What does a copy share with the first slide?             | Pictures, sound and video. It gets its own notes, charts, SmartArt and tags.                                                                                                                                                 |
| Comments?                                                | They stay with the first slide, because people wrote them about that one                                                                                                                                                     |
| What else does deleting clean up?                        | Sections, custom shows, and links from other slides                                                                                                                                                                          |
| When is deleting refused?                                | When a zoom shows the slide or its section, which would be empty, or an unknown element names the slide                                                                                                                      |
| A second form for older programs (`mc:Fallback`)?        | Goes when the shape changes, because it would still show the old content                                                                                                                                                     |
| And the new form?                                        | It comes out of `mc:AlternateContent` when nothing in it needs what it requires. LibreOffice shows only the second form of a shape with a formula, so without this it showed nothing after a new text.                       |
| A deck with a signature?                                 | Every change is refused, because it would break the signature                                                                                                                                                                |
| A list of relations that nobody can read?                | The deck can be read, and no change that could leave a part without a use goes through. `finish` has to know what leads where, and would lose all work if it found out                                                       |
| A picture for a frame, when it is an SVG?                | It comes with one transparent pixel for programs that don't know SVG                                                                                                                                                         |
| A picture with an SVG beside it?                         | The SVG goes, because programs that know SVG would still show the old one                                                                                                                                                    |
| A chart whose workbook is elsewhere or in an old format? | Refused, because the numbers in PowerPoint and in Excel would differ                                                                                                                                                         |
| A chart with formulas that name another workbook?        | Refused when the deck has a workbook for it, also when only one name or the categories come from another. "Edit Data" in PowerPoint shows `#REF!` for `[Book1.xlsx]`, and the numbers for `[Chart in Microsoft PowerPoint]`. |
| A chart without a workbook?                              | Gets its new numbers all the same, because PowerPoint shows what the chart remembers                                                                                                                                         |
| A series that goes, in a table of the workbook?          | Its cells become empty and its header stays, because a table has no column without one                                                                                                                                       |
| A chart with columns and a line?                         | Gets new numbers and rows. The number of its series stays, because nobody knows which kind a new one would have                                                                                                              |
| A template (`.potx`)?                                    | Becomes a presentation, unless the caller says `.AsItWas`                                                                                                                                                                    |

- **New XML asks for its prefixes where it lands.** A file can give `a`, `p` and `r` any meaning, and an inner element can change it. One function, `PartXml.pen`, looks which prefix stands for a namespace at the place where the new XML goes. Where there is none, the new element declares its own. A copy declares what its prefixes would no longer mean there.
- **Each change sees the ones before it.** A second text for one shape replaces the first.
- **What goes is decided at the end,** when it is known whether anything still leads to it. A part that nothing led to in the old file stays.
- **An address keeps its end,** such as `#Sheet2!A1`, when relations are copied.

## Slides from another deck

A slide never comes alone. It leads to a layout, a master, a theme, pictures, charts and notes, and other slides can lead to it. So `Deck.take_slides` takes all slides of a call together, and `src/take.blood` goes through four steps:

1. **Every slide gets its part, its number and its ID first,** so that links and zooms can lead to any other slide of the call.
2. **Each slide gets its layout.** With `.Source` the whole master comes, and with `.Destination` a layout of this deck is looked for.
3. **What a slide leads to is copied,** once for a call when slides share it, such as a picture, and once for each slide when a later change would show on both, such as a chart or the notes.
4. **The presentation comes last,** in one change with the new slides, masters, styles and layouts. If anything is refused before that, all new parts and relations go again.

What PowerPoint does was measured with PowerPoint for Windows 16.0.20625, by taking slides with each of its two options and reading the files. The package does the same except where the table says so.

| Question                                                                | Answer                                                                                                                                                                                                                                                                                                                                                                                                               |
| ----------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Which layouts come with `.Source`?                                      | The master with all of them, as in PowerPoint, so that somebody can go on with the new slides                                                                                                                                                                                                                                                                                                                        |
| When is a master here "the same"?                                       | When its XML and everything that it leads to are equal, byte for byte, apart from the numbers of its layouts, which each deck gives itself. So two decks from one template keep one master, and taking twice doesn't add a second one.                                                                                                                                                                               |
| Which layout fits with `.Destination`?                                  | Each slide gets its own answer, whatever came before it: the first with the same name, or else with the same purpose (`type`), that has a place for each one that the slide fills. A shape that fills a place without a size of its own would have none otherwise. If no layout does, the one of the slide joins the master here.                                                                                    |
| Slides of another size?                                                 | They are made larger or smaller as a whole and stand in the middle. Masters and layouts are stretched, so that a bar from side to side still is one. Lines stay as wide as they are. All of that is what PowerPoint does. Letters in charts keep their size, which `LeftOut` says.                                                                                                                                   |
| Letters that say nothing about themselves?                              | Their size, font and colour stand in `defaultTextStyle` of the presentation, which doesn't come along. PowerPoint writes their size on the slide, and so does this package. With `.Source` it writes the font and the colour too, where PowerPoint gives the whole deck the other default. A paragraph can say the size of its text in `a:pPr/a:defRPr`, and PowerPoint takes that one, so nothing is written there. |
| Letters in a table?                                                     | PowerPoint takes their size from `otherStyle` of the master, and 18 points where that says nothing. Their font and colour come from the style of the table. It never looks at `defaultTextStyle` there. So only a slide of another size needs a size on them.                                                                                                                                                        |
| A table without a style?                                                | It has none. `def` in the list of styles names the one for new tables, and PowerPoint shows a table without an ID plain, whatever `def` says. So nothing is written for it.                                                                                                                                                                                                                                          |
| SmartArt on a slide of another size?                                    | PowerPoint shows it from a drawing with measures of its own (`dsp:drawing`) until somebody changes it, so that drawing grows with the slide                                                                                                                                                                                                                                                                          |
| Which notes master?                                                     | That of this deck, or a new one when it has none                                                                                                                                                                                                                                                                                                                                                                     |
| Where do they go?                                                       | Behind the last slide, into the last section. `Deck.move_slide` puts them elsewhere.                                                                                                                                                                                                                                                                                                                                 |
| Comments?                                                               | They stay behind, unlike in PowerPoint, because a deck that slides go into is often for other people than those who commented. A copy within a deck leaves them out too.                                                                                                                                                                                                                                             |
| Sections, custom shows, embedded fonts?                                 | They belong to the whole deck, so they stay and are named                                                                                                                                                                                                                                                                                                                                                            |
| A link to a slide that stays, or to a macro?                            | The link goes, the words stay, and it is named. A dead link would make PowerPoint repair the file.                                                                                                                                                                                                                                                                                                                   |
| A zoom on such a slide, or on a section?                                | Refused, because the zoom would be empty                                                                                                                                                                                                                                                                                                                                                                             |
| Something that leads to a slide or a master in a way that nobody knows? | Refused                                                                                                                                                                                                                                                                                                                                                                                                              |
| One deck strict and the other one not?                                  | Refused. Every namespace differs, and a translation would touch each byte.                                                                                                                                                                                                                                                                                                                                           |
| Who pays?                                                               | The call has one budget, with the limits of the deck that the slides go into. What is read, walked and written from either deck counts. At the end each slide is read once with the limits of this deck, so nothing comes in that nobody could read here.                                                                                                                                                            |
| A picture that the other deck lost?                                     | It stays lost, under a name that no part has or gets here. In the same way, a new part never gets the name of something that this deck lost.                                                                                                                                                                                                                                                                         |

**What stays behind is an answer and not a refusal,** when the slide still says what it said. What would break the slide without a word is a refusal.

## From TypeScript

`npm/kernel` joins both packages into one WebAssembly module, `office.wasm`, and `npm/src` is the Effect service around it.

- **A call is JSON, and files are bytes beside it.** One call carries a list of changes, because a deck can't stay open between two calls. Decks that slides come from are files beside it too, and all of them together may take as many bytes as one file, because all are in memory at once. The kernel makes all of them or gives no file back.
- **Every call gets a new instance of the module.** The memory of an instance never shrinks, and one that has trapped can't be used again. A new one takes about 6 ms.
- **IDs cross as texts.** The key of an ID says which file it belongs to, so `Deck.shape_id` refuses one from another file.
- **What the types of Blood rule out, the kernel refuses in words,** such as a negative width or a cell `7B`. It is a `RequestRefusal`.
- **The sentences are those of the two packages.** `NAMES` in `call.blood` puts the TypeScript name in place of a Blood one, and a test finds a name that is missing there.
- **The module is built for size with `--opt s`,** 3.12 MB or 1.13 MB with gzip. `-O3` was a quarter larger and no faster beyond the noise on a sheet with 838,000 cells, and `--opt z` took about half as long again.
- **A Worker takes files up to 16 MB** instead of 20 as in Blood, because JavaScript holds the old file and the new one beside the module.

## Files from strangers

The limits of `opc` come first, with smaller values, because a deck holds whole parts and a workbook goes through its sheets in pieces. What this package adds follows one rule: wherever a file can say one number and one length, or two numbers, the work or the memory must not be their product. The README says what one call may do at most.

- **A part is read once in a call,** and a part that is a slide twice is refused.
- **What stands inside each other is gone through once,** and not once for each level. Links can stand in links, and forms in forms.
- **Every call has one budget,** for what it reads, walks past, writes and repeats. Only `part_xml.blood` can walk through a part, copy from it or write new XML, and its functions take the cost from the budget themselves. Before that, each place that copied something had to charge for it, and two reviews in a row found places that had forgotten. `tests/deck-budget.test.ts` fails when another file does it alone.
- **A call that has used up its budget finds nothing more and writes nothing more.** So each loop ends soon without a check of its own, and `settle` refuses the call at the end. No other refusal comes first, because what the call didn't find may be there.
- **All XML of a deck counts together,** and so do all elements that one call looks through, because one call can read every slide. A deck keeps only so much of its changed parts unpacked, and packs the others.
- **Names from a file never stand in an ordinary `Map` or `Set`.** Those of Blood have no secret, so whoever makes a file could choose thousands of names that share one place. A `BTreeMap` compares them.
- **What a change makes can be read again.** A call tries the changed slide, and the presentation when that changed, before it keeps them, and it refuses the change when a reader with the same limits couldn't get through. Small parts need no trial. `every_limit_tests.blood` lowers each limit in turn to what a finished deck needs and to a little less, makes random calls, and opens the result.
- **A refused call leaves nothing behind.** Calls that add parts or relations note what is new and take it away again, and the presentation comes last.
- **Many relations and parts go at once,** through functions of `opc` that go through each list once, however many there are.
- **A chart has a limit for its cells,** because a file can name a million rows in a few bytes.
- **The tests double every list,** in `tests/deck-growth.test.ts`: each element of a deck that has everything, each kind of part that leads to others, and each call. Twice as many may take twice as long, and a deck that is refused then is a fault too, because nobody would know how long it takes.
- **The tests make every pair,** in `tests/deck-products.test.ts`: each thing that can be there often, with each long value and with each other thing that can be there often. So nobody has to think of the bad ones.
- **A pull request tests smaller decks,** with a quarter of the things beside a long value and half as many of two things, and it doubles lists from 2,000 in place of 4,000, for most elements only with all of their values different. A deck may take 7.25 s in place of 20, or 11.5 s with two things, because some of the work doesn't shrink with the deck. So work for each pair of two things has to be 2.3 times as slow before a pull request finds it, work for each thing beside a long value 1.45 times, and twice as slow is enough for work that grows with the square of a list. The daily run on `main` tests the full sizes.

## Odd files in PowerPoint

On 30 December 2026, PowerPoint for Mac 16.118.1 got 62 small decks with one oddity each. It opened 17 of them, offered to repair 42 and couldn't read 3.

| PowerPoint          | This package | Decks | Such as                                                                                                 |
| ------------------- | ------------ | ----- | ------------------------------------------------------------------------------------------------------- |
| Opens it            | Reads it     | 14    | Names of parts in capitals or with backslashes, no slide size, a type with `; charset=utf-8`            |
| Opens it            | Refuses it   | 3     | The three in the next table                                                                             |
| Offers to repair it | Refuses it   | 15    | XML that isn't well formed, a DOCTYPE, two parts with one name, two slides with one number              |
| Offers to repair it | Reads it     | 27    | A stray file without a type, a missing layout, a slide number that is too low, zeros behind the archive |
| Says it can't       | Refuses it   | 1     | A main part whose type is only `application/xml`                                                        |
| Says it can't       | Reads it     | 2     | A slide show or an add-in with the ending `.pptx`, because this package never sees the name of the file |

These are the ones that PowerPoint opens and this package refuses:

| Deck                                                      | Why it stays refused                                                                                                                 |
| --------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------ |
| A part with another name in its own header of the archive | Two programs could read two different decks from the same file                                                                       |
| 300 groups inside each other                              | The limit is 256 elements inside each other. A caller can raise it with `Limits.package.depth`                                       |
| A slide in the encoding `windows-1252`                    | None of the public decks has one. A change would also hold for workbooks, and nobody has asked Excel. The refusal names the encoding |

**A deck that PowerPoint repairs keeps its fault here.** The package reads what it can and changes only what the caller asks for. A refusal would take away decks whose texts can be read without a doubt, and a repair without a word would change what nobody asked for.

## How it is tested

| Judge                                     | Judges                                                                                                 |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------ |
| Open XML SDK (MIT)                        | Every changed and new file: no error that the original didn't have                                     |
| python-pptx (MIT)                         | Texts, pictures, charts and the count of slides                                                        |
| openpyxl (MIT)                            | The chart shows the numbers of its workbook                                                            |
| Own rules, with a ZIP reader of their own | Nothing left behind, no shared notes, no doubled number, no dead link, no section with a deleted slide |
| LibreOffice (MPL-2.0)                     | Opens the file, and the other pages stay the same. A sample, by hand.                                  |
| Desktop PowerPoint                        | Opens without repair, and shows the change. Before each release, by hand.                              |

- **The public decks** come from LibreOffice (MPL-2.0), the Open XML SDK, ShapeCrawler and python-pptx (MIT), and Apache POI (Apache-2.0). They are fetched at fixed commits and never copied into this repository.
- **The programs of these judges** are in `tests/decks/`. `sweep.ts` makes one change in many decks and asks the own rules, `change.py` and `validate.ts` ask python-pptx and the SDK about the same files, and `charts.py` compares each chart with its workbook.
- **No validator is enough alone.** Of eight planted faults, the Open XML SDK was shown five and noticed two. The worst fault of the first trial, a workbook that kept the old numbers of all series but one, was noticed only by comparing charts with their workbooks.

## The steps

All steps are written and tested. On 30 December 2026, PowerPoint for Mac 16.118.1 opened 27 changed and new decks without a repair and showed the changes. "Edit Data" opened the workbooks of a new, a changed and a copied chart with the numbers of the chart. On 1 January 2027, PowerPoint for Windows 16.0.20625 opened nine of them without a repair and showed the changes, and "Edit Data" opened the workbooks of 20 new, changed and copied charts with the numbers of the chart. In one of 16 openings of one deck by a script, a changed chart came back from "Edit Data" without its series, although its workbook was right. The cause isn't known.

For slides from another deck, PowerPoint for Windows got all 1,820 results on 1 January 2027, one for each public deck and each look. It opened 1,781 and refused 39. For each of those, it refused one of the two decks before the change too. Two results with a planted fault were refused as well. In a sample, the letters in 76 of 78 text boxes had the size, font and colour that they had before, times the scale of the slide. The other two are in a deck whose slide master gives titles and lists no size, which `LetterSize` names. LibreOffice opened 40 results, and the old pages of all of them stayed the same.

| Step                    | What it adds                                                                 |
| ----------------------- | ---------------------------------------------------------------------------- |
| 1. Read                 | Every slide, shape, text, table, note and chart number of a deck             |
| 2. Change what is there | New words, pictures, cells, notes and transitions                            |
| 3. Whole slides         | Delete, copy, move, add from a layout, and a template becomes a presentation |
| 4. New decks            | `Deck.blank`, shapes, tables, pictures, notes, tags and sections             |
| 5. Charts               | New numbers, also more or fewer rows, and new columns, bars, lines and pies  |
| 6. Strangers            | Damaged and hostile decks end in an answer or a refusal, within the limits   |
| 7. npm                  | The same from Bun, Node, a browser and a Worker, with typed errors           |
| 8. Two decks            | Slides from another deck, with its look or with that of this one             |
