# The decks that PowerPoint opens before a release

Only PowerPoint itself can say whether it opens a deck of `pptx-blood` without a repair. `decks.ts` makes 30 decks for that, and a list of what each one should show. `check.ts` reads them first, and never starts PowerPoint. CI tests it with small made-up decks. On 1 January 2027, PowerPoint for Windows 16.0.20625 opened nine of them without a repair: 01, 06, 12, 13, 20, 24, 25, 26 and 27. Nobody has opened 28, 29 and 30 in PowerPoint yet.

1. `bun run build && bun run files`, and then `bun tests/powerpoint/decks.ts FOLDER` with a new folder. It also writes the list, as `README.md` in that folder.
2. `bun tests/powerpoint/check.ts FOLDER` says for each deck whether it is good, and compares the numbers in each chart with the cells of its workbook. It ends with 0 when all are good, 1 for a fault, and 2 when it couldn't start. With numbers behind the folder, such as `06 25`, it reads only those decks. Go on once it ends with 0.
3. Copy the folder to a computer with PowerPoint, and open each deck. PowerPoint should offer no repair, and show what the list says. Leave the macros of deck 18 switched off.
4. Open "Edit Data" of the charts in decks 06, 25, 26, 27 and 29. The workbook should open and have the numbers that the chart shows, because `check.ts` sees only the file and not what PowerPoint makes of it.

## What to know

- **`check.ts` is strict about the archive, the relations, the list of slides, and the charts with their workbooks.** Something there that it doesn't know, or that can be read in two ways, is a fault. When a new deck brings a new type of part, look at what it is and add it in `read.ts`. What else a slide holds only has to be well-formed XML, so look at that in PowerPoint.
- **The three old charts of deck 01 don't open their data.** They fail with `0xB0D7019E`, and so do those of Microsoft's own template that the deck comes from.
- **Two charts of deck 15 have their workbook outside of the deck,** so "Edit Data" can't open it.
- **For a program that drives PowerPoint:** "Edit Data" needs a deck that can be written, and fails with that same number otherwise. Reading the series of a chart before "Edit Data" can end PowerPoint, also with Microsoft's own template.
- **The first chart of deck 26 came back without its series once in 16 openings by a program.** The cause isn't known.
