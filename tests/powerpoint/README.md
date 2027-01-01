# The decks that PowerPoint opens before a release

Only PowerPoint itself can say whether it opens a deck of `pptx-blood` without a repair. `decks.ts` makes 30 decks for that, and a list of what each one should show. `check.ts` reads them first and never starts PowerPoint, and `open.ts` opens them in it. CI tests both with small made-up decks and stand-ins for Office. On 1 January 2027, PowerPoint for Windows 16.0.20625 opened nine of them without a repair: 01, 06, 12, 13, 20, 24, 25, 26 and 27. Nobody has opened 28, 29 and 30 in PowerPoint yet.

1. `bun run build && bun run files`, and then `bun tests/powerpoint/decks.ts FOLDER` with a new folder. It also writes the list, as `README.md` in that folder.
2. `bun tests/powerpoint/check.ts FOLDER` says for each deck whether it is good, and compares the numbers in each chart with the cells of its workbook. It ends with 0 when all are good, 1 for a fault, and 2 when it couldn't start. With numbers behind the folder, such as `06 25`, it reads only those decks. Go on once it ends with 0.
3. Ask the owner of the computer for a time. Close PowerPoint and Excel there, and leave both closed until the program has ended.
4. `bun tests/powerpoint/open.ts FOLDER`, in Linux under Windows. It opens each deck as a double-click does, saves a picture of each slide, and compares each chart in the file, in PowerPoint and under "Edit Data". It also opens a damaged deck last, which PowerPoint has to notice. With numbers behind the folder it opens only those decks.
5. Read `report.md` in the folder that it names, and look at the pictures beside the list of step 1.
6. Close what is open, without saving, and press Cancel in the dialog of the damaged deck. Then delete that folder.

It ends with 0 when all is good, 1 for a fault, 2 when it couldn't start, and 3 when it found no fault and something wasn't checked.

**`open.ts` closes and deletes nothing,** because neither Windows nor Office can show for certain what belongs to it. It starts only while no PowerPoint and no Excel runs, and works in a new folder. So whatever somebody else opens or saves meanwhile stays.

## What to know

- **`check.ts` is strict about the archive, the relations, the list of slides, and the names, categories and values of each chart with their workbook.** Something there that it doesn't know, or that can be read in two ways, is a fault. When a new deck brings a new type of part, look at what it is and add it in `read.ts`. Everything else in a slide or a chart only has to be well-formed XML, so look at that in PowerPoint.
- **The three old charts of deck 01 don't open their data.** They fail with `0xB0D7019E`, and so do those of Microsoft's own template that the deck comes from.
- **Two charts of deck 15 have their workbook outside of the deck,** so "Edit Data" can't open it.
- **For a program that drives PowerPoint:** "Edit Data" needs a deck that can be written, and fails with that same number otherwise. Reading the series of a chart before "Edit Data" can end PowerPoint, also with Microsoft's own template.
- **`open.ts` opens deck 18 only when its macros stay off.** It reads Office's settings for that, and says when they could run.
- **A dialog over a good deck ends the run,** because PowerPoint may not answer until somebody has closed it. The report has its words.
- **The first chart of deck 26 came back without its series once in 16 openings by a program.** The cause isn't known.
