# The decks that PowerPoint opens before a release

Only PowerPoint itself can say whether it opens a deck of `pptx-blood` without a repair. `decks.ts` makes 27 decks for that, and a list of what each one should show. `check.ts` opens them in PowerPoint for Windows. CI runs neither with PowerPoint. On 1 January 2027, PowerPoint for Windows 16.0.20625 opened nine of them without a repair: 01, 06, 12, 13, 20, 24, 25, 26 and 27.

1. `bun run build && bun run files`, and then `bun tests/powerpoint/decks.ts DECKS` with a new folder. It also writes the list, as `README.md` in that folder.
2. Close PowerPoint and Excel on the computer, and leave both closed until the next step ends. Windows open and close on the screen meanwhile.
3. `bun tests/powerpoint/check.ts DECKS RESULTS` with another new folder, from Linux under Windows (WSL). It says for each deck what is wrong.
4. Look at the pictures of the slides in RESULTS beside the list.

Numbers behind the two folders name a part of the decks: `bun tests/powerpoint/check.ts DECKS RESULTS 06 18`. The answer says then that it is only a part.

## What `check.ts` does

- **It opens each deck twice,** as a copy in a folder of its own. The first time a program opens it, with the repair and the macros switched off, and saves a picture of each slide. The second time it opens as a double-click does, and the words of each dialog go into the answer.
- **It compares three things for each chart:** the numbers in the file, what PowerPoint shows after "Edit Data", and the cells of the workbook. A chart that comes back without any series is asked again after 2 seconds, and the answer says so.
- **It knows how many charts each deck has,** from `expectedIn` in `list.ts`. A lost chart or a lost workbook is a fault.
- **It damages a deck itself,** and opens that first. When PowerPoint doesn't refuse it, or no dialog is seen, the whole run is a fault. Read in the answer what PowerPoint said about it: words that have nothing to do with a damaged file, such as a question to sign in, show nothing about the other decks.
- **It ends with 0** when nothing is wrong, **with 1** for a fault and for anything that it couldn't check, and **with 2** when it didn't start, such as when a deck is missing, RESULTS has files in it, or PowerPoint or Excel is open.
- **It closes only what it started.** It knows its PowerPoint and the Excel behind the charts by ID and start time. Anything else stays open. So does a deck or a workbook that changed, whoever changed it, and an Excel or a PowerPoint that doesn't say that it is empty. What it had to leave is a fault with its name, and the copies stay then too. Look at those windows before you close them.
- **`report.json` in RESULTS** has all of it, with the SHA-256 of each deck.

Deck 18 has macros. It is double-clicked only where every setting and policy of Office 16.0 says "Disable all macros", with or without a notification, and where the folder for temporary files isn't a trusted location. Without a setting, Office does the first of the two. Anywhere else the double-click counts as not checked, which is a fault. Don't click "Enable Content" meanwhile. PowerPoint lists the copies under its recent files afterwards.

`tests/powerpoint.test.ts` runs the program with `stand-in/windows.ps1` in the place of `windows.ps1`, so without Windows, PowerPoint and Excel. It shows what the program does with an answer, and nothing about the decks. When PowerPoint does something new, teach it to the stand-in first.

## What to know

- **The three old charts of deck 01 don't open their data.** `check.ts` counts them apart. They fail with `0xB0D7019E`, and so do those of Microsoft's own template that the deck comes from.
- **Two charts of deck 15 have their workbook outside of the deck,** so "Edit Data" can't open it. `check.ts` counts them apart too, and never asks for their data.
- **For a program that drives PowerPoint:** "Edit Data" needs a deck that can be written, and fails with that same number otherwise. Reading the series of a chart before "Edit Data" can end PowerPoint, also with Microsoft's own template.
- **The first chart of deck 26 came back without its series once in 16 openings by a program.** The cause isn't known.
