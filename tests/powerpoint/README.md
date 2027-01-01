# The decks that PowerPoint opens before a release

Only PowerPoint itself can say whether it opens a deck of `pptx-blood` without a repair. `decks.ts` makes 27 decks for that, and a list of what each one should show. `check.ts` opens them all in PowerPoint for Windows and compares the numbers of each chart. CI has no Office, so it runs `check.ts` only with stand-ins for Windows, PowerPoint and Excel.

## Before a release

You need Windows with PowerPoint and Excel, and Linux in WSL on the same computer. Save your work, and close PowerPoint and Excel. Leave both closed until the check ends, because PowerPoint puts everything that somebody opens into the one that runs. Windows come up on the screen meanwhile.

1. `bun run build && bun run files`, and then `bun tests/powerpoint/decks.ts DECKS` with a new folder.
2. `bun tests/powerpoint/check.ts DECKS RESULTS 24`, where `RESULTS` is a folder that isn't there yet. This opens one small deck, and shows whether the check gets along with this computer.
3. `bun tests/powerpoint/check.ts DECKS RESULTS` with another new folder, for all 27.
4. Look at the pictures in `RESULTS`, which has a folder for each deck. `README.md` in `DECKS` says what each deck should show.

`RESULTS/report.md` has a section for each deck, and the program ends with one of these numbers:

| Number | Meaning                                                                               |
| ------ | ------------------------------------------------------------------------------------- |
| 0      | Every deck is good                                                                    |
| 1      | There is a fault, or something stayed open                                            |
| 2      | Nothing was opened, because something has to change first, such as an open PowerPoint |
| 3      | There is no fault, but something couldn't be checked. The report says what, and why   |

With numbers behind `RESULTS`, such as `06 25`, it checks only those decks. `18` alone ends with 3 even when that deck is good, because the check damages a copy of a deck without macros, and there is none then. `--limit SECONDS` changes how long one opening may take, which is 600 seconds otherwise. Ctrl+C finishes the deck that is open and then stops.

## What the check does

- **It reads each deck first.** Each part has to be there once and be well-formed, each type and relation has to be known, and each chart has to have the numbers of its workbook. A deck with a fault isn't opened.
- **A program opens each deck,** with the repair and all macros switched off. It saves a picture of each slide and opens "Edit Data" of each chart. Then it compares the numbers in the file, in PowerPoint and in the cells of the workbook.
- **Each deck is opened as a double-click does,** because only that shows the question about a repair. The report has the words of every dialog. Deck 18 has macros, so it is double-clicked only when Office keeps macros off and the folder isn't a trusted one.
- **A deck with a damaged slide comes last.** The PowerPoint that was started for it has to offer to repair this very deck. Otherwise its silence about the other decks would mean nothing.

## What stays open

The check works on copies in a folder of its own. It ends no program by force. It closes only a deck or a workbook that it opened itself and that says that nothing changed in it. PowerPoint and Excel are asked to quit only when they are shown to belong to the check and nothing is open in them. An Excel belongs to it when it came with "Edit Data", has the workbook of the chart, and was started by Windows for a program. One that a person opened stays. An answer that fails counts as open. A copy that somebody changed and saved is a fault and stays too. All else stays open and is in the report, with the ID of its process and the folder of its copy. Look at it and close it. Then look into the folder: a changed deck, or a file that the check didn't make, may be somebody's work. Save that somewhere else before you delete the folder. The check itself deletes only the files that it made and that are still the same.

## What to know

- **The three old charts of deck 01 don't open their data.** They fail with `0xB0D7019E`, and so do those of Microsoft's own template that the deck comes from. The check still compares the file with its workbook.
- **Two charts of deck 15 have their workbook outside of the deck,** so "Edit Data" can't open it. The report counts them apart.
- **"Edit Data" needs a deck that can be written and a window,** and fails with that same number otherwise. Reading the series of a chart before "Edit Data" can end PowerPoint.
- **The first chart of deck 26 came back without its series once in 16 openings.** The cause isn't known. The check asks again after 2 seconds and says so.

## How it is built

| File                              | What it does                                                                          |
| --------------------------------- | ------------------------------------------------------------------------------------- |
| `check.ts`                        | The program: it goes through the decks, judges the answers and writes the report      |
| `xml.ts`, `read.ts`               | What a deck says about its slides and charts. What can be read in two ways is a fault |
| `check.ps1`                       | One opening: what is asked, compared and closed. It decides what may be closed        |
| `office.ps1`                      | Everything that touches Windows and Office                                            |
| `answer.ts`                       | What one opening wrote, and what may be open after it                                 |
| `windows.ps1`                     | Tries the reader of dialogs on real windows, in the test on a computer with Windows   |
| `made.ts`, `run.ts`, `stand-ins/` | Small decks and a computer without Office, for `tests/powerpoint.test.ts`             |

When PowerPoint gets a new type of part, `read.ts` refuses the deck until somebody adds the type there. When PowerPoint words its question about a damaged deck in another way, the report shows those words, and `OFFERS` in `check.ts` has to learn them.
