# The decks that PowerPoint opens before a release

Only PowerPoint itself can say whether it opens a deck of `pptx-blood` without a repair. `decks.ts` makes 27 decks for that, and `open.ts` opens them in PowerPoint for Windows and compares the numbers of their charts. CI has no PowerPoint, so it runs `open.ts` only with stand-ins.

1. `bun run build && bun run files`, and then `bun tests/powerpoint/decks.ts DECKS` with a new folder. It also writes what each deck should show, as `README.md` in that folder.
2. Close PowerPoint and Excel, and keep them closed until the end. The check opens windows on the screen.
3. In Linux under Windows: `bun tests/powerpoint/open.ts DECKS RESULTS` with another new folder. It gets a PDF of each deck and `report.json`.
4. Look at the PDFs, and compare them with the list of step 1.

`--only 06,25` opens some of the decks. Without it, a deck that is missing is a fault.

| It ends with | When                                                            |
| ------------ | --------------------------------------------------------------- |
| 0            | Everything is good                                              |
| 1            | There is a fault, or something stays open. The report names it  |
| 2            | The call was wrong. Nothing was opened                          |
| 3            | PowerPoint or Excel was open. Nothing was opened                |
| 4            | There is no fault, and something couldn't be checked            |
| 130          | Somebody stopped it. It closes first, and names what stays open |

## What it checks

- **The file:** how many charts a deck has, as `ROWS` in `decks.ts` says, and whether the numbers in each chart are those in the cells of its workbook.
- **Opened by the program:** the repair and the macros are switched off. "Edit Data" is opened for each chart, and what the file, PowerPoint and the cells say has to be the same.
- **Opened by a double-click:** the words of each dialog are a fault, and so is a deck that is gone a moment later.
- **A damaged deck:** it cuts a slide of one deck in half, and PowerPoint has to complain. `DAMAGE` in `open.ts` has the words that count. Other words end with 4, and the report has them, so look whether they are about the damage.

## What it closes

It ends a PowerPoint or an Excel only when it can show that it started it, and only right after that program said that nothing is open in it. A deck or a workbook with a change stays open, and so does a program that gives no answer. A deck stays open too while nothing shows which workbook its "Edit Data" opened, because that one would close with it. All of these are faults, and the report says which process it is. The copies of the decks then stay too, and the report names their folder.

A PowerPoint that stays open and still answers takes the decks after it. When it doesn't answer, they are reported as not checked, because Windows runs only one PowerPoint.

## What to know

- **The three old charts of deck 01 don't open their data.** They fail with `0xB0D7019E`, and so do those of Microsoft's own template that the deck comes from. Their workbooks are in the form of a trial version of Office 2007, which may be why. Their files are compared all the same.
- **Two charts of deck 15 have their workbook outside of the deck,** so "Edit Data" can't open it. They are counted apart.
- **Deck 18 has macros.** It gets a double-click only where PowerPoint asks before it runs any: `VBAWarnings` is 2, 4 or absent, also in the policies, and the folder for temporary files is no trusted location. Any other `.pptm` or deck with macros in it is treated the same. Otherwise it is reported as not checked.
- **For a program that drives PowerPoint:** "Edit Data" needs a deck that can be written and that has a window, and fails with that same number otherwise. Reading the series of a chart before "Edit Data" can end PowerPoint, also with Microsoft's own template.
- **The first chart of deck 26 came back without its series once in 16 openings by a program.** The cause isn't known. The check asks such a chart again after 2 seconds, and says so.

## The files

| File         | What it does                                                                                                                                 |
| ------------ | -------------------------------------------------------------------------------------------------------------------------------------------- |
| `decks.ts`   | Makes the decks, and has the list of them                                                                                                    |
| `open.ts`    | The command: reads the decks, starts PowerShell, judges and reports                                                                          |
| `charts.ts`  | What the file of a deck says about its charts and their workbooks                                                                            |
| `open.ps1`   | Opens, reads and closes. Everything that decides what may be closed is here                                                                  |
| `office.ps1` | The only file that touches Office, processes, windows and the registry. It decides nothing                                                   |
| `stand-ins/` | Takes the place of `office.ps1` in `tests/powerpoint.test.ts`, which needs `pwsh`. `window.ps1` tries the reader of dialogs on a real window |

Under Windows, `STAND_INS=windows bun test tests/powerpoint.test.ts` runs the same tests with the PowerShell 5.1 that the real check uses. They start no Office.
