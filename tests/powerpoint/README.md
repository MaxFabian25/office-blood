# The decks that PowerPoint opens before a release

Only PowerPoint itself can say whether it opens a deck of `pptx-blood` without a repair. `decks.ts` makes 30 decks for that, and a list of what each one should show. `check.ts` reads them without PowerPoint, and `open.ts` opens them in it. On 1 January 2027, PowerPoint for Windows 16.0.20625 held all 30 decks and their workbooks open side by side.

1. `bun run build && bun run files`, and then `bun tests/powerpoint/decks.ts FOLDER` with a new folder. It also writes the list, as `README.md` in that folder.
2. `bun tests/powerpoint/check.ts FOLDER` says for each deck whether it is good, and compares the numbers in each chart with the cells of its workbook. It ends with 0 when all are good, 1 for a fault, and 2 when it couldn't start. Go on once it ends with 0.
3. Ask the owner of the computer for half an hour. PowerPoint and Excel have to be closed there, the computer has to be signed in and unlocked, and nobody should use these two programs meanwhile.
4. `bun tests/powerpoint/open.ts FOLDER 24 27 06` opens three small decks. Finish as the next section says, and then run `bun tests/powerpoint/open.ts FOLDER` for all 30. It runs on Linux under Windows (WSL), and it took about 13 minutes for a program to go through all of them.
5. Look at the pictures, and compare them with the list of step 1.

## After a run

`open.ts` closes nothing and deletes nothing, because Windows can't show for certain what belongs to it. It says at the end what is open and which folder it used.

1. When somebody changed one of the open decks or workbooks, save that somewhere else first.
2. Then close only the test files. Answer the offer to repair the damaged deck with "Cancel". Close the decks in PowerPoint before you touch Excel, because Excel gives no answer while PowerPoint holds its workbooks. A script that closes all 30 needs several minutes, so let it finish. One was stopped halfway on 1 January 2027, and then three chart workbooks stayed open, Excel was "waiting for another application to complete an OLE action", and neither program closed any more. When that happens, see that PowerPoint has no deck and Excel has only workbooks called "Chart … in Microsoft PowerPoint", and end both in Task Manager.
3. Delete the folder once nothing in it is needed any more.

## What open.ts does

It starts only when neither PowerPoint nor Excel runs, and changes nothing otherwise. It copies the decks into a new folder for temporary files of Windows, opens each copy once as a double-click does, and reads everything from that open deck:

- **The slides.** Each one gets a picture, such as `06-slide-02.png`.
- **The charts.** It compares the file, PowerPoint, and the cells behind "Edit Data". A chart whose workbook lies outside of the deck is counted apart.
- **Dialogs.** A dialog of PowerPoint or Excel, or an offer to repair a deck, ends the run, because PowerPoint opens nothing else before somebody has answered. Its words stand with the deck that was open, also when it went away by itself.
- **A damaged deck.** It comes last, and PowerPoint has to offer to repair it. Without that, nobody would know whether the program sees such an offer.
- **Its own files.** A copy that somebody changed before its double-click stays closed. Windows lets nobody save into it from that check until just before the double-click, and then PowerPoint needs it free. At the end the program looks at each copy and picture once more, and one that is gone or still changed is a fault. It never puts back what somebody saved there.

The results are printed, and stand in `report.md` in that folder.

| It ends with | When                                                                                      |
| ------------ | ----------------------------------------------------------------------------------------- |
| 0            | All is good                                                                               |
| 1            | Something has a fault, or the run ended too early                                         |
| 2            | It couldn't start, and no deck was opened                                                 |
| 3            | Nothing has a fault, but something couldn't be checked. The report names each such thing. |

A good run over all 30 decks ends with 3, because the three charts of deck 01 can't be compared. Look whether the report names anything else as not checked.

Deck 18 has macros. It is opened only while the settings of PowerPoint are known to keep them off, and stays closed otherwise, such as when a trusted folder lies on a network. Leave them switched off.

## What to know

- **`check.ts` is strict about the archive, the relations, the list of slides, and the series of each chart with their workbook.** Something there that it doesn't know, or that can be read in two ways, is a fault. When a new deck brings a new type of part, look at what it is and add it in `read.ts`. Everything else only has to be well-formed XML, also in a chart: `<c:unknown/>` inside of `<c:chart>` passes. So look at that in PowerPoint.
- **The three old charts of deck 01 don't open their data.** They fail with `0xB0D7019E`, and so do those of Microsoft's own template that the deck comes from. `closed` in `decks.ts` says so, and the same number is a fault in any other deck.
- **Two charts of deck 15 have their workbook outside of the deck,** so "Edit Data" can't open it.
- **The picture that is missing on the slide "Graphics Usage"** is missing in the public deck too.
- **"Edit Data" needs a deck that can be written,** and fails with that same number otherwise. Reading the series of a chart before "Edit Data" can end PowerPoint, also with Microsoft's own template.
- **The first chart of deck 26 came back without its series once in 16 openings by a program.** The cause isn't known. `open.ts` asks again after 2 seconds, and says so in the report.
- **The offer to repair a deck isn't a dialog.** PowerPoint draws it inside of a window that is called "PowerPoint", and no program gets its words from Windows. So `open.ps1` takes a picture of the window, and the text recognition of Windows reads it. It only knows the sentence "PowerPoint can attempt to repair". When Office speaks another language, the damaged deck is a fault that shows the words of the offer, and `offersRepair` in `open.ts` needs them.

## Tests

`tests/powerpoint-open.test.ts` starts `open.ts` with `stand-in.ts` in place of Windows and Office. CI runs it. After a change to `open.ps1`, also run `open-test.ps1` in Windows PowerShell, which has stand-ins for PowerPoint and its windows and starts no Office:

```sh
script=$(wslpath -w tests/powerpoint/open-test.ps1)
cd /mnt/c/Windows
System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$script"
```
