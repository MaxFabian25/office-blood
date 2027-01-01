# The decks in PowerPoint for Windows

These programs ask PowerPoint itself, before a release, whether it opens decks of `pptx-blood` without a repair and whether "Edit Data" works. They need Windows with PowerPoint and Excel, and WSL. Nothing in CI runs them. They last ran on 1 January 2027 with PowerPoint 16.0.20625. Since then, how they find old results, recognise their own Excel and PowerPoint, and switch macros off has changed, and nobody has run that against Office yet.

**Close PowerPoint and Excel first.** The scripts stop when one of them is open. `one.ps1 -Charts` shows a PowerPoint window for each deck.

**After each script that opens decks,** run `close-excel.ps1 -Dir C:\decks` and then `close-own.ps1 -Dir C:\decks`. They end what that script started and nothing else, and the next script doesn't start before. `windows.ps1` lists what is still open.

1. `bun run build && bun run files`, and then `bun tests/powerpoint/decks.ts FOLDER` with a new folder. It makes 27 decks, and a `README.md` that says what each one should show.
2. Copy the decks and the `.ps1` files of this folder into one new folder on Windows, such as `C:\decks`. Run each script there with `powershell.exe -NoProfile -ExecutionPolicy Bypass -File`.
3. `one.ps1 -Dir C:\decks` opens each deck with the repair and its macros switched off, and saves it as a PDF. Look at the PDFs. It ends with 1 when a deck didn't open.
4. `one.ps1 -Dir C:\decks -Charts -Writable` opens "Edit Data" of each chart and writes what it sees into a JSON file beside the deck. `-Only '26*'` takes some decks alone.
5. `bun tests/powerpoint/numbers.ts /mnt/c/decks` compares the numbers in the file, in the chart and in the workbook. A deck without a result is a fault. After `-Only '26*'`, add `26`.
6. `notes.ps1 -Dir C:\decks` prints the notes and transitions of decks 01, 12 and 13.
7. `double-click.ps1 -Dir C:\decks -Folders some,others` opens the `.pptx` decks in these folders under `C:\decks` as a double-click does, and prints the words of any dialog. Put a damaged deck in too, to see that it notices one. It leaves out deck 18, because a double-click could run its macros.

## What to know

- **The three old charts of deck 01 don't open their data.** They fail with `0xB0D7019E`, and so do those of Microsoft's own template that the deck comes from. So `numbers.ts` ends with 1 for that deck.
- **"Edit Data" needs a deck that can be written.** Without `-Writable`, each chart fails with that same number.
- **Reading the series of a chart before "Edit Data" can end PowerPoint,** also with Microsoft's own template. Only `-ReadFirst` does it.
- **One chart came back without its series once in 16 openings,** the first one of deck 26. The cause isn't known. `one.ps1` asks again after two seconds and prints `EMPTY at first`.
- **`one.ps1` leaves an Excel without a window,** and a deck with a window leaves an empty PowerPoint. The two `close` scripts end both.
- **Two charts of deck 15 have their workbook outside of the deck.** "Edit Data" can't open it, so `numbers.ts` counts them apart.
