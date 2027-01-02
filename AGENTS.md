# office-blood

Packages for the files of Office in Blood. Blood is younger than any model's training data. Before you write it, read `bun run blood guide`, and `bun run blood guide list` for its topics. Before you write TypeScript, read `node_modules/effect/AGENTS.md`.

Verify changes with `bun run verify`. The first run downloads the pinned compiler, Zig and the public test files, about 610 MB, into `~/.cache`.

A pull request runs only the tests that its change can affect. `scripts/affected.ts` chooses them, and a file that it doesn't know runs them all. Three jobs on each system share them. `.effect-tests.json` names the tests of two, and `rest` has all others. On a pull request, and in `bun run verify`, the decks of `tests/deck-products.test.ts` and the lists of `tests/deck-growth.test.ts` and `tests/growth.test.ts` are smaller. The daily run on `main` runs everything, and then `bun run test:full`, which repeats those three with the full sizes. Run `bun run test:full` yourself after a change to a limit or a budget.

## Where things go

`packages/opc` is the base, and nothing about cells or slides belongs in it. All of its files share the namespace `opc`, and `priv` keeps an item inside the package. `packages/xlsx` is built on it, and its namespace is `xlsx_blood`. `packages/pptx` is built on both, its namespace is `pptx_blood`, and `docs/pptx-blood.md` says how it is designed.

| File                                    | What it does                                                                                   |
| --------------------------------------- | ---------------------------------------------------------------------------------------------- |
| `src/limits.blood`, `src/refused.blood` | The limits, and the kinds and sentences of a refusal                                           |
| `src/name.blood`                        | The names of parts, and when two are the same                                                  |
| `src/zip.blood`                         | The directory of the archive. Every header is checked here, before anything is unpacked        |
| `src/unpack.blood`                      | Unpacking in pieces or at once with Blood's own decoders, and what is wrong with a stream      |
| `src/encoding.blood`, `src/xml.blood`   | The XML of a part in UTF-8, its namespaces and its places                                      |
| `src/parts.blood`                       | `Package`: parts, types and relations                                                          |
| `src/pack.blood`                        | The packer. Its bytes are a promise, and `tests/same-bytes.test.ts` has their SHA-256          |
| `src/change.blood`                      | `Change`: every edit, and new files                                                            |
| `src/escape.blood`                      | Texts and values in the form that XML wants                                                    |
| `src/tree.blood`                        | `Tree`: the elements of a part with their places, and `Cuts` that change some of them          |
| `src/made_up_tests.blood`               | A writer of archives that can lie, for the tests                                               |
| `scripts/affected.ts`                   | Which tests a change can affect. Give a new folder a row, or each change in it runs everything |
| `tests/size.ts`                         | How large the slow tests are, and how many programs they start at once                         |
| `checks/`                               | A program and a WebAssembly module that `tests/` runs on whole files. Nobody else uses it      |
| `tests/zip.ts`                          | A second reader and writer of archives. It shares no code with `opc`                           |

| File of `packages/xlsx`                                | What it does                                                                                    |
| ------------------------------------------------------ | ----------------------------------------------------------------------------------------------- |
| `src/limits.blood`, `src/refusal.blood`                | The limits, and every code with its sentence                                                    |
| `src/place.blood`, `src/value.blood`, `src/date.blood` | Cells, areas, values and dates, and the only ways to make them                                  |
| `src/text.blood`, `src/shared.blood`                   | Excel's rules for texts, and the texts that cells share                                         |
| `src/format.blood`, `src/style.blood`                  | What a number format shows, and which formats and styles Excel can read                         |
| `src/book.blood`, `src/cells.blood`                    | `Book`: sheets, names and tables, and the cells of a sheet one after the other                  |
| `src/formula.blood`                                    | The formula of a file, as Excel shows it                                                        |
| `src/words.blood`                                      | What each word of a new formula means: a cell, a column, a function, a name, a table            |
| `src/stored.blood`                                     | The formula as a file holds it, and what Excel can't read in one                                |
| `src/functions.blood`                                  | Excel's functions, how many arguments each takes, and which of them have to be cells            |
| `src/macros.blood`, `src/letters.blood`                | The functions and the characters that Excel can't read in a cell                                |
| `src/edit.blood`                                       | `Edit`: what a program may ask for, and what is refused at once                                 |
| `src/rewrite.blood`                                    | One pass over a sheet that writes the changes into it, and what the sheet doesn't allow         |
| `src/stylesheet.blood`, `src/tags.blood`               | New styles beside the old ones, and small changes to XML                                        |
| `src/taken.blood`, `src/alike.blood`                   | Which names Excel takes for the same, and its tables of letters and accents                     |
| `src/finish.blood`                                     | Puts all of it into the package                                                                 |
| `src/rename.blood`                                     | Other names for the columns of a table, in its headers and in every formula                     |
| `src/writer.blood`                                     | `Writer`: a new workbook, row by row                                                            |
| `src/written.blood`                                    | The parts of a new workbook, the order of its cells, and what its tables and links can't be     |
| `src/limits_tests.blood`, `src/doubled_tests.blood`    | What each element takes of the limits, and what a file may have only once                       |
| `src/kinds_tests.blood`                                | Relations that lead to a part of another kind, each kind with each part                         |
| `src/random_tests.blood`                               | Short random texts for every function that reads a text                                         |
| `tests/edits.ts`                                       | One change with everything in it, which the tests make in every public workbook                 |
| `tests/model.ts`                                       | One workbook with everything that the package reads, which the next tests change                |
| `tests/products.test.ts`                               | Each element of the model many times with every value long, and each two of them, within limits |
| `tests/lists.ts`                                       | Each element of the model with the list that it points at, so that both can grow                |
| `tests/growth.test.ts`                                 | Each of those 16,000 times and more, and each call 1,000 times on files with one long thing     |
| `tests/writing.test.ts`                                | The same for everything that a program can write into a new workbook                            |
| `tests/written.ts`                                     | Random new workbooks with what has to be in them, for the tests, Excel and the Open XML SDK     |
| `tests/random.test.ts`                                 | The model with a few mistakes, 6,000 times                                                      |
| `tests/elsewhere.test.ts`                              | A program outside of this repository that adds the packages as the README says                  |
| `tests/memory.test.ts`                                 | The largest files that a Worker takes, within 128 MB                                            |
| `tests/excel/`                                         | Asks real Excel on Windows. Nothing in CI runs it, and `answers.json` has what it said          |
| `tests/calamine/`                                      | The source of the saved `second-reader`. Never edit or build it: Rust is banned                 |

| File of `packages/pptx`                                        | What it does                                                                                                                          |
| -------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| `src/part_xml.blood`                                           | The only way through the XML of a part: every walk, copy, prefix and written byte, and the budget of a call that pays for them        |
| `src/limits.blood`, `src/refusal.blood`                        | The limits, and every code with its sentence                                                                                          |
| `src/id.blood`                                                 | IDs as texts, for a program that changes a deck in another step than it reads it                                                      |
| `src/measure.blood`, `src/slide.blood`                         | Lengths and sizes, and what a slide holds                                                                                             |
| `src/deck.blood`                                               | `Deck`: the slides in their order, the layouts, and what an ID stands for                                                             |
| `src/read.blood`, `src/text.blood`, `src/chart.blood`          | Reads slides, texts and charts                                                                                                        |
| `src/known.blood`                                              | The namespaces, and short ways to what they name                                                                                      |
| `src/change.blood`, `src/finish.blood`                         | What every change needs, and which parts go at the end                                                                                |
| `src/edit.blood`, `src/paragraph.blood`                        | New words with the old look, filling in, and texts with a look of their own                                                           |
| `src/picture.blood`, `src/notes.blood`, `src/transition.blood` | Pictures, notes and transitions                                                                                                       |
| `src/slides.blood`, `src/new_slide.blood`                      | Deletes, copies, moves and adds slides                                                                                                |
| `src/take.blood`                                               | Takes slides from another deck: which parts come, and their numbers and names                                                         |
| `src/bring.blood`, `src/letters.blood`, `src/resize.blood`     | Writes the XML of a part for the deck that takes it: links, zooms and table styles, the look of its letters, and its size             |
| `src/new_shape.blood`, `src/table.blood`                       | Adds shapes and tables, and takes shapes away                                                                                         |
| `src/new_chart.blood`, `src/new_numbers.blood`                 | Adds charts, and gives a chart other numbers                                                                                          |
| `src/workbook.blood`                                           | The workbook behind a chart: a new one, or new numbers in the one that is there                                                       |
| `src/blank.blood`, `src/section.blood`                         | Starts a new deck, and its sections                                                                                                   |
| `src/made_up_tests.blood`, `src/steps_tests.blood`             | Decks and changes for the tests                                                                                                       |
| `src/prefix_tests.blood`                                       | Changes to decks with other prefixes than Office writes                                                                               |
| `src/random_tests.blood`, `src/damage_tests.blood`             | Random texts and slides, and random damage, with what has to hold for all                                                             |
| `tests/decks/sweep.ts`, `tests/decks/rules.ts`                 | One change in many decks, and the rules that each result has to keep                                                                  |
| `tests/decks/read.py`, `tests/decks/change.py`                 | python-pptx, which reads the same decks                                                                                               |
| `tests/decks/charts.py`                                        | openpyxl, which compares what a chart shows with the workbook behind it                                                               |
| `tests/decks/validate.ts`, `tests/decks/sdk/`                  | The Open XML SDK, which looks for errors that a deck didn't have before                                                               |
| `tests/decks/prefixes.ts`                                      | Writes a deck again with other prefixes. `tests/deck-prefixes.test.ts` changes every public deck and its copy, and compares them      |
| `tests/decks/products.ts`                                      | A deck with one thing many times and one value long. `tests/deck-products.test.ts` makes them all                                     |
| `tests/decks/model.ts`, `tests/decks/many.ts`                  | A deck with everything that the package reads, and decks with very many of each thing in it. `tests/deck-growth.test.ts` doubles them |
| `checks/src/deck_cost.blood`                                   | Measures each kind of call on a deck                                                                                                  |
| `checks/src/gallery.blood`                                     | Changes that somebody can see, for the decks that PowerPoint itself opens                                                             |
| `tests/powerpoint/`                                            | Makes the decks for PowerPoint itself before a release, reads them, and opens them there with `open.ts`. Its `README.md` says how     |

| File of `npm`                                     | What it does                                                                                         |
| ------------------------------------------------- | ---------------------------------------------------------------------------------------------------- |
| `kernel/src/kernel.blood`                         | What the host of WebAssembly calls. It imports nothing                                               |
| `kernel/src/call.blood`                           | One call: the request, the answer, the refusals, and the TypeScript names in their sentences         |
| `kernel/src/json.blood`                           | What the JSON of both packages has in common, and the limits                                         |
| `kernel/src/deck_json.blood`, `book_json.blood`   | The JSON of decks and workbooks                                                                      |
| `kernel/src/deck_in.blood`, `deck_out.blood`      | From that JSON to the values of `pptx_blood`, and back                                               |
| `kernel/src/deck_calls.blood`, `book_calls.blood` | The calls themselves                                                                                 |
| `src/deck.ts`, `src/workbook.ts`                  | The same JSON as Schemas of Effect                                                                   |
| `src/errors.ts`                                   | The typed errors, with every code                                                                    |
| `src/kernel.ts`                                   | Loads the module and moves files in and out in pieces                                                |
| `src/office.ts`, `src/node.ts`                    | The service `Office`, and its layer for Bun and Node                                                 |
| `../scripts/npm.ts`                               | Puts the package together in `dist/npm`, which `bun run build` does too                              |
| `../tests/npm-package.test.ts`, `../tests/npm/`   | The same calls in the native program, Bun, Node, Chrome and a Worker, and each example of the README |
| `../tests/npm-office.test.ts`                     | What the service gives and refuses                                                                   |

- **A new change needs both sides.** Add it to `deck_json.blood` or `book_json.blood`, to the Schema in `npm/src`, and to `tests/npm/recipe.ts`, whose answers have to be the same everywhere. A new code goes into `npm/src/errors.ts`, and a sentence that names something of Blood needs its TypeScript name in `NAMES` in `call.blood`. `tests/npm-office.test.ts` finds both when they are missing.
- **A release changes the version in one go:** `version` in `npm/package.json` and in the three files `packages/*/package.blood`, the tags in `README.md`, and after the merge the tag `vX.Y.Z` in Git. `tests/elsewhere.test.ts` compares them. Once CI has passed on that commit of `main`, start the workflow `release.yml`, which uploads the npm package. The maintainer approves it on npm, and nothing is public there before. The workflow can upload only after the first version went up by hand and `release.yml` is the trusted publisher of the package on npm.
- **Everybody can read this repository.** Name no private project, person or computer in code, commits, issues or pull requests.
- **CI runs on GitHub's own machines only.** Never give it a runner of one's own or a secret, because a stranger's pull request runs code there.
- **Give every public function an example.** `bun run examples` compiles or runs each one, and refuses a function without.
- **Plant a mistake for every new rule, once.** Break the rule by hand, see that a test fails, and put the code back. A rule whose absence no test notices isn't tested.
- **Take what a file can make large from the budget.** Every function that keeps, copies or repeats something from a file calls `keep` or `spend` in `packages/xlsx/src/limits.blood`. When the package reads a new element, add it to `tests/model.ts`, and `tests/products.test.ts` tries it with everything else. Say in `tests/lists.ts` which other list it points at. Never search a list from its start for each entry of another one or its own: `tests/growth.test.ts` lets both grow and finds that. It fails for a file that is refused too, because nothing is measured then. A formula finds a name of the file by a much shorter one, because Excel sees no soft hyphens in it, so `bad_length` in `stored.blood` looks at each name before a formula copies it. For decks the model is `tests/decks/model.ts`, and a new kind of call goes into `checks/src/deck_cost.blood`.
- **Go through the XML of a deck only with `part_xml.blood`.** Its functions charge for each walk, copy and written byte, and its `Pen` gives new XML the prefixes that hold where it lands. `tests/deck-budget.test.ts` finds code in another file that does it alone. A public call makes one `new_budget`, hands it to everything, and ends with `settle` or a function that does.
- **Never trust a relation.** It can call a sheet the list of texts. `open_part` in `packages/xlsx/src/shared.blood` looks at the first element, and at the type where Excel does.
- **Never copy a public test file into the repository.** They may hold somebody's data. Make up a small file with `archive_with` instead.
- **When a public file gets another answer,** find out what Office does with it, and write the reason beside its name in `tests/files.test.ts` or `tests/cells.test.ts`.
- **Ask Excel before you decide what it does.** `tests/excel/excel.ts` opens a file in an Excel of its own and says whether Excel repaired it. After a change to the edits, run `bun tests/excel/edited.ts FOLDER`, which compares every public workbook before and after a change and takes half an hour. After a change to what a format, a name or a text may hold, run `bun tests/excel/random.ts FOLDER SEED` with a seed that nobody used. It asks about thousands of random ones that the package takes. After a change to `Writer`, run `bun tests/excel/written.ts FOLDER SEED`, with `SDK` naming the program that `dotnet publish tests/excel/sdk` builds.
- **Ask PowerPoint before a release.** `tests/powerpoint/README.md` says how to make 30 decks for it, how one program reads them and another one opens them, and what fails there without being a fault of the package. Ask the owner for a time first, because PowerPoint and Excel have to be closed on that computer.
- **Compare formulas both ways.** After a change to what a formula may hold, run `bun tests/excel/typed.ts FOLDER`, and again with a few seeds that nobody used. Excel gets each formula typed and also opens the package's file with it, so the program finds what the package refuses although Excel takes it, and what the package takes although Excel loses it. A refusal that stays needs its reason in `KEPT` there and a line in `packages/xlsx/README.md`. For a formula with a `LAMBDA`, the program compares the values too, because Excel can show the right text and leave the cell empty when the file doesn't mark the formula. Excel also reads a formula in its other notation, R1C1, when it can't read it in the usual one, so `LET(x1,1,x1)` seems to work from a program and doesn't when somebody types it.
- **When Excel gets a new function,** add it to the list in `functions.blood` and run `bun tests/excel/typed.ts FOLDER arguments` and `bun tests/excel/placed.ts FOLDER`. The second one puts every function into every place of a formula, in files that the package didn't write, and prints what belongs into `tests/excel/places.ts`. If Excel loses a formula with it, one of its arguments has to be cells: give the function a row in `CELLS_ALONE`, and one in `tests/excel/arguments.ts`. Put `LET(f,NAME,f(A1))` into 30 cells of one file too and let Excel calculate them, because `INDIRECT` ends Excel only from the second cell on. When Excel ends, the function has to be refused there, as `OF_THE_WEB` and `OF_AN_ADDRESS` in `stored.blood` do.

## What the compiler doesn't tell you

These hold for Blood 0.0.28, and small programs showed the second, the fourth and the last one again for 0.0.30. Check them again when you update the version and the checksums in `scripts/blood.ts`.

- **It accepts some unsafe programs.** `blood test --guard` puts a page without access behind each block of memory, and the tests with damaged files run that way too.
- **It can give a wrong answer without a word.** In `f(p, g(mut p))`, `f` receives `p` after `g` changed it when `p` owns a buffer, such as a `Vec` or a `str`. Copy `p` before the call.
- **`check` can pass where `build` refuses.** Build before you call a change done.
- **Integer overflow and an index out of range end the program,** in release builds too. Check a bound before the sum. `@overflow(wrap)` is only on loops whose numbers can't overflow.
- **A module for `wasm32` is nearly twice as large with `--dev`,** and a quarter larger with `BLOOD_CPU=generic`. `scripts/build.ts` avoids both.
- **Two builds at once need separate stores,** and the bytes repeat only from an empty one. `scripts/build.ts` uses a new store each time.
- **A closure that uses a variable of the function around it can't be stored or returned.** `sort_by` can't read another field of the struct whose list it sorts, so take that field into a local first.

## Before you ask for a review

Reviewers refused several changes here for each of these. Existing tests cover particular examples. Try a new one for each that your change can meet, on the program itself, and write in the pull request which input you tried. Leave out none in silence.

- **Compare whole names and messages.** For each look at a name, a path or a message, try one that only begins, ends or looks like the one you mean. A folder called "problem with content" isn't an offer to repair, and neither is "cannot repair" (#8, #20, #25).
- **Own what you close, stop or delete.** A program of the user can look like the one that you started. Start a second one of the same kind, and a file of the same name that appears while yours runs, and see that both are still there afterwards (#8, #20, #25).
- **Spell the same file differently.** Use the default namespace in place of `a:`, a `charset` behind a content type, spaces and another order of attributes. The answer has to be the same (#18, #20).
- **Count the whole run.** A budget or a deadline must not begin again for each slide, sheet or program, and a stand-in that you start has to end with the test (#18, #26).
- **Give a check nothing to check.** With an empty folder, one file missing or a report cut short, it has to fail and not say "0 of 0" (#8, #18, #20, #25).
- **Find the input that makes each sentence false.** Take every "only", "never" and "each" in the README, a comment and the pull request, and run the case that it leaves out (#18).
- **See a new test fail without the change.** Take what it expects from Office where the package follows Office, and from the package's stated rule elsewhere, never from the program's output (#25, #26).

## Design principles

[PRINCIPLES.md](PRINCIPLES.md) says what this project builds and what it gives up for that. Read it before you choose between two ways or propose new work.
