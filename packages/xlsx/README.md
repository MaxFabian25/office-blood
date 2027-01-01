# xlsx-blood

Reads Excel workbooks (`.xlsx`, `.xlsm`), changes cells in them without losing anything, and writes new ones. The charts, pivot tables, macros and everything else that an edit doesn't touch stay in the file byte for byte.

> [!NOTE]
> [`blood-xlsx`](https://github.com/adonm/blood-xlsx) is another package, by somebody else. It reads the values of cells, with the last results of formulas, and it writes new workbooks. This one also tells a date from a number, reads formulas, names and tables, changes cells in a workbook that has charts, pivot tables or macros and keeps all of them, and gives new workbooks styles, tables and formulas. Its code is in the namespace `xlsx_blood`, so that a program can use both.

```blood
/// Adds an order to the table of a workbook that somebody made in Excel, and gives back the whole workbook.
fn with_order(move file: Vec<u8>, item: str, pieces: i64) -> Vec<u8> fails { xlsx_blood.FileRefusal, xlsx_blood.ChangeRefusal } {
    let edit = xlsx_blood.Edit.of(xlsx_blood.Book.open(move file, xlsx_blood.Limits {})?)?
    edit.append("Orders", [.Some(.Text(item.clone())), .Some(.Number(xlsx_blood.Finite.whole(pieces)))])?
    edit.finish(xlsx_blood.EditOptions {})?.file
}
```

## Read a workbook

```blood
/// The numbers in column B of a sheet, added up.
fn total(book: xlsx_blood.Book, sheet: str) -> f64 fails { xlsx_blood.FileRefusal } {
    let sum: f64 = 0.0
    let cells = book.cells(book.sheet(sheet)?)?
    while cells.next()? is .Some(cell) {
        if cell.place.column() == 1 && cell.value is .Some(.Number(n)) { sum += n.value() }
    }
    sum
}
```

`Book.cells` goes through a sheet while it unpacks, so the length of the sheet doesn't matter. The rows and columns of a `Place` count from 0. The checksum of a sheet is known only at its end, so don't act on what you read before `Cells.next` gives none.

| Task                      | Start with                                                      |
| ------------------------- | --------------------------------------------------------------- |
| List the sheets           | `Book.sheets`, `Book.sheet_name`, `Book.visible`                |
| Read cells                | `Book.cells`, then `Cells.next`, or `Cells.next_batch` for many |
| Tell a date from a number | `Book.dated`                                                    |
| Read a formula            | `Cells.formula`, for the cell that `Cells.next` gave last       |
| Read a table              | `Book.table`, whose `Table.data` is an area for `Area.contains` |
| Read names                | `Book.names`                                                    |

- **A date is a number with a format.** The file doesn't say which numbers are dates, so `Book.dated` looks at the format of the cell, as Excel does. A `Moment` has no time zone, because Excel stores none.
- **A formula reads as Excel shows it in English,** such as `XLOOKUP(A1,B2:B9,C2:C9)`, with the text of a shared formula in each of its cells. For another workbook, the text has its file name and leaves out the folder. A formula that names its own workbook as `[0]!` keeps that number, for which Excel shows the name of the file.
- **An error stays an error.** `#SPILL!` and the other new ones are a `NewError`, because no program can write them. Excel gives them itself.
- **Excel keeps 15 digits of a number.** Put a longer one, such as the number of an order or a card, into a cell as a text.

## Change a workbook

| Task                                            | Use                                         |
| ----------------------------------------------- | ------------------------------------------- |
| Put a number, text, date or formula into a cell | `Edit.put`                                  |
| Empty a cell                                    | `Edit.clear`                                |
| Change how a cell looks                         | `Edit.restyle`                              |
| Add a row to a table                            | `Edit.append`                               |
| Give columns of tables other names              | `Book.rename_columns`                       |
| Add a sheet                                     | `Edit.add_sheet`                            |
| Get the new file                                | `Edit.finish`, which also says what changed |

A change that would damage the workbook, or that Excel would undo, is refused with a code and a sentence, and then there is no new file.

| The cell                                                | What happens                                                          |
| ------------------------------------------------------- | --------------------------------------------------------------------- |
| Is an ordinary one, blank, or not there                 | It is written, and keeps its style                                    |
| Has a formula                                           | The formula is replaced, also when other cells share it               |
| Shows a result of a formula in another cell             | `FILLED_BY_FORMULA`                                                   |
| Is hidden inside a merged area                          | `INSIDE_MERGE`                                                        |
| Belongs to a pivot table                                | `IN_PIVOT_TABLE`                                                      |
| Names a column of a table, or is in its row of totals   | `TABLE_HEADER` or `TABLE_TOTALS`                                      |
| Is locked in a protected sheet                          | `PROTECTED`, unless you set `even_if_protected`                       |
| Is in a workbook with a digital signature               | `SIGNED`                                                              |
| Is in one of two sheets that share one part of the file | `SHARED_SHEET`                                                        |
| Would get a formula or a style that Excel has to repair | `BAD_FORMULA`, `FORMULA_TOO_LONG` or `BAD_STYLE`, with what is wrong  |
| Would get one number format or style too many           | `TOO_MANY_STYLES`. Excel has room for 200 formats of a workbook's own |

An ID, such as a `SheetId` or a `StyleId`, belongs to the workbook that gave it. Any other workbook refuses it with `OTHER_WORKBOOK`.

A table grows by one row only where the row under it is free. Otherwise the refusal is `NO_ROOM`, and it names the cell in the way. A table with a row of totals doesn't grow, and neither does one that a query fills, because the query writes its rows again.

`Book.rename_columns` changes the headers of one or more tables and every formula that names them, as Excel does when somebody types over a header. It makes a new file by itself, so open that one for other changes.

| The new name                                                           | What happens                                            |
| ---------------------------------------------------------------------- | ------------------------------------------------------- |
| Is free, or belongs to a column that gets another one in the same call | The table, its header and all formulas have it          |
| Is empty, has more than 255 characters, or belongs to another column   | `BAD_HEADER`                                            |
| Is for a column that the table doesn't have                            | `NO_COLUMN`                                             |
| Would make a formula too long for Excel                                | `FORMULA_TOO_LONG`                                      |
| Is for a column of a table that a pivot table reads                    | `IN_PIVOT_TABLE`, because the pivot table would lose it |

A name in quotes, as in `INDIRECT("Orders[Price]")`, stays as it is, in Excel too. So do macros and queries.

What this package doesn't do for you:

- **It doesn't calculate.** Excel calculates every formula when it opens the new file. A program that doesn't calculate shows the old results until Excel has saved the file. A new formula shows nothing there, unless you give its `result`.
- **A workbook that is set to calculate by hand shows the old results** until somebody presses F9, in Excel too.
- **Set `fills` for a formula that works on whole areas,** such as `SORT(A2:A9)` or `SUM((A1:A9>3)*B1:B9)`. Without it, Excel takes one cell of each area, as Excel 2019 and older ones do, and the second of these gives `#VALUE!`. A formula with a `LAMBDA`, or one that calls a name of the workbook, as `Discount(A2)` does, needs no `fills`. The package always writes it as Excel does when somebody types it, because its cell could stay empty otherwise. If it gives several values, it fills the free cells beside its own. Where one of them isn't free, Excel overwrites nothing and shows `#SPILL!`.
- **What names fixed cells doesn't grow with a table.** That goes for charts, conditional formats and lists of allowed values, which Excel itself would widen. A formula that names the table, such as `SUM(Orders[Pieces])`, takes the new row in.
- **It doesn't insert or delete rows, columns or sheets, and it doesn't make charts or pivot tables.** Make them once in Excel, and let your program fill in the cells behind them.

### Formulas that Excel takes and this package refuses

What Excel would lose from the file is refused, such as `COUNTIFS(YEAR(A1:A9),2024)`, whose first argument has to be cells. The answer says which argument it is and what to write instead. A few kinds that nobody writes still get through, and Excel repairs the file and loses them, such as a cell with two points and no second cell behind it, as in `SUM(A1..A:B)`, a function of Excel with a question mark, as in `SUM?(N!COS:COS)`, and a variable as a file has it with a point behind it, as in `_xlfn.LET(_xlpm.x,1,_xlpm.x.)`.

The package reads a new formula as Excel reads one that somebody types. Excel was asked about more than 4,800 formulas and thousands of random ones, and about each of its 531 functions in 109 places of a formula. It also opened files with every formula that the package takes out of 281,244 in which a sheet, a table, a cell or another workbook stands in the wrong place, and lost none. It took these, and the package refuses them:

| Formula                                | Why it is refused                                                                                                  |
| -------------------------------------- | ------------------------------------------------------------------------------------------------------------------ |
| `Missing!A1`, `2:Data!A1`, `1.:3!A1`   | The workbook has no such sheet. Excel looks for another workbook to link to.                                       |
| `SUM(A1:A9`                            | Excel adds the last bracket, but more of the formula can be missing.                                               |
| `A1×`                                  | Nothing stands behind the sign. Excel makes a name of it that no workbook has.                                     |
| `R0×2`, `B.:B...5`                     | Excel makes one name of `R0×2` and of `B...5`, which no workbook has. Write `*` for `×`.                           |
| `1:2:2024Q1!A1`                        | Behind rows, a sheet whose name starts with a digit needs quotes: `1:2:'2024Q1'!A1`.                               |
| `@2..3`, `5..Price`                    | It is no number. Excel takes the end for a field of a number, which gives an error.                                |
| `A1 .5`                                | Excel takes the number for the name of a field. Most often a sign is missing.                                      |
| `_xlfn.SINGLE(A1:A9)`                  | This is how a file writes `@A1:A9`. Write a formula as Excel shows it.                                             |
| `Data!r:A9`, `R.[Unit price]`          | `R`, `C` and `RC` mean a row or a column in Excel's other notation, so nothing in a workbook can have such a name. |
| `2:3.Price`, `A:C.[Price]`             | A field of whole rows or columns is an error in every cell.                                                        |
| `A1:Q1.Sales`, with a name `Q1.Sales`  | Excel takes the field `Sales` of `A1:Q1`. Put the name in brackets.                                                |
| `A1.Price(2)`                          | Nothing in a field can be called. Excel shows `#FIELD!`.                                                           |
| `Jan:Mar!A1`, with a table `Jan`       | Excel takes the table for `Jan`, and also a name `Jan`. Write `'Jan:Mar'!A1` for the sheets.                       |
| `Data!Data!Orders[Qty]`                | One sheet stands before a cell, a table or a name. Excel loses `Data!Data!A1` when it opens the file.              |
| `LET (A1,A2)`                          | A blank before the bracket makes a name of `LET`, which nobody can have.                                           |
| `Jan:Mar!TaxRate`, `Jan:Mar!#REF!`     | A name, a table or `#REF!` on several sheets at once is an error in every cell.                                    |
| `[Qty]Orders`                          | Brackets before a name hold a workbook, and a sheet or a `!` has to follow.                                        |
| `A1:N(2)`, where a table is called `N` | The function `N` gives no cell. Excel calls the table, also for `N(2)` alone, which is an error.                   |
| `A:N[]`, where a table is called `N`   | Excel takes it, and loses it when it opens the file again.                                                         |
| `(Jan:S3!A1)*2`                        | Excel loses several sheets in brackets of their own when a name needs quotes. Leave the brackets out.              |
| `LET(f,WEBSERVICE,f(A1))`              | Excel ends on it, also in a name. `WEBSERVICE(A1)` and `MAP(A1:A9,WEBSERVICE)` are fine, like others for the web.  |
| `LET(f,INDIRECT,f("A2"))`              | Two cells with it, or with a name for it, can hang or end Excel 16.0.20625. Write `LAMBDA(x,INDIRECT(x))` for `f`. |
| `MAP(A1:A9,LAMBDA(x,[P.xlsx]S!A1))`    | Excel ends on it, also when a name has one of its parts. `+[P.xlsx]S!A1` is fine there.                            |
| `MAP([P.xlsx]S!A1:A9,LAMBDA(x,x))`     | Excel ends when the cell comes out as it went in, also from `IF(x>0,x,0)`. `+x` and `x*2` are fine.                |
| `'ſq'!A1`, with another sheet `sq`     | Both names count as the same here, so it isn't clear which sheet is meant. Excel tells these two apart.            |

### Formulas that this package reads in another way than Excel

| Formula                                  | The package                                                                              | Excel, when somebody types it                                                                 |
| ---------------------------------------- | ---------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------- |
| `SUM(Data:2024!A1)`                      | Adds up the sheets from `Data` to `2024`                                                 | Takes `Data` for a name, and shows `#NAME?`. It adds up the sheets for `SUM('Data:2024'!A1)`. |
| `DAY(A1)`, where a table is called `DAY` | Calls the function, and Excel does so too when it opens the file. The same goes for `N`. | Calls the table, and shows `#REF!`.                                                           |
| `SUM(A1).A1×a.b`                         | Multiplies                                                                               | Takes `A1×a` for the name of a field. Both give `#FIELD!`.                                    |

## Write a new workbook

```blood
/// A report with a bold head that stays in view, and a table that people can filter.
fn report(orders: Vec<(str, i64)>) -> Vec<u8> fails { xlsx_blood.FileRefusal, xlsx_blood.ChangeRefusal } {
    let writer = xlsx_blood.Writer.new(xlsx_blood.WriterOptions {})
    let bold = writer.style(xlsx_blood.Style { bold: .Some(true), ..xlsx_blood.Style {} })?
    let sheet = writer.add_sheet("Orders", xlsx_blood.Layout { columns: [xlsx_blood.Column { width: .Some(24), ..xlsx_blood.Column {} }], freeze: xlsx_blood.Place.parse("A3"), ..xlsx_blood.Layout {} })?
    writer.add_row(sheet, [.Some(.Text("Pieces in all")), .Some(.Formula(xlsx_blood.NewFormula { text: "SUM(B3:B1000)" }))], .All(bold))?
    if xlsx_blood.Place.parse("A2") is .Some(first) { writer.add_table(sheet, first, "Orders", ["Item", "Pieces"])? }
    for (item, pieces) in orders { writer.append("Orders", [.Some(.Text(item.clone())), .Some(.Number(xlsx_blood.Finite.whole(pieces)))], .Plain)? }
    writer.finish()?
}
```

| Task                                                                       | Use                                                    |
| -------------------------------------------------------------------------- | ------------------------------------------------------ |
| Add a sheet with widths, styles for its columns and rows that stay in view | `Writer.add_sheet` with a `Layout`                     |
| Write a row under the others, or one cell                                  | `Writer.add_row`, `Writer.put`                         |
| Say how cells look                                                         | `Writer.style`, whose ID goes to the cells and columns |
| Write a table with a filter                                                | `Writer.add_table`, then `Writer.append` for each row  |
| Make one cell out of several                                               | `Writer.merge`                                         |
| Lead to a web page, a file or another cell                                 | `Writer.link`                                          |
| Get the file                                                               | `Writer.finish`                                        |

- **Write the cells of a sheet row by row, and in a row from left to right.** A sheet is packed while it is written, so the memory is about three times the size of the finished file, such as 195 MB for a million rows of ten cells. A cell that comes too late is `OUT_OF_ORDER`. Several sheets can be written side by side.
- **A sheet can take 4 GB before it is packed,** and so can all the texts together. The row that could go past that is `NO_ROOM`, and the program can go on with another sheet. This package itself reads a sheet of more than 1 GB only when you raise `part_bytes` in the limits of the base, and often `all_bytes` and `cells` as well.
- **A formula can name a sheet or a table only when it is there.** Add all the sheets first. Where a formula above a table names it, name the cells instead, as the example does.
- **A refused row, cell or table changes nothing.** The program can leave it out and go on.
- **A date gets the format `yyyy-mm-dd`,** with the time when it has one, unless its style or its column shows a date.
- **The same calls give the same bytes** on every computer. The file has no time, no name and no program in it.

What Excel would repair is refused, as in an edit: names that Excel takes for the same one, such as Straße and STRASSE, tables that share a cell, and more links or styles than Excel reads. Merged areas that share a cell with one another or with a table are refused by `Writer.finish`, and all else at its own step.

## Limits

`Limits` has a value for each of these, and `Limits.worker` has smaller ones for a host with 128 MB. The limits of [the base](../opc/README.md#limits) for the file and its parts apply too.

| Limit    | What it counts                                                                                        | Default    | `Limits.worker` |
| -------- | ----------------------------------------------------------------------------------------------------- | ---------- | --------------- |
| `cells`  | The cells of one sheet, with the empty ones that the file names                                       | 20 million | 2 million       |
| `memory` | What is kept beside the file: shared texts and formulas, names, tables, styles, and what an edit adds | 256 MB     | 16 MB           |
| `work`   | The steps for what is done again and again, such as writing out a shared formula in each of its cells | 1 billion  | 1 billion       |

A small file can ask for a lot, because a name of a megabyte may stand in a thousand formulas. `memory` and `work` stop all of that with `TOO_LARGE`, and the sentence says what took the last of it. `Edit.finish` and `Book.rename_columns` refuse changes after which the workbook wouldn't open or its cells couldn't be read within the same limits. Only `work` is no promise for the other sheets: each sheet has a share of it by its length, so a new sheet leaves less for their formulas. A new formula can't use a name that is longer than Excel allows, which is 255 characters, or 31 for a sheet, and a table with such a name gets no new row. The workbook has the first 256 characters of it, so no call of your program compares a megabyte. Such a sheet or table is found by these characters, unless two start with the same ones, and by its whole name. A change copies the bytes of the file, which keeps the whole name. A new row of a table takes 256 bytes of `memory` for each cell that you give no value, so a table with 60 columns of which a program fills 8 gets about 20,000 rows in one edit. A billion steps take a few seconds. An honest workbook reaches them when it has more than a million cells with one long shared formula, so raise `work` for one of that size: `xlsx_blood.Limits { work: 4000000000, ..xlsx_blood.Limits {} }`. With `Limits.worker`, a WebAssembly module takes less than 96 MB for the largest file. A sheet that is changed is held in memory as a whole, and a sheet that is read isn't. Files with a password, `.xls` and `.xlsb` are refused.
