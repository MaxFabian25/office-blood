//! Prints what calamine reads from workbooks, in the form of `checks/src/xlsx.blood`: `second-reader FOLDER FILE...`
//! writes FOLDER/0, FOLDER/1 and so on, and one line for each file with its error, or an empty one.
use calamine::{open_workbook, DataRef, Reader, SheetType, SheetVisible, Xlsx};
use std::fmt::Write as _;
use std::panic::{catch_unwind, AssertUnwindSafe};

fn line(text: &str) -> String {
    text.replace('\\', "\\\\").replace('\n', "\\n").replace('\r', "\\r").replace('\t', "\\t")
}

fn column(mut n: u32) -> String {
    let mut out = String::new();
    loop {
        out.insert(0, (b'A' + (n % 26) as u8) as char);
        if n < 26 {
            return out;
        }
        n = n / 26 - 1;
    }
}

fn sheet(book: &mut Xlsx<std::io::BufReader<std::fs::File>>, name: &str, out: &mut String) -> Result<(), String> {
    let mut cells = book.worksheet_cells_reader(name).map_err(|e| format!("{e:?}"))?;
    while let Some(cell) = cells.next_cell().map_err(|e| format!("{e:?}"))? {
        let (row, col) = cell.get_position();
        let value = match cell.get_value() {
            DataRef::Empty => continue,
            DataRef::Int(n) => format!("n\t{}", (*n as f64).to_bits()),
            DataRef::Float(n) => format!("n\t{}", n.to_bits()),
            DataRef::DateTime(d) if d.is_duration() => format!("d\t{}\tlength", d.as_f64().to_bits()),
            DataRef::DateTime(d) => {
                let (y, m, day, h, min, s, ms) = d.to_ymd_hms_milli();
                format!("d\t{}\t{y}-{m}-{day} {h}:{min}:{s}.{ms}", d.as_f64().to_bits())
            }
            DataRef::DateTimeIso(s) | DataRef::DurationIso(s) => format!("i\t{}", line(s)),
            DataRef::String(s) => format!("s\t{}", line(s)),
            DataRef::SharedString(s) => format!("s\t{}", line(s)),
            DataRef::Bool(b) => format!("b\t{}", *b as u8),
            DataRef::Error(e) => format!("e\t{}", line(&e.to_string())),
        };
        writeln!(out, "C\t{row}\t{col}\t{value}").unwrap();
    }
    Ok(())
}

fn all(path: &str, out: &mut String) -> Result<(), String> {
    let mut book: Xlsx<_> = open_workbook(path).map_err(|e: calamine::XlsxError| format!("{e:?}"))?;
    let sheets = book.sheets_metadata().to_vec();
    for s in sheets.iter().filter(|s| s.typ == SheetType::WorkSheet) {
        let visible = match s.visible {
            SheetVisible::Visible => "shown",
            SheetVisible::Hidden => "hidden",
            SheetVisible::VeryHidden => "very hidden",
        };
        writeln!(out, "S\t{}\t{visible}", line(&s.name)).unwrap();
        if let Err(e) = sheet(&mut book, &s.name, out) {
            writeln!(out, "R\t{}", line(&e)).unwrap();
        }
    }
    for s in sheets.iter().filter(|s| s.typ != SheetType::WorkSheet) {
        writeln!(out, "O\t{}", line(&s.name)).unwrap();
    }
    for (name, formula) in book.defined_names() {
        writeln!(out, "N\t{}\t{}", line(name), line(formula)).unwrap();
    }
    if let Err(e) = book.load_tables() {
        writeln!(out, "R\t{}", line(&format!("{e:?}"))).unwrap();
        return Ok(());
    }
    let names: Vec<String> = book.table_names().into_iter().cloned().collect();
    for name in names {
        match book.table_by_name_ref(&name) {
            Ok(t) => {
                let area = match (t.data().start(), t.data().end()) {
                    (Some((r1, c1)), Some((r2, c2))) if (r1, c1) == (r2, c2) => format!("{}{}", column(c1), r1 + 1),
                    (Some((r1, c1)), Some((r2, c2))) => format!("{}{}:{}{}", column(c1), r1 + 1, column(c2), r2 + 1),
                    _ => String::new(),
                };
                let columns: String = t.columns().iter().map(|c| format!("\t{}", line(c))).collect();
                writeln!(out, "T\t{}\t{}\t{area}{columns}", line(t.name()), line(t.sheet_name())).unwrap();
            }
            Err(e) => writeln!(out, "R\t{}", line(&format!("{name}: {e:?}"))).unwrap(),
        }
    }
    Ok(())
}

fn main() {
    std::panic::set_hook(Box::new(|_| {}));
    let args: Vec<String> = std::env::args().skip(1).collect();
    for (i, path) in args[1..].iter().enumerate() {
        let mut out = String::new();
        let answer = catch_unwind(AssertUnwindSafe(|| all(path, &mut out))).unwrap_or_else(|_| Err("it panicked".into()));
        std::fs::write(format!("{}/{i}", args[0]), &out).unwrap();
        println!("{}", line(&answer.err().unwrap_or_default()));
    }
}
