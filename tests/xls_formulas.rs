//! Formula text and defined names from an Excel 97–2003 `.xls`, checked against the same workbook saved
//! as `.xlsx` by Excel. `tests/xls_fixtures/make_fixtures.ps1` builds both from made-up formulas: the
//! operators, every kind of reference, other sheets, names, array constants, shared and array
//! formulas, and a call of every worksheet function.

use excel::Workbook;

fn fixture(name: &str) -> Workbook {
    let path = format!("{}/tests/xls_fixtures/{name}", env!("CARGO_MANIFEST_DIR"));
    Workbook::open(&path).unwrap_or_else(|e| panic!("{path}: {e}"))
}

/// The one difference allowed between what Excel keeps in an `.xlsx` and what an `.xls` can say:
/// spaces typed between tokens are kept in the `.xlsx` and are not in the `.xls` (they are `ptgAttrSpace`
/// tokens, which are ignored). Spaces inside quotes, and the space that is the intersection operator
/// (between two operands), stay.
fn without_spaces(formula: &str) -> String {
    let chars: Vec<char> = formula.chars().collect();
    let operand = |c: char| c.is_alphanumeric() || matches!(c, '$' | '_' | '.' | ')' | '}' | '\'' | '"' | '!' | '#' | '?');
    let (mut out, mut quote) = (String::new(), None);
    for (i, &c) in chars.iter().enumerate() {
        match quote {
            Some(q) if c == q => quote = None,
            Some(_) => {}
            None if c == '"' || c == '\'' => quote = Some(c),
            None if c == ' ' => {
                let before = chars[..i].iter().rev().find(|&&x| x != ' ');
                let after = chars[i + 1..].iter().find(|&&x| x != ' ');
                // One space is kept only where it separates two operands: the intersection operator.
                let between =
                    before.is_some_and(|&b| operand(b)) && after.is_some_and(|&a| a != ')' && (operand(a) || a == '\'' || a == '{'));
                if !(between && !out.ends_with(' ')) {
                    continue;
                }
            }
            None => {}
        }
        out.push(c);
    }
    out
}

#[test]
fn xls_formulas_equal_the_xlsx_formulas_cell_for_cell() {
    let xlsx = fixture("formulas.xlsx");
    let xls = fixture("formulas.xls");
    assert!(xls.is_xls() && !xlsx.is_xls());
    assert_eq!(xlsx.sheet_names(), xls.sheet_names());

    let (mut compared, mut spaced) = (0, 0);
    let mut problems = Vec::new();
    for name in xlsx.sheet_names() {
        let want = xlsx.range_with_formulas(name).unwrap();
        let got = xls.range_with_formulas(name).unwrap();
        let area = want.area().expect("the sheet has cells");
        for row in area.first_row..=area.last_row {
            for col in area.first_col..=area.last_col {
                let (w, g) = (want.formula(row, col), got.formula(row, col));
                let at = format!("{name}!{}", excel::cell::cell_name(row, col));
                match (w, g) {
                    (None, None) => {}
                    (Some(w), Some(g)) => {
                        compared += 1;
                        if without_spaces(w) != w {
                            spaced += 1;
                        }
                        if without_spaces(w) != g {
                            problems.push(format!("{at}: xlsx {w:?}, xls {g:?}"));
                        }
                    }
                    (w, g) => problems.push(format!("{at}: xlsx {w:?}, xls {g:?}")),
                }
            }
        }
    }
    println!("{compared} formulas compared, {spaced} with spaces");
    assert!(compared > 400, "{compared}");
    assert!(problems.is_empty(), "{} differences:\n{}", problems.len(), problems.join("\n"));
}

#[test]
fn xls_defined_names_equal_the_xlsx_names() {
    let sorted = |book: &Workbook| {
        let mut names = book.defined_names().to_vec();
        names.sort_by(|a, b| (&a.name, a.sheet).cmp(&(&b.name, b.sheet)));
        names
    };
    let (want, got) = (sorted(&fixture("formulas.xlsx")), sorted(&fixture("formulas.xls")));
    assert_eq!(want.len(), 11, "{want:#?}");
    assert_eq!(want, got);
    // Excel's own names come with the prefix the .xlsx gives them, and are local to their sheet.
    let print_area = got.iter().find(|n| n.name == "_xlnm.Print_Area").unwrap();
    assert_eq!((print_area.formula.as_str(), print_area.sheet), ("Calc!$A$1:$C$10", Some(6)));
    assert!(got.iter().any(|n| n.name == "_xlnm._FilterDatabase" && n.hidden));
    assert!(got.iter().any(|n| n.name == "Hidden1" && n.hidden));
    assert!(got.iter().any(|n| n.name == "Local1" && n.sheet == Some(6) && !n.hidden));
}

#[test]
fn excel_5_files_read_values_names_and_formulas() {
    let xlsx = fixture("formulas.xlsx");
    let xls8 = fixture("formulas.xls");
    let xls5 = fixture("formulas5.xls"); // saved by Excel as "Excel 5.0/95 Workbook", stream `Book`
    assert!(xls5.is_xls());
    assert_eq!(xls5.sheet_names(), xlsx.sheet_names());

    let mut unsaid = Vec::new();
    let mut compared = 0;
    for name in xlsx.sheet_names() {
        let (want, got, other) =
            (xlsx.range_with_formulas(name).unwrap(), xls5.range_with_formulas(name).unwrap(), xls8.range(name).unwrap());
        let area = want.area().unwrap();
        for row in area.first_row..=area.last_row {
            for col in area.first_col..=area.last_col {
                let at = format!("{name}!{}", excel::cell::cell_name(row, col));
                // Values are what the BIFF8 file holds, except text the old code page cannot hold (Thai).
                if got.get(row, col) != other.get(row, col) && !matches!(other.get(row, col), excel::Value::Text(t) if !t.is_ascii()) {
                    unsaid.push(format!("{at}: value {:?} vs {:?}", got.get(row, col), other.get(row, col)));
                }
                let Some(w) = want.formula(row, col) else { continue };
                match got.formula(row, col) {
                    Some(g) if g == without_spaces(w) => compared += 1,
                    // Excel 5.0 has no IFERROR, TEXTJOIN and the rest: Excel itself saved #N/A there.
                    Some("#N/A") => {}
                    // A reference to another workbook, or to a name local to another sheet: not read in BIFF5.
                    None if w.starts_with("[1]") || w.contains("[1]") || w == "Data!LocalOnData" || w == "Calc!Local1+1" => {}
                    other => unsaid.push(format!("{at}: xlsx {w:?}, xls5 {other:?}")),
                }
            }
        }
    }
    assert!(unsaid.is_empty(), "{}", unsaid.join("\n"));
    assert!(compared > 360, "{compared}");

    let names = |b: &Workbook| {
        let mut v: Vec<_> = b.defined_names().iter().map(|n| (n.name.clone(), n.sheet, n.hidden, n.formula.clone())).collect();
        v.sort();
        v
    };
    assert_eq!(names(&xls5), names(&xlsx));
}
