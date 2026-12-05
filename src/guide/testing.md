# Testing and robustness

Spreadsheet files come from thousands of programs, many of them buggy, and people open them in Excel,
which is picky. This chapter says plainly how the crate is checked. It covers what is done, not a
guarantee: if a file breaks the crate, that is a bug to report.

## Tests

`cargo test --all-features` runs three kinds of test:

- **Unit tests** beside the code, for the small exact things: address parsing, date arithmetic,
  formula translation, range spelling, style and date-format detection.
- **Round-trip tests** in `tests/`. They write a workbook with the writer, read it back, edit it, and
  read it again: `roundtrip.rs`, `read_extras.rs`, `write_features.rs`, `drawings.rs`. The `.xls` and
  XML Spreadsheet 2003 tests (`xls.rs`, `xml2003.rs`) build files record by record or tag by tag, so
  every kind of cell, text cut across records, dates and chart sheets are covered without needing
  real files.
  The `.xlsb` tests (`tests/xlsb.rs`) use workbooks Excel saved as `.xlsb` from a made-up `.xlsx` (kept
  beside them, made by `examples/gen_xlsb_source.rs`), and compare every cell, number format, merged area and
  formula with the `.xlsx`; record-level tests beside the code build binary sheets by hand.
- **Tests from other projects' bug reports.** Other spreadsheet libraries have long issue lists, and the
  bugs there are a fair guide to what goes wrong in this kind of code. Each bug that this crate could
  share was written up as a small test on a made-up file:
  - `tests/from_calamine.rs`: reader bugs from [calamine](https://github.com/tafia/calamine) (the 1904
    date flag lost to an extension element, sparse sheets, strict OOXML namespaces, a workbook part
    not called `workbook.xml`, UTF-16 parts, chart sheets in `.xls`, near-whole-second times, huge
    serials and more).
  - `tests/from_xlsxwriter.rs`: file problems reported against
    [rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter), where Excel refuses or repairs the
    file or a value is written wrongly (control characters in text, table headings, formula spellings,
    duplicate names, limits on links and notes and so on).
  - `tests/from_umya_spreadsheet.rs`: editing bugs reported against
    [umya-spreadsheet](https://github.com/MathNya/umya-spreadsheet): saves that lose or corrupt parts, and
    values Excel cannot open.

  Every test names the issue it comes from, so you can read the original report next to it.

All test data is **made up**. No real client or personal data is in the repository. The
`tests/private/` folder, for files that cannot be shared, is ignored by git and left out of the
published crate.

## Continuous integration

On every push and pull request, CI checks:

- `cargo fmt --all --check`;
- `cargo clippy --all-targets` with and without `--all-features`, with warnings as errors;
- `cargo doc --no-deps --all-features` with documentation warnings as errors, so a broken link in these
  docs fails the build;
- `cargo test` with and without all features, plus the documentation tests (every example in this guide),
  on **Linux, Windows and macOS**;
- a build on the **minimum supported Rust version** (1.88).

## Fuzzing

A fuzzer feeds a program millions of slightly changed inputs and watches for crashes, hangs and
runaway memory. The `fuzz/` folder holds four [cargo-fuzz](https://github.com/rust-fuzz/cargo-fuzz)
targets:

| Target | Feeds | Does |
| --- | --- | --- |
| `open` | Any bytes, as a whole workbook (`.xlsx` or `.xls`) | Reads it every way: sheets, names, tables, rows streamed, ranges with and without formulas, merged cells, serde rows. |
| `sheet_parts` | Mutated XML for the sheet, shared strings, styles and workbook parts, inside a well-formed package | The same, then an edit round trip. The package is kept well-formed so the mutations reach the XML parsers instead of breaking the zip. |
| `edit` | Any bytes, as a workbook | Edits it (append, set cells), saves it in memory and reads the result back. |
| `formula` | Any text | The formula translator in both directions. |

The only thing a fuzz target treats as a failure is a **panic, hang or runaway memory use**. Returning
an error is fine.

The fuzzer starts from small made-up workbooks that `fuzz/src/seeds.rs` writes with the crate's own
writer. **Never put real workbooks in the corpus**: the weekly run uploads what it finds.

A GitHub workflow (`.github/workflows/fuzz.yml`) runs every target for 20 minutes each **every Sunday
at 02:00 UTC**, and can be started by hand with a different length. It keeps each target's corpus between
runs and uploads any crashing input as an artifact. To run it yourself:

```sh
cd fuzz
cargo run --release --bin seeds -- corpus
cargo +nightly fuzz run open corpus/open
```

When the fuzzer finds a crash, the fix comes with a regression test. `tests/fuzz_regressions.rs` replays
the inputs the fuzzer found (kept in `tests/fuzz/`), and checks that each now gives a result or an
error, never a panic. They grew from made-up seeds, so they contain no real data.

## Checks in real Excel

Tests prove the file is well-formed and reads back; only Excel can say whether it opens without a
repair. Three examples write workbooks for that, with made-up data, for opening by hand:

- `examples/write_features.rs`: links, notes, a filter and rich text.
- `examples/write_edge_cases.rs`: the awkward cases other writers got wrong (control characters, odd sheet
  names, tables whose headings hold tabs and returns, emoji at the length limit).
- `examples/write_drawings.rs`: pictures and one of every kind of chart.

The `survey` tool (`compare/src/bin/survey.rs`) points the crate at a **folder of real workbooks**: it reads
every one, compares every cell with calamine's reading of the same file, and tries an edit round trip on
each `.xlsx`. It can save a number of the edited copies to a folder so you can open them in Excel and
check they open cleanly. The folder is only read; the per-file report may name private files, so keep it
out of git. `compare_calamine` and `compare_xls` do the cell-by-cell comparison for given files and
folders. These tools live in the unpublished `compare/` crate (`cargo run -p excel-compare --bin ...`),
so calamine is never a dependency of `excel`; its tests (`cargo test -p excel-compare`) check that
calamine reads what this crate decrypts and encrypts.

The README records one such run: Excel 97–2003 files, checked cell by cell against calamine on 271
real workbooks (937,569 cells), with every value matching.

## What this does not cover

- Tests and fuzzing cannot prove the absence of bugs. A file that does something nobody thought of can
  still break the crate.
- The crate does not run Excel in its tests. "Opens without a repair in Excel" is checked by hand with the
  examples above, not on every commit.
- Only the formats in [Old and odd files](crate::guide::old_and_odd_files) are read. Others give an error.

If you find a file that makes the crate panic, hang, use huge amounts of memory, or produces a file Excel
repairs, please open an issue. A small made-up file that shows the problem is the best report.
