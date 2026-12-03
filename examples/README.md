# Examples

Run any of these from the crate's folder with `cargo run --example <name>`. The ones that time things
should be run in release mode (`cargo run --release --example <name>`), because debug builds are far
slower. Each file starts with a comment saying what it shows and how to run it.

Two of them need no input at all and show the crate working on made-up data. The rest take your own
workbooks.

## Write a workbook (made-up data, no input needed)

| Example | What it shows |
| --- | --- |
| [`write_features.rs`](write_features.rs) | Hyperlinks (web, email, a place in the workbook), notes, a filter on a plain range and rich text. Writes `write_features.xlsx`, or the path you give. |
| [`write_drawings.rs`](write_drawings.rs) | A picture and one of every kind of chart (column, bar, line, pie, doughnut, scatter, area; plain, stacked and percent stacked). Writes `target/write_drawings.xlsx`, or the path you give. |
| [`write_edge_cases.rs`](write_edge_cases.rs) | The awkward cases other writers got wrong: control characters, sheet names with quotes and hyphens, tables whose headings hold tabs and returns, emoji at the length limit. For opening in Excel to check there is no repair box. Writes `target/write_edge_cases.xlsx`. |

```sh
cargo run --example write_features
cargo run --example write_drawings
```

## Read and compare your own workbooks

| Example | What it shows | Usage |
| --- | --- | --- |
| [`diff_books.rs`](diff_books.rs) | Two workbooks compared sheet by sheet: values, and formulas as Excel shows them. | `-- a.xlsx b.xlsx` |
| [`compare_calamine.rs`](compare_calamine.rs) | Every cell of each workbook read with this crate and with calamine and compared, with the time each took. | `-- book.xlsx [more.xlsx ...]` |
| [`compare_xls.rs`](compare_xls.rs) | The same for every `.xls` under the folders you give (password-protected files are counted and skipped). | `-- folder [more folders ...]` |
| [`survey.rs`](survey.rs) | A whole folder of real workbooks: reads each one, compares every cell with calamine, and tries an edit round trip on each `.xlsx` in memory. Can save some edited copies for opening in Excel. Writes a per-file report, which may name private files, so keep it out of git. | `-- <folder> <report.txt> [edited-copies-folder [how-many]]` |

```sh
cargo run --release --example diff_books -- before.xlsx after.xlsx
```

## Edit

| Example | What it shows | Usage |
| --- | --- | --- |
| [`append_probe.rs`](append_probe.rs) | `Editor::append` on a real workbook: appends copies of a table's last row, saves, reads the result back and prints the new rows. Open the output in Excel to check it. | `-- in.xlsx Table out.xlsx 10` |

## Measure

| Example | What it shows | Usage |
| --- | --- | --- |
| [`bench_read.rs`](bench_read.rs) | Times `Workbook::rows` (one thread, streaming) and `Workbook::range` (the whole sheet, every core) on each sheet of the workbooks you give it, and prints the median of several runs. It can time calamine's reader on the same files too. With no arguments it builds a made-up workbook first. | `-- [workbook.xlsx ...]` |
| [`bench_write.rs`](bench_write.rs) | Times building and saving a made-up workbook of 300,000 rows and 8 columns, in memory, and prints the median of several runs. | none |

Timings depend on your machine and your files. Measure on the ones you care about.

```sh
cargo run --release --example bench_read -- my-big-file.xlsx
cargo run --release --example bench_write
```

## The comparison examples need calamine

`calamine` is a dev-dependency, used only by `bench_read`, `compare_calamine`, `compare_xls` and
`survey`. It is not a dependency of the crate.

## Keep private files out of git

The examples that read your workbooks only read them, and never write next to them. Some print or
save file names and cell contents (`survey`'s report, `append_probe`'s rows). Do not commit those, and
do not put real workbooks in the repository.
