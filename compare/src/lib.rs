//! Tools that check the `excel` crate against [calamine](https://github.com/tafia/calamine): every
//! cell of a workbook read by both and compared, and the reading times side by side. This crate is not
//! published, so calamine never becomes a dependency of `excel`. Run the tools with
//! `cargo run --release -p excel-compare --bin <name> -- <files>`.
