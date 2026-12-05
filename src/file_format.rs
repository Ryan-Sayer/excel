//! Which kind of file a workbook is, or is to be written as.

/// A kind of spreadsheet file.
///
/// [`Workbook::format`](crate::Workbook::format) says which one a workbook was read from (worked out from
/// its contents, never its name), and [`write::Workbook::to_bytes_as`](crate::write::Workbook::to_bytes_as)
/// takes one to choose what to write.
///
/// ```
/// use excel::FileFormat;
///
/// let bytes = excel::write::Workbook::new().to_bytes()?;
/// assert_eq!(excel::Workbook::from_bytes(bytes)?.format(), FileFormat::Xlsx);
/// assert_eq!(FileFormat::Xlsx.extension(), "xlsx");
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum FileFormat {
    /// Office Open XML: `.xlsx`, and `.xlsm` (the same package with macros).
    Xlsx,
    /// Excel 97–2003 binary workbook (BIFF8).
    Xls,
    /// XML Spreadsheet 2003: plain XML, usually saved with an `.xls` name.
    Xml2003,
    /// Comma-separated (or tab, semicolon or pipe-separated) text: `.csv`, `.tsv`, `.txt`. A workbook
    /// read from one has a single sheet. See [CSV and TSV](crate::guide::csv).
    Csv,
    /// Excel binary workbook: `.xlsb`, a zip package of binary records.
    Xlsb,
    /// OpenDocument spreadsheet: `.ods` (and the flat `.fods` XML form, which is read the same way).
    Ods,
}

impl FileFormat {
    /// The usual file extension, without the dot.
    pub fn extension(self) -> &'static str {
        match self {
            FileFormat::Xlsx => "xlsx",
            FileFormat::Xls | FileFormat::Xml2003 => "xls",
            FileFormat::Csv => "csv",
            FileFormat::Xlsb => "xlsb",
            FileFormat::Ods => "ods",
        }
    }
}
