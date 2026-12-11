//! Data validation rules (Data › Data Validation) read from a worksheet.

use crate::cell::Area;
use crate::error::Result;
use crate::xml::{Event, Reader, local};

/// A data validation rule found on a sheet, from [`Workbook::data_validations`](crate::Workbook::data_validations):
/// a dropdown list or limits on what may be typed into some cells.
///
/// Formulas are as stored in the file, without a leading `=`: a list's source reads `Lists!$A$2:$A$9`
/// or `InsurerList`, and a typed list of choices reads `"Open,Closed"`, quotes included. The rules
/// this crate writes are [`write::DataValidation`](crate::write::DataValidation).
///
/// ```
/// use excel::Area;
/// use excel::write::{DataValidation, Workbook as Writer};
/// # let bytes = {
/// let mut w = Writer::new();
/// let id = w.add_sheet("Form")?;
/// w.sheet(id).data_validation(DataValidation::list_of(Area::new(1, 0, 20, 0), &["Open", "Closed"]));
/// #     w.to_bytes()?
/// # };
///
/// let book = excel::Workbook::from_bytes(bytes)?;
/// let rules = book.data_validations("Form")?;
/// assert_eq!(rules[0].kind, "list");
/// assert_eq!(rules[0].sqref, "A2:A21");
/// assert_eq!(rules[0].formula1.as_deref(), Some("\"Open,Closed\""));
/// assert_eq!(rules[0].error_style, "stop");
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct Validation {
    /// What is allowed, as Excel's file names it: `list`, `whole`, `decimal`, `date`, `time`,
    /// `textLength`, `custom`, or `none` (any value; only the input message is used).
    pub kind: String,
    /// How a value is compared with the formulas, for kinds that compare: `between`, `notBetween`,
    /// `equal`, `notEqual`, `greaterThan`, `lessThan`, `greaterThanOrEqual` or `lessThanOrEqual`.
    /// `None` for `list`, `custom` and `none`.
    pub operator: Option<String>,
    /// The cells the rule covers, as stored: one or more areas separated by spaces, such as `A2:A100 C2`.
    pub sqref: String,
    /// The cells the rule covers, as areas (pieces of `sqref` that are not cell areas are left out).
    pub areas: Vec<Area>,
    /// The first formula: the list or its source, the limit, or the custom formula.
    pub formula1: Option<String>,
    /// The second formula: the upper limit of `between` and `notBetween`.
    pub formula2: Option<String>,
    /// What happens to a value that breaks the rule: `stop` (refused), `warning` or `information`.
    pub error_style: String,
    /// The title of the message shown for a value that breaks the rule.
    pub error_title: Option<String>,
    /// The message shown for a value that breaks the rule.
    pub error: Option<String>,
    /// The title of the hint shown when a cell is selected.
    pub prompt_title: Option<String>,
    /// The hint shown when a cell is selected.
    pub prompt: Option<String>,
    /// Whether an empty cell passes (Excel's "Ignore blank").
    pub allow_blank: bool,
    /// Whether a list shows its dropdown arrow.
    pub show_dropdown: bool,
    /// Whether the error message is shown (when off, any value is accepted).
    pub show_error: bool,
    /// Whether the hint is shown.
    pub show_prompt: bool,
}

fn flag(v: Option<&[u8]>) -> bool {
    matches!(v, Some(b"1" | b"true"))
}

/// The rules in what follows a worksheet's cell data: the `<dataValidations>` element, and the
/// `x14:dataValidations` extension Excel uses for some rules that point at other sheets.
pub(crate) fn parse_validations(tail: &[u8]) -> Vec<Validation> {
    let mut out = Vec::new();
    let mut r = Reader::new(tail);
    loop {
        let (t, empty) = match r.next() {
            Event::Start(t) if t.local_name() == b"dataValidation" => (t, false),
            Event::Empty(t) if t.local_name() == b"dataValidation" => (t, true),
            Event::Eof => break,
            _ => continue,
        };
        let kind = t.attr_str(b"type").map_or_else(|| "none".to_string(), |k| k.into_owned());
        let compares = matches!(kind.as_str(), "whole" | "decimal" | "date" | "time" | "textLength");
        let operator = compares.then(|| t.attr_str(b"operator").map_or_else(|| "between".to_string(), |o| o.into_owned()));
        let mut v = Validation {
            operator,
            sqref: t.attr_str(b"sqref").map(|s| s.into_owned()).unwrap_or_default(),
            areas: Vec::new(),
            formula1: None,
            formula2: None,
            error_style: t.attr_str(b"errorStyle").map_or_else(|| "stop".to_string(), |s| s.into_owned()),
            error_title: t.attr_str(b"errorTitle").map(|s| s.into_owned()),
            error: t.attr_str(b"error").map(|s| s.into_owned()),
            prompt_title: t.attr_str(b"promptTitle").map(|s| s.into_owned()),
            prompt: t.attr_str(b"prompt").map(|s| s.into_owned()),
            allow_blank: flag(t.attr(b"allowBlank")),
            // Excel's flag is inverted: showDropDown="1" hides the arrow.
            show_dropdown: !flag(t.attr(b"showDropDown")),
            show_error: flag(t.attr(b"showErrorMessage")),
            show_prompt: flag(t.attr(b"showInputMessage")),
            kind,
        };
        if !empty {
            loop {
                match r.next() {
                    Event::Start(c) => match c.local_name() {
                        b"formula1" => v.formula1 = Some(r.read_text()),
                        b"formula2" => v.formula2 = Some(r.read_text()),
                        // The extension's areas are an element (`xm:sqref`), not an attribute.
                        b"sqref" => v.sqref = r.read_text(),
                        _ => r.skip_element(),
                    },
                    Event::End(n) if local(n) == b"dataValidation" => break,
                    Event::Eof => break,
                    _ => {}
                }
            }
        }
        v.sqref = v.sqref.trim().to_string();
        v.areas = v.sqref.split_whitespace().filter_map(|p| Area::parse(p).ok()).collect();
        out.push(v);
    }
    out
}

pub(crate) fn validations_of(part: &str, stream: impl std::io::Read) -> Result<Vec<Validation>> {
    Ok(super::after_cell_data(part, stream)?.map(|tail| parse_validations(&tail)).unwrap_or_default())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_plain_and_extension_rules() {
        let tail = br#"</sheetData><dataValidations count="2"><dataValidation type="whole" allowBlank="1" showErrorMessage="1" errorTitle="No" error="1 to 9" sqref="B2:B9 D4"><formula1>1</formula1><formula2>9</formula2></dataValidation><dataValidation sqref="E1" prompt="hi" showInputMessage="1"/></dataValidations><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list" errorStyle="warning" showDropDown="1"><x14:formula1><xm:f>Lists!$A$2:$A$9</xm:f></x14:formula1><xm:sqref>A2:A100</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
        let v = parse_validations(tail);
        assert_eq!(v.len(), 3);
        assert_eq!(v[0].kind, "whole");
        assert_eq!(v[0].operator.as_deref(), Some("between"));
        assert_eq!(v[0].areas, [Area::parse("B2:B9").unwrap(), Area::parse("D4").unwrap()]);
        assert_eq!((v[0].formula1.as_deref(), v[0].formula2.as_deref()), (Some("1"), Some("9")));
        assert_eq!((v[0].error_title.as_deref(), v[0].error.as_deref()), (Some("No"), Some("1 to 9")));
        assert!(v[0].allow_blank && v[0].show_error && !v[0].show_prompt);
        assert_eq!(v[1].kind, "none");
        assert_eq!(v[1].prompt.as_deref(), Some("hi"));
        assert_eq!(v[2].kind, "list");
        assert_eq!(v[2].operator, None);
        assert_eq!(v[2].sqref, "A2:A100");
        assert_eq!(v[2].formula1.as_deref(), Some("Lists!$A$2:$A$9"));
        assert_eq!(v[2].error_style, "warning");
        assert!(!v[2].show_dropdown && !v[2].allow_blank);
    }
}
