//! Adding elements to package parts in the place the schema wants them, leaving every other byte as
//! it was: tables, data validations and defined names.

use crate::error::{Result, xml_error};
use crate::escape::{escape_attr_into, escape_plain_into};
use crate::xml::{Event, Reader};

/// A worksheet's children, in schema order (CT_Worksheet), from `sheetData` on.
pub(super) const SHEET_ORDER: &[&[u8]] = &[
    b"sheetData",
    b"sheetCalcPr",
    b"sheetProtection",
    b"protectedRanges",
    b"scenarios",
    b"autoFilter",
    b"sortState",
    b"dataConsolidate",
    b"customSheetViews",
    b"mergeCells",
    b"phoneticPr",
    b"conditionalFormatting",
    b"dataValidations",
    b"hyperlinks",
    b"printOptions",
    b"pageMargins",
    b"pageSetup",
    b"headerFooter",
    b"rowBreaks",
    b"colBreaks",
    b"customProperties",
    b"cellWatches",
    b"ignoredErrors",
    b"smartTags",
    b"drawing",
    b"legacyDrawing",
    b"legacyDrawingHF",
    b"drawingHF",
    b"picture",
    b"oleObjects",
    b"controls",
    b"webPublishItems",
    b"tableParts",
    b"extLst",
];

/// A workbook's children, in schema order (CT_Workbook), from `sheets` on.
pub(super) const WORKBOOK_ORDER: &[&[u8]] = &[
    b"sheets",
    b"functionGroups",
    b"externalReferences",
    b"definedNames",
    b"calcPr",
    b"oleSize",
    b"customWorkbookViews",
    b"pivotCaches",
    b"smartTagPr",
    b"smartTagTypes",
    b"webPublishing",
    b"fileRecoveryPr",
    b"webPublishObjects",
    b"extLst",
];

const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL_NS_STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";

fn rank(order: &[&[u8]], name: &[u8]) -> Option<usize> {
    // Excel wraps OLE objects and controls in mc:AlternateContent, where they would be.
    let name: &[u8] = if name == b"AlternateContent" { b"oleObjects" } else { name };
    order.iter().position(|n| *n == name)
}

/// One child element: its local name and where it is, end tag included.
#[derive(Debug)]
pub(super) struct Child {
    pub name: Vec<u8>,
    pub start: usize,
    pub end: usize,
}

impl Child {
    fn is_empty_tag(&self, xml: &[u8]) -> bool {
        xml[..self.end].ends_with(b"/>")
    }
}

/// The root element: where its content starts, and its namespace prefix (`x:` or nothing).
pub(super) struct Root {
    pub tag_start: usize,
    pub content: usize,
    pub prefix: String,
}

pub(super) fn root(xml: &[u8], part: &str) -> Result<Root> {
    let mut r = Reader::new(xml);
    loop {
        let before = r.position();
        match r.next() {
            Event::Start(t) => {
                let name = String::from_utf8_lossy(t.name);
                let prefix = name.rsplit_once(':').map(|(p, _)| format!("{p}:")).unwrap_or_default();
                return Ok(Root { tag_start: before, content: r.position(), prefix });
            }
            Event::Eof | Event::Empty(_) => return Err(xml_error(part, "no root element")),
            _ => {}
        }
    }
}

/// The children of the element whose content starts at `from`, and where its end tag starts.
pub(super) fn children(xml: &[u8], from: usize) -> (Vec<Child>, usize) {
    let mut r = Reader::new(&xml[from..]);
    let mut out = Vec::new();
    loop {
        let before = r.position();
        match r.next() {
            Event::Start(t) => {
                let name = t.local_name().to_vec();
                r.skip_element();
                out.push(Child { name, start: from + before, end: from + r.position() });
            }
            Event::Empty(t) => out.push(Child { name: t.local_name().to_vec(), start: from + before, end: from + r.position() }),
            Event::End(_) | Event::Eof => return (out, from + before),
            _ => {}
        }
    }
}

/// Where a new child called `name` goes: before the first child that comes after it in `order`, or
/// before the parent's end tag.
fn slot(order: &[&[u8]], kids: &[Child], close: usize, name: &[u8]) -> usize {
    let mine = rank(order, name).expect("the element is in the order");
    kids.iter().find(|c| rank(order, &c.name).is_some_and(|r| r > mine)).map_or(close, |c| c.start)
}

fn splice(xml: &[u8], at: usize, end: usize, with: &[u8]) -> Vec<u8> {
    [&xml[..at], with, &xml[end..]].concat()
}

/// Adds `items` (elements called `item`) to the container child `container` of the root, creating
/// the container in its schema place if the part has none, and setting its `count`.
pub(super) fn add_to_container(
    xml: &[u8],
    part: &str,
    order: &[&[u8]],
    container: &[u8],
    item: &[u8],
    items: &[u8],
    new: usize,
) -> Result<Vec<u8>> {
    let root = root(xml, part)?;
    let p = &root.prefix;
    let (kids, close) = children(xml, root.content);
    let name = String::from_utf8_lossy(container);
    let Some(c) = kids.iter().find(|c| c.name == container) else {
        let at = slot(order, &kids, close, container);
        let element = [format!("<{p}{name} count=\"{new}\">").as_bytes(), items, format!("</{p}{name}>").as_bytes()].concat();
        return Ok(splice(xml, at, at, &element));
    };
    if c.is_empty_tag(xml) {
        let tag = &xml[c.start..c.end - 2];
        let start = [super::drop_attr(tag, b"count").as_slice(), format!(" count=\"{new}\">").as_bytes()].concat();
        let element = [start.as_slice(), items, format!("</{p}{name}>").as_bytes()].concat();
        return Ok(splice(xml, c.start, c.end, &element));
    }
    let gt = c.start + memchr::memchr(b'>', &xml[c.start..c.end]).ok_or_else(|| xml_error(part, "a tag cut short"))?;
    let (inside, end_tag) = children(xml, gt + 1);
    let had = inside.iter().filter(|k| k.name == item).count();
    let start = [super::drop_attr(&xml[c.start..gt], b"count").as_slice(), format!(" count=\"{}\">", had + new).as_bytes()].concat();
    Ok([&xml[..c.start], start.as_slice(), &xml[gt + 1..end_tag], items, &xml[end_tag..]].concat())
}

/// The prefix the root binds to the relationships namespace, adding `xmlns:r` (or another free
/// prefix) to the root tag if it binds none.
pub(super) fn relationship_prefix(xml: &[u8], part: &str) -> Result<(Vec<u8>, String)> {
    let root = root(xml, part)?;
    let tag = &xml[root.tag_start..root.content];
    let mut r = Reader::new(tag);
    let (Event::Start(t) | Event::Empty(t)) = r.next() else { return Err(xml_error(part, "no root element")) };
    let mut taken = Vec::new();
    for (k, v) in t.attrs() {
        if let Some(p) = k.strip_prefix(b"xmlns:") {
            let p = String::from_utf8_lossy(p).into_owned();
            if v == REL_NS.as_bytes() || v == REL_NS_STRICT.as_bytes() {
                return Ok((xml.to_vec(), p));
            }
            taken.push(p);
        }
    }
    let prefix = ["r", "rel", "rels"].into_iter().find(|p| !taken.iter().any(|t| t == p)).unwrap_or("r_").to_string();
    // The root's start tag ends at `content - 1` (`>`).
    let at = root.content - 1;
    let decl = format!(" xmlns:{prefix}=\"{REL_NS}\"");
    Ok((splice(xml, at, at, decl.as_bytes()), prefix))
}

/// Adds a relationship and returns the part with it, and its id.
pub(super) fn add_relationship(rels: &[u8], part: &str, kind: &str, target: &str) -> Result<(Vec<u8>, String)> {
    let mut ids = Vec::new();
    let mut r = Reader::new(rels);
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"Relationship" => {
                ids.push(t.attr_str(b"Id").unwrap_or_default().into_owned());
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let id = (1..).map(|n| format!("rId{n}")).find(|id| !ids.iter().any(|i| i == id)).expect("ids run out");
    let mut element = Vec::new();
    element.extend_from_slice(format!("<Relationship Id=\"{id}\" Type=\"").as_bytes());
    escape_attr_into(&mut element, kind);
    element.extend_from_slice(b"\" Target=\"");
    escape_attr_into(&mut element, target);
    element.extend_from_slice(b"\"/>");
    let root = root(rels, part)?;
    let (_, close) = children(rels, root.content);
    Ok((splice(rels, close, close, &element), id))
}

/// A relationships part with none in it yet.
pub(super) fn empty_rels() -> Vec<u8> {
    b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>".to_vec()
}

/// `[Content_Types].xml` with an override for a new part.
pub(super) fn add_override(ct: &[u8], part: &str, content_type: &str) -> Result<Vec<u8>> {
    let root = root(ct, "[Content_Types].xml")?;
    let (_, close) = children(ct, root.content);
    let mut element = b"<Override PartName=\"/".to_vec();
    escape_attr_into(&mut element, part);
    element.extend_from_slice(b"\" ContentType=\"");
    escape_attr_into(&mut element, content_type);
    element.extend_from_slice(b"\"/>");
    Ok(splice(ct, close, close, &element))
}

/// The target of a relationship from `from` to `to`, relative to `from`'s folder.
pub(super) fn relative_target(from: &str, to: &str) -> String {
    let mut dir: Vec<&str> = from.split('/').collect();
    dir.pop();
    let to: Vec<&str> = to.split('/').collect();
    let common = dir.iter().zip(&to).take_while(|(a, b)| a == b).count().min(to.len() - 1);
    format!("{}{}", "../".repeat(dir.len() - common), to[common..].join("/"))
}

/// A change to the workbook's defined names.
#[derive(Debug, Clone)]
pub(super) enum NameEdit {
    Define { name: String, formula: String, sheet: Option<usize> },
    Remove { name: String, sheet: Option<usize> },
}

impl NameEdit {
    pub fn key(&self) -> (&str, Option<usize>) {
        match self {
            NameEdit::Define { name, sheet, .. } | NameEdit::Remove { name, sheet } => (name, *sheet),
        }
    }
}

/// Excel's order for defined names: by name ignoring case, then a workbook name before sheet ones.
fn name_order(name: &str, sheet: Option<usize>) -> (String, Option<usize>) {
    (name.to_lowercase(), sheet)
}

/// workbook.xml with one name defined, replaced or removed.
pub(super) fn apply_name_edit(xml: &[u8], part: &str, edit: &NameEdit) -> Result<Vec<u8>> {
    let root = root(xml, part)?;
    let p = &root.prefix;
    let element = match edit {
        NameEdit::Define { name, formula, sheet } => {
            let mut e = format!("<{p}definedName name=\"").into_bytes();
            escape_attr_into(&mut e, name);
            e.push(b'"');
            if let Some(s) = sheet {
                e.extend_from_slice(format!(" localSheetId=\"{s}\"").as_bytes());
            }
            e.push(b'>');
            escape_plain_into(&mut e, formula);
            e.extend_from_slice(format!("</{p}definedName>").as_bytes());
            Some(e)
        }
        NameEdit::Remove { .. } => None,
    };
    let (name, sheet) = edit.key();
    let (kids, close) = children(xml, root.content);
    let container = kids.iter().find(|c| c.name == b"definedNames");
    let Some(c) = container.filter(|c| !c.is_empty_tag(xml)) else {
        let Some(element) = element else { return Ok(xml.to_vec()) };
        let whole = [format!("<{p}definedNames>").as_bytes(), &element, format!("</{p}definedNames>").as_bytes()].concat();
        return Ok(match container {
            Some(c) => splice(xml, c.start, c.end, &whole),
            None => {
                let at = slot(WORKBOOK_ORDER, &kids, close, b"definedNames");
                splice(xml, at, at, &whole)
            }
        });
    };
    let gt = c.start + memchr::memchr(b'>', &xml[c.start..c.end]).ok_or_else(|| xml_error(part, "a tag cut short"))?;
    let (names, end_tag) = children(xml, gt + 1);
    let names: Vec<(&Child, String, Option<usize>)> = names
        .iter()
        .filter(|k| k.name == b"definedName")
        .map(|k| {
            let mut r = Reader::new(&xml[k.start..k.end]);
            match r.next() {
                Event::Start(t) | Event::Empty(t) => {
                    (k, t.attr_str(b"name").unwrap_or_default().into_owned(), t.attr_str(b"localSheetId").and_then(|v| v.parse().ok()))
                }
                _ => (k, String::new(), None),
            }
        })
        .collect();
    let same = names.iter().find(|(_, n, s)| n.eq_ignore_ascii_case(name) && *s == sheet);
    Ok(match (element, same) {
        (Some(e), Some((k, _, _))) => splice(xml, k.start, k.end, &e),
        (Some(e), None) => {
            let mine = name_order(name, sheet);
            let at = names.iter().find(|(_, n, s)| name_order(n, *s) > mine).map_or(end_tag, |(k, _, _)| k.start);
            splice(xml, at, at, &e)
        }
        (None, Some(_)) if names.len() == 1 => splice(xml, c.start, c.end, b""),
        (None, Some((k, _, _))) => splice(xml, k.start, k.end, b""),
        (None, None) => xml.to_vec(),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn relative_targets() {
        assert_eq!(relative_target("xl/worksheets/sheet1.xml", "xl/tables/table3.xml"), "../tables/table3.xml");
        assert_eq!(relative_target("xl/workbook.xml", "xl/tables/table1.xml"), "tables/table1.xml");
        assert_eq!(relative_target("sheet.xml", "xl/t.xml"), "xl/t.xml");
    }

    #[test]
    fn containers_go_in_schema_order() {
        let xml = b"<worksheet><sheetData/><mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/></mergeCells><pageMargins/><tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>";
        let out = add_to_container(xml, "s", SHEET_ORDER, b"dataValidations", b"dataValidation", b"<dataValidation/>", 1).unwrap();
        let s = String::from_utf8(out).unwrap();
        assert!(s.contains("</mergeCells><dataValidations count=\"1\"><dataValidation/></dataValidations><pageMargins/>"), "{s}");
        let out = add_to_container(s.as_bytes(), "s", SHEET_ORDER, b"tableParts", b"tablePart", b"<tablePart r:id=\"rId2\"/>", 1).unwrap();
        let s = String::from_utf8(out).unwrap();
        assert!(s.contains("<tableParts count=\"2\"><tablePart r:id=\"rId1\"/><tablePart r:id=\"rId2\"/></tableParts></worksheet>"), "{s}");
        let xml = b"<x:worksheet><x:sheetData/><x:dataValidations count=\"0\"/><x:extLst/></x:worksheet>";
        let out = add_to_container(xml, "s", SHEET_ORDER, b"dataValidations", b"dataValidation", b"<x:dataValidation/>", 1).unwrap();
        assert_eq!(
            String::from_utf8(out).unwrap(),
            "<x:worksheet><x:sheetData/><x:dataValidations count=\"1\"><x:dataValidation/></x:dataValidations><x:extLst/></x:worksheet>"
        );
    }

    #[test]
    fn names_stay_sorted() {
        let define = |n: &str, s| NameEdit::Define { name: n.into(), formula: "S!$A$1".into(), sheet: s };
        let xml = b"<workbook><bookViews/><sheets><sheet/></sheets><calcPr/></workbook>".to_vec();
        let xml = apply_name_edit(&xml, "w", &define("Middle", None)).unwrap();
        assert!(
            String::from_utf8_lossy(&xml)
                .contains("</sheets><definedNames><definedName name=\"Middle\">S!$A$1</definedName></definedNames><calcPr/>")
        );
        let xml = apply_name_edit(&xml, "w", &define("alpha", None)).unwrap();
        let xml = apply_name_edit(&xml, "w", &define("Zed", Some(0))).unwrap();
        let xml = apply_name_edit(&xml, "w", &define("middle", Some(1))).unwrap();
        let s = String::from_utf8(xml.clone()).unwrap();
        let order: Vec<usize> = ["\"alpha\"", "\"Middle\"", "\"middle\"", "\"Zed\""].iter().map(|n| s.find(n).unwrap()).collect();
        assert!(order.windows(2).all(|w| w[0] < w[1]), "{s}");
        let xml = apply_name_edit(&xml, "w", &NameEdit::Define { name: "MIDDLE".into(), formula: "T!$B$2".into(), sheet: None }).unwrap();
        let s = String::from_utf8(xml.clone()).unwrap();
        assert!(s.contains("<definedName name=\"MIDDLE\">T!$B$2</definedName>") && !s.contains("\"Middle\""), "{s}");
        let mut xml = xml;
        for (n, sh) in [("alpha", None), ("MIDDLE", None), ("middle", Some(1)), ("Zed", Some(0))] {
            xml = apply_name_edit(&xml, "w", &NameEdit::Remove { name: n.into(), sheet: sh }).unwrap();
        }
        assert_eq!(String::from_utf8(xml).unwrap(), "<workbook><bookViews/><sheets><sheet/></sheets><calcPr/></workbook>");
    }

    #[test]
    fn adds_the_relationships_namespace() {
        let (xml, p) = relationship_prefix(b"<worksheet xmlns=\"m\"><sheetData/></worksheet>", "s").unwrap();
        assert_eq!(p, "r");
        assert_eq!(String::from_utf8(xml).unwrap(), format!("<worksheet xmlns=\"m\" xmlns:r=\"{REL_NS}\"><sheetData/></worksheet>"));
        let kept = format!("<worksheet xmlns:rr=\"{REL_NS}\"><sheetData/></worksheet>");
        let (xml, p) = relationship_prefix(kept.as_bytes(), "s").unwrap();
        assert_eq!((xml.as_slice(), p.as_str()), (kept.as_bytes(), "rr"));
    }
}
