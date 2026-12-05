//! Splitting CSV text into records and fields, and working out the delimiter.

use std::borrow::Cow;

use memchr::{memchr, memchr3};

/// One field of a record.
pub(crate) struct Field<'a> {
    pub text: Cow<'a, str>,
    /// It was written inside quotes.
    pub quoted: bool,
}

/// Reads records one at a time. `delimiter` and `quote` must be ASCII and different, and not line
/// breaks, so every cut falls on a character boundary.
pub(crate) struct Parser<'a> {
    src: &'a str,
    pos: usize,
    delimiter: u8,
    quote: u8,
}

impl<'a> Parser<'a> {
    pub fn new(src: &'a str, delimiter: u8, quote: u8) -> Self {
        Parser { src, pos: 0, delimiter, quote }
    }

    /// Reads the next record into `fields`; false at the end of the text. A line break ends a record
    /// (CRLF, LF or CR) unless it is inside quotes, and a break at the very end does not start another
    /// record. A quote opening in the middle of an unquoted field is just a character; text after a
    /// closing quote is kept, so a sloppy file is read, not refused; a quote left open runs to the end.
    pub fn next_record(&mut self, fields: &mut Vec<Field<'a>>) -> bool {
        fields.clear();
        let bytes = self.src.as_bytes();
        if self.pos >= bytes.len() {
            return false;
        }
        loop {
            let field = self.next_field();
            fields.push(field);
            match bytes.get(self.pos) {
                Some(&b) if b == self.delimiter => self.pos += 1,
                Some(b'\r') => {
                    self.pos += 1;
                    if bytes.get(self.pos) == Some(&b'\n') {
                        self.pos += 1;
                    }
                    return true;
                }
                Some(b'\n') => {
                    self.pos += 1;
                    return true;
                }
                _ => return true,
            }
        }
    }

    fn next_field(&mut self) -> Field<'a> {
        let src = self.src;
        let bytes = src.as_bytes();
        if bytes.get(self.pos) != Some(&self.quote) {
            let rest = &bytes[self.pos..];
            let end = self.pos + memchr3(self.delimiter, b'\n', b'\r', rest).unwrap_or(rest.len());
            let text = &src[self.pos..end];
            self.pos = end;
            return Field { text: Cow::Borrowed(text), quoted: false };
        }
        self.pos += 1;
        let mut piece_start = self.pos;
        let mut owned: Option<String> = None;
        let closed_at = loop {
            match memchr(self.quote, &bytes[self.pos..]) {
                None => {
                    self.pos = bytes.len();
                    break bytes.len();
                }
                Some(i) => {
                    let q = self.pos + i;
                    if bytes.get(q + 1) == Some(&self.quote) {
                        // A doubled quote is one quote inside the field.
                        owned.get_or_insert_with(String::new).push_str(&src[piece_start..=q]);
                        self.pos = q + 2;
                        piece_start = self.pos;
                    } else {
                        self.pos = q + 1;
                        break q;
                    }
                }
            }
        };
        let last = &src[piece_start..closed_at];
        // Anything between the closing quote and the next delimiter or line break stays in the text.
        let rest = &bytes[self.pos.min(bytes.len())..];
        let tail_end = self.pos.min(bytes.len()) + memchr3(self.delimiter, b'\n', b'\r', rest).unwrap_or(rest.len());
        let tail = &src[self.pos.min(bytes.len())..tail_end];
        self.pos = tail_end;
        let text = match owned {
            None if tail.is_empty() => Cow::Borrowed(last),
            None => Cow::Owned([last, tail].concat()),
            Some(mut s) => {
                s.push_str(last);
                s.push_str(tail);
                Cow::Owned(s)
            }
        };
        Field { text, quoted: true }
    }
}

/// What looking at the start of a file found out about its delimiter.
#[derive(Debug, Clone, Copy)]
pub(crate) struct Detected {
    pub delimiter: u8,
    /// Every non-blank record sampled has the same number of fields.
    pub consistent: bool,
    /// How many non-blank records were sampled.
    pub records: usize,
}

const SAMPLE_BYTES: usize = 64 * 1024;
const SAMPLE_RECORDS: usize = 40;

/// Tries `,` `;` tab and `|` on the first lines and says which fits best: the one that gives the same
/// number of fields (two or more) on the most lines, then the one with more fields. `None` when none
/// gives two fields on a line.
pub(crate) fn detect(text: &str, quote: u8) -> Option<Detected> {
    let mut end = text.len().min(SAMPLE_BYTES);
    while !text.is_char_boundary(end) {
        end -= 1;
    }
    let truncated = end < text.len();
    let sample = &text[..end];
    let mut best: Option<((usize, usize), Detected)> = None;
    let mut fields = Vec::new();
    for &delimiter in b",;\t|" {
        if delimiter == quote {
            continue;
        }
        let mut parser = Parser::new(sample, delimiter, quote);
        let mut counts: Vec<usize> = Vec::new();
        let mut ran_out = true;
        while parser.next_record(&mut fields) {
            if counts.len() == SAMPLE_RECORDS {
                ran_out = false;
                break;
            }
            let blank = fields.len() == 1 && fields[0].text.is_empty();
            if !blank {
                counts.push(fields.len());
            }
        }
        // The last record of a cut-off sample may be cut short.
        if truncated && ran_out && counts.len() > 1 {
            counts.pop();
        }
        if counts.is_empty() {
            continue;
        }
        let mut sorted = counts.clone();
        sorted.sort_unstable();
        let (mut mode, mut mode_run, mut run) = (sorted[0], 0, 0);
        let mut prev = sorted[0];
        for &c in &sorted {
            run = if c == prev { run + 1 } else { 1 };
            prev = c;
            if run > mode_run {
                mode = c;
                mode_run = run;
            }
        }
        if mode < 2 {
            continue;
        }
        let found = Detected { delimiter, consistent: mode_run == counts.len(), records: counts.len() };
        let score = (mode_run * 1000 / counts.len(), mode);
        if best.as_ref().is_none_or(|(s, _)| score > *s) {
            best = Some((score, found));
        }
    }
    best.map(|(_, d)| d)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn records(text: &str, delimiter: u8) -> Vec<Vec<(String, bool)>> {
        let mut p = Parser::new(text, delimiter, b'"');
        let mut fields = Vec::new();
        let mut out = Vec::new();
        while p.next_record(&mut fields) {
            out.push(fields.iter().map(|f| (f.text.to_string(), f.quoted)).collect());
        }
        out
    }

    fn plain(text: &str) -> Vec<Vec<String>> {
        records(text, b',').into_iter().map(|r| r.into_iter().map(|f| f.0).collect()).collect()
    }

    #[test]
    fn line_endings() {
        let want = vec![vec!["a", "b"], vec!["c", "d"]];
        for text in ["a,b\r\nc,d\r\n", "a,b\nc,d\n", "a,b\rc,d\r", "a,b\nc,d"] {
            assert_eq!(plain(text), want, "{text:?}");
        }
    }

    #[test]
    fn quoting() {
        assert_eq!(plain("\"a,b\",\"say \"\"hi\"\"\",\"line\nbreak\"\n"), vec![vec!["a,b", "say \"hi\"", "line\nbreak"]]);
        assert_eq!(plain("\"\"\"\"\n"), vec![vec!["\""]]);
        assert_eq!(plain("a\"b,c\n"), vec![vec!["a\"b", "c"]]);
        let quoted = |text: &str, i: usize| records(text, b',')[0][i].1;
        assert!(quoted("\"x\",y\n", 0));
        assert!(!quoted("\"x\",y\n", 1));
    }

    #[test]
    fn sloppy_files_are_read() {
        assert_eq!(plain("\"ab\"cd,e\n"), vec![vec!["abcd", "e"]]);
        assert_eq!(plain("\"never closed,x\ny"), vec![vec!["never closed,x\ny"]]);
        assert_eq!(plain("a,b,"), vec![vec!["a", "b", ""]]);
        assert_eq!(plain(",\n"), vec![vec!["", ""]]);
    }

    #[test]
    fn blank_lines_are_records() {
        assert_eq!(plain("a\n\nb\n"), vec![vec!["a"], vec![""], vec!["b"]]);
        assert_eq!(plain(""), Vec::<Vec<String>>::new());
    }

    #[test]
    fn utf8_text_is_cut_on_boundaries() {
        assert_eq!(plain("é,日本,😀\n"), vec![vec!["é", "日本", "😀"]]);
    }

    #[test]
    fn detects_the_delimiter() {
        let d = |t: &str| detect(t, b'"').map(|d| d.delimiter);
        assert_eq!(d("a,b,c\n1,2,3\n"), Some(b','));
        assert_eq!(d("a;b;c\n1,5;2,5;3\n"), Some(b';'));
        assert_eq!(d("a\tb\n1\t2\n"), Some(b'\t'));
        assert_eq!(d("a|b\n1|2\n"), Some(b'|'));
        // Commas inside quotes do not count.
        assert_eq!(d("name;note\nx;\"a, b, c\"\ny;\"d, e\"\n"), Some(b';'));
        assert_eq!(d("one\ntwo\n"), None);
        assert!(detect("a,b\nc\nd,e,f\n", b'"').is_none());
        assert!(!detect("a,b\nc,d\ne,f,g\n", b'"').unwrap().consistent);
    }
}
