//! The functions a BIFF8 formula can name directly, by the number the file stores.
//!
//! Each entry is the name, the function number, the fewest and most arguments, and the class of each
//! argument: `V` a value, `R` a reference, `A` an array. The last class repeats for further arguments.
//! A function with the same least and most arguments is stored with a fixed count (`ptgFunc`); any
//! other is stored with the count written out (`ptgFuncVar`).

use std::collections::HashMap;
use std::sync::OnceLock;

/// One function of the BIFF8 table.
#[derive(Debug, Clone, Copy)]
pub(super) struct Func {
    pub name: &'static str,
    pub id: u16,
    pub min: u8,
    pub max: u8,
    pub params: &'static str,
    /// Whether the result can be a reference (so its token takes the class asked of it).
    pub returns_ref: bool,
}

impl Func {
    pub fn fixed(&self) -> bool {
        self.min == self.max
    }

    /// The class of argument `i`: `b'V'`, `b'R'` or `b'A'`.
    pub fn param(&self, i: usize) -> u8 {
        let p = self.params.as_bytes();
        if p.is_empty() { b'V' } else { p[i.min(p.len() - 1)] }
    }
}

const RETURNS_REF: &[&str] = &["IF", "CHOOSE", "INDEX", "OFFSET", "INDIRECT"];

/// (name, number, fewest arguments, most arguments, argument classes)
#[rustfmt::skip]
const TABLE: &[(&str, u16, u8, u8, &str)] = &[
    ("COUNT", 0, 1, 255, "R"), ("IF", 1, 2, 3, "VRR"), ("ISNA", 2, 1, 1, "V"), ("ISERROR", 3, 1, 1, "V"),
    ("SUM", 4, 1, 255, "R"), ("AVERAGE", 5, 1, 255, "R"), ("MIN", 6, 1, 255, "R"), ("MAX", 7, 1, 255, "R"),
    ("ROW", 8, 0, 1, "R"), ("COLUMN", 9, 0, 1, "R"), ("NA", 10, 0, 0, ""), ("NPV", 11, 2, 255, "VR"),
    ("STDEV", 12, 1, 255, "R"), ("DOLLAR", 13, 1, 2, "V"), ("FIXED", 14, 1, 3, "V"),
    ("SIN", 15, 1, 1, "V"), ("COS", 16, 1, 1, "V"), ("TAN", 17, 1, 1, "V"), ("ATAN", 18, 1, 1, "V"),
    ("PI", 19, 0, 0, ""), ("SQRT", 20, 1, 1, "V"), ("EXP", 21, 1, 1, "V"), ("LN", 22, 1, 1, "V"),
    ("LOG10", 23, 1, 1, "V"), ("ABS", 24, 1, 1, "V"), ("INT", 25, 1, 1, "V"), ("SIGN", 26, 1, 1, "V"),
    ("ROUND", 27, 2, 2, "V"), ("LOOKUP", 28, 2, 3, "VRR"), ("INDEX", 29, 2, 4, "RVVV"), ("REPT", 30, 2, 2, "V"),
    ("MID", 31, 3, 3, "V"), ("LEN", 32, 1, 1, "V"), ("VALUE", 33, 1, 1, "V"), ("TRUE", 34, 0, 0, ""),
    ("FALSE", 35, 0, 0, ""), ("AND", 36, 1, 255, "R"), ("OR", 37, 1, 255, "R"), ("NOT", 38, 1, 1, "V"),
    ("MOD", 39, 2, 2, "V"), ("DCOUNT", 40, 3, 3, "R"), ("DSUM", 41, 3, 3, "R"), ("DAVERAGE", 42, 3, 3, "R"),
    ("DMIN", 43, 3, 3, "R"), ("DMAX", 44, 3, 3, "R"), ("DSTDEV", 45, 3, 3, "R"), ("VAR", 46, 1, 255, "R"),
    ("DVAR", 47, 3, 3, "R"), ("TEXT", 48, 2, 2, "V"), ("LINEST", 49, 1, 4, "AAVV"), ("TREND", 50, 1, 4, "AAAV"),
    ("LOGEST", 51, 1, 4, "AAVV"), ("GROWTH", 52, 1, 4, "AAAV"), ("PV", 56, 3, 5, "V"), ("FV", 57, 3, 5, "V"),
    ("NPER", 58, 3, 5, "V"), ("PMT", 59, 3, 5, "V"), ("RATE", 60, 3, 6, "V"), ("MIRR", 61, 3, 3, "RVV"),
    ("IRR", 62, 1, 2, "RV"), ("RAND", 63, 0, 0, ""), ("MATCH", 64, 2, 3, "VRV"), ("DATE", 65, 3, 3, "V"),
    ("TIME", 66, 3, 3, "V"), ("DAY", 67, 1, 1, "V"), ("MONTH", 68, 1, 1, "V"), ("YEAR", 69, 1, 1, "V"),
    ("WEEKDAY", 70, 1, 2, "V"), ("HOUR", 71, 1, 1, "V"), ("MINUTE", 72, 1, 1, "V"), ("SECOND", 73, 1, 1, "V"),
    ("NOW", 74, 0, 0, ""), ("AREAS", 75, 1, 1, "R"), ("ROWS", 76, 1, 1, "R"), ("COLUMNS", 77, 1, 1, "R"),
    ("OFFSET", 78, 3, 5, "RV"), ("SEARCH", 82, 2, 3, "V"), ("TRANSPOSE", 83, 1, 1, "A"), ("TYPE", 86, 1, 1, "V"),
    ("ATAN2", 97, 2, 2, "V"), ("ASIN", 98, 1, 1, "V"), ("ACOS", 99, 1, 1, "V"), ("CHOOSE", 100, 2, 255, "VR"),
    ("HLOOKUP", 101, 3, 4, "VRVV"), ("VLOOKUP", 102, 3, 4, "VRVV"), ("ISREF", 105, 1, 1, "R"), ("LOG", 109, 1, 2, "V"),
    ("CHAR", 111, 1, 1, "V"), ("LOWER", 112, 1, 1, "V"), ("UPPER", 113, 1, 1, "V"), ("PROPER", 114, 1, 1, "V"),
    ("LEFT", 115, 1, 2, "V"), ("RIGHT", 116, 1, 2, "V"), ("EXACT", 117, 2, 2, "V"), ("TRIM", 118, 1, 1, "V"),
    ("REPLACE", 119, 4, 4, "V"), ("SUBSTITUTE", 120, 3, 4, "V"), ("CODE", 121, 1, 1, "V"), ("FIND", 124, 2, 3, "V"),
    ("CELL", 125, 1, 2, "VR"), ("ISERR", 126, 1, 1, "V"), ("ISTEXT", 127, 1, 1, "V"), ("ISNUMBER", 128, 1, 1, "V"),
    ("ISBLANK", 129, 1, 1, "V"), ("T", 130, 1, 1, "R"), ("N", 131, 1, 1, "R"), ("DATEVALUE", 140, 1, 1, "V"),
    ("TIMEVALUE", 141, 1, 1, "V"), ("SLN", 142, 3, 3, "V"), ("SYD", 143, 4, 4, "V"), ("DDB", 144, 4, 5, "V"),
    ("INDIRECT", 148, 1, 2, "V"), ("CLEAN", 162, 1, 1, "V"), ("MDETERM", 163, 1, 1, "A"), ("MINVERSE", 164, 1, 1, "A"),
    ("MMULT", 165, 2, 2, "A"), ("IPMT", 167, 4, 6, "V"), ("PPMT", 168, 4, 6, "V"), ("COUNTA", 169, 1, 255, "R"),
    ("PRODUCT", 183, 1, 255, "R"), ("FACT", 184, 1, 1, "V"), ("DPRODUCT", 189, 3, 3, "R"), ("ISNONTEXT", 190, 1, 1, "V"),
    ("STDEVP", 193, 1, 255, "R"), ("VARP", 194, 1, 255, "R"), ("DSTDEVP", 195, 3, 3, "R"), ("DVARP", 196, 3, 3, "R"),
    ("TRUNC", 197, 1, 2, "V"), ("ISLOGICAL", 198, 1, 1, "V"), ("DCOUNTA", 199, 3, 3, "R"), ("USDOLLAR", 204, 1, 2, "V"),
    ("FINDB", 205, 2, 3, "V"), ("SEARCHB", 206, 2, 3, "V"), ("REPLACEB", 207, 4, 4, "V"), ("LEFTB", 208, 1, 2, "V"),
    ("RIGHTB", 209, 1, 2, "V"), ("MIDB", 210, 3, 3, "V"), ("LENB", 211, 1, 1, "V"), ("ROUNDUP", 212, 2, 2, "V"),
    ("ROUNDDOWN", 213, 2, 2, "V"), ("ASC", 214, 1, 1, "V"), ("DBCS", 215, 1, 1, "V"), ("RANK", 216, 2, 3, "VRV"),
    ("ADDRESS", 219, 2, 5, "V"), ("DAYS360", 220, 2, 3, "V"), ("TODAY", 221, 0, 0, ""), ("VDB", 222, 5, 7, "V"),
    ("MEDIAN", 227, 1, 255, "R"), ("SUMPRODUCT", 228, 1, 255, "A"), ("SINH", 229, 1, 1, "V"), ("COSH", 230, 1, 1, "V"),
    ("TANH", 231, 1, 1, "V"), ("ASINH", 232, 1, 1, "V"), ("ACOSH", 233, 1, 1, "V"), ("ATANH", 234, 1, 1, "V"),
    ("DGET", 235, 3, 3, "R"), ("INFO", 244, 1, 1, "V"), ("DB", 247, 4, 5, "V"), ("FREQUENCY", 252, 2, 2, "R"),
    ("ERROR.TYPE", 261, 1, 1, "V"), ("AVEDEV", 269, 1, 255, "R"), ("BETADIST", 270, 3, 5, "V"), ("GAMMALN", 271, 1, 1, "V"),
    ("BETAINV", 272, 3, 5, "V"), ("BINOMDIST", 273, 4, 4, "V"), ("CHIDIST", 274, 2, 2, "V"), ("CHIINV", 275, 2, 2, "V"),
    ("COMBIN", 276, 2, 2, "V"), ("CONFIDENCE", 277, 3, 3, "V"), ("CRITBINOM", 278, 3, 3, "V"), ("EVEN", 279, 1, 1, "V"),
    ("EXPONDIST", 280, 3, 3, "V"), ("FDIST", 281, 3, 3, "V"), ("FINV", 282, 3, 3, "V"), ("FISHER", 283, 1, 1, "V"),
    ("FISHERINV", 284, 1, 1, "V"), ("FLOOR", 285, 2, 2, "V"), ("GAMMADIST", 286, 4, 4, "V"), ("GAMMAINV", 287, 3, 3, "V"),
    ("CEILING", 288, 2, 2, "V"), ("HYPGEOMDIST", 289, 4, 4, "V"), ("LOGNORMDIST", 290, 3, 3, "V"), ("LOGINV", 291, 3, 3, "V"),
    ("NEGBINOMDIST", 292, 3, 3, "V"), ("NORMDIST", 293, 4, 4, "V"), ("NORMSDIST", 294, 1, 1, "V"), ("NORMINV", 295, 3, 3, "V"),
    ("NORMSINV", 296, 1, 1, "V"), ("STANDARDIZE", 297, 3, 3, "V"), ("ODD", 298, 1, 1, "V"), ("PERMUT", 299, 2, 2, "V"),
    ("POISSON", 300, 3, 3, "V"), ("TDIST", 301, 3, 3, "V"), ("WEIBULL", 302, 4, 4, "V"), ("SUMXMY2", 303, 2, 2, "A"),
    ("SUMX2MY2", 304, 2, 2, "A"), ("SUMX2PY2", 305, 2, 2, "A"), ("CHITEST", 306, 2, 2, "A"), ("CORREL", 307, 2, 2, "A"),
    ("COVAR", 308, 2, 2, "A"), ("FORECAST", 309, 3, 3, "VA"), ("FTEST", 310, 2, 2, "A"), ("INTERCEPT", 311, 2, 2, "A"),
    ("PEARSON", 312, 2, 2, "A"), ("RSQ", 313, 2, 2, "A"), ("STEYX", 314, 2, 2, "A"), ("SLOPE", 315, 2, 2, "A"),
    ("TTEST", 316, 4, 4, "AAVV"), ("PROB", 317, 3, 4, "AAAV"), ("DEVSQ", 318, 1, 255, "R"), ("GEOMEAN", 319, 1, 255, "R"),
    ("HARMEAN", 320, 1, 255, "R"), ("SUMSQ", 321, 1, 255, "R"), ("KURT", 322, 1, 255, "R"), ("SKEW", 323, 1, 255, "R"),
    ("ZTEST", 324, 2, 3, "RV"), ("LARGE", 325, 2, 2, "RV"), ("SMALL", 326, 2, 2, "RV"), ("QUARTILE", 327, 2, 2, "RV"),
    ("PERCENTILE", 328, 2, 2, "RV"), ("PERCENTRANK", 329, 2, 3, "RV"), ("MODE", 330, 1, 255, "R"), ("TRIMMEAN", 331, 2, 2, "RV"),
    ("TINV", 332, 2, 2, "V"), ("CONCATENATE", 336, 1, 255, "V"), ("POWER", 337, 2, 2, "V"), ("RADIANS", 342, 1, 1, "V"),
    ("DEGREES", 343, 1, 1, "V"), ("SUBTOTAL", 344, 2, 255, "VR"), ("SUMIF", 345, 2, 3, "RVR"), ("COUNTIF", 346, 2, 2, "RV"),
    ("COUNTBLANK", 347, 1, 1, "R"), ("ISPMT", 350, 4, 4, "V"), ("DATEDIF", 351, 3, 3, "V"), ("ROMAN", 354, 1, 2, "V"),
    ("HYPERLINK", 359, 1, 2, "V"), ("PHONETIC", 360, 1, 1, "R"), ("AVERAGEA", 361, 1, 255, "R"), ("MAXA", 362, 1, 255, "R"),
    ("MINA", 363, 1, 255, "R"), ("STDEVPA", 364, 1, 255, "R"), ("VARPA", 365, 1, 255, "R"), ("STDEVA", 366, 1, 255, "R"),
    ("VARA", 367, 1, 255, "R"),
];

/// Functions newer than Excel 97 that the file stores as a call to a hidden name `_xlfn.NAME`.
/// (name, fewest arguments, most arguments, argument classes)
#[rustfmt::skip]
const FUTURE: &[(&str, u8, u8, &str)] = &[
    ("IFERROR", 2, 2, "V"),
    ("SUMIFS", 3, 255, "RRVRV"),
    ("COUNTIFS", 2, 255, "RV"),
    ("AVERAGEIF", 2, 3, "RVR"),
    ("AVERAGEIFS", 3, 255, "RRVRV"),
];

/// Functions of Excel's Analysis ToolPak, which the file stores as a call to an add-in function.
/// (name, fewest arguments, most arguments)
#[rustfmt::skip]
const ADD_IN: &[(&str, u8, u8)] = &[
    ("EDATE", 2, 2), ("EOMONTH", 2, 2), ("NETWORKDAYS", 2, 3), ("WORKDAY", 2, 3), ("YEARFRAC", 2, 3),
    ("WEEKNUM", 1, 2), ("ISEVEN", 1, 1), ("ISODD", 1, 1), ("MROUND", 2, 2), ("QUOTIENT", 2, 2),
    ("RANDBETWEEN", 2, 2), ("GCD", 1, 29), ("LCM", 1, 29), ("SQRTPI", 1, 1), ("FACTDOUBLE", 1, 1),
    ("MULTINOMIAL", 1, 29), ("CONVERT", 3, 3), ("DELTA", 1, 2), ("GESTEP", 1, 2), ("ERF", 1, 2), ("ERFC", 1, 1),
];

/// A function the file stores some other way than by number.
#[derive(Debug, Clone, Copy)]
pub(super) enum Called {
    /// A call to a hidden name (`_xlfn.IFERROR`).
    Future { name: &'static str, min: u8, max: u8, params: &'static str },
    /// A call to an add-in function.
    AddIn { name: &'static str, min: u8, max: u8 },
}

fn by_name() -> &'static HashMap<&'static str, Func> {
    static MAP: OnceLock<HashMap<&'static str, Func>> = OnceLock::new();
    MAP.get_or_init(|| {
        TABLE
            .iter()
            .map(|&(name, id, min, max, params)| (name, Func { name, id, min, max, params, returns_ref: RETURNS_REF.contains(&name) }))
            .collect()
    })
}

/// A function in the BIFF8 table, by name in any case.
pub(super) fn lookup(name: &str) -> Option<Func> {
    by_name().get(name.to_ascii_uppercase().as_str()).copied()
}

/// A function stored as a hidden-name or add-in call, by name in any case.
pub(super) fn lookup_called(name: &str) -> Option<Called> {
    let up = name.to_ascii_uppercase();
    if let Some(&(name, min, max, params)) = FUTURE.iter().find(|f| f.0 == up) {
        return Some(Called::Future { name, min, max, params });
    }
    ADD_IN.iter().find(|f| f.0 == up).map(|&(name, min, max)| Called::AddIn { name, min, max })
}
