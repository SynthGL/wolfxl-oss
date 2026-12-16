use jiff::civil::{Date, DateTime, Time};

/// Parse a timezone-free ISO cell timestamp, discarding fractional digits
/// beyond nanoseconds. A timezone suffix is not part of this cell format.
pub fn parse_iso_datetime(text: &str) -> Option<DateTime> {
    let mut input = text;
    if let Some((_, fraction)) = text.split_once('.') {
        if fraction.len() > 9 && fraction.bytes().all(|b| b.is_ascii_digit()) {
            input = &text[..text.len() - fraction.len() + 9];
        }
    }
    DateTime::strptime("%Y-%m-%dT%H:%M:%S%.f", input).ok()
}

#[derive(Debug, Clone, PartialEq)]
pub enum CellValue {
    Empty,
    String(String),
    Int(i64),
    Float(f64),
    Bool(bool),
    Date(Date),
    DateTime(DateTime),
    Time(Time),
    Error(String),
}

impl CellValue {
    pub fn is_empty(&self) -> bool {
        matches!(self, CellValue::Empty)
    }

    pub fn type_name(&self) -> &'static str {
        match self {
            CellValue::Empty => "empty",
            CellValue::String(_) => "string",
            CellValue::Int(_) => "int",
            CellValue::Float(_) => "float",
            CellValue::Bool(_) => "bool",
            CellValue::Date(_) => "date",
            CellValue::DateTime(_) => "datetime",
            CellValue::Time(_) => "time",
            CellValue::Error(_) => "error",
        }
    }
}

#[derive(Debug, Clone)]
pub struct Cell {
    pub value: CellValue,
    /// Excel number format string applied to this cell, if any.
    /// Examples: "0.00", "$#,##0.00", "0%", "yyyy-mm-dd".
    pub number_format: Option<String>,
}

impl Cell {
    pub fn empty() -> Self {
        Self {
            value: CellValue::Empty,
            number_format: None,
        }
    }
}
