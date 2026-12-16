use jiff::civil::{Date, Time};
use jiff::{SignedDuration, Span};

use crate::cell::{parse_iso_date, parse_iso_datetime, Cell, CellValue};
use crate::error::{Error, Result};
use crate::format::{classify_format, FormatCategory};
use wolfxl_reader::{
    Cell as NativeCell, CellDataType, CellValue as NativeCellValue, WorksheetData,
};

pub struct Sheet {
    pub name: String,
    rows: Vec<Vec<Cell>>,
    origin: (u32, u32),
    tables: Vec<String>,
    legacy_error_names: bool,
}

impl Sheet {
    // Independently authored Community adapter over the admitted MIT value models.
    pub(crate) fn read_native<'a, E: std::fmt::Display>(
        name: &str,
        data: std::result::Result<WorksheetData, E>,
        epoch1904: bool,
        legacy_error_names: bool,
        format_code: impl Fn(u32) -> Option<&'a str>,
    ) -> Result<Self> {
        let data =
            data.map_err(|error| Error::Xlsx(format!("read range for {name:?}: {error}")))?;
        let tables = data.tables.into_iter().map(|entry| entry.name).collect();
        let bounds = native_bounds(&data.cells);
        let (rows, origin) = match bounds {
            None => (Vec::new(), (0, 0)),
            Some((top, left, bottom, right)) => {
                let mut rows = vec![
                    vec![Cell::empty(); (right - left + 1) as usize];
                    (bottom - top + 1) as usize
                ];
                for cell in data.cells.into_iter().filter(has_value_or_formula) {
                    let r = (cell.row - top) as usize;
                    let c = (cell.col - left) as usize;
                    let number_format = cell
                        .style_id
                        .and_then(&format_code)
                        .filter(|code| {
                            !code.trim().is_empty() && !code.eq_ignore_ascii_case("general")
                        })
                        .map(str::to_owned);
                    let value = native_to_cell_value(cell, number_format.as_deref(), epoch1904);
                    rows[r][c] = Cell {
                        value,
                        number_format,
                    };
                }
                (rows, (top - 1, left - 1))
            }
        };
        Ok(Self {
            name: name.to_owned(),
            rows,
            origin,
            tables,
            legacy_error_names,
        })
    }

    pub(crate) fn table_names(&self) -> &[String] {
        &self.tables
    }

    /// Absolute zero-based origin of the compact populated rectangle.
    pub fn origin(&self) -> (u32, u32) {
        self.origin
    }

    /// Resolve an absolute A1 coordinate into the compact row grid.
    pub fn get_at_address(&self, address: &str) -> Option<&Cell> {
        let (row, column) = crate::ooxml::a1_to_row_col(&address.replace('$', "")).ok()?;
        let r = row.checked_sub(self.origin.0)? as usize;
        let c = column.checked_sub(self.origin.1)? as usize;
        self.rows.get(r)?.get(c)
    }

    /// Convert a compact grid coordinate into an absolute A1 address.
    pub fn cell_address(&self, row: usize, column: usize) -> String {
        let mut column = u64::from(self.origin.1) + column as u64 + 1;
        let mut letters = Vec::new();
        while column != 0 {
            letters.push(b'A' + ((column - 1) % 26) as u8);
            column = (column - 1) / 26;
        }
        letters.reverse();
        format!(
            "{}{}",
            String::from_utf8(letters).expect("ASCII"),
            u64::from(self.origin.0) + row as u64 + 1
        )
    }

    /// Historical CLI spelling; canonical error literals remain in stored values.
    pub fn error_text<'a>(&self, literal: &'a str) -> &'a str {
        if self.legacy_error_names {
            match literal {
                "#DIV/0!" => "Div0",
                "#N/A" => "NA",
                "#NAME?" => "Name",
                "#NULL!" => "Null",
                "#NUM!" => "Num",
                "#REF!" => "Ref",
                "#VALUE!" => "Value",
                "#GETTING_DATA" => "GettingData",
                _ => literal,
            }
        } else {
            literal
        }
    }

    pub fn dimensions(&self) -> (usize, usize) {
        let h = self.rows.len();
        let w = self.rows.first().map(|r| r.len()).unwrap_or(0);
        (h, w)
    }

    /// Test-only constructor: build a `Sheet` from a pre-shaped grid without
    /// round-tripping through xlsx. Lets crate-internal tests (e.g. the
    /// classifier in `map.rs`) cover branches the committed fixtures don't
    /// exercise.
    #[cfg(test)]
    pub(crate) fn from_rows_for_test(name: &str, rows: Vec<Vec<Cell>>) -> Self {
        Self {
            name: name.to_string(),
            rows,
            origin: (0, 0),
            tables: Vec::new(),
            legacy_error_names: false,
        }
    }

    /// Build a `Sheet` from a pre-shaped grid. Used by the CSV backend
    /// internally; also public so third-party callers (notably the
    /// PyO3 bridge in the sibling `wolfxl` cdylib) can feed externally-
    /// sourced rows through `infer_sheet_schema` / `classify_sheet`
    /// without reading from disk. No styles / number formats are
    /// attached - callers with that information should set
    /// `Cell::number_format` on the cells they build.
    pub fn from_rows(name: String, rows: Vec<Vec<Cell>>) -> Self {
        Self {
            name,
            rows,
            origin: (0, 0),
            tables: Vec::new(),
            legacy_error_names: false,
        }
    }

    pub fn rows(&self) -> &[Vec<Cell>] {
        &self.rows
    }

    pub fn row(&self, idx: usize) -> Option<&[Cell]> {
        self.rows.get(idx).map(|r| r.as_slice())
    }

    /// First row stringified - the conventional "header" row for table-shaped
    /// sheets. Empty cells become empty strings so position is preserved.
    pub fn headers(&self) -> Vec<String> {
        self.rows
            .first()
            .map(|row| {
                row.iter()
                    .map(|c| match &c.value {
                        CellValue::String(s) => s.clone(),
                        CellValue::Empty => String::new(),
                        CellValue::Error(error) => self.error_text(error).to_owned(),
                        other => format_value_plain(other),
                    })
                    .collect()
            })
            .unwrap_or_default()
    }
}

fn has_value_or_formula(cell: &NativeCell) -> bool {
    cell.formula.is_some() || !matches!(cell.value, NativeCellValue::Empty)
}

fn native_bounds(cells: &[NativeCell]) -> Option<(u32, u32, u32, u32)> {
    let mut iter = cells.iter().filter(|cell| has_value_or_formula(cell));
    let first = iter.next()?;
    let mut min_row = first.row;
    let mut min_col = first.col;
    let mut max_row = first.row;
    let mut max_col = first.col;
    for cell in iter {
        min_row = min_row.min(cell.row);
        min_col = min_col.min(cell.col);
        max_row = max_row.max(cell.row);
        max_col = max_col.max(cell.col);
    }
    Some((min_row, min_col, max_row, max_col))
}

fn native_to_cell_value(
    cell: NativeCell,
    number_format: Option<&str>,
    date1904: bool,
) -> CellValue {
    match cell.value {
        NativeCellValue::Empty => CellValue::Empty,
        NativeCellValue::String(text) => {
            if cell.data_type == CellDataType::DateIso {
                parse_iso_datetime_or_string(&text)
            } else {
                CellValue::String(text)
            }
        }
        // Shared-string cells are never `t="d"`; the core model owns its text.
        NativeCellValue::SharedString(text) => CellValue::String(text.to_string()),
        NativeCellValue::Bool(b) => CellValue::Bool(b),
        NativeCellValue::Error(e) => CellValue::Error(e),
        NativeCellValue::Number(n) => native_number_to_cell_value(n, number_format, date1904),
    }
}

fn native_number_to_cell_value(
    value: f64,
    number_format: Option<&str>,
    date1904: bool,
) -> CellValue {
    match number_format.map(classify_format) {
        Some(FormatCategory::Date | FormatCategory::Time | FormatCategory::DateTime) => {
            excel_serial_to_datetime_with_epoch(value, date1904)
        }
        _ if value.fract() == 0.0 && value.abs() < (i64::MAX as f64) => {
            CellValue::Int(value as i64)
        }
        _ => CellValue::Float(value),
    }
}

fn format_value_plain(v: &CellValue) -> String {
    match v {
        CellValue::Empty => String::new(),
        CellValue::String(s) => s.clone(),
        CellValue::Int(n) => n.to_string(),
        CellValue::Float(n) => n.to_string(),
        CellValue::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        CellValue::Date(d) => d.strftime("%Y-%m-%d").to_string(),
        CellValue::DateTime(dt) => dt.strftime("%Y-%m-%d %H:%M:%S").to_string(),
        CellValue::Time(t) => t.strftime("%H:%M:%S").to_string(),
        CellValue::Error(e) => e.clone(),
    }
}

/// Excel serial date → civil date or time. Sub-day fractions become Time; ≥1.0 with no
/// fractional part becomes Date; otherwise DateTime. Serial 0.0 is the Excel
/// epoch but for time-formatted cells means midnight; route it to Time(0,0,0)
/// to match openpyxl rather than returning the epoch date.
#[cfg(test)]
fn excel_serial_to_datetime(serial: f64) -> CellValue {
    excel_serial_to_datetime_with_epoch(serial, false)
}

fn excel_serial_to_datetime_with_epoch(serial: f64, date1904: bool) -> CellValue {
    if (0.0..1.0).contains(&serial) {
        // A fraction rounding to 86,400 seconds wraps to the next midnight.
        let seconds = SignedDuration::from_secs((serial * 86_400.0).round() as i64);
        return CellValue::Time(Time::midnight().wrapping_add(seconds));
    }
    let mut days = serial.trunc() as i64;
    let frac = serial.fract();
    // Excel's 1900 leap-year bug: serial 60 maps to the non-existent
    // 1900-02-29. openpyxl uses base 1899-12-30 (instead of 1899-12-31) to
    // dodge the bug for serials >= 60, but that leaves serials 1..59 off by
    // one day. The +1 correction restores serial 1 -> 1900-01-01 etc., which
    // matches openpyxl.utils.datetime.from_excel.
    if !date1904 && serial > 0.0 && serial < 60.0 {
        days += 1;
    }
    let Some(date) = days_to_date_from_excel_base(days, date1904) else {
        return CellValue::Float(serial);
    };
    if frac.abs() < f64::EPSILON {
        return CellValue::Date(date);
    }
    // Signed seconds borrow from the preceding day for -0.5 and carry
    // into the next day when a fraction rounds to 86,400 seconds.
    let seconds = SignedDuration::from_secs((frac * 86_400.0).round() as i64);
    match date.at(0, 0, 0, 0).checked_add(seconds) {
        Ok(dt) if dt.year() >= 1 => CellValue::DateTime(dt),
        _ => CellValue::Float(serial),
    }
}

fn days_to_date_from_excel_base(days: i64, date1904: bool) -> Option<Date> {
    let base = if date1904 {
        Date::constant(1904, 1, 1)
    } else {
        Date::constant(1899, 12, 30)
    };
    base.checked_add(Span::new().try_days(days).ok()?)
        .ok()
        .filter(|date| date.year() >= 1)
}

fn parse_iso_datetime_or_string(s: &str) -> CellValue {
    if let Some(dt) = parse_iso_datetime(s) {
        return CellValue::DateTime(dt);
    }
    if let Some(d) = parse_iso_date(s) {
        return CellValue::Date(d);
    }
    CellValue::String(s.to_string())
}

#[cfg(test)]
mod tests {
    use jiff::civil::date as ymd;

    use super::*;

    fn date(value: CellValue) -> Date {
        match value {
            CellValue::Date(d) => d,
            other => panic!("expected Date, got {other:?}"),
        }
    }

    #[test]
    fn excel_serial_matches_openpyxl_for_pre_leap_serials() {
        // openpyxl maps serial 1 -> 1900-01-01 thanks to its +1 correction
        // for serials in (0, 60). Serial 59 -> 1900-02-28.
        assert_eq!(date(excel_serial_to_datetime(1.0)), ymd(1900, 1, 1));
        assert_eq!(date(excel_serial_to_datetime(59.0)), ymd(1900, 2, 28));
        // Serial 61 -> 1900-03-01 (Excel's fake serial-60 leap day is skipped).
        assert_eq!(date(excel_serial_to_datetime(61.0)), ymd(1900, 3, 1));
        // A modern serial: 44197 -> 2021-01-01.
        assert_eq!(date(excel_serial_to_datetime(44197.0)), ymd(2021, 1, 1));
    }

    #[test]
    fn serials_outside_python_date_range_stay_numeric() {
        for (mac, last) in [(false, 2_958_465.0), (true, 2_957_003.0)] {
            assert_eq!(
                date(excel_serial_to_datetime_with_epoch(last, mac)),
                ymd(9999, 12, 31)
            );
            for n in [
                last + 0.99999999,
                last + 1.0,
                -5_000_000.0,
                f64::MIN,
                f64::MAX,
            ] {
                assert_eq!(
                    excel_serial_to_datetime_with_epoch(n, mac),
                    CellValue::Float(n)
                );
            }
        }
    }

    #[test]
    fn iso_cells_accept_zero_padded_positive_years() {
        let date = ymd(2000, 1, 1);
        assert_eq!(
            parse_iso_datetime_or_string("+002000-01-01"),
            CellValue::Date(date)
        );
        assert_eq!(
            parse_iso_datetime_or_string("+002000-01-01T12:00:00.1234567899"),
            CellValue::DateTime(date.at(12, 0, 0, 123_456_789))
        );
    }

    #[test]
    fn iso_cells_keep_nanoseconds_but_reject_offsets_and_invalid_years() {
        assert_eq!(
            parse_iso_datetime_or_string("2024-02-29T01:02:03.1234567899"),
            CellValue::DateTime(ymd(2024, 2, 29).at(1, 2, 3, 123_456_789))
        );
        for raw in [
            "2024-02-29T01:02:03+01:00",
            "+10000-01-01",
            "-10000-01-01",
            "+010000-01-01",
            "+010000-01-01T12:00:00",
            "002000-01-01",
            "+00+2000-01-01",
            "+00x000-01-01T12:00:00",
            "+-01-01",
        ] {
            assert_eq!(
                parse_iso_datetime_or_string(raw),
                CellValue::String(raw.into())
            );
        }
    }

    #[test]
    fn excel_serial_negative_does_not_wrap() {
        // Bad/sentinel serials shouldn't panic or produce a date in the
        // far future via u64 wrap. Fall back to the epoch.
        let value = excel_serial_to_datetime(-100.0);
        let d = date(value);
        assert!(d.year() < 1900, "got {d}");
    }

    #[test]
    fn excel_serial_sub_day_near_midnight_carries_to_zero_time() {
        // 0.99999999 rounds to 86_400 secs (h=24 is invalid). The prior
        // fallback emitted CellValue::Float(serial), silently demoting a
        // time-typed cell to a numeric. The carry should land on
        // Time(00:00:00) — equivalent of "next midnight" with no date to
        // carry into.
        let value = excel_serial_to_datetime(0.99999999);
        match value {
            CellValue::Time(t) => {
                assert_eq!(t, Time::midnight());
            }
            other => panic!("expected Time(00:00:00), got {other:?}"),
        }
    }

    #[test]
    fn excel_serial_zero_returns_midnight_time() {
        // Serial 0 is the Excel epoch (1899-12-30) but for time-formatted
        // cells means midnight. openpyxl returns Time(0,0,0) here; we
        // match that rather than emitting the epoch date.
        let value = excel_serial_to_datetime(0.0);
        match value {
            CellValue::Time(t) => {
                assert_eq!(t, Time::midnight());
            }
            other => panic!("expected Time(00:00:00), got {other:?}"),
        }
    }

    #[test]
    fn excel_serial_negative_fractional_borrows_into_prior_day() {
        // Serial -0.5 means "12:00 the day before 1899-12-30", i.e.
        // 1899-12-29 12:00:00. The prior code computed
        // `(frac * 86_400).round() as u32` where frac was -0.5; the
        // negative→u32 cast wrapped to a huge positive, and the
        // "carry into next day" branch then emitted a corrupted
        // far-future datetime. Signed arithmetic with a borrow keeps
        // the result in the representable range and on the
        // correct calendar day.
        let value = excel_serial_to_datetime(-0.5);
        match value {
            CellValue::DateTime(dt) => {
                assert_eq!(
                    dt.date(),
                    ymd(1899, 12, 29),
                    "expected borrow into prior day, got {dt}",
                );
                assert_eq!(dt.time(), Time::new(12, 0, 0, 0).unwrap());
            }
            other => panic!("expected DateTime, got {other:?}"),
        }
    }

    #[test]
    fn excel_serial_carries_near_midnight_fraction_to_next_day() {
        // 44197 + 0.99999999 rounds up to 86_400 secs in the day-fraction
        // calc; that must carry into 2021-01-02 00:00:00 instead of clamping
        // to 23:00:00 on 2021-01-01.
        let value = excel_serial_to_datetime(44197.0 + 0.99999999);
        match value {
            CellValue::DateTime(dt) => {
                assert_eq!(dt.date(), ymd(2021, 1, 2));
                assert_eq!(dt.time(), Time::midnight());
            }
            other => panic!("expected DateTime, got {other:?}"),
        }
    }
}
