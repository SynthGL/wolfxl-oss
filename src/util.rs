use pyo3::prelude::*;
use pyo3::types::PyDict;
use pyo3::IntoPyObject;

use jiff::civil::{DateTime, Time};
use wolfxl_core::cell::parse_iso_date;

type PyObject = Py<PyAny>;

pub fn a1_to_row_col(a1: &str) -> Result<(u32, u32), String> {
    let mut col: u32 = 0;
    let mut row_digits = String::new();

    for ch in a1.chars() {
        if ch.is_ascii_alphabetic() {
            let uc = ch.to_ascii_uppercase() as u8;
            let val = (uc - b'A' + 1) as u32;
            col = col * 26 + val;
        } else if ch.is_ascii_digit() {
            row_digits.push(ch);
        } else {
            return Err(format!("Invalid cell reference: {a1}"));
        }
    }

    if col == 0 || row_digits.is_empty() {
        return Err(format!("Invalid cell reference: {a1}"));
    }

    let row_1: u32 = row_digits
        .parse()
        .map_err(|_| format!("Invalid cell reference: {a1}"))?;
    if row_1 == 0 {
        return Err(format!("Invalid cell reference: {a1}"));
    }

    Ok((row_1 - 1, col - 1))
}

pub(crate) fn cell_blank(py: Python<'_>) -> PyResult<PyObject> {
    let d = PyDict::new(py);
    // The Python harness treats missing "value" as blank.
    d.set_item("type", "blank")?;
    Ok(d.into())
}

pub(crate) fn cell_with_value<'py, V: IntoPyObject<'py>>(
    py: Python<'py>,
    t: &str,
    value: V,
) -> PyResult<PyObject> {
    let d = PyDict::new(py);
    d.set_item("type", t)?;
    d.set_item("value", value)?;
    Ok(d.into())
}

pub(crate) fn parse_iso_datetime(s: &str) -> Option<DateTime> {
    if let Some(dt) = wolfxl_core::cell::parse_iso_datetime(s.trim_end_matches('Z')) {
        return Some(dt);
    }

    // RFC 3339 also allows a space or lowercase 't' and an explicit
    // offset. Validate it without shifting the local wall clock to UTC.
    let zone_at = 19 + s.get(19..)?.find(['+', '-', '−', 'Z', 'z'])?;
    let (local, zone) = s.split_at(zone_at);
    if !matches!(zone, "Z" | "z") {
        let offset = zone.strip_prefix(['+', '-', '−'])?;
        if offset.len() != 5 || offset.as_bytes()[2] != b':' {
            return None;
        }
        Time::strptime("%H:%M", offset).ok()?;
    }
    let bytes = local.as_bytes();
    if !bytes[0].is_ascii_digit()
        || !matches!(bytes[10], b'T' | b't' | b' ')
        || bytes.get(19).is_some_and(|&b| b != b'.')
    {
        return None;
    }
    let date = parse_iso_date(local.get(..10)?)?;
    let clock = local.get(11..)?;
    let clock = if clock.len() > 18 && clock.get(18..)?.bytes().all(|b| b.is_ascii_digit()) {
        &clock[..18]
    } else {
        clock
    };
    Some(date.to_datetime(Time::strptime("%H:%M:%S%.f", clock).ok()?))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn expanded_years_work_for_naive_timestamps_but_not_rfc3339_offsets() {
        let expected = jiff::civil::date(2000, 1, 1).at(12, 0, 0, 0);
        assert_eq!(
            parse_iso_datetime("+002000-01-01T12:00:00Z"),
            Some(expected)
        );
        assert_eq!(parse_iso_datetime("+002000-01-01T12:00:00+01:00"), None);
        assert_eq!(parse_iso_datetime("+010000-01-01T12:00:00Z"), None);
    }

    #[test]
    fn aware_dates_preserve_wall_time_and_fraction() {
        let expected = jiff::civil::date(2024, 2, 29).at(0, 15, 30, 123_456_789);
        for raw in [
            "2024-02-29T00:15:30.1234567891+05:30",
            "2024-02-29 00:15:30.123456789-04:00",
            "2024-02-29t00:15:30.123456789z",
            "2024-02-29T00:15:30.123456789Z",
        ] {
            assert_eq!(parse_iso_datetime(raw), Some(expected));
        }
        for bad in [
            "2024-02-29T00:15:30+24:00",
            "2024-02-29T00:15:30+05",
            "2024-02-29T00:15:3.5+05:30",
            "+10000-01-01T00:00:00Z",
            "-10000-01-01T00:00:00Z",
        ] {
            assert_eq!(parse_iso_datetime(bad), None);
        }
    }
}
