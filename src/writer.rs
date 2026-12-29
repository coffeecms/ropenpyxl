//! High-performance workbook writer backed by rust_xlsxwriter.
//!
//! Python sends values across the FFI boundary once per cell (or once per
//! whole row in bulk mode).  Strings are borrowed directly from Python during
//! the call, and formats are interned once and reused for every cell.

use std::collections::HashMap;
use std::path::PathBuf;

use calamine::{Data, ExcelDateTime as CalExcelDateTime};
use pyo3::exceptions::{
    PyIndexError, PyKeyError, PyOSError, PyRuntimeError, PyTypeError, PyValueError,
};
use pyo3::prelude::*;
use pyo3::types::{
    PyAny, PyBool, PyBytes, PyDate, PyDateTime, PyDelta, PyDict, PyFloat, PyInt, PyString, PyTime,
};
use rust_xlsxwriter::{
    DocProperties, ExcelDateTime, Format, Formula, Image, IntoExcelDateTime, Workbook, Worksheet,
    XlsxError,
};

use crate::reader::{hyperlink_url, NativeReader, SheetCache};
use crate::style::{calamine_style_key, calamine_style_to_format, format_from_spec};
use crate::utils::column_letter;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum MemoryMode {
    Standard,
    LowMemory,
    ConstantMemory,
}

impl MemoryMode {
    fn parse(value: &str) -> PyResult<Self> {
        match value {
            "standard" => Ok(MemoryMode::Standard),
            "low_memory" => Ok(MemoryMode::LowMemory),
            "constant_memory" => Ok(MemoryMode::ConstantMemory),
            other => Err(PyValueError::new_err(format!(
                "invalid memory_mode '{other}'; expected 'standard', 'low_memory' or 'constant_memory'"
            ))),
        }
    }
}

/// Map rust_xlsxwriter errors onto sensible Python exception types.
pub fn map_xlsx_err(err: XlsxError) -> PyErr {
    match err {
        XlsxError::IoError(io_err) => PyOSError::new_err(format!("I/O error: {io_err}")),
        other => PyValueError::new_err(other.to_string()),
    }
}

fn closed_error() -> PyErr {
    PyRuntimeError::new_err("workbook is closed (it has already been saved)")
}

const MAX_EXCEL_ROWS: u32 = 1_048_576;
const MAX_EXCEL_COLS: u32 = 16_384;

fn validate_col(col: u32) -> PyResult<u16> {
    if col >= MAX_EXCEL_COLS {
        return Err(PyValueError::new_err(format!(
            "column index {col} is outside Excel's limit of {MAX_EXCEL_COLS} columns"
        )));
    }
    Ok(col as u16)
}

fn validate_cell(row: u32, col: u32) -> PyResult<u16> {
    if row >= MAX_EXCEL_ROWS {
        return Err(PyValueError::new_err(format!(
            "row index {row} is outside Excel's limit of {MAX_EXCEL_ROWS} rows"
        )));
    }
    validate_col(col)
}

// ---------------------------------------------------------------------------
// Python dict helpers for document properties
// ---------------------------------------------------------------------------

fn prop_string(dict: &Bound<'_, PyDict>, key: &str) -> Option<String> {
    let value = dict.get_item(key).ok()??;
    if value.is_none() {
        return None;
    }
    value
        .extract::<String>()
        .ok()
        .filter(|text| !text.is_empty())
}

// ---------------------------------------------------------------------------
// Writing Python values
// ---------------------------------------------------------------------------

fn write_number_value(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    number: f64,
    format: Option<&Format>,
) -> PyResult<()> {
    if !number.is_finite() {
        return Err(PyValueError::new_err(
            "NaN and infinity are not valid Excel numbers",
        ));
    }
    match format {
        Some(format) => ws
            .write_number_with_format(row, col, number, format)
            .map(|_| ())
            .map_err(map_xlsx_err),
        None => ws
            .write_number(row, col, number)
            .map(|_| ())
            .map_err(map_xlsx_err),
    }
}

fn write_bool_value(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    value: bool,
    format: Option<&Format>,
) -> PyResult<()> {
    match format {
        Some(format) => ws
            .write_boolean_with_format(row, col, value, format)
            .map(|_| ())
            .map_err(map_xlsx_err),
        None => ws
            .write_boolean(row, col, value)
            .map(|_| ())
            .map_err(map_xlsx_err),
    }
}

fn write_datetime_value(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    datetime: &ExcelDateTime,
    format: Option<&Format>,
    default_code: &str,
) -> PyResult<()> {
    match format {
        Some(format) => ws
            .write_datetime_with_format(row, col, datetime, format)
            .map(|_| ())
            .map_err(map_xlsx_err),
        None => {
            let default_format = Format::new().set_num_format(default_code);
            ws.write_datetime_with_format(row, col, datetime, &default_format)
                .map(|_| ())
                .map_err(map_xlsx_err)
        }
    }
}

fn write_formula_value(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    formula: &str,
    result: Option<&str>,
    format: Option<&Format>,
) -> PyResult<()> {
    let text = formula.strip_prefix('=').unwrap_or(formula);
    if text.trim().is_empty() {
        return Err(PyValueError::new_err("formula cannot be empty"));
    }
    let mut compiled = Formula::new(text);
    if let Some(result) = result {
        compiled = compiled.set_result(result);
    }
    match format {
        Some(format) => ws
            .write_formula_with_format(row, col, compiled, format)
            .map(|_| ())
            .map_err(map_xlsx_err),
        None => ws
            .write_formula(row, col, compiled)
            .map(|_| ())
            .map_err(map_xlsx_err),
    }
}

fn write_string_value(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    text: &str,
    format: Option<&Format>,
) -> PyResult<()> {
    match format {
        Some(format) => ws
            .write_string_with_format(row, col, text, format)
            .map(|_| ())
            .map_err(map_xlsx_err),
        None => ws
            .write_string(row, col, text)
            .map(|_| ())
            .map_err(map_xlsx_err),
    }
}

fn attr_i64(value: &Bound<'_, PyAny>, name: &str) -> PyResult<i64> {
    value.getattr(name)?.extract::<i64>()
}

fn fraction_of_day(hour: i64, minute: i64, second: i64, micros: i64) -> f64 {
    (hour as f64 * 3600.0 + minute as f64 * 60.0 + second as f64 + micros as f64 / 1_000_000.0)
        / 86_400.0
}

fn date_serial_from_ymd(year: i64, month: i64, day: i64) -> PyResult<f64> {
    if !(1900..=9999).contains(&year) {
        return Err(PyValueError::new_err(format!(
            "Excel dates must be between 1900 and 9999, got year {year}"
        )));
    }
    let date =
        ExcelDateTime::from_ymd(year as u16, month as u8, day as u8).map_err(map_xlsx_err)?;
    Ok(date.to_excel_serial_date())
}

fn write_duration_value(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    days: i64,
    seconds: i64,
    micros: i64,
    format: Option<&Format>,
) -> PyResult<()> {
    let serial = days as f64 + seconds as f64 / 86_400.0 + micros as f64 / 86_400_000_000.0;
    match format {
        Some(format) => ws
            .write_number_with_format(row, col, serial, format)
            .map(|_| ())
            .map_err(map_xlsx_err),
        None => {
            let default_format = Format::new().set_num_format("[h]:mm:ss");
            ws.write_number_with_format(row, col, serial, &default_format)
                .map(|_| ())
                .map_err(map_xlsx_err)
        }
    }
}

/// Write an arbitrary Python value into a worksheet cell.
pub fn write_py_value(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    value: &Bound<'_, PyAny>,
    format: Option<&Format>,
    strings_to_formulas: bool,
) -> PyResult<()> {
    if value.is_none() {
        if let Some(format) = format {
            return ws
                .write_blank(row, col, format)
                .map(|_| ())
                .map_err(map_xlsx_err);
        }
        return Ok(());
    }

    if value.is_instance_of::<PyBool>() {
        let boolean: bool = value.extract()?;
        return write_bool_value(ws, row, col, boolean, format);
    }

    if value.is_instance_of::<PyString>() {
        let text: String = value.extract()?;
        if strings_to_formulas {
            if let Some(rest) = text.strip_prefix('=') {
                if rest.trim().is_empty() {
                    return Err(PyValueError::new_err(
                        "formula cannot be empty; use write_string() for a literal '='",
                    ));
                }
                return write_formula_value(ws, row, col, rest, None, format);
            }
        }
        return write_string_value(ws, row, col, &text, format);
    }

    if value.is_instance_of::<PyDateTime>() {
        let year = attr_i64(value, "year")?;
        let month = attr_i64(value, "month")?;
        let day = attr_i64(value, "day")?;
        let hour = attr_i64(value, "hour")?;
        let minute = attr_i64(value, "minute")?;
        let second = attr_i64(value, "second")?;
        let micros = attr_i64(value, "microsecond")?;
        let base = date_serial_from_ymd(year, month, day)?;
        let serial = base + fraction_of_day(hour, minute, second, micros);
        let datetime = ExcelDateTime::from_serial_datetime(serial).map_err(map_xlsx_err)?;
        return write_datetime_value(ws, row, col, &datetime, format, "yyyy-mm-dd hh:mm:ss");
    }

    if value.is_instance_of::<PyDate>() {
        let year = attr_i64(value, "year")?;
        let month = attr_i64(value, "month")?;
        let day = attr_i64(value, "day")?;
        let base = date_serial_from_ymd(year, month, day)?;
        let datetime = ExcelDateTime::from_serial_datetime(base).map_err(map_xlsx_err)?;
        return write_datetime_value(ws, row, col, &datetime, format, "yyyy-mm-dd");
    }

    if value.is_instance_of::<PyTime>() {
        let hour = attr_i64(value, "hour")?;
        let minute = attr_i64(value, "minute")?;
        let second = attr_i64(value, "second")?;
        let micros = attr_i64(value, "microsecond")?;
        let serial = fraction_of_day(hour, minute, second, micros);
        let datetime = ExcelDateTime::from_serial_datetime(serial).map_err(map_xlsx_err)?;
        return write_datetime_value(ws, row, col, &datetime, format, "hh:mm:ss");
    }

    if value.is_instance_of::<PyDelta>() {
        let days = attr_i64(value, "days")?;
        let seconds = attr_i64(value, "seconds")?;
        let micros = attr_i64(value, "microseconds")?;
        return write_duration_value(ws, row, col, days, seconds, micros, format);
    }

    if value.is_instance_of::<PyFloat>() {
        let number: f64 = value.extract()?;
        return write_number_value(ws, row, col, number, format);
    }

    if value.is_instance_of::<PyInt>() {
        return match value.extract::<i64>() {
            Ok(integer) => write_number_value(ws, row, col, integer as f64, format),
            Err(_) => {
                // Large Python integers outside i64 still fit a double (with
                // Excel's usual 15 digit precision limit).
                let number: f64 = value.call_method0("__float__")?.extract()?;
                write_number_value(ws, row, col, number, format)
            }
        };
    }

    // Decimal, Fraction, NumPy scalars and other numbers implementing
    // `__float__` are accepted here.
    if let Ok(number) = value.extract::<f64>() {
        return write_number_value(ws, row, col, number, format);
    }

    Err(PyTypeError::new_err(format!(
        "unsupported cell value type: {}",
        value
            .get_type()
            .name()
            .map(|n| n.to_string())
            .unwrap_or_else(|_| "unknown".to_string())
    )))
}

// ---------------------------------------------------------------------------
// NativeWriter
// ---------------------------------------------------------------------------

/// Native workbook writer exposed to Python as `ropenpyxl._core.NativeWriter`.
#[pyclass(module = "ropenpyxl._core")]
pub struct NativeWriter {
    inner: Option<Workbook>,
    mode: MemoryMode,
    formats: Vec<Format>,
    format_keys: HashMap<String, u32>,
}

#[pymethods]
impl NativeWriter {
    /// Create a new native workbook writer.
    #[new]
    #[pyo3(signature = (memory_mode="standard", temp_dir=None))]
    fn py_new(memory_mode: &str, temp_dir: Option<PathBuf>) -> PyResult<Self> {
        let mode = MemoryMode::parse(memory_mode)?;
        let mut workbook = Workbook::new();
        if let Some(dir) = temp_dir {
            workbook.set_tempdir(dir).map_err(map_xlsx_err)?;
        }
        Ok(NativeWriter {
            inner: Some(workbook),
            mode,
            formats: Vec::new(),
            format_keys: HashMap::new(),
        })
    }

    /// Append a worksheet and return its zero-based index.
    #[pyo3(signature = (name=None))]
    fn add_sheet(&mut self, name: Option<&str>) -> PyResult<usize> {
        let mode = self.mode;
        let index = {
            let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
            let index = workbook.worksheets().len();
            match mode {
                MemoryMode::Standard => {
                    workbook.add_worksheet();
                }
                MemoryMode::LowMemory => {
                    workbook
                        .add_worksheet_with_low_memory()
                        .map_err(map_xlsx_err)?;
                }
                MemoryMode::ConstantMemory => {
                    workbook
                        .add_worksheet_with_constant_memory()
                        .map_err(map_xlsx_err)?;
                }
            }
            index
        };
        if let Some(name) = name {
            let result = self
                .inner
                .as_mut()
                .ok_or_else(closed_error)?
                .worksheet_from_index(index)
                .and_then(|worksheet| worksheet.set_name(name).map(|_| ()));
            if let Err(err) = result {
                if let Some(workbook) = self.inner.as_mut() {
                    workbook.worksheets_mut().pop();
                }
                return Err(map_xlsx_err(err));
            }
        }
        Ok(index)
    }

    /// Intern a canonical style dictionary and return a numeric format id.
    fn intern_format(&mut self, key: String, spec: &Bound<'_, PyDict>) -> PyResult<u32> {
        if let Some(id) = self.format_keys.get(&key) {
            return Ok(*id);
        }
        let format = format_from_spec(spec)?;
        let id = self.formats.len() as u32;
        self.formats.push(format);
        self.format_keys.insert(key, id);
        Ok(id)
    }

    /// Rename a worksheet.
    fn set_sheet_name(&mut self, sheet: usize, name: &str) -> PyResult<()> {
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        let worksheet = workbook.worksheet_from_index(sheet).map_err(map_xlsx_err)?;
        worksheet.set_name(name).map_err(map_xlsx_err)?;
        Ok(())
    }

    /// Write a single Python value (auto-detecting numbers, strings, dates and formulas).
    #[pyo3(signature = (sheet, row, col, value, format_id=None))]
    fn write_cell(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        value: &Bound<'_, PyAny>,
        format_id: Option<u32>,
    ) -> PyResult<()> {
        let col = validate_cell(row, col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            write_py_value(worksheet, row, col, value, format, true)
        })
    }

    /// Write a literal string even when it starts with `=`.
    #[pyo3(signature = (sheet, row, col, text, format_id=None))]
    fn write_string(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        text: &str,
        format_id: Option<u32>,
    ) -> PyResult<()> {
        let col = validate_cell(row, col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            write_string_value(worksheet, row, col, text, format)
        })
    }

    /// Write an explicit formula with an optional cached result.
    #[pyo3(signature = (sheet, row, col, formula, result=None, format_id=None))]
    fn write_formula(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        formula: &str,
        result: Option<&str>,
        format_id: Option<u32>,
    ) -> PyResult<()> {
        let col = validate_cell(row, col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            write_formula_value(worksheet, row, col, formula, result, format)
        })
    }

    /// Write a formatted blank cell.
    #[pyo3(signature = (sheet, row, col, format_id=None))]
    fn write_blank(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        format_id: Option<u32>,
    ) -> PyResult<()> {
        let col = validate_cell(row, col)?;
        self.with_format(sheet, format_id, |worksheet, format| match format {
            Some(format) => worksheet
                .write_blank(row, col, format)
                .map(|_| ())
                .map_err(map_xlsx_err),
            None => {
                let default_format = Format::new();
                worksheet
                    .write_blank(row, col, &default_format)
                    .map(|_| ())
                    .map_err(map_xlsx_err)
            }
        })
    }

    /// Write a hyperlink.
    #[allow(clippy::too_many_arguments)] // signature mirrors the Python API
    #[pyo3(signature = (sheet, row, col, url, text=None, tooltip=None, format_id=None))]
    fn write_url(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        url: &str,
        text: Option<&str>,
        tooltip: Option<&str>,
        format_id: Option<u32>,
    ) -> PyResult<()> {
        let col = validate_cell(row, col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            worksheet
                .write_url_with_options(
                    row,
                    col,
                    url,
                    text.unwrap_or(""),
                    tooltip.unwrap_or(""),
                    format,
                )
                .map(|_| ())
                .map_err(map_xlsx_err)
        })
    }

    /// Write a row of values starting at `(row, start_col)`.
    #[pyo3(signature = (sheet, row, start_col, values, format_id=None, strings_to_formulas=true))]
    fn write_row(
        &mut self,
        sheet: usize,
        row: u32,
        start_col: u32,
        values: &Bound<'_, PyAny>,
        format_id: Option<u32>,
        strings_to_formulas: bool,
    ) -> PyResult<u32> {
        validate_cell(row, start_col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            let mut written = 0u32;
            for (offset, item) in values.try_iter()?.enumerate() {
                let item = item?;
                let col = start_col
                    .checked_add(offset as u32)
                    .ok_or_else(|| PyValueError::new_err("column index overflow"))?;
                let col = validate_cell(row, col)?;
                write_py_value(worksheet, row, col, &item, format, strings_to_formulas)?;
                written += 1;
            }
            Ok(written)
        })
    }

    /// Write a column of values starting at `(start_row, col)`.
    #[pyo3(signature = (sheet, start_row, col, values, format_id=None, strings_to_formulas=true))]
    fn write_column(
        &mut self,
        sheet: usize,
        start_row: u32,
        col: u32,
        values: &Bound<'_, PyAny>,
        format_id: Option<u32>,
        strings_to_formulas: bool,
    ) -> PyResult<u32> {
        validate_cell(start_row, col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            let mut written = 0u32;
            for (offset, item) in values.try_iter()?.enumerate() {
                let item = item?;
                let row = start_row
                    .checked_add(offset as u32)
                    .ok_or_else(|| PyValueError::new_err("row index overflow"))?;
                let col = validate_cell(row, col)?;
                write_py_value(worksheet, row, col, &item, format, strings_to_formulas)?;
                written += 1;
            }
            Ok(written)
        })
    }

    /// Write an iterable of rows in one call. This is the fastest write path.
    #[pyo3(signature = (sheet, start_row, start_col, rows, format_id=None, strings_to_formulas=true))]
    fn write_rows(
        &mut self,
        sheet: usize,
        start_row: u32,
        start_col: u32,
        rows: &Bound<'_, PyAny>,
        format_id: Option<u32>,
        strings_to_formulas: bool,
    ) -> PyResult<u32> {
        validate_cell(start_row, start_col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            let mut row_count = 0u32;
            for (row_offset, row_values) in rows.try_iter()?.enumerate() {
                let row = start_row
                    .checked_add(row_offset as u32)
                    .ok_or_else(|| PyValueError::new_err("row index overflow"))?;
                let row_values = row_values?;
                for (col_offset, item) in row_values.try_iter()?.enumerate() {
                    let col = start_col
                        .checked_add(col_offset as u32)
                        .ok_or_else(|| PyValueError::new_err("column index overflow"))?;
                    let col = validate_cell(row, col)?;
                    let item = item?;
                    write_py_value(worksheet, row, col, &item, format, strings_to_formulas)?;
                }
                row_count += 1;
            }
            Ok(row_count)
        })
    }

    /// Set properties for a column range (zero-based, inclusive).
    #[pyo3(signature = (sheet, first_col, last_col, width=None, format_id=None, hidden=false))]
    fn set_column(
        &mut self,
        sheet: usize,
        first_col: u32,
        last_col: u32,
        width: Option<f64>,
        format_id: Option<u32>,
        hidden: bool,
    ) -> PyResult<()> {
        if width.is_some_and(|w| !w.is_finite() || w < 0.0) {
            return Err(PyValueError::new_err(
                "column width must be a non-negative number",
            ));
        }
        let first_col = validate_col(first_col)?;
        let last_col = validate_col(last_col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            if let Some(width) = width {
                worksheet
                    .set_column_range_width(first_col, last_col, width)
                    .map_err(map_xlsx_err)?;
            }
            if let Some(format) = format {
                worksheet
                    .set_column_range_format(first_col, last_col, format)
                    .map_err(map_xlsx_err)?;
            }
            if hidden {
                worksheet
                    .set_column_range_hidden(first_col, last_col)
                    .map_err(map_xlsx_err)?;
            }
            Ok(())
        })
    }

    /// Set properties for a row (zero-based).
    #[pyo3(signature = (sheet, row, height=None, format_id=None, hidden=false))]
    fn set_row(
        &mut self,
        sheet: usize,
        row: u32,
        height: Option<f64>,
        format_id: Option<u32>,
        hidden: bool,
    ) -> PyResult<()> {
        if height.is_some_and(|h| !h.is_finite() || h < 0.0) {
            return Err(PyValueError::new_err(
                "row height must be a non-negative number",
            ));
        }
        self.with_format(sheet, format_id, |worksheet, format| {
            if let Some(height) = height {
                worksheet
                    .set_row_height(row, height)
                    .map_err(map_xlsx_err)?;
            }
            if let Some(format) = format {
                worksheet
                    .set_row_format(row, format)
                    .map_err(map_xlsx_err)?;
            }
            if hidden {
                worksheet.set_row_hidden(row).map_err(map_xlsx_err)?;
            }
            Ok(())
        })
    }

    /// Merge a rectangular range and write its top-left string.
    #[allow(clippy::too_many_arguments)] // signature mirrors the Python API
    #[pyo3(signature = (sheet, first_row, first_col, last_row, last_col, text="", format_id=None))]
    fn merge_range(
        &mut self,
        sheet: usize,
        first_row: u32,
        first_col: u32,
        last_row: u32,
        last_col: u32,
        text: &str,
        format_id: Option<u32>,
    ) -> PyResult<()> {
        validate_cell(first_row, first_col)?;
        validate_cell(last_row, last_col)?;
        let first_col = validate_col(first_col)?;
        let last_col = validate_col(last_col)?;
        self.with_format(sheet, format_id, |worksheet, format| {
            let default_format = Format::new();
            let effective = format.unwrap_or(&default_format);
            worksheet
                .merge_range(first_row, first_col, last_row, last_col, text, effective)
                .map(|_| ())
                .map_err(map_xlsx_err)
        })
    }

    /// Enable an autofilter on a range.
    fn autofilter(
        &mut self,
        sheet: usize,
        first_row: u32,
        first_col: u32,
        last_row: u32,
        last_col: u32,
    ) -> PyResult<()> {
        validate_cell(first_row, first_col)?;
        validate_cell(last_row, last_col)?;
        let first_col = validate_col(first_col)?;
        let last_col = validate_col(last_col)?;
        self.with_worksheet(sheet, |worksheet| {
            worksheet
                .autofilter(first_row, first_col, last_row, last_col)
                .map(|_| ())
                .map_err(map_xlsx_err)
        })
    }

    /// Freeze panes at `(row, col)` (zero-based counts).
    fn freeze_panes(&mut self, sheet: usize, row: u32, col: u32) -> PyResult<()> {
        let col = validate_col(col)?;
        self.with_worksheet(sheet, |worksheet| {
            worksheet
                .set_freeze_panes(row, col)
                .map(|_| ())
                .map_err(map_xlsx_err)
        })
    }

    /// Set the freeze-pane top-left cell.
    fn freeze_panes_top_cell(&mut self, sheet: usize, row: u32, col: u32) -> PyResult<()> {
        let col = validate_col(col)?;
        self.with_worksheet(sheet, |worksheet| {
            worksheet
                .set_freeze_panes_top_cell(row, col)
                .map(|_| ())
                .map_err(map_xlsx_err)
        })
    }

    /// Insert an image from a file path.
    #[allow(clippy::too_many_arguments)] // signature mirrors the Python API
    #[pyo3(signature = (sheet, row, col, path, scale_width=1.0, scale_height=1.0, offset_x=0, offset_y=0))]
    fn insert_image(
        &mut self,
        sheet: usize,
        row: u32,
        col: u32,
        path: &str,
        scale_width: f64,
        scale_height: f64,
        offset_x: u32,
        offset_y: u32,
    ) -> PyResult<()> {
        if !(scale_width.is_finite() && scale_width > 0.0)
            || !(scale_height.is_finite() && scale_height > 0.0)
        {
            return Err(PyValueError::new_err(
                "image scale factors must be positive numbers",
            ));
        }
        let col = validate_cell(row, col)?;
        let mut image = Image::new(path).map_err(map_xlsx_err)?;
        if (scale_width - 1.0).abs() > f64::EPSILON {
            image = image.set_scale_width(scale_width);
        }
        if (scale_height - 1.0).abs() > f64::EPSILON {
            image = image.set_scale_height(scale_height);
        }
        self.with_worksheet(sheet, |worksheet| {
            worksheet
                .insert_image_with_offset(row, col, &image, offset_x, offset_y)
                .map(|_| ())
                .map_err(map_xlsx_err)
        })
    }

    /// Set a sheet's visibility state.
    fn set_sheet_state(&mut self, sheet: usize, state: &str) -> PyResult<()> {
        self.with_worksheet(sheet, |worksheet| {
            match state {
                "visible" => {
                    worksheet.set_hidden(false);
                    worksheet.set_very_hidden(false);
                }
                "hidden" => {
                    worksheet.set_hidden(true);
                }
                "veryHidden" | "very_hidden" => {
                    worksheet.set_very_hidden(true);
                }
                other => {
                    return Err(PyValueError::new_err(format!(
                    "invalid sheet state '{other}'; expected 'visible', 'hidden' or 'veryHidden'"
                )))
                }
            }
            Ok(())
        })
    }

    /// Set a sheet tab color.
    fn set_tab_color(&mut self, sheet: usize, color: &str) -> PyResult<()> {
        let parsed = crate::style::parse_color(color)
            .ok_or_else(|| PyValueError::new_err(format!("invalid tab color: '{color}'")))?;
        self.with_worksheet(sheet, |worksheet| {
            worksheet.set_tab_color(parsed);
            Ok(())
        })
    }

    /// Set the zoom level (10-400).
    fn set_zoom(&mut self, sheet: usize, zoom: u16) -> PyResult<()> {
        if !(10..=400).contains(&zoom) {
            return Err(PyValueError::new_err("zoom must be between 10 and 400"));
        }
        self.with_worksheet(sheet, |worksheet| {
            worksheet.set_zoom(zoom);
            Ok(())
        })
    }

    /// Show or hide screen gridlines.
    fn set_gridlines(&mut self, sheet: usize, visible: bool) -> PyResult<()> {
        self.with_worksheet(sheet, |worksheet| {
            worksheet.set_screen_gridlines(visible);
            Ok(())
        })
    }

    /// Enable right-to-left sheet layout.
    fn set_right_to_left(&mut self, sheet: usize, enable: bool) -> PyResult<()> {
        self.with_worksheet(sheet, |worksheet| {
            worksheet.set_right_to_left(enable);
            Ok(())
        })
    }

    /// Mark exactly one sheet as the active/selected sheet.
    fn set_active_sheet(&mut self, active: usize) -> PyResult<()> {
        let count = {
            let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
            workbook.worksheets().len()
        };
        if active >= count {
            return Err(PyIndexError::new_err(format!(
                "active sheet index {active} out of range for {count} sheets"
            )));
        }
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        for index in 0..count {
            let worksheet = workbook.worksheet_from_index(index).map_err(map_xlsx_err)?;
            let is_active = index == active;
            worksheet.set_active(is_active);
            worksheet.set_selected(is_active);
        }
        Ok(())
    }

    /// Set the default row height for every worksheet currently in the workbook.
    fn set_default_row_height(&mut self, height: f64) -> PyResult<()> {
        if !height.is_finite() || !(0.0..=409.0).contains(&height) {
            return Err(PyValueError::new_err(
                "default row height must be between 0 and 409 points",
            ));
        }
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        for worksheet in workbook.worksheets_mut() {
            worksheet.set_default_row_height(height);
        }
        Ok(())
    }

    /// Set document properties from a dictionary.
    fn set_properties(&mut self, properties: &Bound<'_, PyDict>) -> PyResult<()> {
        let mut doc = DocProperties::new();
        if let Some(value) = prop_string(properties, "title") {
            doc = doc.set_title(value);
        }
        if let Some(value) = prop_string(properties, "subject") {
            doc = doc.set_subject(value);
        }
        if let Some(value) =
            prop_string(properties, "author").or_else(|| prop_string(properties, "creator"))
        {
            doc = doc.set_author(value);
        }
        if let Some(value) = prop_string(properties, "manager") {
            doc = doc.set_manager(value);
        }
        if let Some(value) = prop_string(properties, "company") {
            doc = doc.set_company(value);
        }
        if let Some(value) = prop_string(properties, "category") {
            doc = doc.set_category(value);
        }
        if let Some(value) = prop_string(properties, "keywords") {
            doc = doc.set_keywords(value);
        }
        if let Some(value) =
            prop_string(properties, "comments").or_else(|| prop_string(properties, "description"))
        {
            doc = doc.set_comment(value);
        }
        if let Some(value) = prop_string(properties, "status") {
            doc = doc.set_status(value);
        }
        if let Some(value) = prop_string(properties, "hyperlink_base") {
            doc = doc.set_hyperlink_base(value);
        }
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        workbook.set_properties(&doc);
        Ok(())
    }

    /// Define a workbook-level name.
    fn define_name(&mut self, name: &str, formula: &str) -> PyResult<()> {
        let formula = formula.strip_prefix('=').unwrap_or(formula);
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        workbook
            .define_name(name, formula)
            .map(|_| ())
            .map_err(map_xlsx_err)
    }

    /// Set the zip compression level (0-9).
    fn set_zip_compression_level(&mut self, level: u8) -> PyResult<()> {
        if level > 9 {
            return Err(PyValueError::new_err(
                "zip compression level must be between 0 and 9",
            ));
        }
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        workbook.set_zip_compression_level(level);
        Ok(())
    }

    /// Mark the workbook as read-only recommended.
    fn set_read_only_recommended(&mut self) -> PyResult<()> {
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        workbook.read_only_recommended();
        Ok(())
    }

    /// Clear a cell (value and formatting).
    fn clear_cell(&mut self, sheet: usize, row: u32, col: u32) -> PyResult<()> {
        let col = validate_col(col)?;
        self.with_worksheet(sheet, |worksheet| {
            worksheet.clear_cell(row, col);
            Ok(())
        })
    }

    /// Clear only the formatting from a cell.
    fn clear_cell_format(&mut self, sheet: usize, row: u32, col: u32) -> PyResult<()> {
        let col = validate_col(col)?;
        self.with_worksheet(sheet, |worksheet| {
            worksheet.clear_cell_format(row, col);
            Ok(())
        })
    }

    /// Import one worksheet from a `NativeReader` into this writer.
    #[allow(clippy::too_many_arguments)] // signature mirrors the Python API
    #[pyo3(signature = (reader, name, output_name=None, data_only=false, preserve_styles=true, preserve_formulas=true, preserve_merges=true))]
    fn import_sheet(
        &mut self,
        mut reader: PyRefMut<'_, NativeReader>,
        name: &str,
        output_name: Option<&str>,
        data_only: bool,
        preserve_styles: bool,
        preserve_formulas: bool,
        preserve_merges: bool,
    ) -> PyResult<usize> {
        let meta = reader
            .meta(name)
            .cloned()
            .ok_or_else(|| PyKeyError::new_err(format!("worksheet '{name}' does not exist")))?;
        let is_worksheet = meta.typ == "worksheet";
        if is_worksheet {
            reader.ensure_sheet(name)?;
            if preserve_styles {
                reader.ensure_styles(name)?;
            }
        }
        let index = self.add_sheet(Some(output_name.unwrap_or(name)))?;
        if meta.visibility != "visible" {
            self.set_sheet_state(index, &meta.visibility)?;
        }
        if !is_worksheet {
            return Ok(index);
        }
        let cache = reader
            .cache
            .get(name)
            .ok_or_else(|| PyRuntimeError::new_err("sheet cache was released during import"))?;
        self.populate_from_cache(
            index,
            cache,
            data_only,
            preserve_styles,
            preserve_formulas,
            preserve_merges,
        )?;
        Ok(index)
    }

    /// Save the workbook to a path and close it.
    fn save(&mut self, py: Python<'_>, path: PathBuf) -> PyResult<()> {
        let mut workbook = self.inner.take().ok_or_else(closed_error)?;
        py.detach(|| workbook.save(&path)).map_err(map_xlsx_err)
    }

    /// Save the workbook into a bytes object and close it.
    #[allow(clippy::wrong_self_convention)] // consumes the inner workbook like save()
    fn to_bytes(&mut self, py: Python<'_>) -> PyResult<Py<PyBytes>> {
        let mut workbook = self.inner.take().ok_or_else(closed_error)?;
        let buffer = py
            .detach(|| workbook.save_to_buffer())
            .map_err(map_xlsx_err)?;
        Ok(PyBytes::new(py, &buffer).unbind())
    }

    /// Whether the writer has been saved/closed.
    fn is_closed(&self) -> bool {
        self.inner.is_none()
    }

    fn __repr__(&self) -> String {
        let state = if self.inner.is_none() {
            "closed"
        } else {
            "open"
        };
        format!(
            "NativeWriter(state='{state}', formats={})",
            self.formats.len()
        )
    }
}

impl NativeWriter {
    fn with_format<F, R>(
        &mut self,
        sheet: usize,
        format_id: Option<u32>,
        callback: F,
    ) -> PyResult<R>
    where
        F: FnOnce(&mut Worksheet, Option<&Format>) -> PyResult<R>,
    {
        let format = match format_id {
            Some(id) => Some(
                self.formats
                    .get(id as usize)
                    .ok_or_else(|| PyValueError::new_err(format!("unknown format id {id}")))?,
            ),
            None => None,
        };
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        let worksheet = workbook.worksheet_from_index(sheet).map_err(map_xlsx_err)?;
        callback(worksheet, format)
    }

    fn with_worksheet<F, R>(&mut self, sheet: usize, callback: F) -> PyResult<R>
    where
        F: FnOnce(&mut Worksheet) -> PyResult<R>,
    {
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        let worksheet = workbook.worksheet_from_index(sheet).map_err(map_xlsx_err)?;
        callback(worksheet)
    }

    // ----- workbook copy ---------------------------------------------------

    #[allow(clippy::too_many_arguments)]
    fn populate_from_cache(
        &mut self,
        index: usize,
        cache: &SheetCache,
        data_only: bool,
        preserve_styles: bool,
        preserve_formulas: bool,
        preserve_merges: bool,
    ) -> PyResult<()> {
        let _ = data_only;
        let mut format_cache: HashMap<String, Format> = HashMap::new();
        let workbook = self.inner.as_mut().ok_or_else(closed_error)?;
        let worksheet = workbook.worksheet_from_index(index).map_err(map_xlsx_err)?;

        if let Some((min_row, min_col, max_row, max_col)) = cache.bounds {
            for row in min_row..=max_row {
                for col in min_col..=max_col {
                    let data = cache.value_at(row, col);
                    let formula = cache.formula_at(row, col);
                    let format =
                        style_format_ref(cache, &mut format_cache, row, col, preserve_styles);
                    let write_col = col as u16;
                    if let Some(formula) = formula {
                        if preserve_formulas {
                            let cached_result = data_result_string(data);
                            let mut compiled = Formula::new(formula);
                            if let Some(result) = cached_result {
                                compiled = compiled.set_result(result);
                            }
                            match format {
                                Some(format) => {
                                    worksheet
                                        .write_formula_with_format(row, write_col, compiled, format)
                                        .map_err(map_xlsx_err)?;
                                }
                                None => {
                                    worksheet
                                        .write_formula(row, write_col, compiled)
                                        .map_err(map_xlsx_err)?;
                                }
                            }
                            continue;
                        }
                    }
                    if matches!(data, Data::Empty) {
                        if let Some(format) = format {
                            worksheet
                                .write_blank(row, write_col, format)
                                .map_err(map_xlsx_err)?;
                        }
                        continue;
                    }
                    write_calamine_data(worksheet, row, write_col, data, format)?;
                }
            }
        }

        if preserve_merges {
            for dims in &cache.merges {
                let (first_row, first_col) = dims.start;
                let (last_row, last_col) = dims.end;
                if first_row == last_row && first_col == last_col {
                    continue;
                }
                let format = style_format_ref(
                    cache,
                    &mut format_cache,
                    first_row,
                    first_col,
                    preserve_styles,
                );
                let default_format = Format::new();
                let effective = format.unwrap_or(&default_format);
                let first_col16 = first_col as u16;
                let last_col16 = last_col as u16;
                worksheet
                    .merge_range(first_row, first_col16, last_row, last_col16, "", effective)
                    .map_err(map_xlsx_err)?;

                // Restore the top-left cell content overwritten by merge_range.
                let top_left = cache.value_at(first_row, first_col);
                let formula = cache.formula_at(first_row, first_col);
                if let Some(formula) = formula {
                    if preserve_formulas {
                        let cached_result = data_result_string(top_left);
                        let mut compiled = Formula::new(formula);
                        if let Some(result) = cached_result {
                            compiled = compiled.set_result(result);
                        }
                        match format {
                            Some(format) => {
                                worksheet
                                    .write_formula_with_format(
                                        first_row,
                                        first_col16,
                                        compiled,
                                        format,
                                    )
                                    .map_err(map_xlsx_err)?;
                            }
                            None => {
                                worksheet
                                    .write_formula(first_row, first_col16, compiled)
                                    .map_err(map_xlsx_err)?;
                            }
                        }
                    } else if !matches!(top_left, Data::Empty) {
                        write_calamine_data(worksheet, first_row, first_col16, top_left, format)?;
                    }
                } else if !matches!(top_left, Data::Empty) {
                    write_calamine_data(worksheet, first_row, first_col16, top_left, format)?;
                }
            }
        }

        for link in &cache.hyperlinks {
            let Some(url) = hyperlink_url(link) else {
                continue;
            };
            let row = link.range.start.0;
            let style_col = link.range.start.1;
            let format =
                style_format_ref(cache, &mut format_cache, row, style_col, preserve_styles);
            let display = link.displayed_text.clone().unwrap_or_else(|| {
                match cache.value_at(row, style_col) {
                    Data::String(text) => text.clone(),
                    Data::Empty => String::new(),
                    other => data_result_string(other).unwrap_or_default(),
                }
            });
            // Hyperlinks are supplementary metadata; a malformed link in the
            // source must not abort the whole copy.
            let _ = worksheet.write_url_with_options(
                row,
                style_col as u16,
                url.as_str(),
                display,
                link.tooltip.as_deref().unwrap_or(""),
                format,
            );
        }

        Ok(())
    }
}

// Helper to borrow an interned style format without cloning it per cell.
fn style_format_ref<'a>(
    cache: &SheetCache,
    format_cache: &'a mut HashMap<String, Format>,
    row: u32,
    col: u32,
    preserve_styles: bool,
) -> Option<&'a Format> {
    if !preserve_styles {
        return None;
    }
    let style = cache.styles.get((row, col))?;
    if style.is_empty() {
        return None;
    }
    let key = calamine_style_key(style);
    if !format_cache.contains_key(&key) {
        let format = calamine_style_to_format(style);
        format_cache.insert(key.clone(), format);
    }
    format_cache.get(&key)
}

fn data_result_string(data: &Data) -> Option<String> {
    match data {
        Data::Empty => None,
        Data::String(value) => Some(value.clone()),
        Data::Int(value) => Some(value.to_string()),
        Data::Float(value) => Some(value.to_string()),
        Data::Bool(value) => Some(if *value { "TRUE" } else { "FALSE" }.to_string()),
        Data::Error(error) => Some(error.to_string()),
        Data::DateTimeIso(value) | Data::DurationIso(value) => Some(value.clone()),
        Data::DateTime(value) => Some(format!("{}", value.as_f64())),
    }
}

fn calamine_datetime_to_xlsx(dt: &CalExcelDateTime) -> PyResult<ExcelDateTime> {
    let (year, month, day, hour, minute, second, milli) = dt.to_ymd_hms_milli();
    let serial = if dt.is_duration() {
        dt.as_f64()
    } else if year == 1899 && month == 12 && (day == 30 || day == 31) {
        (i64::from(hour) * 3600 + i64::from(minute) * 60 + i64::from(second)) as f64 / 86_400.0
            + f64::from(milli) / 86_400_000.0
    } else {
        let base = date_serial_from_ymd(i64::from(year), i64::from(month), i64::from(day))?;
        base + (i64::from(hour) * 3600 + i64::from(minute) * 60 + i64::from(second)) as f64
            / 86_400.0
            + f64::from(milli) / 86_400_000.0
    };
    ExcelDateTime::from_serial_datetime(serial).map_err(map_xlsx_err)
}

fn write_number_optional(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: f64,
    format: Option<&Format>,
) -> Result<(), XlsxError> {
    match format {
        Some(format) => worksheet
            .write_number_with_format(row, col, value, format)
            .map(|_| ()),
        None => worksheet.write_number(row, col, value).map(|_| ()),
    }
}

fn write_calamine_data(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    data: &Data,
    format: Option<&Format>,
) -> PyResult<()> {
    match data {
        Data::Empty => Ok(()),
        Data::Int(value) => {
            write_number_optional(worksheet, row, col, *value as f64, format).map_err(map_xlsx_err)
        }
        Data::Float(value) => {
            if !value.is_finite() {
                return Ok(());
            }
            write_number_optional(worksheet, row, col, *value, format).map_err(map_xlsx_err)
        }
        Data::String(value) => match format {
            Some(format) => worksheet
                .write_string_with_format(row, col, value, format)
                .map(|_| ())
                .map_err(map_xlsx_err),
            None => worksheet
                .write_string(row, col, value)
                .map(|_| ())
                .map_err(map_xlsx_err),
        },
        Data::Bool(value) => match format {
            Some(format) => worksheet
                .write_boolean_with_format(row, col, *value, format)
                .map(|_| ())
                .map_err(map_xlsx_err),
            None => worksheet
                .write_boolean(row, col, *value)
                .map(|_| ())
                .map_err(map_xlsx_err),
        },
        Data::Error(error) => {
            let text = error.to_string();
            match format {
                Some(format) => worksheet
                    .write_string_with_format(row, col, text, format)
                    .map(|_| ())
                    .map_err(map_xlsx_err),
                None => worksheet
                    .write_string(row, col, text)
                    .map(|_| ())
                    .map_err(map_xlsx_err),
            }
        }
        Data::DateTimeIso(value) | Data::DurationIso(value) => match format {
            Some(format) => worksheet
                .write_string_with_format(row, col, value, format)
                .map(|_| ())
                .map_err(map_xlsx_err),
            None => worksheet
                .write_string(row, col, value)
                .map(|_| ())
                .map_err(map_xlsx_err),
        },
        Data::DateTime(dt) => {
            if dt.is_duration() {
                let serial = dt.as_f64();
                match format {
                    Some(format) => worksheet
                        .write_number_with_format(row, col, serial, format)
                        .map(|_| ())
                        .map_err(map_xlsx_err),
                    None => {
                        let default_format = Format::new().set_num_format("[h]:mm:ss");
                        worksheet
                            .write_number_with_format(row, col, serial, &default_format)
                            .map(|_| ())
                            .map_err(map_xlsx_err)
                    }
                }
            } else {
                let datetime = calamine_datetime_to_xlsx(dt)?;
                match format {
                    Some(format) => worksheet
                        .write_datetime_with_format(row, col, &datetime, format)
                        .map(|_| ())
                        .map_err(map_xlsx_err),
                    None => {
                        let (year, month, day, ..) = dt.to_ymd_hms_milli();
                        let code = if year == 1899 && month == 12 && (day == 30 || day == 31) {
                            "hh:mm:ss"
                        } else {
                            "yyyy-mm-dd hh:mm:ss"
                        };
                        let default_format = Format::new().set_num_format(code);
                        worksheet
                            .write_datetime_with_format(row, col, &datetime, &default_format)
                            .map(|_| ())
                            .map_err(map_xlsx_err)
                    }
                }
            }
        }
    }
}

// Expose a tiny utility to Python tests that need canonical column letters.
#[pyfunction]
pub fn _column_letter(col: u32) -> String {
    column_letter(col)
}
