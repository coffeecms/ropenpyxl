//! Python bindings for the `ropenpyxl` spreadsheet engine.
//!
//! The crate exposes a small, purpose-built native layer around
//! [`calamine`] for reading and [`rust_xlsxwriter`] for writing.  The
//! ergonomic, Pythonic API lives in the companion `ropenpyxl` Python
//! package.

use pyo3::prelude::*;

mod reader;
mod style;
mod utils;
mod writer;

use reader::{NativeReader, NativeRowIterator};
use writer::NativeWriter;

/// Return the native engine version string.
#[pyfunction]
fn engine_version() -> &'static str {
    env!("CARGO_PKG_VERSION")
}

/// Convert a zero-based column index into Excel column letters.
#[pyfunction]
fn column_letter(col: u32) -> String {
    utils::column_letter(col)
}

/// Encode a zero-based cell position as an A1 coordinate.
#[pyfunction]
fn cell_name(row: u32, col: u32) -> String {
    utils::cell_name(row, col)
}

/// Encode a zero-based inclusive rectangle as an A1 range.
#[pyfunction]
fn range_name(first_row: u32, first_col: u32, last_row: u32, last_col: u32) -> String {
    utils::range_name(first_row, first_col, last_row, last_col)
}

#[pymodule]
fn _core(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add("__version__", env!("CARGO_PKG_VERSION"))?;
    m.add_function(wrap_pyfunction!(engine_version, m)?)?;
    m.add_function(wrap_pyfunction!(column_letter, m)?)?;
    m.add_function(wrap_pyfunction!(cell_name, m)?)?;
    m.add_function(wrap_pyfunction!(range_name, m)?)?;
    m.add_class::<NativeReader>()?;
    m.add_class::<NativeRowIterator>()?;
    m.add_class::<NativeWriter>()?;
    Ok(())
}
