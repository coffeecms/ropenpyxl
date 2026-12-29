//! High-performance workbook reader backed by calamine.
//!
//! The reader keeps parsed worksheets in a lazy in-memory cache.  Values are
//! exposed as zero-copy slices while reading formulas/shared strings and are
//! only materialised as Python objects one row at a time by
//! [`NativeRowIterator`].

use std::collections::HashMap;
use std::fs::File;
use std::io::{BufReader, Cursor};
use std::path::Path;

use calamine::{
    open_workbook_auto, open_workbook_auto_from_rs, Data, Dimensions, ExcelDateTime, Hyperlink,
    Reader, Sheet, SheetType, SheetVisible, StyleRange, WorkbookProperties, Xlsx,
};
use pyo3::exceptions::{PyKeyError, PyOSError, PyRuntimeError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{PyDate, PyDateTime, PyDelta, PyDict, PyString, PyTime, PyTuple};

use crate::style::{is_effectively_default, style_to_pydict, StyleSummary};
use crate::utils::range_name;

// ---------------------------------------------------------------------------
// Backend abstraction
// ---------------------------------------------------------------------------

/// Concrete calamine readers selected at open time.
///
/// `.xlsx`/`.xlsm` files use the dedicated `Xlsx` reader so that merged cells,
/// hyperlinks and document properties are available.  Every other supported
/// format (`.xlsb`, `.xls`, `.ods`) goes through calamine's auto-detecting
/// `Sheets` reader.
pub enum ReaderBackend {
    XlsxFile(Xlsx<BufReader<File>>),
    XlsxBytes(Xlsx<Cursor<Vec<u8>>>),
    AutoFile(calamine::Sheets<BufReader<File>>),
    AutoBytes(calamine::Sheets<Cursor<Vec<u8>>>),
}

#[derive(Debug, Clone)]
pub(crate) struct SheetMeta {
    pub(crate) name: String,
    pub(crate) typ: String,
    pub(crate) visibility: String,
}

fn sheet_type_name(typ: &SheetType) -> String {
    match typ {
        SheetType::WorkSheet => "worksheet",
        SheetType::ChartSheet => "chartsheet",
        SheetType::DialogSheet => "dialogsheet",
        SheetType::MacroSheet => "macrosheet",
        SheetType::Vba => "vba",
    }
    .to_string()
}

fn sheet_visibility_name(visible: &SheetVisible) -> String {
    match visible {
        SheetVisible::Visible => "visible",
        SheetVisible::Hidden => "hidden",
        SheetVisible::VeryHidden => "veryHidden",
    }
    .to_string()
}

impl ReaderBackend {
    fn sheets_metadata(&self) -> Vec<Sheet> {
        match self {
            ReaderBackend::XlsxFile(reader) => reader.sheets_metadata().to_vec(),
            ReaderBackend::XlsxBytes(reader) => reader.sheets_metadata().to_vec(),
            ReaderBackend::AutoFile(reader) => reader.sheets_metadata().to_vec(),
            ReaderBackend::AutoBytes(reader) => reader.sheets_metadata().to_vec(),
        }
    }

    fn defined_names(&self) -> Vec<(String, String)> {
        match self {
            ReaderBackend::XlsxFile(reader) => reader.defined_names().to_vec(),
            ReaderBackend::XlsxBytes(reader) => reader.defined_names().to_vec(),
            ReaderBackend::AutoFile(reader) => reader.defined_names().to_vec(),
            ReaderBackend::AutoBytes(reader) => reader.defined_names().to_vec(),
        }
    }

    fn worksheet_range(&mut self, name: &str) -> Result<RangeAlias, String> {
        match self {
            ReaderBackend::XlsxFile(reader) => {
                reader.worksheet_range(name).map_err(|err| err.to_string())
            }
            ReaderBackend::XlsxBytes(reader) => {
                reader.worksheet_range(name).map_err(|err| err.to_string())
            }
            ReaderBackend::AutoFile(reader) => {
                reader.worksheet_range(name).map_err(|err| err.to_string())
            }
            ReaderBackend::AutoBytes(reader) => {
                reader.worksheet_range(name).map_err(|err| err.to_string())
            }
        }
    }

    fn worksheet_formula(&mut self, name: &str) -> Result<calamine::Range<String>, String> {
        match self {
            ReaderBackend::XlsxFile(reader) => reader
                .worksheet_formula(name)
                .map_err(|err| err.to_string()),
            ReaderBackend::XlsxBytes(reader) => reader
                .worksheet_formula(name)
                .map_err(|err| err.to_string()),
            ReaderBackend::AutoFile(reader) => reader
                .worksheet_formula(name)
                .map_err(|err| err.to_string()),
            ReaderBackend::AutoBytes(reader) => reader
                .worksheet_formula(name)
                .map_err(|err| err.to_string()),
        }
    }

    fn worksheet_style(&mut self, name: &str) -> Result<StyleRange, String> {
        match self {
            ReaderBackend::XlsxFile(reader) => {
                reader.worksheet_style(name).map_err(|err| err.to_string())
            }
            ReaderBackend::XlsxBytes(reader) => {
                reader.worksheet_style(name).map_err(|err| err.to_string())
            }
            ReaderBackend::AutoFile(reader) => {
                reader.worksheet_style(name).map_err(|err| err.to_string())
            }
            ReaderBackend::AutoBytes(reader) => {
                reader.worksheet_style(name).map_err(|err| err.to_string())
            }
        }
    }

    fn merges(&mut self, name: &str) -> Vec<Dimensions> {
        match self {
            ReaderBackend::XlsxFile(reader) => {
                reader.merge_cells_by_sheet_name(name).unwrap_or_default()
            }
            ReaderBackend::XlsxBytes(reader) => {
                reader.merge_cells_by_sheet_name(name).unwrap_or_default()
            }
            _ => Vec::new(),
        }
    }

    fn hyperlinks(&mut self, name: &str) -> Vec<Hyperlink> {
        match self {
            ReaderBackend::XlsxFile(reader) => {
                reader.hyperlinks_by_sheet_name(name).unwrap_or_default()
            }
            ReaderBackend::XlsxBytes(reader) => {
                reader.hyperlinks_by_sheet_name(name).unwrap_or_default()
            }
            _ => Vec::new(),
        }
    }

    fn workbook_properties(&mut self) -> Option<WorkbookProperties> {
        match self {
            ReaderBackend::XlsxFile(reader) => reader.workbook_properties().ok(),
            ReaderBackend::XlsxBytes(reader) => reader.workbook_properties().ok(),
            _ => None,
        }
    }

    fn has_vba(&mut self) -> Result<bool, String> {
        match self {
            ReaderBackend::XlsxFile(reader) => reader
                .vba_project()
                .map(|project| project.is_some())
                .map_err(|err| err.to_string()),
            ReaderBackend::XlsxBytes(reader) => reader
                .vba_project()
                .map(|project| project.is_some())
                .map_err(|err| err.to_string()),
            ReaderBackend::AutoFile(reader) => reader
                .vba_project()
                .map(|project| project.is_some())
                .map_err(|err| err.to_string()),
            ReaderBackend::AutoBytes(reader) => reader
                .vba_project()
                .map(|project| project.is_some())
                .map_err(|err| err.to_string()),
        }
    }

    #[allow(dead_code)]
    fn open_workbook_type(&self) -> &'static str {
        match self {
            ReaderBackend::XlsxFile(_) | ReaderBackend::XlsxBytes(_) => "xlsx",
            ReaderBackend::AutoFile(_) | ReaderBackend::AutoBytes(_) => "auto",
        }
    }
}

type RangeAlias = calamine::Range<Data>;

/// `(range, target, location, displayed text, tooltip)` returned to Python.
type HyperlinkTuple = (
    String,
    Option<String>,
    Option<String>,
    Option<String>,
    Option<String>,
);

// ---------------------------------------------------------------------------
// Cached worksheet data
// ---------------------------------------------------------------------------

type Bounds = (u32, u32, u32, u32);

pub(crate) struct SheetCache {
    pub(crate) values: calamine::Range<Data>,
    pub(crate) formulas: calamine::Range<String>,
    pub(crate) styles: StyleRange,
    pub(crate) styles_loaded: bool,
    pub(crate) merges: Vec<Dimensions>,
    pub(crate) hyperlinks: Vec<Hyperlink>,
    pub(crate) bounds: Option<Bounds>,
}

impl SheetCache {
    fn empty() -> Self {
        SheetCache {
            values: calamine::Range::default(),
            formulas: calamine::Range::default(),
            styles: StyleRange::empty(),
            styles_loaded: true,
            merges: Vec::new(),
            hyperlinks: Vec::new(),
            bounds: None,
        }
    }

    /// Return the formula for an absolute zero-based cell, if present.
    pub(crate) fn formula_at(&self, row: u32, col: u32) -> Option<&str> {
        let formula = self.formulas.get_value((row, col))?;
        if formula.is_empty() {
            None
        } else {
            Some(formula.as_str())
        }
    }

    pub(crate) fn value_at(&self, row: u32, col: u32) -> &Data {
        self.values.get_value((row, col)).unwrap_or(&Data::Empty)
    }
}

#[derive(Debug, Clone, Default)]
pub(crate) struct ReaderProperties {
    pub(crate) creator: Option<String>,
    pub(crate) last_modified_by: Option<String>,
    pub(crate) created: Option<String>,
    pub(crate) modified: Option<String>,
    pub(crate) title: Option<String>,
    pub(crate) subject: Option<String>,
    pub(crate) description: Option<String>,
    pub(crate) keywords: Option<String>,
    pub(crate) category: Option<String>,
    pub(crate) company: Option<String>,
    pub(crate) manager: Option<String>,
    pub(crate) application: Option<String>,
    pub(crate) custom_properties: HashMap<String, String>,
}

impl From<WorkbookProperties> for ReaderProperties {
    fn from(props: WorkbookProperties) -> Self {
        ReaderProperties {
            creator: props.creator,
            last_modified_by: props.last_modified_by,
            created: props.created,
            modified: props.modified,
            title: props.title,
            subject: props.subject,
            description: props.description,
            keywords: props.keywords,
            category: props.category,
            company: props.company,
            manager: props.manager,
            application: props.application,
            custom_properties: props.custom_properties,
        }
    }
}

fn compute_bounds(
    values: &calamine::Range<Data>,
    formulas: &calamine::Range<String>,
) -> Option<Bounds> {
    let mut min_row = u32::MAX;
    let mut min_col = u32::MAX;
    let mut max_row = 0u32;
    let mut max_col = 0u32;
    let mut found = false;

    if let Some((start_row, start_col)) = values.start() {
        for (rel_row, rel_col, _) in values.used_cells() {
            let row = start_row + rel_row as u32;
            let col = start_col + rel_col as u32;
            found = true;
            min_row = min_row.min(row);
            min_col = min_col.min(col);
            max_row = max_row.max(row);
            max_col = max_col.max(col);
        }
    }
    if let Some((start_row, start_col)) = formulas.start() {
        for (rel_row, rel_col, formula) in formulas.used_cells() {
            if formula.is_empty() {
                continue;
            }
            let row = start_row + rel_row as u32;
            let col = start_col + rel_col as u32;
            found = true;
            min_row = min_row.min(row);
            min_col = min_col.min(col);
            max_row = max_row.max(row);
            max_col = max_col.max(col);
        }
    }

    if found {
        Some((min_row, min_col, max_row, max_col))
    } else {
        None
    }
}

// ---------------------------------------------------------------------------
// NativeReader
// ---------------------------------------------------------------------------

/// Native workbook reader exposed to Python as `ropenpyxl._core.NativeReader`.
#[pyclass(module = "ropenpyxl._core")]
pub struct NativeReader {
    pub(crate) backend: Option<ReaderBackend>,
    pub(crate) cache: HashMap<String, SheetCache>,
    pub(crate) metas: Vec<SheetMeta>,
    pub(crate) defined: Vec<(String, String)>,
    pub(crate) props: ReaderProperties,
}

fn open_backend_from_path(path: &str) -> PyResult<ReaderBackend> {
    let path_ref = Path::new(path);
    let ext = path_ref
        .extension()
        .and_then(|ext| ext.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();
    let file = File::open(path_ref).map_err(|err| {
        PyOSError::new_err(format!("failed to open '{}': {err}", path_ref.display()))
    })?;
    if ext == "xlsx" || ext == "xlsm" {
        Xlsx::new(BufReader::new(file))
            .map(ReaderBackend::XlsxFile)
            .map_err(|err| {
                PyValueError::new_err(format!("failed to read workbook '{path}': {err}"))
            })
    } else {
        drop(file);
        open_workbook_auto(path_ref)
            .map(ReaderBackend::AutoFile)
            .map_err(|err| {
                PyValueError::new_err(format!("failed to read workbook '{path}': {err}"))
            })
    }
}

fn open_backend_from_bytes(data: &[u8]) -> PyResult<ReaderBackend> {
    if data.is_empty() {
        return Err(PyValueError::new_err("workbook data is empty"));
    }
    match Xlsx::new(Cursor::new(data.to_vec())) {
        Ok(reader) => Ok(ReaderBackend::XlsxBytes(reader)),
        Err(xlsx_err) => match open_workbook_auto_from_rs(Cursor::new(data.to_vec())) {
            Ok(reader) => Ok(ReaderBackend::AutoBytes(reader)),
            Err(auto_err) => Err(PyValueError::new_err(format!(
                "failed to read workbook from bytes: {auto_err} (xlsx parser: {xlsx_err})"
            ))),
        },
    }
}

#[pymethods]
impl NativeReader {
    /// Open a workbook from a filesystem path or an in-memory byte buffer.
    #[new]
    #[pyo3(signature = (path=None, data=None))]
    fn py_new(path: Option<&str>, data: Option<&[u8]>) -> PyResult<Self> {
        let backend = match (path, data) {
            (Some(path), None) => open_backend_from_path(path)?,
            (None, Some(bytes)) => open_backend_from_bytes(bytes)?,
            (Some(_), Some(_)) => {
                return Err(PyValueError::new_err(
                    "provide either 'path' or 'data', not both",
                ))
            }
            (None, None) => {
                return Err(PyValueError::new_err(
                    "either 'path' or 'data' must be provided",
                ))
            }
        };

        let metadata = backend.sheets_metadata();
        let metas = metadata
            .iter()
            .map(|sheet| SheetMeta {
                name: sheet.name.clone(),
                typ: sheet_type_name(&sheet.typ),
                visibility: sheet_visibility_name(&sheet.visible),
            })
            .collect();
        let defined = backend.defined_names();
        let mut reader = NativeReader {
            backend: Some(backend),
            cache: HashMap::new(),
            metas,
            defined,
            props: ReaderProperties::default(),
        };
        if let Some(backend) = reader.backend.as_mut() {
            if let Some(props) = backend.workbook_properties() {
                reader.props = ReaderProperties::from(props);
            }
        }
        Ok(reader)
    }

    /// Names of all sheets in workbook order.
    fn sheet_names(&self) -> Vec<String> {
        self.metas.iter().map(|meta| meta.name.clone()).collect()
    }

    /// Sheet metadata as `(name, type, visibility)` tuples.
    fn sheet_metadata(&self) -> Vec<(String, String, String)> {
        self.metas
            .iter()
            .map(|meta| (meta.name.clone(), meta.typ.clone(), meta.visibility.clone()))
            .collect()
    }

    /// Workbook defined names as `(name, formula)` tuples.
    fn defined_names(&self) -> Vec<(String, String)> {
        self.defined.clone()
    }

    /// Document properties as a Python dictionary.
    fn properties(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let dict = PyDict::new(py);
        let props = &self.props;
        dict.set_item("creator", props.creator.clone())?;
        dict.set_item("last_modified_by", props.last_modified_by.clone())?;
        dict.set_item("created", props.created.clone())?;
        dict.set_item("modified", props.modified.clone())?;
        dict.set_item("title", props.title.clone())?;
        dict.set_item("subject", props.subject.clone())?;
        dict.set_item("description", props.description.clone())?;
        dict.set_item("keywords", props.keywords.clone())?;
        dict.set_item("category", props.category.clone())?;
        dict.set_item("company", props.company.clone())?;
        dict.set_item("manager", props.manager.clone())?;
        dict.set_item("application", props.application.clone())?;
        let custom = PyDict::new(py);
        for (key, value) in &props.custom_properties {
            custom.set_item(key, value)?;
        }
        dict.set_item("custom_properties", custom)?;
        Ok(dict.into_any().unbind())
    }

    /// Whether the workbook embeds a VBA project (`.xlsm`/`.xlsb`).
    fn has_vba(&mut self) -> PyResult<bool> {
        let backend = self.backend.as_mut().ok_or_else(closed_error)?;
        backend.has_vba().map_err(PyValueError::new_err)
    }

    /// Return the used range bounds as zero-based `(min_row, min_col, max_row, max_col)`.
    ///
    /// An empty sheet returns `(0, 0, -1, -1)`.
    fn sheet_bounds(&mut self, name: &str) -> PyResult<(i64, i64, i64, i64)> {
        let cache = self.ensure_sheet(name)?;
        Ok(match cache.bounds {
            Some((min_row, min_col, max_row, max_col)) => (
                i64::from(min_row),
                i64::from(min_col),
                i64::from(max_row),
                i64::from(max_col),
            ),
            None => (0, 0, -1, -1),
        })
    }

    /// Merged ranges for a sheet as zero-based inclusive tuples.
    fn merged_ranges(&mut self, name: &str) -> PyResult<Vec<(u32, u32, u32, u32)>> {
        let cache = self.ensure_sheet(name)?;
        Ok(cache
            .merges
            .iter()
            .map(|dims| (dims.start.0, dims.start.1, dims.end.0, dims.end.1))
            .collect())
    }

    /// Hyperlinks for a sheet as `(range, target, location, display, tooltip)`.
    fn hyperlinks(&mut self, name: &str) -> PyResult<Vec<HyperlinkTuple>> {
        let cache = self.ensure_sheet(name)?;
        Ok(cache
            .hyperlinks
            .iter()
            .map(|link| {
                (
                    range_name(
                        link.range.start.0,
                        link.range.start.1,
                        link.range.end.0,
                        link.range.end.1,
                    ),
                    link.target.clone(),
                    link.location.clone(),
                    link.displayed_text.clone(),
                    link.tooltip.clone(),
                )
            })
            .collect())
    }

    /// Read a single cell value. Rows and columns are one-based.
    #[pyo3(signature = (name, row, col, data_only=false))]
    fn get_cell(
        &mut self,
        py: Python<'_>,
        name: &str,
        row: u32,
        col: u32,
        data_only: bool,
    ) -> PyResult<Py<PyAny>> {
        if row == 0 || col == 0 {
            return Err(PyValueError::new_err(
                "row and column are one-based and must be >= 1",
            ));
        }
        let (row0, col0) = (row - 1, col - 1);
        let cache = self.ensure_sheet(name)?;
        if !data_only {
            if let Some(formula) = cache.formula_at(row0, col0) {
                let text = format!("={formula}");
                return Ok(PyString::new(py, &text).into_any().unbind());
            }
        }
        data_to_py(py, cache.value_at(row0, col0))
    }

    /// Read the formula text (without the leading `=`) for a cell, if any.
    fn get_formula(&mut self, name: &str, row: u32, col: u32) -> PyResult<Option<String>> {
        if row == 0 || col == 0 {
            return Err(PyValueError::new_err(
                "row and column are one-based and must be >= 1",
            ));
        }
        let cache = self.ensure_sheet(name)?;
        Ok(cache.formula_at(row - 1, col - 1).map(str::to_string))
    }

    /// Read the canonical style dictionary for a cell, or `None` for default style.
    fn get_style(
        &mut self,
        py: Python<'_>,
        name: &str,
        row: u32,
        col: u32,
    ) -> PyResult<Option<Py<PyAny>>> {
        if row == 0 || col == 0 {
            return Err(PyValueError::new_err(
                "row and column are one-based and must be >= 1",
            ));
        }
        self.ensure_styles(name)?;
        let Some(cache) = self.cache.get(name) else {
            return Err(PyKeyError::new_err(name.to_string()));
        };
        match cache.styles.get((row - 1, col - 1)) {
            Some(style) if !is_effectively_default(style) => Ok(Some(style_to_pydict(py, style)?)),
            _ => Ok(None),
        }
    }

    /// Return summary statistics for a worksheet as a dictionary.
    fn sheet_stats(&mut self, py: Python<'_>, name: &str) -> PyResult<Py<PyAny>> {
        let cache = self.ensure_sheet(name)?;
        let dict = PyDict::new(py);
        let (rows, cols, cells) = match cache.bounds {
            Some((min_row, min_col, max_row, max_col)) => (
                max_row - min_row + 1,
                max_col - min_col + 1,
                u64::from(max_row - min_row + 1) * u64::from(max_col - min_col + 1),
            ),
            None => (0, 0, 0),
        };
        let non_empty = cache.values.used_cells().count();
        let formula_count = cache
            .formulas
            .used_cells()
            .filter(|(_, _, formula)| !formula.is_empty())
            .count();
        dict.set_item("rows", rows)?;
        dict.set_item("cols", cols)?;
        dict.set_item("cells", cells)?;
        dict.set_item("non_empty_cells", non_empty)?;
        dict.set_item("formula_count", formula_count)?;
        dict.set_item("merged_ranges", cache.merges.len())?;
        dict.set_item("hyperlinks", cache.hyperlinks.len())?;
        dict.set_item("styles_loaded", cache.styles_loaded)?;
        Ok(dict.into_any().unbind())
    }

    /// Release the parsed workbook and free cached worksheets.
    fn close(&mut self) {
        self.backend = None;
        self.cache.clear();
    }

    /// Whether `close()` has been called.
    fn is_closed(&self) -> bool {
        self.backend.is_none()
    }

    fn __len__(&self) -> usize {
        self.metas.len()
    }

    fn __repr__(&self) -> String {
        let state = if self.backend.is_none() {
            "closed"
        } else {
            "open"
        };
        format!(
            "NativeReader(sheets={}, state='{}')",
            self.metas.len(),
            state
        )
    }

    /// Create a streaming row iterator over a one-based rectangular region.
    #[allow(clippy::too_many_arguments)] // signature mirrors the Python API
    #[pyo3(signature = (name, min_row, max_row, min_col, max_col, data_only=false))]
    fn iter_rows(
        slf: Py<Self>,
        py: Python<'_>,
        name: &str,
        min_row: u32,
        max_row: u32,
        min_col: u32,
        max_col: u32,
        data_only: bool,
    ) -> PyResult<NativeRowIterator> {
        if min_row == 0 || min_col == 0 || max_row == 0 || max_col == 0 {
            return Err(PyValueError::new_err(
                "row and column bounds are one-based and must be >= 1",
            ));
        }
        {
            let mut reader = slf.borrow_mut(py);
            reader.ensure_sheet(name)?;
        }
        Ok(NativeRowIterator {
            reader: slf,
            sheet: name.to_string(),
            current_row: min_row - 1,
            end_row: max_row - 1,
            start_col: min_col - 1,
            end_col: max_col - 1,
            data_only,
        })
    }
}

impl NativeReader {
    pub(crate) fn ensure_sheet(&mut self, name: &str) -> PyResult<&mut SheetCache> {
        if self.backend.is_none() {
            return Err(closed_error());
        }
        if !self.cache.contains_key(name) {
            let Some(meta) = self.metas.iter().find(|meta| meta.name == name).cloned() else {
                return Err(PyKeyError::new_err(format!(
                    "worksheet '{name}' does not exist"
                )));
            };
            let loaded = if meta.typ == "worksheet" {
                self.load_sheet(name)?
            } else {
                SheetCache::empty()
            };
            self.cache.insert(name.to_string(), loaded);
        }
        self.cache
            .get_mut(name)
            .ok_or_else(|| PyRuntimeError::new_err(format!("sheet cache missing '{name}'")))
    }

    fn load_sheet(&mut self, name: &str) -> PyResult<SheetCache> {
        let backend = self.backend.as_mut().ok_or_else(closed_error)?;
        let values = backend.worksheet_range(name).map_err(|err| {
            PyValueError::new_err(format!("failed to read sheet '{name}': {err}"))
        })?;
        let formulas = backend.worksheet_formula(name).unwrap_or_default();
        let merges = backend.merges(name);
        let hyperlinks = backend.hyperlinks(name);
        let bounds = compute_bounds(&values, &formulas);
        Ok(SheetCache {
            values,
            formulas,
            styles: StyleRange::empty(),
            styles_loaded: false,
            merges,
            hyperlinks,
            bounds,
        })
    }

    pub(crate) fn ensure_styles(&mut self, name: &str) -> PyResult<()> {
        self.ensure_sheet(name)?;
        let already_loaded = self
            .cache
            .get(name)
            .map(|cache| cache.styles_loaded)
            .unwrap_or(false);
        if already_loaded {
            return Ok(());
        }
        let styles = self
            .backend
            .as_mut()
            .ok_or_else(closed_error)?
            .worksheet_style(name)
            .map_err(|err| {
                PyValueError::new_err(format!("failed to read styles for sheet '{name}': {err}"))
            })?;
        if let Some(cache) = self.cache.get_mut(name) {
            cache.styles = styles;
            cache.styles_loaded = true;
        }
        Ok(())
    }

    pub(crate) fn meta(&self, name: &str) -> Option<&SheetMeta> {
        self.metas.iter().find(|meta| meta.name == name)
    }

    #[allow(dead_code)]
    pub(crate) fn style_summary(&mut self, name: &str, row: u32, col: u32) -> Option<String> {
        self.ensure_styles(name).ok()?;
        let cache = self.cache.get(name)?;
        let style = cache.styles.get((row, col))?;
        Some(StyleSummary(style).to_string())
    }
}

fn closed_error() -> PyErr {
    PyRuntimeError::new_err("reader is closed")
}

// ---------------------------------------------------------------------------
// Row iterator
// ---------------------------------------------------------------------------

/// Streaming iterator over worksheet rows.
#[pyclass(module = "ropenpyxl._core")]
pub struct NativeRowIterator {
    reader: Py<NativeReader>,
    sheet: String,
    current_row: u32,
    end_row: u32,
    start_col: u32,
    end_col: u32,
    data_only: bool,
}

impl NativeRowIterator {
    fn finished(&self) -> bool {
        self.current_row > self.end_row
    }
}

#[pymethods]
impl NativeRowIterator {
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__(&mut self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        if self.finished() {
            return Ok(None);
        }
        let row = self.current_row;
        let reader = self.reader.borrow(py);
        let Some(cache) = reader.cache.get(&self.sheet) else {
            return Err(PyRuntimeError::new_err(
                "reader was closed or cleared while iterating",
            ));
        };

        let width = (self.end_col - self.start_col + 1) as usize;
        let mut items: Vec<Py<PyAny>> = Vec::with_capacity(width);
        for col in self.start_col..=self.end_col {
            if !self.data_only {
                if let Some(formula) = cache.formula_at(row, col) {
                    let text = format!("={formula}");
                    items.push(PyString::new(py, &text).into_any().unbind());
                    continue;
                }
            }
            items.push(data_to_py(py, cache.value_at(row, col))?);
        }
        let tuple = PyTuple::new(py, items)?;
        drop(reader);
        self.current_row += 1;
        Ok(Some(tuple.into_any().unbind()))
    }

    fn __repr__(&self) -> String {
        format!(
            "NativeRowIterator(sheet='{}', row={}, end_row={}, cols={}..={})",
            self.sheet, self.current_row, self.end_row, self.start_col, self.end_col
        )
    }
}

// ---------------------------------------------------------------------------
// Python value conversion
// ---------------------------------------------------------------------------

/// Convert a calamine `Data` value into a native Python object.
pub fn data_to_py(py: Python<'_>, data: &Data) -> PyResult<Py<PyAny>> {
    match data {
        Data::Empty => Ok(py.None()),
        Data::Int(value) => Ok(value.into_pyobject(py)?.into_any().unbind()),
        Data::Float(value) => Ok(value.into_pyobject(py)?.into_any().unbind()),
        Data::String(value) => Ok(PyString::new(py, value).into_any().unbind()),
        Data::Bool(value) => Ok(value.into_pyobject(py)?.to_owned().into_any().unbind()),
        Data::DateTime(value) => excel_datetime_to_py(py, value),
        Data::DateTimeIso(value) | Data::DurationIso(value) => {
            Ok(PyString::new(py, value).into_any().unbind())
        }
        Data::Error(error) => Ok(PyString::new(py, &error.to_string()).into_any().unbind()),
    }
}

fn time_components(dt: &ExcelDateTime) -> (i32, u8, u8, u8, u8, u8, u32) {
    let (year, month, day, hour, minute, second, milli) = dt.to_ymd_hms_milli();
    (
        i32::from(year),
        month,
        day,
        hour,
        minute,
        second,
        u32::from(milli) * 1_000,
    )
}

fn timedelta_from_serial(serial: f64) -> PyResult<(i32, i32, i32)> {
    let total_micros = (serial * 86_400.0 * 1_000_000.0).round() as i64;
    let days = total_micros.div_euclid(86_400_000_000) as i32;
    let rem = total_micros.rem_euclid(86_400_000_000);
    let seconds = (rem / 1_000_000) as i32;
    let micros = (rem % 1_000_000) as i32;
    Ok((days, seconds, micros))
}

/// Convert an Excel serial datetime or duration into `datetime` objects.
pub fn excel_datetime_to_py(py: Python<'_>, dt: &ExcelDateTime) -> PyResult<Py<PyAny>> {
    if dt.is_duration() {
        let (days, seconds, micros) = timedelta_from_serial(dt.as_f64())?;
        let delta = PyDelta::new(py, days, seconds, micros, true)?;
        return Ok(delta.into_any().unbind());
    }

    let (year, month, day, hour, minute, second, micros) = time_components(dt);
    // Excel stores time-only values on the fictional dates 1899-12-30/31.
    if year == 1899 && month == 12 && (day == 30 || day == 31) {
        let time = PyTime::new(py, hour, minute, second, micros, None)?;
        return Ok(time.into_any().unbind());
    }
    match PyDateTime::new(py, year, month, day, hour, minute, second, micros, None) {
        Ok(value) => Ok(value.into_any().unbind()),
        Err(_) => {
            // Extremely old/out-of-range serial dates are exposed as dates
            // when possible, otherwise as a string so reading never fails.
            let text = format!("{year:04}-{month:02}-{day:02} {hour:02}:{minute:02}:{second:02}");
            match PyDate::new(py, year, month, day) {
                Ok(value) if hour == 0 && minute == 0 && second == 0 && micros == 0 => {
                    Ok(value.into_any().unbind())
                }
                _ => Ok(PyString::new(py, &text).into_any().unbind()),
            }
        }
    }
}

/// Convert a calamine hyperlink target into the `internal:`/external URL form.
pub fn hyperlink_url(link: &Hyperlink) -> Option<String> {
    if let Some(target) = &link.target {
        if let Some(location) = &link.location {
            if !location.is_empty() && !target.contains('#') {
                return Some(format!("{target}#{location}"));
            }
        }
        Some(target.clone())
    } else {
        link.location
            .as_ref()
            .filter(|location| !location.is_empty())
            .map(|location| format!("internal:{location}"))
    }
}
