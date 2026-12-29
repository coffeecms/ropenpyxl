"""Release-readiness checks: metadata, assets, docs, workflows and examples."""

from __future__ import annotations

import ast
import csv
import json
import re
import subprocess
import sys
from pathlib import Path

import pytest

import ropenpyxl as rp

from conftest import ASSETS, ROOT


def _read(rel: str) -> str:
    return (ROOT / rel).read_text(encoding="utf-8")


# ---------------------------------------------------------------------------
# Files and metadata
# ---------------------------------------------------------------------------


def test_required_project_files_exist() -> None:
    required = [
        "README.md",
        "LICENSE",
        "CHANGELOG.md",
        "CONTRIBUTING.md",
        "CODE_OF_CONDUCT.md",
        "SECURITY.md",
        "PUBLISHING.md",
        "pyproject.toml",
        "Cargo.toml",
        "Cargo.lock",
        "mkdocs.yml",
        ".gitignore",
        ".gitattributes",
        "src/lib.rs",
        "src/reader.rs",
        "src/writer.rs",
        "src/style.rs",
        "src/utils.rs",
        "python/ropenpyxl/__init__.py",
        "python/ropenpyxl/__main__.py",
        "python/ropenpyxl/_core.pyi",
        "python/ropenpyxl/py.typed",
        "docs/index.md",
        "docs/architecture.md",
        "docs/migration.md",
        "docs/api.md",
        "docs/performance.md",
        "docs/development.md",
        "docs/vi/README.md",
        "docs/robots.txt",
        "overrides/main.html",
        "benchmarks/benchmark.py",
        "benchmarks/results/latest.md",
        "benchmarks/results/latest.json",
        "scripts/generate_assets.py",
        "scripts/check_release.py",
        ".github/workflows/ci.yml",
        ".github/workflows/release.yml",
        ".github/workflows/docs.yml",
        ".github/ISSUE_TEMPLATE/bug_report.yml",
        ".github/ISSUE_TEMPLATE/feature_request.yml",
        ".github/pull_request_template.md",
    ]
    missing = [rel for rel in required if not (ROOT / rel).is_file()]
    assert missing == []


def test_version_is_consistent_across_metadata() -> None:
    tomllib = pytest.importorskip("tomllib")
    pyproject = tomllib.loads(_read("pyproject.toml"))
    cargo_version = re.search(
        r'(?ms)^\[package\].*?^version\s*=\s*"([^"]+)"', _read("Cargo.toml")
    ).group(1)
    lock_version = re.search(
        r'(?ms)^name = "ropenpyxl"\nversion = "([^"]+)"', _read("Cargo.lock")
    ).group(1)
    assert pyproject["project"]["version"] == cargo_version == lock_version == rp.__version__
    assert rp.engine_version() == rp.__version__
    assert rp._core.__version__ == rp.__version__


def test_pyproject_metadata_is_pypi_ready() -> None:
    tomllib = pytest.importorskip("tomllib")
    data = tomllib.loads(_read("pyproject.toml"))
    project = data["project"]
    assert project["name"] == "ropenpyxl"
    assert project["requires-python"] == ">=3.9"
    assert project["license"] == "MIT"
    assert project["readme"] == "README.md"
    assert "License :: OSI Approved :: MIT License" in project["classifiers"]
    assert "Programming Language :: Rust" in project["classifiers"]
    assert "Typing :: Typed" in project["classifiers"]
    assert "Programming Language :: Python :: 3.9" in project["classifiers"]
    assert "Programming Language :: Python :: 3.13" in project["classifiers"]
    assert project["scripts"]["ropenpyxl"] == "ropenpyxl.cli:main"
    assert "pandas" in project["optional-dependencies"]
    assert "pytest" in " ".join(project["optional-dependencies"]["dev"])
    assert "Homepage" in project["urls"] and "Repository" in project["urls"]
    maturin = data["tool"]["maturin"]
    assert maturin["python-source"] == "python"
    assert maturin["module-name"] == "ropenpyxl._core"
    assert "pyo3/extension-module" in maturin["features"]


def test_cargo_manifest_is_ready_for_crates_layout() -> None:
    tomllib = pytest.importorskip("tomllib")
    data = tomllib.loads(_read("Cargo.toml"))
    package = data["package"]
    assert package["name"] == "ropenpyxl"
    assert package["edition"] == "2021"
    assert package["rust-version"] == "1.89"
    assert package["license"] == "MIT"
    assert package["repository"].startswith("https://github.com/")
    deps = data["dependencies"]
    assert deps["calamine"].startswith("0.41")
    assert deps["rust_xlsxwriter"]["version"].startswith("0.107")
    assert "constant_memory" in deps["rust_xlsxwriter"]["features"]
    assert deps["pyo3"]["version"].startswith("0.30")
    assert "abi3-py39" in deps["pyo3"]["features"]
    assert data["lib"]["crate-type"] == ["cdylib", "rlib"]
    assert data["lib"]["name"] == "_core"


def test_readme_documents_every_major_area() -> None:
    readme = _read("README.md")
    assert len(readme) > 8_000
    for heading in (
        "## Installation",
        "## Quick start",
        "### 1. Stream a large workbook to disk",
        "### 2. Stream-read without materialising a workbook",
        "### 3. Edit a workbook (openpyxl-style)",
        "### 4. Formats and cell styles",
        "### 5. Records, pandas and copy",
        "### 6. Command line",
        "## Compatibility and limitations",
        "## Testing and quality",
        "## Publishing",
        "## License",
    ):
        assert heading in readme, heading
    for term in ("openpyxl", "XlsxWriter", "calamine", "rust_xlsxwriter", "benchmark", "Honesty note", "700+"):
        assert term in readme
    # Code fences must be balanced.
    assert readme.count("```") % 2 == 0


def test_license_and_changelog() -> None:
    license_text = _read("LICENSE")
    assert license_text.startswith("MIT License")
    assert "Permission is hereby granted" in license_text
    changelog = _read("CHANGELOG.md")
    assert "Keep a Changelog" in changelog
    assert f"## [{rp.__version__}]" in changelog
    assert "### Added" in changelog
    assert "MIT" in _read("CONTRIBUTING.md")


# ---------------------------------------------------------------------------
# Assets
# ---------------------------------------------------------------------------


def test_assets_manifest_and_files(tmp_path: Path) -> None:
    manifest = json.loads(_read("assets/manifest.json"))
    assert manifest["sample_rows"] == 500
    assert "assets/sample_sales.xlsx" in manifest["files"]
    assert "assets/sample_data.csv" in manifest["files"]
    for rel in manifest["files"]:
        path = ROOT / rel
        assert path.is_file(), rel
        assert path.stat().st_size > 0, rel

    csv_path = ROOT / "assets" / "sample_data.csv"
    with csv_path.open(encoding="utf-8", newline="") as handle:
        rows = list(csv.DictReader(handle))
    assert len(rows) == 500
    assert list(rows[0]) == [
        "order_id",
        "order_date",
        "region",
        "product",
        "units",
        "unit_price",
        "revenue",
        "status",
    ]
    assert rows[0]["order_id"] == "10001"

    with rp.load_workbook(ROOT / "assets" / "sample_sales.xlsx", read_only=True) as wb:
        assert wb.sheetnames == ["Sales", "Summary"]
        sales = wb["Sales"]
        assert sales.max_row == 501 and sales.max_column == 8
        assert sales["A1"].value == "Order ID"
        assert sales["A2"].value == 10001
        assert sales["B2"].number_format == "yyyy-mm-dd"
        assert sales["G2"].number_format == "#,##0.00"
        summary = wb["Summary"]
        assert summary["A1"].value == "Sales Summary"
        assert summary["B5"].value == "=SUM(Sales!G2:G501)"
        assert wb.properties.title == "ropenpyxl Sample Sales"
        assert wb.defined_names["Revenue"] == "Sales!$G$2:$G$501"


def test_sample_workbook_has_expected_styles_and_cached_summary() -> None:
    with rp.load_workbook(ROOT / "assets" / "sample_sales.xlsx", read_only=True, data_only=True) as wb:
        sales = wb["Sales"]
        header = sales["A1"]
        assert header.font.bold is True
        assert header.font.color.rgb == "FFFFFFFF"
        assert header.fill.fgColor.rgb == "FF102A43"
        assert header.alignment.horizontal == "center"
        summary = wb["Summary"]
        records = list(wb["Sales"].values)
        expected_total = sum(record[6] for record in records[1:])
        assert summary["B5"].value == pytest.approx(expected_total, rel=1e-6)
        # Cached average is rounded to two decimals in the sample generator.
        assert summary["B6"].value == pytest.approx(expected_total / 500, abs=0.01)


def test_logo_assets_are_valid(logo_png: Path) -> None:
    data = logo_png.read_bytes()
    assert data.startswith(b"\x89PNG\r\n\x1a\n")
    assert len(data) > 100
    svg = _read("assets/logo.svg")
    assert svg.startswith("<svg")
    assert "ropenpyxl" in svg
    assert "</svg>" in svg.strip()


def test_test_assets_are_present_and_manifested() -> None:
    manifest = json.loads(_read("tests/assets/manifest.json"))
    for name in (
        "tests/assets/basic.xlsx",
        "tests/assets/styled.xlsx",
        "tests/assets/formulas_cached.xlsx",
        "tests/assets/types.xlsx",
        "tests/assets/large_5000.xlsx",
        "tests/assets/minimal.ods",
        "tests/assets/logo.png",
        "tests/assets/sample_sales.xlsx",
    ):
        assert (ROOT / name).is_file(), name
        assert name in manifest["files"]
    assert len(list(ASSETS.glob("*.xlsx"))) >= 6


# ---------------------------------------------------------------------------
# Typing, docs, workflows, examples
# ---------------------------------------------------------------------------


def test_typing_markers_and_stub() -> None:
    assert (ROOT / "python" / "ropenpyxl" / "py.typed").is_file()
    stub = _read("python/ropenpyxl/_core.pyi")
    tree = ast.parse(stub)
    class_names = {node.name for node in ast.walk(tree) if isinstance(node, ast.ClassDef)}
    assert {"NativeReader", "NativeRowIterator", "NativeWriter"} <= class_names
    function_names = {node.name for node in ast.walk(tree) if isinstance(node, ast.FunctionDef)}
    assert {"engine_version", "column_letter", "cell_name", "range_name"} <= function_names
    assert "def iter_rows" in stub and "def import_sheet" in stub and "def set_default_row_height" in stub
    # Inline annotations are used across the facade.
    init_text = _read("python/ropenpyxl/__init__.py")
    assert "from __future__ import annotations" in init_text
    assert '"__version__"' in init_text


def test_docs_site_and_guides_exist() -> None:
    mkdocs = _read("mkdocs.yml")
    for target in (
        "index.md",
        "migration.md",
        "architecture.md",
        "api.md",
        "performance.md",
        "development.md",
        "vi/README.md",
    ):
        assert target in mkdocs
        assert (ROOT / "docs" / target).is_file()
    api = _read("docs/api.md")
    for name in (
        "load_workbook",
        "copy_workbook",
        "ReadOnlyWorkbook",
        "ReadOnlyWorksheet",
        "ReadOnlyCell",
        "WriteOnlyWorksheet",
        "Format",
        "iter_excel",
        "write_records",
        "read_dataframe",
        "column_index_from_string",
    ):
        assert name in api, name
    perf = _read("docs/performance.md")
    assert "4.7×" in perf and "10.4×" in perf and "20–50×" in perf
    vi = _read("docs/vi/README.md")
    assert "ropenpyxl" in vi and "Hướng dẫn nhanh" in vi and "Hiệu năng thực đo" in vi
    for filename in ("CONTRIBUTING.md", "SECURITY.md", "CODE_OF_CONDUCT.md", "PUBLISHING.md"):
        text = _read(filename)
        assert len(text) > 500, filename


def test_github_workflows_are_complete_and_parseable() -> None:
    ci = _read(".github/workflows/ci.yml")
    release = _read(".github/workflows/release.yml")
    for token in ("cargo fmt", "cargo clippy", "cargo test", "pytest", "maturin", "windows-latest", "ubuntu-latest", "macos-latest", "3.9", "3.13"):
        assert token in ci, token
    for token in ("PyO3/maturin-action", "pypa/gh-action-pypi-publish", "id-token: write", "environment:", "softprops/action-gh-release", "refs/tags/v"):
        assert token in release, token
    yaml = pytest.importorskip("yaml")
    ci_data = yaml.safe_load(ci)
    release_data = yaml.safe_load(release)
    assert "jobs" in ci_data and {"rust", "test", "build"} <= set(ci_data["jobs"])
    assert {"test", "wheels", "sdist", "publish"} <= set(release_data["jobs"])
    assert "pypi" in release_data["jobs"]["publish"]["environment"]["name"]
    # No secrets are hard-coded in workflows.
    for text in (ci, release):
        assert "pypi-" not in text.lower().replace("pypi-publish", "")
        assert "password:" not in text.lower()


def test_examples_compile_and_use_public_api() -> None:
    examples = sorted((ROOT / "examples").glob("*.py"))
    names = {path.name for path in examples}
    assert {"quickstart.py", "streaming_write.py", "streaming_read.py", "preserve_styles.py", "records_and_pandas.py"} <= names
    for path in examples:
        source = path.read_text(encoding="utf-8")
        compile(source, str(path), "exec")
        assert "_apply_style_spec" not in source, path.name
        assert "ropenpyxl" in source


@pytest.mark.slow
def test_examples_run_successfully(tmp_path: Path) -> None:
    for name in ("quickstart.py", "streaming_read.py", "preserve_styles.py", "records_and_pandas.py", "streaming_write.py"):
        result = subprocess.run(
            [sys.executable, str(ROOT / "examples" / name)],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=180,
        )
        assert result.returncode == 0, f"{name} failed:\nSTDOUT:\n{result.stdout[-2000:]}\nSTDERR:\n{result.stderr[-2000:]}"


def test_release_checker_core_passes() -> None:
    result = subprocess.run(
        [sys.executable, str(ROOT / "scripts" / "check_release.py"), "--skip-tests", "--allow-dirty"],
        cwd=ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )
    assert result.returncode == 0, result.stdout[-3000:] + "\n" + result.stderr[-2000:]
    assert "READY TO PUBLISH" in result.stdout


def test_no_private_machine_paths_or_secrets_leak_into_release_files() -> None:
    haystack_files = [
        "README.md",
        "PUBLISHING.md",
        "CHANGELOG.md",
        "pyproject.toml",
        "Cargo.toml",
        "assets/manifest.json",
        "tests/assets/manifest.json",
        "benchmarks/results/latest.md",
        "benchmarks/results/latest.json",
        "docs/index.md",
        "docs/architecture.md",
        "docs/api.md",
        "docs/migration.md",
        "docs/performance.md",
        "docs/development.md",
        "docs/vi/README.md",
        "overrides/main.html",
        "docs/robots.txt",
    ]
    needles = [
        "D:\\Server\\",
        "C:\\Users\\tienlm",
        "pypi-AgEI",
        "ghp_",
        "github_pat_",
    ]
    for rel in haystack_files:
        text = _read(rel)
        for needle in needles:
            assert needle not in text, f"{needle!r} leaked into {rel}"


def test_installed_extension_is_a_native_binary() -> None:
    suffix = Path(rp._core.__file__).suffix.lower()
    assert suffix in {".pyd", ".so", ".dylib"}, rp._core.__file__
    assert rp.engine_version() == "1.0.0"


def test_fresh_interpreter_import_has_no_warnings() -> None:
    result = subprocess.run(
        [
            sys.executable,
            "-W",
            "error",
            "-c",
            "import ropenpyxl as rp; print(rp.__version__, len(rp.__all__))",
        ],
        cwd=ROOT,
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert result.returncode == 0, result.stderr
    assert result.stderr == ""
    version, count = result.stdout.strip().split()
    assert version == "1.0.0"
    assert int(count) >= 30
