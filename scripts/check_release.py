#!/usr/bin/env python3
"""Release readiness checker for ropenpyxl.

Usage::

    python scripts/check_release.py            # metadata, assets, docs, tests
    python scripts/check_release.py --build    # also build wheel + sdist into dist/
    python scripts/check_release.py --allow-dirty

Exits with status 0 only if every check passes.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

REQUIRED_FILES = [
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
    "python/ropenpyxl/__init__.py",
    "python/ropenpyxl/__main__.py",
    "python/ropenpyxl/_core.pyi",
    "python/ropenpyxl/py.typed",
    "python/ropenpyxl/workbook.py",
    "python/ropenpyxl/worksheet.py",
    "python/ropenpyxl/readonly.py",
    "python/ropenpyxl/cell.py",
    "python/ropenpyxl/styles.py",
    "python/ropenpyxl/records.py",
    "python/ropenpyxl/utils.py",
    "python/ropenpyxl/cli.py",
    "src/lib.rs",
    "src/reader.rs",
    "src/writer.rs",
    "src/style.rs",
    "src/utils.rs",
    "tests/conftest.py",
    "tests/assets/basic.xlsx",
    "tests/assets/styled.xlsx",
    "tests/assets/formulas_cached.xlsx",
    "tests/assets/types.xlsx",
    "tests/assets/large_5000.xlsx",
    "tests/assets/logo.png",
    "tests/assets/minimal.ods",
    "assets/logo.png",
    "assets/logo.svg",
    "assets/sample_data.csv",
    "assets/sample_sales.xlsx",
    "assets/manifest.json",
    "benchmarks/benchmark.py",
    "benchmarks/results/latest.md",
    "benchmarks/results/latest.json",
    "scripts/generate_assets.py",
    "docs/index.md",
    "docs/architecture.md",
    "docs/migration.md",
    "docs/api.md",
    "docs/performance.md",
    "docs/development.md",
    "docs/vi/README.md",
    "docs/robots.txt",
    "overrides/main.html",
    "examples/quickstart.py",
    "examples/streaming_write.py",
    "examples/streaming_read.py",
    "examples/preserve_styles.py",
    "examples/records_and_pandas.py",
    ".github/workflows/ci.yml",
    ".github/workflows/release.yml",
    ".github/workflows/docs.yml",
    ".github/ISSUE_TEMPLATE/bug_report.yml",
    ".github/ISSUE_TEMPLATE/feature_request.yml",
    ".github/pull_request_template.md",
]


class Checker:
    def __init__(self) -> None:
        self.failures: list[str] = []
        self.passed = 0

    def check(self, condition: bool, message: str) -> None:
        if condition:
            self.passed += 1
            print(f"  [ok]   {message}")
        else:
            self.failures.append(message)
            print(f"  [FAIL] {message}")

    def section(self, title: str) -> None:
        print(f"\n{title}")


def read_version_pyproject() -> str | None:
    text = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    try:
        import tomllib

        data = tomllib.loads(text)
        return data.get("project", {}).get("version")
    except ModuleNotFoundError:  # Python < 3.11
        match = re.search(r'(?ms)^\[project\].*?^version\s*=\s*"([^"]+)"', text)
        return match.group(1) if match else None


def read_version_cargo() -> str | None:
    text = (ROOT / "Cargo.toml").read_text(encoding="utf-8")
    match = re.search(r'(?ms)^\[package\].*?^version\s*=\s*"([^"]+)"', text)
    return match.group(1) if match else None


def read_version_lock() -> str | None:
    text = (ROOT / "Cargo.lock").read_text(encoding="utf-8")
    match = re.search(r'(?ms)^name = "ropenpyxl"\nversion = "([^"]+)"', text)
    return match.group(1) if match else None


def read_version_init() -> str | None:
    text = (ROOT / "python" / "ropenpyxl" / "__init__.py").read_text(encoding="utf-8")
    # The public version comes from the extension; just verify the assignment exists.
    return "__version__ = _core.__version__" in text and "present" or None


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--build", action="store_true", help="build wheel and sdist into dist/")
    parser.add_argument("--skip-tests", action="store_true", help="skip pytest collection count")
    parser.add_argument("--allow-dirty", action="store_true", help="allow uncommitted git changes")
    args = parser.parse_args(argv)

    checker = Checker()

    checker.section("1. Required files")
    missing = [name for name in REQUIRED_FILES if not (ROOT / name).is_file()]
    checker.check(not missing, f"all {len(REQUIRED_FILES)} required files exist" + (f" (missing: {missing})" if missing else ""))

    checker.section("2. Version consistency")
    py_version = read_version_pyproject()
    cargo_version = read_version_cargo()
    lock_version = read_version_lock()
    checker.check(bool(py_version), f"pyproject version present ({py_version})")
    checker.check(py_version == cargo_version, "pyproject version == Cargo.toml version")
    checker.check(cargo_version == lock_version, "Cargo.toml version == Cargo.lock version")
    try:
        sys.path.insert(0, str(ROOT / "python"))
        import ropenpyxl  # type: ignore[import-not-found]

        installed = ropenpyxl.__version__
        checker.check(
            installed == py_version,
            f"installed extension version matches metadata ({installed})",
        )
    except Exception as exc:  # pragma: no cover - developer feedback
        checker.check(False, f"ropenpyxl import works ({type(exc).__name__}: {exc})")

    checker.section("3. Assets and manifests")
    for manifest_path in (ROOT / "assets" / "manifest.json", ROOT / "tests" / "assets" / "manifest.json"):
        if not manifest_path.exists():
            checker.check(False, f"manifest exists: {manifest_path.relative_to(ROOT)}")
            continue
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        missing_assets = [rel for rel in manifest.get("files", []) if not (ROOT / rel).is_file()]
        checker.check(bool(manifest.get("files")) and not missing_assets, f"{manifest_path.relative_to(ROOT)} lists existing files")

    checker.section("4. Metadata and documentation")
    pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    checker.check('name = "ropenpyxl"' in pyproject, "project name is ropenpyxl")
    checker.check("requires-python = \">=3.9\"" in pyproject, "requires-python is >=3.9")
    for keyword in ("maturin", "pyo3", "abi3-py39", "constant_memory"):
        haystack = pyproject + (ROOT / "Cargo.toml").read_text(encoding="utf-8")
        checker.check(keyword in haystack, f"build config mentions {keyword}")
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    checker.check(len(readme) > 5_000, "README is substantial")
    for token in ("ropenpyxl", "openpyxl", "XlsxWriter", "benchmark", "MIT"):
        checker.check(token.lower() in readme.lower(), f"README mentions {token}")
    license_text = (ROOT / "LICENSE").read_text(encoding="utf-8")
    checker.check("MIT License" in license_text, "LICENSE is MIT")
    pyi = (ROOT / "python" / "ropenpyxl" / "_core.pyi").read_text(encoding="utf-8")
    compile(pyi, "_core.pyi", "exec")
    checker.check("class NativeReader" in pyi and "class NativeWriter" in pyi, "_core.pyi declares native classes")
    for path in sorted((ROOT / "python" / "ropenpyxl").glob("*.py")):
        compile(path.read_text(encoding="utf-8"), str(path), "exec")
    checker.check(True, "all Python modules compile")
    public_init = (ROOT / "python" / "ropenpyxl" / "__init__.py").read_text(encoding="utf-8")
    checker.check("__all__" in public_init, "public package defines __all__")
    checker.check((ROOT / "python" / "ropenpyxl" / "py.typed").exists(), "py.typed marker is shipped")

    checker.section("4b. Developer attribution and SEO metadata")
    cargo_text = (ROOT / "Cargo.toml").read_text(encoding="utf-8")
    checker.check('name = "MintSource"' in pyproject, "PyPI author is MintSource")
    checker.check("https://github.com/coffeecms/ropenpyxl" in pyproject, "pyproject repository points to coffeecms/ropenpyxl")
    checker.check("https://github.com/coffeecms/ropenpyxl" in cargo_text, "Cargo repository points to coffeecms/ropenpyxl")
    checker.check("mintsource.dev" in pyproject and "utm_source=pypi" in pyproject, "PyPI project URLs market mintsource.dev with UTM")
    checker.check("mintsource.dev" in cargo_text, "Cargo homepage links to mintsource.dev")
    checker.check(
        "ropenpyxl/ropenpyxl" not in pyproject
        and "ropenpyxl/ropenpyxl" not in cargo_text
        and "ropenpyxl/ropenpyxl" not in readme,
        "no placeholder ropenpyxl/ropenpyxl URLs remain",
    )
    checker.check("## Developed by MintSource" in readme, "README carries the MintSource developer section")
    checker.check("mintsource.dev" in readme and "utm_source=github" in readme, "README marketing links carry UTM parameters")
    checker.check("## Frequently asked questions (FAQ)" in readme, "README includes a search-friendly FAQ")
    try:
        import ropenpyxl as _rp  # type: ignore[import-not-found]

        checker.check(_rp.__author__ == "MintSource", "package __author__ is MintSource")
        checker.check(_rp.__developer_url__ == "https://mintsource.dev", "package exposes __developer_url__")
        checker.check(_rp.__url__ == "https://github.com/coffeecms/ropenpyxl", "package exposes the canonical GitHub URL")
    except Exception as exc:  # pragma: no cover - developer feedback
        checker.check(False, f"developer metadata import failed ({type(exc).__name__}: {exc})")
    mkdocs_text = (ROOT / "mkdocs.yml").read_text(encoding="utf-8")
    overrides = (ROOT / "overrides" / "main.html").read_text(encoding="utf-8")
    robots = (ROOT / "docs" / "robots.txt").read_text(encoding="utf-8")
    for token in ("site_url:", "site_description:", "site_author: MintSource", "https://github.com/coffeecms/ropenpyxl", "mintsource.dev"):
        checker.check(token in mkdocs_text, f"mkdocs.yml contains {token!r}")
    for token in ('application/ld+json', '"@type": "SoftwareApplication"', '"@type": "FAQPage"', "mintsource.dev", "coffeecms/ropenpyxl"):
        checker.check(token in overrides, f"overrides/main.html contains {token!r}")
    checker.check("Sitemap: https://coffeecms.github.io/ropenpyxl/sitemap.xml" in robots, "robots.txt points at the docs sitemap")
    checker.check((ROOT / "docs" / "development.md").is_file() and "MintSource" in (ROOT / "docs" / "development.md").read_text(encoding="utf-8"), "development guide credits MintSource")

    checker.section("5. Source hygiene")
    marker_pattern = re.compile(r"\b(?:TODO|FIXME|XXX)\b|OWNER/REPO")
    offenders: list[str] = []
    for folder in ("src", "python", "tests", "examples", "benchmarks", "scripts"):
        base = ROOT / folder
        if not base.exists():
            continue
        for path in base.rglob("*"):
            if not path.is_file() or path.suffix not in {".rs", ".py", ".pyi", ".md", ".toml", ".yml", ".yaml"}:
                continue
            if path.name == "check_release.py":
                continue
            text = path.read_text(encoding="utf-8", errors="replace")
            if marker_pattern.search(text):
                offenders.append(str(path.relative_to(ROOT)))
    for doc in (ROOT / "README.md", ROOT / "CHANGELOG.md"):
        if marker_pattern.search(doc.read_text(encoding="utf-8")):
            offenders.append(doc.name)
    checker.check(not offenders, "no TODO/FIXME/placeholder markers in sources" + (f" ({offenders})" if offenders else ""))

    checker.section("6. Workflows")
    ci = (ROOT / ".github" / "workflows" / "ci.yml").read_text(encoding="utf-8")
    release = (ROOT / ".github" / "workflows" / "release.yml").read_text(encoding="utf-8")
    for token in ("cargo fmt", "cargo clippy", "cargo test", "pytest", "maturin"):
        checker.check(token in ci, f"ci.yml contains {token!r}")
    for token in ("PyO3/maturin-action", "pypi-publish", "release"):
        checker.check(token in release, f"release.yml contains {token!r}")
    checker.check("windows-latest" in ci and "ubuntu-latest" in ci and "macos-latest" in ci, "CI covers Windows, Linux and macOS")
    docs_workflow_path = ROOT / ".github" / "workflows" / "docs.yml"
    if docs_workflow_path.is_file():
        docs_workflow = docs_workflow_path.read_text(encoding="utf-8")
        for token in ("mkdocs build --strict", "actions/upload-pages-artifact", "actions/deploy-pages", "pages: write"):
            checker.check(token in docs_workflow, f"docs.yml contains {token!r}")

    checker.section("7. Test suite")
    if args.skip_tests:
        checker.check(True, "test collection skipped (--skip-tests)")
    else:
        proc = subprocess.run(
            [sys.executable, "-m", "pytest", "--collect-only", "-q"],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        match = re.search(r"(\d+)\s+tests? collected", proc.stdout + proc.stderr)
        collected = int(match.group(1)) if match else 0
        checker.check(proc.returncode == 0, "pytest collection succeeds")
        checker.check(collected >= 200, f"test suite contains at least 200 collectible tests (found {collected})")
        bench = json.loads((ROOT / "benchmarks" / "results" / "latest.json").read_text(encoding="utf-8"))
        checker.check(bench.get("cells", 0) >= 10_000, "benchmark results are populated")
        checker.check(any(item["engine"] == "ropenpyxl" for item in bench.get("results", [])), "benchmark includes ropenpyxl")

    checker.section("8. Git working tree")
    if (ROOT / ".git").exists():
        proc = subprocess.run(["git", "status", "--porcelain"], cwd=ROOT, capture_output=True, text=True)
        dirty = bool(proc.stdout.strip())
        if args.allow_dirty:
            checker.check(True, "git working tree cleanliness not enforced (--allow-dirty)")
        else:
            checker.check(proc.returncode == 0 and not dirty, "git working tree is clean")
    else:
        checker.check(True, "not a git repository yet (skipped)")

    if args.build:
        checker.section("9. Build distributions")
        maturin = shutil.which("maturin")
        checker.check(maturin is not None, "maturin executable is available")
        if maturin is not None:
            dist = ROOT / "dist"
            dist.mkdir(exist_ok=True)
            proc = subprocess.run(
                [maturin, "build", "--release", "--sdist", "--out", str(dist)],
                cwd=ROOT,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            if proc.returncode != 0:
                print(proc.stdout[-2000:])
                print(proc.stderr[-2000:])
            checker.check(proc.returncode == 0, "maturin builds wheel + sdist")
            artifacts = sorted(dist.glob("ropenpyxl-*"))
            checker.check(any(path.suffix == ".whl" for path in artifacts), "wheel artifact exists in dist/")
            checker.check(any(path.name.endswith(".tar.gz") for path in artifacts), "sdist artifact exists in dist/")
            for artifact in artifacts:
                checker.check(artifact.stat().st_size > 1_000, f"{artifact.name} is non-trivial ({artifact.stat().st_size} bytes)")

    print("\n" + "=" * 64)
    if checker.failures:
        print(f"NOT READY: {len(checker.failures)} check(s) failed, {checker.passed} passed")
        for failure in checker.failures:
            print(f"  - {failure}")
        return 1
    print(f"READY TO PUBLISH: {checker.passed} checks passed")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
