# Publishing ropenpyxl to GitHub and PyPI

This checklist takes the repository from a clean checkout to a public GitHub
repository, a PyPI release and an SEO-ready documentation site.

**Project identity**

| | |
|---|---|
| PyPI / import name | `ropenpyxl` |
| Source code | <https://github.com/coffeecms/ropenpyxl> |
| Developer | [MintSource](https://mintsource.dev/?utm_source=github&utm_medium=publishing_guide&utm_campaign=ropenpyxl&utm_content=identity) — independent software studio |
| Documentation site | <https://coffeecms.github.io/ropenpyxl/> (GitHub Pages, deployed by `.github/workflows/docs.yml`) |
| License | MIT |

Everything needed is already in the tree; no secrets live in the repository.
The metadata, README, docs template and workflows already point to
`coffeecms/ropenpyxl` and `mintsource.dev`. If the project ever moves to a
different owner, update `pyproject.toml`, `Cargo.toml`, `README.md`,
`mkdocs.yml`, `overrides/main.html`, `docs/**`, `.github/workflows/*` and
`scripts/check_release.py` together.

## 1. Pre-flight (local)

```bash
# Rust quality gates
cargo fmt --check
cargo clippy --all-targets -- -D warnings
cargo test

# Python test-suite (700+ tests)
python -m pip install -e . --no-build-isolation
python -m pytest -q

# Metadata, version consistency, assets, docs, workflows and test count
python scripts/check_release.py
```

`scripts/check_release.py` verifies, among other things:

- one version across `pyproject.toml`, `Cargo.toml`, `Cargo.lock` and the
  installed `ropenpyxl.__version__`;
- required repository files (README, LICENSE, CHANGELOG, docs, overrides,
  workflows, type stubs, assets, fixtures, examples);
- developer/SEO metadata (GitHub `coffeecms/ropenpyxl`, MintSource links with
  UTM on the homepage, JSON-LD schema and robots/sitemap files);
- no leftover `TODO`/`FIXME`/placeholder markers in sources;
- at least 200 collected tests.

## 2. Build and inspect distributions

```bash
python -m pip install "maturin>=1.8,<2" twine build
python scripts/check_release.py --build --allow-dirty   # or: maturin build --release --sdist --out dist
```

This project uses PyO3 `abi3-py39`, so each platform produces one wheel that
works on CPython 3.9 and newer:

- `ropenpyxl-1.0.0-cp39-abi3-win_amd64.whl` (built locally on Windows)
- `ropenpyxl-1.0.0-cp39-abi3-manylinux_2_17_x86_64.whl` / `aarch64` (CI)
- `ropenpyxl-1.0.0-cp39-abi3-macosx_10_12_x86_64.whl` / `arm64` (CI)
- `ropenpyxl-1.0.0.tar.gz` (sdist)

Validate metadata and long-description rendering (PyPI listing):

```bash
twine check dist/*
```

Smoke-test the wheel **and** the sdist in a fresh virtual environment:

```bash
python -m venv .venv-smoke
# Windows: .venv-smoke\Scripts\activate
# POSIX:   source .venv-smoke/bin/activate
python -m pip install --upgrade pip
python -m pip install dist/ropenpyxl-1.0.0-*.whl pytest hypothesis openpyxl XlsxWriter psutil Pillow pandas PyYAML
python -c "import ropenpyxl as rp; print(rp.__version__, rp.engine_version(), rp.__author__)"
pytest -q
```

## 3. Push to GitHub (`coffeecms/ropenpyxl`)

```bash
git remote -v        # origin  https://github.com/coffeecms/ropenpyxl.git
git add .
git commit -m "Release ropenpyxl 1.0.0"
git push -u origin main
```

Workflows that run after pushing:

- **CI** (`.github/workflows/ci.yml`): Rust fmt/clippy/test on Ubuntu; wheel
  build + pytest matrix on Windows, Ubuntu and macOS with Python 3.9, 3.11 and
  3.13; distribution build + `twine check`.
- **Documentation** (`.github/workflows/docs.yml`): builds MkDocs Material with
  `--strict` and deploys `site/` to GitHub Pages. Enable **Settings → Pages →
  Build and deployment → Source: GitHub Actions** once.

### GitHub repository SEO and marketing settings

In **Settings → General** (or the repository About panel), set:

- **Description:** `Ultra-fast Excel reader & writer for Python — Rust-powered openpyxl/XlsxWriter alternative. Built by MintSource (mintsource.dev).`
- **Website:** `https://mintsource.dev/?utm_source=github&utm_medium=repo_settings&utm_campaign=ropenpyxl`
- **Topics:** `python`, `rust`, `excel`, `xlsx`, `xlsm`, `openpyxl`, `xlsxwriter`,
  `openpyxl-alternative`, `xlsxwriter-alternative`, `spreadsheet`,
  `calamine`, `rust-xlsxwriter`, `pyo3`, `pandas`, `excel-export`,
  `performance`, `mintsource`, `coffeecms`
- **Social preview:** upload a 1280×640 PNG (the files in `assets/` are a logo,
  not a full social card). Optional but improves link previews on GitHub,
  Twitter/X, LinkedIn and Discord.
- **Features:** enable Issues; Discussions optional; Sponsorship optional.
- **Security:** enable private vulnerability reporting (matches `SECURITY.md`).
- **Branches:** protect `main` and require the `CI` checks before merge.

## 4. Configure PyPI trusted publishing (recommended)

No API token needs to be stored in GitHub.

1. Create or reserve the `ropenpyxl` project on PyPI.
2. On PyPI: **Your projects → ropenpyxl → Publishing → Add a new pending
   publisher** (or “Manage → Publishing” for an existing project):
   - Publisher: **GitHub**
   - Owner: **`coffeecms`**
   - Repository: **`ropenpyxl`**
   - Workflow name: **`release.yml`**
   - Environment: **`pypi`**
3. In the GitHub repository: **Settings → Environments → New environment**,
   name it `pypi`. Optionally add required reviewers or restrict deployment
   tags to `v*`.

If you prefer a token instead, create a PyPI API token scoped to the project and
add it as the `PYPI_API_TOKEN` repository secret, then replace the
`pypa/gh-action-pypi-publish` step in `.github/workflows/release.yml` with
`password: ${{ secrets.PYPI_API_TOKEN }}`.

### PyPI listing SEO checklist

The metadata in `pyproject.toml` already provides:

- **Summary:** *Ultra-fast Excel reader and writer for Python
  (openpyxl/XlsxWriter alternative) by MintSource.*
- **Keywords:** `excel`, `xlsx`, `xlsm`, `spreadsheet`, `openpyxl`,
  `xlsxwriter`, `openpyxl alternative`, `xlsxwriter alternative`,
  `fast excel python`, `rust excel`, `calamine`, `rust_xlsxwriter`, `pyo3`,
  `mintsource`, `coffeecms`.
- **Project URLs:** Homepage and “MintSource (Developer)” → `mintsource.dev`
  with `utm_source=pypi`; Repository, Source Code, Changelog, Bug Tracker and
  Documentation → `github.com/coffeecms/ropenpyxl`; plus MintSource Rust
  catalogue and services links.
- **Classifiers:** Python 3.9–3.14, Rust, Typing :: Typed, MIT License,
  spreadsheet/business audience.
- **Long description:** `README.md` rendered on PyPI, containing the MintSource
  developer section, benchmark numbers, FAQ and links back to the repository and
  studio. All repository links in the README are absolute so they work from
  PyPI as well as GitHub.

After publishing, confirm the PyPI page shows the project links, badges,
description and `Author: MintSource`.

## 5. Release

```bash
# 1. Update the version everywhere (checklist below) and CHANGELOG.md
# 2. Commit, then tag and push
git tag -a v1.0.0 -m "ropenpyxl 1.0.0"
git push origin v1.0.0
```

Pushing a `v*` tag triggers `.github/workflows/release.yml`:

1. **test** — fmt, clippy, cargo test, full pytest suite on Ubuntu.
2. **wheels** — `PyO3/maturin-action` builds abi3 wheels:
   - Ubuntu x86_64 and aarch64 (manylinux),
   - Windows x64,
   - macOS x86_64 (`macos-15-intel`) and arm64 (`macos-latest`).
3. **sdist** — `maturin sdist`.
4. **publish** — `pypa/gh-action-pypi-publish` uploads all artifacts to PyPI
   using OIDC trusted publishing (`id-token: write`, environment `pypi`),
   followed by a GitHub Release with generated notes and attached artifacts.

### Dry run on TestPyPI (optional)

Temporarily add `repository-url: https://test.pypi.org/legacy/` to the publish
step and configure a TestPyPI pending publisher with owner `coffeecms`,
repository `ropenpyxl`, workflow `release.yml`, environment `pypi`. Install
from TestPyPI with `--extra-index-url https://pypi.org/simple` so runtime
dependencies resolve. Remove or guard the change before the production release.

### Manual upload fallback

```bash
twine upload --repository testpypi dist/*   # dry run
twine upload dist/*                         # production; prompts for a token
```

Never commit tokens. Use `TWINE_USERNAME=__token__` and
`TWINE_PASSWORD=<token>` environment variables or a `~/.pypirc` outside the
repository.

## 6. Documentation site SEO

The docs site is built with MkDocs Material and is designed to rank for
queries such as *“openpyxl alternative”*, *“XlsxWriter alternative”*,
*“fast Excel reader Python”* and *“Rust Excel library”*:

| SEO element | Where |
|---|---|
| Canonical `site_url`, sitemap generation | `mkdocs.yml` (`site_url: https://coffeecms.github.io/ropenpyxl/`) |
| Titles, meta descriptions, keywords for every page | YAML front matter in `docs/*.md` and `docs/vi/README.md` |
| Open Graph / Twitter cards, author meta, robots meta | `overrides/main.html` (`extrahead` block) |
| JSON-LD `SoftwareApplication` + `WebSite` + `FAQPage` schema | `overrides/main.html` |
| `robots.txt` with sitemap URL | `docs/robots.txt` |
| Developer story and marketing landing copy | `docs/development.md`, `docs/index.md`, `docs/vi/README.md` |
| Internal links with descriptive anchor text | all docs pages |

`sitemap.xml` is generated automatically by MkDocs Material during
`mkdocs build --strict` because `site_url` is set. After the first Pages
deployment:

1. Verify `https://coffeecms.github.io/ropenpyxl/`, `/sitemap.xml` and
   `/robots.txt` load.
2. Submit the sitemap to Google Search Console and Bing Webmaster Tools.
3. Test the rich result with Google's Rich Results Test (FAQ + Software
   Application schema).
4. Keep the canonical repository URL in README, PyPI and docs aligned to
   `coffeecms/ropenpyxl`; keep marketing links pointing to `mintsource.dev`
   with UTM parameters so GitHub/PyPI/docs traffic is attributable.

### UTM convention used in this repository

| Placement | `utm_source` | `utm_medium` | `utm_campaign` |
|---|---|---|---|
| README / GitHub | `github` | `readme` | `ropenpyxl` |
| PyPI project URLs | `pypi` | `project_url` | `ropenpyxl` |
| Documentation site | `docs` | `docs` / page-specific | `ropenpyxl` |
| GitHub repository website | `github` | `repo_settings` | `ropenpyxl` |
| Python package metadata | `ropenpyxl` | `python_metadata` | `ropenpyxl` |

## 7. Version bump checklist

For every release, change the version in:

1. `Cargo.toml` → `[package] version`
2. `pyproject.toml` → `[project] version`
3. `Cargo.lock` (updated automatically by `cargo check` / build)
4. `CHANGELOG.md` → new dated section (Keep a Changelog format)
5. `overrides/main.html` and `docs/development.md` if they mention the version
6. Re-run `python scripts/check_release.py`; it fails on mismatches.

`ropenpyxl.__version__` comes from the compiled extension
(`CARGO_PKG_VERSION`), so there is no separate Python version constant.

## 8. Post-release verification

```bash
python -m pip install --upgrade ropenpyxl==1.0.0
python -c "import ropenpyxl as rp; print(rp.__version__, rp.__author__, rp.__developer_url__)"
python -m ropenpyxl --version
```

Checklist:

- [ ] All expected wheels and the sdist appear under the GitHub Release and PyPI files.
- [ ] `pip install ropenpyxl` works on Windows, Linux and macOS.
- [ ] PyPI page renders README, badges, MintSource developer links and project URLs.
- [ ] GitHub About panel shows the description, `mintsource.dev` website and topics.
- [ ] GitHub Pages docs, sitemap, robots.txt and JSON-LD validate.
- [ ] GitHub Release notes match `CHANGELOG.md`.
- [ ] `ropenpyxl` import emits no warnings.

## 9. What is intentionally not included

- No PyPI tokens, signing keys or GitHub secrets.
- No compiled binaries in the source tree (`dist/`, `target/`, `*.pyd`, `*.so`
  are ignored by `.gitignore`; build outputs never go into the sdist).
- Macros/VBA code is never executed; sample fixtures are plain, generated
  workbooks.
- No misleading performance or customer claims: benchmark figures and the
  4.7×–10.4× range are published with the raw script and results.
