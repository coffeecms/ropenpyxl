# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/)
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [1.0.0] - 2026-12-29

### Added

- Native Rust reader backed by `calamine` 0.41 with lazy sheet caching,
  streaming row iteration, formula and style extraction, merged ranges,
  hyperlinks, defined names and document properties.
- Native Rust writer backed by `rust_xlsxwriter` 0.107 with standard,
  low-memory and constant-memory modes, bulk `write_rows`, rich formatting,
  formulas with cached results, merges, hyperlinks, images, autofilters,
  frozen panes and document properties.
- `ropenpyxl.load_workbook`, editable workbooks, write-only streaming
  workbooks, record-oriented helpers, workbook copy/convert and a CLI.
- Cross-platform abi3 wheels, type stubs, documentation, benchmarks and a
  700+ test suite (including Hypothesis property-based and packaging checks).
- Developer attribution and SEO metadata for the canonical repository
  `coffeecms/ropenpyxl` and the developing studio MintSource
  (`https://mintsource.dev`): badges, developer spotlight, FAQ section,
  PyPI/Cargo author and project URLs, MkDocs `site_url`, per-page meta
  descriptions, JSON-LD (SoftwareApplication, WebSite, FAQPage), `robots.txt`,
  GitHub Pages workflow and UTM-tagged marketing links.
- Default new-workbook creator metadata and sample workbook properties now
  credit MintSource.
