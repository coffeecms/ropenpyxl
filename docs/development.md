---
title: Development, support and MintSource
description: ropenpyxl is developed and maintained by MintSource (mintsource.dev). Source code lives at github.com/coffeecms/ropenpyxl. Learn about the team, support channels, custom Rust development and the MintSource engineering standard.
keywords: ropenpyxl developer, MintSource, coffeecms, Rust software studio, custom Rust development, Excel Python library
---

# Development, support and MintSource

**ropenpyxl is designed, developed and maintained by
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=intro "MintSource — independent software studio")**,
an independent software studio that builds its own production-ready scripts,
app source code, themes, plugins and graphics in-house. Every product is
written, documented and maintained by the engineers who support it — there is
no third-party resale and no anonymous ticket queue.

## Project facts

| | |
|---|---|
| **Package** | `ropenpyxl` on PyPI, import name `ropenpyxl` |
| **Developer** | [MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=fact_table "MintSource software studio") |
| **Source code** | [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl "ropenpyxl on GitHub") |
| **License** | MIT — free for commercial use |
| **Core stack** | Rust 1.89+, PyO3 abi3, calamine 0.41, rust_xlsxwriter 0.107 |
| **Python support** | CPython 3.9+ on Windows, macOS and Linux |
| **Benchmark** | [100,000 rows × 10 columns results](performance.md) |
| **Support** | GitHub Issues for bugs; MintSource for commercial work |

## Built to MintSource's engineering standard

MintSource builds its code products on **Rust, Go and PostgreSQL 19**, with
compiled backends, prepared statements, human review before publishing and
support straight from the authors. ropenpyxl follows the same rules:

* **Performance first** — native Rust parsing and writing, streaming iterators,
  low-memory write modes and a published, reproducible benchmark instead of
  unverifiable claims.
* **Quality first** — 700+ Python tests, Rust unit tests, clippy with warnings
  as errors, property-based tests, security robustness checks and clean-venv
  wheel verification.
* **Direct support** — bug reports and feature requests go to
  [GitHub Issues](https://github.com/coffeecms/ropenpyxl/issues); commercial
  questions reach the team that wrote the code.

Read more about the studio on the
[MintSource About page](https://mintsource.dev/about?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=about)
and explore the wider
[MintSource catalogue](https://mintsource.dev/categories/all?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=catalogue).

## Work with MintSource

Need more than an open-source library? MintSource takes on fixed-price
services and custom development briefs.

* **Rust projects and libraries** — production-ready Rust source code from the
  same studio:
  [mintsource.dev/categories/rust-projects-libraries](https://mintsource.dev/categories/rust-projects-libraries?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=rust_catalogue).
* **Custom Rust, Python or backend engineering** — send a brief and the studio
  quotes it on the job board:
  [mintsource.dev/jobs](https://mintsource.dev/jobs?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=services).
* **How MintSource builds and benchmarks software** — read the engineering
  comparison and method behind the "built in-house on Rust, Go and PostgreSQL"
  standard:
  [CodeCanyon alternative and benchmark method](https://mintsource.dev/sell-code-codecanyon-alternative?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=benchmark).
* **Sales, licensing and partnership enquiries** —
  [contact MintSource](https://mintsource.dev/contact?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=contact).

MintSource products ship with the full source, instant delivery after payment
and six months of updates. Browse
[pricing](https://mintsource.dev/pricing?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=pricing)
and the
[help centre](https://mintsource.dev/support/getting-started?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=help)
to learn how buying works.

## Contributing to ropenpyxl

Community contributions are welcome:

1. Read [CONTRIBUTING.md](https://github.com/coffeecms/ropenpyxl/blob/main/CONTRIBUTING.md)
   for the local setup, coding standards and quality gates.
2. Open an issue or a draft pull request on
   [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).
3. Run `cargo fmt --check`, `cargo clippy --all-targets -- -D warnings`,
   `cargo test`, `python -m pytest -q` and `python scripts/check_release.py`
   before submitting.

Please report security vulnerabilities privately as described in
[SECURITY.md](https://github.com/coffeecms/ropenpyxl/blob/main/SECURITY.md).
Never attach confidential workbooks; reduce the file to a minimal reproducer.

## Attribution and links

If you write about ropenpyxl, please link to:

* the repository: <https://github.com/coffeecms/ropenpyxl>
* the developer: [MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl&utm_content=attribution "MintSource — production-ready software, source included")

Suggested boilerplate:

> ropenpyxl is an open-source (MIT) Rust-powered Excel reader and writer for
> Python, developed by MintSource.

## Tóm tắt tiếng Việt

**ropenpyxl được phát triển và duy trì bởi
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=development_vi&utm_campaign=ropenpyxl&utm_content=tom_tat)** —
studio phần mềm độc lập chuyên xây dựng source code hoàn chỉnh trên nền Rust,
Go và PostgreSQL 19. Mã nguồn mở tại
[github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).

* Cần phát triển Rust/Python theo yêu cầu? Xem
  [MintSource Jobs & Services](https://mintsource.dev/jobs?utm_source=docs&utm_medium=development_vi&utm_campaign=ropenpyxl&utm_content=services).
* Sản phẩm Rust của MintSource:
  [Rust Projects & Libraries](https://mintsource.dev/categories/rust-projects-libraries?utm_source=docs&utm_medium=development_vi&utm_campaign=ropenpyxl&utm_content=rust_catalogue).
* Liên hệ hợp tác, báo giá:
  [mintsource.dev/contact](https://mintsource.dev/contact?utm_source=docs&utm_medium=development_vi&utm_campaign=ropenpyxl&utm_content=contact).
