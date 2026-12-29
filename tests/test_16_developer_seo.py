"""Developer attribution, SEO metadata and MintSource marketing checks."""

from __future__ import annotations

import json
import re
from pathlib import Path

import pytest

import ropenpyxl as rp

from conftest import ROOT

REPO = "https://github.com/coffeecms/ropenpyxl"
MINT = "https://mintsource.dev"


def _read(rel: str) -> str:
    return (ROOT / rel).read_text(encoding="utf-8")


def _front_matter(text: str) -> dict:
    yaml = pytest.importorskip("yaml")
    match = re.match(r"^---\n(.*?)\n---\n", text, re.S)
    assert match, "page is missing YAML front matter"
    data = yaml.safe_load(match.group(1))
    assert isinstance(data, dict)
    return data


# ---------------------------------------------------------------------------
# Python / Cargo / PyPI metadata
# ---------------------------------------------------------------------------


def test_pyproject_metadata_carries_developer_and_seo_terms() -> None:
    tomllib = pytest.importorskip("tomllib")
    data = tomllib.loads(_read("pyproject.toml"))
    project = data["project"]
    assert project["authors"] == [{"name": "MintSource"}]
    assert project["maintainers"] == [{"name": "MintSource"}]
    assert "MintSource" in project["description"]
    assert "openpyxl/XlsxWriter alternative" in project["description"]
    keywords = set(project["keywords"])
    assert {
        "openpyxl alternative",
        "xlsxwriter alternative",
        "fast excel python",
        "rust excel",
        "mintsource",
        "coffeecms",
    } <= keywords
    urls = project["urls"]
    assert urls["Repository"] == REPO
    assert urls["Source Code"] == REPO
    assert urls["Bug Tracker"] == REPO + "/issues"
    assert urls["Changelog"] == REPO + "/blob/main/CHANGELOG.md"
    assert urls["Documentation"] == REPO + "#readme"
    for label in ("Homepage", "MintSource (Developer)"):
        assert urls[label].startswith(MINT)
        assert "utm_source=pypi" in urls[label]
        assert "utm_campaign=ropenpyxl" in urls[label]
    assert urls["MintSource Rust catalogue"].startswith(MINT + "/categories/rust-projects-libraries")
    assert "utm_source=pypi" in urls["MintSource Rust catalogue"]
    assert urls["MintSource services"].startswith(MINT + "/jobs")
    assert "utm_source=pypi" in urls["MintSource services"]


def test_cargo_metadata_points_to_coffeecms_and_mintsource() -> None:
    tomllib = pytest.importorskip("tomllib")
    data = tomllib.loads(_read("Cargo.toml"))
    package = data["package"]
    assert package["authors"] == ["MintSource"]
    assert package["repository"] == REPO
    assert package["homepage"].startswith(MINT)
    assert "utm_source=crates" in package["homepage"]
    assert package["documentation"] == REPO + "#readme"
    assert package["license"] == "MIT"


def test_public_python_metadata_constants() -> None:
    assert rp.__author__ == "MintSource"
    assert rp.__developer__ == "MintSource"
    assert rp.__license__ == "MIT"
    assert rp.__url__ == REPO
    assert rp.__repository_url__ == REPO
    assert rp.__developer_url__ == MINT
    urls = rp.__project_urls__
    assert urls["Repository"] == REPO
    assert urls["Documentation"] == REPO + "#readme"
    assert urls["Issues"] == REPO + "/issues"
    assert urls["Homepage"].startswith(MINT)
    assert "utm_source=ropenpyxl" in urls["Homepage"]
    for name in (
        "__author__",
        "__developer__",
        "__developer_url__",
        "__license__",
        "__repository_url__",
        "__url__",
        "__project_urls__",
    ):
        assert name in rp.__all__
        assert hasattr(rp, name)


def test_package_docstring_and_cli_surface() -> None:
    doc = rp.__doc__ or ""
    assert REPO in doc
    assert MINT in doc
    assert "MintSource" in doc
    result = __import__("subprocess").run(
        [__import__("sys").executable, "-m", "ropenpyxl", "--version"],
        cwd=ROOT,
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert result.returncode == 0
    assert "ropenpyxl 1.0.0" in result.stdout


def test_new_workbooks_credit_mintsource_by_default(tmp_path: Path) -> None:
    assert rp.DocumentProperties().creator == "MintSource"
    for write_only in (False, True):
        wb = rp.Workbook(write_only=write_only)
        if write_only:
            ws = wb.add_worksheet("Data")
        else:
            ws = wb.active
        ws["A1"] = "credit"
        target = tmp_path / f"credit_{write_only}.xlsx"
        wb.save(target)
        with rp.load_workbook(target, read_only=True) as ro:
            assert ro.properties.creator == "MintSource"
            assert ro.properties.title is None or isinstance(ro.properties.title, str)


def test_generated_sample_workbooks_embed_mintsource_metadata() -> None:
    for rel in ("assets/sample_sales.xlsx", "tests/assets/sample_sales.xlsx"):
        with rp.load_workbook(ROOT / rel, read_only=True) as wb:
            props = wb.properties
            assert props.title == "ropenpyxl Sample Sales"
            assert props.creator == "MintSource"
            assert props.company == "MintSource"
            assert "MintSource" in (props.description or "")
            assert "https://mintsource.dev" in (props.description or "")
            assert "MintSource" in (props.keywords or "")
            assert "openpyxl alternative" in (props.keywords or "")


# ---------------------------------------------------------------------------
# README marketing & SEO copy
# ---------------------------------------------------------------------------


def test_readme_starts_with_badges_linking_to_repo_and_mintsource() -> None:
    readme = _read("README.md")
    head = readme[:1500]
    assert readme.startswith("# ropenpyxl\n")
    assert "shields.io" in head
    assert f"]({REPO})" in head
    assert "mintsource.dev/?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl" in head
    assert "Built%20by-MintSource" in head
    assert "## Developed by MintSource" in readme


def test_readme_developer_section_links_all_marketing_destinations() -> None:
    readme = _read("README.md")
    section_start = readme.index("## Developed by MintSource")
    section_end = readme.index("---", section_start)
    section = readme[section_start:section_end]
    for path in (
        "/categories/rust-projects-libraries",
        "/jobs",
    ):
        assert f"mintsource.dev{path}?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl" in section
    assert REPO in section
    assert "independent software studio" in section
    assert "Rust, Go and PostgreSQL 19" in section
    assert "same engineers who support it" in section


def test_readme_faq_answers_search_queries_truthfully() -> None:
    readme = _read("README.md")
    faq_start = readme.index("## Frequently asked questions (FAQ)")
    faq_end = readme.index("## Development, support and MintSource", faq_start)
    faq = readme[faq_start:faq_end]
    for question in (
        "### Is ropenpyxl faster than openpyxl and XlsxWriter?",
        "### Can ropenpyxl replace openpyxl or XlsxWriter in my project?",
        "### Which Excel formats does ropenpyxl support?",
        "### Is ropenpyxl free for commercial use?",
        "### Who develops ropenpyxl?",
    ):
        assert question in faq
    assert "4.7×" in faq and "10.4×" in faq
    assert "MIT License" in faq
    assert "MintSource Jobs & Services" in faq
    assert "mintsource.dev/jobs?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl" in faq


def test_readme_support_table_and_footer_market_mintsource() -> None:
    readme = _read("README.md")
    for path in ("/categories/rust-projects-libraries", "/jobs", "/contact", "/categories/all", "/sell-code-codecanyon-alternative"):
        assert f"mintsource.dev{path}?utm_source=github&utm_medium=readme&utm_campaign=ropenpyxl" in readme, path
    assert "## Development, support and MintSource" in readme
    assert "PostgreSQL 19" in readme
    assert readme.rstrip().endswith(
        "source at **[coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl)**."
    )


def test_readme_mintsource_links_are_utm_tagged_and_https() -> None:
    readme = _read("README.md")
    links = re.findall(r"\]\((https?://[^)\s]+)", readme)
    mint_links = [link for link in links if "mintsource.dev" in link]
    assert len(mint_links) >= 12
    assert all(link.startswith("https://mintsource.dev") for link in mint_links)
    assert all("utm_source=github" in link for link in mint_links)
    assert all("utm_campaign=ropenpyxl" in link for link in mint_links)
    # Repository links in README should use the canonical coffeecms owner.
    repo_links = [link for link in links if "github.com" in link and "ropenpyxl" in link and "coffeecms" not in link]
    assert repo_links == []
    assert "https://github.com/coffeecms/ropenpyxl" in readme


# ---------------------------------------------------------------------------
# Documentation site: meta, structured data, sitemap, robots, deploy
# ---------------------------------------------------------------------------


def test_mkdocs_seo_configuration() -> None:
    yaml = pytest.importorskip("yaml")
    config = yaml.safe_load(_read("mkdocs.yml"))
    assert config["site_name"] == "ropenpyxl"
    assert config["site_url"] == "https://coffeecms.github.io/ropenpyxl/"
    assert "openpyxl" in config["site_description"]
    assert "XlsxWriter" in config["site_description"]
    assert "MintSource" in config["site_description"]
    assert "mintsource.dev" in config["site_description"]
    assert config["site_author"] == "MintSource"
    assert "MintSource" in config["copyright"] and "mintsource.dev" in config["copyright"]
    assert config["repo_url"] == REPO
    assert config["repo_name"] == "coffeecms/ropenpyxl"
    assert config["theme"]["custom_dir"] == "overrides"
    nav_targets = [value for item in config["nav"] for value in item.values()]
    assert "development.md" in nav_targets
    assert "vi/README.md" in nav_targets
    social = {entry["link"] for entry in config["extra"]["social"]}
    assert any(link.startswith("https://github.com/coffeecms") for link in social)
    assert any(
        link.startswith("https://mintsource.dev/?utm_source=docs&utm_medium=docs&utm_campaign=ropenpyxl")
        for link in social
    )
    assert "pymdownx.superfences" in config["markdown_extensions"]


def test_json_ld_and_meta_tags_in_mkdocs_override() -> None:
    template = _read("overrides/main.html")
    assert 'extends "base.html"' in template
    assert "{% block extrahead %}" in template
    assert '{{ super() }}' in template
    # Author meta is emitted by the theme from mkdocs.yml `site_author`; the
    # override must not emit a duplicate tag (the Jinja comment may mention it).
    assert re.search(r'^\s*<meta\s+name="author"', template, re.M) is None
    assert '<meta name="keywords"' in template
    for keyword in ("openpyxl alternative", "XlsxWriter alternative", "ropenpyxl", "MintSource"):
        assert keyword in template
    assert 'name="robots" content="index, follow' in template
    assert 'property="og:title"' in template
    assert 'name="twitter:card"' in template
    script = re.search(
        r'<script type="application/ld\+json">\s*(\{.*?\})\s*</script>', template, re.S
    )
    assert script, "JSON-LD script not found"
    data = json.loads(script.group(1))
    graph = data["@graph"]
    by_type = {item["@type"]: item for item in graph}
    assert {"SoftwareApplication", "WebSite", "FAQPage"} <= set(by_type)
    app = by_type["SoftwareApplication"]
    assert app["name"] == "ropenpyxl"
    assert app["codeRepository"] == REPO
    assert app["url"] == REPO
    assert app["license"] == "https://opensource.org/licenses/MIT"
    assert set(app["programmingLanguage"]) == {"Python", "Rust"}
    assert "openpyxl and XlsxWriter alternative" in app["description"]
    assert app["author"]["name"] == "MintSource"
    assert app["publisher"]["name"] == "MintSource"
    assert app["author"]["url"].startswith(MINT)
    assert "utm_source=docs" in app["author"]["url"]
    assert "utm_medium=schema" in app["publisher"]["url"]
    assert app["offers"]["price"] == "0"
    assert app["offers"]["priceCurrency"] == "USD"
    website = by_type["WebSite"]
    assert website["url"] == "https://coffeecms.github.io/ropenpyxl/"
    faq = by_type["FAQPage"]
    questions = [item["name"] for item in faq["mainEntity"]]
    assert len(questions) >= 4
    assert any("faster than openpyxl" in question for question in questions)
    assert any("Who develops ropenpyxl" in question for question in questions)


def test_docs_pages_have_unique_seo_front_matter() -> None:
    pages = [
        "docs/index.md",
        "docs/migration.md",
        "docs/architecture.md",
        "docs/api.md",
        "docs/performance.md",
        "docs/development.md",
        "docs/vi/README.md",
    ]
    descriptions: list[str] = []
    titles: list[str] = []
    for rel in pages:
        meta = _front_matter(_read(rel))
        assert meta.get("title"), rel
        description = meta.get("description", "")
        assert 70 <= len(description) <= 260, (rel, len(description))
        assert meta.get("keywords"), rel
        assert "ropenpyxl" in description.lower() or "Excel" in description, rel
        assert "ropenpyxl" in meta["keywords"] or "Excel" in meta["keywords"], rel
        descriptions.append(description)
        titles.append(meta["title"])
    assert len(set(descriptions)) == len(pages), "meta descriptions should be unique per page"
    assert len(set(titles)) == len(pages), "page titles should be unique"
    vi_meta = _front_matter(_read("docs/vi/README.md"))
    assert "MintSource" in vi_meta["description"]
    assert "ropenpyxl" in vi_meta["title"].lower()


def test_development_guide_markets_mintsource_with_evidence() -> None:
    page = _read("docs/development.md")
    assert "# Development, support and MintSource" in page
    assert REPO in page
    assert "Rust, Go and PostgreSQL 19" in page
    assert "independent software studio" in page
    for path in (
        "/categories/rust-projects-libraries",
        "/jobs",
        "/contact",
        "/about",
        "/categories/all",
        "/sell-code-codecanyon-alternative",
        "/pricing",
        "/support/getting-started",
    ):
        assert f"mintsource.dev{path}?utm_source=docs&utm_medium=development&utm_campaign=ropenpyxl" in page, path
    assert "## Tóm tắt tiếng Việt" in page
    assert "utm_source=docs&utm_medium=development_vi&utm_campaign=ropenpyxl" in page
    assert "700+ Python tests" in page


def test_home_and_vietnamese_pages_credit_mintsource() -> None:
    home = _read("docs/index.md")
    assert "MintSource" in home
    assert "utm_source=docs&utm_medium=home&utm_campaign=ropenpyxl" in home
    assert "mintsource.dev/categories/rust-projects-libraries" in home
    assert "mintsource.dev/jobs" in home
    vi = _read("docs/vi/README.md")
    assert "## Phát triển bởi MintSource" in vi
    assert "utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl" in vi
    assert "mintsource.dev/categories/rust-projects-libraries" in vi
    assert "mintsource.dev/jobs" in vi
    assert "MintSource Jobs & Services" in vi


def test_docs_robots_sitemap_and_pages_workflow() -> None:
    robots = _read("docs/robots.txt")
    assert "User-agent: *" in robots
    assert "Allow: /" in robots
    assert "Sitemap: https://coffeecms.github.io/ropenpyxl/sitemap.xml" in robots
    workflow = _read(".github/workflows/docs.yml")
    for token in (
        "mkdocs build --strict",
        "actions/upload-pages-artifact",
        "actions/deploy-pages",
        "pages: write",
        "id-token: write",
        "github-pages",
        "docs/**",
        "overrides/**",
        "mkdocs.yml",
    ):
        assert token in workflow, token
    yaml = pytest.importorskip("yaml")
    data = yaml.safe_load(workflow)
    assert {"build", "deploy"} <= set(data["jobs"])
    assert data["jobs"]["deploy"]["needs"] == "build"


# ---------------------------------------------------------------------------
# Community / publishing docs and placeholder-free release files
# ---------------------------------------------------------------------------


def test_community_and_publishing_docs_credit_repo_and_mintsource() -> None:
    contributing = _read("CONTRIBUTING.md")
    security = _read("SECURITY.md")
    publishing = _read("PUBLISHING.md")
    assert REPO in contributing and "mintsource.dev" in contributing
    assert REPO in security and "mintsource.dev/contact" in security
    assert "coffeecms" in publishing and "mintsource.dev" in publishing
    # Publishing guide covers GitHub + PyPI + SEO + marketing operations.
    for token in (
        "Owner: **`coffeecms`**",
        "Repository: **`ropenpyxl`**",
        "GitHub repository SEO and marketing settings",
        "PyPI listing SEO checklist",
        "Documentation site SEO",
        "UTM convention used in this repository",
        "Topics:",
        "Social preview",
        "Search Console",
        "mintsource.dev/?utm_source=github&utm_medium=repo_settings&utm_campaign=ropenpyxl",
    ):
        assert token in publishing, token


def test_release_files_contain_no_old_owner_or_placeholder_urls() -> None:
    checked = [
        "README.md",
        "CHANGELOG.md",
        "CONTRIBUTING.md",
        "SECURITY.md",
        "PUBLISHING.md",
        "pyproject.toml",
        "Cargo.toml",
        "mkdocs.yml",
        "overrides/main.html",
        "docs/index.md",
        "docs/development.md",
        "docs/vi/README.md",
        "docs/performance.md",
        "docs/migration.md",
        "docs/api.md",
        "docs/architecture.md",
        ".github/workflows/ci.yml",
        ".github/workflows/release.yml",
        ".github/workflows/docs.yml",
    ]
    # Build placeholder needles dynamically so this guard test does not itself
    # trip the source-hygiene scanner in scripts/check_release.py.
    owner_repo = "OWNER" + "/" + "REPO"
    forbidden = [
        "github.com/" + "ropenpyxl/" + "ropenpyxl",
        "ropenpyxl/" + "ropenpyxl",
        "<" + "OWNER>/ropenpyxl",
        owner_repo,
    ]
    for rel in checked:
        text = _read(rel)
        for needle in forbidden:
            assert needle not in text, f"{needle!r} still present in {rel}"


def test_release_checker_validates_developer_seo_metadata() -> None:
    source = _read("scripts/check_release.py")
    for token in (
        "4b. Developer attribution and SEO metadata",
        "overrides/main.html",
        "docs/robots.txt",
        "docs/development.md",
        "application/ld+json",
        "utm_source=pypi",
        "mkdocs build --strict",
    ):
        assert token in source, token
