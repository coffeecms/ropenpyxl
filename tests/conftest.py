"""Shared fixtures and helpers for the ropenpyxl test-suite."""

from __future__ import annotations

import shutil
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
ASSETS = Path(__file__).resolve().parent / "assets"


@pytest.fixture(scope="session")
def assets_dir() -> Path:
    return ASSETS


@pytest.fixture(scope="session")
def repo_root() -> Path:
    return ROOT


@pytest.fixture
def asset_copy(tmp_path: Path):
    """Return a factory that copies a fixture into ``tmp_path``."""

    counter = {"n": 0}

    def _copy(name: str) -> Path:
        counter["n"] += 1
        destination = tmp_path / f"{counter['n']}_{name}"
        shutil.copyfile(ASSETS / name, destination)
        return destination

    return _copy


@pytest.fixture
def logo_png() -> Path:
    return ASSETS / "logo.png"


@pytest.fixture
def sample_out(tmp_path: Path) -> Path:
    return tmp_path / "out.xlsx"


def pytest_configure(config: pytest.Config) -> None:
    """Fail fast if the compiled extension was not built for this interpreter."""
    try:
        import ropenpyxl  # noqa: F401
    except ImportError as exc:  # pragma: no cover - developer feedback
        raise pytest.UsageError(
            "ropenpyxl is not importable; build it first with `maturin develop --release` "
            f"or `pip install -e . --no-build-isolation` ({exc})"
        ) from exc
    sys.path.insert(0, str(Path(__file__).resolve().parent))
