"""Tests for the CalVer version-bump script."""

from __future__ import annotations

from datetime import date
from pathlib import Path

from scripts.bump_version import main, next_version


def test_next_version_rolls_month_with_numeric_comparison() -> None:
    assert next_version(date(2026, 12, 17), "2026.9.8\n") == "2026.12.0"


def test_next_version_bumps_patch_within_month() -> None:
    assert next_version(date(2026, 12, 17), "2026.12.0\n") == "2026.12.1"
    assert next_version(date(2026, 12, 17), "2026.12.9") == "2026.12.10"


def test_main_writes_next_patch(tmp_path: Path) -> None:
    today = date.today()
    version_file = tmp_path / "VERSION"
    version_file.write_text(f"{today.year}.{today.month}.4\n", encoding="utf-8")

    assert main(["--write", "--version-file", str(version_file)]) == 0
    assert version_file.read_text(encoding="utf-8") == f"{today.year}.{today.month}.5\n"
