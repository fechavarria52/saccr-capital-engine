"""Tests for engine/settings.toml and engine/settings.py."""

import pytest

from engine.settings import (
    DEFAULT_RULE_VERSION,
    NOT_APPLICABLE,
    SOURCED,
    TO_VERIFY,
    SettingsError,
    load_settings,
)


@pytest.fixture(scope="module")
def settings():
    # strict=False so these tests can inspect the file even if some values are TO_VERIFY.
    return load_settings(strict=False)


def test_rule_version_key(settings):
    assert settings.rule_version == DEFAULT_RULE_VERSION == "us_final_rule_current"


def test_every_value_has_a_citation(settings):
    missing = [k for k in settings.keys() if not settings.parameter(k).citation.strip()]
    assert missing == []


def test_every_citation_points_to_12_cfr_217(settings):
    bad = [k for k in settings.keys()
           if not settings.parameter(k).citation.startswith(("12 CFR 217.132", "12 CFR 217.34"))]
    assert bad == []


def test_no_value_is_to_verify(settings):
    """Fails until every TO_VERIFY value has been confirmed from the eCFR."""
    assert settings.unverified() == []


def test_strict_load_succeeds():
    """The default (strict) load refuses TO_VERIFY values; it must succeed for a capital run."""
    load_settings()


def test_sourced_values_are_not_empty(settings):
    empty = [k for k in settings.keys()
             if settings.parameter(k).status == SOURCED and settings.parameter(k).value in ("", None, [])]
    assert empty == []


def test_get_refuses_to_verify_and_not_applicable(settings):
    for key in settings.keys():
        status = settings.parameter(key).status
        if status in (TO_VERIFY, NOT_APPLICABLE):
            with pytest.raises(SettingsError):
                settings.get(key)


def test_get_unknown_key_fails_loudly(settings):
    with pytest.raises(SettingsError):
        settings.get("sa_ccr.no_such_parameter")


def test_missing_citation_is_rejected(tmp_path):
    bad = tmp_path / "bad.toml"
    bad.write_text(
        '[us_final_rule_current.sa_ccr.alpha]\nvalue = 1.4\ncitation = ""\nstatus = "SOURCED"\n',
        encoding="utf-8",
    )
    with pytest.raises(SettingsError, match="missing citation"):
        load_settings(bad, strict=False)


def test_to_verify_with_value_is_rejected(tmp_path):
    bad = tmp_path / "bad.toml"
    bad.write_text(
        '[us_final_rule_current.sa_ccr.alpha]\nvalue = 1.4\ncitation = "x"\nstatus = "TO_VERIFY"\n',
        encoding="utf-8",
    )
    with pytest.raises(SettingsError, match="TO_VERIFY values must be empty"):
        load_settings(bad, strict=False)


def test_table_3_is_complete(settings):
    rows = {k.split(".")[2] for k in settings.keys() if k.startswith("sa_ccr.table_3.")}
    assert len(rows) == 14
    for row in rows:
        for col in ("supervisory_factor", "supervisory_correlation", "supervisory_option_volatility"):
            assert f"sa_ccr.table_3.{row}.{col}" in settings.keys()


def test_cem_table_1_is_complete(settings):
    cells = [k for k in settings.keys() if k.startswith("cem.table_1.")]
    assert len(cells) == 7 * 3
