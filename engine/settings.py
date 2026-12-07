"""Read supervisory parameters from engine/settings.toml.

Plain-English summary:
    settings.toml holds every number the regulation fixes. This module reads
    that file, checks that every entry has a value, a citation and a known
    status, and hands values to the rest of the engine. It refuses (raises an
    error) whenever code asks for a value that is missing or still marked
    TO_VERIFY, so an unconfirmed number can never slip into a calculation.

Typical use:
    settings = load_settings()                 # strict: fails if anything is TO_VERIFY
    alpha = settings.get("sa_ccr.alpha")

    settings = load_settings(strict=False)     # loads, but each get() still checks
"""

from __future__ import annotations

import tomllib
from dataclasses import dataclass
from pathlib import Path
from typing import Any

SETTINGS_PATH = Path(__file__).with_name("settings.toml")
DEFAULT_RULE_VERSION = "us_final_rule_current"

SOURCED = "SOURCED"
TO_VERIFY = "TO_VERIFY"
NOT_APPLICABLE = "NOT_APPLICABLE"
VALID_STATUSES = {SOURCED, TO_VERIFY, NOT_APPLICABLE}


class SettingsError(Exception):
    """Raised when settings.toml is incomplete, malformed or unverified."""


@dataclass(frozen=True)
class Parameter:
    """One supervisory parameter and where it comes from."""

    key: str
    value: Any
    citation: str
    status: str
    rule_text: str


def _is_empty(value: Any) -> bool:
    return value is None or value == "" or value == []


class Settings:
    """All parameters for one rule version, looked up by dotted key."""

    def __init__(self, rule_version: str, parameters: dict[str, Parameter], meta: dict):
        self.rule_version = rule_version
        self.meta = meta
        self._parameters = parameters

    def keys(self) -> list[str]:
        return sorted(self._parameters)

    def parameter(self, key: str) -> Parameter:
        """Return the full entry (value, citation, status) without checking status."""
        if key not in self._parameters:
            raise SettingsError(
                f"Setting '{key}' is not defined for rule version '{self.rule_version}'."
            )
        return self._parameters[key]

    def get(self, key: str) -> Any:
        """Return a value for use in calculations. Fails loudly if not usable."""
        p = self.parameter(key)
        if p.status == TO_VERIFY:
            raise SettingsError(
                f"Setting '{key}' is marked TO_VERIFY ({p.citation}). "
                "Confirm it from the eCFR before it can be used."
            )
        if p.status == NOT_APPLICABLE:
            raise SettingsError(
                f"Setting '{key}' is NOT_APPLICABLE under {p.citation} and has no value to use."
            )
        if _is_empty(p.value):
            raise SettingsError(f"Setting '{key}' has no value ({p.citation}).")
        return p.value

    def unverified(self) -> list[str]:
        return [k for k, p in sorted(self._parameters.items()) if p.status == TO_VERIFY]

    def require_all_verified(self) -> None:
        missing = self.unverified()
        if missing:
            raise SettingsError(
                f"{len(missing)} setting(s) are marked TO_VERIFY and must be confirmed "
                "from the eCFR before a capital run:\n  " + "\n  ".join(missing)
            )


def _collect(node: dict, prefix: str, out: dict[str, Parameter], errors: list[str]) -> None:
    """Walk the TOML tree. Any table that contains 'value' is one parameter."""
    if "value" in node:
        key = prefix
        citation = node.get("citation", "")
        status = node.get("status", "")
        value = node["value"]
        if not isinstance(citation, str) or not citation.strip():
            errors.append(f"{key}: missing citation")
        if status not in VALID_STATUSES:
            errors.append(f"{key}: status '{status}' is not one of {sorted(VALID_STATUSES)}")
        if status == SOURCED and _is_empty(value):
            errors.append(f"{key}: marked SOURCED but value is empty")
        if status == TO_VERIFY and not _is_empty(value):
            errors.append(f"{key}: marked TO_VERIFY but has a value; TO_VERIFY values must be empty")
        out[key] = Parameter(key, value, citation, status, node.get("rule_text", ""))
        return
    for name, child in node.items():
        if isinstance(child, dict):
            _collect(child, f"{prefix}.{name}" if prefix else name, out, errors)


def load_settings(
    path: Path | str = SETTINGS_PATH,
    rule_version: str = DEFAULT_RULE_VERSION,
    strict: bool = True,
) -> Settings:
    """Read settings.toml for one rule version.

    strict=True (the default) also fails if any parameter is TO_VERIFY.
    strict=False loads anyway; Settings.get() still refuses TO_VERIFY values.
    """
    path = Path(path)
    if not path.exists():
        raise SettingsError(f"Settings file not found: {path}")
    with path.open("rb") as f:
        data = tomllib.load(f)
    if rule_version not in data:
        raise SettingsError(
            f"Rule version '{rule_version}' not found in {path.name}. "
            f"Available: {sorted(data)}"
        )
    root = dict(data[rule_version])
    meta = root.pop("meta", {})
    parameters: dict[str, Parameter] = {}
    errors: list[str] = []
    _collect(root, "", parameters, errors)
    if not parameters:
        errors.append("no parameters found")
    if errors:
        raise SettingsError(
            f"{path.name} [{rule_version}] has {len(errors)} problem(s):\n  " + "\n  ".join(errors)
        )
    settings = Settings(rule_version, parameters, meta)
    if strict:
        settings.require_all_verified()
    return settings
