import json
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from dotenv import load_dotenv


def _required_environment_variable(name: str) -> str:
    try:
        return os.environ[name]
    except KeyError:
        raise RuntimeError(f"Required environment variable {name!r} is not set")


def _parse_json_or_text(value: str) -> Any:
    try:
        return json.loads(value)
    except json.JSONDecodeError:
        return value.strip()


def _parse_string_value(value: str, name: str) -> str:
    parsed_value = _parse_json_or_text(value)
    parsed_value_is_valid = isinstance(parsed_value, str) and bool(parsed_value)
    if not parsed_value_is_valid:
        raise ValueError(f"{name} must be a non-empty string")

    return parsed_value


def _parse_scopes_value(value: str) -> Any:
    try:
        return json.loads(value)
    except json.JSONDecodeError:
        return value.split(",")


def _normalize_scopes(scopes: Any) -> list[Any]:
    scopes_is_string = isinstance(scopes, str)
    if scopes_is_string:
        return [scopes]

    return _get_scope_list(scopes)


def _get_scope_list(scopes: Any) -> list[Any]:
    scopes_is_list = isinstance(scopes, list)
    if scopes_is_list:
        return scopes

    return []


def _scope_is_valid(scope: Any) -> bool:
    return isinstance(scope, str) and bool(scope.strip())


def _scopes_are_valid(scopes: list[Any]) -> bool:
    scope_validity_results: list[bool] = []
    for scope in scopes:
        scope_validity_results.append(_scope_is_valid(scope))

    return False not in scope_validity_results


def _validate_scopes(scopes: list[Any]) -> None:
    scopes_are_valid = _scopes_are_valid(scopes)
    if not scopes_are_valid:
        raise ValueError(
            "SCOPES must be a JSON string, JSON list, or comma-separated list"
        )


def _parse_scopes(value: str) -> list[str]:
    scopes = _normalize_scopes(_parse_scopes_value(value))
    _validate_scopes(scopes)

    parsed_scopes: list[str] = []
    for scope in scopes:
        parsed_scopes.append(scope.strip())

    return parsed_scopes


@dataclass(frozen=True)
class AppConfig:
    calendar_id: str
    scopes: list[str]
    calendar_credentials: dict[str, Any] = field(repr=False)
    fastbill_credentials: dict[str, str] = field(repr=False)
    invoice_template_path: str
    homeoffice_template_path: str
    output_dir: Path
    tags: list[str]

    @classmethod
    def from_environment(cls) -> "AppConfig":
        load_dotenv()

        with open(_required_environment_variable("CONFIG_PATH")) as config_file:
            calendar_config = json.load(config_file)

        return cls(
            calendar_id=_parse_string_value(
                _required_environment_variable("CALENDAR_ID"), "CALENDAR_ID"
            ),
            scopes=_parse_scopes(_required_environment_variable("SCOPES")),
            calendar_credentials=json.loads(
                _required_environment_variable("CREDENTIALS")
            ),
            fastbill_credentials=json.loads(
                _required_environment_variable("FAST_BILL_CREDENTIALS")
            ),
            invoice_template_path=_required_environment_variable("EXCEL_LOAD_PATH"),
            homeoffice_template_path=_required_environment_variable(
                "EXCEL_LOAD_PATH_HO"
            ),
            output_dir=Path(os.getenv("OUTPUT_DIR", "output")),
            tags=calendar_config["tags"],
        )
