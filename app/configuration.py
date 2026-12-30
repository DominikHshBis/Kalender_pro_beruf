import json
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from dotenv import load_dotenv


def _required_environment_variable(name: str) -> str:
    try:
        return os.environ[name]
    except KeyError as error:
        raise RuntimeError(f"Required environment variable {name!r} is not set") from error


def _parse_string_value(value: str, name: str) -> str:
    try:
        parsed_value = json.loads(value)
    except json.JSONDecodeError:
        parsed_value = value.strip()

    if not isinstance(parsed_value, str) or not parsed_value:
        raise ValueError(f"{name} must be a non-empty string")

    return parsed_value


def _parse_scopes(value: str) -> list[str]:
    try:
        scopes = json.loads(value)
    except json.JSONDecodeError:
        scopes = value.split(",")

    if isinstance(scopes, str):
        scopes = [scopes]

    if not isinstance(scopes, list) or not all(
        isinstance(scope, str) and scope.strip() for scope in scopes
    ):
        raise ValueError(
            "SCOPES must be a JSON string, JSON list, or comma-separated list"
        )

    return [scope.strip() for scope in scopes]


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
