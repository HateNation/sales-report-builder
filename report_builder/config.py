"""Load and validate the TOML settings file."""

import tomllib
from dataclasses import dataclass
from pathlib import Path

from .models import ReportError

FIELDS = ("order_id", "date", "product", "category", "quantity", "unit_price")


@dataclass(frozen=True, slots=True)
class Config:
    title: str
    currency: str
    top_products: int
    fallback_encoding: str
    date_formats: tuple[str, ...]
    columns: dict[str, str]
    """Normalised header text -> our field name."""


def normalise_header(text: object) -> str:
    return " ".join(str(text).replace("_", " ").split()).casefold()


def load_config(path: Path) -> Config:
    try:
        data = tomllib.loads(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError as exc:
        raise ReportError(f"Settings file not found: {path}") from exc
    except (tomllib.TOMLDecodeError, UnicodeDecodeError) as exc:
        raise ReportError(f"Settings file {path} is not valid TOML: {exc}") from exc

    try:
        for name in FIELDS:
            if not isinstance(data["columns"][name], list):
                raise TypeError(f'"{name}" must be a list, like ["{name}"]')
        columns = {
            normalise_header(alias): name for name in FIELDS for alias in data["columns"][name]
        }
        config = Config(
            title=str(data["report"]["title"]),
            currency=str(data["report"]["currency"]),
            top_products=int(data["report"]["top_products"]),
            fallback_encoding=str(data["input"]["fallback_encoding"]),
            date_formats=tuple(data["input"]["date_formats"]),
            columns=columns,
        )
    except KeyError as exc:
        raise ReportError(f"Settings file {path} is missing {exc}") from exc
    except (TypeError, ValueError) as exc:
        raise ReportError(f"Settings file {path} has a wrong value: {exc}") from exc
    if config.top_products < 1:
        raise ReportError("top_products must be 1 or more")
    return config
