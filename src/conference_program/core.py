"""Core logic for building conference programs (UI-independent).

Defines data models for conference submissions and loaders that convert
raw Excel input into normalized `Submission` objects. Exposed as the
public Python API via the top-level `conference_program` package.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import IO, Any

import pandas as pd

DEFAULT_SEPARATOR_PATTERN: re.Pattern[str] = re.compile(r"[,，;；、/|\n\r\t]+")
"""Regex that matches any common separator for multi-value cells.

Covers half/full-width comma and semicolon, Japanese ideographic comma,
slash, pipe, and newline/tab. Plain spaces are intentionally excluded so
names like '田中 太郎' are preserved.
"""

NAME_AFFILIATION_PATTERN: re.Pattern[str] = re.compile(
    r"^(?P<name>.+?)\s*[（(]\s*(?P<affiliation>.+?)\s*[）)]\s*$"
)
"""Regex for the 'Name(Affiliation)' author-token format (half/full-width)."""

SEMANTIC_FIELDS: tuple[str, ...] = (
    "id",
    "title",
    "authors",
    "affiliations",
    "abstract",
    "keywords",
    "category",
    "presentation_type",
)

MULTI_VALUE_FIELDS: frozenset[str] = frozenset({"authors", "affiliations", "keywords"})


@dataclass
class Submission:
    """A single conference submission in normalized form.

    `extras` carries user-defined custom fields populated via the mapping,
    while `raw` preserves the untransformed source row for reference.
    """

    id: str
    title: str
    authors: list[str] = field(default_factory=list)
    affiliations: list[str] = field(default_factory=list)
    abstract: str = ""
    keywords: list[str] = field(default_factory=list)
    category: str = ""
    presentation_type: str = ""
    extras: dict[str, str] = field(default_factory=dict)
    raw: dict[str, Any] = field(default_factory=dict)


@dataclass
class ColumnMapping:
    """Map semantic fields to source column names in a spreadsheet.

    A value of None means the semantic field is not mapped and will be
    left empty (or auto-generated, for `id`) during loading. `extras`
    holds user-defined custom fields as {custom_name: source_column}.
    """

    id: str | None = None
    title: str | None = None
    authors: str | None = None
    affiliations: str | None = None
    abstract: str | None = None
    keywords: str | None = None
    category: str | None = None
    presentation_type: str | None = None
    authors_separator: str | None = None
    affiliations_separator: str | None = None
    keywords_separator: str | None = None
    authors_include_affiliations: bool = False
    extras: dict[str, str] = field(default_factory=dict)


def read_excel_sheet_names(source: str | Path | IO[bytes]) -> list[str]:
    """Return the sheet names contained in an Excel file."""
    xl = pd.ExcelFile(source)
    return list(xl.sheet_names)


def read_excel(source: str | Path | IO[bytes], sheet_name: str | int = 0) -> pd.DataFrame:
    """Read a single sheet of an Excel file into a DataFrame."""
    return pd.read_excel(source, sheet_name=sheet_name)


def load_submissions_from_excel(
    source: str | Path | IO[bytes],
    mapping: ColumnMapping,
    sheet_name: str | int = 0,
) -> list[Submission]:
    """Read an Excel sheet and return submissions normalized per the mapping."""
    df = read_excel(source, sheet_name=sheet_name)
    return load_submissions_from_dataframe(df, mapping)


def load_submissions_from_dataframe(
    df: pd.DataFrame, mapping: ColumnMapping
) -> list[Submission]:
    """Convert a DataFrame into submissions using the given column mapping."""
    submissions: list[Submission] = []
    for index, row in df.iterrows():
        raw = {col: _cell_to_python(row[col]) for col in df.columns}
        extras = {name: _scalar(row, col) for name, col in mapping.extras.items() if col}
        if mapping.authors_include_affiliations:
            authors, affiliations = _split_authors_with_affiliations(
                _scalar(row, mapping.authors), mapping.authors_separator
            )
        else:
            authors = _multi(row, mapping.authors, mapping.authors_separator)
            affiliations = _multi(row, mapping.affiliations, mapping.affiliations_separator)
        submissions.append(
            Submission(
                id=_scalar(row, mapping.id) or str(int(index) + 1),
                title=_scalar(row, mapping.title),
                authors=authors,
                affiliations=affiliations,
                abstract=_scalar(row, mapping.abstract),
                keywords=_multi(row, mapping.keywords, mapping.keywords_separator),
                category=_scalar(row, mapping.category),
                presentation_type=_scalar(row, mapping.presentation_type),
                extras=extras,
                raw=raw,
            )
        )
    return submissions


def _scalar(row: pd.Series, column: str | None) -> str:
    if column is None or column not in row.index:
        return ""
    value = row[column]
    if pd.isna(value):
        return ""
    return str(value).strip()


def _multi(row: pd.Series, column: str | None, separator: str | None) -> list[str]:
    raw = _scalar(row, column)
    if not raw:
        return []
    return _split_multi(raw, separator)


def _split_multi(raw: str, separator: str | None) -> list[str]:
    parts = raw.split(separator) if separator else DEFAULT_SEPARATOR_PATTERN.split(raw)
    return [part.strip() for part in parts if part.strip()]


def _split_authors_with_affiliations(
    raw: str, separator: str | None
) -> tuple[list[str], list[str]]:
    """Parse 'Name(Affiliation), Name(Affiliation), ...' into names and affiliations.

    Tokens without a parenthesized segment contribute only to the names list.
    Both half-width `()` and full-width `（）` are accepted.
    """
    if not raw:
        return [], []
    names: list[str] = []
    affiliations: list[str] = []
    for token in _split_multi(raw, separator):
        match = NAME_AFFILIATION_PATTERN.match(token)
        if match:
            names.append(match.group("name").strip())
            affiliation = match.group("affiliation").strip()
            if affiliation:
                affiliations.append(affiliation)
        else:
            names.append(token)
    return names, affiliations


def _cell_to_python(value: Any) -> Any:
    if pd.isna(value):
        return None
    return value


@dataclass
class ScheduleConfig:
    """Global timetable configuration: days, per-day rooms, time range, granularity."""

    days: list[date] = field(default_factory=list)
    rooms_by_day: dict[date, list[str]] = field(default_factory=dict)
    start_time: time = time(9, 0)
    end_time: time = time(18, 0)
    slot_minutes: int = 15

    def rooms_for_day(self, day: date) -> list[str]:
        """Return the configured rooms for a specific conference day."""
        return list(self.rooms_by_day.get(day, []))

    @property
    def all_rooms(self) -> list[str]:
        """Return the union of rooms across all days, preserving first-seen order."""
        seen: dict[str, None] = {}
        for d in self.days:
            for r in self.rooms_by_day.get(d, []):
                if r not in seen:
                    seen[r] = None
        return list(seen.keys())


@dataclass
class Talk:
    """A talk placed inside a session with its own absolute time range."""

    id: str
    submission_id: str
    start_time: time
    end_time: time
    title_override: str = ""


@dataclass
class Session:
    """A session block occupying one room for a time range on a given day.

    `talk_minutes` is the default duration used when a new talk is appended;
    existing talks are not resized when this value changes.
    """

    id: str
    day: date
    room: str
    start_time: time
    end_time: time
    title: str = ""
    chair: str = ""
    talk_minutes: int = 15
    auto_allocate: bool = True
    talks: list[Talk] = field(default_factory=list)


@dataclass
class Program:
    """A full conference program: configuration plus scheduled sessions."""

    config: ScheduleConfig
    sessions: list[Session] = field(default_factory=list)


def generate_time_slots(start: time, end: time, slot_minutes: int) -> list[time]:
    """Return evenly-spaced time markers from `start` (inclusive) to `end` (exclusive)."""
    if slot_minutes <= 0:
        raise ValueError("slot_minutes must be positive")
    anchor = date.today()
    cursor = datetime.combine(anchor, start)
    end_dt = datetime.combine(anchor, end)
    step = timedelta(minutes=slot_minutes)
    slots: list[time] = []
    while cursor < end_dt:
        slots.append(cursor.time())
        cursor += step
    return slots
