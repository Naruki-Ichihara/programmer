"""Conference program builder package.

The public API is implemented in the `core` module and re-exported here.
"""

from conference_program.core import (
    MULTI_VALUE_FIELDS,
    SEMANTIC_FIELDS,
    ColumnMapping,
    Program,
    ScheduleConfig,
    Session,
    Submission,
    Talk,
    generate_time_slots,
    load_submissions_from_dataframe,
    load_submissions_from_excel,
    read_excel,
    read_excel_sheet_names,
)

__version__ = "0.1.0"

__all__ = [
    "MULTI_VALUE_FIELDS",
    "SEMANTIC_FIELDS",
    "ColumnMapping",
    "Program",
    "ScheduleConfig",
    "Session",
    "Submission",
    "Talk",
    "generate_time_slots",
    "load_submissions_from_dataframe",
    "load_submissions_from_excel",
    "read_excel",
    "read_excel_sheet_names",
]
