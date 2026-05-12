"""Date and datetime parsing utilities."""

from datetime import datetime
from datetime import time as _time
from typing import Optional

import pandas as pd

# Datetime formats before date-only so more-specific patterns win first
_ALL_FORMATS = [
    "%d/%m/%Y %H:%M:%S",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%dT%H:%M:%S",
    "%m/%d/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M",
    "%Y-%m-%d %H:%M",
    "%Y-%m-%dT%H:%M",
    "%d/%m/%Y",
    "%Y-%m-%d",
    "%m/%d/%Y",
    "%d-%m-%Y",
    "%Y/%m/%d",
    "%d.%m.%Y",
    "%Y.%m.%d",
]

# A date string must contain at least one of these separator characters
_DATE_SEPARATORS = frozenset("/-.:T")

_MIDNIGHT = _time(0, 0, 0)


def try_parse_datetime(value) -> Optional[datetime]:
    """
    Attempt to parse *value* as a datetime.

    Returns a datetime object on success, None if unparseable.
    """
    if value is None:
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()

    # Numeric types are never date strings
    if isinstance(value, (int, float)):
        return None

    s = str(value).strip()
    if not s or s.lower() in {"nan", "none", "nat", "null"}:
        return None

    # Cheap heuristic: real date strings always contain a separator character
    if not any(c in s for c in _DATE_SEPARATORS):
        return None

    for fmt in _ALL_FORMATS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass

    try:
        return pd.to_datetime(s, dayfirst=True).to_pydatetime()
    except Exception:
        pass

    return None


def dates_equal(dt1: datetime, dt2: datetime, time_tolerance_seconds: int = 0) -> bool:
    """
    Compare two datetimes with an optional tolerance window.

    When both carry no time component (midnight), compares date-only.
    """
    if time_tolerance_seconds > 0:
        return abs((dt1 - dt2).total_seconds()) <= time_tolerance_seconds

    if dt1.time() == _MIDNIGHT and dt2.time() == _MIDNIGHT:
        return dt1.date() == dt2.date()

    return dt1 == dt2
