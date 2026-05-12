"""Text normalization utilities for comparison."""

import re
import unicodedata


def remove_accents(text: str) -> str:
    """Remove diacritical marks from a string (João -> Joao)."""
    normalized = unicodedata.normalize("NFD", text)
    return "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")


def normalize_string(
    value,
    ignore_case: bool = True,
    ignore_accents: bool = True,
    ignore_spaces: bool = True,
):
    """
    Normalize a value to a canonical string for comparison.

    Returns None if the value is considered null/empty.
    """
    if value is None:
        return None

    text = str(value).strip()

    if not text or text.lower() in {"nan", "none", "nat", "null", "<na>"}:
        return None

    if ignore_spaces:
        # Collapse all internal whitespace to a single space
        text = re.sub(r"\s+", " ", text).strip()

    if ignore_case:
        text = text.lower()

    if ignore_accents:
        text = remove_accents(text)

    return text
