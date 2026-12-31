"""Formula and filename safety.

Only whitelisted spreadsheet functions may appear in a formula, dangerous
injection tokens are rejected outright, and plain text that merely *looks*
like a formula is escaped so Excel treats it as text.
"""
import re
import unicodedata

BLOCKED_TOKENS = (
    "WEBSERVICE", "HYPERLINK", "IMPORTXML", "IMPORTDATA", "IMPORTHTML",
    "IMPORTRANGE", "IMPORTFEED", "CMD|", "DDE", "RTD", "CALL(", "REGISTER",
    "INDIRECT", "OFFSET", "http://", "https://", "\\\\",
)

ALLOWED_FUNCTIONS = {
    "SUM", "AVERAGE", "COUNT", "COUNTA", "COUNTIF", "COUNTIFS", "SUMIF",
    "SUMIFS", "IF", "IFERROR", "ROUND", "MIN", "MAX", "ABS", "TODAY",
    "NOW", "YEAR", "MONTH", "DAY", "DATEDIF", "LEN", "TRIM", "UPPER",
    "LOWER", "CONCAT", "TEXT", "AND", "OR", "NOT", "ISBLANK", "ISNUMBER",
    "VLOOKUP", "XLOOKUP", "INDEX", "MATCH", "IFNA",
}

_FUNC_RE = re.compile(r"([A-Za-z_][A-Za-z0-9_.]*)\s*\(")


class FormulaRejected(ValueError):
    pass


def validate_formula(formula: str) -> str:
    """Return the formula unchanged if safe, else raise FormulaRejected."""
    if not formula.startswith("="):
        raise FormulaRejected("formula must start with =")
    if len(formula) > 500:
        raise FormulaRejected("formula too long")
    upper = formula.upper()
    for token in BLOCKED_TOKENS:
        if token.upper() in upper:
            raise FormulaRejected(f"blocked token in formula: {token}")
    if formula.count("(") != formula.count(")"):
        raise FormulaRejected("unbalanced parentheses in formula")
    for fn in _FUNC_RE.findall(formula):
        if fn.upper() not in ALLOWED_FUNCTIONS:
            raise FormulaRejected(f"function not allowed: {fn}")
    return formula


def sanitize_cell_text(text: str) -> str:
    """Escape text that Excel would interpret as a formula/command."""
    stripped = text.lstrip()
    if stripped[:1] in ("+", "-", "@", "|", "%", "\t", "\r"):
        return "'" + text
    return text


def safe_filename(title: str, extension: str = "xlsx") -> str:
    """Server-generated filename; user input never becomes a path."""
    normalized = unicodedata.normalize("NFKC", title)
    cleaned = re.sub(r"[^\w\u0600-\u06FF-]+", "-", normalized, flags=re.UNICODE)
    cleaned = re.sub(r"-{2,}", "-", cleaned).strip("-._")[:60] or "workbook"
    return f"{cleaned}.{extension}"
