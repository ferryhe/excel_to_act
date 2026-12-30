# Scalar Excel arithmetic shared by source evaluation and standalone runtimes.
from functools import lru_cache
import math
import operator as op
import re


VALUE_KINDS = ("blank", "number", "text", "logical", "error")
NUMBER_ACTIONS = dict(zip(VALUE_KINDS, ("zero", "number", "numeric_text", "logical", "error"), strict=True))
OPERAND_ORDER = (0, 1)
UNARY_RULES = {"+": "identity", "-": "negative", "%": "percent"}
NUMERIC_BINARY = {"+": "add", "-": "subtract", "*": "multiply", "/": "divide", "^": "power"}
ZERO_DIVISOR_ERROR = {"/": "#DIV/0!", "MOD": "#DIV/0!"}
POWER_ZERO_ERROR = ("#DIV/0!", "#NUM!")

_NUMBER_BODY = r"(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]*)(?:\.[0-9]*)?(?:[Ee][+-]?[0-9]+)?"
_AGGREGATE_NUMBER_TEXT = re.compile(rf"[+-]?{_NUMBER_BODY}%?")
_CRITERION_FORMATTED_NUMBER = re.compile(
    rf"(?P<prefix>[+-](?: *\$)?|\$ *(?:[+-])?)? *(?P<number>{_NUMBER_BODY}) *(?P<percent>%?)")
_NUMERIC_PRIMITIVES = dict(add=op.add, subtract=op.sub, multiply=op.mul, divide=op.truediv, power=math.pow)


def _aggregate_text_number(value: str) -> float:
    text = value.strip()
    if not _AGGREGATE_NUMBER_TEXT.fullmatch(text):
        raise ValueError(value)
    number = float(text.removesuffix("%").replace(",", ""))
    if not math.isfinite(number):
        raise ValueError(value)
    return number / 100 if text.endswith("%") else number


@lru_cache(maxsize=2048)
def _criterion_number(text):
    try:
        return _aggregate_text_number(text)
    except ValueError:
        pass
    value = text.strip(" ")
    outer_currency = value.startswith("$") and value[1:].lstrip(" ").startswith("(")
    if outer_currency:
        value = value[1:].lstrip(" ")
    accounting = value.startswith("(") and value.endswith(")")
    if accounting:
        value = value[1:-1].strip(" ")
    match = _CRITERION_FORMATTED_NUMBER.fullmatch(value)
    if not match:
        return None
    prefix, digits, percent = match.groups()
    prefix = prefix or ""
    currency = "$" in prefix
    if (accounting and ("+" in prefix or "-" in prefix) or outer_currency and currency
            or percent and (currency or outer_currency)):
        return None
    try:
        number = _aggregate_text_number(digits + percent)
    except ValueError:
        return None
    return -number if accounting or "-" in prefix else number


def value_kind(value, error_type):
    if type(value) in (float, int):
        return "number"
    if type(value) is bool:
        return "logical"
    if isinstance(value, str):
        return "text"
    if value is None:
        return "blank"
    if isinstance(value, error_type):
        return "error"
    return "unknown"


def operator_number(value, error_type):
    if type(value) is float:
        return value
    action = NUMBER_ACTIONS.get(value_kind(value, error_type))
    if action in ("number", "logical"):
        return float(value)
    if action == "zero":
        return 0.0
    if action == "numeric_text":
        number = _criterion_number(value)
        return error_type("#VALUE!") if number is None else number
    return value if action == "error" else error_type("#VALUE!")


def operand_error(a, b, error_type):
    values = (a, b)
    for index in OPERAND_ORDER:
        if isinstance(values[index], error_type):
            return values[index]
    return None


def numeric_binary(operator, a, b, error_type, *, legacy_number=None):
    try:
        if legacy_number is None:
            x, y = operator_number(a, error_type), operator_number(b, error_type)
            if (error := operand_error(x, y, error_type)) is not None:
                return error
        else:
            x, y = legacy_number(a), legacy_number(b)
        if y == 0 and operator in ZERO_DIVISOR_ERROR:
            return error_type(ZERO_DIVISOR_ERROR[operator])
        primitive = NUMERIC_BINARY.get(operator)
        if primitive is not None:
            if primitive == "power" and x == 0 and y <= 0:
                return error_type(POWER_ZERO_ERROR[y == 0])
            result = _NUMERIC_PRIMITIVES[primitive](x, y)
            return result if math.isfinite(result) or legacy_number is not None else error_type("#NUM!")
    except (OverflowError, ValueError):
        return error_type("#NUM!")
    return error_type("#VALUE!")


def numeric_unary(operator, value, error_type, *, legacy_number=None):
    rule = UNARY_RULES.get(operator)
    if rule == "identity" and legacy_number is None:
        return value
    number = operator_number(value, error_type) if legacy_number is None else legacy_number(value)
    if isinstance(number, error_type) or rule == "identity":
        return number
    if rule == "negative":
        return -number
    if rule == "percent":
        return number / 100
    return error_type("#VALUE!")
