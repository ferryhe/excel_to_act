"""Public Step 3 definition. IDs are shared by inputs, formulas and result bindings."""

from typing import Annotated, Any, Literal

from pydantic import BaseModel, ConfigDict, Field, FiniteFloat, model_validator


class Record(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)


class Value(Record):
    name: str
    kind: str
    shape: list[int]
    axes: list[dict[str, Any]]
    unit: str | None
    sources: list[str]
    value_type: str | None


class Input(Record):
    module: str
    boundary_id: str
    binding: Literal["fixed_source", "request", "direct_external", "unclassified"]
    value: Value
    required: bool | None
    allow_blank: bool | None
    default_policy: dict[str, Any] | None
    allowed_range: dict[str, Any] | None
    external_policy: dict[str, Any] | None
    variation_axes: dict[str, str]


class Constant(Record):
    op: Literal["literal"]
    value: str | FiniteFloat | bool | None


class Symbol(Record):
    op: Literal["name", "error", "unsupported"]
    value: str = Field(min_length=1)


class ArrayConstant(Record):
    op: Literal["array"]
    rows: list[list[Constant | Symbol]] = Field(min_length=1)

    @model_validator(mode="after")
    def check_rows(self) -> "ArrayConstant":
        width = len(self.rows[0])
        if not width or any(len(row) != width for row in self.rows):
            raise ValueError("array constants require equally sized nonempty rows")
        if any((isinstance(item, Symbol) and item.op != "error") or item.value is None
               for row in self.rows for item in row):
            raise ValueError("array constants require scalar literals")
        return self


class Previous(Record):
    op: Literal["previous"]
    sheet: str = Field(min_length=1)
    column: str = Field(pattern="^[A-Z]{1,3}$")
    column_relative: bool | None = None


class Cell(Record):
    op: Literal["cell"]
    sheet: str = Field(min_length=1)
    column: str = Field(pattern="^[A-Z]{1,3}$")
    column_relative: bool | None = None
    row: int
    relative: bool


class Columns(Record):
    op: Literal["columns"]
    sheet: str = Field(min_length=1)
    first: str = Field(pattern="^[A-Z]{1,3}$")
    last: str = Field(pattern="^[A-Z]{1,3}$")
    first_relative: bool | None = None
    last_relative: bool | None = None


UNARY = {"positive": "+", "negative": "-", "percent": "%"}
BINARY = {"add": "+", "subtract": "-", "multiply": "*", "divide": "/", "power": "^",
          "concat": "&", "eq": "=", "ne": "<>", "lt": "<", "le": "<=", "gt": ">", "ge": ">="}
TEXT_ARITY = {
    "exact": (2, 2), "len": (1, 1), "lenb": (1, 1), "search": (2, 3), "searchb": (2, 3),
    "find": (2, 3), "findb": (2, 3), "upper": (1, 1), "lower": (1, 1),
}
ARITY = {
    "if": (2, 3), "iferror": (2, 2), "ifna": (2, 2), "and": (1, 255), "or": (1, 255),
    "min": (1, 255), "max": (1, 255), "sum": (1, 255), "sumproduct": (1, 255), "average": (1, 255),
    "row": (0, 1), "small": (2, 2), "large": (2, 2), "sumif": (2, 3),
    "irr": (1, 2), "xirr": (2, 3), "round": (2, 2),
    "rows": (1, 1), "count": (1, 255), "countif": (2, 2), "countifs": (2, 254), "sumifs": (3, 255), "averageifs": (3, 255),
    "isnumber": (1, 1), "index": (2, 3), "mod": (2, 2),
    "year": (1, 1), "day": (1, 1), "date": (3, 3),
    **TEXT_ARITY,
    "match": (2, 3), "lookup": (3, 4), "transpose": (1, 1), "offset": (3, 5),
    "indirect": (1, 1), "discount": (3, 3), "range": (2, 2), "area": (2, 2), "pv": (3, 3),
}


class Apply(Record):
    op: Literal[
        "positive", "negative", "percent", "add", "subtract", "multiply", "divide", "power", "power_chain",
        "concat", "eq", "ne", "lt", "le", "gt", "ge", "area", "range", "discount",
        "if", "iferror", "ifna", "and", "or", "min", "max", "sum", "sumproduct",
        "average", "row", "small", "large", "sumif", "irr", "xirr", "round",
        "rows", "count", "countif", "countifs", "sumifs", "averageifs",
        "isnumber", "index", "mod", "match", "lookup", "transpose", "offset", "indirect", "pv",
        "year", "day", "date", "exact", "len", "lenb", "search", "searchb", "find", "findb",
        "upper", "lower",
    ]
    args: list["Operation"]

    @model_validator(mode="after")
    def check_arguments(self) -> "Apply":
        width = 1 if self.op in UNARY else 2
        low, high = ARITY.get(self.op, (width, width))
        if not low <= len(self.args) <= high:
            raise ValueError(f"invalid {self.op} argument count")
        if (self.op == "countifs" and len(self.args) % 2
                or self.op in {"sumifs", "averageifs"} and not len(self.args) % 2):
            raise ValueError(f"invalid {self.op} criterion pairs")
        if self.op == "area" and not all(isinstance(x, Cell) for x in self.args):
            raise ValueError("area requires two cell endpoints")
        return self


Operation = Annotated[
    Constant | Symbol | ArrayConstant | Cell | Previous | Columns | Apply, Field(discriminator="op"),
]


class Formula(Record):
    family_id: str
    origin: str
    fill: str
    expression: str = Field(min_length=2, pattern="^=")
    program: Operation
    shared_origin: str | None = None


class Argument(Record):
    ref: str
    offsets: list[int]


class Calculation(Record):
    module: str
    coverage: str | None
    inputs: list[Argument]
    business_formula: str | None
    formulas: list[Formula]
    output: Value
    time_origin: int | None
    index_axis: str | None
    initial_condition: Any
    error_policy: str
    execution: str
    variation_axes: dict[str, str]
    review: list[str]


class Result(Record):
    refs: list[str]
    selector: str
    result_order: int
    shape: list[int]
    axes: list[dict[str, Any]]
    value_type: str | None
    unit: str | None
    start_cells: list[str]


class ModelOntology(Record):
    schema_version: Literal["step3.ontology.v2"]
    operator_semantics_version: int | None = None
    source_sha256: str = Field(pattern="^[0-9a-f]{64}$")
    semantic_plan_sha256: str = Field(pattern="^[0-9a-f]{64}$")
    formula_language: Literal["act.operators.v1"]
    scope: str
    request_hashes: dict[str, str]
    dependency_basis: Literal["static", "observed_union"]
    case_ids: list[str]
    inputs: dict[str, Input]
    calculations: dict[str, Calculation]
    outputs: dict[str, Result]
    review: list[str]

    @model_validator(mode="after")
    def check_links(self) -> "ModelOntology":
        if self.inputs.keys() & self.calculations.keys():
            raise ValueError("input and calculation IDs overlap")
        if set(self.case_ids) != self.request_hashes.keys() or len(set(self.case_ids)) != len(self.case_ids):
            raise ValueError("case IDs and bound requests differ")
        known = self.inputs.keys() | self.calculations.keys()
        for name, calc in self.calculations.items():
            if not calc.formulas and not calc.review:
                raise ValueError(f"{name} needs a formula or explicit review")
            for arg in calc.inputs:
                if arg.ref not in known:
                    raise ValueError(f"unknown input {arg.ref} of {name}")
        for name, result in self.outputs.items():
            if (not result.refs and f"Unmapped output {name}" not in self.review) or set(result.refs) - known:
                raise ValueError(f"unbound output {name}")
        return self
