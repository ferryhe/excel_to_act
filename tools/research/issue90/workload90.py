"""The #71 policy sequence with shared read-only rate vectors."""

from pathlib import Path
import sys

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "issue88"))
sys.path.insert(0, str(HERE.parent / "issue71_cpu"))

from design import RATES, SCALARS  # noqa: E402


CHUNK_SIZE = 2_000
SCENARIOS = 4


def chunks(rows):
    for start in range(0, len(rows), CHUNK_SIZE):
        yield rows[start:start + CHUNK_SIZE]


def case_id(index):
    policy, scenario = divmod(index, SCENARIOS)
    return f"p{policy + 1:03d}-s{scenario + 1}"


def make_requests(original, policies):
    # #71 rate vectors depend only on age (five values) and scenario.
    rates = [{name: row["inputs"][name] for name in RATES} for row in original[:20]]
    rows = []
    for policy in range(policies):
        # This is the #71 large-sample scalar rule, extended over the new policy indices.
        age_index = policy % 5
        values = (35 + age_index, 12 + (7 * policy % 109),
                  10_000 + 250 * policy, 1_000 + 13 * policy, 0.018)
        scalars = {name: {"axes": [], "values": value}
                   for name, value in zip(SCALARS, values, strict=True)}
        for scenario in range(SCENARIOS):
            inputs = {**scalars, **rates[age_index * SCENARIOS + scenario]}
            rows.append({"case_id": case_id(len(rows)), "inputs": inputs, "external_data": {}})
    prefix = min(len(original), len(rows))
    if rows[:prefix] != original[:prefix]:
        raise ValueError("Extended request prefix differs from the original #71 sample")
    return rows


def load_requests(prepared, policies):
    from measure88 import request_list

    return make_requests(request_list(prepared, "large"), policies)
