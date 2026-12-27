"""Frozen synthetic inputs and worksheet coordinates for Issue #71."""

import hashlib
import json


VERSION = "issue71.term-life.cpu.v1"
PERIODS = 120
FIRST_ROW = 12
LAST_ROW = FIRST_ROW + PERIODS - 1
TOLERANCE = 1e-12
WORKERS = 4
WARM_CALLS = 5
SAMPLE_SECONDS = 0.010
THRESHOLDS = {"warm_ratio_max": 0.80, "cold_ratio_max": 1.10, "peak_ratio_max": 1.10}
PRESET_REQUESTS = {
    "small": "f36067dafbcfddb359f40844680bd9267798f85dcdf7001aaeacd3a7693d1266",
    "large": "a0928aea70c4ec7ec492ec886b2a95d81c4e77b3b820b576f977b660f18ffd0e",
}

SCALARS = {"age": "Main!B2", "term": "Main!B5", "face": "Main!B6",
           "initial": "Main!B7", "premium_rate": "Main!B8"}
RATES = {"mortality_rate": "A", "lapse_rate": "B", "discount_rate": "C"}
VECTORS = {name: f"Scenario!{column}2:{column}{PERIODS + 1}" for name, column in RATES.items()}
RAW = {**SCALARS, "period": f"Main!A{FIRST_ROW}:A{LAST_ROW}", **VECTORS}
TARGETS = {"premium_per_policy": "Main!B9", "total_premiums": "Main!P2",
           "total_claims": "Main!P3", "total_net_cashflow": "Main!P4",
           "final_in_force": "Main!P5", "total_pv": "Main!P6"}
# Within a period, evaluate opening snapshot, death, lapse, maturity and closing in this order.
PROJECTION = {"age_attained": "B", "mortality": "C", "opening": "D", "deaths": "E",
              "lapses": "K", "maturities": "G", "closing": "F", "premiums": "H",
              "claims": "I", "net_cashflow": "J", "present_value": "L", "phase": "M",
              "opening_arm": "N"}
OUTPUT = {**TARGETS, **{name: f"Main!{col}{FIRST_ROW}:{col}{LAST_ROW}"
                       for name, col in PROJECTION.items()}}
AXES = [{"axis_id": "period", "keys": list(range(1, PERIODS + 1))}]


def canonical(value):
    return json.dumps(value, allow_nan=False, sort_keys=True, separators=(",", ":")).encode()


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


BRANCH_SITE = "opening_arm:1:if"


def projection_formulas(row):
    prior = "0" if row == FIRST_ROW else f"F{row - 1}"
    clock = f"A{row}"
    active, maturity = f"({clock}<=$B$5)", f"({clock}=$B$5)"
    rate_row = row - FIRST_ROW + 2
    return {
        "age_attained": f"=$B$2+{clock}-1",
        "mortality": f"=Scenario!A{rate_row}*{active}",
        "opening": f"=($B$7*({clock}=1)+{prior}*({clock}<>1))*{active}",
        "deaths": f"=D{row}*C{row}",
        "lapses": f"=(D{row}-E{row})*Scenario!B{rate_row}",
        "maturities": f"=(D{row}-E{row}-K{row})*{maturity}",
        "closing": f"=D{row}-E{row}-K{row}-G{row}",
        "premiums": f"=D{row}*$B$9",
        "claims": f"=E{row}*$B$6",
        "net_cashflow": f"=H{row}-I{row}",
        "present_value": f"=J{row}/(1+Scenario!C{rate_row})^{clock}",
        "phase": f"={active}+{maturity}",
        "opening_arm": f"=IF({clock}=1,1,2)",
    }


def matrix(sample, mortality_curve):
    if sample == "small":
        policy_count, scenario_count = 2, 2
    elif sample == "large":
        policy_count, scenario_count = 100, 4
    else:
        raise ValueError(f"Unknown sample {sample}")
    rows = []
    for policy in range(policy_count):
        age = 35 + policy % 5
        term = (2, 4)[policy] if sample == "small" else 12 + (7 * policy % 109)
        scalars = (age, term, 10_000 + 250 * policy, 1_000 + 13 * policy, 0.018)
        for scenario in range(scenario_count):
            rate_vectors = (
                [round(mortality_curve[min(age - 35 + t, 4)][scenario % 2]
                       * (1 + 0.1 * scenario), 8) for t in range(PERIODS)],
                [round(0.005 + 0.001 * scenario + 0.0001 * (t % 12), 8)
                 for t in range(PERIODS)],
                [round(0.01 + 0.002 * scenario + 0.0001 * (t % 12), 8)
                 for t in range(PERIODS)],
            )
            inputs = {name: {"axes": [], "values": value}
                      for name, value in zip(SCALARS, scalars, strict=True)}
            inputs.update({name: {"axes": AXES, "values": values}
                           for name, values in zip(RATES, rate_vectors, strict=True)})
            rows.append({"case_id": f"p{policy + 1:03d}-s{scenario + 1}", "inputs": inputs,
                         "external_data": {}})
    return rows


def native_request(request):
    values = request["inputs"]
    return {
        "case_id": request["case_id"],
        "inputs": {address: values[name]["values"] for name, address in SCALARS.items()},
        "rates": {f"Scenario!{col}{index + 2}": rate for name, col in RATES.items()
                  for index, rate in enumerate(values[name]["values"])},
        "targets": TARGETS,
    }
