"""Paper 4. Synthetic stopping rules, exact cash flows and an event-list reference.

No project files, timing measurements, native Excel, Rust or GPU dependencies.
Each period is one-based. A valid numeric row has two IDs, 20 year totals and 5 PVs.
Errors are diagnostics, never numeric rows. All monetary inputs are whole currency units.
"""

from dataclasses import dataclass, replace
from fractions import Fraction
from itertools import product

T = 240


@dataclass(frozen=True)
class Case:
    policy: int
    scenario: int
    maturity: int
    lag: int | None = None  # None means no additional claim, zero means immediate.
    fees: int = 0
    check: bool | None = None  # Optional divide-by-zero test at maturity + 2.
    opaque: bool = False  # The evaluator knows a rule the horizon analysis cannot bound.


CASES = (
    Case(1, 0, 12, lag=0),
    Case(1, 1, 12, lag=2),
    Case(2, 0, 11, fees=3),
    Case(3, 0, 12, check=True),
    Case(3, 1, 12, check=False),
    Case(4, 0, 5, opaque=True),
    Case(5, 0, 240),
    Case(6, 0, 0),
    Case(7, 0, 13, lag=1, fees=3),
)


def require(condition, details):
    if not condition:
        raise AssertionError(details)


def validate(c):
    """Reject unsupported tails rather than clipping a liability to month 240."""
    m = c.maturity
    if any(type(v) is not int or v < 0 for v in (m, c.fees, c.lag if c.lag is not None else 0)):
        raise ValueError("invalid month")
    if (c.check is not None and type(c.check) is not bool) or type(c.opaque) is not bool:
        raise ValueError("invalid guard")
    if m == 0 and (c.lag is not None or c.fees or c.check is not None or c.opaque):
        raise ValueError("expired-at-entry rows must have no outstanding events")
    if m + max(c.lag or 0, c.fees, 2 if c.check is not None else 0) > T:
        raise ValueError("outside the contract: extend the projection or define a terminal value")


def horizon(c):
    """Upper bound on the last necessary month in this particular model."""
    validate(c)
    if c.opaque:
        return T
    return c.maturity + max(c.lag or 0, c.fees, 2 if c.check else 0)


def project(c, last, states=None):
    """Monthly model. Return the observation and the number of visited months."""
    validate(c)
    require(0 <= last <= T, last)
    annual = [0] * 20
    pv = [Fraction(0) for _ in range(4)]
    discount = Fraction(1)
    active = c.maturity > 0
    due = None
    for t in range(1, last + 1):
        premium = 10 if active else 0
        commission = 3 if t == 1 and active else 0
        benefits = 0
        if active and t == c.maturity:
            benefits = 70
            active = False
            if c.lag is not None:
                due = t + c.lag
        if t == due:
            benefits += 40
            due = None
        expense = 2 if c.maturity < t <= c.maturity + c.fees else 0
        if c.opaque and t == 17:
            expense += 5
        if states is not None:
            states.append((active, due))
        if c.check and t == c.maturity + 2:
            # Model the selected error arm of IF explicitly, without Python division.
            return (c.policy, c.scenario, "#DIV/0!", t), t
        annual[(t - 1) // 12] += premium - benefits - expense - commission
        discount *= Fraction(100, 101)
        for j, value in enumerate((premium, benefits, expense, commission)):
            if value:
                pv[j] += discount * value
    net = pv[0] - pv[1] - pv[2] - pv[3]
    return (c.policy, c.scenario, *annual, *pv, net), last


def reference(c):
    """Independent event schedule: no monthly state update, stopping rule or PV recurrence."""
    if c.check is True:
        return c.policy, c.scenario, "#DIV/0!", c.maturity + 2
    m = c.maturity
    events = [(t, 0, 10) for t in range(1, m + 1)]
    if m:
        events.extend([(1, 3, 3), (m, 1, 70)])
    if c.lag is not None:
        events.append((m + c.lag, 1, 40))
    for k in range(c.fees):
        events.append((m + k + 1, 2, 2))
    if c.opaque:
        events.append((17, 2, 5))
    years = [0] * 20
    pv = [Fraction(0) for _ in range(4)]
    net = Fraction(0)
    for t, j, value in events:
        v = Fraction(value * 100**t, 101**t)
        years[(t - 1) // 12] += value if j == 0 else -value
        pv[j] += v
        net += v if j == 0 else -v
    return c.policy, c.scenario, *years, *pv, net


def compare(cases, stops, expected):
    runs = [project(c, h) for c, h in zip(cases, stops, strict=True)]
    failed = [i for i, ((row, _), ref) in enumerate(zip(runs, expected, strict=True))
              if row != ref]
    return failed, sum(t for _, t in runs)


def check_states(c):
    """Check coverage and pending claims after each month's events, before the error test."""
    observed = []
    row, visits = project(c, horizon(c), observed)
    require(len(observed) == visits, "missing state")
    if len(row) == 27:
        # The stopping rule promises that both states remain empty in a skipped suffix.
        observed.extend([(False, None)] * (T - visits))
    else:
        require(visits == row[-1], "wrong error month")
    for t, (active, due) in enumerate(observed, 1):
        pending = c.lag is not None and c.maturity <= t < c.maturity + c.lag
        expected_due = c.maturity + c.lag if pending else None
        require((active, due) == (t < c.maturity, expected_due), (c, t, active, due))


def examples():
    expected = [reference(c) for c in CASES]
    labels = "ABCDEFGHI"
    first, longest = {}, {}
    for c, row in zip(CASES, expected, strict=True):
        check_states(c)
        first.setdefault(c.policy, horizon(c))
        longest[c.policy] = max(longest.get(c.policy, 0), horizon(c))
        require(len(row) in (4, 27), row)
    policies = (
        ("full", [T] * len(CASES), ""),
        ("before_maturity", [max(0, c.maturity - 1) for c in CASES], "ABCDEFGI"),
        ("through_maturity", [c.maturity for c in CASES], "BCDFI"),
        ("first_scenario", [first[c.policy] for c in CASES], "B"),
        ("policy_max", [longest[c.policy] for c in CASES], ""),
        ("per_path", [horizon(c) for c in CASES], ""),
    )
    for name, stops, wrong in policies:
        failures, visits = compare(CASES, stops, expected)
        failed = "".join(labels[i] for i in failures)
        require(failed == wrong, (name, failed))
        print(name, "visits", visits, "failed", failed or "none")
    for label, c, row in zip(labels, CASES, expected, strict=True):
        print(label, "H", horizon(c), "year1,year2 or error", row[2:4], "net PV",
              round(float(row[-1]), 6) if len(row) == 27 else "n/a")

    # Reorder complete paths, including duplicate requests. Use the original position as key.
    requests = [*reversed(CASES), CASES[1], CASES[0]]
    restored = [None] * len(requests)
    for i in sorted(range(len(requests)), key=lambda i: horizon(requests[i])):
        restored[i] = project(requests[i], horizon(requests[i]))[0]
    require(restored == [reference(c) for c in requests], "request order")
    changed = replace(CASES[0], lag=2)
    require(project(changed, horizon(CASES[0]))[0] != reference(changed), "stale bound missed")
    for c in (CASES[0], changed, CASES[0]):
        require(project(c, horizon(c))[0] == reference(c), "change / restore")
    print("order / duplicates", len(requests), "passed; stale bound caught; change / restore passed")


def grid():
    """Full Cartesian product of a small boundary challenge, not a population sample."""
    cases, rejected = [], 0
    for m, lag, fees, check in product((1, 11, 12, 13, 237, 238, 239, 240),
                                       (None, 0, 1, 2), (0, 1, 3), (None, False, True)):
        c = Case(1, 0, m, lag, fees, check)
        try:
            validate(c)
        except ValueError:
            rejected += 1
        else:
            cases.append(c)
    expected = [reference(c) for c in cases]
    require((len(cases), rejected) == (212, 76), "unexpected grid coverage")
    for c in cases:
        check_states(c)
    print("grid: admitted / rejected / expected errors", len(cases), rejected,
          sum(len(row) == 4 for row in expected))
    counts = {"full": (39888, 0, 0), "through_maturity": (17490, 184, 68),
              "per_path": (17846, 0, 0)}
    for name, stops in (("full", [T] * len(cases)), ("through_maturity", [c.maturity for c in cases]),
                        ("per_path", [horizon(c) for c in cases])):
        failed, visits = compare(cases, stops, expected)
        missed_errors = sum(len(expected[i]) == 4 for i in failed)
        print(name, "visits", visits, "failed", len(failed), "missed errors", missed_errors)
        require((visits, len(failed), missed_errors) == counts[name], (name, failed))


if __name__ == "__main__":
    examples()
    grid()
