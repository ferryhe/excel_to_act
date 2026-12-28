"""Load the catalog-cleared lifelib cluster workload and independent references."""

from pathlib import Path
import shutil
import subprocess

from tools.research.issue92 import catalog


REVISION = "7d6bedb9303d727bc4deb33d6c131ed768a46474"
REPOSITORY = "https://github.com/lifelib-dev/lifelib"
CLUSTER = "lifelib/libraries/cluster"
SOURCE = f"{REPOSITORY}/blob/{REVISION}/{CLUSTER}"
SCOPE = "lifelib-cluster-benchmark-v1"
MODEL = "BasicTerm_ME_for_Cluster"
SIZE = 10_000
MONTHS = 240
MODES = ("upstream", "python-1", "python-2", "pyo3-1", "pyo3-2", "cuda")
COLD = 3
WARM = 5
YEARS = tuple(range(20))
PVS = ("pv_premiums", "pv_claims", "pv_expenses", "pv_commissions", "pv_net_cf")
FIELDS = YEARS + PVS
CASES = (("base", 1.0, 1.0), ("lapse50", 1.50, 1.0), ("mort15", 1.0, 1.15))
CHANGED = (("base", 1.0, 1.0), ("lapse35", 1.35, 1.0), ("mort08", 1.0, 1.08))
POINTS, MORTALITY, PREMIUM = (f"{MODEL}/{name}.xlsx" for name in (
    "model_point_table", "mort_table", "premium_table"
))
SNAPSHOTS = tuple(
    tuple(f"{field}_seriatim_10K{suffix}.xlsx" for field in ("cashflows", "pv"))
    for suffix in ("", "_lapse50", "_mort15")
)
ASSETS = {
    "workbook": (POINTS, MORTALITY, PREMIUM, *(name for pair in SNAPSHOTS for name in pair)),
    "reference_code": (
        "generate_model_points_for_cluster.ipynb", f"{MODEL}/__init__.py", f"{MODEL}/_system.json",
        f"{MODEL}/Projection/__init__.py",
    ),
    "external_data": (
        f"{MODEL}/_data/data.pickle", f"{MODEL}/_data/iospecs.pickle",
        f"{MODEL}/Projection/_data/_dynamic_inputs",
    ),
}


def cleared(root, upstream, use):
    root = catalog.catalog_root(str(root))
    rows = catalog.load_rows(root)
    approved = {(row["kind"], row["source"]): row
                for row in catalog.query_rows(root, rows, None, use)}
    public = {(row["kind"], row["sample_id"]) for row in catalog.export(root, rows)["sources"]
              if use in row["permissions"]} if use == "aggregates" else set()
    cluster = upstream.resolve() / CLUSTER
    checked = {}
    for kind, names in ASSETS.items():
        for name in names:
            row = approved.get((kind, f"{SOURCE}/{name}"))
            if (not row or row["revision"] != REVISION or row["review"]["scope"] != SCOPE
                    or (root / row["file"]).resolve() != (cluster / name).resolve()
                    or (use == "aggregates" and (kind, row["sample_id"]) not in public)):
                raise ValueError(f"Missing current {use} clearance for {name}")
            checked[name] = row["sha256"]
    return checked


def stage(root, upstream, destination):
    checked = cleared(root, upstream, "local")
    git = ("git", "-C", str(upstream.resolve()))
    head = subprocess.check_output((*git, "rev-parse", "HEAD"), text=True).strip()
    if head != REVISION:
        raise ValueError("The pinned lifelib checkout is required")
    for name, digest in checked.items():
        tree_path = f"{CLUSTER}/{name}"
        origin = upstream / tree_path
        pinned = subprocess.check_output((*git, "rev-parse", f"{REVISION}:{tree_path}"), text=True)
        current = subprocess.check_output((*git, "hash-object", "--no-filters", str(origin)), text=True)
        if pinned != current:
            raise ValueError(f"File differs from the pinned Git asset: {name}")
        target = destination / name
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(origin, target)
        if catalog.sha256(target) != digest:
            raise ValueError(f"Staged SHA-256 changed: {name}")
    return checked


def sheet(path, header):
    from openpyxl import load_workbook

    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if book.sheetnames != ["Sheet1"]:
            raise ValueError(f"Unexpected worksheet names in {path.name}")
        rows = book["Sheet1"].iter_rows(values_only=True)
        if next(rows, None) != header:
            raise ValueError(f"Unexpected columns in {path.name}")
        yield from rows
    finally:
        book.close()


def checked_ids(ids):
    import numpy as np

    if not np.array_equal(ids, np.arange(1, SIZE + 1)):
        raise ValueError("Missing, duplicate or unordered policy IDs")


def load_inputs(cluster):
    import numpy as np

    points = list(sheet(cluster / POINTS, (
        "policy_id", "age_at_entry", "sex", "policy_term", "policy_count", "sum_assured", "duration_mth"
    )))
    ids, age, sex, term, count, insured, duration = zip(*points)
    checked_ids(ids)
    if set(sex) != {"F", "M"}:
        raise ValueError("Unexpected sex code")
    policies = np.array((ids, age, term, count, insured, duration), dtype=np.float64).T.copy()
    if (not np.isfinite(policies).all() or any(type(value) is not int for value in (*age, *term, *duration))
            or not np.isin(term, (10, 15, 20)).all() or min(age) < 20 or max(age) > 59
            or np.any(policies[:, 3:5] <= 0) or min(duration) < 0
            or np.any(policies[:, 5] > policies[:, 2] * 12)
            or int(np.max(policies[:, 2] * 12 - policies[:, 5])) not in range(228, MONTHS)):
        raise ValueError("Unexpected model point domain or projection horizon")
    mort = list(sheet(cluster / MORTALITY, ("Age", *(str(i) for i in range(6)))))
    if [row[0] for row in mort] != list(range(18, 121)):
        raise ValueError("Unexpected mortality age axis")
    mortality = np.zeros((121, 6))
    mortality[18:] = np.asarray(mort, dtype=np.float64)[:, 1:]
    premiums = list(sheet(cluster / PREMIUM, ("age_at_entry", "policy_term", "premium_rate")))
    keys = [(a, t) for a in range(20, 60) for t in (10, 15, 20)]
    by_key = {}
    recorded_age = None
    for age_at_entry, policy_term, rate in premiums:
        # The first level of the exported MultiIndex is an Excel merged cell.
        if age_at_entry is not None:
            recorded_age = age_at_entry
        by_key[recorded_age, policy_term] = rate
    if len(premiums) != len(keys) or set(by_key) != set(keys):
        raise ValueError("Unexpected premium rate keys")
    rates = np.asarray([by_key[key] for key in keys], dtype=np.float64).reshape(40, 3)
    if (not np.isfinite(mortality).all() or not np.isfinite(rates).all()
            or np.any((mortality < 0) | (mortality > 1)) or np.any(rates < 0)):
        raise ValueError("Invalid rates")
    return policies, mortality, rates


def read_snapshots(cluster):
    import numpy as np

    values = np.empty((len(CASES), SIZE, len(FIELDS)))
    ids = np.empty((len(CASES), SIZE), dtype=np.int64)
    for scenario, names in enumerate(SNAPSHOTS):
        for name, columns, at in zip(names, (YEARS, PVS), (0, len(YEARS)), strict=True):
            table = np.asarray(list(sheet(cluster / name, ("policy_id", *columns))), dtype=np.float64)
            if table.shape != (SIZE, len(columns) + 1) or not np.isfinite(table).all():
                raise ValueError(f"Invalid snapshot shape or numeric values: {name}")
            checked_ids(table[:, 0])
            ids[scenario] = table[:, 0]
            values[scenario, :, at:at + len(columns)] = table[:, 1:]
    return values, ids, CASES, (FIELDS,) * len(CASES)


def external(path):
    path = Path(path).resolve()
    if any((parent / ".git").exists() for parent in (path, *path.parents)):
        raise ValueError("Private benchmark files must be outside Git worktrees")
    return path
