"""Build the public reservoir case and generate synthetic confirmation replay records."""

import argparse
from pathlib import Path

from tools.research.issue153.protocol import file_sha, write_rows
from tools.research.issue165.replay import compile_bundle
from tools.research.issue177.fixtures import ARGS, COLUMNS, TARGETS, fixture, reference, requests
from tools.research.issue165.generate import generate
from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
from tools.research.issue179.pairs import fingerprint, freeze, output_proof


def reservoir(root, rustc):
    root.mkdir()
    folder = root / "C"
    folder.mkdir()
    source = folder / "reservoir.xlsx"
    declaration = fixture(source)
    generate(
        source,
        root / "native",
        *ARGS,
        evidence=prepare_selector_evidence(source, *ARGS, declaration),
        period_segments=True,
    )
    compile_bundle(root / "native", root / "selector.exe", rustc)
    selectors = requests()
    ordered, independent = folder / "requests.jsonl", folder / "reference.jsonl"
    write_rows(ordered, selectors)
    write_rows(independent, (reference(selector) for selector in selectors))
    contract = {
        "kind": "selector",
        "targets": TARGETS,
        "columns": COLUMNS,
        "id_columns": 2,
        "tolerance": 1e-6,
    }
    write_rows(
        root / "manifest.json",
        (
            {
                "C": {
                    "source": {"path": source.name, "sha256": file_sha(source)},
                    "requests": {
                        "path": ordered.name,
                        "sha256": file_sha(ordered),
                        "rows": len(selectors),
                    },
                    "reference": {
                        "path": independent.name,
                        "sha256": file_sha(independent),
                        "rows": len(selectors),
                    },
                    "contract": contract,
                }
            },
        ),
    )


def synthetic(root):
    """The same JSON contract as live measurement. All identities and durations are invented."""
    root.mkdir()
    specs = {
        side: {key: fingerprint([side, key]) for key in ("binary", "build", "plan")}
        for side in ("cpu", "candidate")
    }
    specs["cpu"].update(mode="cpu", variant="full")
    specs["candidate"].update(mode="require-device", variant="reuse-segmented", combined=True)
    spec = {
        "purpose": "confirmation",
        "pairs": 30,
        "seed": 179,
        "replacement_budget": 2,
        "batches": 1,
        "machine_limit_seconds": 10,
        "cache_state": "warm",
        "synthetic": True,
        "arms": specs,
        "contract": fingerprint("synthetic ordered rows"),
        "profiles": {
            domain: {
                **{key: fingerprint([domain, key]) for key in ("id", "requests", "reference")},
                "rows": 2,
                "identifier_columns": 2,
                "amount_columns": 25,
                "tolerance": 1e-6,
            }
            for domain in ("development", "confirmation", "scoring")
        },
        "environment": {"host": "synthetic", "system": "synthetic", "filesystem": "synthetic"},
        "limits": {"cpu_ids": [0], "memory_bytes": 100, "temp_bytes": 100},
        "disturbances": {"max_background_cpu_pct": 30, "min_available_bytes": 100},
        "selection": {
            "screen": fingerprint("synthetic screen"),
            "candidate": fingerprint(specs["candidate"]),
            "fastest_cpu": fingerprint(specs["cpu"]),
            "objective": "typical_session",
        },
    }
    registration = freeze(spec)
    context = fingerprint(
        {
            "profile": spec["profiles"]["confirmation"],
            "environment": spec["environment"],
            "limits": spec["limits"],
            "contract": spec["contract"],
        }
    )
    schedule = [*[(slot, None) for slot in range(1, 31)], (1, 1), (2, 2)]
    pairs = []
    for ordinal, (slot, replaces) in enumerate(schedule, 1):
        order = registration["orders"][ordinal - 1]
        sessions = []
        for index, side in enumerate(order):
            arm = specs[side]
            start = (ordinal * 2 + index) * 1000
            elapsed = 100 if side == "cpu" else 80
            busy = ordinal == 2 or ordinal == 1 and side == "candidate"
            probe = {
                "background_cpu_pct": 50 if busy else 10,
                "available_bytes": 1000,
                "background_cpu_ids": spec["limits"]["cpu_ids"],
            }
            binding = fingerprint(arm)
            file_proof = {
                "bytes": 40,
                "rows": 2,
                "shards": [{"rows": 2, "sha256": fingerprint(side)}],
            }
            digest = fingerprint(file_proof)
            checks = [
                {
                    **file_proof,
                    "method": "independent_full" if ordinal == 1 else "verified_shard_digest",
                    "digest": digest,
                    "canonical_sha256": digest,
                    "checked": 50,
                    "identifiers_checked": 4,
                    "maximum_absolute_error": 0.0,
                }
            ]
            sessions.append(
                {
                    "arm": side,
                    "session_id": f"synthetic-{ordinal}-{side}",
                    "start_ns": start,
                    "end_ns": start + elapsed,
                    "wall_ns": elapsed,
                    "binding": binding,
                    "status": "reconciled",
                    "within_budget": True,
                    "output_verified": True,
                    "output_digest": fingerprint([digest]),
                    "context": context,
                    "output_proof": output_proof(checks, binding, context),
                    "observation": {"cache_state": "warm", "before": probe, "after": probe},
                    "execution": {
                        "batches": 1,
                        "mode": arm["mode"],
                        "variant": arm["variant"],
                        "device_verified": True,
                        "combined_verified": True,
                        "configuration_in_scope": True,
                        "adjustments": [{"cause": "implementation"}]
                        if ordinal == 3 and side == "candidate"
                        else [],
                    },
                }
            )
        pairs.append(
            {
                "slot": slot,
                "replaces": replaces,
                "attempt": ordinal,
                "sessions": sessions,
                "registration_id": registration["registration_id"],
            }
        )
    write_rows(root / "spec.json", (spec,))
    write_rows(root / "registration.json", (registration,))
    write_rows(root / "pairs.jsonl", pairs)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("case", choices=("synthetic", "reservoir"))
    parser.add_argument("output", type=Path)
    parser.add_argument("--rustc", default="rustc")
    args = parser.parse_args()
    if args.case == "synthetic":
        synthetic(args.output)
    else:
        reservoir(args.output, args.rustc)


if __name__ == "__main__":
    main()
