from base64 import b64encode
from contextlib import closing, contextmanager
from gzip import decompress
from http.client import HTTPConnection
from io import BytesIO
import json
from pathlib import Path
from threading import Thread
import time
from urllib.parse import urlencode

from openpyxl import Workbook
import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_codex, studio_drafts
from excel_to_act.views.studio_live import Studio, excel_names
from excel_to_act.views.studio_server import make_server
from test_studio import studio_workflow  # noqa: F401


@pytest.fixture
def live(studio_workflow):  # noqa: F811
    root, _, report, ontology = studio_workflow
    workflow.append_stage_artifact(root, 3, "design.json", {**report, "ontology": ontology}, "Test")
    return Studio(root.parent.parent, root.parent.name)


def test_last_branch_gaps_are_read_only_and_bound_to_the_model(tmp_path):
    from excel_to_act.views.studio_guidance import _branch_gaps

    path = tmp_path / "stage5" / "branch-gaps.json"
    path.parent.mkdir()
    gap = dict(schema_version="step5.branch_gaps.v1", source_sha256="workbook", stage4_artifact_sha256="model",
               cases=32, outputs=128, formulas=900, differences=0, covered=1, outcomes=2, exceptions=0,
               gaps=[{"cell": "Premium!W9", "arm": "obj:1:ifna/fallback"}])
    path.write_bytes(workflow.json_bytes(gap))
    assert _branch_gaps(tmp_path, "workbook", "model") == gap
    assert _branch_gaps(tmp_path, "new-source", "model") is None
    assert _branch_gaps(tmp_path, "workbook", "changed") is None
    for invalid in [dict(gap, differences=1), dict(gap, gaps=[{}]), dict(gap, gaps=[])]:
        path.write_bytes(workflow.json_bytes(invalid))
        assert _branch_gaps(tmp_path, "workbook", "model") is None


def request_body(data, **fields):
    return {k: data["live"][k] for k in ("project", "manifest", "version")} | {
        "fingerprint": data["fingerprint"], **fields}


def wait(studio, reply):
    job = studio.jobs[reply["id"]]
    deadline = time.monotonic() + 15
    while job.state["status"] == "running":
        assert time.monotonic() < deadline
        time.sleep(0.01)
    return job.state


@contextmanager
def reconciliation_server(projects, project="project", **kwargs):
    with make_server(projects, project, **kwargs) as server:
        thread = Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            yield server
        finally:
            server.shutdown()
            thread.join()


def reconciliation_client(server, project="project"):
    login = {"Authorization": "Basic " + b64encode(f"studio:{server.password}".encode()).decode()}
    headers = {**login, "Origin": f"http://127.0.0.1:{server.server_port}"}

    def fetch(path, body=None, extra=None):
        with closing(HTTPConnection(*server.server_address, timeout=15)) as client:
            client.request("GET" if body is None else "POST", path,
                           None if body is None else json.dumps(body), {**headers, **(extra or {})})
            reply = client.getresponse()
            return reply.status, reply.headers, reply.read()

    status, _, html = fetch("/?" + urlencode({"project": project}))
    assert status == 200
    data = json.loads(html.split(b'id="studio-data" type="application/json">')[1].split(b"</script>")[0])
    headers["X-Studio-Token"] = data["live"]["token"]
    return fetch, data


def run_reconciliation_job(fetch, snapshot, action):
    status, _, body = fetch("/api/run", request_body(snapshot, action=action, fields={}))
    assert status == 200, body
    job_id = json.loads(body)["id"]
    path = "/api/job?" + urlencode({"id": job_id})
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:
        status, _, body = fetch(path)
        assert status == 200, body
        job = json.loads(body)
        if job["status"] != "running":
            return job_id, job
        time.sleep(0.02)
    pytest.fail("Studio never completed the reconciliation job")


@pytest.mark.parametrize("filename", ["pricing_v0001.py", "formula_families_v0001.py", "source_values.json",
                                      "adapter_metadata.json", "external_values.json", "private_fixed_literals.json"])
def test_reconciliation_rejects_changed_executable_model_assets(tmp_path, filename):
    from studio_reconciliation_fixture import create_fixture

    root, revision, _, _ = create_fixture(tmp_path / "project", share_programs=True)
    bundle = root / "stage4" / "bundle"
    used = bundle / filename
    if used.suffix == ".py":
        alias = bundle / filename.replace("v0001", "v0002")
        assert alias.read_text(encoding="utf-8").startswith(f"from {used.stem} import ")
    path = "/api/reconciliation-detail?" + urlencode({"project": "project", "revision": revision["revision"],
             "report_sha": revision["artifact"]["json_sha256"], "case_id": "increased"})
    with reconciliation_server(tmp_path) as server:
        fetch, _ = reconciliation_client(server)
        status, headers, body = fetch(path)
        assert status == 200 and len(json.loads(body)["rows"]) == 2
        etag = {"If-None-Match": headers["ETag"]}
        assert fetch(path, extra=etag)[0] == 304
        if used.suffix == ".json":
            changed = workflow.read_json(used)
            changed[next(iter(changed))] = 19
            used.write_bytes(workflow.json_bytes(changed))
        else:
            used.write_bytes(used.read_bytes() + b"\n# Changed canonical module\n")
        for extra in (etag, {}):
            status, _, body = fetch(path, extra=extra)
            assert status == 400 and "rows" not in json.loads(body)
    with reconciliation_server(tmp_path) as server:
        fetch, _ = reconciliation_client(server)
        status, _, body = fetch(path)
        assert status == 400 and "rows" not in json.loads(body)


@pytest.mark.parametrize("missing", ["model_manifest", "generation_report"])
def test_reconciliation_reports_preflight_facts_when_model_evidence_is_missing(tmp_path, missing):
    from studio_reconciliation_fixture import create_fixture

    root, revision, _, _ = create_fixture(tmp_path / "project")
    generation = workflow.current_revision(workflow.load_workflow(root)[1], 4)
    with reconciliation_server(tmp_path) as server:
        fetch, snapshot = reconciliation_client(server)
        artifact = (root / "stage4" / "bundle" / "model_manifest.json" if missing == "model_manifest"
                    else root / generation["artifact"]["json"])
        artifact.unlink()
        job, state = run_reconciliation_job(fetch, snapshot, "step5-variations")
        assert state["status"] == "error" and state["error"]
        status, _, body = fetch("/api/reconciliation-detail?project=project&job_id=" + job)
        assert status == 200, body
        result = json.loads(body)
        assert result["stage"] == "preflight" and result["reason"] == state["error"]
        assert result["completed_case_count"] == 0 and not result["rows"]
        assert result["evidence_reason"] == "case_receipt_unavailable" and result["model_sha"] is None
        saved_path = "/api/reconciliation-detail?" + urlencode({"project": "project", "revision": revision["revision"],
                      "report_sha": revision["artifact"]["json_sha256"], "case_id": "saved"})
        status, _, body = fetch(saved_path)
        assert status == 400 and "rows" not in json.loads(body)


def test_reconciliation_keeps_approved_output_relative_business_keys():
    from excel_to_act.views.studio_reconciliation import _target_rows

    name = "Quarterly"
    design = {"targets": [{"selector": name, "shape": [2], "axes": [{"name": "Period", "keys": ["Q3", "Q4"]}]}]}
    layout = {"target_bindings": {name: "charges"}, "target_indices": {name: [1]}}
    metadata = {"formula_cells": [{"variable_id": "charges", "address": f"Model!D{index + 1}", "indices": [1, index]}
                                  for index in range(2)]}
    plan = {"variables": {"charges": {"axes": [{"name": "Year"}, {"name": "Period"}]}}}
    receipt = {"target_results": {name: {"excel": [1, 2], "model": [1, 2]}},
               "tolerances": {"absolute": 1e-9, "relative": 1e-8}}
    _, rows, _, _ = _target_rows([name], design, layout, {}, metadata, plan, {}, receipt)
    assert [(row["indices"], row["address"], row["business_keys"]) for row in rows] == [
        ([1, 0], "model!D1", ["Q3"]), ([1, 1], "model!D2", ["Q4"])]
    plan["variables"]["charges"]["axes"][1]["keys"] = ["Q4", "Q3"]
    _, rows, _, _ = _target_rows([name], design, layout, {}, metadata, plan, {}, receipt)
    assert all(row["business_keys"] is None for row in rows)


def test_reconciliation_does_not_link_an_ambiguous_grouped_difference():
    from textwrap import indent

    from excel_to_act.steps.step4.modular_compiler import _render_logical_groups
    from excel_to_act.views.studio_reconciliation import _variant_function

    groups = {("projection", "vectorized", "period", 0, 0, 2, "", False, "charges", function, (), ()): [
        {"index": index} for index in indices]
        for function, indices in (("charge", (0, 1)), ("alternate", (1,)))}
    driver = "def run_pricing(values, family_functions):\n" + indent("\n".join(_render_logical_groups(groups)), "    ")
    metadata = {"formula_cells": [{"address": "Model!D1", "variable_id": "charges", "indices": [0]},
                                  {"address": "Model!D2", "variable_id": "charges", "indices": [1]}]}
    assert _variant_function("model!D1", driver, metadata) == "charge"
    assert _variant_function("model!D2", driver, metadata) is None


def test_reconciliation_links_a_proven_buffered_recurrence(tmp_path):
    from excel_to_act.steps.step4.modular_bundle import _write_programs
    from excel_to_act.steps.step4.modular_compiler import compile_mapped_families, render_grouped_driver
    from excel_to_act.views.studio_reconciliation import _first, _generated_function
    from test_step4_modular_compiler import _markov_recurrence_fixture

    plan, trace = _markov_recurrence_fixture(4)
    compilation = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    pricing = render_grouped_driver(plan, compilation)
    _write_programs(tmp_path, [("_v0001", compilation["functions"], pricing)], {"compact_formula_families": True})
    file = tmp_path / "formula_families_v0001.py"
    formulas = file.name, file.read_text(encoding="utf-8")
    metadata = {"formula_cells": [{"address": f"Main!C{index + 1}", "variable_id": "markov.state_left",
                                   "indices": [index]} for index in range(1, 7)]}

    def locate(address, source=pricing):
        receipt = {"first_divergence": {"status": "located", "address": address}}
        return _first(receipt, {}, lambda cell: _generated_function(
            cell, source, formulas, "v0001", metadata, {}, {}))["generated_function"]

    append = next(row for row in pricing.splitlines() if "_pending.append(('markov.state_left'" in row)
    link = locate("Main!C2")
    assert link and link["name"] == "left_update" and link["code"].startswith("def _formula0(_shift,")
    guarded = pricing.replace(append, "        if _markov_step in (1, 3):\n    " + append)
    assert locate("Main!C2", guarded) == link and locate("Main!C3", guarded) is None
    assert locate("Main!C6") is None  # The published recurrence's range does not include this logical index.
    assert locate("Main!C2", pricing.replace("_store(_variable_id, _indices, _value)", "pass")) is None
    assert locate("Main!C2", pricing.replace(append, append + "\n" + append)) is None


def test_reconciliation_links_the_bound_transpose_anchor_and_follower(tmp_path):
    from excel_to_act.steps.step4.modular_bundle import _formula_cell_bindings, _write_programs
    from excel_to_act.steps.step4.modular_compiler import build_source_cell_index
    from excel_to_act.views.studio_reconciliation import _first, _generated_function
    from test_step4_modular_compiler import _transpose_program, _vertical_transpose_input

    variable, shape = "output.array", [1, 24]
    plan, trace, compiled, driver, _ = _transpose_program("=TRANSPOSE(J1:J24)", _vertical_transpose_input(), shape,
                                                       "transpose_array")
    plan["variables"][-1]["source_extents"] = [{"ref": "Main!A1:X1", "role": "formula_output",
        "coordinate_mapping": {"kind": "transpose_array", "axes": [
            {"axis": "array_row", "dimension": 0, "source_coordinate": "array_row"},
            {"axis": "component", "dimension": 1, "source_coordinate": "array_column"},
        ]}}]
    cells = _formula_cell_bindings(plan, trace, build_source_cell_index(plan))
    metadata = {"formula_cells": cells, "resized_derived_shapes": {variable: shape}}
    _write_programs(tmp_path, [("_v0001", compiled["functions"], driver)], {"compact_formula_families": True})
    program = tmp_path / "formula_families_v0001.py"
    formulas = program.name, program.read_text(encoding="utf-8")

    def locate(address, source=driver, proof=metadata, **layout):
        return _first({"first_divergence": {"status": "located", "address": address}}, {}, lambda cell:
                      _generated_function(cell, source, formulas, "v0001", proof, {}, {}, **layout))

    for address in ("Main!A1", "Main!X1"):
        first = locate(address)
        assert first["address"] == address and first["generated_function"]["name"] == "transpose_array"
        assert locate(address, proof={"formula_cells": cells}, variable_shapes={variable: shape}) == first
    whole = next(line for line in driver.splitlines() if "values['output.array'] = family_functions" in line)
    for uncertain in (driver.replace(whole, whole + "\n" + whole),
                      driver.replace(whole, whole + "\n    values['output.array'][0][23] = 19"),
                      driver.replace(whole, whole.replace(", 0, 0)", ", 0, 1)"))):
        first = locate("Main!X1", uncertain)
        assert first["generated_function"] is None and first["function_reason"] == "generated_function_unavailable"
    assert locate("Main!X1", proof={**metadata, "resized_derived_shapes": {variable: [1, 4]}})["generated_function"] is None
    assert locate("Main!A1", proof={**metadata, "formula_cells": cells[:1]})["generated_function"] is None


def test_reconciliation_route_binds_the_report_case_target_and_cache(tmp_path, monkeypatch):
    from excel_to_act.views.studio_reconciliation import _Evidence
    from studio_reconciliation_fixture import create_fixture

    root, revision, cases, _ = create_fixture(tmp_path / "project")
    create_fixture(tmp_path / "other")
    reads = []
    read = _Evidence.read

    def instrument(self, path, *args, **kwargs):
        reads.append(Path(path))
        return read(self, path, *args, **kwargs)

    monkeypatch.setattr(_Evidence, "read", instrument)
    with reconciliation_server(tmp_path, chat_mcp=True) as server:
        fetch, data = reconciliation_client(server)
        _, other = reconciliation_client(server, "other")
        assert not reads
        manifest = data["live"]["manifest"]
        query = {"project": "project", "revision": revision["revision"],
                 "report_sha": revision["artifact"]["json_sha256"], "manifest": manifest,
                 "case_id": "increased", "target": "CurrentCharge"}

        def detail(**changed):
            return "/api/reconciliation-detail?" + urlencode({**query, **changed})

        login, _, result = fetch("/api/chat-mcp", {"project": "project", "enabled": True, "manifest": manifest})
        assert login == 200
        grant = json.loads(result)["grant"]
        assert fetch(detail(), extra={"X-Studio-Token": other["live"]["token"]})[0] == 403
        assert fetch(detail(report_sha="wrong"))[0] == 400
        status, response_headers, body = fetch(detail(), extra={"X-Studio-Grant": grant})
        assert status == 200, body
        charge = json.loads(body)
        assert charge["case_id"] == "increased" and charge["variant_id"] == "v0002"
        assert charge["approval"] == {} and charge["status"] == "ready_for_review"
        assert [row["target"] for row in charge["rows"]] == ["CurrentCharge"]
        row = charge["rows"][0]
        assert (row["address"], row["indices"], row["business_keys"]) == ("Model!D2", [1], ["2026-Q4"])
        assert (row["excel"], row["python"], row["delta"], row["matched"]) == (16, 16, 0, True)
        charge_reads = charge["dependencies"]["CurrentCharge"]["active_reads"]
        assert [(item["addresses"], item["shared"]) for item in charge_reads] == [(["Model!A1"], True), (["Model!B1"], False)]
        assert charge["dependencies"]["CurrentCharge"]["configured"][1]["consumer_targets"] == ["charge", "benefit"]
        assert [path for path in reads if path.name == "case_report.json"] == [Path(cases[1]["report"]["path"])]
        reads.clear()
        conditional = {"If-None-Match": response_headers["ETag"], "X-Studio-Grant": grant}
        status, _, body = fetch(detail(), extra=conditional)
        assert (status, body, reads) == (304, b"", [])
        status, _, body = fetch(detail(target="Benefit"), extra={"X-Studio-Grant": grant})
        assert status == 200, body
        benefit = json.loads(body)
        assert [(row["target"], row["address"], row["indices"]) for row in benefit["rows"]] == [("Benefit", "Model!E1", [])]
        assert [(g["addresses"], g["shared"]) for g in benefit["dependencies"]["Benefit"]["active_reads"]] == [
            (["Model!A1"], True), (["Model!C1"], False)]
        assert not reads
        assert fetch("/api/chat-mcp", {"project": "project", "enabled": False, "grant": grant})[0] == 200
        assert fetch(detail(), extra=conditional)[0] == 403 and not reads
        status, _, body = fetch(detail(case_id="combined"))
        assert status == 200, body
        unknown = json.loads(body)["rows"][0]
        assert unknown["business_keys"] is None and unknown["business_keys_reason"] == "keys_unavailable"
        path = Path(cases[1]["report"]["path"])
        path.write_bytes(path.read_bytes() + b"\n")
        status, _, body = fetch(detail(), extra={"If-None-Match": response_headers["ETag"]})
        assert status == 400 and "rows" not in json.loads(body)
        status, headers, body = fetch("/api/report?project=project&stage=5&kind=md")
        assert status == 200 and headers["Content-Type"].startswith("text/plain") and body == b"validation_report"
        assert workflow.current_revision(workflow.load_workflow(root)[1], 5) == revision


@pytest.mark.parametrize("stage", ["preflight", "validate", "oracle", "reconcile", "finalize"])
def test_reconciliation_job_preserves_the_current_failure(tmp_path, monkeypatch, stage):
    from excel_to_act.steps.step5 import workflow as step5
    from excel_to_act.views import studio_probes
    from studio_reconciliation_fixture import create_fixture, put

    root, revision, cases, receipts = create_fixture(tmp_path / "project")
    monkeypatch.setattr(studio_probes, "prepare_exception_reports", lambda *_: [])
    def coverage(contract):
        if stage == "preflight":
            raise ValueError("preflight fixture failed")
        assert contract["support_domain"]["status"] == "exact_cases"
        return {"cases": [{"case_id": item["case_id"]} for item in cases]}

    failed_path = root / "stage5" / "cases" / "failed" / "case_report.json"
    drift = {"kind": "formula_value", "address": "Model!D2", "model": 16, "excel": 14}
    failed_ref = put(failed_path, {**receipts["increased"], "status": "blocked", "mismatch_count": 63,
                                  "mismatch_examples": [drift] * 50,
                                  "first_divergence": {**drift, "status": "located", "reason": None},
                                  "target_results": {"CurrentCharge": {"model": 16, "excel": 14, "matched": False},
                                                     "Benefit": {"model": True, "excel": "19", "matched": False}}})
    exact = {
        "validate": lambda ref: {"validation": ref["standalone_validation"]["path"]},
        "oracle": lambda ref: {"artifact": ref["oracle"]["path"]},
        "reconcile": lambda ref: {"artifact": str(failed_path), "artifact_sha256": failed_ref["sha256"],
                                  "mismatch_count": 63},
    }

    def run(which, path):
        case = path.parent.name
        if case == "increased" and which == stage:
            return {"status": "fail" if which == "reconcile" else "blocked", "reason": f"{which} fixture failed",
                    **(exact["reconcile"](receipts[case]) if which == "reconcile" else {})}
        return {"status": "pass", **(exact[which](receipts[case]) if which != "reconcile" else {
            "artifact": next(item["report"]["path"] for item in cases if item["case_id"] == case)})}

    # The exact-case runner and Studio action dispatcher are real. Only case execution and finalization are simulated.
    monkeypatch.setattr(step5, "variation_coverage", coverage)
    monkeypatch.setattr(step5, "validate_generated", lambda _, request_path, **kw: run("validate", request_path))
    monkeypatch.setattr(step5, "capture_oracle", lambda _, validation_path: run("oracle", validation_path))
    monkeypatch.setattr(step5, "reconcile", lambda _, validation, *a, **kw: run("reconcile", validation))
    monkeypatch.setattr(step5, "finalize_cases", lambda *_a, **_kw: {"status": "blocked", "reason": "finalize fixture failed"})
    with reconciliation_server(tmp_path) as server:
        fetch, catalog = reconciliation_client(server)
        assert not next(a for a in catalog["live"]["actions"] if a["id"] == "step5-variations").get("disabledReason")
        job, state = run_reconciliation_job(fetch, catalog, "step5-variations")
        assert state["status"] == "error" and f"{stage} fixture failed" in state["error"]
        assert "result" not in state and str(failed_path) not in json.dumps(state)
        path = "/api/reconciliation-detail?" + urlencode({"project": "project", "job_id": job})
        status, _, body = fetch(path)
        assert status == 200, body
        detail = json.loads(body)
        assert detail["stage"] == stage and detail["reason"] == state["error"]
        assert detail["case_id"] == ("increased" if stage in exact else None)
        assert detail["completed_case_count"] == (0 if stage == "preflight" else 3 if stage == "finalize" else 1)
        if stage == "reconcile":
            assert detail["mismatch_count"] == 63 and detail["truncated"] and len(detail["mismatch_examples"]) == 50
            assert detail["report_sha"] == failed_ref["sha256"]
            assert [(row["target"], row["delta"]) for row in detail["rows"]] == [("CurrentCharge", 2), ("Benefit", None)]
            first = detail["first_divergence"]
            assert first["address"] == "Model!D2" and first["targets"] == ["CurrentCharge"]
            assert first["generated_function"]["name"] == "charge_v0002"
            assert first["generated_function"]["code"].startswith("def _formula0(_shift,")
            status, _, filtered = fetch(path + "&target=Benefit")
            assert status == 200 and json.loads(filtered)["first_divergence"] == first
            failed_path.unlink()
            status, _, missing = fetch(path + "&target=Benefit")
            assert status == 200 and json.loads(missing)["evidence_reason"] == "case_receipt_unavailable"
        else:
            assert not detail["rows"] and detail["mismatch_count"] is None and detail["first_divergence"] is None
            assert detail["report_sha"] is None
        assert str(failed_path) not in body.decode()
        assert workflow.current_revision(workflow.load_workflow(root)[1], 5) == revision
        run_reconciliation_job(fetch, catalog, "step5-variations")
        assert fetch(path)[0] == 400


def test_reconciliation_baseline_failure_binds_the_new_saved_revision(tmp_path, monkeypatch):
    from excel_to_act.steps.step5 import workflow as step5
    from studio_reconciliation_fixture import create_fixture

    root, revision, _, _ = create_fixture(tmp_path / "project", formal=False)
    saved = workflow.read_json(root / revision["artifact"]["json"])
    revision_sha = revision["artifact"]["json_sha256"]
    with reconciliation_server(tmp_path) as server:
        fetch, snapshot = reconciliation_client(server)
        saved_query = "/api/reconciliation-detail?" + urlencode({
            "project": "project", "revision": revision["revision"], "report_sha": revision_sha})
        status, _, response = fetch(saved_query)
        assert status == 200 and json.loads(response)["scope"] == "baseline_only"
        monkeypatch.setattr(step5, "validate_generated", lambda _: {"status": "blocked", "reason": "baseline validate failed"})
        job, state = run_reconciliation_job(fetch, snapshot, "step5-baseline")
        query = "/api/reconciliation-detail?project=project&job_id="
        status, _, response = fetch(query + job)
        assert status == 200 and state["error"] == "转换工具 · baseline validate failed"
        assert json.loads(response)["stage"] == "validate" and not json.loads(response)["rows"]
        monkeypatch.setattr(step5, "validate_generated", lambda _: {"status": "pass", "validation": "isolated"})
        monkeypatch.setattr(step5, "capture_oracle", lambda _: {"status": "pass", "artifact": "captured"})

        def publish_failed(root, validation, oracle):
            assert (validation, oracle) == (Path("isolated"), Path("captured"))
            artifact = workflow.append_stage_artifact(root, 5, "validation_report.json", {
                **saved, "status": "blocked", "mismatch_count": 2,
                "first_divergence": {"status": "unresolved", "reason": "no first cell"},
                "target_results": {"CurrentCharge": {"model": 18, "excel": 15, "matched": False},
                                   "Benefit": {"model": {"excel_error": "#N/A"}, "excel": "value", "matched": False}},
            }, "A failed saved comparison", input_stages={4: saved["stage4_artifact_sha256"]})
            return {"tool": "step5.reconcile", "status": "fail", "mismatch_count": 2,
                    "artifact": artifact["artifact"], "revision": artifact["revision"]}

        monkeypatch.setattr(step5, "reconcile", publish_failed)
        newer, state = run_reconciliation_job(fetch, snapshot, "step5-baseline")
        status, _, response = fetch(query + newer)
        assert status == 200, response
        details = json.loads(response)
        assert details["scope"] == "failed_run" and details["stage"] == "reconcile"
        assert details["report_sha"] != revision_sha and details["revision"] == revision["revision"] + 1
        assert details["first_divergence"] == {"status": "unresolved", "reason": "no first cell"}
        assert [(row["target"], row["delta"]) for row in details["rows"]] == [("CurrentCharge", 3), ("Benefit", None)]
        assert "artifact" not in state and fetch(query + job)[0] == fetch(saved_query)[0] == 400
        history = {key: value for key, value in saved.items()
                   if key not in {"tolerances", "acceptance_scope", "target_results", "mismatch_count"}}
        later = workflow.append_stage_artifact(root, 5, "validation_report.json", history, "Historical comparison",
                                               input_stages={4: saved["stage4_artifact_sha256"]})
        status, _, response = fetch("/api/reconciliation-detail?" + urlencode({
            "project": "project", "revision": later["revision"], "report_sha": later["artifact"]["json_sha256"]}))
        assert status == 200
        detail = json.loads(response)
        assert detail["scope"] == "saved_scenario" and detail["mismatch_count"] is None
        assert all(row["matched"] is None and row["reason"] == "comparison_missing" for row in detail["rows"])


@pytest.mark.parametrize("fields,disabled,includes_draft", [
    ({"includeMatrix": False}, False, False),
    ({}, False, False),
    ({"includeMatrix": True}, False, True),
    ({"includeMatrix": True}, True, False),
])
def test_stage_conversation_respects_matrix_selection(live, monkeypatch, fields, disabled, includes_draft):
    data = live.page()
    cases = [{"id": "saved-draft"}]
    data["live"]["matrix"] = {"cases": cases}
    data["live"]["actions"] = [{"id": "step3-input", "disabledReason": "Pending" if disabled else ""}]

    def invoke(task, *, response_schema):
        properties = response_schema["properties"]
        if "intent" in properties:
            return {"intent": "chat", "target": ""}
        actions = properties["action"]["enum"]
        if includes_draft:
            assert task["current"]["cases"] == cases
            assert actions == ["answer", "configure", "repair"]
        else:
            assert "current" not in task
            assert actions == ["answer"]
        return {"answer": "Checked", "action": "answer"}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    result = live._agent(Path(data["workflow"]), data, {
        "mode": "chat", "stage": 3, "conversation": True, "message": "Check", **fields}, print)
    assert result["answer"] == "Checked"


def test_calculation_chat_explains_the_plan_without_design_actions(live, monkeypatch):
    data = live.page()
    data["calculation"].update(status="pass", markdown="Unresolved recurrence", summary={"classified": 2})

    def invoke(task, *, response_schema):
        assert task["step"]["display_step"] == 4 and task["step"]["stage"] == 0
        assert task["calculation"]["excerpt"] == "Unresolved recurrence"
        assert "current" not in task and "candidates" not in task
        assert response_schema["properties"]["action"]["enum"] == ["answer"]
        return {"answer": "Checked", "action": "answer"}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    result = live._agent(Path(data["workflow"]), data, {
        "mode": "chat", "stage": 0, "conversation": True, "includeMatrix": True,
        "message": "这一步的输入和输出有哪些风险？"}, print)
    assert result["answer"] == "Checked" and result["stage"] == 0


def test_background_discovery_keeps_batches_and_resumes_without_approval(live, monkeypatch):
    original = live.snapshot

    def snapshot(project, **kw):
        data = original(project, **kw)
        data["ontology"]["inputs"] = {
            str(i): {"value": {"sources": [f"Model!C{i}"]}, "binding": "fixed_source" if i == 1 else "request"}
            for i in range(1, 21)}
        return data

    monkeypatch.setattr(live, "snapshot", snapshot)
    data = live.page()
    root = Path(data["workflow"])
    packet = studio_drafts.empty_packet(data)
    packet["handled"] = [json.dumps({"key": "input:2"})]
    packet["suggestions"] = [{"key": "input:3", "changes": {"definition": "Existing"},
                              "reason": "From earlier run", "source": "Model!C3"}]
    live.post("save", request_body(data, packet=packet))
    calls = []

    def invoke(task):
        calls.append([obj["key"] for obj in task["objects"]])
        if len(calls) == 2:
            raise ValueError("Codex 登录已失效")
        return {"answer": "OK", "decision": "uncertain", "suggestions": [
            {"key": obj["key"], "source": obj["sources"][0], "reason": "Source",
             "changes": [{"field": "definition", "value": "Definition"}, {"field": "label", "value": "Rate"}]}
            for obj in task["objects"]]}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    before = workflow.hash_file(root / "workflow.json")
    failed = wait(live, live.post("agent", request_body(live.page(), mode="discover-all", stage=3)))
    assert failed["status"] == "error" and failed["progress"]["completed"] == 8
    saved = live.page()
    assert saved["live"]["discovery"]["progress"]["pending"] == 9
    assert saved["live"]["draft"]["suggestions"][0] == packet["suggestions"][0]
    finished = wait(live, live.post("agent", request_body(saved, mode="discover-all", stage=3)))
    assert finished["status"] == "done" and finished["progress"]["total"] == 17
    assert finished["progress"]["completed"] == finished["progress"]["added"] == 17
    assert [len(batch) for batch in calls] == [8, 8, 8, 1] and calls[1] == calls[2]
    after = live.page()["live"]
    assert after["version"] == 4 and after["draft"]["log"] == []
    assert all(list(s["changes"]) == ["definition"] for s in after["draft"]["suggestions"])
    assert finished["progress"]["incomplete"] == 0
    assert {s["key"] for s in after["draft"]["suggestions"]} == {f"input:{i}" for i in range(3, 21)}
    assert workflow.hash_file(root / "workflow.json") == before


def test_display_translation_follows_locale_and_does_not_edit_evidence(live, monkeypatch):
    calls = []

    def translate(task, **kw):
        calls.append((task["language"], task["texts"]))
        return {"translations": ["Gross premium"] if task["language"] == "en" else ["毛保费"]}

    monkeypatch.setattr(studio_codex, "_invoke", translate)
    before = live.page()["live"]
    body = {"project": live.default, "locale": "en", "texts": ["毛保费", "毛保费"]}
    assert live.post("translate", body)["translations"] == ["Gross premium"] * 2
    assert live.post("translate", body)["translations"] == ["Gross premium"] * 2
    assert live.post("translate", {**body, "locale": "zh-CN", "texts": ["Gross premium"]}) == {
        "translations": ["毛保费"]}
    assert calls == [("en", ["毛保费"]), ("zh-CN", ["Gross premium"])]
    after = live.page()["live"]
    for key in ["version", "manifest", "draft", "messages"]:
        assert before[key] == after[key]


def test_studio_versions_conflicts_and_review_scope(live, monkeypatch):
    data = live.page()
    root = Path(data["workflow"])
    before = workflow.hash_file(root / "workflow.json")
    packet = studio_drafts.empty_packet(data)
    packet["log"].append({"key": "output:premium", "changes": {"unit": "EUR", "definition": "Premium"},
                          "time": "now", "reason": "Review"})
    body = request_body(data, packet=packet)
    assert live.post("save", body) == {"version": 1}
    with pytest.raises(ValueError, match="冲突"):
        live.post("save", body)
    reloaded = Studio(live.projects, live.default).page()
    assert reloaded["live"]["draft"] == packet
    design = studio_drafts.edited_design(data, packet)
    assert design["targets"][0]["units"] == "EUR"
    assert data["designDraft"]["targets"][0]["units"] == "USD"
    packet["log"].append({"key": "output:premium", "changes": {"unit": "USD"}, "time": "later", "reason": "Undo"})
    assert studio_drafts.edited_design(data, packet)["targets"][0]["units"] == "USD"
    packet["log"][0]["changes"]["selector"] = "wrong"
    with pytest.raises(ValueError, match="业务说明"):
        live.post("save", request_body(reloaded, packet=packet))

    def review(context, mode, message, keys, history, stage, log):
        assert context["designDraft"]["targets"][0]["units"] == "EUR"
        assert keys == ["output:premium"]
        return {"answer": "Evidence insufficient", "suggestions": [], "decision": "uncertain"}

    monkeypatch.setattr(studio_codex, "run_codex", review)
    result = wait(live, live.post("agent", request_body(reloaded, mode="review", keys=["output:premium"])))
    assert result["status"] == "done", result
    assert live.page()["live"]["messages"][-1]["content"] == "Evidence insufficient"
    result = wait(live, live.post("restore", request_body(reloaded, target=0)))
    assert result["result"]["version"] == 2
    assert live.page()["live"]["draft"]["log"] == []
    assert workflow.hash_file(root / "workflow.json") == before


def test_studio_receipt_is_bound_to_reviewed_revision(live, monkeypatch):
    root = live.root(live.default)
    _, manifest = workflow.load_workflow(root)
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)
    for stage in (1, 2):
        workflow.append_stage_artifact(root, stage, "test.json", {"status": "pass"}, "Ready")
        for role in ("agent", "human"):
            workflow.record_decision(root, stage, role, "approve", "Synthetic test")
    data = live.page()
    called = []

    def replaced(context, mode, message, keys, history, stage, log):
        assert history == []
        workflow.append_stage_artifact(root, 3, "design.json", {"status": "pass"}, "Replacement")
        return {"answer": "Old decision", "decision": "approve", "suggestions": []}

    monkeypatch.setattr(studio_codex, "run_codex", replaced)
    monkeypatch.setattr(workflow, "record_decision", lambda *args, **kwargs: called.append(args))
    result = wait(live, live.post("agent", request_body(data, mode="stage-review", stage=3)))
    assert result["status"] == "error" and not called
    assert "变化" in result["error"]


def test_unattended_studio_requires_password_without_echoing_it(tmp_path, monkeypatch):
    from http.server import ThreadingHTTPServer
    from typer.testing import CliRunner

    from excel_to_act.interfaces.cli import app

    started = []
    monkeypatch.setattr(ThreadingHTTPServer, "serve_forever", lambda server: started.append(server.password))
    args = ["views", "serve", "--projects", str(tmp_path), "--port", "0"]
    runner = CliRunner()
    assert runner.invoke(app, args).exit_code == 1
    args.append("--password-stdin")
    assert runner.invoke(app, args, input="short\n").exit_code == 1
    password = "test-only-unattended-login"
    result = runner.invoke(app, args, input=password + "\n")
    assert result.exit_code == 0 and started == [password]
    assert password not in result.output


def test_studio_transport_enforces_local_session_and_serves_reports(live, tmp_path):
    with make_server(live.projects, live.default) as server:
        worker = Thread(target=server.serve_forever, daemon=True)
        worker.start()
        try:
            client = HTTPConnection(*server.server_address, timeout=10)

            def request(method, path, payload=None, headers=None):
                client.request(method, path, payload, headers or {})
                result = client.getresponse()
                return result.status, result.read().decode()

            login = {"Authorization": "Basic " + b64encode(f"studio:{server.password}".encode()).decode()}
            origin = {"Origin": f"http://127.0.0.1:{server.server_port}"}
            path = "/api/report?stage=3&kind=md&project=" + live.default
            for url in ("/", "/?project=" + live.default, path, "/api/input-evidence", "/api/job"):
                status, response = request("GET", url)
                assert status == 401 and live.default not in response and "studio-data" not in response
            assert request("GET", "/", headers={"Authorization": "Basic invalid"})[0] == 401
            status, html = request("GET", "/", headers=login)
            assert status == 200 and "connect-src 'self'" in html
            assert server.password not in html and login["Authorization"] not in html
            for encodings, compressed in (("GZip; q=0.8, br", True), ("*", True),
                                          ("gzip;q=0, *;q=1", False), ("gzip;q=0.5, identity;q=1", False)):
                client.request("GET", "/", headers={**login, "Accept-Encoding": encodings})
                result = client.getresponse()
                content = result.read()
                assert result.status == 200 and result.getheader("Vary") == "Accept-Encoding"
                assert result.getheader("Cache-Control") == "no-store"
                assert len(content) == int(result.getheader("Content-Length"))
                assert result.getheader("Content-Encoding") == ("gzip" if compressed else None)
                assert (decompress(content) if compressed else content).decode() == html
            data = json.loads(html.split('id="studio-data" type="application/json">')[1].split("</script>")[0])
            token = {**login, **origin, "X-Studio-Token": data["live"]["token"]}
            assert request("GET", "/?project=..", headers=login)[0] == 400
            assert request("GET", "/", headers={"Host": "wrong.example"})[0] == 403
            assert request("POST", "/api/decision", "{}", {**origin, "X-Studio-Token": data["live"]["token"]})[0] == 401
            assert request("POST", "/api/decision", "{", {**origin, "Content-Length": "100"})[0] == 401
            assert request("POST", "/api/save", "{}", {**login, **origin})[0] == 403
            assert request("POST", "/api/save", "{}", {**login, "X-Studio-Token": data["live"]["token"]})[0] == 403
            assert request("POST", "/api/save", "{}", {**token, "Origin": "https://wrong.example"})[0] == 403
            evidence = "/api/input-evidence?project=" + live.default
            for url in (path, evidence):
                assert request("GET", url, headers=login)[0] == 403
            assert request("GET", path, headers=token) == (200, "Test")
            assert request("GET", path + "&sha=obsolete", headers=token)[0] == 400
            packet = studio_drafts.empty_packet(data)
            status, body = request("POST", "/api/save", json.dumps(request_body(data, packet=packet)), token)
            assert status == 200 and json.loads(body)["version"] == 1

            # Only the create action returns access to a newly created project's first job.
            project = tmp_path.name + "-other"
            upload = f"/api/create?project={project}&filename=example.xlsx"
            assert request("POST", upload, "x", token)[0] == 403
            book = Workbook()
            book.active["A1"] = 5
            stream = BytesIO()
            book.save(stream)
            book.close()
            status, reply = request("POST", upload, stream.getvalue(),
                                    {**token, "X-Studio-Token": data["live"]["createToken"]})
            assert status == 200, reply
            started = json.loads(reply)
            other = {**token, "X-Studio-Token": started["jobToken"]}
            job = "/api/job?id=" + started["id"]
            assert request("GET", job, headers=token)[0] == 403
            assert request("POST", "/api/pause", json.dumps({"id": started["id"]}), token)[0] == 403
            for _ in range(200):
                status, payload = request("GET", job, headers=other)
                assert status == 200
                if json.loads(payload)["status"] != "running":
                    break
                time.sleep(0.05)
            assert json.loads(payload)["status"] == "done", payload
            for action in ("decision", "save", "agent", "chat-mcp"):
                assert request("POST", "/api/" + action, json.dumps({"project": project}), token)[0] == 403
            assert request("GET", path, headers=other)[0] == 403
            assert request("GET", evidence, headers=other)[0] == 403
            assert request("POST", "/api/history", json.dumps({"project": project, "offset": 0}), other)[0] == 200
        finally:
            server.shutdown()
            worker.join()


def test_empty_studio_and_rejected_upload(tmp_path):
    studio = Studio(tmp_path)
    data = studio.page()
    assert not data["live"]["projects"] and len(data["stages"]) == 7
    with pytest.raises(ValueError, match="路径"):
        studio.create("../escape", "a.xlsx", None)
    with pytest.raises(ValueError, match="xlsx"):
        studio.create("abc", "file.csv", None)
    assert not list(tmp_path.iterdir())


def test_status_cache_expires_when_workbook_changes(live):
    data = live.snapshot(live.default, verify=True)
    assert live.page()["live"]["verifiedAt"]
    Path(data["source"]["workbook_path"]).write_bytes(b"change outside Studio")
    refreshed = live.page()
    assert refreshed["reportsOnly"] and not refreshed["live"]["verifiedAt"]
    assert refreshed["activeDelivery"] is None


def test_cell_names_cache_checks_workbook_and_design_binding(live, monkeypatch, tmp_path):
    from excel_to_act.views import studio_excel

    root = live.root(live.default)
    _, manifest = workflow.load_workflow(root)
    source = tmp_path / "sealed.xlsx"
    source.write_bytes(b"sealed")
    manifest["source"].update(step1_source_copy_path=str(source), workbook_sha256=workflow.hash_file(source))
    workflow._write_manifest(root, manifest)
    data = {"origin": "native", "ontology": {"calculations": {}, "inputs": {}}, "fingerprint": "first"}
    names = {"Sheet!A1": ("Premium", None)}
    calls = []

    def display_names(*args, **kwargs):
        calls.append(args)
        return names

    monkeypatch.setattr(studio_excel, "display_names", display_names)
    cache = {}
    assert excel_names(root, data, cache=cache) == names
    excel_names(root, data, cache=cache).clear()
    assert excel_names(root, data, cache=cache) == names and len(calls) == 1
    assert excel_names(root, {**data, "fingerprint": "second"}, cache=cache) == names and len(calls) == 2
    source.write_bytes(b"edited")
    assert excel_names(root, {**data, "fingerprint": "second"}, cache=cache) == {} and len(calls) == 2


def test_preview_validation_cache_keeps_file_checks_and_isolates_snapshots(studio_workflow):  # noqa: F811
    from excel_to_act.views.studio import _step3_snapshot
    from excel_to_act.views.studio_design import design_path, load_ontology_preview

    root, boundary, report, ontology = studio_workflow
    _, manifest = workflow.load_workflow(root)
    artifact = boundary["artifact"]
    stage = {"revision": boundary["revision"], "jsonSha256": artifact["json_sha256"],
             "mdSha256": artifact["md_sha256"]}
    design = design_path(root, manifest)
    design.parent.mkdir()
    design.write_text("{}", encoding="utf-8")
    preview = design.with_suffix(".report.json")
    payload = {**report, "status": "preview", "ontology": ontology,
               "input_boundary_reference": {"revision": stage["revision"], "artifact": artifact}}
    preview.write_bytes(workflow.json_bytes(payload))
    pointer = design.with_suffix(".preview.json")
    reference = {"path": str(preview), "design": workflow.hash_file(design), "sha256": workflow.hash_file(preview)}
    pointer.write_bytes(workflow.json_bytes(reference))
    validated = set()

    def snapshot():
        loaded, ref = load_ontology_preview(root, manifest, stage)
        view = {"jsonPath": ref["path"], "jsonSha256": ref["sha256"]}
        return _step3_snapshot(loaded, view, manifest["source"], None, validated=validated)

    snapshot()["ontology"]["review"].clear()
    assert validated and snapshot()["ontology"]["review"] == ontology["review"]
    ontology["semantic_plan_sha256"] = "a" * 64
    preview.write_bytes(workflow.json_bytes(payload))
    with pytest.raises(ValueError, match="Design preview changed"):
        snapshot()
    reference["sha256"] = workflow.hash_file(preview)
    pointer.write_bytes(workflow.json_bytes(reference))
    with pytest.raises(ValueError, match="semantic plan hash"):
        snapshot()


def test_status_cache_includes_prior_boundary_inputs_and_delivery_files(live, tmp_path):
    from excel_to_act.views.studio_live import _input_stamps

    _, manifest = workflow.load_workflow(live.root(live.default))
    boundary = workflow._input_boundary_revision(manifest)
    assert boundary["revision"] != workflow.current_revision(manifest, 3)["revision"]
    boundary["input_files"] = {"catalog_input": {"path": str(tmp_path / "catalog.json")}}
    manifest["delivery"] = {"path": str(tmp_path),
                            "readback": {"files": {"model.py": "hash"}, "result_path": str(tmp_path / "result")}}
    for name in ("catalog.json", "model.py", "result"):
        file = tmp_path / name
        before = _input_stamps(manifest)
        file.write_bytes(b"updated")
        assert _input_stamps(manifest)[str(file)] != before[str(file)]


def test_probe_requires_an_actual_fallback_and_matching_control(tmp_path, monkeypatch):
    from types import SimpleNamespace
    import sys
    from excel_to_act.views.studio_probes import _python_control

    source, dest = "Model!A1", "Model!B1"
    layout = {"formula_cells": [{"address": source, "indices": [0], "variable_id": "x"},
                                {"address": dest, "indices": [0], "variable_id": "y"}]}
    (tmp_path / "variant_v1.json").write_bytes(workflow.json_bytes(layout))
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "path", sys.path.copy())

    def formula(values, refs, index):
        value = values["x"][index]
        values["__branches__"]["site"] = 2 if value == "#N/A" else 1
        return "" if value == "#N/A" else value * 2

    functions = {"compute_y": formula}

    def run():
        values = {"x": [3], "__branches__": {}}
        result = functions["compute_y"](values, ["x"], 0)
        return {"status": "pass", "cells": {source: values["x"][0], dest: result},
                "branch_hits": values["__branches__"]}

    monkeypatch.setitem(sys.modules, "model", SimpleNamespace(run_model=run, runtime=SimpleNamespace(ExcelError=str)))
    monkeypatch.setitem(sys.modules, "formula_families_v1", SimpleNamespace(FAMILY_FUNCTIONS=functions))
    probe = _python_control({"forced_cell": source}, {"origin": dest}, "v1", {})
    assert probe == {"python": "", "control": {source: 3, dest: 6}, "branch_hits": {"site": 2}}

def test_display_history_preserves_workflow_and_pages_older_messages(live):
    start = live.page()
    root = live.root(start["live"]["project"])
    body = {"project": start["live"]["project"]}
    studio_drafts.persist(root, start, 0, None, [("user", str(n)) for n in range(100)])
    live.post("display", {**body, "message": "展示第3步", "answer": "已展示 · 分析与设计"})
    saved = live.page()["live"]
    assert saved["version"] == 0 and saved["manifest"] == start["live"]["manifest"]
    assert saved["messages"][-1]["content"] == "已展示 · 分析与设计"
    assert [m["content"] for m in live.post("history", {**body, "offset": 100})] == ["0", "1"]
