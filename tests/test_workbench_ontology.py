import pytest

from excel_to_act.workbench.ontology import search_ontology, trace_dependencies


def test_ontology_search_and_dependency_pages():
    data = {
        "ontology": {
            "inputs": {f"x{i}": {"sources": [f"Sheet!A{i + 1}"]} for i in range(26)},
            "calculations": {
                "pv": {
                    "output": {"name": "Sheet!C1", "sources": ["Sheet!C1"]},
                    "inputs": [{"ref": f"x{i}", "offsets": [0]} for i in range(26)]
                    + [{"ref": "pv", "offsets": [-1]}],
                },
                "y": {"value": {"sources": ["Sheet!B1"]}, "inputs": [{"ref": "pv", "offsets": [0]}]},
            },
            "outputs": {"result": {"refs": ["pv"], "sources": ["Sheet!D1"]}},
        },
        "designDraft": {
            "object_model": {"objects": {"pv": {"label": "Renamed PV", "definition": "Saved draft"}}},
            "targets": [{"target_id": "result", "label": "Renamed PV result"}],
        },
        "cellNames": {"Sheet!C1": ["Excel_PV", None], "Sheet!B1": ["EstablishedName", None]},
        "live": {"draft": {"suggestions": [{"key": "calc:pv", "changes": {"definition": "AI proposal"}}]}},
    }
    first = search_ontology(data, "renamed pv", "all", 0, 1)
    assert first["total"] == 2
    assert first["items"][0]["key"] == "calc:pv"
    assert first["items"][0]["fields"]["definition"] == "Saved draft"
    assert search_ontology(data, "excel_pv", "all", 0, 4)["items"] == first["items"]
    assert search_ontology(data, "Sheet!B1", "calc", 0, 1)["items"][0]["fields"]["label"] == "EstablishedName"
    assert not search_ontology(data, "Sheet!B1", "output", 0, 1)["items"]
    trace = trace_dependencies(data, "calc:pv", 25, 3)
    assert trace["upstream"]["total"] == 27
    assert [(row["key"], row["offsets"]) for row in trace["upstream"]["items"]] == [
        ("input:x25", [0]),
        ("calc:pv", [-1]),
    ]
    assert trace["downstream"]["total"] == 3
    assert not trace["downstream"]["items"]
    trace = trace_dependencies(data, "calc:pv", 0, 3)
    assert [row["key"] for row in trace["downstream"]["items"]] == ["calc:pv", "calc:y", "output:result"]
    output = trace_dependencies(data, "output:result", 0, 1)
    assert output["upstream"]["items"][0]["key"] == "calc:pv"
    assert not output["downstream"]["items"]
    with pytest.raises(ValueError):
        trace_dependencies(data, "pv", 0, 1)
