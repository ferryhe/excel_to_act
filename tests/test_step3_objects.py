from __future__ import annotations

import pytest

from excel_to_act.steps.step3.objects import ObjectAnalysis, object_markdown


def example():
    values = {"age": "B1", "shock": "B2", "table": "D1:D2", "open": "E3:E4",
              "close": "F3:F4", "benefit": "G3:G4", "pv": "H1"}
    variables = {}
    for name, ref in values.items():
        inputs = name in {"age", "shock", "table"}
        shape = [2] if ":" in ref else []
        kind = "lookup_vector" if inputs else "projection_series"
        variables[name] = dict(logical_name=name, role="raw" if inputs else "derived",
                               kind=kind if shape else "scalar", axes=[], shape=shape,
                               source_extents=[{"ref": "Life!" + ref}],
                               dependencies=[], error_policy="preserve", initial_condition=None)
    labels = {key: {"time_origin": 3} for key in ("open", "close", "benefit")}
    profiles = {"discount": {"age": "P", "shock": "S", "table": "fixed"}}
    design = {"targets": [{"target_id": "pv", "start_cells": ["Life!H1"]}],
              "object_model": {"profiles": profiles, "objects": labels}}
    return {"variables": variables, "source_mappings": []}, design


def trace(edges):
    return {"cells": [{"address": f"Life!{addr}", "role": "calculated_formula"}
                      for addr in ("E3", "E4", "F3", "F4", "G3", "G4", "H1")],
            "edges": [{"consumer": f"Life!{consumer}", "prerequisite": f"Life!{dep}",
                       "relationship": "cell_reference"} for consumer, dep in edges]}


def test_coupled_state_snapshot_and_reduction_keep_distinct_axes():
    plan, design = example()
    graph = ObjectAnalysis(plan, design)
    graph.observe(trace([("E3", "B1"), ("E4", "F3"), ("F3", "E3"), ("F4", "E4"),
                         ("G3", "F3"), ("G4", "F4"), ("G3", "B2"), ("H1", "G3:G4")]))
    report = graph.finish({})
    items = report["objects"]
    assert report["roles"] == {"input": 3, "calculation": 3, "result": 1}
    assert items["open"]["group"] == ["close", "open"]
    assert items["close"]["variation_axes"]["discount"] == "PT"
    assert not items["open"]["time_vector_candidate"]
    assert items["open"]["dependencies"][1]["offsets"] == [-1]
    assert items["benefit"]["time_vector_candidate"]
    assert items["benefit"]["variation_axes"]["discount"] == "PST"
    assert items["pv"]["execution"] == "time_reduction"
    assert items["pv"]["variation_axes"]["discount"] == "PS"
    assert report["execution_authorized"] is False
    assert "state_recurrence" in "\n".join(object_markdown(report))


def test_lookup_uses_selected_columns_and_unions_observed_paths():
    plan, design = example()
    graph = ObjectAnalysis(plan, design)
    case = trace([("G4", "G3"), ("H1", "G4")])
    case["edges"].append({"consumer": "Life!G3", "prerequisite": "Life!D1:H2",
                          "relationship": "lookup_table"})
    case["lookups"] = [{"function": "VLOOKUP", "formula_cell": "Life!G3",
                        "table_range": "Life!D1:H2", "return_column": 1, "matched_row": 2}]
    graph.observe(case)
    graph.observe(trace([("G3", "B2")]))
    items = graph.finish({})["objects"]
    assert items["benefit"]["input_lineage"] == ["shock", "table"]
    assert items["benefit"]["execution"] == "self_recurrence"
    assert items["pv"]["execution"] == "period_slice"
    assert items["pv"]["variation_axes"]["discount"] == "S"


@pytest.mark.parametrize(('mode', 'row', 'needs_feedback'), [('exact', 3, False), ('exact', None, True),
                                                            ('approximate', 3, True)])
def test_lookup_object_graph_uses_the_active_exact_key_prefix(mode, row, needs_feedback):
    plan, design = example()
    plan['variables']['shock']['source_extents'] = [{'ref': 'Life!D3'}]
    plan['variables']['feedback'] = {**plan['variables']['pv'], 'source_extents': [{'ref': 'Life!D4'}]}
    case = trace([('D4', 'G3')])
    case['cells'].append({'address': 'Life!D4', 'role': 'calculated_formula'})
    case['edges'].append({'consumer': 'Life!G3', 'prerequisite': 'Life!D3:E4', 'relationship': 'lookup_table'})
    case['lookups'] = [{'function': 'VLOOKUP', 'formula_cell': 'Life!G3', 'table_range': 'Life!D3:E4',
                        'return_column': 2, 'matched_row': row, 'match_mode': mode}]
    graph = ObjectAnalysis(plan, design)
    graph.observe(case)
    objects = graph.finish({})['objects']
    assert ('feedback' in {dep['id'] for dep in objects['benefit']['dependencies']}) == needs_feedback


def test_static_map_does_not_infer_time_from_source_row_or_schedule_dynamic_reads():
    plan, design = example()
    del design["object_model"]["objects"]["open"]
    graph = ObjectAnalysis(plan, design)
    cells = [{"sheet": "Life", "address": f"Life!{loc}", "formula": formula}
             for loc, formula in (("E3", "=1"), ("E4", "=E3+1"), ("F3", "=B1"), ("F4", "=B1"),
                                  ("G3", '=INDIRECT("B2")'), ("G4", "=F4"), ("H1", "=SUM(G3:G4)"))]
    items = graph.finish({"cells": cells})["objects"]
    assert items["open"]["execution"] == "review"
    assert items["close"]["variation_axes"] == {"discount": "PT"}
    assert items["benefit"]["issues"] == ["unresolved dynamic reference"]
    assert items["pv"]["variation_axes"] == {"discount": "review"}


@pytest.mark.parametrize("edges", [[("E3", "F3"), ("F3", "E3")], [("E3", "E4")]])
def test_same_period_cycles_and_forward_recursion_are_blocked(edges):
    graph = ObjectAnalysis(*example())
    graph.observe(trace(edges + [("H1", "E3")]))
    items = graph.finish({})["objects"]
    assert items["open"]["execution"] == items["pv"]["execution"] == "review"


def test_invalid_profiles_and_conflicting_axes_are_rejected():
    plan, design = example()
    design["object_model"]["objects"]["open"]["index_axis"] = "age"
    with pytest.raises(ValueError, match="time_origin"):
        ObjectAnalysis(plan, design)
    del design["object_model"]["objects"]["open"]["index_axis"]
    del design["object_model"]["profiles"]["discount"]["shock"]
    with pytest.raises(ValueError, match="every input"):
        ObjectAnalysis(plan, design)


def test_fixed_profile_cannot_hide_request_changes():
    plan, design = example()
    design["object_model"]["profiles"]["discount"]["age"] = "fixed"
    with pytest.raises(ValueError, match="fixed case override"):
        ObjectAnalysis(plan, design).observe(trace([]), [{"qualified_address": "Life!B1"}])
    design["tool_interface"] = {"objects": [{"variable_id": "age", "mutability": "mutable"}]}
    with pytest.raises(ValueError, match="cannot be fixed"):
        ObjectAnalysis(plan, design)


def test_checked_case_extends_only_the_matching_formula_family():
    plan, design = example()
    mapping = dict(variable_id="pv", source_members=["Life!H1"], module_id="pricing",
                   source_family_id="row", source_formula_fingerprint="origin", equation_family_id="rate")
    plan["source_mappings"].append(mapping)
    area = ["Life!H1", "Life!H2", "Life!H3"]
    case = {"variables": {"series": dict(plan["variables"]["pv"], kind="projection_series",
                                         shape=[3], source_extents=[{"ref": "Life!H1:H3"}])},
            "source_mappings": [dict(mapping, variable_id="series", source_members=area,
                                     index_mapping={"kind": "row_ordinal"})]}
    expanded = trace([("H2", "B1"), ("H3", "B2")])
    expanded["cells"].extend({"role": "calculated_formula", "address": "Life!H" + n, "formula": "=B" + n}
                             for n in ("2", "3"))
    objects = ObjectAnalysis(plan, design)
    objects.observe(trace([]))
    objects.observe(expanded, case_plan=case)
    objects.observe(trace([]))
    result = objects.finish({})["objects"]["pv"]
    assert result["sources"] == ["Life!H1:H3"] and result["shape"] == [3]
    assert result["input_lineage"] == ["age", "shock"]
    assert objects.extra_formulas == {"life!h2": "=B2", "life!h3": "=B3"}
    assert objects.mappings[0]["variable_id"] == "pv" and objects.mappings[0]["source_members"] == area
    assert plan["variables"]["pv"]["shape"] == [] and mapping["source_members"] == ["Life!H1"]
    case["source_mappings"][0]["source_formula_fingerprint"] = "other"
    with pytest.raises(ValueError, match="outside the object map"):
        ObjectAnalysis(plan, design).observe(expanded, case_plan=case)
