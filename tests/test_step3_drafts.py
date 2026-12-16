import pytest

from excel_to_act.steps.step3.drafts import _semantic_draft, _write_draft
from excel_to_act.steps.step3.semantic import _mapped_logical_indices, _validate_mapped_demand


def test_semantic_draft_keeps_gaps_outside_demand_and_keeps_complex_cases_visible():
    catalog = {"variables": [{
        "variable_id": "sparse", "source_extents": [{"sheet": "Rates", "range": "A1"},
                                                     {"sheet": "Rates", "range": "A3"}],
    }]}
    draft, review = _semantic_draft(
        catalog, {"arrays": [{"anchor": "Summary!D4"}], "unknowns": []},
        [{"family_id": "translated", "source_members": ["Summary!D2", "Summary!D4"],
          "representative_address": "Summary!D2", "member_count": 2}],
        {"fields": []}, {"edges": [], "internal_dependencies": []},
    )
    variable, = draft["variables"]
    mapping, = draft["source_mappings"]
    assert variable["shape"] == [3]
    assert variable["demanded_indices"] == [0, 2]
    assert [item["ref"] for item in variable["source_extents"]] == ["Summary!D2", "Summary!D4"]
    assert _mapped_logical_indices(mapping["index_mapping"], "Summary!D4") == (2,)
    _validate_mapped_demand({variable["variable_id"]: variable},
                            [{**mapping, "source_members": ["Summary!D2", "Summary!D4"]}], [])
    assert review["mapped_formula_count"] == 2
    assert review["unmapped_inputs"][0]["variable_id"] == "sparse"
    assert review["unmapped_arrays"] == [{"anchor": "Summary!D4"}]


def test_writing_a_draft_preserves_user_edits_and_bound_evidence(tmp_path):
    out = tmp_path / "draft"
    _write_draft(out, "input_catalog", {"edited": 1}, {}, [])
    with pytest.raises(ValueError, match="preserve edits"):
        _write_draft(out, "input_catalog", {"edited": 2}, {}, [])
    assert '"edited": 1' in (out / "input_catalog.json").read_text()
    with pytest.raises(ValueError, match="separate"):
        _write_draft(tmp_path, "input_catalog", {}, {}, [out])
