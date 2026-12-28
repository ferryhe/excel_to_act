from contextlib import closing
from datetime import datetime

import pytest
from openpyxl import Workbook
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.steps.step3.calculation import FormulaEvaluator, _json_value


@pytest.mark.parametrize(("epoch", "serial", "early", "parts", "overflow"), [
    (WINDOWS_EPOCH, 45306, 1463, [0, 28, 29, 1], 2958466),
    (MAC_EPOCH, 43844, 1, [1, 29, 1, 2], 2957004),
])
def test_date_serials_formulas_and_active_references(tmp_path, epoch, serial, early, parts, overflow):
    book = Workbook(iso_dates=True)
    book.epoch = epoch
    inputs = book.active
    inputs.title = "Renewal Inputs"
    inputs["G4"] = datetime(2024, 1, 15, 12)
    inputs["H4"] = True
    inputs["I4"] = "0012"
    for row, value in enumerate((0, 59, 60.75, 61), start=7):
        inputs.cell(row, 6, value).number_format = "yyyy-mm-dd hh:mm:ss"
    book.defined_names.add(DefinedName("RenewalInstant", attr_text="'Renewal Inputs'!$G$4"))
    calc = book.create_sheet("Model")
    num_error = {"excel_error": "#NUM!"}
    value_error = {"excel_error": "#VALUE!"}
    formulas = [
        ("=RenewalInstant+1", serial + 1.5),
        ("=YEAR(RenewalInstant+1)", 2024),
        ("=DAY(RenewalInstant)", 15),
        ("=DATE(2024,1,15)", serial),
        ("=DATE(1904,1,2)", early),
        ("=DATE(1900,3,0)", 60 if epoch == WINDOWS_EPOCH else num_error),
        ("=DATE(1900,2,30)", 61 if epoch == WINDOWS_EPOCH else num_error),
        ("=DATE(1900,1,0)", 0 if epoch == WINDOWS_EPOCH else num_error),
        ('=DATE("2024",13.5,15)-DATE(2025,1,15)', 0),
        ("=YEAR(-0.5)", num_error),
        (f"=YEAR({overflow})", num_error),
        (f"=DAY({overflow - 0.25})", 31),
        ('=DAY("60")', parts[2]),
        ('=YEAR("2024-01-15")', 2024),
        ('="2024-01-15"+1', serial + 1),
        ('=DAY("invalid")', value_error),
        ("=DATE(2024,#N/A,1)", {"excel_error": "#N/A"}),
        ("=DAY(TRUE)", 1 if epoch == WINDOWS_EPOCH else 2),
        ("=IF('Renewal Inputs'!H4,DAY(RenewalInstant),DAY('Renewal Inputs'!F9))", 15),
        ("='Renewal Inputs'!F9+1", 61.75),
        ("=MATCH(60.75,'Renewal Inputs'!F7:F10,0)", 3),
        ("=COUNTIF('Renewal Inputs'!F7:F10,60.75)", 1),
        ("=SUMPRODUCT('Renewal Inputs'!F8:F10+1)", 183.75),
        ('=\'Renewal Inputs\'!I4&"_ok"', "0012_ok"),
        *[(f"=DAY('Renewal Inputs'!F{row})", part) for row, part in enumerate(parts, start=7)],
        ("=DATE(2024,-1.5,-1.5)", serial - 109),
        ("=DATE(-0.5,1,1)", num_error),
        ("=DATE(1903,13,1)", early - 1),
        ('=DAY("1900-02-29")', 29 if epoch == WINDOWS_EPOCH else value_error),
        ('=YEAR("")', value_error),
        ('=YEAR("2024-01-15 16:00")', 2024),
        ('=YEAR("2024-01-15T16:00")', value_error),
        ("=DATE(2024,1,)", serial - 15),
        ("=DATE(,,)", num_error),
        ("=DAY(61-0.49/86400)", parts[3]),
        ("=DAY(61-0.51/86400)", parts[2]),
        (f"=DAY({overflow}-0.25/86400)", num_error),
        ("=DATE(2024,32767,1)", num_error),
        ("=DATE(2024,1,36525)-DATE(2024,1,32767)", 0),
        ('=DAY("1900-02-28 24:00")', 29 if epoch == WINDOWS_EPOCH else value_error),
        ('=DAY("1900-02-29 24:00:00.000")', 1 if epoch == WINDOWS_EPOCH else value_error),
        ('=YEAR("9999-12-31 24:00")', num_error),
        ('="9999-12-31 24:00"+0', overflow),
    ]
    for row, (formula, _expected) in enumerate(formulas, start=1):
        calc.cell(row, 4, formula)
    path = tmp_path / "finances.xlsx"
    book.save(path)
    for select, branch_result, chosen, other in (
        (True, 15, "G4", "F9"), (False, parts[2], "F9", "G4"),
    ):
        with closing(FormulaEvaluator(path, track_branch_sites=True)) as evaluator:
            evaluator.workbook[inputs.title]["H4"] = select
            assert evaluator.evaluate_cell(inputs.title, 9, 6) == 60.75
            assert evaluator.evaluate_cell(calc.title, 19, 4) == branch_result
            assert ("Model!D19", f"Renewal Inputs!{chosen}") in evaluator.edges
            assert ("Model!D19", f"Renewal Inputs!{other}") not in evaluator.edges
            if select:
                for row, (formula, expected) in enumerate(formulas, start=1):
                    assert _json_value(evaluator.evaluate_cell(calc.title, row, 4)) == expected, formula



def test_date_program_compiles_with_model_epoch():
    from excel_to_act.schemas.step3_ontology import Formula
    from excel_to_act.steps.step3.operators import formula_program, lower_program
    from excel_to_act.steps.step4 import modular_runtime as runtime
    from excel_to_act.steps.step4.modular_compiler import compile_formula_function

    expression = "=YEAR(DATE(2024,2,))+DAY(60)"
    rule = Formula(family_id="calendar", origin="Calc!A1", fill="Calc!A1", expression=expression,
                   program=formula_program(expression, "Calc!A1", projection=False))
    source = compile_formula_function("calculate", lower_program(rule.program, 1), "Calc", "Calc!A1",
                                      lambda *_: None, lambda *_: None)
    namespace = {"runtime": runtime}
    exec(source, namespace)
    calculate = namespace["calculate"]
    assert [calculate({"__criteria_epoch__": epoch.isoformat()})
            for epoch in (WINDOWS_EPOCH, MAC_EPOCH, WINDOWS_EPOCH)] == [2053, 2025, 2053]



def test_standalone_models_keep_their_calendar_between_varied_requests(tmp_path):
    import json
    import subprocess
    import sys

    from excel_parity_support import build_plan, read_source, source_programs

    from excel_to_act.steps.step4.modular_bundle import build_modular_bundle_files

    models = []
    for epoch, input_sheet, local, output_sheet, row, saved, changed in (
        (WINDOWS_EPOCH, "Contract Dates", "H3", "Summary", 4, 45306.5, 1463.25),
        (MAC_EPOCH, "Actual Timing", "C7", "Tax Totals", 8, 43844.5, 1.25),
    ):
        directory = tmp_path / str(epoch.year)
        directory.mkdir()
        book = Workbook()
        book.epoch = epoch
        inputs = book.active
        inputs.title = input_sheet
        inputs[local] = saved
        inputs[local].number_format = "yyyy-mm-dd hh:mm"
        inputs["A1"], inputs["A2"] = "0012", 5
        inputs["B1"], inputs["B2"] = 2024, 1904
        inputs["C2"] = "2024-01-15 03:00"
        text_ref = f"'{input_sheet}'!C2"
        date_ref = f"'{input_sheet}'!{local}"
        output = book.create_sheet(output_sheet)
        expressions = {
            "calendar": f"=DAY({date_ref})+DATE(1904,1,2)",
            "next": f"={date_ref}+'{input_sheet}'!A2",
            "budget": f"=SUMPRODUCT('{input_sheet}'!B1:B2,--('{input_sheet}'!B1:B2=YEAR({date_ref})))",
            "label": f"='{input_sheet}'!A1&\"_ok\"",
            "text_day": f"=YEAR({text_ref})*100+DAY({text_ref})",
            "text_step": f"={text_ref}+1",
            "text_label": f'={text_ref}&"_ok"',
        }
        targets = {}
        for column, (name, formula) in enumerate(expressions.items(), start=4):
            cell = output.cell(row, column, formula)
            targets[name] = f"{output_sheet}!{cell.coordinate}"
        path = directory / "inputs.xlsx"
        book.save(path)
        result, trace = read_source(path, targets.values())
        early = int(changed)
        assert list(result.values()) == [15 + early, saved + 5, 2024, "0012_ok",
                                         202415, saved + 0.625, "2024-01-15 03:00_ok"]
        raw_extents = {"instant": f"{input_sheet}!{local}", "count": f"{input_sheet}!A2",
                       "caption": f"{input_sheet}!A1", "years": f"{input_sheet}!B1:B2",
                       "submitted": f"{input_sheet}!C2"}
        plan, _ = build_plan(trace, raw_extents, targets)
        source_hash = trace["source_sha256"]
        digest = "e" * 64
        profile = {"source_sha256": source_hash, "families": [
            {"family_id": mapping["source_family_id"], "source_members": mapping["source_members"],
             "member_count": mapping["member_count"]} for mapping in plan["source_mappings"]
        ]}
        interface = {
            "schema_version": "step3.tool_interface.v1",
            "contract_readiness": {"status": "defined", "blockers": []},
            "bindings": {"source": {"workbook_sha256": source_hash}, "design": {}, "input_boundary": {}},
            "support_domain": {"status": "fixed_trace", "active_trace_sha256": digest,
                               "external_policy": {}, "tolerances": {"absolute": 0, "relative": 0}},
            "objects": [{"variable_id": "instant", "logical_name": "When", "mutability": "mutable",
                         "shape": [], "axes": [], "value_type": "number", "required": True,
                         "default_policy": {"status": "none"}, "allowed_range": {"status": "unbounded"}},
                        {"variable_id": "submitted", "logical_name": "Timestamp", "mutability": "mutable",
                         "shape": [], "axes": [], "value_type": "string", "required": False,
                         "default_policy": {"status": "saved"}, "allowed_range": {"status": "unbounded"}},
                        *[{"variable_id": key, "mutability": "immutable"} for key in ("count", "years", "caption")]],
            "source_provenance": {"inputs": {"instant": {"role": "source_raw"},
                                             "submitted": {"role": "source_raw"}}, "outputs": {}},
            "outputs": {"properties": {}},
        }
        built = build_modular_bundle_files(
            semantic_plan=plan, source_profile=profile, trace=trace, raw_source_values={},
            source_path=path, semantic_plan_path=directory / "plan.json",
            source_profile_path=directory / "profile.json", semantic_map_path=directory / "map.json",
            revision_dir=directory / "revision", target_names=list(targets.values()), path_coverage={},
            source_sha256=source_hash, design_sha256=digest, semantic_plan_sha256=digest,
            source_profile_sha256=digest, trace_sha256=digest, trace_path=directory / "trace.json",
            trace_source="test date systems", scenario_ids=["saved"], variable_interface=interface,
            programs=source_programs(trace),
        )
        path.unlink()
        models.append([built["bundle"], targets, saved, changed, early])
    runner = """
import json, runpy, sys

models = json.loads(sys.argv[1])
stamps = {'short_hour': '2024-01-15 3:00', 'midnight': '2024-01-15 24:00',
          'midnight_seconds': '2024-01-15 24:00:00.000', 'invalid_time': '2024-01-15 03:61'}
cases = ('saved', 'changed', 'error', *stamps, 'saved')
for index, case in ((index, case) for case in cases for index in (0, 1)):
    directory, names, saved, changed, early = models[index]
    sys.path.insert(0, directory)
    # Keep the stdlib runtime module shared, as its functions must use each caller's epoch.
    for module in ('input_adapter', 'pricing', 'formula_families'):
        sys.modules.pop(module, None)
    run_model = runpy.run_path(directory + '/model.py')['run_model']
    instant = {'changed': changed, 'error': -0.5}.get(case, saved)
    stamp = stamps.get(case, '2024-01-15 03:00')
    inputs = None if case == 'saved' else {'When': {'axes': [], 'values': instant},
                                          'Timestamp': {'axes': [], 'values': stamp}}
    targets = run_model(inputs)['targets']
    actual = [targets[names[name]] for name in ('calendar', 'next', 'budget', 'label')]
    error = {'excel_error': '#NUM!'}
    expected = {'saved': [15 + early, saved + 5, 2024, '0012_ok'],
                'changed': [2 + early, changed + 5, 1904, '0012_ok'],
                'error': [error, 4.5, error, '0012_ok']}
    assert actual == expected.get(case, expected['saved']), (case, actual)
    day, next_day = {'invalid_time': ({'excel_error': '#VALUE!'}, {'excel_error': '#VALUE!'}),
                     'midnight': (202416, saved + 1.5),
                     'midnight_seconds': (202416, saved + 1.5)}.get(case, (202415, saved + 0.625))
    assert [targets[names[name]] for name in ('text_day', 'text_step', 'text_label')] == [
        day, next_day, stamp + '_ok'], case
    sys.path.pop(0)
assert 'openpyxl' not in sys.modules
"""
    result = subprocess.run([sys.executable, "-I", "-S", "-c", runner, json.dumps(models)],
                            capture_output=True, text=True, timeout=30, check=False)
    assert result.returncode == 0, result.stderr



@pytest.mark.parametrize(("epoch", "february_first", "february_28"),
                         [(WINDOWS_EPOCH, 45323, 45350), (MAC_EPOCH, 43861, 43888)])
def test_standalone_date_functions_read_single_cell_offset(tmp_path, epoch, february_first, february_28):
    from excel_parity_support import build_plan, read_source, run_standalone, source_programs

    book = Workbook()
    book.epoch = epoch
    intake = book.active
    intake.title = "Intake Dates"
    intake["B2"], intake["B3"] = datetime(2024, 2, 27), datetime(2024, 2, 28, 18)
    intake["C2"], intake["C3"] = 1, 2
    intake["D2"] = "#N/A"
    output = book.create_sheet("Closing")
    inputs = "'Intake Dates'!"
    selected = f"OFFSET({inputs}B2,{inputs}C2,0)"
    forms = {
        "close_day": (f"=DAY(OFFSET({inputs}B2,1,0))", 28),
        "close_year": (f"=YEAR(OFFSET({inputs}B2,{inputs}C2,0))", 2024),
        "month_begin": (f"=DATE(2024,OFFSET({inputs}C2,{inputs}C2,0),1)", february_first),
        "selected_day": (f"=DAY(IF({inputs}C2,OFFSET({inputs}B2,{inputs}C2,0),{inputs}B2))", 28),
        "sum_offset": (f"=SUM(OFFSET({inputs}C2,1,0))", 2),
        "left_date": (f"={inputs}B3+OFFSET({inputs}C2,0,0)", february_28 + 1.75),
        "right_date": (f"=1+OFFSET({inputs}B2,{inputs}C2,0)", february_28 + 1.75),
        "previous_day": (f"=DAY({inputs}B3-OFFSET({inputs}C2,{inputs}C2-1,0))", 27),
        "next_year": (f"=YEAR({selected}+1)", 2024),
        "times_date": (f"=DAY({selected}*1)", 28),
        "divide_date": (f"=YEAR(OFFSET({inputs}B2,1,0)/1)", 2024),
        "power_date": (f"=DAY({selected}^1)", 28),
        "date_comparison": (f"=IF({selected}>DATE(2024,2,28),DATE(2024,2,28),0)", february_28),
        "reverse_comparison": (f"=DATE(2024,2,28)<{selected}", True),
        "numeric_control": (f"={inputs}C2*{inputs}C3", 2),
        "sum_array": (f"=SUM(OFFSET({inputs}B2,0,0,2,1)*1)", 2 * february_28 - 0.25),
        "whole_range": (f"=DAY(OFFSET({inputs}B2,0,0,2,1)+1)", {"excel_error": "#VALUE!"}),
        "observed_error": (f"={inputs}B3+OFFSET({inputs}D2,0,0)", {"excel_error": "#N/A"}),
    }
    targets, expected = {}, {}
    for row, (name, (formula, result)) in enumerate(forms.items(), start=6):
        cell = output.cell(row, 4, formula)
        address = f"{output.title}!{cell.coordinate}"
        targets[name], expected[address] = address, result
    path = tmp_path / "close.xlsx"
    book.save(path)
    book.close()
    observed, trace = read_source(path, targets.values())
    assert {address: _json_value(value) for address, value in observed.items()} == expected
    plan, _ = build_plan(trace, {"dates": "Intake Dates!B2:C3", "failed": "Intake Dates!D2"}, targets)
    emitted = run_standalone(path, plan, trace, source_programs(trace), {}, expected, "date offset", tmp_path)
    assert emitted["targets"] == expected


def test_numeric_text_arithmetic_does_not_load_date_helpers(tmp_path):
    from pathlib import Path
    import subprocess
    import sys

    book = Workbook()
    sheet = book.active
    sheet.append(["41", "=A1+1"])
    sheet.append(["-41", "=A2-1"])
    sheet.append(["bad text", "=A3+1"])
    sheet.append(["2024-01-15", "=A4+1"])
    sheet.append(["2024-01-15", "=A5-1"])
    path = tmp_path / "text.xlsx"
    book.save(path)
    book.close()
    check = """
from contextlib import closing
from pathlib import Path
import sys

sys.path.insert(0, sys.argv[2])
from excel_to_act.steps.step3.calculation import FormulaEvaluator
with closing(FormulaEvaluator(Path(sys.argv[1]))) as evaluator:
    assert evaluator.evaluate_cell('Sheet', 1, 2) == 42
    assert evaluator.evaluate_cell('Sheet', 2, 2) == -42
    assert evaluator.evaluate_cell('Sheet', 3, 2).code == '#VALUE!'
    assert 'excel_to_act.steps.step4' not in sys.modules
    assert evaluator.evaluate_cell('Sheet', 4, 2) == 45307
    assert evaluator.evaluate_cell('Sheet', 5, 2) == 45305
"""
    source = str(Path(__file__).resolve().parents[1] / "src")
    run = subprocess.run([sys.executable, "-I", "-c", check, str(path), source],
                         capture_output=True, text=True, timeout=30, check=False)
    assert run.returncode == 0, run.stderr
