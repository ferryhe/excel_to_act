from contextlib import closing
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from openpyxl import Workbook

from excel_to_act.schemas.step3_ontology import Formula
from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator
from excel_to_act.steps.step3.operators import formula_program, lower_program
from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step4.modular_compiler import compile_formula_function


def with_compatibility_version(source, destination, version):
    namespace = 'http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion'
    extension = (
        '<extLst><ext uri="{D14903EA-33C4-47F7-8F05-3474C54BE107}" '
        f'xmlns:xlwcv="{namespace}"><xlwcv:version warnBelowVersion="2" setVersion="{version}"/>'
        '</ext></extLst>'
    ).encode()
    with ZipFile(source) as original, ZipFile(destination, 'w', compression=ZIP_DEFLATED) as output:
        for item in original.infolist():
            data = original.read(item)
            if item.filename == 'xl/workbook.xml':
                data = data.replace(b'</workbook>', extension + b'</workbook>')
            output.writestr(item, data)


def observed(value):
    return {'excel_error': value.code} if hasattr(value, 'code') else value


@pytest.mark.parametrize(('formula', 'version1', 'version2'), [
    ('="㎏"="kg"', True, True),
    ('="aſ"="as"', False, False),
    ('="café"="CAFÉ"', True, True),
    ('="㎚"="nm"', True, True),
    ('="㎢"="km²"', False, False),
    ('="aá"<"áa"', True, True),
    ('="a-a"<"aa"', False, False),
    ('="é"<"è"', True, True),
    ('=EXACT("ﬁle","file")', False, False),
    ('=EXACT(1,"1")', True, True),
    ('=EXACT("#N/A",#N/A)', {'excel_error': '#N/A'}, {'excel_error': '#N/A'}),
    ('=EXACT("#N/A","#N/A")', True, True),
    ('=EXACT("","")', True, True),
    ('=LEN("😀❤️")', 4, 3),
    ('=LENB("😀")', 2, 2),
    ('=LEN("#N/A")', 4, 4),
    ('=LEN(#N/A)', {'excel_error': '#N/A'}, {'excel_error': '#N/A'}),
    ('=SEARCH("x","😀X")', 3, 2),
    ('=SEARCH("?x","😀X")', 2, {'excel_error': '#VALUE!'}),
    ('=SEARCH("?x","😀Xax")', 2, 3),
    ('=SEARCH("??x","😀X")', 1, 1),
    ('=SEARCH("x","😀X",3)', 3, {'excel_error': '#VALUE!'}),
    ('=SEARCH("","")', {'excel_error': '#VALUE!'}, {'excel_error': '#VALUE!'}),
    ('=SEARCH("a","abc",)', {'excel_error': '#VALUE!'}, {'excel_error': '#VALUE!'}),
    ('=SEARCH("x","ax","200 %")', 2, 2),
    ('=FIND("x","ax","$2")', 2, 2),
    ('=SEARCH("x","ax","２")', {'excel_error': '#VALUE!'}, {'excel_error': '#VALUE!'}),
    ('=FIND("x","ax","2\t")', {'excel_error': '#VALUE!'}, {'excel_error': '#VALUE!'}),
    ('=SEARCH("~*","x＊")', {'excel_error': '#VALUE!'}, {'excel_error': '#VALUE!'}),
    ('=SEARCH("á̧","á̧")', 1, 1),
    ('=SEARCHB("x","😀X")', 3, 3),
    ('=FIND("x","😀x")', 3, 2),
    ('=FIND("x","😀X")', {'excel_error': '#VALUE!'}, {'excel_error': '#VALUE!'}),
    ('=FIND("","")', 1, 1),
    ('=UPPER("éßŁſµｚⅰ𐐨")', 'ÉßŁſµＺⅰ𐐨', 'ÉßŁſµＺⅰ𐐨'),
    ('=LOWER("İẞÉＡⅩ𐐀")', 'iẞéａⅩ𐐀', 'iẞéａⅩ𐐀'),
    ('=LOWER("#N/A")', '#n/a', '#n/a'),
    ('=UPPER(#N/A)', {'excel_error': '#N/A'}, {'excel_error': '#N/A'}),
])
def test_native_english_text_values_in_source_and_mapped_program(tmp_path, formula, version1, version2):
    workbook = Workbook()
    workbook.active.title = 'Entry Log'
    workbook.active['K12'] = formula
    original = tmp_path / 'responses.xlsx'
    workbook.save(original)
    versioned = tmp_path / 'reviewed.xlsx'
    with_compatibility_version(original, versioned, 2)

    address = 'Entry Log!K12'
    formula_record = Formula(family_id='measure', origin=address, fill=address, expression=formula,
                             program=formula_program(formula, address, projection=False))
    source = compile_formula_function('measure', lower_program(formula_record.program, 12), 'Entry Log', address,
                                     lambda *args: pytest.fail('unexpected cell reference'),
                                     lambda *args: pytest.fail('unexpected named reference'))
    namespace = {'runtime': runtime}
    exec(source, namespace)
    for version, path, expected in ((1, original, version1), (2, versioned, version2)):
        with closing(FormulaEvaluator(path)) as evaluator:
            from_workbook = observed(evaluator.evaluate_cell('Entry Log', 12, 11))
        from_program = observed(namespace['measure']({'__text_compatibility_version__': version}))
        assert from_workbook == from_program == expected
        assert type(from_workbook) is type(from_program) is type(expected)


@pytest.mark.parametrize(('needle', 'keys', 'index'), [
    ('ŢEA', ['t', 'ţea', 'ŢEA'], 1),
    ('s', ['ſ', 'S'], 1),
    ('ss', ['ß', 'SS'], 1),
    ('?x', ['😀x', 'ax'], 1),
    ('~*', ['＊', '*'], 1),
    ('a~k', ['a~k', 'ak'], 1),
    (0, [None, 0, '0'], 1),
    ('', [None, '', ' '], 1),
    ('#N/A', [runtime.ExcelError('#N/A'), '#N/A'], 1),
])
def test_exact_match_and_vlookup_share_scanned_and_indexed_first_hit(needle, keys, index):
    for indexed in (False, True):
        table = runtime.ColumnOverlayTable(len(keys), 2, {1: keys, 2: [''] + list(range(1, len(keys)))},
                                           index_keys=indexed)
        candidates = table.indexed_keys if indexed else table.column(1)
        assert runtime.match(lambda: needle, lambda: candidates, lambda: 0) == index + 1
        assert runtime.vlookup(lambda: needle, lambda: table, lambda: 2, lambda: False) == index
    assert runtime.exact_match([[needle, 'missing']], keys) == [[index + 1, runtime.ExcelError('#N/A')]]


def test_criteria_use_wide_literal_keys_and_narrow_wildcard_units():
    values = ['ﬂour', 'ß', '㎏', '😀', '＊', '*', 'a~', runtime.ExcelError('#N/A'), '#N/A', '', None]
    native_matches = {'FLOUR': [0], 'SS': [1], 'kg': [2], 'kg*': [], '?': [1, 2, 4, 5], '??': [3, 6],
                      '~*': [5], 'a~~': [], '#N/A': [7], '*': [0, 1, 2, 3, 4, 5, 6, 8, 9],
                      '': [9, 10], '=': [10]}
    for criterion, positions in native_matches.items():
        matches = runtime.criterion_matcher(criterion)
        assert [index for index, value in enumerate(values) if matches(value)] == positions


def test_unmeasured_compatibility_version_blocks_at_active_text_formula(tmp_path):
    source = tmp_path / 'original.xlsx'
    workbook = Workbook()
    workbook.active['B8'] = '=IF(FALSE,LEN("😀"),EXACT("a","a"))'
    workbook.active['B9'] = '=LEN("😀")'
    workbook.active['B10'] = '=LOWER("Σ")'
    workbook.save(source)
    versioned = tmp_path / 'new-version.xlsx'
    with_compatibility_version(source, versioned, 3)
    with closing(FormulaEvaluator(versioned)) as evaluator:
        assert evaluator.evaluate_cell('Sheet', 8, 2) is True
        with pytest.raises(CalculationBlocked, match=r'LEN .*version 3 at Sheet!B9'):
            evaluator.evaluate_cell('Sheet', 9, 2)
        with pytest.raises(CalculationBlocked, match=r'LOWER .*casing for U\+03A3 at Sheet!B10'):
            evaluator.evaluate_cell('Sheet', 10, 2)


def test_exact_lookup_source_trace_marks_the_selected_row(tmp_path):
    path = tmp_path / 'catalogue.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Catalog'
    sheet['C4'], sheet['D4'] = 'ſ', '=1/0'
    sheet['C5'], sheet['D5'] = 's', '=""'
    sheet['F3'] = '=MATCH("s",C4:C5,0)'
    sheet['G3'] = '=VLOOKUP("s",C4:D5,2,FALSE)'
    workbook.save(path)

    with closing(FormulaEvaluator(path)) as evaluator:
        assert evaluator.evaluate_cell('Catalog', 3, 6) == 2
        assert evaluator.evaluate_cell('Catalog', 3, 7) == ''
        assert [(lookup['function'], lookup['matched_row']) for lookup in evaluator.lookups] == [
            ('MATCH', 5), ('VLOOKUP', 5)]
        assert ('Catalog!F3', 'Catalog!C4:C5') in evaluator.edges
        assert ('Catalog!G3', 'Catalog!C4:D5') in evaluator.edges
        assert 'Catalog!D5' in evaluator.cells and 'Catalog!D4' not in evaluator.cells


@pytest.mark.parametrize(('version', 'catalog', 'summary', 'key_col', 'first', 'out_col'), [
    (1, 'Dispatch', 'Invoice', 2, 4, 7),
    (2, 'Shipping Orders', 'Delivery Total', 5, 11, 3),
])
def test_generated_text_package_uses_version_and_lookup_selection_without_workbook(
        tmp_path, version, catalog, summary, key_col, first, out_col):
    from excel_parity_support import build_plan, read_source, run_standalone, source_programs
    from openpyxl.utils.cell import get_column_letter

    col = get_column_letter(key_col)
    table = f'{col}{first}:{get_column_letter(key_col + 1)}{first + 1}'
    needle = f'{col}{first + 4}'
    source_ref = f"'{catalog}'!"
    error = {'excel_error': '#VALUE!'}
    for state, query, selected, label in [('saved', 's', first + 1, 'second'),
                                          ('changed', 'ſ', first, 'first'),
                                          ('restored', 's', first + 1, 'second')]:
        directory = tmp_path / state
        directory.mkdir()
        book = Workbook()
        source = book.active
        source.title = catalog
        source.cell(first, key_col, 'ſ')
        source.cell(first, key_col + 1, 'first')
        source.cell(first + 1, key_col, 'S')
        source.cell(first + 1, key_col + 1, 'second')
        source[needle] = query
        target_sheet = book.create_sheet(summary)
        formulas = {
            'selected': (f'=VLOOKUP({source_ref}{needle},{source_ref}{table},2,FALSE)', label),
            'length': ('=LEN("😀")', 3 - version),
            'position': ('=SEARCH("?x","😀x")', 2 if version == 1 else error),
            'casing': ('=UPPER("aſ８")', 'Aſ８'),
        }
        targets = {}
        for row, (name, (formula, _)) in enumerate(formulas.items(), start=3):
            cell = target_sheet.cell(row, out_col, formula)
            targets[name] = f'{summary}!{cell.coordinate}'
        path = directory / 'selection.xlsx'
        book.save(path)
        if version == 2:
            versioned = directory / 'versioned.xlsx'
            with_compatibility_version(path, versioned, version)
            path.unlink()
            path = versioned

        actual, trace = read_source(path, targets.values())
        expected = {targets[name]: value for name, (_, value) in formulas.items()}
        assert {cell: observed(result) for cell, result in actual.items()} == expected
        assert trace['lookups'][0]['matched_row'] == selected
        assert f'{catalog}!{get_column_letter(key_col + 1)}{selected}' in {
            cell['address'] for cell in trace['cells']}
        plan, _ = build_plan(trace, {'lookup_table': f'{catalog}!{table}', 'query': f'{catalog}!{needle}'}, targets)
        package = run_standalone(path, plan, trace, source_programs(trace), {}, targets.values(), state, directory)
        assert package['targets'] == expected


@pytest.mark.parametrize('typed', [True, False])
def test_exact_lookup_and_numeric_text_use_the_same_rules_in_source_and_standalone(tmp_path, typed):
    from excel_parity_support import build_plan, read_source, run_standalone, source_programs

    source_path = tmp_path / 'receipts.xlsx'
    book = Workbook()
    sheet = book.active
    sheet.title = 'Receipts'
    sheet['B4'], sheet['C4'] = 'w', 12
    sheet['B5'], sheet['C5'] = 'W', 13
    sheet['B6'], sheet['C6'] = 'empty', '=""'
    sheet['B7'], sheet['C7'] = 'blank', None
    sheet['B8'], sheet['C8'] = 'error', '#N/A'
    sheet['D4'] = 10**15
    sheet['D5'] = 0.00001
    sheet['D7'] = '=""'
    sheet['D8'] = 'fAlSe'
    sheet['D9'], sheet['E9'] = 1, 24
    sheet['D10'], sheet['E10'] = 2, 35
    value_error = {'excel_error': '#VALUE!'}
    ref_error = {'excel_error': '#REF!'}
    missing = {'excel_error': '#N/A'}
    formulas = {
        'small': ('=EXACT(D5,"0.00001")', True),
        'large': ('=LEN(D4)', 16),
        'large_exact': ('=EXACT(1000000000000000,"1000000000000000")', True),
        'threshold': ('=EXACT(-1E19,"-10000000000000000000")', True),
        'scientific': ('=EXACT(1E20,"1E+20")', True),
        'small_length': ('=LEN(D5)', 7),
        'constant_row': ('=VLOOKUP("w",{"w",12;"x",13},2,FALSE)', 12),
        'constant_miss': ('=VLOOKUP("~*",{"＊",1},2,FALSE)', missing),
        'constant_low_column': ('=VLOOKUP("w",{"w",12},0,FALSE)', value_error),
        'constant_low_column_miss': ('=VLOOKUP("missing",{"w",12},-1,FALSE)', missing),
        'text_column': ('=VLOOKUP("w",B4:C8," 2.9e0 ",FALSE)', 12),
        'percentage_column': ('=VLOOKUP("w",B4:C8,"2e2%",FALSE)', 12),
        'currency_column': ('=VLOOKUP("w",B4:C8,"$2",FALSE)', 12),
        'grouped_column': ('=VLOOKUP("w",B4:C8,"1,000",FALSE)', ref_error),
        'fullwidth_column': ('=VLOOKUP("w",B4:C8,"２",FALSE)', value_error),
        'wrong_column': ('=VLOOKUP("w",B4:C8,"2,0",FALSE)', value_error),
        'high_column_miss': ('=VLOOKUP("missing",B4:C8,3,FALSE)', missing),
        'high_column_match': ('=VLOOKUP("w",B4:C8,3,FALSE)', ref_error),
        'low_column_miss': ('=VLOOKUP("missing",B4:C8,0.9,FALSE)', missing),
        'low_column_match': ('=VLOOKUP("w",B4:C8,0.9,FALSE)', value_error),
        'invalid_column_miss': ('=VLOOKUP("missing",B4:C8,"x",FALSE)', value_error),
        'constant_high_column_miss': ('=VLOOKUP("missing",{"w",12},3,FALSE)', missing),
        'constant_high_column_match': ('=VLOOKUP("w",{"w",12},3,FALSE)', ref_error),
        'key_error': ('=VLOOKUP(#N/A,B4:C8,#DIV/0!,FALSE)', missing),
        'table_error': ('=VLOOKUP("w",#N/A,#DIV/0!,FALSE)', missing),
        'column_error': ('=VLOOKUP("w",B4:C8,#N/A,#DIV/0!)', missing),
        'empty_result': ('=VLOOKUP("empty",B4:C8,2,FALSE)', ''),
        'blank_result': ('=VLOOKUP("blank",B4:C8,2,FALSE)', 0),
        'error_result': ('=VLOOKUP("error",B4:C8,2,FALSE)', missing),
        'false_mode': ('=VLOOKUP("W",B4:C8,2,D8)', 12),
        'blank_mode': ('=VLOOKUP("W",B4:C8,2,D6)', 12),
        'empty_mode': ('=VLOOKUP("W",B4:C8,2,D7)', value_error),
        'trailing_mode': ('=VLOOKUP("W",B4:C8,2,)', 12),
        'zero_mode': ('=VLOOKUP("W",B4:C8,2,"0")', value_error),
        'space_mode': ('=VLOOKUP("W",B4:C8,2," FALSE")', value_error),
        'true_mode': ('=VLOOKUP(1.5,D9:E10,2,"tRuE")', 24),
        'omitted_mode': ('=VLOOKUP(1.5,D9:E10,2)', 24),
    }
    targets = {name: f'Receipts!{sheet.cell(row, 7, formula).coordinate}'
               for row, (name, (formula, _)) in enumerate(formulas.items(), start=8)}
    book.save(source_path)
    actual, trace = read_source(source_path, targets.values())
    expected = {targets[name]: value for name, (_, value) in formulas.items()}
    plan, _ = build_plan(trace, {'keys': 'Receipts!B4:B8', 'returns': 'Receipts!C4:C5',
                                'other_returns': 'Receipts!C7:C8', 'scale': 'Receipts!D4:D5',
                                'modes': 'Receipts!D6', 'text_mode': 'Receipts!D8',
                                'numeric_table': 'Receipts!D9:E10'},
                         {'blank_text_source': 'Receipts!C6', 'empty_mode_source': 'Receipts!D7', **targets})
    formulas_for_package = source_programs(trace) if typed else None
    package = run_standalone(source_path, plan, trace, formulas_for_package, {}, targets.values(), 'format', tmp_path)

    assert ({key: observed(value) for key, value in actual.items()}, package['targets']) == (expected, expected)
    assert targets['constant_row'] not in {item['formula_cell'] for item in trace['lookups']}
    selection = next(item for item in trace['lookups'] if item['formula_cell'] == targets['false_mode'])
    assert (selection['match_mode'], selection['matched_row']) == ('exact', 4)


@pytest.mark.parametrize('indexed', [False, True])
def test_exact_column_overlay_searches_keys_before_numeric_column_bounds(indexed):
    table = runtime.ColumnOverlayTable(1, 2, {1: ['w'], 2: [12]}, index_keys=indexed)
    for key, column, mode, expected in [
        ('w', ' 2e0 ', False, 12),
        ('missing', 0, False, runtime.ExcelError('#N/A')),
        ('w', 0.9, False, runtime.ExcelError('#VALUE!')),
        ('missing', 'x', False, runtime.ExcelError('#VALUE!')),
        ('missing', runtime.ExcelError('#DIV/0!'), False, runtime.ExcelError('#DIV/0!')),
        ('missing', 3, False, runtime.ExcelError('#N/A')),
        ('w', 3, False, runtime.ExcelError('#REF!')),
        ('missing', 3, '', runtime.ExcelError('#VALUE!')),
        (runtime.ExcelError('#DIV/0!'), 3, False, runtime.ExcelError('#DIV/0!')),
    ]:
        assert runtime.vlookup(lambda: key, lambda: table, lambda: column, lambda: mode) == expected


@pytest.mark.parametrize('typed', [True, False])
def test_grouped_text_block_uses_the_active_source_address(tmp_path, typed):
    from excel_parity_support import build_plan, read_source, source_programs

    from excel_to_act.steps.step4.modular_compiler import compile_mapped_families, render_grouped_driver

    workbook = Workbook()
    flags = workbook.active
    flags.title = 'Survey Entry'
    quote = workbook.create_sheet('Survey Result')
    for row in range(8, 10):
        flags[f'H{row}'], flags[f'I{row}'] = False, False
        quote[f'AA{row + 6}'] = f'=IF(\'Survey Entry\'!H{row},IF(\'Survey Entry\'!I{row},LEN("😀"),LOWER("Σ")),17)'
    source = tmp_path / 'original.xlsx'
    workbook.save(source)
    versioned = tmp_path / 'versioned.xlsx'
    with_compatibility_version(source, versioned, 3)
    addresses = ['Survey Result!AA14', 'Survey Result!AA15']
    actual, trace = read_source(versioned, addresses)
    assert actual == dict.fromkeys(addresses, 17)
    plan, _ = build_plan(trace, {'active': 'Survey Entry!H8:H9', 'count': 'Survey Entry!I8:I9'},
                         {'answer': 'Survey Result!AA14:AA15'})
    compiled = compile_mapped_families(plan, trace, lambda *_: pytest.fail('unexpected name'),
                                       source_programs(trace) if typed else None)
    assert len(compiled['functions']) == 1
    namespace = {'runtime': runtime}
    exec(next(iter(compiled['functions'].values())), namespace)
    exec(render_grouped_driver(plan, compiled), namespace)
    family = compiled['source_family_to_function']['answer']

    def evaluate(active, count):
        values = {'active': active, 'count': count, 'answer': [None, None], '__text_compatibility_version__': 3}
        return namespace['run_pricing'](values, {family: namespace[family]})['answer']

    assert evaluate([False, False], [False, False]) == [17, 17]
    with pytest.raises(runtime.CalculationBlocked, match=r'LEN .*version 3 at Survey Result!AA14'):
        evaluate([True, False], [True, False])
    with pytest.raises(runtime.CalculationBlocked, match=r'LOWER .*casing for U\+03A3 at Survey Result!AA15'):
        evaluate([False, True], [False, False])
    assert evaluate([False, False], [False, False]) == [17, 17]


@pytest.mark.parametrize(('typed', 'sheet_name', 'name', 'key_cell'), [
    (True, 'Dispatch Labels', 'TicketLabel', 'D9'),
    (False, 'Permit Codes', 'IntakeKey', 'H16'),
])
def test_named_scalar_table_operand_in_source_free_exact_lookup(tmp_path, typed, sheet_name, name, key_cell):
    from excel_parity_support import build_plan, read_source, run_standalone, source_programs
    from openpyxl.utils.cell import absolute_coordinate, coordinate_to_tuple
    from openpyxl.workbook.defined_name import DefinedName

    from excel_to_act.steps.step3.semantic import _validate_reference_resolution

    address = f'{sheet_name}!{key_cell}'
    key_row, _ = coordinate_to_tuple(key_cell)
    table_name = name + 'Table'
    missing = {'excel_error': '#N/A'}
    targets = {target: f'Quoting!C{row}' for row, target in enumerate(('named', 'direct', 'table', 'match', 'value'), 20)}
    for state, key, selection in [('original', 'S', 'S'), ('edited', 'ſ', missing), ('restored', 'S', 'S')]:
        directory = tmp_path / state
        directory.mkdir()
        source = directory / 'quotes.xlsx'
        book = Workbook()
        book.active.title = sheet_name
        book.active[key_cell] = key
        for defined_name in (name, table_name):
            book.defined_names.add(DefinedName(defined_name, attr_text=f"'{sheet_name}'!{absolute_coordinate(key_cell)}"))
        output = book.create_sheet('Quoting')
        for row, formula in enumerate((f'=VLOOKUP("s",{name},1,FALSE)',
                                       f'=VLOOKUP("s",\'{sheet_name}\'!{key_cell},1,FALSE)',
                                       f'=VLOOKUP("s",{table_name},1,FALSE)',
                                       f'=MATCH("s",{name},0)', f'=EXACT({name},"{key}")'), 20):
            output.cell(row, 3, formula)
        book.save(source)
        actual, trace = read_source(source, targets.values())
        expected = dict(zip(targets.values(), [selection] * 3 + [1 if key == 'S' else missing, True], strict=True))
        assert {target: observed(value) for target, value in actual.items()} == expected
        lookup = next(item for item in trace['lookups'] if item['formula_cell'] == targets['named'])
        assert lookup['matched_row'] == (key_row if key == 'S' else None)
        plan, _ = build_plan(trace, {'key': address}, targets)
        reference_resolution = {'cell_ranges': [
            dict(source_ref=extent['ref'], variable_id=variable['variable_id'],
                 coordinate_mapping=extent['coordinate_mapping'], role=extent['role'])
            for variable in plan['variables'] for extent in variable['source_extents']], 'named_references': [
            {'name': name, 'kind': 'scalar', 'source_ref': address, 'variable_id': 'key',
             'resolution': 'source-bound'},
            {'name': table_name, 'kind': 'range', 'source_ref': address, 'resolution': 'source-bound',
             'table_binding': {'kind': 'lookup_table'}},
        ]}
        plan['reference_resolution'] = _validate_reference_resolution(
            reference_resolution, {variable['variable_id']: variable for variable in plan['variables']},
            plan['source_mappings'], [])
        package = run_standalone(source, plan, trace, source_programs(trace) if typed else None,
                                 {}, targets.values(), state, directory)
        assert package['targets'] == expected
