"""Additional opt-in Python adapters for the frozen 24-file benchmark."""
import json
from pathlib import Path
import sys

from .reference import EDITS, sources


def prepare(engine, targets, index, output=None):
    if engine == "excel_grapher":
        from excel_grapher.grapher import create_dependency_graph
        from excel_grapher.evaluator import FormulaEvaluator

        def load(path):
            graph = create_dependency_graph(path, targets, load_values=True)
            return FormulaEvaluator(graph)

    elif engine == "modelwright":
        from modelwright.extraction import extract_workbook
        from modelwright.graph import build_dependency_graph
        from modelwright.formulas import build_formula_reference_index, translate_formula_cell
        from modelwright.generation import generate_python_module, infer_generated_module_contract

        def load(path):
            book = extract_workbook(path)
            graph = build_dependency_graph(book)
            refs = build_formula_reference_index(graph)
            expressions = {c.cell_ref: translate_formula_cell(c, graph, refs)
                           for c in book.cells if c.formula is not None}
            plan = infer_generated_module_contract(
                workbook=book, graph=graph, expressions=expressions, output_refs=targets,
                module_name="converted", input_refs=[EDITS[index][0]] if index in EDITS else [])
            if not plan.inferred:
                raise NotImplementedError(next(d.code for d in plan.diagnostics if d.severity == "error"))
            result = generate_python_module(contract=plan.contract, expressions=plan.expressions,
                                            constants=plan.constants)
            if not result.generated:
                raise NotImplementedError(result.diagnostics[0].code)
            if output:
                output.write_text(result.source_code, encoding="utf8")
                return
            namespace = {}
            exec(result.source_code, namespace)
            return namespace["calculate"]

    elif engine == "xl_translator":
        from xl_translator.extractor import extract
        from xl_translator.graph import build_graph
        from xl_translator.classifier import classify_functions, get_xll_manifest
        from xl_translator.emitter import emit_script

        def load(path):
            book = extract(str(path))
            graph = build_graph(book)
            source = emit_script(book, graph, get_xll_manifest(classify_functions(book)))
            if output:
                output.write_text(source, encoding="utf8")
                return

            def calculate(inputs):
                if inputs:
                    raise NotImplementedError("Generated script has no input override API")
                namespace = {"__name__": "converted"}
                exec(source, namespace)
                cells = namespace["cells"]
                return {sheet + "!" + cell: v for sheet, row in cells.items() for cell, v in row.items()}
            return calculate
    else:
        raise ValueError(engine)
    return load


if __name__ == "__main__":
    from .benchmark import EXTRA, measure
    root = Path(sys.argv[1]).resolve()
    if root.is_relative_to(Path(__file__).resolve().parents[3]):
        raise ValueError("Keep raw results outside the checkout")
    for engine in sys.argv[2:] or EXTRA:
        if engine not in EXTRA:
            raise ValueError(engine)
        for i, row in enumerate(sources(), 1):
            folder = root / str(i)
            path = folder / "input" / row["publication"]["title"]
            assert path.is_file()
            record = measure(engine, sys.executable, path, i)
            (folder / f"{engine}.stats").write_text(json.dumps(record))
            print(engine, i, record.get("correct"), record.get("failure"), record.get("edit"), flush=True)
