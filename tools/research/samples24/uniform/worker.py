"""Build a runnable artifact, or measure six uncached calls in a separate process."""
import json
from pathlib import Path
import sys
from time import perf_counter_ns


def convert(engine, index, path, targets):
    if engine == "formulas":
        from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel
        from tools.research.samples24.benchmark import setup
        model = setup(engine)(path)
        epoch = MAC_EPOCH if index == 8 else WINDOWS_EPOCH
        Path("expressions.json").write_text(json.dumps(model.to_dict(), allow_nan=False,
                                                       default=lambda date: to_excel(date, epoch)))
    elif engine in ("formualizer", "pycel"):
        from tools.research.samples24.export_replay import export
        export(engine, path, targets, index)
    elif engine in ("modelwright", "xl_translator"):
        from tools.research.samples24.extra_engines import prepare
        prepare(engine, targets, index, Path("generated.py"))(path)
    elif engine == "excel_grapher":
        from excel_grapher.grapher import create_dependency_graph
        from openpyxl import load_workbook
        from tests.unit.exporter.inverted_tree.helpers import bindings_document, generate_inverted, series_entry
        graph = create_dependency_graph(path, targets, load_values=True)
        types = json.loads(Path("types.json").read_bytes())
        series = [series_entry(f"value_{n}", a, direction="output", dtype=types[n]) for n, a in enumerate(targets)]
        inputs = {}
        book = load_workbook(path, read_only=True)
        for sheet in book:
            for row in sheet:
                for c in row:
                    if c.value is None or c.data_type == "f":
                        continue
                    addr = f"{sheet.title}!{c.coordinate}"
                    if graph.get_node(addr) is not None:
                        key = f"variable_{len(inputs)}"
                        inputs[key] = c.value
                        series.append(series_entry(key, addr, dtype="string" if isinstance(c.value, str) else "float"))
        book.close()
        modules = generate_inverted(path, bindings_document(*series))
        Path("pkg").mkdir()
        for key, code in modules.items():
            (Path("pkg") / key).write_text(code)
        Path("args.json").write_text(json.dumps(inputs))
    elif engine in ("project", "rust"):
        from excel_parity_support import generate_standalone, read_source, source_programs, standalone_plan
        _, trace = read_source(path, targets, complete_arrays=True)
        programs = source_programs(trace)
        if engine == "rust":
            from tools.research.samples24.project_replay import rust_probe
            rust_probe(trace, programs, targets, Path("rust"))
        else:
            raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
            bundle = generate_standalone(path, standalone_plan(trace, raw), trace, programs, raw, targets,
                                         "base", Path.cwd())
            Path(bundle["bundle"]).rename("package")
    else:
        raise ValueError(engine)


def prepare(engine, index, path, targets):
    if engine == "project":
        sys.path.insert(0, str(Path("package").resolve()))
        import model
        return lambda: model.run_model()["targets"]
    if engine == "modelwright":
        import generated
        return generated.calculate
    if engine == "xl_translator":
        code = compile(Path("generated.py").read_text(), "generated.py", "exec")

        def calculate():
            namespace = {"__name__": "converted"}
            exec(code, namespace)
            return {s+"!"+c: v for s, row in namespace["cells"].items() for c, v in row.items()}
        return calculate
    if engine == "excel_grapher":
        import dataclasses
        import inspect
        import pkg
        inputs = json.loads(Path("args.json").read_bytes())
        calls = []
        for n, address in enumerate(targets):
            fn = getattr(pkg, f"compute_value_{n}")
            parameters = inspect.signature(inspect.unwrap(fn)).parameters
            if list(parameters) == ["inputs"]:
                cls = parameters["inputs"].annotation
                if isinstance(cls, str):
                    cls = getattr(pkg, cls)
                ids = getattr(cls, "_INPUT_IDS", ()) or [f.name for f in dataclasses.fields(cls)]
                kwargs = {k: inputs[k] for k in ids if k in inputs}
                stages = getattr(cls, "STAGE1_INPUTS", ())
                if stages:
                    instance = cls.stage(**{k: kwargs.pop(k) for k in stages if k in kwargs}).bind(**kwargs)
                else:
                    instance = cls(**kwargs)
                args = {"inputs": instance}
            else:
                args = {k: v for k, v in inputs.items() if k in parameters}
            calls.append((address, fn, args))
        return lambda: {addr: fn(**args) for addr, fn, args in calls}
    from tools.research.samples24.export_replay import restore
    from tools.research.samples24.benchmark import evaluate, SAMPLE4_VBA_MARGIN
    if engine == "formulas":
        from formulas import ExcelModel
        model = ExcelModel().from_dict(json.loads(Path("expressions.json").read_bytes()))
    elif engine == "formualizer":
        snapshot = json.loads(Path("cells.json").read_bytes())
    else:
        model = restore(engine)

    def calculate():
        if engine == "pycel":
            model.recalculate()
        if engine == "formualizer":
            # A newly built workbook prevents clean-cell cache hits on unchanged inputs.
            fresh = restore(engine, snapshot)
        else:
            fresh = model
        result = evaluate(engine, fresh, path, targets, index)
        if engine == "formualizer" and index == 4:
            for cell in SAMPLE4_VBA_MARGIN:
                result.pop(cell, None)
        return result
    return calculate


if __name__ == "__main__":
    action, name, number, filename = sys.argv[1:]
    addresses = json.loads(Path("targets.json").read_bytes())
    source = Path(filename)
    if action == "convert":
        convert(name, int(number), source, addresses)
    else:
        assert not source.exists()
        sys.path.insert(0, str(Path.cwd()))
        run = prepare(name, int(number), source, addresses)
        for n in range(6):
            start = perf_counter_ns()
            output = run()
            ns = perf_counter_ns() - start
            Path(f"out{n}.json").write_text(json.dumps([ns, {a: output.get(a) for a in addresses}], allow_nan=False))
