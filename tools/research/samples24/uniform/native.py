"""Measurement drivers. The only change to the generated Rust is the benchmark main."""
import json
from datetime import datetime
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys


def commands(engine, i, path, env):
    root = Path.cwd()
    if engine == "afc":
        java = ["java", "-Xmx2g", "StandaloneAfc"]
        return java + [path.name], java + ["--repeat"]
    if engine == "excel_to_code":
        shutil.copyfile(Path(__file__).with_name("replay.rb"), path.parent / "replay.rb")
        ruby = ["bash", "-c", 'cd "$1"; shift; exec bash rb.sh "$@"', "_", root]
        return (ruby + [root/"excel_to_code/bin/excel_to_ruby", "-d", "-o", "sheet", path, path.parent/"ruby"],
                ruby + ["-C", path.parent, "replay.rb"])
    env["CARGO_TARGET_DIR"] = str(root / "cargo-build")
    env["CODCEL_TABLE_PATH"] = str(path.parent / "out" / ("sample"+chr(96+i)) / "tables") + "/"
    return [sys.executable, str(Path(__file__).resolve()), engine, str(i), path.name, root], ["./bench"]


def timed_rust_source(code):
    """Time only parsing and executing a frozen request, retaining every typed target."""
    assert code.count("fn main()") == 1
    return code.replace("fn main()", "fn cli_main()") + r'''
fn main() {
    let bytes = std::fs::read("rust/requests/0.json").unwrap();
    for _ in 0..6 {
        let now = std::time::Instant::now();
        let (_, values) = approved(parse_request(std::hint::black_box(&bytes)).unwrap()).unwrap();
        let elapsed = now.elapsed().as_nanos();
        println!("ns\t{}", elapsed);
        for (i, v) in values.into_iter().enumerate() { println!("{}\t{}", i, json_value(v)); }
    }
}
'''


def build(engine, index, source, root):
    if engine == "rust":
        from worker import convert
        convert(engine, index, source, json.loads(Path("targets.json").read_bytes()))
        crate, exe = Path("rust"), "excel-to-act-model"
        main = crate / "src/main.rs"
        code = timed_rust_source(main.read_text())
    else:
        name = "sample" + chr(96 + index)
        subprocess.run([root/"codcel", "generate", source, "-p", name, "-o", "out", "--color", "never",
                        "--io-config", "io.toml"], check=True)
        exe = name + "-calculation"
        crate = Path("out") / name / exe
        main = crate / "src/main.rs"
        code = "fn main(){ for _ in 0..6 { let now=std::time::Instant::now();\n"
        prints = []
        for file in sorted(main.parent.glob("codcel_out_*.rs")):
            body = file.read_text()
            j = int(file.stem.split("_")[-1])
            item = re.search(r"pub fn codcel_\w+\(input_object: &(\w+)\)", body)[1]
            args = re.search(r"let output = codcel_\w+_with_format\(&\w+ \{([^}]*)\}", body)[1]
            code += (f"let v{j}={name}_calculation::{file.stem}::{file.stem}(std::hint::black_box("
                     f"&{name}_model::model_out_{j}::{item}{{{args}}})).map(|v|v.out_{j});\n")
            prints.append(f'println!("{j}\\t{{:?}}",v{j});')
        assert prints
        code += 'println!("ns\\t{}", now.elapsed().as_nanos());\n' + "\n".join(prints) + "}}"
    main.write_text(code)
    subprocess.run(["cargo", "build", "--quiet", "--offline", "--release", "-j", "1",
                    *(["--locked"] if engine == "rust" else [])], cwd=crate, check=True)
    shutil.copyfile(Path(os.environ["CARGO_TARGET_DIR"]) / "release" / exe, "bench")
    Path("bench").chmod(0o700)


def outputs(engine, tmp, targets, i):
    if engine == "excel_to_code":
        return [json.loads((tmp/f"out{n}.json").read_bytes()) for n in range(6)]
    rows = []
    for line in (Path.cwd() / "logs" / f"{engine}-{i}-run.log").read_text().splitlines():
        if "\t" not in line:
            continue
        j, value = line.split("\t", 1)
        if j == "ns":
            rows.append((int(value), {}))
            continue
        if not j.isdecimal():
            continue
        if engine == "rust":
            value = json.loads(value)
        else:
            if engine == "codcel":
                if not value.startswith("Ok("):
                    continue
                value = json.loads(value[3:-1])
            if re.fullmatch(r"-?\d+(\.\d+)?([Ee][+-]?\d+)?", value):
                value = float(value)
            elif value in ("true", "false"):
                value = value == "true"
            elif re.match(r"\d{4}-\d\d-\d\dT", value):
                from openpyxl.utils.datetime import to_excel, MAC_EPOCH, WINDOWS_EPOCH
                value = to_excel(datetime.fromisoformat(value).replace(tzinfo=None), MAC_EPOCH if i == 8 else WINDOWS_EPOCH)
        rows[-1][1][targets[int(j)]] = value
    return rows


if __name__ == "__main__":
    build(sys.argv[1], int(sys.argv[2]), Path(sys.argv[3]), Path(sys.argv[4]))
