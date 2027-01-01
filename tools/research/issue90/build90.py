"""Build locked release binaries around the exact Issue #88 generated evaluator."""

import argparse
import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import sys
import sysconfig
import time

from workload90 import HERE
from design import digest
from measure88 import read, write
from rust_build import generation_inputs, source


def build(prepared, reuse_extension_from=None):
    sys.path.insert(0, str(HERE.parents[2] / "tests"))
    project = prepared / "issue90-rust"
    binaries = prepared / "binaries"
    src = project / "src"
    src.mkdir(parents=True, exist_ok=True)
    binaries.mkdir(exist_ok=True)
    started = time.perf_counter()
    generated = source(prepared)
    marker = "use serde_json::{json, Value as JsonValue};"
    if generated.count(marker) != 1:
        raise ValueError("Issue #88 generated evaluator boundary changed")
    formulas = generated.split(marker)[0]
    filenames = ["Cargo.toml", "Cargo.lock", "parallel.rs", "extension.rs", "subprocess.rs"]
    shutil.copyfile(HERE / "Cargo.toml", project / "Cargo.toml")
    shutil.copyfile(HERE / "Cargo.lock", project / "Cargo.lock")
    shutil.copyfile(HERE / "parallel.rs", src / "parallel.rs")
    for source_name, target in (("extension.rs", "lib.rs"), ("subprocess.rs", "main.rs")):
        (src / target).write_text(formulas + (HERE / source_name).read_text(encoding="utf-8-sig"),
                                  encoding="utf-8", newline="\n")
    generation_seconds = time.perf_counter() - started
    command = ["cargo", "build", "--release", "--locked"]
    if reuse_extension_from is not None:
        original = read(reuse_extension_from / "rust-build.json")
        if original.get("extension_suffix") != sysconfig.get_config_var("EXT_SUFFIX"):
            raise ValueError("Rebuild the PyO3 extension for this Python ABI")
        command += ["--bin", "issue90-subprocess"]
    env = {**os.environ, "PYO3_PYTHON": sys.executable, "PYO3_BUILD_EXTENSION_MODULE": "1"}
    started = time.perf_counter()
    with (project / "build.log").open("wb") as log:
        subprocess.run(command, cwd=project, env=env, stdout=log, stderr=subprocess.STDOUT, check=True)
    build_seconds = time.perf_counter() - started
    windows = sys.platform == "win32"
    suffix = ".exe" if windows else ""
    library = "_issue90_rust.dll" if windows else "lib_issue90_rust.so"
    release = project / "target/release"
    extension = "_issue90_rust.pyd" if windows else "_issue90_rust.so"
    executable = f"issue90-subprocess{suffix}"
    evaluator_sha = hashlib.sha256(formulas.encode()).hexdigest()
    source_files = {name: digest(HERE / name) for name in filenames}
    extension_source = release / library
    if reuse_extension_from is not None:
        extension_source = reuse_extension_from / extension
        if (original["profile"] != "release" or original["artifacts"][extension] != digest(extension_source)
                or original["issue88_evaluator_sha256"] != evaluator_sha
                or any(original["source_files"][name] != source_files[name] for name in filenames[:-1])):
            raise ValueError("Original PyO3 release or its sources differ")
    shutil.copyfile(extension_source, binaries / extension)
    shutil.copyfile(release / executable, binaries / executable)
    write(
        binaries / "rust-build.json",
        {
            "command": command,
            "profile": "release",
            "generation_seconds": generation_seconds,
            "extension_suffix": sysconfig.get_config_var("EXT_SUFFIX"),
            "build_seconds": build_seconds,
            "rustc": subprocess.check_output(["rustc", "-vV"], text=True).strip(),
            "cargo": subprocess.check_output(["cargo", "-V"], text=True).strip(),
            "generation_inputs": generation_inputs(prepared),
            "source_files": source_files,
            "issue88_evaluator_sha256": evaluator_sha,
            "extension_reused": reuse_extension_from is not None,
            "artifacts": {name: digest(binaries / name) for name in (extension, executable)},
        },
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("prepared", type=Path)
    parser.add_argument("--reuse-extension-from", type=Path,
                        help="reuse the verified release extension from a previous binaries directory")
    args = parser.parse_args()
    build(args.prepared.resolve(), args.reuse_extension_from)
