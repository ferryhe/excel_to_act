use std::error::Error;
use std::fs;
use std::sync::Mutex;
use std::time::Instant;

use formualizer_common::{LiteralValue, SheetId};
use formualizer_eval::{CellRef, Coord};
use formualizer_eval::engine::live_edges::{ReadLog, ReadSink};
use formualizer_eval::engine::live_edges::RecordingContext;
use formualizer_eval::interpreter::Interpreter;
use formualizer_parse::parser;
use formualizer_workbook::backends::{NativeXlsxAdapter, XlsxPathSource};
use formualizer_workbook::{LoadStrategy, Workbook, WorkbookConfig};
use serde::Deserialize;
use serde_json::{json, Value};

#[derive(Deserialize)]
struct Coordinate {
    sheet: String,
    row: u32,
    column: u32,
}

#[derive(Deserialize)]
struct Target {
    id: String,
    #[serde(flatten)]
    position: Coordinate,
    formula: Option<String>,
}

#[derive(Deserialize)]
struct Edit {
    #[serde(flatten)]
    position: Coordinate,
    value: i64,
}

#[derive(Deserialize)]
struct Scenario {
    id: String,
    edits: Vec<Edit>,
}

#[derive(Deserialize)]
struct Workload {
    targets: Vec<Target>,
    scenarios: Vec<Scenario>,
}

#[derive(Default)]
struct Observations {
    reads: ReadLog,
    names: Mutex<Vec<String>>,
}

impl ReadSink for Observations {
    fn record_scalar(&self, sheet: SheetId, row: u32, column: u32) {
        self.reads.record_scalar(sheet, row, column);
    }

    fn record_rect(&self, sheet: SheetId, top: u32, left: u32, bottom: u32, right: u32) {
        self.reads.record_rect(sheet, top, left, bottom, right);
    }

    fn record_name(&self, name: &str) {
        self.names.lock().unwrap().push(name.to_owned());
    }
}

fn value_json(value: &LiteralValue) -> Value {
    match value {
        LiteralValue::Empty => Value::Null,
        LiteralValue::Int(number) => json!(number),
        LiteralValue::Number(number) => json!(number),
        LiteralValue::Text(text) => json!(text),
        LiteralValue::Boolean(flag) => json!(flag),
        LiteralValue::Array(rows) => json!(rows.iter().map(|row| {
            row.iter().map(value_json).collect::<Vec<_>>()
        }).collect::<Vec<_>>()),
        LiteralValue::Error(error) => json!({"excel_error": error.kind.to_string()}),
        other => json!({"unhandled_probe_type": format!("{other:?}")}),
    }
}

fn inspect_target(workbook: &Workbook, target: &Target) -> Value {
    let Some(formula) = &target.formula else {
        return json!({"id": target.id, "status": "no_formula_text_at_target"});
    };
    let location = &target.position;
    let engine = workbook.engine();
    let sheet = engine.sheet_id(&location.sheet).unwrap();
    let owner = CellRef::new(sheet, Coord::from_excel(location.row, location.column, true, true));
    let observed = Observations::default();
    let context = RecordingContext::new(engine, &observed);
    let interpreter = Interpreter::new_with_cell(&context, &location.sheet, owner);
    let parsed = parser::parse(formula).unwrap();
    let result = interpreter.evaluate_ast(&parsed)
        .map(|value| value.into_literal())
        .unwrap_or_else(LiteralValue::Error);
    let rects: Vec<_> = observed.reads.take().into_iter().map(|(sheet, t, l, b, r)| {
        json!([engine.sheet_name(sheet), t, l, b, r])
    }).collect();
    json!({"id": target.id, "formula": formula, "result": value_json(&result),
        "rectangles_zero_based_inclusive": rects, "folded_names": observed.names.into_inner().unwrap()})
}

fn main() -> Result<(), Box<dyn Error>> {
    let arguments: Vec<String> = std::env::args().collect();
    let [_, path, spec, mode] = arguments.as_slice() else {
        return Err("expected WORKBOOK SPEC plain|read|delta".into());
    };
    let workload: Workload = serde_json::from_slice(&fs::read(spec)?)?;
    let start = Instant::now();
    let input = NativeXlsxAdapter::open_path_with_source(path, XlsxPathSource::SharedFile)?;
    let mut workbook = Workbook::from_reader(input, LoadStrategy::EagerAll, WorkbookConfig::ephemeral())?;
    let load_seconds = start.elapsed().as_secs_f64();
    let destinations: Vec<_> = workload.targets.iter().map(|target| {
        let p = &target.position;
        (p.sheet.as_str(), p.row, p.column)
    }).collect();
    let mut results = Vec::new();
    for scenario in &workload.scenarios {
        let start = Instant::now();
        for edit in &scenario.edits {
            let p = &edit.position;
            workbook.set_value(&p.sheet, p.row, p.column, LiteralValue::Int(edit.value))?;
        }
        let (values, delta) = match mode.as_str() {
            "plain" | "read" => (workbook.evaluate_cells(&destinations)?, Value::Null),
            "delta" => {
                let (values, delta) = workbook.evaluate_cells_with_target_delta(&destinations)?;
                let regions: Vec<_> = delta.records.iter().map(|record| {
                    let (t, l, b, r) = record.bounds();
                    json!([workbook.engine().sheet_name(record.sheet_id()), t, l, b, r])
                }).collect();
                (values, json!(regions))
            }
            _ => return Err("invalid mode".into()),
        };
        let engine_seconds = start.elapsed().as_secs_f64();
        let reads: Vec<_> = if mode == "read" {
            workload.targets.iter().map(|target| inspect_target(&workbook, target)).collect()
        } else {
            Vec::new()
        };
        results.push(json!({"scenario": scenario.id,
            "engine_seconds": engine_seconds, "complete_call_seconds": start.elapsed().as_secs_f64(),
            "values": values.iter().map(value_json).collect::<Vec<_>>(),
            "reads": reads, "changed_regions_zero_based_inclusive": delta}));
    }
    println!("{}", json!({"load_seconds": load_seconds, "scenarios": results}));
    Ok(())
}
