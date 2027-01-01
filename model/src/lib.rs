//! One text request in, one text reply out, so the page needs no other knowledge of the engine.
#![forbid(unsafe_code)]
use gridcraft_dax::eval::{Evaluator, FilterContext};
use gridcraft_dax::pivot_table::PivotTable;
use gridcraft_dax::{DataModel, Measure, ModelColumn, ModelTable, Relationship, Scalar, TableValue, bind_formula, validate_model};
use serde::Deserialize;
use serde_json::{Value as Json, json};
use std::cell::RefCell;
use wasm_bindgen::prelude::wasm_bindgen;

thread_local! { static MODEL: RefCell<DataModel> = RefCell::new(DataModel::default()); }

#[derive(Deserialize)]
struct Column { name: String, kind: String, values: Vec<Json> }
#[derive(Deserialize)]
struct Table { name: String, columns: Vec<Column> }

/// The model's own type for each kind of column the page sends.
fn type_name(kind: &str) -> &'static str {
    match kind { "whole" => "Int64", "number" => "Double", "date" => "DateTime", "logical" => "Boolean", "currency" => "Currency", _ => "String" }
}
fn scalar(kind: &str, v: &Json) -> Scalar {
    match (kind, v) {
        (_, Json::Null) => Scalar::Blank,
        ("whole", Json::Number(n)) => n.as_i64().map_or_else(|| Scalar::Decimal(n.as_f64().unwrap_or(0.0)), Scalar::Integer),
        ("date", Json::Number(n)) => Scalar::DateTime(n.as_f64().unwrap_or(0.0)),
        ("currency", Json::Number(n)) => Scalar::Currency((n.as_f64().unwrap_or(0.0) * 10000.0).round() as i64),
        (_, Json::Number(n)) => Scalar::Decimal(n.as_f64().unwrap_or(0.0)),
        (_, Json::Bool(b)) => Scalar::Boolean(*b),
        (_, Json::String(s)) => Scalar::String(s.clone()),
        (_, other) => Scalar::String(other.to_string()),
    }
}
/// A plain JSON value, and the kind of column it suggests.
fn plain(v: &Scalar) -> (Json, Option<&'static str>) {
    match v {
        Scalar::Blank => (Json::Null, None),
        Scalar::Boolean(b) => (json!(b), Some("logical")),
        Scalar::Integer(n) => (json!(n), Some("whole")),
        Scalar::Currency(n) => (json!(*n as f64 / 10000.0), Some("currency")),
        Scalar::Decimal(n) => (if n.is_finite() { json!(n) } else { json!(if n.is_nan() { "NaN" } else { "Infinity" }) }, Some("number")),
        Scalar::DateTime(n) => (json!(n), Some("date")),
        Scalar::String(s) => (json!(s), Some("text")),
    }
}
fn grid(t: &TableValue) -> Json {
    let mut kinds: Vec<Option<&str>> = vec![None; t.columns.len()];
    let rows: Vec<Json> = t.rows.iter().map(|r| Json::Array(r.iter().enumerate().map(|(i, v)| { let (j, k) = plain(v); if let Some(slot) = kinds.get_mut(i) && slot.is_none() { *slot = k; } j }).collect())).collect();
    json!({ "headers": t.columns.iter().map(|c| c.name.clone()).collect::<Vec<_>>(), "kinds": kinds, "rows": rows })
}

/// Works out one formula over the whole model: a value, or a table.
fn evaluate(model: &DataModel, formula: &str) -> Result<Json, String> {
    let text = formula.trim().trim_start_matches('=').trim();
    let text = if text.len() > 8 && text.get(..8).is_some_and(|s| s.eq_ignore_ascii_case("evaluate")) { &text[8..] } else { text };
    let bound = bind_formula(model, &fill_gaps(text)).map_err(|e| e.to_string())?;
    let engine = Evaluator::new(model).map_err(|e| e.to_string())?;
    match engine.evaluate(&bound) {
        Ok(v) => Ok(json!({ "value": plain(&v).0, "kind": plain(&v).1 })),
        Err(first) => engine.evaluate_table(&bound).map(|t| json!({ "table": grid(&t) })).map_err(|_| first.to_string()),
    }
}

/// The parser has no rule for a value left out, as in `RANKX(t, [x], , ASC)`, so a blank goes in its place.
fn fill_gaps(formula: &str) -> String {
    let (mut out, mut quote, mut comma) = (String::with_capacity(formula.len()), None, false);
    for c in formula.chars() {
        match quote { Some(q) => { if c == q { quote = None; } } None => { if matches!(c, '"' | '\'') { quote = Some(c); } else if c == '[' { quote = Some(']'); } if c == ',' && comma { out.push_str("BLANK()"); } if !c.is_whitespace() { comma = c == ','; } } }
        out.push(c);
    }
    out
}

fn handle(request: &Json) -> Result<Json, String> {
    match request["do"].as_str().unwrap_or_default() {
        // {tables, relationships, measures} -> {measures: [{name, value | error}], problems: [text]}
        "set" => {
            let tables: Vec<Table> = serde_json::from_value(request["tables"].clone()).map_err(|e| e.to_string())?;
            let mut model = DataModel { tables: Vec::with_capacity(tables.len()), ..DataModel::default() };
            for t in tables {
                let rows = t.columns.iter().map(|c| c.values.len()).max().unwrap_or(0);
                model.tables.push(ModelTable {
                    name: t.name,
                    rows: (0..rows).map(|i| t.columns.iter().map(|c| c.values.get(i).map_or(Scalar::Blank, |v| scalar(&c.kind, v))).collect()).collect(),
                    columns: t.columns.iter().map(|c| ModelColumn { name: c.name.clone(), data_type: Some(type_name(&c.kind).into()) }).collect(),
                });
            }
            model.relationships = serde_json::from_value::<Vec<Relationship>>(request["relationships"].clone()).unwrap_or_default();
            let mut wanted: Vec<Measure> = serde_json::from_value(request["measures"].clone()).unwrap_or_default();
            for m in &mut wanted { m.formula = fill_gaps(&m.formula); }
            model.parse_formulas().map_err(|e| e.to_string())?;
            // Measures go in one at a time: one that's wrong is reported and left out, and the rest still work.
            let mut left = wanted.clone();
            let mut said: Vec<(String, String)> = Vec::new();
            loop {
                let before = left.len();
                let mut next = Vec::new();
                for m in left {
                    model.measures.push(m.clone());
                    let fine = model.parse_formulas().map_err(|e| e.to_string()).and_then(|()| bind_formula(&model, &m.formula).map(|_| ()).map_err(|e| e.to_string()));
                    if let Err(e) = fine { model.measures.pop(); said.retain(|(n, _)| *n != m.name); said.push((m.name.clone(), e)); next.push(m); }
                }
                if next.is_empty() || next.len() == before { break; }
                left = next;
            }
            model.parse_formulas().map_err(|e| e.to_string())?;
            let engine = Evaluator::new(&model).map_err(|e| e.to_string())?;
            let measures: Vec<Json> = wanted.iter().map(|m| {
                if !model.measures.iter().any(|x| x.name == m.name) { return json!({ "name": m.name, "error": said.iter().find(|(n, _)| *n == m.name).map_or("This measure couldn't be read.", |(_, e)| e) }); }
                match engine.evaluate_measure(&m.name, FilterContext::default()) { Ok(v) => json!({ "name": m.name, "value": plain(&v).0, "kind": plain(&v).1 }), Err(e) => json!({ "name": m.name, "error": e.to_string() }) }
            }).collect();
            let problems: Vec<Json> = validate_model(&model).findings.iter().take(20).map(|f| json!({ "text": f.message, "relationship": f.relationship, "severity": format!("{:?}", f.severity).to_lowercase() })).collect();
            let reply = json!({ "measures": measures, "problems": problems });
            drop(engine);
            MODEL.with(|m| *m.borrow_mut() = model);
            Ok(reply)
        }
        // {pivot: PivotTable} -> {headers, kinds, rows}
        "pivot" => MODEL.with(|m| {
            let pivot: PivotTable = serde_json::from_value(request["pivot"].clone()).map_err(|e| e.to_string())?;
            pivot.render(&m.borrow()).map(|t| grid(&t)).map_err(|e| e.to_string())
        }),
        "evaluate" => MODEL.with(|m| evaluate(&m.borrow(), request["formula"].as_str().unwrap_or_default())),
        other => Err(format!("unknown request {other}")),
    }
}
fn reply(r: Result<Json, String>) -> String { match r { Ok(v) => json!({ "ok": v }), Err(e) => json!({ "error": e }) }.to_string() }

#[wasm_bindgen]
pub fn call(request: &str) -> String {
    reply(serde_json::from_str::<Json>(request).map_err(|e| e.to_string()).and_then(|r| handle(&r)))
}
/// Reads the data model Excel keeps in `xl/model/item.data`: its tables with their rows, relationships and measures.
#[wasm_bindgen]
pub fn open(bytes: &[u8]) -> String {
    reply(gridcraft_dax::model_file::read_model(bytes).map_err(|e| e.to_string()).map(|d| {
        let kind = |t: &str| match t { "Int64" => "whole", "Double" => "number", "DateTime" => "date", "Boolean" => "logical", "Currency" => "currency", _ => "text" };
        json!({
            "tables": d.tables.iter().filter(|t| t.visible).map(|t| json!({ "name": t.name, "columns": t.columns.iter().map(|c| json!({ "name": c.name, "kind": kind(&c.data_type), "values": c.values.iter().map(|v| plain(v).0).collect::<Vec<_>>() })).collect::<Vec<_>>() })).collect::<Vec<_>>(),
            "relationships": d.relationships.iter().map(|r| json!({ "from_table": r.foreign_table, "from_column": r.foreign_column, "to_table": r.primary_table, "to_column": r.primary_column, "inactive": !r.active })).collect::<Vec<_>>(),
            "measures": d.measures.iter().map(|m| json!({ "table": m.table, "name": m.name, "formula": m.formula, "format": m.format })).collect::<Vec<_>>(),
        })
    }))
}
