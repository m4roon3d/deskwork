//! Lets the tests talk to the spreadsheet engine without a browser: one JSON request per line in, one reply per line out.
//! Copy it to crates/engine/examples/ in the GridCraft source and run `cargo build --release -p gridcraft-engine --example stdio`.
use gridcraft_engine::{GroupToken, Session};
use serde_json::{Value as Json, json};
use std::io::{BufRead, Write};
fn run(s: &mut Session, g: &mut Option<GroupToken>, method: &str, p: &Json) -> Result<Json, String> {
    let e = |e: gridcraft_engine::EngineError| e.to_string();
    match method {
        "engine.execute" => s.execute_headless(p["command"].as_str().unwrap_or(""), p.get("params").cloned().filter(|v| !v.is_null()).unwrap_or(json!({}))).map_err(e),
        "deskwork.batch" => Ok(Json::Array(p["requests"].as_array().cloned().unwrap_or_default().iter().map(|r| match run(s, g, r["method"].as_str().unwrap_or("engine.execute"), if r["method"].is_string() { &r["params"] } else { r }) { Ok(v) => json!({"ok": v}), Err(x) => json!({"error": x}) }).collect())),
        "deskwork.group" => { match p["do"].as_str() { Some("begin") => *g = Some(s.group_begin(p["label"].as_str().unwrap_or("Macro")).map_err(e)?), Some("end") => if let Some(t) = g.take() { s.group_end(t).map_err(e)?; }, _ => if let Some(t) = g.take() { s.group_rollback(t).map_err(e)?; } }; Ok(Json::Null) }
        m => s.execute_headless(m, p.clone()).map_err(e),
    }
}
fn main() {
    let (mut s, mut g) = (Session::new(), None);
    let mut out = std::io::stdout().lock();
    for line in std::io::stdin().lock().lines() {
        let Ok(line) = line else { break };
        let Ok(q) = serde_json::from_str::<Json>(&line) else { continue };
        let r = run(&mut s, &mut g, q["method"].as_str().unwrap_or(""), &q["params"]);
        let _ = writeln!(out, "{}", match r { Ok(v) => json!({"id": q["id"], "result": v}), Err(e) => json!({"id": q["id"], "error": e}) });
        let _ = out.flush();
    }
}
