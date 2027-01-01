//! The same calls over stdio, for the tests: one JSON request a line. {"open": path} reads a model file.
use std::io::{BufRead, Write};
fn main() {
    let mut out = std::io::stdout().lock();
    for line in std::io::stdin().lock().lines().map_while(Result::ok) {
        let path = serde_json::from_str::<serde_json::Value>(&line).ok().and_then(|v| v["open"].as_str().map(String::from));
        let _ = writeln!(out, "{}", path.map_or_else(|| deskwork_model::call(&line), |p| deskwork_model::open(&std::fs::read(p).unwrap_or_default())));
        let _ = out.flush();
    }
}
