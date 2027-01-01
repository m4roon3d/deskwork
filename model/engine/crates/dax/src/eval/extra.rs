//! Functions people use in Power Pivot that the engine's catalogue lists but doesn't work out yet.
//! Added to the engine's source by `prepare.py`, as one more family in its dispatch table.
use super::support::frame_for;
use super::*;

pub(crate) fn call(ev: &Evaluator<'_>, name: &str, args: &[BoundExpr], ctx: &mut Context) -> Option<Result<Scalar, EvalError>> {
    let name = name.to_ascii_uppercase();
    Some(match name.as_str() {
        "RANKX" => rankx(ev, args, ctx),
        "CONCATENATEX" => concatenatex(ev, args, ctx),
        "LOOKUPVALUE" => lookup(ev, args, ctx),
        "FORMAT" => (|| { let v = need(ev, args, 0, ctx)?; let f = need(ev, args, 1, ctx)?.to_text(); Ok(Scalar::String(format_value(&v, &f))) })(),
        "MEDIAN" | "STDEV.P" | "STDEV.S" | "VAR.P" | "VAR.S" | "PERCENTILE.INC" | "PERCENTILE.EXC" | "GEOMEAN" => column_numbers(ev, args, ctx).and_then(|v| spread(&name, v, ev, args, 1, ctx)),
        "MEDIANX" | "STDEVX.P" | "STDEVX.S" | "VARX.P" | "VARX.S" | "PERCENTILEX.INC" | "PERCENTILEX.EXC" | "GEOMEANX" => each(ev, args, 0, 1, ctx).and_then(|v| spread(&name.replacen('X', "", 1), numbers(&v), ev, args, 2, ctx)),
        "TRIM" => need(ev, args, 0, ctx).map(|v| if v.is_blank() { v } else { Scalar::String(v.to_text().split(' ').filter(|w| !w.is_empty()).collect::<Vec<_>>().join(" ")) }),
        "REPLACE" => (|| { let t: Vec<char> = need(ev, args, 0, ctx)?.to_text().chars().collect(); let at = (number(ev, args, 1, ctx)?.max(1.0) as usize - 1).min(t.len()); let end = (at + number(ev, args, 2, ctx)?.max(0.0) as usize).min(t.len()); let new = need(ev, args, 3, ctx)?.to_text(); Ok(Scalar::String(t[..at].iter().collect::<String>() + &new + &t[end..].iter().collect::<String>())) })(),
        "COMBINEVALUES" => (|| { let by = need(ev, args, 0, ctx)?.to_text(); let parts = (1..args.len()).map(|i| need(ev, args, i, ctx).map(|v| v.to_text())).collect::<Result<Vec<_>, _>>()?; Ok(Scalar::String(parts.join(&by))) })(),
        "UNICODE" => need(ev, args, 0, ctx).map(|v| v.to_text().chars().next().map_or(Scalar::Blank, |c| Scalar::Integer(c as i64))),
        "FIRSTNONBLANKVALUE" | "LASTNONBLANKVALUE" => nonblank(ev, &name, args, ctx).map(|t| t.rows.first().and_then(|r| r.get(1)).cloned().unwrap_or(Scalar::Blank)),
        "FIRSTNONBLANK" | "LASTNONBLANK" => nonblank(ev, &name, args, ctx).map(|t| t.rows.first().and_then(|r| r.first()).cloned().unwrap_or(Scalar::Blank)),
        "CONTAINSROW" => (|| { let t = ev.eval_table(args.first().ok_or_else(|| EvalError::new("CONTAINSROW needs a table"))?, ctx)?; let want = (1..args.len()).map(|i| need(ev, args, i, ctx).map(|v| distinct_key(&v))).collect::<Result<Vec<_>, _>>()?; Ok(Scalar::Boolean(t.rows.iter().any(|r| r.iter().map(distinct_key).collect::<Vec<_>>() == want))) })(),
        _ => return None,
    })
}

pub(crate) fn call_table(ev: &Evaluator<'_>, name: &str, args: &[BoundExpr], ctx: &mut Context) -> Option<Result<TableValue, EvalError>> {
    let name = name.to_ascii_uppercase();
    Some(match name.as_str() {
        "SUMMARIZE" => summarize(ev, args, ctx),
        "CROSSJOIN" => crossjoin(ev, args, ctx),
        "FIRSTNONBLANK" | "LASTNONBLANK" => nonblank(ev, &name, args, ctx).map(|t| { let lineage = t.lineage; TableValue::new(t.columns.into_iter().take(1).collect(), t.rows.into_iter().map(|r| r.into_iter().take(1).collect()).collect()).with_lineage_if(lineage) }),
        "GENERATESERIES" => (|| {
            let (a, b) = (number(ev, args, 0, ctx)?, number(ev, args, 1, ctx)?); let by = if args.len() > 2 { number(ev, args, 2, ctx)? } else { 1.0 };
            if by <= 0.0 { return Err(EvalError::new("GENERATESERIES needs a step above zero")); } let n = ((b - a) / by + 1e-9).floor(); if n > 1e6 { return Err(EvalError::new("GENERATESERIES would make too many rows")); }
            let whole = a.fract() == 0.0 && by.fract() == 0.0; Ok(TableValue::new(vec![TableColumn { name: "Value".into() }], (0..=(n as i64)).filter(|_| n >= 0.0).map(|i| { let v = a + by * i as f64; vec![if whole { Scalar::Integer(v as i64) } else { Scalar::Decimal(v) }] }).collect()))
        })(),
        _ => return None,
    })
}

fn need(ev: &Evaluator<'_>, args: &[BoundExpr], i: usize, ctx: &mut Context) -> Result<Scalar, EvalError> { ev.eval(args.get(i).ok_or_else(|| EvalError::new("the function needs another value"))?, ctx) }
fn number(ev: &Evaluator<'_>, args: &[BoundExpr], i: usize, ctx: &mut Context) -> Result<f64, EvalError> { let v = need(ev, args, i, ctx)?; if v.is_blank() { return Ok(0.0); } v.to_number().ok_or_else(|| EvalError::new("a number was expected")) }
/// One expression worked out for every row of a table.
fn each(ev: &Evaluator<'_>, args: &[BoundExpr], table: usize, expr: usize, ctx: &mut Context) -> Result<Vec<Scalar>, EvalError> {
    let t = ev.eval_table(args.get(table).ok_or_else(|| EvalError::new("the function needs a table"))?, ctx)?;
    let e = args.get(expr).ok_or_else(|| EvalError::new("the function needs an expression"))?;
    t.rows.iter().map(|r| { ctx.rows.push(frame_for(ev, &t, r)); let v = ev.eval(e, ctx); ctx.rows.pop(); v }).collect()
}
fn numbers(v: &[Scalar]) -> Vec<f64> { v.iter().filter(|x| x.is_numeric()).filter_map(Scalar::to_number).collect() }
fn column_numbers(ev: &Evaluator<'_>, args: &[BoundExpr], ctx: &mut Context) -> Result<Vec<f64>, EvalError> { ev.column_values(args.first().ok_or_else(|| EvalError::new("the function needs a column"))?, ctx).map(|v| numbers(&v)) }

fn spread(name: &str, mut v: Vec<f64>, ev: &Evaluator<'_>, args: &[BoundExpr], k_at: usize, ctx: &mut Context) -> Result<Scalar, EvalError> {
    let n = v.len() as f64; if v.is_empty() { return Ok(Scalar::Blank); }
    v.sort_by(f64::total_cmp);
    let at = |p: f64| { let i = p.floor() as usize; let a = v[i.min(v.len() - 1)]; let b = v[(i + 1).min(v.len() - 1)]; a + (b - a) * p.fract() };
    if name == "MEDIAN" { return Ok(Scalar::Decimal(at((n - 1.0) / 2.0))); }
    if name == "GEOMEAN" { return Ok(Scalar::Decimal((v.iter().map(|x| x.ln()).sum::<f64>() / n).exp())); }
    if name.starts_with("PERCENTILE") {
        let k = number(ev, args, k_at, ctx)?;
        if name.ends_with("INC") { if !(0.0..=1.0).contains(&k) { return Err(EvalError::new("the percentile must be from 0 to 1")); } return Ok(Scalar::Decimal(at(k * (n - 1.0)))); }
        let p = k * (n + 1.0); if p < 1.0 || p > n { return Err(EvalError::new("there aren't enough values for that percentile")); } return Ok(Scalar::Decimal(at(p - 1.0)));
    }
    let sample = name.ends_with(".S"); if sample && v.len() < 2 { return Ok(Scalar::Blank); }
    let mean = v.iter().sum::<f64>() / n; let var = v.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / if sample { n - 1.0 } else { n };
    Ok(Scalar::Decimal(if name.starts_with("STDEV") { var.sqrt() } else { var }))
}

fn rankx(ev: &Evaluator<'_>, args: &[BoundExpr], ctx: &mut Context) -> Result<Scalar, EvalError> {
    // The value being ranked is worked out where the measure is, not in the table's rows.
    let mine = match args.get(2) { Some(BoundExpr::Call { spec, .. }) if spec.name == "BLANK" => need(ev, args, 1, ctx)?, Some(e) => ev.eval(e, ctx)?, None => need(ev, args, 1, ctx)? };
    let up = match args.get(3) { None => false, Some(BoundExpr::Keyword(w)) => w.eq_ignore_ascii_case("ASC"), Some(e) => ev.eval(e, ctx)?.to_number().is_some_and(|n| n != 0.0) };
    let dense = matches!(args.get(4), Some(BoundExpr::Keyword(w)) if w.eq_ignore_ascii_case("DENSE"));
    let all = each(ev, args, 0, 1, ctx)?;
    let value = |v: &Scalar| if v.is_blank() { Scalar::Integer(0) } else { v.clone() };
    let me = value(&mine);
    let ahead = all.iter().map(value).filter(|v| v.compare(&me) == Some(if up { Ordering::Less } else { Ordering::Greater }));
    let n = if dense { ahead.map(|v| distinct_key(&v)).collect::<BTreeSet<_>>().len() } else { ahead.count() };
    Ok(Scalar::Integer(n as i64 + 1))
}

fn concatenatex(ev: &Evaluator<'_>, args: &[BoundExpr], ctx: &mut Context) -> Result<Scalar, EvalError> {
    let text = each(ev, args, 0, 1, ctx)?; let by = if args.len() > 2 { need(ev, args, 2, ctx)?.to_text() } else { String::new() };
    let mut order: Vec<usize> = (0..text.len()).collect(); let (mut keys, mut down, mut i) = (Vec::new(), Vec::new(), 3);
    while i < args.len() { keys.push(each(ev, args, 0, i, ctx)?); down.push(match args.get(i + 1) { Some(BoundExpr::Keyword(w)) => w.eq_ignore_ascii_case("DESC"), _ => false }); i += 2; }
    order.sort_by(|a, b| { let row = |r: usize| keys.iter().map(|k| k[r].clone()).collect::<Vec<_>>(); compare_order_keys(&row(*a), &row(*b), &down) });
    if text.is_empty() { return Ok(Scalar::Blank); }
    Ok(Scalar::String(order.iter().map(|r| text[*r].to_text()).collect::<Vec<_>>().join(&by)))
}

fn lookup(ev: &Evaluator<'_>, args: &[BoundExpr], ctx: &mut Context) -> Result<Scalar, EvalError> {
    let (table, result) = args.first().and_then(|a| ev.resolve_column(a)).ok_or_else(|| EvalError::new("LOOKUPVALUE starts with the column to return"))?;
    let pairs = (args.len() - 1) / 2; let other = if args.len() % 2 == 0 { Some(need(ev, args, args.len() - 1, ctx)?) } else { None };
    let mut want = Vec::new();
    for p in 0..pairs { let (t, c) = ev.resolve_column(&args[1 + p * 2]).ok_or_else(|| EvalError::new("LOOKUPVALUE searches columns"))?; if t != table { return Err(EvalError::new("LOOKUPVALUE can search only the table it returns from, here")); } want.push((c, need(ev, args, 2 + p * 2, ctx)?)); }
    let mut found: Option<Scalar> = None;
    for row in &ev.model().tables[table].rows {
        if want.iter().all(|(c, v)| row.get(*c).is_some_and(|x| x.is_blank() && v.is_blank() || x.compare(v) == Some(Ordering::Equal))) {
            let v = row.get(result).cloned().unwrap_or(Scalar::Blank);
            match &found { Some(f) if distinct_key(f) != distinct_key(&v) => return other.ok_or_else(|| EvalError::new("LOOKUPVALUE found more than one value")), _ => found = Some(v) }
        }
    }
    Ok(found.or(other).unwrap_or(Scalar::Blank))
}

fn nonblank(ev: &Evaluator<'_>, name: &str, args: &[BoundExpr], ctx: &mut Context) -> Result<TableValue, EvalError> {
    let column = args.first().ok_or_else(|| EvalError::new("the function needs a column"))?; let (t, c) = ev.resolve_column(column).ok_or_else(|| EvalError::new("the function needs a column"))?;
    let mut values = ev.column_values(column, ctx)?; let mut seen = BTreeSet::new(); values.retain(|v| seen.insert(distinct_key(v)));
    values.sort_by(|a, b| compare_order_keys(std::slice::from_ref(a), std::slice::from_ref(b), &[name.starts_with("LAST")]));
    let names = vec![TableColumn { name: ev.model().tables[t].columns[c].name.clone() }, TableColumn { name: "Result".into() }];
    for v in values {
        // Both functions look at the column alone, so the expression sees one value of it at a time.
        let one = TableValue::new(names[..1].to_vec(), vec![vec![v.clone()]]).with_lineage(t); ctx.rows.push(frame_for(ev, &one, &one.rows[0]));
        let saved = ctx.filters.clone(); ctx.filters = ev.transitioned_filters(ctx); let r = args.get(1).map_or(Ok(Scalar::Integer(1)), |e| ev.eval(e, ctx)); ctx.filters = saved; ctx.rows.pop();
        let r = r?; if !r.is_blank() { return Ok(TableValue::new(names, vec![vec![v, r]]).with_lineage(t)); }
    }
    Ok(TableValue::new(names, Vec::new()).with_lineage(t))
}

/// `Table[Column]`, so a result made of several tables' columns still says where each came from.
fn full_name(ev: &Evaluator<'_>, t: usize, c: usize) -> String { let m = &ev.model().tables[t]; format!("{}[{}]", m.name, m.columns[c].name) }
fn summarize(ev: &Evaluator<'_>, args: &[BoundExpr], ctx: &mut Context) -> Result<TableValue, EvalError> {
    let source = args.first().ok_or_else(|| EvalError::new("SUMMARIZE needs a table"))?; let rows = ev.eval_table(source, ctx)?;
    let mut by = Vec::new(); let mut i = 1; while let Some(at) = args.get(i).and_then(|a| ev.resolve_column(a)) { by.push((at, &args[i])); i += 1; }
    let mut more = Vec::new(); while i + 1 < args.len() { let BoundExpr::Literal(Literal::String(n)) = &args[i] else { return Err(EvalError::new("SUMMARIZE needs a name in quotes before each expression")) }; more.push((n.clone(), &args[i + 1])); i += 2; }
    if i < args.len() { return Err(EvalError::new("SUMMARIZE can take columns, and names with expressions. ROLLUP isn't available here yet.")); }
    let (mut seen, mut out) = (BTreeSet::new(), Vec::new());
    for r in &rows.rows {
        ctx.rows.push(frame_for(ev, &rows, r));
        let key: Result<Vec<Scalar>, EvalError> = by.iter().map(|((t, _), e)| if rows.lineage == Some(*t) || rows.lineage.is_none() { ev.eval(e, ctx) } else { ev.related(Some(e), ctx) }).collect();
        ctx.rows.pop(); let key = key?; if seen.insert(key.iter().map(distinct_key).collect::<Vec<_>>()) { out.push(key); }
    }
    for key in &mut out {
        let mut filters = ctx.filters.clone(); for (((t, c), _), v) in by.iter().zip(key.iter()) { filters.set(*t, *c, [ScalarKey::from(v)]); }
        let mut inner = Context { filters, rows: Vec::new(), vars: ctx.vars.clone(), grouping_scope: Some(by.iter().map(|(at, _)| *at).collect()) };
        for (_, e) in &more { key.push(ev.eval(e, &mut inner)?); }
    }
    let same = by.first().map(|((t, _), _)| *t).filter(|t| by.iter().all(|((x, _), _)| x == t));
    let columns = by.iter().map(|((t, c), _)| TableColumn { name: if same.is_some() { ev.model().tables[*t].columns[*c].name.clone() } else { full_name(ev, *t, *c) } }).chain(more.iter().map(|(n, _)| TableColumn { name: n.clone() })).collect();
    Ok(TableValue::new(columns, out).with_lineage_if(same))
}
fn crossjoin(ev: &Evaluator<'_>, args: &[BoundExpr], ctx: &mut Context) -> Result<TableValue, EvalError> {
    let mut out = TableValue::new(Vec::new(), vec![Vec::new()]);
    for a in args {
        let t = ev.eval_table(a, ctx)?; if out.rows.len().saturating_mul(t.rows.len()) > 2_000_000 { return Err(EvalError::new("CROSSJOIN would make too many rows")); }
        out.columns.extend(t.columns.iter().map(|c| TableColumn { name: t.lineage.and_then(|l| ev.model().column_index(l, &c.name).map(|i| full_name(ev, l, i))).unwrap_or_else(|| c.name.clone()) }));
        out.rows = out.rows.iter().flat_map(|l| t.rows.iter().map(|r| l.iter().chain(r).cloned().collect())).collect();
    }
    Ok(out)
}

// ---- FORMAT
const MONTHS: [&str; 12] = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS: [&str; 7] = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
fn grouped(digits: &str) -> String { let n = digits.len(); digits.chars().enumerate().flat_map(|(i, c)| (i > 0 && (n - i) % 3 == 0).then_some(',').into_iter().chain([c])).collect() }
/// A number in one section of a custom format, such as `#,##0.00` or `0.0%`.
fn number_text(v: f64, f: &str) -> String {
    let (mut before, mut after, mut body, mut seen) = (String::new(), String::new(), String::new(), false); let mut it = f.chars().peekable();
    while let Some(c) = it.next() {
        match c {
            '0' | '#' | '.' | ',' if !seen || after.is_empty() => { seen = true; body.push(c); }
            '"' => { let t: String = it.by_ref().take_while(|x| *x != '"').collect(); if seen { after += &t } else { before += &t } }
            '\\' => if let Some(x) = it.next() { if seen { after.push(x) } else { before.push(x) } },
            _ => if seen { after.push(c) } else { before.push(c) },
        }
    }
    if !seen { return before; }
    let scale = body.chars().rev().take_while(|c| *c == ',').count(); let body = body.trim_end_matches(','); let v = v.abs() * if f.contains('%') { 100.0 } else { 1.0 } / 1000f64.powi(scale as i32);
    let (whole, frac) = body.split_once('.').unwrap_or((body, "")); let (most, least) = (frac.len(), frac.trim_end_matches('#').len());
    let t = format!("{:.*}", most, round_to(v, most as i32)); let (w, d) = t.split_once('.').unwrap_or((&t, "")); let mut d = d.to_string(); while d.len() > least && d.ends_with('0') { d.pop(); }
    let places = whole.chars().filter(|c| *c == '0').count(); let w = if places == 0 && w == "0" { String::new() } else { format!("{w:0>places$}") };
    format!("{before}{}{}{d}{after}", if whole.contains(',') { grouped(&w) } else { w }, if d.is_empty() { "" } else { "." })
}
fn date_text(n: f64, f: &str) -> String {
    let (y, m, d) = date_parts(n); let secs = (n.rem_euclid(1.0) * 86400.0).round() as i64; let (h, mi, s) = (secs / 3600 % 24, secs / 60 % 60, secs % 60); let day = (n.floor() as i64 - 1).rem_euclid(7) as usize;
    let half = f.to_ascii_lowercase().contains("am/pm") || f.to_ascii_lowercase().contains("tt"); let (mut out, c, mut i, mut hour) = (String::new(), f.chars().collect::<Vec<_>>(), 0, false);
    while i < c.len() {
        let rest: String = c[i..].iter().take(5).collect::<String>().to_ascii_lowercase(); let k = c[i].to_ascii_lowercase(); let mut n = 1; while i + n < c.len() && c[i + n].to_ascii_lowercase() == k { n += 1; }
        if rest == "am/pm" { out += if h < 12 { "AM" } else { "PM" }; i += 5; continue; } if c[i] == '"' { i += 1; while i < c.len() && c[i] != '"' { out.push(c[i]); i += 1; } i += 1; continue; } if c[i] == '\\' { if let Some(x) = c.get(i + 1) { out.push(*x); } i += 2; continue; }
        let pad = |v: i64| if n > 1 { format!("{v:02}") } else { v.to_string() };
        match k {
            'y' => out += &if n > 2 { format!("{y:04}") } else { format!("{:02}", y % 100) },
            'm' if hour && n < 3 => out += &pad(mi), 'n' => out += &pad(mi),
            'm' => out += &match n { 1 | 2 => pad(m), 3 => MONTHS[m as usize - 1][..3].to_string(), _ => MONTHS[m as usize - 1].to_string() },
            'd' => out += &match n { 1 | 2 => pad(d), 3 => DAYS[day][..3].to_string(), _ => DAYS[day].to_string() },
            'h' => { out += &pad(if half { (h + 11) % 12 + 1 } else { h }); } 's' => out += &pad(s), 'q' => out += &((m + 2) / 3).to_string(), 't' if n == 2 => out += if h < 12 { "AM" } else { "PM" },
            _ => out.extend(std::iter::repeat_n(c[i], n)),
        }
        hour = k == 'h' || hour && !k.is_ascii_alphabetic(); i += n;
    }
    out
}
fn format_value(v: &Scalar, f: &str) -> String {
    if v.is_blank() { return String::new(); } let name = f.trim().to_ascii_lowercase(); let n = v.to_number();
    let Some(x) = n.filter(|_| !matches!(v, Scalar::String(_))) else { return v.to_text() };
    if let Some(t) = match name.as_str() { "true/false" => Some(("True", "False")), "yes/no" => Some(("Yes", "No")), "on/off" => Some(("On", "Off")), _ => None } { return if x != 0.0 { t.0 } else { t.1 }.to_string(); }
    if let Some(d) = match name.as_str() { "short date" => Some("d/m/yyyy"), "long date" => Some("dddd, d mmmm yyyy"), "medium date" => Some("dd-mmm-yy"), "general date" => Some("d/m/yyyy h:nn:ss am/pm"), "short time" => Some("hh:nn"), "medium time" => Some("hh:nn am/pm"), "long time" => Some("h:nn:ss am/pm"), _ => None } { return date_text(x, d); }
    let f = match name.as_str() { "general number" | "" => return v.to_text(), "currency" => "$#,##0.00;($#,##0.00)", "fixed" => "0.00", "standard" => "#,##0.00", "percent" => "0.00%", "scientific" => return format!("{x:.2E}"), _ => f };
    let plain: String = { let mut q = false; f.chars().filter(|c| { if *c == '"' { q = !q; } !q }).collect() };
    if matches!(v, Scalar::DateTime(_)) || !plain.contains(['0', '#']) && plain.to_ascii_lowercase().contains(['y', 'd', 'm', 'h', 's', 'q']) { return date_text(x, f); }
    let parts: Vec<&str> = f.split(';').collect(); match parts.as_slice() { [_, neg, ..] if x < 0.0 && !neg.is_empty() => number_text(x, neg), [_, _, zero, ..] if x == 0.0 => number_text(x, zero), _ => { let t = number_text(x, parts[0]); if x < 0.0 && t.chars().any(|c| ('1'..='9').contains(&c)) { format!("-{t}") } else { t } } }
}
