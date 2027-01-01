        // {requests: [{command, params} | {method, params}]} -> [{ok} | {error}], all answered in this frame.
        "deskwork.batch" => {
            let Some(list) = p.get("requests").and_then(Json::as_array) else { return err("missing `requests`") };
            let mut replies = Vec::with_capacity(list.len());
            for q in list {
                let outcome = match q.get("method").and_then(Json::as_str) {
                    Some("deskwork.batch" | "ui.screenshot") => err("that can't be part of a batch"),
                    Some(m) => handle(app, ctx, m, q.get("params").unwrap_or(&Json::Null)),
                    None => handle(app, ctx, "engine.execute", q),
                };
                let mut reply = serde_json::Map::new();
                match outcome {
                    Outcome::Done(mut v) if v["ok"] == Json::Bool(true) => reply.insert("ok".into(), v["result"].take()),
                    Outcome::Done(mut v) => reply.insert("error".into(), v["error"].take()),
                    Outcome::Screenshot { .. } => reply.insert("error".into(), json!("that can't be part of a batch")),
                };
                replies.push(Json::Object(reply));
            }
            ok(Json::Array(replies))
        }
        // {do: "begin", label} ... {do: "end"}: what runs in between is one undo step. {do: "undo"} ends it by undoing it all.
        "deskwork.group" => {
            thread_local! { static OPEN: std::cell::RefCell<Option<gridcraft_engine::GroupToken>> = const { std::cell::RefCell::new(None) }; }
            let held = OPEN.with(|o| o.borrow_mut().take());
            let closed = match (held, p.get("do").and_then(Json::as_str)) {
                (Some(t), Some("undo")) => app.session.group_rollback(t).map(|_| false),
                (Some(t), _) => app.session.group_end(t),
                (None, _) => Ok(false),
            };
            match (closed, p.get("do").and_then(Json::as_str)) {
                (Err(e), _) => err(e),
                (Ok(_), Some("begin")) => match app.session.group_begin(p.get("label").and_then(Json::as_str).unwrap_or("Changes")) {
                    Ok(t) => { OPEN.with(|o| *o.borrow_mut() = Some(t)); ok(Json::Null) }
                    Err(e) => err(e),
                },
                (Ok(changed), _) => ok(json!({ "changed": changed })),
            }
        }
