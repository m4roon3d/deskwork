#!/usr/bin/env python3
"""Adds extra.rs to the DAX engine in a GridCraft checkout. usage: prepare.py GRIDCRAFT_DIR

The engine is by the ArtCraft team, MIT OR Apache-2.0. Each edit must match exactly once, so a new version can't be
built with half of them. The edits also let a row made of several tables' columns carry all of them as filters into a
measure; without that, a total over CROSSJOIN or SUMMARIZE would be wrong without saying so.
"""
import pathlib, shutil, sys
root = pathlib.Path(sys.argv[1]) / 'crates/dax/src'
shutil.copy(pathlib.Path(__file__).with_name('extra.rs'), root / 'eval/extra.rs')
p = root / 'eval.rs'; s = p.read_text()
for old, new in [
    ('mod support;', 'mod extra;\nmod support;'),
    ('    // visual\n];', '    Family { name: "extra", scalar: extra::call, table: extra::call_table },\n];'),
    ('            "CROSSJOIN" => {\n                let left', '            "CROSSJOIN" if false => {\n                let left'),
    ('''            }
        }
        filters
    }
''', '''            }
        }
        // A row without one home table names its columns in full: Table[Column].
        if let Some(frame) = ctx.rows.last().filter(|f| f.lineage.is_none()) {
            for (name, value) in frame.names.iter().zip(&frame.values) {
                if let Some((t, c)) = self.full_column(name) { filters.set(t, c, [ScalarKey::from(value)]); }
            }
        }
        filters
    }

    /// The model column a full name such as `Sales[Region]` means.
    fn full_column(&self, name: &str) -> Option<(usize, usize)> {
        let (table, column) = name.strip_suffix(']')?.split_once('[')?;
        let t = self.model.table_index(table)?;
        self.model.column_index(t, column).map(|c| (t, c))
    }
'''),
    ('''            return frame.get(column).cloned().ok_or_else(|| EvalError::new("row is out of range"));
        }
''', '''            return frame.get(column).cloned().ok_or_else(|| EvalError::new("row is out of range"));
        }
        for frame in ctx.rows.iter().rev().filter(|f| f.lineage.is_none()) {
            if let Some(i) = frame.names.iter().position(|n| self.full_column(n) == Some((table, column))) { return Ok(frame.values[i].clone()); }
        }
'''),
    ('self.names.iter().position(|candidate| candidate.eq_ignore_ascii_case(name))', 'self.names.iter().position(|candidate| candidate.eq_ignore_ascii_case(name) || candidate.strip_suffix(\']\').and_then(|c| c.split_once(\'[\')).is_some_and(|(_, c)| c.eq_ignore_ascii_case(name)))'),
]:
    if s.count(old) != 1: sys.exit(f'expected one match, found {s.count(old)}: {old[:80]!r}')
    s = s.replace(old, new)
p.write_text(s)
