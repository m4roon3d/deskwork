// Runs one macro from start to finish, as a single step that Undo takes back.
import { createInterpreter } from 'vba-interpreter';
import { MemoryFileSystem, browserPlatform } from 'vba-interpreter/browser';
import { EMPTY } from 'vba-interpreter/runtime';
import { createExcel } from './excel.js';

const clean = (modules) => modules.filter((m) => m.kind !== 'form').map((m) => ({ ...m, source: m.source.replace(/\r?\n|\r/g, '\r\n') }));
/** Stands in for the workbook while the code is only being looked at, so Range, Worksheets and the like are known names. */
const anything = { async: true, typeName: () => 'Object', get: () => EMPTY, let() {}, set() {}, call: () => EMPTY };
/** The macros someone can start: Subs with no inputs, in the order the file has them. */
export function listMacros(modules) {
  let p; try { p = createInterpreter({ modules: clean(modules), globals: { Application: anything }, globalObject: anything, documentObjects: Object.fromEntries(modules.filter((m) => m.kind === 'document').map((m) => [m.name, anything])), limits: { maxMillis: 1000 } }); } catch (e) { return { macros: [], problems: [{ text: e.message }] }; }
  const macros = p.procedures().filter((x) => x.isMacro).map((x) => ({ name: x.name, module: x.module, canRun: x.canRun }));
  const problems = p.diagnostics.filter((d) => d.severity === 'error').map((d) => ({ module: d.module, line: d.span?.line ?? d.span?.start?.line, text: d.message })); p.dispose();
  return { macros, problems };
}
/**
 * @param page { rpc, message, input, status, print, wait, saveSoon, skipped, fileName } the page's side of things
 * @returns { status, error?, message?, files, skipped, changed }
 */
export async function runMacro({ modules, codeNames = {}, name, page, maxMillis = 10 * 60000 }) {
  const skipped = new Set(), files = new MemoryFileSystem({ files: {} }), label = name.replace(/^.*\./, '');
  let program;
  const macro = { codeNames, run: async (to, args) => { const again = program.reentry(); const r = await again(() => program.run(to, args)); if (!r.ok) { const e = new Error(r.error?.description ?? r.message); throw e; } return r.value; } };
  await page.rpc('deskwork.group', { do: 'begin', label: `Macro ${label}` });
  let excel, result;
  try {
    excel = await createExcel({ page: { ...page, skipped: (what) => skipped.add(what) }, macro });
    program = createInterpreter({
      modules: clean(modules), globals: excel.globals, globalObject: excel.globalObject, documentObjects: excel.documentObjects,
      session: { ui: { msgBox: (text, buttons, title) => excel.book.flush().then(() => page.message(text, buttons, title)), inputBox: (text, title, start) => excel.book.flush().then(() => page.input(text, title, start)) }, debug: { print: page.print }, platform: browserPlatform({ files }) },
      limits: { maxMillis, maxSteps: 2e9 },
    });
    result = await program.run(name);
    await excel.finish();
  } catch (e) { result = { ok: false, status: 'runtime', error: { number: e.number, description: e.description ?? e.message } }; await excel?.finish().catch(() => {}); }
  finally { await page.rpc('deskwork.group', { do: 'end' }); program?.dispose(); }
  const made = files.list([]).filter((f) => f.kind === 'file').map((f) => ({ name: f.name, bytes: files.read([f.name]) }));
  return { ok: result.ok, status: result.status, message: result.message, error: result.error && { number: result.error.number, description: result.error.description, module: result.error.module, procedure: result.error.procedure, line: result.error.line }, files: made, skipped: [...skipped], changed: excel?.book.changed ?? 0 };
}
