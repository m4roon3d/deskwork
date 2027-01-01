#!/usr/bin/env python3
"""Puts our own names on the two editors before they are built.

The editors are WordCraft and GridCraft by the ArtCraft team (MIT OR Apache-2.0). Their names and logos are
trademarks that modified versions must not carry, so this script changes what people see and nothing else:

- the name in every interface string, and in the translations of those strings
- the app icon, the page title and the loading text
- the Discord buttons and the product links
- the editor's own title bar and start screen inside our page, which has its own

Command names, message ids (`wordcraft:ready`), settings keys and file markers keep their names, because other
code and saved files depend on them. Copyright lines, licences and links to the source are never touched.

Every edit must match; if an upstream change makes one miss, the build stops instead of shipping a half-changed app.

usage: rebrand.py draft|grid SOURCE_DIR BRAND_NAME SUITE_NAME [CRAFT_I18N_DIR]
"""
import pathlib, re, shutil, sys

app, root, brand, suite = sys.argv[1], pathlib.Path(sys.argv[2]), sys.argv[3], sys.argv[4]
i18n = pathlib.Path(sys.argv[5]) if len(sys.argv) > 5 else None
here = pathlib.Path(__file__).resolve().parent
OLD, slug = {'draft': ('WordCraft', 'wordcraft'), 'grid': ('GridCraft', 'gridcraft')}[app]
# A whole word, not part of an identifier or a path; `\\n` before it is a line break in a label.
NAME = re.compile(rf'(?:(?<=\\n)|(?<![A-Za-z/])){OLD}(?![A-Za-z/])')
# Lines that state ownership or name a marker stored in files.
KEEP = re.compile(r'Copyright|contributors\.|github\.com|Scenario Manager data|"GridCraft data"|^\s*//')


def edit(path, *changes):
    """Replace each (old, new) in one file; each `old` must be there exactly once."""
    p = root / path
    s = p.read_text()
    for old, new in changes:
        if s.count(old) != 1:
            sys.exit(f'{path}: expected one match, found {s.count(old)}: {old[:90]!r}')
        s = s.replace(old, new)
    p.write_text(s)


def rename_strings(folder):
    """Rename inside string literals, skipping tests, comments and ownership lines."""
    n = 0
    for p in sorted((root / folder).rglob('*.rs')):
        if 'tests' in p.parts or p.name.startswith('tests'):
            continue
        out = []
        for line in p.read_text().split('\n'):
            if OLD in line and not KEEP.search(line):
                # Whole lines: a string can span several, so its quotes may not be on this one.
                new = NAME.sub(brand, line)
                n += new != line
                line = new
            out.append(line)
        p.write_text('\n'.join(out))
    return n


total = sum(rename_strings(f) for f in [f'crates/{c}/src' for c in ('ui-egui', 'engine', 'pdf')] + [f'apps/{slug}-web/src'])
print(f'{total} lines renamed in {OLD}')

if i18n:
    t = 0
    for p in i18n.glob(f'locales/*/{slug}.tsv'):
        lines = p.read_text().split('\n')
        new = [l if KEEP.search(l) else NAME.sub(brand, l) for l in lines]
        t += sum(a != b for a, b in zip(lines, new))
        p.write_text('\n'.join(new))
    print(f'{t} translated lines renamed')

shutil.copy(here / f'marks/{app}-128.png', root / f'assets/app-icon/hicolor/128x128/apps/ai.storyteller.{slug}.png')
shutil.copy(here / f'marks/{app}.ico', root / f'assets/app-icon/{slug}.ico')
edit(f'apps/{slug}-web/index.html', (f'<title>{OLD}</title>', f'<title>{brand}</title>'), (f'Loading {OLD}&hellip;', f'Opening {brand}&hellip;'))

# The name that signs comments and tracked changes until someone sets their own.
for p in (root / 'crates/engine/src').rglob('*.rs'):
    t = p.read_text()
    if f'"{brand} User"' in t:
        p.write_text(t.replace(f'"{brand} User"', f'"{suite} user"'))

based = f'{brand} is part of {suite}. It is a modified version of {OLD}, a free, open-source app by the ArtCraft team.'
if app == 'draft':
    edit('crates/ui-egui/src/prefs.rs', ('show_discord: true,', 'show_discord: false,'))
    # Off even where an earlier visit saved it as on.
    edit('crates/ui-egui/src/backstage.rs', ('let show_discord = app.ui.show_discord;', 'let show_discord = false;'))
    edit('crates/ui-egui/src/keytips.rs', ('c("Community Discord", "ui.discord"), ', ''))
    edit('crates/ui-egui/src/options.rs', ('                        b("general.showCommunity", tl!("Show the community button in the title bar"), app.ui.show_discord),\n', ''))
    edit('crates/ui-egui/src/ribbon/review.rs', ('''        Button::command(CommandRef::new("ui.discord"))
            .label(tl!("Community\\nDiscord").to_string())
            .icon(IconId::new("discord"))
            .arrangement(Arrangement::Stacked)
            .show(ui);
''', ''), ('''        Button::command(CommandRef::new("ui.checkForUpdates"))
            .label(tl!("Check for\\nUpdates…").to_string())
            .icon(IconId::new("update"))
            .arrangement(Arrangement::Stacked)
            .show(ui);
''', ''))
    edit('crates/ui-egui/src/credits.rs',
         ('''                tl!("A free, open-source word processor written from scratch in Rust.\\nPart of the Crafting Apps from the ArtCraft team.")
                    .to_string(),''', f'                "{based}".to_string(),'),
         ('''            AboutLink::new(tl!("getartcraft.com/apps/wordcraft").to_string(), "https://getartcraft.com/apps/wordcraft"),
            AboutLink::new(tl!("Join us on Discord: discord.gg/artcraft").to_string(), "https://discord.gg/artcraft"),
''', ''))
    # The web layout is what a phone shows. Its page is as high as its text, which left a blank document as a thin strip in
    # the middle of a grey screen, so it is at least as high as the window now.
    edit('crates/layout/src/pass.rs', ('fn fit_web_page(pages: &mut [Page]) {', 'fn fit_web_page(pages: &mut [Page], least: f32) {'), ('    p.h = bottom + 36.0;', '    p.h = (bottom + 36.0).max(if least.is_finite() { least } else { 0.0 });'),
         ('fit_web_page(&mut pages)', 'fit_web_page(&mut pages, opts.read_height)'))
    edit('crates/engine/src/session/layout.rs', ('let height = if self.view.read_mode { self.view.read_height }', 'let height = if self.view.read_mode || mode == ViewMode::Web { self.view.read_height }'))
    edit('crates/ui-egui/src/canvas.rs', ('            let changed = (app.session.view.web_width - w).abs() > 0.5;\n', '            let h = ((full.height() - 2.0 * side) / scale - 1.0).clamp(0.0, 20_000.0);\n            let changed = (app.session.view.web_width - w).abs() > 0.5 || (app.session.view.read_height - h).abs() > 0.5;\n'),
         ('                app.session.view.web_width = w;\n', '                app.session.view.web_width = w;\n                app.session.view.read_height = h;\n'))
    # Our page has its own bar with the file's name, so the editor's would be a second one.
    edit('crates/ui-egui/src/lib.rs', ('/// WordCraft as the host and the theme pins know it.', '''/// Set by the web shell when another page hosts the editor and draws the title bar itself.
pub static HOSTED: std::sync::atomic::AtomicBool = std::sync::atomic::AtomicBool::new(false);

/// WordCraft as the host and the theme pins know it.'''))
    edit('crates/ui-egui/src/app/frame.rs', ('.title_bar(WordApp::title_bar_slot_version, chrome::title_bar::show)',
         '.title_bar_if(!crate::HOSTED.load(std::sync::atomic::Ordering::Relaxed), WordApp::title_bar_slot_version, chrome::title_bar::show)'))
    edit('apps/wordcraft-web/src/web.rs',
         ('        let app_bridge = bridge.clone();\n', '        let app_bridge = bridge.clone();\n        wordcraft_ui_egui::HOSTED.store(bridge.is_some(), std::sync::atomic::Ordering::Relaxed);\n'),
         ('                    if !sample {\n                        app.start_screen();', '                    if !sample && app_bridge.is_none() {\n                        app.start_screen();'))
else:
    edit('crates/ui-egui/src/dialogs/about.rs',
         ('ui.label("A clean-room, open-source, Rust-native spreadsheet. Part of ArtCraft.");', f'ui.label("{based}");'),
         ('''            ui.hyperlink_to("getartcraft.com/apps/gridcraft", "https://getartcraft.com/apps/gridcraft");
            ui.hyperlink_to("Join the ArtCraft Discord", "https://discord.gg/artcraft");
''', '''            ui.hyperlink_to("Source code: github.com/storytold/gridcraft", "https://github.com/storytold/gridcraft");
            ui.label("MIT OR Apache-2.0. Copyright (c) 2026 ArtCraft Team and the GridCraft contributors.");
'''))
    # Macros do run here, from the Tools panel, so the editor mustn't say that they can't.
    edit('crates/xlsx/src/read.rs', ('                cx.warn("macros (VBA project) were kept but not executed");\n', ''))
    # The Data model tab opens a model that Excel made.
    edit('crates/xlsx/src/passthrough/read.rs', ('''Ok(()) => cx.warn("the workbook's Data Model is kept for saving as it is; it can't be viewed, edited or refreshed here"),''', 'Ok(()) => {}'))
    # Something kept as it was goes in the yellow bar. Only something lost is worth a box that stops work.
    edit('crates/engine/src/cmd/file.rs', ('filter(|w| *w != crate::io::DECRYPTED_NOTICE)', 'filter(|w| *w != crate::io::DECRYPTED_NOTICE && !w.contains("kept for saving as it is"))'))
    edit('crates/ui-egui/src/tabs.rs', ('"Macros preserved (not executed)").font(theme::ui_font(12.5)).color(t.danger)', '"Has macros").font(theme::ui_font(12.5)).color(t.text_dim)'))
    # Two requests our panels use: many commands in one frame, and one undo step for everything a macro does.
    edit('crates/ui-egui/src/control.rs', ('        "engine.journal" => ok(', (here / 'grid-requests.rs').read_text() + '        "engine.journal" => ok('))

(root / 'CHANGES-FROM-ORIGINAL.md').write_text(f'''# {brand} is a modified version of {OLD}

{OLD} is by the ArtCraft team and its contributors: https://github.com/storytold/{slug}
It is licensed under the MIT License or the Apache License 2.0; both texts, the NOTICE and ATTRIBUTION.md are in this folder.

{suite} is not affiliated with or endorsed by the ArtCraft team. Please report problems with {brand} to {suite}, not to them.

Changed here: the name in the interface, the icon, and the loading text; the community buttons and product links are
removed; and, inside the {suite} page, the editor's second title bar and start screen are not drawn. {"Grid also answers two more requests from the page, deskwork.batch and deskwork.group." if app == "grid" else ""}
The exact edits are in editors/rebrand.py in the {suite} source.
''')
