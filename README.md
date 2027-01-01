# Deskwork

Documents (Draft) and spreadsheets (Grid) in the browser, with an optional Gemini panel. Nothing runs on a server: files open, save and stay on the device.

- **Names** are in `brand.json`.
- **Editors** are [WordCraft](https://github.com/storytold/wordcraft) and [GridCraft](https://github.com/storytold/gridcraft), built from source at the commits in `engines.json` by `scripts/build-engines.sh`. `editors/rebrand.py` puts our names on them and lists every change.
- **Gemini** uses each person's own key, kept in their browser. Code is in `app/ai/`.
- **Macros** are read from the workbook by `app/macros/project.js` and run in a worker by [vba-interpreter](https://github.com/ChristopherVR/vba-interpreter). `app/macros/excel.js` is the Excel object model they see, and `tests/macros/cases.mjs` is what it's known to handle.
- **Queries** (Power Query's M language) are read from the workbook by `app/queries/mashup.js` and run in a worker. `evaluate.js` is the language, `library.js` its functions, and `tests/queries/cases.mjs` is what's known to work. Databases and web addresses can't be reached from a browser page.
- **The data model** is `model/`: GridCraft's DAX engine with the functions in `model/extra.rs` added by `model/prepare.py`, built by `scripts/build-model.sh`. `tests/model/run.mjs` checks its answers against ones worked out separately.
- **Saving** macros, queries and the model inside the workbook is `app/inside/`, which adds them to the file Grid's engine writes. Macros go into `vbaProject.bin` as source code only, queries where Power Query keeps them, and the model in a custom XML part that Excel keeps but doesn't show. `tests/inside/run.mjs` checks them.

## Work on it

```sh
npm ci --ignore-scripts
npm run build    # uses small stand-in editors
npm test         # needs Google Chrome; screenshots go to work/shots
```

To use the real editors, run `scripts/build-engines.sh draft DIR` and `scripts/build-engines.sh grid DIR` (Rust and trunk, about 20 minutes each) and set `ENGINES=DIR` for both commands. Every pull request is tested that way, and `main` is published to GitHub Pages.

To test the panels against the spreadsheet engine without building the editors, build `tests/macros/stdio.rs` (it says how) and set `ENGINE` to the program. For the data model, run `scripts/build-model.sh` and set `MODEL` to `model/target/release/deskwork-model`.

Never commit real documents: this repo is public.
