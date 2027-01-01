# Deskwork

Documents (Draft) and spreadsheets (Grid) in the browser, with an optional Gemini panel. Nothing runs on a server: files open, save and stay on the device.

- **Names** are in `brand.json`.
- **Editors** are [WordCraft](https://github.com/storytold/wordcraft) and [GridCraft](https://github.com/storytold/gridcraft), built from source at the commits in `engines.json` by `scripts/build-engines.sh`. `editors/rebrand.py` puts our names on them and lists every change.
- **Gemini** uses each person's own key, kept in their browser. Code is in `app/ai/`.

## Work on it

```sh
npm ci --ignore-scripts
npm run build    # uses small stand-in editors
npm test         # needs Google Chrome; screenshots go to work/shots
```

To use the real editors, run `scripts/get-engines.sh DIR` and set `ENGINES=DIR` for both commands. Every pull request is tested that way, and `main` is published to GitHub Pages.

Never commit real documents: this repo is public.
