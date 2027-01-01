# Deskwork

Documents (Draft) and spreadsheets (Grid) in the browser, with an optional Gemini panel. Nothing runs on a server: files open, save and stay on the device.

- **Names** are in `brand.json`. "Mainstay" is a working name.
- **Editors** are the official [WordCraft](https://github.com/storytold/wordcraft) and [GridCraft](https://github.com/storytold/gridcraft) web builds, unchanged, at the versions in `engines.json`.
- **Gemini** uses each person's own key, kept in their browser. Code is in `app/ai/`.

## Work on it

```sh
npm ci --ignore-scripts
npm run build    # uses small stand-in editors
npm test         # needs Google Chrome; screenshots go to work/shots
```

To use the real editors, run `scripts/get-engines.sh DIR` and set `ENGINES=DIR` for both commands. Every pull request is tested that way, and `main` is published to GitHub Pages.

Never commit real documents: this repo is public.
