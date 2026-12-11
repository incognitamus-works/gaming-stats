# Game Stats Hub

Live site: https://incognitamus-works.github.io/gaming-stats/

A static, interactive website built from `Statistike-1.xlsx`.

- `site/` is the whole website: open `site/index.html` in a browser, or upload the folder to any static host (GitHub Pages, Netlify, …). It has no dependencies and needs no internet.
- `tools/extract.py` reads every sheet of the workbook and writes `site/data.js`.

## Updating the data

After editing the Excel file, run:

```
python -m pip install openpyxl
python tools/extract.py
```

Then refresh the page. To update the live site, commit and push `site/data.js`; GitHub Pages republishes the `site/` folder automatically on every push to `main`.

The Excel file itself is not part of this repository (see `.gitignore`).
