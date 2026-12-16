# Causes and effects of menthol cigarette bans: interactive causal loop diagrams

Interactive companion to the manuscript "Understanding causes and effects of menthol cigarette bans: a systematic evidence synthesis using causal loop diagramming" (Ulm, Mills, Wilson, Hill, Liebgott, Donnelly, Golden, Ribisl, Hassmiller Lich; in revision).

**Live page:** https://rulm0000.github.io/menthol-ban-cld/

The page steps through four causal loop diagrams (motivations for a ban, retailer compliance, industry tactics, impacts of a ban). Selecting an arrow, a loop or a study shows the coded excerpts behind it, with the full citation and a link to the article.

## How updates reach the website

The live page is served by GitHub Pages from `index.html` on the `main` branch. Any commit that changes `index.html` is live about a minute after it is pushed. The popsim.org pages embed the live address (see [EMBED.md](EMBED.md)), so they show the new version with no further upload.

## Making a change

Do not edit `index.html` by hand. It is built from the files in `source/`.

| To change | Edit |
|---|---|
| Step titles and text | `source/slides/<diagram>.json`, or the `EDITS` and `REPLACE` lists in `source/build.py` |
| The title and description above each diagram | `source/site_intro.json` |
| Diagram layout, arrows, scores, loops, evidence excerpts, references | `source/base_data.json` |
| Page design and behavior | `source/template.html` |

Then rebuild and publish:

```
python source/build.py
git add -A
git commit -m "Describe the change"
git push
```

`build.py` needs Python 3 and `openpyxl`. It also rewrites `source/slide_record.xlsx`, which lists every place the page text differs from the original Kumu slides.

## Files

- `index.html`: the page (one self-contained file; all data, diagrams and scripts are inline).
- `EMBED.md`: how to embed the page in another site.
- `source/`: everything needed to rebuild `index.html`.
- `.nojekyll`: tells GitHub Pages to serve the files as they are.
