# Embedding the page

The page lives at one fixed address and updates itself whenever this repository changes. Embed the address; do not copy the file.

Base address: `https://rulm0000.github.io/menthol-ban-cld/`

## One diagram per page (the four popsim.org diagram pages)

Add `?diagram=<name>` to show a single diagram with no page title and no tabs. The host page keeps its own heading and description.

| popsim.org page | iframe `src` |
|---|---|
| ban-motivations | `https://rulm0000.github.io/menthol-ban-cld/?diagram=ban-motivations` |
| retailer-compliance | `https://rulm0000.github.io/menthol-ban-cld/?diagram=retailer-compliance` |
| industry-tactics | `https://rulm0000.github.io/menthol-ban-cld/?diagram=industry-tactics` |
| ban-impacts | `https://rulm0000.github.io/menthol-ban-cld/?diagram=ban-impacts` |

This replaces the Kumu embed on each page. The embedded page has its own "Cited references" table (with keyword filter, full citation and article link), drawn from the revised dataset. The table that the site builds from its own records can be removed from these pages, because its ID numbers are from the earlier dataset.

## All four diagrams in one page

Use the base address with no `?diagram=`. It shows the page title, four tabs, and each diagram's title and description.

## iframe with automatic height

Inside an iframe the page reports its height to the host page on load, on every step or selection change, and on resize, as `{type: 'cld-height', height: N}` (N in CSS pixels).

```html
<iframe id="cld-frame"
        src="https://rulm0000.github.io/menthol-ban-cld/?diagram=ban-motivations"
        title="Menthol cigarette bans: causal loop diagram and evidence"
        style="width:100%;border:0;display:block;height:1400px"
        scrolling="no" loading="lazy"></iframe>
<script>
  window.addEventListener('message', function (e) {
    if (e.origin !== 'https://rulm0000.github.io') { return; }
    if (e.data && e.data.type === 'cld-height') {
      document.getElementById('cld-frame').style.height = e.data.height + 'px';
    }
  });
</script>
```

The 1400px starting height is used only until the first message arrives. With several frames on one page, give each its own `id` and match on `e.source`.

## Linking to a step

Add `#<diagram>/<step>`, for example `https://rulm0000.github.io/menthol-ban-cld/?diagram=ban-impacts#ban-impacts/4`. Upper or lower case both work, and a step number out of range goes to the nearest valid step.

## Fonts

Headings use DM Serif Display from Google Fonts, the only outside request. If it cannot load, the page falls back to Georgia with no change in layout.
