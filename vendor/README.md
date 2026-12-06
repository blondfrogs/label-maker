# Third-party files

Everything the app needs at run time is in this folder, so the page never
contacts another server. Nothing here is edited by hand.

| File | Project | Version | Licence | Source |
| --- | --- | --- | --- | --- |
| `jspdf.umd.min.js` | [jsPDF](https://github.com/parallax/jsPDF) | 4.2.1 | MIT | `https://cdnjs.cloudflare.com/ajax/libs/jspdf/4.2.1/jspdf.umd.min.js` (the trailing `sourceMappingURL` comment is removed) |
| `xlsx.full.min.js` | [SheetJS](https://sheetjs.com/) | 0.20.3 | Apache-2.0 | `https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js` |
| `emoji-picker-element/` | [emoji-picker-element](https://github.com/nolanlawson/emoji-picker-element) | 1.30.0 | Apache-2.0 | npm package `emoji-picker-element@1.30.0` (`index.js`, `picker.js`, `database.js`) |
| `emoji-picker-element-data/data.json` | [emoji-picker-element-data](https://github.com/nolanlawson/emoji-picker-element-data) | 1.9.0 | Apache-2.0 | npm package `emoji-picker-element-data@1.9.0`, `en/emojibase/data.json` |
| `fonts/DejaVu*.js` | [DejaVu Fonts](https://dejavu-fonts.github.io/) | 2.37 | see `fonts/LICENSE` | npm package `dejavu-fonts-ttf@2.37.3`, wrapped by `fonts/build-fonts.py` |

## Fonts

The PDF's built-in fonts only cover Western European characters. When an
address needs more, the app loads the matching DejaVu font (Sans for
Helvetica, Serif for Times, Sans Mono for Courier) and embeds it in the PDF.

Each `.js` file is the original `.ttf` encoded as base64 so it can be loaded
with a `<script>` tag, which also works when `index.html` is opened straight
from disk. To regenerate them:

```bash
npm pack dejavu-fonts-ttf@2.37.3 && tar -xzf dejavu-fonts-ttf-2.37.3.tgz
python3 vendor/fonts/build-fonts.py package/ttf vendor/fonts
```

## Upgrading a library

Replace the file with the new version from the source listed above, update
the version in this table and in `tests/page.spec.js`, then run `npm test`.
