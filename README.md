# pptx-merge

<a href="https://aippt.org/merge-ppt"><img src="https://aippt.org/badge/badge-light-260x64.svg" alt="AIPPT.org — merge, compress and convert PPT files in your browser" width="260" height="64"></a>

Merge and compress PowerPoint (.pptx) files **entirely in the browser**. Files are processed locally with JSZip — nothing is uploaded to any server. / 浏览器内处理，文件不上传。

There is no backend in this library. No fetch, no XHR, no upload path in the code at all — you can audit that in two files.

![Merge PPT in the browser](docs/merge-ppt.png)

![Compress PPT in the browser](docs/compress-ppt.png)

**Live demo: https://aippt.org/merge-ppt**

## What's inside

| File | What it does |
|---|---|
| `src/pptx-merge.ts` | Merge 2–20 .pptx decks into one file. Two modes: `preserve` (each deck keeps its own masters/layouts/theme — designs arrive exactly as authored) and `unify` (all slides restyle onto deck #1's design). Per-file page selection (`slidesPerFile`, 1-based; `[]` = none) prunes unselected base-deck slides out of the package, and `sections` writes one named PowerPoint section (`p14:sectionLst`) per contributing source file. `readSlideOutlines()` returns slide counts + titles for selection UIs; `parsePageRange("1-3,5")` parses range expressions. |
| `src/pptx-compress.ts` | Shrink heavy decks by re-encoding oversized images (canvas downscale + JPEG re-quantize). Three presets: Light / Balanced / Maximum. Format-preserving: `.png` stays PNG, `.jpeg` stays JPEG, so `[Content_Types].xml` stays truthful. |
| `test/merge-select.test.ts` | Selection & sections tests: 10+8 decks with 2 pages dropped each → exactly 14 slides, dropped parts excised, append order verified; section partition/escaping; range parser. |
| `test/merge.test.mjs` | Self-contained structural test: generates fixtures with pptxgenjs, merges, then verifies every relationship target resolves, content types cover every part, and slide ids stay unique. |

## How the merger works

A .pptx is an OPC package: parts + `.rels` + `[Content_Types].xml`. The merger takes deck #1 as the base and, for every other deck:

1. Finds its slides and walks the relationship closure — layouts, masters, themes, media, notes — copying everything under collision-free `f{i}_`-prefixed names.
2. Rewrites the `Target` paths inside the copied `.rels` (r:id values inside each part stay valid because each part keeps its own rels).
3. Appends to the base `sldIdLst` and presentation rels, and merges `[Content_Types].xml`.

Slide XML is copied byte-identical — text, animations and placeholders arrive exactly as authored. `unify` mode skips the per-deck layout closure and redirects slides onto the base deck's layouts by name instead.

The engine is DOM-free by design (regex surgery on XML strings), so the same code runs in node for structural tests.

## Usage

```bash
npm install jszip        # the only runtime dependency
```

```ts
import { mergePptxFiles } from './src/pptx-merge'; // adjust path / bundler alias

const result = await mergePptxFiles(
  files.map((f) => ({ name: f.name, size: f.size, buffer: await f.arrayBuffer() })),
  { mode: 'preserve' }
);
// result.blob -> File / download; result.slideCount, result.mergedBytes available
```

The compressor runs in the browser (it uses `canvas` for re-encoding):

```ts
import { compressPptx } from './src/pptx-compress';
const out = await compressPptx(file, { level: 'balanced', onProgress });
```

## Tests

```bash
npm install
npm test
```

Covers both merge modes end-to-end plus the error branches (encrypted/OLE files, legacy `.ppt`, corrupt zips, fewer than two files).

## Benchmark data

We ran 16 decks through 20 measured runs with the compressor above and published every number — including the runs where it barely helps: [`data/compress-benchmark-v1.csv`](data/compress-benchmark-v1.csv).

Across the 17 first-pass runs on the default Balanced setting: **322.6 MB → 34.8 MB total (−89%), median −88% per run.** Screenshot/PNG decks came down 93–96%, BMP/TIFF scans 91–94%, photo decks 57–96% depending on how efficient the JPEGs already were.

Full write-up with methodology: **https://aippt.org/benchmark**

## Limitations

- Embedded fonts from source decks are not migrated.
- Compression only re-encodes raster images in `ppt/media/`; vector shapes, fonts and XML are copied byte-identical.
- A re-encoded image replaces the original only when it is actually smaller.

## License

[MIT](LICENSE)

---

Part of [aippt.org](https://aippt.org) — free browser-based PPT tools: [merge](https://aippt.org/merge-ppt), [compress](https://aippt.org/compress-ppt), and AI slide generation.
