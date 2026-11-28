/**
 * P1-1 / P1-2 (advisor round 2026-11-28): merge page selection + sections.
 *
 * Fixtures are real pptxgenjs decks merged through the real engine; the
 * output package is re-opened with JSZip and asserted structurally —
 * the same standard as scripts/test-merge.mjs.
 */
import assert from 'node:assert';
import { test } from 'node:test';
import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';

import {
  mergePptxFiles,
  parsePageRange,
  slideTitleFromXml,
  type MergeInput,
} from '../src/lib/pptx-merge';

async function makeDeck(
  name: string,
  slideCount: number,
  bg?: string
): Promise<MergeInput> {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  pptx.theme = { headFontFace: 'Calibri', bodyFontFace: 'Calibri' };
  for (let i = 1; i <= slideCount; i++) {
    const s = pptx.addSlide();
    if (bg) s.background = { color: bg };
    s.addText(`${name} ${i}`, {
      x: 0.5,
      y: 0.4,
      w: 9,
      h: 0.8,
      fontSize: 28,
      bold: true,
    });
    s.addText(`Body of ${name} slide ${i}`, {
      x: 0.5,
      y: 1.4,
      w: 9,
      h: 0.6,
      fontSize: 14,
    });
  }
  const buf = (await pptx.write({ outputType: 'nodebuffer' })) as Buffer;
  return { name: `${name}.pptx`, size: buf.length, buffer: buf };
}

test('P1-1: 10-page + 8-page decks, 2 pages dropped from each -> 14 slides, dropped parts gone, masters intact', async () => {
  const a = await makeDeck('deckA', 10, 'F0F8FF');
  const b = await makeDeck('deckB', 8, 'FFF0F5');
  const result = await mergePptxFiles([a, b], {
    mode: 'preserve',
    outputName: 'picked.pptx',
    slidesPerFile: [
      [1, 2, 3, 4, 5, 6, 7, 8],
      [2, 3, 4, 5, 6, 7],
    ],
  });

  assert.equal(result.slideCount, 14);
  assert.deepEqual(result.perFile, [
    { name: 'deckA.pptx', slides: 8 },
    { name: 'deckB.pptx', slides: 6 },
  ]);

  const zip = await JSZip.loadAsync(result.blob as Buffer);
  const pres = await zip.file('ppt/presentation.xml')!.async('string');
  const sldIdCount = (pres.match(/<p:sldId /g) || []).length;
  assert.equal(sldIdCount, 14, 'sldIdLst must list exactly 14 slides');

  const slideParts = Object.keys(zip.files).filter(
    (p) => /^ppt\/slides\/[^/]+\.xml$/.test(p) && !zip.files[p].dir
  );
  assert.equal(slideParts.length, 14, 'slide part count must be 14');

  // The two dropped base slides (9, 10) must be gone — parts, rels, CT.
  assert.ok(!zip.file('ppt/slides/slide9.xml'), 'slide9 must be removed');
  assert.ok(!zip.file('ppt/slides/slide10.xml'), 'slide10 must be removed');
  assert.ok(
    !zip.file('ppt/slides/_rels/slide9.xml.rels'),
    'slide9 rels must be removed'
  );
  assert.ok(!zip.file('ppt/notesSlides/notesSlide9.xml'));

  const ct = await zip.file('[Content_Types].xml')!.async('string');
  assert.ok(
    !ct.includes('/ppt/slides/slide9.xml'),
    'CT override for slide9 must be gone'
  );

  // Their presentation rels must be gone (no dangling targets).
  const presRels = await zip
    .file('ppt/_rels/presentation.xml.rels')!
    .async('string');
  assert.ok(
    !presRels.includes('slides/slide9.xml') &&
      !presRels.includes('slides/slide10.xml'),
    'presentation rels must not reference dropped slides'
  );

  // f1_ imports = the 6 selected deckB slides; its master still registers.
  const f1Slides = slideParts.filter((p) => p.includes('f1_'));
  assert.equal(f1Slides.length, 6);
  const f1Masters = Object.keys(zip.files).filter((p) =>
    /^ppt\/slidemasters\/f1_[^/]+\.xml$/i.test(p)
  );
  assert.ok(f1Masters.length >= 1, 'imported master part present');
  assert.ok(
    (pres.match(/<p:sldMasterId /g) || []).length >= 2,
    'both masters registered in sldMasterIdLst'
  );

  // Selection ORDER: deckB picked 2..7 — the appended slides must be
  // f1_ copies of slide2..slide7 in that order.
  const relsXml = presRels;
  const idByTarget = new Map<string, string>();
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*?\/?>/g)) {
    const tag = m[0];
    const id = tag.match(/Id="([^"]+)"/)?.[1];
    const target = tag.match(/Target="([^"]+)"/)?.[1];
    if (id && target) idByTarget.set(target.replace(/^\//, ''), id);
  }
  const order: string[] = [];
  for (const m of pres.matchAll(/<p:sldId\b[^>]*?\/?>/g)) {
    const rid = m[0].match(/r:id="([^"]+)"/)?.[1];
    if (!rid) continue;
    const rel = [...relsXml.matchAll(/<Relationship\b[^>]*?\/?>/g)]
      .map((x) => x[0])
      .find((t) => t.includes(`Id="${rid}"`));
    const target = rel?.match(/Target="([^"]+)"/)?.[1];
    if (target) order.push(target.replace(/^\//, '').replace('ppt/', ''));
  }
  assert.deepEqual(
    order.slice(0, 8).map((t) => t.replace('slides/', '')),
    [
      'slide1.xml',
      'slide2.xml',
      'slide3.xml',
      'slide4.xml',
      'slide5.xml',
      'slide6.xml',
      'slide7.xml',
      'slide8.xml',
    ]
  );
  assert.deepEqual(
    order.slice(8).map((t) => t.replace('slides/f1_', '')),
    [
      'slide2.xml',
      'slide3.xml',
      'slide4.xml',
      'slide5.xml',
      'slide6.xml',
      'slide7.xml',
    ]
  );
});

test('P1-2: three decks -> three sections named per source file, every slide in exactly one section', async () => {
  const decks = [
    await makeDeck('intro', 3),
    await makeDeck('mid & more', 2),
    await makeDeck('tail', 2),
  ];
  const result = await mergePptxFiles(decks, {
    mode: 'preserve',
    outputName: 'sectioned.pptx',
    sections: [
      { name: 'Intro Deck' },
      { name: 'Deck 2 & "quoted"' },
      { name: 'tail' },
    ],
  });

  assert.equal(result.slideCount, 7);
  const zip = await JSZip.loadAsync(result.blob as Buffer);
  const pres = await zip.file('ppt/presentation.xml')!.async('string');

  assert.ok(pres.includes('p14:sectionLst'), 'sectionLst present');
  assert.ok(
    pres.includes(
      'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"'
    ),
    'p14 namespace declared inline'
  );

  const sections = [...pres.matchAll(/<p14:section\b[^>]*?>/g)].map(
    (m) => m[0]
  );
  assert.equal(sections.length, 3, 'exactly three sections');
  assert.ok(sections[0].includes('Intro Deck'));
  assert.ok(
    sections[1].includes('Deck 2 &amp; &quot;quoted&quot;'),
    'name XML-escaped'
  );
  assert.ok(sections[2].includes('name="tail"'));

  // Every section id must be a GUID-ish unique value.
  const ids = sections.map((s) => s.match(/id="([^"]+)"/)![1]);
  assert.equal(new Set(ids).size, 3, 'section ids unique');

  // Slide ids: partition check — union equals sldIdLst, no overlap.
  const sectionSlideIds: number[] = [];
  for (const m of pres.matchAll(/<p14:section[\s\S]*?<\/p14:section>/g)) {
    for (const s of m[0].matchAll(/<p14:sldId id="(\d+)"\/>/g)) {
      sectionSlideIds.push(Number(s[1]));
    }
  }
  assert.equal(sectionSlideIds.length, 7, '7 section slide entries');
  assert.equal(new Set(sectionSlideIds).size, 7, 'no slide in two sections');
  const presSlideIds = [...pres.matchAll(/<p:sldId id="(\d+)" r:id=/g)].map(
    (m) => Number(m[1])
  );
  assert.equal(presSlideIds.length, 7);
  assert.deepEqual(
    new Set([...sectionSlideIds, ...presSlideIds]).size,
    7,
    'sections cover exactly the presentation slides'
  );
  // Per-file grouping: first section = 3 slides, second = 2, third = 2.
  const perSection = [
    ...pres.matchAll(/<p14:section[\s\S]*?<\/p14:section>/g),
  ].map((m) => (m[0].match(/<p14:sldId /g) || []).length);
  assert.deepEqual(perSection, [3, 2, 2]);
});

test('P1-1 + P1-2 combined: selection and sections cooperate; a file with zero selected pages gets no section', async () => {
  const a = await makeDeck('alpha', 4);
  const b = await makeDeck('beta', 3);
  const c = await makeDeck('gamma', 3);
  const result = await mergePptxFiles([a, b, c], {
    mode: 'preserve',
    slidesPerFile: [[1, 2], [1, 2, 3], []],
    sections: [{ name: 'A' }, { name: 'B' }, { name: 'C' }],
  });
  assert.equal(result.slideCount, 5);
  assert.deepEqual(
    result.perFile.map((p) => p.slides),
    [2, 3, 0]
  );
  const zip = await JSZip.loadAsync(result.blob as Buffer);
  const pres = await zip.file('ppt/presentation.xml')!.async('string');
  assert.equal(
    (pres.match(/<p14:section\b/g) || []).length,
    2,
    'empty file -> no section'
  );
  assert.ok(!pres.includes('name="C"'));
  // gamma contributed nothing: no f2_ parts at all.
  const f2 = Object.keys(zip.files).filter((p) => p.includes('f2_'));
  assert.equal(f2.length, 0);
});

test('P1-1: unify mode respects the selection', async () => {
  const a = await makeDeck('uni-a', 3, 'EEF6FF');
  const b = await makeDeck('uni-b', 4, 'FFEFEF');
  const result = await mergePptxFiles([a, b], {
    mode: 'unify',
    slidesPerFile: [null, [2, 4]],
  });
  assert.equal(result.slideCount, 5);
  assert.deepEqual(
    result.perFile.map((p) => p.slides),
    [3, 2]
  );
});

test('parsePageRange: expressions, bounds and malformed input', () => {
  assert.deepEqual(parsePageRange('1-3,5', 10), [1, 2, 3, 5]);
  assert.deepEqual(parsePageRange(' 1 , 2 ', 10), [1, 2]);
  assert.deepEqual(parsePageRange('2-2', 10), [2]);
  assert.deepEqual(parsePageRange('1-3,2-3', 10), [1, 2, 3]);
  assert.equal(parsePageRange('', 10), null);
  assert.equal(parsePageRange('0-2', 10), null);
  assert.equal(parsePageRange('3-1', 10), null);
  assert.equal(parsePageRange('11', 10), null);
  assert.equal(parsePageRange('abc', 10), null);
  assert.equal(parsePageRange('1,,2', 10), null);
  assert.equal(parsePageRange('1-3,x', 10), null);
});

test('slideTitleFromXml: title placeholder wins, entities decode', () => {
  const xml = `<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>Revenue &amp; Growth</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:txBody><a:p><a:r><a:t>just body</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;
  assert.equal(slideTitleFromXml(xml), 'Revenue & Growth');
  const noTitle = `<p:sld><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>first text</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;
  assert.equal(slideTitleFromXml(noTitle), 'first text');
  assert.equal(slideTitleFromXml('<p:sld/>'), '');
});
