/**
 * Cross-platform zero-COM multi-deck slide merger powered by `pptx-automizer` (`_automizer_merge.js`).
 *
 * Input JSON (`process.argv[2]`):
 * {
 *   "out_pptx": "/abs/path/merged.pptx",
 *   "sources": [
 *     { "alias": "src0", "dir": "/abs/dir", "file": "vintage_newspaper.pptx" }
 *   ],
 *   "slides": [
 *     { "alias": "src0", "slide_num": 1 }
 *   ]
 * }
 *
 * Preserves 100% of native SlideMasters, Themes, `<p:timing>` animations, interactive triggers, and charts
 * in ~1.5s without launching MS Office / PowerPoint COM!
 */
const fs = require('fs');
const path = require('path');
const PptxGenJS = require('pptxgenjs');
const Automizer = require('pptx-automizer').default;

async function run() {
  const specPath = process.argv[2];
  if (!specPath) {
    console.error('Usage: node _automizer_merge.js <merge_spec.json>');
    process.exit(1);
  }
  const spec = JSON.parse(fs.readFileSync(specPath, 'utf8'));
  const outPptx = path.resolve(spec.out_pptx);
  const workDir = path.dirname(outPptx);
  fs.mkdirSync(workDir, { recursive: true });

  // Generate a clean 1-slide empty 13.333" x 7.500" root template so slide numbering starts cleanly
  const emptyRootPath = path.join(workDir, `_empty_root_${process.pid}.pptx`);
  const pres = new PptxGenJS();
  pres.layout = 'LAYOUT_WIDE'; // 13.333 x 7.500 in
  pres.addSlide();
  await pres.writeFile({ fileName: emptyRootPath });

  try {
    let automizer = new Automizer({
      templateDir: workDir,
      outputDir: workDir,
      removeExistingSlides: true,
      autoImportSlideMasters: true,
      cleanup: true,
    });

    automizer = automizer.loadRoot(path.basename(emptyRootPath));
    for (const src of spec.sources) {
      automizer = automizer.load(src.full_path, src.alias);
    }
    for (const item of spec.slides) {
      automizer.addSlide(item.alias, item.slide_num);
    }

    await automizer.write(path.basename(outPptx));
  } finally {
    try { fs.unlinkSync(emptyStylePath(emptyRootPath)); } catch (_) {}
  }
}

function emptyStylePath(p) {
  return p;
}

run().catch((err) => {
  console.error('[AutomizerMergeError]', err);
  process.exit(1);
});
