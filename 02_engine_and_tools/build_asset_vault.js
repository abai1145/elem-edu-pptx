/**
 * Builds permanent designer-grade 1080p textures & elementary-education standard vector grids
 * into `03_asset_vault/` so future PPT builds have rich, zero-copyright, crisp native assets ready!
 */
const path = require("path");
const fs = require("fs");
const sharp = require("sharp");
const { renderSvgToPng, VAULT_DIR } = require("./vault_helper");

const TEX_DIR = path.join(VAULT_DIR, "textures");
const VEC_DIR = path.join(VAULT_DIR, "edu_vectors");

async function buildTextures() {
  fs.mkdirSync(TEX_DIR, { recursive: true });

  // 1. Warm Oriental Xuan Paper (delicate organic paper grain + warm subtle vignette)
  const xuanSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <radialGradient id="vg" cx="50%" cy="48%" r="72%">
        <stop offset="0%" stop-color="#FCF9F2"/>
        <stop offset="70%" stop-color="#F6F1E3"/>
        <stop offset="100%" stop-color="#EDE5D2"/>
      </radialGradient>
      <filter id="paper" x="0%" y="0%" width="100%" height="100%">
        <feTurbulence type="fractalNoise" baseFrequency="0.04" numOctaves="4" seed="11" result="noise"/>
        <feColorMatrix type="matrix" values="0 0 0 0 0.58  0 0 0 0 0.50  0 0 0 0 0.38  0 0 0 0.045 0"/>
      </filter>
    </defs>
    <rect width="1920" height="1080" fill="url(#vg)"/>
    <rect width="1920" height="1080" filter="url(#paper)"/>
  </svg>`;
  renderSvgToPng(xuanSvg, path.join(TEX_DIR, "xuan_warm_paper.png"), 1920);

  // 2. Oriental Shanshui Mist Scroll (distant ink-wash misty mountains at bottom 26%, 74% clean sky for poetry/scroll push!)
  const shanshuiSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <linearGradient id="sky" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#F9F7F0"/>
        <stop offset="72%" stop-color="#F3EFE4"/>
        <stop offset="100%" stop-color="#E7E3D6"/>
      </linearGradient>
      <linearGradient id="m1" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#7D969E" stop-opacity="0.16"/>
        <stop offset="100%" stop-color="#7D969E" stop-opacity="0.02"/>
      </linearGradient>
      <linearGradient id="m2" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#4B6873" stop-opacity="0.22"/>
        <stop offset="100%" stop-color="#4B6873" stop-opacity="0.04"/>
      </linearGradient>
      <linearGradient id="m3" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#2D464F" stop-opacity="0.28"/>
        <stop offset="100%" stop-color="#2D464F" stop-opacity="0.08"/>
      </linearGradient>
    </defs>
    <rect width="1920" height="1080" fill="url(#sky)"/>
    <path d="M0,840 Q260,735 540,810 T1120,775 T1650,720 L1920,765 L1920,1080 L0,1080 Z" fill="url(#m1)"/>
    <path d="M0,900 Q340,815 690,885 T1360,825 T1920,860 L1920,1080 L0,1080 Z" fill="url(#m2)"/>
    <path d="M0,965 Q420,905 860,958 T1580,910 L1920,945 L1920,1080 L0,1080 Z" fill="url(#m3)"/>
  </svg>`;
  renderSvgToPng(shanshuiSvg, path.join(TEX_DIR, "shanshui_mist_scroll.png"), 1920);

  // 3. Storybook Soft Watercolor Paper (gentle pastel peach & mint corner washes, 80% clean cream center)
  const storySvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <radialGradient id="w1" cx="8%" cy="10%" r="42%">
        <stop offset="0%" stop-color="#FDE2D2" stop-opacity="0.55"/>
        <stop offset="100%" stop-color="#FFFDF9" stop-opacity="0"/>
      </radialGradient>
      <radialGradient id="w2" cx="92%" cy="88%" r="45%">
        <stop offset="0%" stop-color="#D7EFE7" stop-opacity="0.55"/>
        <stop offset="100%" stop-color="#FFFDF9" stop-opacity="0"/>
      </radialGradient>
      <radialGradient id="w3" cx="88%" cy="12%" r="32%">
        <stop offset="0%" stop-color="#FDF1C8" stop-opacity="0.45"/>
        <stop offset="100%" stop-color="#FFFDF9" stop-opacity="0"/>
      </radialGradient>
    </defs>
    <rect width="1920" height="1080" fill="#FFFDF9"/>
    <rect width="1920" height="1080" fill="url(#w1)"/>
    <rect width="1920" height="1080" fill="url(#w2)"/>
    <rect width="1920" height="1080" fill="url(#w3)"/>
  </svg>`;
  renderSvgToPng(storySvg, path.join(TEX_DIR, "watercolor_storybook.png"), 1920);

  // 4. Eye-Care Classroom Chalkboard (matte forest slate #1E352F + subtle chalk dust smudge + warm wood trim)
  const chalkSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <radialGradient id="cb" cx="48%" cy="45%" r="68%">
        <stop offset="0%" stop-color="#26433B"/>
        <stop offset="75%" stop-color="#1D352E"/>
        <stop offset="100%" stop-color="#162923"/>
      </radialGradient>
      <filter id="dust">
        <feTurbulence type="fractalNoise" baseFrequency="0.015" numOctaves="3" seed="7"/>
        <feColorMatrix type="matrix" values="0 0 0 0 1  0 0 0 0 1  0 0 0 0 1  0 0 0 0.045 0"/>
      </filter>
    </defs>
    <rect width="1920" height="1080" fill="#B68B5E"/>
    <rect x="22" y="22" width="1876" height="1036" rx="10" fill="url(#cb)"/>
    <rect x="22" y="22" width="1876" height="1036" rx="10" filter="url(#dust)"/>
  </svg>`;
  renderSvgToPng(chalkSvg, path.join(TEX_DIR, "chalkboard_eye_care.png"), 1920);

  // 5. Rational Math/Science Dot-Grid Notebook (#FAFCFF with subtle 40px architectural dot matrix)
  let dots = [];
  for (let y = 48; y < 1040; y += 44) {
    for (let x = 48; x < 1880; x += 44) {
      dots.push(`<circle cx="${x}" cy="${y}" r="1.35" fill="#CBD5E1" fill-opacity="0.58"/>`);
    }
  }
  const gridSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <rect width="1920" height="1080" fill="#FAFCFF"/>
    ${dots.join("")}
  </svg>`;
  renderSvgToPng(gridSvg, path.join(TEX_DIR, "dotgrid_notebook.png"), 1920);

  // 6. Editorial Morning Sunlight Mesh (for high-density defense / academic reports)
  const meshSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <radialGradient id="g1" cx="88%" cy="10%" r="52%">
        <stop offset="0%" stop-color="#E6EEF6" stop-opacity="0.72"/>
        <stop offset="100%" stop-color="#F8FAFC" stop-opacity="0"/>
      </radialGradient>
      <radialGradient id="g2" cx="10%" cy="92%" r="48%">
        <stop offset="0%" stop-color="#F3ECE4" stop-opacity="0.55"/>
        <stop offset="100%" stop-color="#F8FAFC" stop-opacity="0"/>
      </radialGradient>
    </defs>
    <rect width="1920" height="1080" fill="#F8FAFC"/>
    <rect width="1920" height="1080" fill="url(#g1)"/>
    <rect width="1920" height="1080" fill="url(#g2)"/>
  </svg>`;
  renderSvgToPng(meshSvg, path.join(TEX_DIR, "editorial_sunlight_mesh.png"), 1920);
}

function buildEduVectors() {
  fs.mkdirSync(VEC_DIR, { recursive: true });

  // 1. Standard Red Tianzige (田字格) — textbook-accurate solid outer frame + dashed center crosshairs
  const makeTianzige = (strokeHex, bgHex, bgOpacity, outName) => {
    const svg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="400" height="400" viewBox="0 0 400 400">
      <rect x="8" y="8" width="384" height="384" rx="8" fill="${bgHex}" fill-opacity="${bgOpacity}" stroke="${strokeHex}" stroke-width="6"/>
      <line x1="200" y1="12" x2="200" y2="388" stroke="${strokeHex}" stroke-width="3" stroke-dasharray="10,9" stroke-opacity="0.58"/>
      <line x1="12" y1="200" x2="388" y2="200" stroke="${strokeHex}" stroke-width="3" stroke-dasharray="10,9" stroke-opacity="0.58"/>
    </svg>`;
    renderSvgToPng(svg, path.join(VEC_DIR, outName), 400);
  };
  makeTianzige("#C84B31", "#FFFDF9", 0.85, "tianzige_red.png");
  makeTianzige("#2E4A3E", "#FFFDF9", 0.75, "tianzige_ink.png");

  // 2. Mizige (米字格 — for classical poetry & calligraphy)
  const mizigeSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="400" height="400" viewBox="0 0 400 400">
    <rect x="8" y="8" width="384" height="384" rx="6" fill="#FFFDF8" fill-opacity="0.82" stroke="#B84A39" stroke-width="6"/>
    <line x1="200" y1="12" x2="200" y2="388" stroke="#B84A39" stroke-width="2.5" stroke-dasharray="10,9" stroke-opacity="0.5"/>
    <line x1="12" y1="200" x2="388" y2="200" stroke="#B84A39" stroke-width="2.5" stroke-dasharray="10,9" stroke-opacity="0.5"/>
    <line x1="14" y1="14" x2="386" y2="386" stroke="#B84A39" stroke-width="2" stroke-dasharray="8,10" stroke-opacity="0.35"/>
    <line x1="386" y1="14" x2="14" y2="386" stroke="#B84A39" stroke-width="2" stroke-dasharray="8,10" stroke-opacity="0.35"/>
  </svg>`;
  renderSvgToPng(mizigeSvg, path.join(VEC_DIR, "mizige_red.png"), 400);

  // 3. Pinyin Four-Line Three-Grid (汉语拼音标准四线三格)
  const pinyinSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="480" height="180" viewBox="0 0 480 180">
    <line x1="10" y1="24"  x2="470" y2="24"  stroke="#B85A3A" stroke-width="3" stroke-opacity="0.65"/>
    <line x1="10" y1="68"  x2="470" y2="68"  stroke="#B85A3A" stroke-width="2.5" stroke-dasharray="9,7" stroke-opacity="0.55"/>
    <line x1="10" y1="118" x2="470" y2="118" stroke="#B85A3A" stroke-width="2.5" stroke-dasharray="9,7" stroke-opacity="0.55"/>
    <line x1="10" y1="160" x2="470" y2="160" stroke="#B85A3A" stroke-width="3" stroke-opacity="0.65"/>
  </svg>`;
  renderSvgToPng(pinyinSvg, path.join(VEC_DIR, "pinyin_four_lines.png"), 480);

  // 4. English Writing Four-Line Grid (英语标准四线三格，红基准第三线)
  const engLinesSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="800" height="200" viewBox="0 0 800 200">
    <line x1="10" y1="28"  x2="790" y2="28"  stroke="#64748B" stroke-width="2.5" stroke-opacity="0.55"/>
    <line x1="10" y1="76"  x2="790" y2="76"  stroke="#64748B" stroke-width="2" stroke-dasharray="10,8" stroke-opacity="0.55"/>
    <line x1="10" y1="132" x2="790" y2="132" stroke="#D9534F" stroke-width="3" stroke-opacity="0.78"/>
    <line x1="10" y1="176" x2="790" y2="176" stroke="#64748B" stroke-width="2.5" stroke-opacity="0.55"/>
  </svg>`;
  renderSvgToPng(engLinesSvg, path.join(VEC_DIR, "english_four_lines.png"), 800);

  // 5. Traditional Vermilion Seal Stamp Frame (传统朱文印章底托)
  const sealSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="180" height="180" viewBox="0 0 180 180">
    <rect x="10" y="10" width="160" height="160" rx="14" fill="#B83B2A" fill-opacity="0.92"/>
    <rect x="18" y="18" width="144" height="144" rx="9" fill="none" stroke="#FFF8F0" stroke-width="3.5" stroke-opacity="0.85"/>
  </svg>`;
  renderSvgToPng(sealSvg, path.join(VEC_DIR, "seal_stamp_red.png"), 180);

  // 6. Oriental Ink Brush Tag Stroke (水墨笔触标题衬底，替代死板塑料胶囊！)
  const brushSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="600" height="120" viewBox="0 0 600 120">
    <path d="M24,62 C18,32 52,18 110,20 L515,24 C562,25 584,42 576,66 C568,92 532,98 480,97 L85,95 C38,94 28,82 24,62 Z"
          fill="#2B403B" fill-opacity="0.88"/>
  </svg>`;
  renderSvgToPng(brushSvg, path.join(VEC_DIR, "ink_brush_pill.png"), 600);
}

(async () => {
  await buildTextures();
  for (const f of fs.readdirSync(TEX_DIR).filter((n) => n.endsWith(".png"))) {
    const fp = path.join(TEX_DIR, f);
    const buf = await sharp(fp).png({ compressionLevel: 9, palette: true, quality: 94, effort: 7 }).toBuffer();
    fs.writeFileSync(fp, buf);
  }
  buildEduVectors();
  console.log("ASSET VAULT GENERATED & OPTIMIZED SUCCESSFULLY IN:", VAULT_DIR);
})();
