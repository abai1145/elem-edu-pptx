/**
 * Elementary Education PPTX Asset Vault Helper v2.0 (`vault_helper.js`)
 * Zero-white-background, 4ms 300DPI transparent vector & illustration engine:
 *   1. Offline 15,486 vectors:
 *      - `renderNoto(name)` -> 3,819 colorful storybook illustrations (`@iconify-json/noto`)
 *      - `renderPhosphor(name, primaryHex, accentHex)` -> 9,161 icons w/ true two-tone duotone tinting!
 *      - `renderLucide(name, hex)` -> 2,506 crisp editorial line icons
 *   2. Online zero-key 200,000+ vectors & scene illustrations (auto-cached in `03_asset_vault/icons/`):
 *      - `fetchOnlineIconify("fluent-emoji-flat:school", sizePx)` -> Microsoft Fluent Flat / OpenMoji / etc.
 *      - `fetchUndrawScene("reading", "#B85A3A", 1024)` -> Searches unDraw scene illustrations & recolors `#6c63ff` to deck palette!
 *   3. Local 1080p textures & elementary grid vectors (`texturePath`, `eduVectorPath`, `renderSvgToPng`)
 */
const fs = require("fs");
const os = require("os");
const path = require("path");
const { Resvg } = require("@resvg/resvg-js");

function resolveLabRoot() {
  if (process.env.ELEM_PPTX_WORKSPACE && fs.existsSync(process.env.ELEM_PPTX_WORKSPACE)) {
    return path.resolve(process.env.ELEM_PPTX_WORKSPACE);
  }
  for (const rel of ["..", "../../.."]) {
    const cand = path.resolve(__dirname, rel);
    if (fs.existsSync(path.join(cand, "03_asset_vault")) || fs.existsSync(path.join(cand, "package.json"))) {
      return cand;
    }
  }
  const pointerFile = path.resolve(__dirname, "..", ".workspace_path");
  if (fs.existsSync(pointerFile)) {
    const pointed = fs.readFileSync(pointerFile, "utf8").trim();
    if (pointed && fs.existsSync(pointed)) return pointed;
  }
  const defScratch = path.join(os.homedir(), ".gemini", "antigravity", "scratch", "elem-edu-pptx-lab");
  return fs.existsSync(defScratch) ? defScratch : process.cwd();
}

const LAB_ROOT = resolveLabRoot();
const VAULT_DIR = path.join(LAB_ROOT, "03_asset_vault");
const ICON_CACHE_DIR = path.join(VAULT_DIR, "icons");

let _notoData = null;
let _phData = null;

function _getNoto() {
  if (!_notoData) {
    _notoData = JSON.parse(
      fs.readFileSync(path.join(LAB_ROOT, "node_modules/@iconify-json/noto/icons.json"), "utf8")
    );
  }
  return _notoData;
}

function _getPh() {
  if (!_phData) {
    _phData = JSON.parse(
      fs.readFileSync(path.join(LAB_ROOT, "node_modules/@iconify-json/ph/icons.json"), "utf8")
    );
  }
  return _phData;
}

function renderSvgToPng(svgString, outPath, widthPx = 512) {
  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  const needsFonts = /<text[\s>]/i.test(svgString);
  const resvg = new Resvg(svgString, {
    fitTo: { mode: "width", value: widthPx },
    font: { loadSystemFonts: needsFonts },
  });
  const pngBuffer = resvg.render().asPng();
  fs.writeFileSync(outPath, pngBuffer);
  return outPath;
}

function searchNoto(keyword, limit = 15) {
  const data = _getNoto();
  const kw = keyword.toLowerCase();
  return Object.keys(data.icons).filter((k) => k.includes(kw)).slice(0, limit);
}

function renderNoto(iconName, sizePx = 512, customOutPath = null) {
  const data = _getNoto();
  let entry = data.icons[iconName];
  if (!entry && data.aliases && data.aliases[iconName]) {
    entry = data.icons[data.aliases[iconName].parent];
  }
  if (!entry) {
    throw new Error(`Noto vector '${iconName}' not found. Try searchNoto('${iconName}')`);
  }
  const w = entry.width || data.width || 128;
  const h = entry.height || data.height || 128;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}">${entry.body}</svg>`;
  const out = customOutPath || path.join(ICON_CACHE_DIR, `noto_${iconName}_${sizePx}.png`);
  if (!customOutPath && fs.existsSync(out)) return out;
  return renderSvgToPng(svg, out, sizePx);
}

function renderPhosphor(iconName, primaryHex = "#1E3A4C", accentHex = null, sizePx = 256, customOutPath = null) {
  const data = _getPh();
  const pHex = primaryHex.startsWith("#") ? primaryHex : `#${primaryHex}`;
  const aHex = accentHex ? (accentHex.startsWith("#") ? accentHex : `#${accentHex}`) : pHex;
  const key = data.icons[`${iconName}-duotone`] ? `${iconName}-duotone` : iconName;
  const entry = data.icons[key];
  if (!entry) {
    throw new Error(`Phosphor icon '${iconName}' not found.`);
  }
  const w = entry.width || data.width || 256;
  const h = entry.height || data.height || 256;
  let body = entry.body;
  if (accentHex) {
    body = body.replace(
      /<(path|circle|rect|polygon|ellipse)([^>]*?)opacity="0?\.2"([^>]*?)\/>/g,
      (m, tag, a, b) => `<${tag} fill="${aHex}"${a}opacity="0.26"${b}/>`
    );
  }
  body = body.replace(/currentColor/g, pHex);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" fill="${pHex}" color="${pHex}">${body}</svg>`;
  const tag = `${pHex.replace("#", "")}_${aHex.replace("#", "")}`;
  const out = customOutPath || path.join(ICON_CACHE_DIR, `ph_${key}_${tag}_${sizePx}.png`);
  if (!customOutPath && fs.existsSync(out)) return out;
  return renderSvgToPng(svg, out, sizePx);
}

function renderLucide(iconName, hexColor = "#1E3A4C", sizePx = 256, strokeWidth = 1.85, customOutPath = null) {
  const cleanHex = hexColor.startsWith("#") ? hexColor : `#${hexColor}`;
  const svgFile = path.join(LAB_ROOT, "node_modules/lucide-static/icons", `${iconName}.svg`);
  if (!fs.existsSync(svgFile)) {
    throw new Error(`Lucide icon '${iconName}' not found at ${svgFile}`);
  }
  let svg = fs.readFileSync(svgFile, "utf8");
  svg = svg
    .replace(/currentColor/g, cleanHex)
    .replace(/stroke-width="[^"]+"/, `stroke-width="${strokeWidth}"`);
  const tag = cleanHex.replace("#", "");
  const out = customOutPath || path.join(ICON_CACHE_DIR, `lucide_${iconName}_${tag}_${sizePx}.png`);
  if (!customOutPath && fs.existsSync(out)) return out;
  return renderSvgToPng(svg, out, sizePx);
}

async function fetchOnlineIconify(prefixAndName, sizePx = 512, colorHex = null) {
  const [prefix, name] = prefixAndName.includes(":")
    ? prefixAndName.split(":")
    : prefixAndName.split("/");
  const safeTag = `${prefix}_${name}_${colorHex ? colorHex.replace("#", "") : "orig"}_${sizePx}`;
  const out = path.join(ICON_CACHE_DIR, `online_${safeTag}.png`);
  if (fs.existsSync(out)) return out;

  let url = `https://api.iconify.design/${prefix}/${name}.svg`;
  if (colorHex) {
    const c = colorHex.startsWith("#") ? colorHex.slice(1) : colorHex;
    url += `?color=%23${c}`;
  }
  const res = await fetch(url);
  if (!res.ok) throw new Error(`Iconify fetch failed (${res.status}): ${url}`);
  const svg = await res.text();
  return renderSvgToPng(svg, out, sizePx);
}

async function fetchUndrawScene(queryKeyword, accentHex = "#B85A3A", sizePx = 1024, pickIndex = 0) {
  const cleanHex = accentHex.startsWith("#") ? accentHex : `#${accentHex}`;
  const safeKw = queryKeyword.toLowerCase().replace(/[^a-z0-9]+/g, "_");
  const out = path.join(ICON_CACHE_DIR, `undraw_${safeKw}_${pickIndex}_${cleanHex.slice(1)}_${sizePx}.png`);
  if (fs.existsSync(out)) return out;

  const searchRes = await fetch(`https://undraw.co/api/search?q=${encodeURIComponent(queryKeyword)}`, {
    headers: { "User-Agent": "Mozilla/5.0" },
  });
  if (!searchRes.ok) throw new Error(`unDraw search failed: ${searchRes.status}`);
  const data = await searchRes.json();
  const items = data.results || data.illos || data.illustrations || [];
  if (!items.length) throw new Error(`No unDraw scene found for '${queryKeyword}'`);
  const chosen = items[Math.min(pickIndex, items.length - 1)];
  const svgUrl = chosen.media || chosen.image;
  const svgRes = await fetch(svgUrl, { headers: { "User-Agent": "Mozilla/5.0" } });
  if (!svgRes.ok) throw new Error(`unDraw SVG download failed: ${svgRes.status}`);
  let svg = await svgRes.text();
  svg = svg.replace(/#6c63ff/gi, cleanHex);
  return renderSvgToPng(svg, out, sizePx);
}

/**
 * [NEW v2.5 Visual Move] Parametric Spotlight Cutout Mask (`1920x1080` PNG).
 * Dims the slide with `darkHex` at `maskOpacity`, cutting out a soft-feathered circular spotlight
 * centered at `(cxIn, cyIn)` with radius `rIn` (in inches on 13.333" x 7.5" widescreen).
 * Pair with `!!Magnifier` Morph zoom for jaw-dropping microscope / map focus transitions!
 */
function buildSpotlightMask(outPath, { cxIn = 6.667, cyIn = 3.75, rIn = 2.1, darkHex = "#13221E", maskOpacity = 0.62, ringHex = "#D4A359" } = {}) {
  const px = (v) => Math.round((v / 13.333) * 1920);
  const py = (v) => Math.round((v / 7.5) * 1080);
  const cx = px(cxIn), cy = py(cyIn), r = px(rIn);
  const dCol = darkHex.startsWith("#") ? darkHex : `#${darkHex}`;
  const rCol = ringHex.startsWith("#") ? ringHex : `#${ringHex}`;
  // Outer full-canvas rect clockwise + inner circle counter-clockwise -> evenodd punches clean transparent hole!
  const holePath = `M0,0 H1920 V1080 H0 Z M${cx - r},${cy} a${r},${r} 0 1,0 ${r * 2},0 a${r},${r} 0 1,0 -${r * 2},0 Z`;
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <radialGradient id="rimGlow" cx="${(cx / 1920 * 100).toFixed(2)}%" cy="${(cy / 1080 * 100).toFixed(2)}%" r="${(r * 1.18 / 1920 * 100).toFixed(2)}%">
        <stop offset="78%" stop-color="${dCol}" stop-opacity="0"/>
        <stop offset="100%" stop-color="${dCol}" stop-opacity="${(maskOpacity * 0.45).toFixed(2)}"/>
      </radialGradient>
    </defs>
    <path d="${holePath}" fill="${dCol}" fill-opacity="${maskOpacity}" fill-rule="evenodd"/>
    <rect width="1920" height="1080" fill="url(#rimGlow)"/>
    <circle cx="${cx}" cy="${cy}" r="${r + 4}" fill="none" stroke="${rCol}" stroke-width="5" stroke-opacity="0.88"/>
    <circle cx="${cx}" cy="${cy}" r="${r + 14}" fill="none" stroke="#FFFFFF" stroke-width="1.5" stroke-opacity="0.32" stroke-dasharray="10,8"/>
  </svg>`;
  return renderSvgToPng(svg, outPath, 1920);
}

/**
 * [NEW v2.5 Visual Move] Knockout Typography Mask (`1920x1080` or partial panel PNG).
 * Creates a clean solid/translucent cover panel with giant Chinese character(s) punched out as a transparent window,
 * allowing underlying landscape/artwork to shine through the strokes!
 */
function buildKnockoutTextMask(outPath, {
  text = "山川",
  panelHex = "#FAF8F2",
  panelOpacity = 0.90,
  fontFamily = "Noto Serif SC",
  fontSizePx = 360,
  xPct = 50,
  yPct = 54,
} = {}) {
  const pCol = panelHex.startsWith("#") ? panelHex : `#${panelHex}`;
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <mask id="koMask">
        <rect width="1920" height="1080" fill="white"/>
        <text x="${xPct}%" y="${yPct}%" text-anchor="middle" dominant-baseline="central"
              font-family="${fontFamily}" font-weight="900" font-size="${fontSizePx}" letter-spacing="18" fill="black">${text}</text>
      </mask>
    </defs>
    <rect width="1920" height="1080" fill="${pCol}" fill-opacity="${panelOpacity}" mask="url(#koMask)"/>
  </svg>`;
  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  const resvg = new Resvg(svg, {
    fitTo: { mode: "width", value: 1920 },
    font: { loadSystemFonts: true },
  });
  fs.writeFileSync(outPath, resvg.render().asPng());
  return outPath;
}

/**
 * [NEW v4.0 Visual Move] Frosted Metallic / Pastel Scratch-off Coating Card PNG (`buildScratchCoating`).
 * Pair with `ppt_motion_kit.py` `"scratch_cards": ["Mask_1"]` (remember to set `objectName: "Mask_1"` on `addImage` or `roundRect`!).
 * Clicking the coating on screen smoothly erases it like a classroom scratch-off ticket!
 */
function buildScratchCoating(outPath, {
  wPx = 640,
  hPx = 360,
  baseHex = "#CBD5E1",
  stripeHex = "#E2E8F0",
  borderHex = "#94A3B8",
  labelText = "?",
  labelColor = "#475569",
  fontSizePx = 72,
} = {}) {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <defs>
      <pattern id="diag" width="28" height="28" patternTransform="rotate(35 0 0)" patternUnits="userSpaceOnUse">
        <rect width="28" height="28" fill="${baseHex}"/>
        <rect width="12" height="28" fill="${stripeHex}" fill-opacity="0.65"/>
      </pattern>
    </defs>
    <rect x="4" y="4" width="${wPx - 8}" height="${hPx - 8}" rx="22" fill="url(#diag)" stroke="${borderHex}" stroke-width="4" stroke-dasharray="12,8"/>
    <text x="50%" y="52%" text-anchor="middle" dominant-baseline="central"
          font-family="Noto Sans SC, Microsoft YaHei, Arial" font-weight="800" font-size="${fontSizePx}" fill="${labelColor}">${labelText}</text>
  </svg>`;
  return renderSvgToPng(svg, outPath, wPx);
}

function texturePath(name) {
  return path.join(VAULT_DIR, "textures", name.endsWith(".png") ? name : `${name}.png`);
}

function eduVectorPath(name) {
  return path.join(VAULT_DIR, "edu_vectors", name.endsWith(".png") ? name : `${name}.png`);
}

module.exports = {
  VAULT_DIR,
  renderSvgToPng,
  searchNoto,
  renderNoto,
  renderPhosphor,
  renderLucide,
  fetchOnlineIconify,
  fetchUndrawScene,
  buildSpotlightMask,
  buildKnockoutTextMask,
  buildScratchCoating,
  texturePath,
  eduVectorPath,
};
