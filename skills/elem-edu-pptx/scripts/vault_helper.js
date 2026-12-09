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
  texturePath,
  eduVectorPath,
};
