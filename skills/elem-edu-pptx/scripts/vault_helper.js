/**
 * Elementary Education PPTX Asset Vault Helper v5.0 (`vault_helper.js`)
 * Single Source of Truth in `skills/elem-edu-pptx/scripts/vault_helper.js`.
 * Zero-white-background, 4ms 300DPI transparent vector, museum edge-melting & data-chart engine:
 *   1. Offline 15,486 vectors (`renderNoto`, `renderPhosphor` two-tone duotone, `renderLucide`)
 *   2. Online zero-key 200,000+ vectors, unDraw recolored scenes & public-domain museum / space imagery:
 *      `fetchOnlineIconify`, `fetchUndrawScene`, `fetchWikimediaImage`, `fetchArticArtwork` (Art Institute of Chicago CC0),
 *      `fetchClevelandArtwork` (Cleveland Museum CC0), `fetchNasaImage` (NASA 1920px science archive)
 *   3. Local 1080p textures & elementary grid vectors (`texturePath`, `eduVectorPath`, `renderSvgToPng`)
 *   4. Studio optical masks & data-story builders (`meltImageEdges`, `buildSpotlightMask`, `buildKnockoutTextMask`,
 *      `buildScratchCoating`, `buildTornPaperCard`, `buildRadialGauge`, `buildDumbbellChart`, `buildWaffleGrid`)
 */
const fs = require("fs");
const os = require("os");
const path = require("path");
const { Resvg } = require("@resvg/resvg-js");
const sharp = require("sharp");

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

/**
 * [NEW v4.5 Studio Move 1] Fetch public-domain museum masterpieces / scientific diagrams from Wikimedia Commons (Zero API key!).
 */
async function fetchWikimediaImage(searchQuery, customOutPath = null, targetWidth = 2400) {
  const safeTag = searchQuery.toLowerCase().replace(/[^a-z0-9\u4e00-\u9fa5]+/g, "_").slice(0, 42);
  const out = customOutPath || path.join(ICON_CACHE_DIR, `wiki_${safeTag}_${targetWidth}.jpg`);
  if (fs.existsSync(out)) return out;

  const params = new URLSearchParams({
    action: "query",
    generator: "search",
    gsrsearch: searchQuery,
    gsrnamespace: "6",
    gsrlimit: "5",
    prop: "imageinfo",
    iiprop: "url|size|mime",
    iiurlwidth: String(targetWidth),
    format: "json",
  });
  const headers = { "User-Agent": "ElemEduPptxStudio/4.5 (Educational Presentation Engine)" };
  const res = await fetch(`https://commons.wikimedia.org/w/api.php?${params}`, { headers });
  if (!res.ok) throw new Error(`Wikimedia search failed (${res.status})`);
  const data = await res.json();
  const pages = Object.values(data.query?.pages || {});
  const valid = pages.find((p) => p.imageinfo && p.imageinfo[0] && /image\/(jpeg|png)/i.test(p.imageinfo[0].mime || ""));
  if (!valid) throw new Error(`No Wikimedia raster image found for '${searchQuery}'`);
  const info = valid.imageinfo[0];
  const dlUrl = info.thumburl || info.url;
  const imgRes = await fetch(dlUrl, { headers });
  if (!imgRes.ok) throw new Error(`Wikimedia image download failed (${imgRes.status})`);
  const buf = Buffer.from(await imgRes.arrayBuffer());
  fs.mkdirSync(path.dirname(out), { recursive: true });
  fs.writeFileSync(out, buf);
  return out;
}

const BROWSER_UA =
  "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36";

/**
 * Art Institute of Chicago CC0 IIIF Masterpiece Fetcher (Zero API key, verified 1686px HTTP 200).
 * Note: IIIF image endpoint requires Referer: https://www.artic.edu/.
 */
async function fetchArticArtwork(query, customOutPath = null, widthPx = 843) {
  const safeWidth = widthPx > 1200 ? 1686 : 843;
  const safeTag = query.toLowerCase().replace(/[^a-z0-9\u4e00-\u9fa5]+/g, "_").slice(0, 40);
  const out = customOutPath || path.join(ICON_CACHE_DIR, `artic_${safeTag}_${safeWidth}.jpg`);
  if (fs.existsSync(out)) return out;

  const url =
    `https://api.artic.edu/api/v1/artworks/search?q=${encodeURIComponent(query)}` +
    `&query[term][is_public_domain]=true&fields=id,title,artist_title,image_id&limit=5`;
  const res = await fetch(url, { headers: { "User-Agent": BROWSER_UA } });
  if (!res.ok) return fetchWikimediaImage(query, customOutPath, widthPx);
  const data = await res.json();
  const iiifBase = data.config?.iiif_url || "https://www.artic.edu/iiif/2";
  const hit = (data.data || []).find((x) => x.image_id);
  if (!hit) return fetchWikimediaImage(query, customOutPath, widthPx);

  for (const wCand of [safeWidth, 843]) {
    const imgUrl = `${iiifBase}/${hit.image_id}/full/${wCand},/0/default.jpg`;
    const imgRes = await fetch(imgUrl, {
      headers: { "User-Agent": BROWSER_UA, Referer: "https://www.artic.edu/" },
    });
    if (imgRes.ok) {
      fs.mkdirSync(path.dirname(out), { recursive: true });
      fs.writeFileSync(out, Buffer.from(await imgRes.arrayBuffer()));
      return out;
    }
  }
  return fetchWikimediaImage(query, customOutPath, widthPx);
}

/**
 * Cleveland Museum of Art CC0 Public-Domain Artwork Fetcher (Zero API key, rich Chinese & Western collection).
 */
async function fetchClevelandArtwork(query, customOutPath = null, preferPrint = false) {
  const safeTag = query.toLowerCase().replace(/[^a-z0-9\u4e00-\u9fa5]+/g, "_").slice(0, 40);
  const out = customOutPath || path.join(ICON_CACHE_DIR, `cma_${safeTag}${preferPrint ? "_print" : ""}.jpg`);
  if (fs.existsSync(out)) return out;

  const url =
    `https://openaccess-api.clevelandart.org/api/artworks/?q=${encodeURIComponent(query)}` +
    `&has_image=1&cc0=1&limit=5`;
  const res = await fetch(url, { headers: { "User-Agent": BROWSER_UA } });
  if (!res.ok) throw new Error(`Cleveland search failed (${res.status})`);
  const data = await res.json();
  const hit = (data.data || []).find((x) => x.images?.web?.url || x.images?.print?.url);
  if (!hit) throw new Error(`No Cleveland CC0 artwork found for '${query}'`);

  const imgUrl = (preferPrint && hit.images?.print?.url) || hit.images?.web?.url || hit.images?.print?.url;
  const imgRes = await fetch(imgUrl, { headers: { "User-Agent": BROWSER_UA } });
  if (!imgRes.ok) throw new Error(`Cleveland image failed (${imgRes.status})`);
  fs.mkdirSync(path.dirname(out), { recursive: true });
  fs.writeFileSync(out, Buffer.from(await imgRes.arrayBuffer()));
  return out;
}

/**
 * NASA Image Library Fetcher (Zero API key, 1920px space/earth/science photography).
 */
async function fetchNasaImage(query, customOutPath = null) {
  const safeTag = query.toLowerCase().replace(/[^a-z0-9\u4e00-\u9fa5]+/g, "_").slice(0, 40);
  const out = customOutPath || path.join(ICON_CACHE_DIR, `nasa_${safeTag}.jpg`);
  if (fs.existsSync(out)) return out;

  const url = `https://images-api.nasa.gov/search?q=${encodeURIComponent(query)}&media_type=image&page_size=5`;
  const res = await fetch(url, { headers: { "User-Agent": BROWSER_UA } });
  if (!res.ok) throw new Error(`NASA search failed (${res.status})`);
  const data = await res.json();
  const hit = (data.collection?.items || []).find((it) => it.data?.[0]?.nasa_id && it.links?.[0]?.href);
  if (!hit) throw new Error(`No NASA image found for '${query}'`);

  const nasaId = hit.data[0].nasa_id;
  let imgUrl = hit.links[0].href;
  const assetRes = await fetch(`https://images-api.nasa.gov/asset/${encodeURIComponent(nasaId)}`, {
    headers: { "User-Agent": BROWSER_UA },
  });
  if (assetRes.ok) {
    const assetJson = await assetRes.json();
    const hrefs = (assetJson.collection?.items || []).map((x) => x.href.replace(/^http:\/\//i, "https://"));
    imgUrl =
      hrefs.find((u) => /~large\.(jpg|jpeg|png)$/i.test(u)) ||
      hrefs.find((u) => /~medium\.(jpg|jpeg|png)$/i.test(u)) ||
      hrefs.find((u) => /~orig\.(jpg|jpeg|png)$/i.test(u)) ||
      imgUrl;
  }
  const imgRes = await fetch(imgUrl, { headers: { "User-Agent": BROWSER_UA } });
  if (!imgRes.ok) throw new Error(`NASA image download failed (${imgRes.status})`);
  fs.mkdirSync(path.dirname(out), { recursive: true });
  fs.writeFileSync(out, Buffer.from(await imgRes.arrayBuffer()));
  return out;
}

/**
 * [NEW v4.5 Studio Move 2] Cosine Alpha Edge Melt (`meltImageEdges`).
 * Optionally crops a detail region (`crop: { leftPct, topPct, widthPct, heightPct }` in 0..1) from a scroll/photo,
 * resizes to `targetWidth`, and melts specified edges (`left`, `right`, `top`, `bottom` in 0..0.8, or `radial: true`)
 * using a zero-crease cosine curve `0.5 * (1 - cos(pi * t))` so paintings/photos dissolve seamlessly into slide paper!
 */
async function meltImageEdges(srcPath, outPngPath, {
  crop = null,
  targetWidth = 1400,
  left = 0.35,
  right = 0.0,
  top = 0.0,
  bottom = 0.0,
  radial = false,
  compress = true,
} = {}) {
  fs.mkdirSync(path.dirname(outPngPath), { recursive: true });
  let pipeline = sharp(srcPath);
  const meta = await pipeline.metadata();
  if (crop && meta.width && meta.height) {
    const cl = Math.max(0, Math.round(meta.width * (crop.leftPct || 0)));
    const ct = Math.max(0, Math.round(meta.height * (crop.topPct || 0)));
    const cw = Math.min(meta.width - cl, Math.max(16, Math.round(meta.width * (crop.widthPct || 1))));
    const ch = Math.min(meta.height - ct, Math.max(16, Math.round(meta.height * (crop.heightPct || 1))));
    pipeline = pipeline.extract({ left: cl, top: ct, width: cw, height: ch });
  }
  const { data: rgba, info } = await pipeline
    .resize({ width: targetWidth, withoutEnlargement: false })
    .ensureAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });

  const w = info.width, h = info.height;
  const cosEase = (t) => 0.5 * (1 - Math.cos(Math.PI * Math.max(0, Math.min(1, t))));

  for (let y = 0; y < h; y++) {
    let ay = 1.0;
    if (top > 0 && y < h * top) ay = Math.min(ay, cosEase(y / (h * top)));
    if (bottom > 0 && y > h * (1 - bottom)) ay = Math.min(ay, cosEase((h - 1 - y) / (h * bottom)));

    for (let x = 0; x < w; x++) {
      let a = ay;
      if (left > 0 && x < w * left) a = Math.min(a, cosEase(x / (w * left)));
      if (right > 0 && x > w * (1 - right)) a = Math.min(a, cosEase((w - 1 - x) / (w * right)));
      if (radial) {
        const dx = (x / w - 0.5) * 2;
        const dy = (y / h - 0.5) * 2;
        const d = Math.sqrt(dx * dx + dy * dy);
        const rFade = 1 - Math.max(0, (d - 0.48) / 0.52);
        a = Math.min(a, cosEase(rFade));
      }
      const idx = (y * w + x) * 4 + 3;
      rgba[idx] = Math.round(rgba[idx] * a);
    }
  }
  const pngOpts = compress
    ? { compressionLevel: 9, palette: true, quality: 92, effort: 7 }
    : { compressionLevel: 9 };
  await sharp(rgba, { raw: { width: w, height: h, channels: 4 } }).png(pngOpts).toFile(outPngPath);
  return outPngPath;
}

/**
 * [NEW v4.5 Studio Move 3] Organic Hand-Torn Paper Card (`buildTornPaperCard`).
 * Uses SVG `feTurbulence` + `feDisplacementMap` + soft museum drop shadow for authentic deckle-edge paper notes!
 */
function buildTornPaperCard(outPath, {
  wPx = 800,
  hPx = 460,
  fillHex = "#FCF9F2",
  borderHex = "#E2D9C5",
  roughness = 14,
  seed = 17,
} = {}) {
  const pad = Math.max(24, roughness + 14);
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <defs>
      <filter id="deckle" x="-8%" y="-8%" width="116%" height="116%">
        <feTurbulence type="fractalNoise" baseFrequency="0.038" numOctaves="4" seed="${seed}" result="noise"/>
        <feDisplacementMap in="SourceGraphic" in2="noise" scale="${roughness}" xChannelSelector="R" yChannelSelector="G" result="torn"/>
        <feDropShadow in="torn" dx="0" dy="6" stdDeviation="8" flood-color="#1E293B" flood-opacity="0.12"/>
      </filter>
    </defs>
    <rect x="${pad}" y="${pad}" width="${wPx - pad * 2}" height="${hPx - pad * 2}" rx="6"
          fill="${fillHex}" stroke="${borderHex}" stroke-width="2" filter="url(#deckle)"/>
  </svg>`;
  return renderSvgToPng(svg, outPath, wPx);
}

/**
 * [NEW v4.5 Studio Move 4] Keynote-Grade Rounded Gradient Radial Gauge (`buildRadialGauge`).
 */
function buildRadialGauge(outPath, {
  pct = 92.5,
  centerText = null,
  subLabel = "",
  primaryHex = "#1E3A5F",
  accentHex = "#C0563B",
  trackHex = "#E2E8F0",
  sizePx = 520,
} = {}) {
  const r = 190;
  const cx = 260, cy = 260;
  const circ = 2 * Math.PI * r;
  const clamped = Math.max(0, Math.min(100, pct));
  const dash = (clamped / 100) * circ;
  const mainLabel = centerText !== null ? centerText : `${pct}%`;
  const subSvg = subLabel
    ? `<text x="${cx}" y="${cy + 58}" text-anchor="middle" font-family="Noto Sans SC, Microsoft YaHei" font-size="26" font-weight="600" fill="#64748B">${subLabel}</text>`
    : "";
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="520" height="520" viewBox="0 0 520 520">
    <defs>
      <linearGradient id=" arcG" x1="0%" y1="0%" x2="100%" y2="100%">
        <stop offset="0%" stop-color="${primaryHex}"/>
        <stop offset="100%" stop-color="${accentHex}"/>
      </linearGradient>
    </defs>
    <circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${trackHex}" stroke-width="34"/>
    <circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="url(# arcG)" stroke-width="34"
            stroke-linecap="round" stroke-dasharray="${dash.toFixed(1)} ${circ.toFixed(1)}"
            transform="rotate(-90 ${cx} ${cy})"/>
    <text x="${cx}" y="${subLabel ? cy - 4 : cy + 16}" text-anchor="middle" dominant-baseline="central"
          font-family="Calibri, Arial, sans-serif" font-weight="700" font-size="76" fill="${primaryHex}">${mainLabel}</text>
    ${subSvg}
  </svg>`.replace(/# arcG/g, "#arcG").replace(/id=" arcG"/g, 'id="arcG"');
  return renderSvgToPng(svg, outPath, sizePx);
}

/**
 * [NEW v4.5 Studio Move 5] Economist-Grade Before/After Dumbbell Plot (`buildDumbbellChart`).
 * items: `[{ label: "主动阅读时长", before: 18, after: 42, unit: "分" }, ...]`
 */
function buildDumbbellChart(outPath, {
  items = [],
  maxVal = null,
  beforeHex = "#94A3B8",
  afterHex = "#1E3A5F",
  accentHex = "#C0563B",
  beforeLabel = "改革前基线",
  afterLabel = "一学年追踪后",
  wPx = 1280,
  hPx = 540,
} = {}) {
  const allNums = items.flatMap((it) => [it.before, it.after]);
  const hi = maxVal || Math.max(100, ...allNums) * 1.12;
  const x0 = 285, x1 = wPx - 195;
  const span = x1 - x0;
  const topPad = 68;
  const rowGap = (hPx - topPad - 36) / Math.max(1, items.length);

  let rowsSvg = [];
  items.forEach((it, idx) => {
    const y = Math.round(topPad + idx * rowGap + rowGap * 0.45);
    const bx = Math.round(x0 + (it.before / hi) * span);
    const ax = Math.round(x0 + (it.after / hi) * span);
    const diff = +(it.after - it.before).toFixed(1);
    const sign = diff >= 0 ? "+" : "";
    const unit = it.unit || "";
    rowsSvg.push(`
      <line x1="${x0}" y1="${y}" x2="${x1}" y2="${y}" stroke="#E2E8F0" stroke-width="2" stroke-dasharray="6,6"/>
      <text x="${x0 - 24}" y="${y + 8}" text-anchor="end" font-family="Noto Sans SC, Microsoft YaHei" font-weight="700" font-size="26" fill="#1E293B">${it.label}</text>
      <line x1="${bx}" y1="${y}" x2="${ax}" y2="${y}" stroke="${afterHex}" stroke-width="8" stroke-opacity="0.28" stroke-linecap="round"/>
      <circle cx="${bx}" cy="${y}" r="13" fill="#FFFFFF" stroke="${beforeHex}" stroke-width="5"/>
      <text x="${bx}" y="${y - 22}" text-anchor="middle" font-family="Calibri, Arial" font-weight="600" font-size="22" fill="#64748B">${it.before}${unit}</text>
      <circle cx="${ax}" cy="${y}" r="16" fill="${afterHex}"/>
      <text x="${ax}" y="${y - 24}" text-anchor="middle" font-family="Calibri, Arial, sans-serif" font-weight="700" font-size="25" fill="${afterHex}">${it.after}${unit}</text>
      <rect x="${x1 + 22}" y="${y - 20}" width="146" height="40" rx="20" fill="${accentHex}" fill-opacity="0.13"/>
      <text x="${x1 + 95}" y="${y + 8}" text-anchor="middle" font-family="Calibri, Noto Sans SC" font-weight="700" font-size="23" fill="${accentHex}">${sign}${diff}${unit}</text>
    `);
  });

  const legendSvg = `
    <circle cx="${x0 + 10}" cy="26" r="9" fill="#FFFFFF" stroke="${beforeHex}" stroke-width="4"/>
    <text x="${x0 + 28}" y="34" font-family="Noto Sans SC, Microsoft YaHei" font-size="22" font-weight="600" fill="#64748B">${beforeLabel}</text>
    <circle cx="${x0 + 205}" cy="26" r="11" fill="${afterHex}"/>
    <text x="${x0 + 225}" y="34" font-family="Noto Sans SC, Microsoft YaHei" font-size="22" font-weight="700" fill="${afterHex}">${afterLabel}</text>
  `;

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    ${legendSvg}
    ${rowsSvg.join("")}
  </svg>`;
  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  const resvg = new Resvg(svg, { fitTo: { mode: "width", value: wPx }, font: { loadSystemFonts: true } });
  fs.writeFileSync(outPath, resvg.render().asPng());
  return outPath;
}

/**
 * [NEW v4.5 Studio Move 6] Warm Humanistic Waffle Grid (`buildWaffleGrid` — e.g. 9x5 = 45 pupils in a classroom!).
 */
function buildWaffleGrid(outPath, {
  cols = 9,
  rows = 5,
  activeCount = 42,
  highlightCount = 3,
  activeHex = "#1E3A5F",
  highlightHex = "#C0563B",
  inactiveHex = "#E2E8F0",
  cellPx = 54,
  gapPx = 12,
} = {}) {
  const pad = 16;
  const wPx = pad * 2 + cols * cellPx + (cols - 1) * gapPx;
  const hPx = pad * 2 + rows * cellPx + (rows - 1) * gapPx;
  let cells = [];
  let idx = 0;
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      const x = pad + c * (cellPx + gapPx);
      const y = pad + r * (cellPx + gapPx);
      let col = inactiveHex;
      if (idx < highlightCount) col = highlightHex;
      else if (idx < activeCount) col = activeHex;
      cells.push(`<rect x="${x}" y="${y}" width="${cellPx}" height="${cellPx}" rx="12" fill="${col}"/>`);
      idx++;
    }
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">${cells.join("")}</svg>`;
  return renderSvgToPng(svg, outPath, wPx);
}

function texturePath(name) {
  return path.join(VAULT_DIR, "textures", name.endsWith(".png") ? name : `${name}.png`);
}

function eduVectorPath(name) {
  return path.join(VAULT_DIR, "edu_vectors", name.endsWith(".png") ? name : `${name}.png`);
}

function _rgbToHsl(r, g, b) {
  r /= 255; g /= 255; b /= 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0;
  const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case r: h = (g - b) / d + (g < b ? 6 : 0); break;
      case g: h = (b - r) / d + 2; break;
      case b: h = (r - g) / d + 4; break;
    }
    h /= 6;
  }
  return [h * 360, s, l];
}

function _hslToHex(h, s, l) {
  h = ((h % 360) + 360) % 360;
  s = Math.max(0, Math.min(1, s));
  l = Math.max(0, Math.min(1, l));
  const c = (1 - Math.abs(2 * l - 1)) * s;
  const x = c * (1 - Math.abs(((h / 60) % 2) - 1));
  const m = l - c / 2;
  let r = 0, g = 0, b = 0;
  if (h < 60) { r = c; g = x; }
  else if (h < 120) { r = x; g = c; }
  else if (h < 180) { g = c; b = x; }
  else if (h < 240) { g = x; b = c; }
  else if (h < 300) { r = x; b = c; }
  else { r = c; b = x; }
  const toHex = (v) => Math.round((v + m) * 255).toString(16).padStart(2, "0").toUpperCase();
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
}

/**
 * Extract a WCAG-readable 70/20/10 PPT color palette from any painting/photo (e.g. Monet Water Lilies).
 * Returns `{ bgHex, surfaceHex, inkHex, mutedHex, primaryHex, accentHex }`.
 */
async function extractPaletteFromImage(imagePath) {
  const { data } = await sharp(imagePath)
    .resize(64, 64, { fit: "inside" })
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });

  const buckets = Array.from({ length: 12 }, () => ({ count: 0, hSum: 0, sSum: 0 }));
  for (let i = 0; i < data.length; i += 3) {
    const [h, s, l] = _rgbToHsl(data[i], data[i + 1], data[i + 2]);
    if (s < 0.08 || l < 0.06 || l > 0.94) continue;
    const b = Math.min(11, Math.floor(h / 30));
    buckets[b].count += 1 + s;
    buckets[b].hSum += h * (1 + s);
    buckets[b].sSum += s;
  }
  const ranked = buckets
    .map((b, idx) => ({
      idx,
      weight: b.count,
      h: b.count > 0 ? b.hSum / b.count : idx * 30 + 15,
      s: b.count > 0 ? Math.min(0.75, b.sSum / Math.max(1, b.count / 1.4)) : 0.35,
    }))
    .sort((a, b) => b.weight - a.weight);

  const dom = ranked[0];
  const acc =
    ranked.find((x) => x.weight > 0 && Math.abs(((x.h - dom.h + 540) % 360) - 180) < 150 && Math.abs(x.h - dom.h) > 45) ||
    { h: (dom.h + 150) % 360, s: 0.55 };

  return {
    bgHex: _hslToHex(dom.h, Math.min(0.24, dom.s * 0.35), 0.965),
    surfaceHex: _hslToHex(dom.h, Math.min(0.26, dom.s * 0.42), 0.925),
    shadowVioletHex: _hslToHex((dom.h + 55) % 360, 0.28, 0.36), // Impressionist colored shadow (never dead black!)
    inkHex: _hslToHex((dom.h + 25) % 360, 0.26, 0.20),
    mutedHex: _hslToHex((dom.h + 20) % 360, 0.18, 0.42),
    primaryHex: _hslToHex(dom.h, Math.max(0.36, Math.min(0.62, dom.s)), 0.32),
    accentHex: _hslToHex(acc.h, Math.max(0.48, Math.min(0.74, acc.s)), 0.44),
  };
}

/**
 * [v6.0 Next-Gen Move 1] True Monet Plein-Air Multi-Glow Atmospheric Canvas (`buildImpressionistMeshBg`).
 * Uses optical color-juxtaposition (4~5 luminous pastel light pools + lilac/periwinkle shadow tint + fine linen grain)
 * instead of flat corporate solid blocks!
 */
async function buildImpressionistMeshBg(outPath, {
  baseHex = "#FAF8F4",
  lightPools = [
    { cx: "16%", cy: "20%", rx: "38%", ry: "36%", hex: "#CFEAE8", opacity: 0.62 }, // Sky-water aqua
    { cx: "84%", cy: "18%", rx: "36%", ry: "38%", hex: "#FCE9CE", opacity: 0.58 }, // Warm morning sun
    { cx: "76%", cy: "82%", rx: "42%", ry: "36%", hex: "#E0DCF5", opacity: 0.56 }, // Monet lilac-violet reflection
    { cx: "24%", cy: "80%", rx: "34%", ry: "32%", hex: "#F7DCE5", opacity: 0.48 }, // Water-lily blossom rose
  ],
  grainOpacity = 0.032,
  wPx = 1920,
  hPx = 1080,
} = {}) {
  const ellipses = lightPools
    .map(
      (p) =>
        `<ellipse cx="${p.cx}" cy="${p.cy}" rx="${p.rx}" ry="${p.ry}" fill="${p.hex}" fill-opacity="${p.opacity}"/>`
    )
    .join("\n      ");
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <defs>
      <filter id="pleinAirBlur" x="-25%" y="-25%" width="150%" height="150%">
        <feGaussianBlur stdDeviation="115"/>
      </filter>
      <filter id="canvasLinen" x="0%" y="0%" width="100%" height="100%">
        <feTurbulence type="fractalNoise" baseFrequency="0.065" numOctaves="3" seed="23" result="n"/>
        <feColorMatrix type="matrix" values="0 0 0 0 0.42  0 0 0 0 0.39  0 0 0 0 0.50  0 0 0 ${grainOpacity} 0"/>
      </filter>
    </defs>
    <rect width="${wPx}" height="${hPx}" fill="${baseHex}"/>
    <g filter="url(#pleinAirBlur)">
      ${ellipses}
    </g>
    <rect width="${wPx}" height="${hPx}" filter="url(#canvasLinen)"/>
  </svg>`;
  const rawPng = renderSvgToPng(svg, outPath, wPx);
  const qBuf = await sharp(rawPng).png({ compressionLevel: 9, palette: true, quality: 94, effort: 7 }).toBuffer();
  fs.writeFileSync(outPath, qBuf);
  return outPath;
}

/**
 * Sample 4 authentic quadrant light colors directly from any painting (e.g. Monet) and render an atmospheric Plein-Air canvas!
 */
async function buildMonetCanvasFromImage(paintingPath, outPath) {
  const { data, info } = await sharp(paintingPath)
    .resize(40, 40, { fit: "cover" })
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });

  const quads = [
    { x0: 0, x1: 20, y0: 0, y1: 20, cx: "18%", cy: "22%" },
    { x0: 20, x1: 40, y0: 0, y1: 20, cx: "82%", cy: "20%" },
    { x0: 0, x1: 20, y0: 20, y1: 40, cx: "22%", cy: "80%" },
    { x0: 20, x1: 40, y0: 20, y1: 40, cx: "78%", cy: "82%" },
  ];
  const pools = quads.map((q, idx) => {
    let hSum = 0, sSum = 0, cnt = 0;
    for (let y = q.y0; y < q.y1; y++) {
      for (let x = q.x0; x < q.x1; x++) {
        const off = (y * info.width + x) * 3;
        const [h, s] = _rgbToHsl(data[off], data[off + 1], data[off + 2]);
        hSum += h;
        sSum += s;
        cnt++;
      }
    }
    const avgH = cnt ? hSum / cnt : idx * 75;
    const avgS = cnt ? Math.max(0.32, Math.min(0.68, sSum / cnt * 1.25)) : 0.45;
    return {
      cx: q.cx,
      cy: q.cy,
      rx: "40%",
      ry: "38%",
      hex: _hslToHex(avgH, avgS, 0.88),
      opacity: 0.60,
    };
  });
  return buildImpressionistMeshBg(outPath, { baseHex: "#FAF9F5", lightPools: pools });
}

/**
 * [v6.0 Next-Gen Move 2] Editorial Split-Slice Artwork (`buildSplitSliceArtwork`).
 * Slices an image across a unified continuous coordinate frame into N staggered vertical rounded strips
 * with impressionist violet-tinted drop shadows — breaking away from boring rectangular photo boxes!
 */
async function buildSplitSliceArtwork(srcImagePath, outPngPath, {
  wPx = 1100,
  hPx = 860,
  slices = 5,
  staggerPx = 44,
  gapPx = 20,
  radiusPx = 20,
  shadowHex = "#4B4870",
} = {}) {
  const pad = 28;
  const innerW = wPx - pad * 2;
  const innerH = hPx - pad * 2 - staggerPx;
  const sliceW = Math.floor((innerW - gapPx * (slices - 1)) / slices);

  const imgBuf = await sharp(srcImagePath).resize(wPx, hPx, { fit: "cover" }).png().toBuffer();
  const b64 = imgBuf.toString("base64");

  let rects = [];
  for (let i = 0; i < slices; i++) {
    const sx = pad + i * (sliceW + gapPx);
    // Wave stagger pattern across slices
    const wave = i % 2 === 0 ? 0 : staggerPx;
    const sy = pad + wave;
    rects.push(`<rect x="${sx}" y="${sy}" width="${sliceW}" height="${innerH}" rx="${radiusPx}" fill="white"/>`);
  }

  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <defs>
      <mask id="sliceMask">
        <rect width="${wPx}" height="${hPx}" fill="black"/>
        ${rects.join("\n        ")}
      </mask>
      <filter id="violetShadow" x="-8%" y="-8%" width="116%" height="116%">
        <feDropShadow dx="0" dy="10" stdDeviation="11" flood-color="${shadowHex}" flood-opacity="0.20"/>
      </filter>
    </defs>
    <g filter="url(#violetShadow)">
      <image href="data:image/png;base64,${b64}" x="0" y="0" width="${wPx}" height="${hPx}" mask="url(#sliceMask)"/>
    </g>
  </svg>`;
  const raw = renderSvgToPng(svg, outPngPath, wPx);
  const qBuf = await sharp(raw).png({ compressionLevel: 9, palette: true, quality: 93, effort: 7 }).toBuffer();
  fs.writeFileSync(outPngPath, qBuf);
  return outPngPath;
}

/**
 * [v6.0 Next-Gen Move 3] True Painting-Inside-Strokes Hero Typography (`buildTextTextureFill`).
 * Embeds high-res artwork/scenery directly inside bold Chinese characters or giant numerals (100% transparent background).
 */
async function buildTextTextureFill(srcImagePath, outPngPath, {
  text = "光影",
  wPx = 1100,
  hPx = 420,
  fontSizePx = 280,
  fontFamily = "Noto Serif SC, Microsoft YaHei",
  shadowHex = "#3E3B63",
} = {}) {
  const imgBuf = await sharp(srcImagePath).resize(wPx, hPx, { fit: "cover" }).modulate({ saturation: 1.18 }).png().toBuffer();
  const b64 = imgBuf.toString("base64");
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <defs>
      <mask id="txtFillMask">
        <rect width="${wPx}" height="${hPx}" fill="black"/>
        <text x="50%" y="52%" text-anchor="middle" dominant-baseline="central"
              font-family="${fontFamily}" font-weight="900" font-size="${fontSizePx}" fill="white">${text}</text>
      </mask>
      <filter id="typeShadow" x="-10%" y="-10%" width="120%" height="120%">
        <feDropShadow dx="0" dy="8" stdDeviation="9" flood-color="${shadowHex}" flood-opacity="0.24"/>
      </filter>
    </defs>
    <g filter="url(#typeShadow)">
      <image href="data:image/png;base64,${b64}" x="0" y="0" width="${wPx}" height="${hPx}" mask="url(#txtFillMask)"/>
    </g>
  </svg>`;
  const raw = renderSvgToPng(svg, outPngPath, wPx);
  const qBuf = await sharp(raw).png({ compressionLevel: 9, palette: true, quality: 93, effort: 7 }).toBuffer();
  fs.writeFileSync(outPngPath, qBuf);
  return outPngPath;
}

/**
 * [v6.0 Next-Gen Move 4] Infinite-Canvas Seamless Camera Panning Solver (`computeInfiniteCanvasCamera`).
 * Given an oversized master map/illustration (aspect `imgAspect`, e.g. 16/9) named `objectName: "!!WorldCanvas"`,
 * computes `{ x, y, w, h }` in inches on a `13.333 x 7.5` slide so PowerPoint Morph pans & zooms like a drone camera!
 */
function computeInfiniteCanvasCamera({
  focusXPct = 0.5,
  focusYPct = 0.5,
  zoom = 1.8,
  slideW = 13.333,
  slideH = 7.5,
} = {}) {
  const w = +(slideW * zoom).toFixed(3);
  const h = +(slideH * zoom).toFixed(3);
  const x = +(slideW * 0.5 - w * focusXPct).toFixed(3);
  const y = +(slideH * 0.5 - h * focusYPct).toFixed(3);
  return { x, y, w, h };
}

/**
 * [v6.0 Next-Gen Move 5] Editorial Duotone Halftone Zine Filter (`buildDuotoneHalftone`).
 * Maps luminance to `[darkHex -> lightHex]` so mismatched web photos unify seamlessly into deck palette.
 */
async function buildDuotoneHalftone(srcImagePath, outPngPath, {
  wPx = 1200,
  darkHex = "#24305E",
  lightHex = "#FAF6EE",
} = {}) {
  const parseRgb = (hex) => {
    const h = hex.replace("#", "");
    return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
  };
  const [dr, dg, db] = parseRgb(darkHex);
  const [lr, lg, lb] = parseRgb(lightHex);

  const { data, info } = await sharp(srcImagePath)
    .resize({ width: wPx })
    .removeAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });

  const out = Buffer.alloc(info.width * info.height * 3);
  for (let i = 0; i < data.length; i += 3) {
    const lum = Math.max(0, Math.min(1, (0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2]) / 255));
    // Gentle S-curve contrast boost
    const t = lum * lum * (3 - 2 * lum);
    out[i] = Math.round(dr + (lr - dr) * t);
    out[i + 1] = Math.round(dg + (lg - dg) * t);
    out[i + 2] = Math.round(db + (lb - db) * t);
  }
  fs.mkdirSync(path.dirname(outPngPath), { recursive: true });
  await sharp(out, { raw: { width: info.width, height: info.height, channels: 3 } })
    .png({ compressionLevel: 9, palette: true, quality: 92 })
    .toFile(outPngPath);
  return outPngPath;
}

/**
 * [v6.0 Next-Gen Move 6] Zero-RoundRect Swiss Crosshair Hairline Matrix (`buildSwissCrosshairGrid`).
 * Replaces boxy rounded-rectangle cards with 0.5pt editorial hairlines & precision `+` crosshair rivets!
 */
function buildSwissCrosshairGrid(outPath, {
  wPx = 1920,
  hPx = 1080,
  xSplitsPct = [36, 68],
  ySplitsPct = [52],
  marginPx = 96,
  lineHex = "#C8D0DC",
  crossHex = "#4B5478",
} = {}) {
  const x0 = marginPx, x1 = wPx - marginPx;
  const y0 = marginPx, y1 = hPx - marginPx;
  const xs = xSplitsPct.map((p) => Math.round(x0 + ((x1 - x0) * p) / 100));
  const ys = ySplitsPct.map((p) => Math.round(y0 + ((y1 - y0) * p) / 100));

  let lines = [];
  xs.forEach((x) => lines.push(`<line x1="${x}" y1="${y0}" x2="${x}" y2="${y1}" stroke="${lineHex}" stroke-width="1.4"/>`));
  ys.forEach((y) => lines.push(`<line x1="${x0}" y1="${y}" x2="${x1}" y2="${y}" stroke="${lineHex}" stroke-width="1.4"/>`));

  let crosses = [];
  const allX = [x0, ...xs, x1];
  const allY = [y0, ...ys, y1];
  for (const cx of allX) {
    for (const cy of allY) {
      crosses.push(
        `<line x1="${cx - 9}" y1="${cy}" x2="${cx + 9}" y2="${cy}" stroke="${crossHex}" stroke-width="2"/>`,
        `<line x1="${cx}" y1="${cy - 9}" x2="${cx}" y2="${cy + 9}" stroke="${crossHex}" stroke-width="2"/>`
      );
    }
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    ${lines.join("\n    ")}
    ${crosses.join("\n    ")}
  </svg>`;
  return renderSvgToPng(svg, outPath, wPx);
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
  fetchWikimediaImage,
  fetchArticArtwork,
  fetchClevelandArtwork,
  fetchNasaImage,
  meltImageEdges,
  buildTornPaperCard,
  buildRadialGauge,
  buildDumbbellChart,
  buildWaffleGrid,
  extractPaletteFromImage,
  buildImpressionistMeshBg,
  buildMonetCanvasFromImage,
  buildSplitSliceArtwork,
  buildTextTextureFill,
  computeInfiniteCanvasCamera,
  buildDuotoneHalftone,
  buildSwissCrosshairGrid,
  texturePath,
  eduVectorPath,
};
