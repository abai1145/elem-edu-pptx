/**
 * Phase 2 Benchmark #2 (v2 真机审图精修版):
 * 统编版小学语文一年级上册童话识字互动课《青蛙写诗》
 * 流派定位：童趣绘本水彩剧场 (S1-S5) + 护眼森林墨绿粉笔黑板板书 (S6)
 *
 * v1 -> v2 真机 4K 审图进化记录：
 *   1. [S2 四线三格基线像素级校准] 拼音由 38pt/y=1.69 精调至 34pt/y=1.80，使 xiě/shī/yǔ 基线严丝合缝踩准第 3 线虚线，声调稳居上格不越顶线，y 下伸稳居下格。
 *   2. [S6 黑板彻底消灭孤字掉行] 右侧板书列宽由 5.75" 拓宽至 6.75" 并精调字距与粉笔箭头指向中心，彻底根治第 3 行“省略号”的“号”字孤字折行。
 *   3. [关卡角标与 S5 手绘荷叶升级] 强化“小荷叶水珠关卡角标”数字描边可读性；为 S5 三片单对象荷叶触发按钮增配带 V 形缺口与叶脉的手绘荷叶底托（顶层单对象 86% 透明柔光椭圆全热区响应点击，零遮挡失灵）。
 *   4. [S3->S4 Morph 细节与首帧优化] 为吟诗小青蛙增配 !!FrogPad 荷叶座垫同步 Morph 放大拒绝悬空；将水波切换 ripple 由 S1 移至 S3 池塘页，消除视频 t=0.00s 首帧黑场过渡。
 */
const fs = require("fs");
const path = require("path");

const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const ASSET_DIR = path.join(OUT_DIR, "assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_B_FrogPoetry_Storybook.pptx");

fs.mkdirSync(ASSET_DIR, { recursive: true });

// ============================================================================
// 1. 零白底定制绘本 SVG -> 300DPI 透明 PNG 资产工厂
// ============================================================================

/**
 * 独创“小荷叶水珠关卡角标” (v2 强化数字描边高对比度与晶莹大露珠)
 */
function buildLotusBadge(stepNum) {
  const outPath = path.join(ASSET_DIR, `lotus_badge_${stepNum}.png`);
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="240" height="216" viewBox="0 0 240 216">
    <defs>
      <radialGradient id="leafGrad" cx="42%" cy="44%" r="58%">
        <stop offset="0%" stop-color="#6EBA91"/>
        <stop offset="68%" stop-color="#438B67"/>
        <stop offset="100%" stop-color="#2E6B4D"/>
      </radialGradient>
      <radialGradient id="dropGrad" cx="35%" cy="30%" r="65%">
        <stop offset="0%" stop-color="#EAF9FF"/>
        <stop offset="48%" stop-color="#64C4E8"/>
        <stop offset="100%" stop-color="#237DA6"/>
      </radialGradient>
    </defs>
    <ellipse cx="110" cy="124" rx="90" ry="76" fill="#234F3A" fill-opacity="0.16"/>
    <!-- 圆荷叶主体（右侧鲜明自然 V 形缺口） -->
    <path d="M 194 90
             C 182 42, 134 22, 82 30
             C 32 38, 10 84, 20 132
             C 30 178, 82 198, 134 188
             C 170 182, 192 154, 196 124
             L 148 108 Z"
          fill="url(#leafGrad)" stroke="#C2E8D1" stroke-width="4.5" stroke-linejoin="round"/>
    <g stroke="#CBEAD6" stroke-width="2.4" stroke-opacity="0.42" stroke-linecap="round">
      <line x1="112" y1="112" x2="60" y2="60"/>
      <line x1="112" y1="112" x2="40" y2="114"/>
      <line x1="112" y1="112" x2="68" y2="166"/>
      <line x1="112" y1="112" x2="128" y2="174"/>
      <line x1="112" y1="112" x2="122" y2="46"/>
    </g>
    <!-- 高对比圆润大数字（深荷绿柔和外描边 + 暖白字芯） -->
    <text x="96" y="142" text-anchor="middle" font-family="YouYuan, Microsoft YaHei, sans-serif"
          font-size="94" font-weight="bold" fill="#FFFFFF"
          stroke="#1F5139" stroke-width="7" stroke-linejoin="round" paint-order="stroke">${stepNum}</text>
    <!-- 右上角托着的晶莹大水珠 -->
    <ellipse cx="188" cy="66" rx="30" ry="9" fill="#1B4733" fill-opacity="0.18"/>
    <path d="M 188 10 C 208 34, 218 50, 218 65 A 30 30 0 1 1 158 65 C 158 50, 168 34, 188 10 Z"
          fill="url(#dropGrad)" stroke="#FFFFFF" stroke-width="2.8" stroke-opacity="0.9"/>
    <ellipse cx="178" cy="54" rx="7" ry="12" transform="rotate(-22 178 54)" fill="#FFFFFF" fill-opacity="0.86"/>
    <circle cx="198" cy="75" r="3.8" fill="#FFFFFF" fill-opacity="0.6"/>
  </svg>`;
  return vault.renderSvgToPng(svg, outPath, 380);
}

/**
 * S1 绘本封面荷塘细雨主场景
 */
function buildCoverPondScene() {
  const outPath = path.join(ASSET_DIR, "s1_pond_scene.png");
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1000" height="720" viewBox="0 0 1000 720">
    <defs>
      <radialGradient id="pondGlow" cx="52%" cy="66%" r="48%">
        <stop offset="0%" stop-color="#BEE5DC" stop-opacity="0.62"/>
        <stop offset="68%" stop-color="#D7EFE9" stop-opacity="0.28"/>
        <stop offset="100%" stop-color="#FFFDF9" stop-opacity="0"/>
      </radialGradient>
      <linearGradient id="bigLeaf" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#78BE97"/>
        <stop offset="55%" stop-color="#529A75"/>
        <stop offset="100%" stop-color="#3B7B5B"/>
      </linearGradient>
      <linearGradient id="smallLeaf" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#8FD0AA"/>
        <stop offset="100%" stop-color="#5CA37E"/>
      </linearGradient>
    </defs>
    <g stroke="#7FBCD4" stroke-width="3" stroke-linecap="round" stroke-opacity="0.38">
      <line x1="180" y1="45"  x2="152" y2="115"/>
      <line x1="310" y1="28"  x2="282" y2="98"/>
      <line x1="465" y1="62"  x2="437" y2="132"/>
      <line x1="630" y1="35"  x2="602" y2="105"/>
      <line x1="790" y1="55"  x2="762" y2="125"/>
      <line x1="910" y1="88"  x2="882" y2="158"/>
      <line x1="255" y1="165" x2="232" y2="222"/>
      <line x1="545" y1="150" x2="522" y2="208"/>
      <line x1="855" y1="195" x2="832" y2="252"/>
    </g>
    <ellipse cx="520" cy="510" rx="450" ry="175" fill="url(#pondGlow)"/>
    <ellipse cx="485" cy="520" rx="370" ry="118" fill="none" stroke="#8EC7BC" stroke-width="3" stroke-opacity="0.45"/>
    <ellipse cx="485" cy="520" rx="285" ry="86"  fill="none" stroke="#7AB8AC" stroke-width="2.5" stroke-dasharray="18,12" stroke-opacity="0.42"/>
    <ellipse cx="205" cy="465" rx="68"  ry="22"  fill="none" stroke="#82BFD2" stroke-width="2.5" stroke-opacity="0.52"/>
    <ellipse cx="815" cy="575" rx="76"  ry="24"  fill="none" stroke="#82BFD2" stroke-width="2.5" stroke-opacity="0.48"/>

    <ellipse cx="770" cy="472" rx="158" ry="74" fill="#2A5B44" fill-opacity="0.12"/>
    <path d="M 918 446
             C 898 402, 818 386, 738 394
             C 652 402, 608 438, 622 478
             C 638 518, 720 536, 804 528
             C 868 522, 912 496, 920 468
             L 852 456 Z"
          fill="url(#smallLeaf)" stroke="#C6EAD3" stroke-width="3.5"/>

    <ellipse cx="472" cy="518" rx="280" ry="118" fill="#224D39" fill-opacity="0.15"/>
    <path d="M 738 482
             C 712 406, 588 378, 444 386
             C 288 395, 194 452, 210 520
             C 228 592, 362 626, 512 616
             C 634 608, 720 564, 742 516
             L 626 496 Z"
          fill="url(#bigLeaf)" stroke="#C2E7D0" stroke-width="4.5" stroke-linejoin="round"/>
    <ellipse cx="476" cy="504" rx="14" ry="7" fill="#D9F2E2" fill-opacity="0.55"/>
    <g stroke="#C6EBD4" stroke-width="3" stroke-opacity="0.42" stroke-linecap="round">
      <line x1="476" y1="504" x2="310" y2="438"/>
      <line x1="476" y1="504" x2="246" y2="508"/>
      <line x1="476" y1="504" x2="328" y2="584"/>
      <line x1="476" y1="504" x2="495" y2="598"/>
      <line x1="476" y1="504" x2="646" y2="566"/>
      <line x1="476" y1="504" x2="634" y2="426"/>
      <line x1="476" y1="504" x2="472" y2="404"/>
    </g>
    <g>
      <ellipse cx="308" cy="530" rx="16" ry="11" fill="#84D2EE" stroke="#FFFFFF" stroke-width="2"/>
      <circle cx="303" cy="526" r="3.5" fill="#FFFFFF"/>
      <ellipse cx="602" cy="558" rx="13" ry="9" fill="#84D2EE" stroke="#FFFFFF" stroke-width="1.8"/>
      <circle cx="598" cy="555" r="2.8" fill="#FFFFFF"/>
    </g>
  </svg>`;
  return vault.renderSvgToPng(svg, outPath, 1200);
}

/**
 * S3/S4 小青蛙专属荷叶座垫 & S5 互动盲盒手绘大荷叶底托（带自然 V 形缺口、叶脉与露珠）
 */
function buildInteractiveLotusPad(variant = 1) {
  const outPath = path.join(ASSET_DIR, `lotus_pad_v${variant}.png`);
  const cTop = variant === 2 ? "#62AD86" : "#6FB891";
  const cMid = variant === 2 ? "#3F8461" : "#49906C";
  const cBot = variant === 2 ? "#2E6A4C" : "#367455";
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="440" height="240" viewBox="0 0 440 240">
    <defs>
      <linearGradient id="lpG" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="${cTop}"/>
        <stop offset="58%" stop-color="${cMid}"/>
        <stop offset="100%" stop-color="${cBot}"/>
      </linearGradient>
    </defs>
    <!-- 水面柔和波纹与荷叶投影 -->
    <ellipse cx="220" cy="134" rx="206" ry="92" fill="none" stroke="#9ED3C5" stroke-width="2.5" stroke-opacity="0.5"/>
    <ellipse cx="218" cy="130" rx="188" ry="84" fill="#214E39" fill-opacity="0.16"/>
    <!-- 带右侧自然 V 形缺口的手绘圆润大荷叶 -->
    <path d="M 398 102
             C 380 48, 304 24, 212 28
             C 108 32, 34 72, 38 124
             C 42 178, 122 208, 224 204
             C 312 200, 382 168, 400 132
             L 336 116 Z"
          fill="url(#lpG)" stroke="#C2E7D0" stroke-width="4.5" stroke-linejoin="round"/>
    <!-- 柔和放射叶脉（避开中心文字区，向外缘舒展） -->
    <g stroke="#CBEBD7" stroke-width="2.5" stroke-opacity="0.34" stroke-linecap="round">
      <line x1="150" y1="92"  x2="88"  y2="62"/>
      <line x1="132" y1="118" x2="58"  y2="120"/>
      <line x1="152" y1="146" x2="96"  y2="176"/>
      <line x1="224" y1="158" x2="226" y2="194"/>
      <line x1="292" y1="146" x2="346" y2="170"/>
      <line x1="286" y1="88"  x2="342" y2="58"/>
      <line x1="220" y1="76"  x2="218" y2="38"/>
    </g>
    <!-- 荷叶左边缘晶莹小露珠 -->
    <ellipse cx="86" cy="88" rx="13" ry="9.5" fill="#89D6F2" stroke="#FFFFFF" stroke-width="2"/>
    <circle cx="82" cy="85" r="3" fill="#FFFFFF"/>
  </svg>`;
  return vault.renderSvgToPng(svg, outPath, 600);
}

/**
 * S3 & S4 Morph 主角 1：小蝌蚪 (!!Tadpole) —— 1:1 象形对应中文逗号“，”
 */
function buildTadpole() {
  const outPath = path.join(ASSET_DIR, "tadpole.png");
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="360" height="360" viewBox="0 0 360 360">
    <defs>
      <radialGradient id="tadHead" cx="38%" cy="32%" r="65%">
        <stop offset="0%" stop-color="#5B5854"/>
        <stop offset="55%" stop-color="#2E2C2A"/>
        <stop offset="100%" stop-color="#181716"/>
      </radialGradient>
    </defs>
    <ellipse cx="185" cy="185" rx="132" ry="126" fill="#D5ECE6" fill-opacity="0.36"/>
    <path d="M 212 168
             C 226 228, 194 294, 114 330
             C 148 282, 158 228, 162 166 Z"
          fill="#6E6A65" fill-opacity="0.28"/>
    <path d="M 172 158
             C 176 218, 156 276, 112 326
             C 178 292, 214 234, 206 162 Z"
          fill="#262422"/>
    <ellipse cx="192" cy="118" rx="76" ry="68" transform="rotate(-10 192 118)" fill="url(#tadHead)"/>
    <ellipse cx="168" cy="84" rx="24" ry="11" transform="rotate(-18 168 84)" fill="#FFFFFF" fill-opacity="0.24"/>
    <circle cx="158" cy="112" r="13" fill="#FFFFFF"/>
    <circle cx="155" cy="111" r="7.5" fill="#141414"/>
    <circle cx="152" cy="108" r="2.8" fill="#FFFFFF"/>
    <circle cx="212" cy="106" r="13" fill="#FFFFFF"/>
    <circle cx="209" cy="105" r="7.5" fill="#141414"/>
    <circle cx="206" cy="102" r="2.8" fill="#FFFFFF"/>
    <ellipse cx="144" cy="132" rx="11" ry="6.5" fill="#F4978E" fill-opacity="0.65"/>
    <ellipse cx="226" cy="124" rx="11" ry="6.5" fill="#F4978E" fill-opacity="0.65"/>
    <path d="M 176 132 Q 186 142 197 131" fill="none" stroke="#FDE2D2" stroke-width="3.5" stroke-linecap="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, outPath, 512);
}

/**
 * S3 & S4 Morph 主角 2：水泡泡 (!!Bubble) —— 1:1 象形对应中文空心圆句号“。”
 */
function buildBubble() {
  const outPath = path.join(ASSET_DIR, "bubble.png");
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="360" height="360" viewBox="0 0 360 360">
    <defs>
      <radialGradient id="bubFill" cx="36%" cy="32%" r="68%">
        <stop offset="0%" stop-color="#FFFFFF" stop-opacity="0.78"/>
        <stop offset="52%" stop-color="#BCE8FA" stop-opacity="0.40"/>
        <stop offset="85%" stop-color="#6CC3E6" stop-opacity="0.54"/>
        <stop offset="100%" stop-color="#2D8AB5" stop-opacity="0.85"/>
      </radialGradient>
    </defs>
    <circle cx="180" cy="180" r="138" fill="#D8F1FA" fill-opacity="0.35"/>
    <circle cx="180" cy="180" r="108" fill="url(#bubFill)" stroke="#2986B2" stroke-width="15"/>
    <path d="M 102 224 A 92 92 0 0 0 242 246" fill="none" stroke="#F9C6C9" stroke-width="8" stroke-linecap="round" stroke-opacity="0.58"/>
    <path d="M 252 126 A 92 92 0 0 1 258 210" fill="none" stroke="#B7EBD5" stroke-width="7" stroke-linecap="round" stroke-opacity="0.62"/>
    <path d="M 112 146 A 78 78 0 0 1 168 98" fill="none" stroke="#FFFFFF" stroke-width="16" stroke-linecap="round" stroke-opacity="0.92"/>
    <circle cx="104" cy="172" r="7.5" fill="#FFFFFF" fill-opacity="0.88"/>
    <circle cx="298" cy="86" r="18" fill="#E3F7FF" fill-opacity="0.7" stroke="#4BA3CC" stroke-width="4"/>
    <circle cx="292" cy="80" r="4.5" fill="#FFFFFF"/>
  </svg>`;
  return vault.renderSvgToPng(svg, outPath, 512);
}

/**
 * S3 & S4 Morph 主角 3：荷叶上的一串水珠 (!!Drops) —— 1:1 象形对应省略号“……”
 */
function buildWaterDrops() {
  const outPath = path.join(ASSET_DIR, "water_drops.png");
  const centers = [68, 146, 224, 302, 380, 458];
  const dropsXml = centers
    .map(
      (cx, idx) => `
      <ellipse cx="${cx}" cy="176" rx="24" ry="8" fill="#1F593F" fill-opacity="0.18"/>
      <circle cx="${cx}" cy="${idx % 2 === 0 ? 150 : 146}" r="27" fill="url(#pearlGrad)" stroke="#277CA6" stroke-width="3.5"/>
      <ellipse cx="${cx - 8}" cy="${(idx % 2 === 0 ? 150 : 146) - 9}" rx="7.5" ry="5" transform="rotate(-25 ${cx - 8} ${(idx % 2 === 0 ? 150 : 146) - 9})" fill="#FFFFFF" fill-opacity="0.92"/>
      <circle cx="${cx + 9}" cy="${(idx % 2 === 0 ? 150 : 146) + 10}" r="3.5" fill="#FFFFFF" fill-opacity="0.6"/>`
    )
    .join("");

  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="526" height="300" viewBox="0 0 526 300">
    <defs>
      <radialGradient id="pearlGrad" cx="35%" cy="30%" r="68%">
        <stop offset="0%" stop-color="#F2FCFF"/>
        <stop offset="45%" stop-color="#7FD3F4"/>
        <stop offset="100%" stop-color="#2982AD"/>
      </radialGradient>
      <linearGradient id="rimLeaf" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#76BE96"/>
        <stop offset="100%" stop-color="#458B68"/>
      </linearGradient>
    </defs>
    <path d="M 18 184 Q 263 136 508 184 Q 470 256 263 262 Q 56 256 18 184 Z"
          fill="url(#rimLeaf)" stroke="#C2E8D1" stroke-width="4"/>
    <path d="M 65 204 Q 263 176 461 204" fill="none" stroke="#CBEED8" stroke-width="2.5" stroke-opacity="0.55"/>
    ${dropsXml}
  </svg>`;
  return vault.renderSvgToPng(svg, outPath, 640);
}

function buildPondRipplePad() {
  const outPath = path.join(ASSET_DIR, "pond_ripple_pad.png");
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1200" height="360" viewBox="0 0 1200 360">
    <ellipse cx="600" cy="200" rx="560" ry="135" fill="#D5EFE7" fill-opacity="0.42"/>
    <ellipse cx="600" cy="205" rx="480" ry="102" fill="none" stroke="#9AD0C2" stroke-width="2.5" stroke-dasharray="16,12" stroke-opacity="0.5"/>
  </svg>`;
  return vault.renderSvgToPng(svg, outPath, 1200);
}

function buildChalkFrogAndLines() {
  const frogOut = path.join(ASSET_DIR, "chalk_frog_doodle.png");
  const frogSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="320" height="260" viewBox="0 0 320 260">
    <defs>
      <filter id="chalk" x="-10%" y="-10%" width="120%" height="120%">
        <feTurbulence type="fractalNoise" baseFrequency="0.65" numOctaves="2" seed="5" result="noise"/>
        <feDisplacementMap in="SourceGraphic" in2="noise" scale="2.2" xChannelSelector="R" yChannelSelector="G"/>
      </filter>
    </defs>
    <g filter="url(#chalk)" fill="none" stroke-linecap="round" stroke-linejoin="round">
      <ellipse cx="160" cy="212" rx="122" ry="30" stroke="#A7F3D0" stroke-width="4.5" stroke-opacity="0.82"/>
      <path d="M 85 212 L 235 212" stroke="#A7F3D0" stroke-width="2.5" stroke-dasharray="10,8" stroke-opacity="0.55"/>
      <ellipse cx="160" cy="152" rx="64" ry="48" stroke="#A7F3D0" stroke-width="5"/>
      <circle cx="132" cy="100" r="20" fill="#1E352E" stroke="#A7F3D0" stroke-width="5"/>
      <circle cx="188" cy="100" r="20" fill="#1E352E" stroke="#A7F3D0" stroke-width="5"/>
      <circle cx="132" cy="100" r="6" fill="#F7F9F7"/>
      <circle cx="188" cy="100" r="6" fill="#F7F9F7"/>
      <path d="M 134 148 Q 160 170 186 148" stroke="#FDE68A" stroke-width="4.5"/>
      <circle cx="118" cy="142" r="6" fill="#FCA5A5" fill-opacity="0.75"/>
      <circle cx="202" cy="142" r="6" fill="#FCA5A5" fill-opacity="0.75"/>
      <path d="M 122 186 L 114 210 M 198 186 L 206 210" stroke="#A7F3D0" stroke-width="4.5"/>
    </g>
  </svg>`;
  vault.renderSvgToPng(frogSvg, frogOut, 360);

  // 课题下方手绘粉笔双波浪着重线
  const underlineOut = path.join(ASSET_DIR, "chalk_underline.png");
  const underlineSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="360" height="44" viewBox="0 0 360 44">
    <defs>
      <filter id="cku" x="-5%" y="-20%" width="110%" height="140%">
        <feTurbulence type="fractalNoise" baseFrequency="0.75" numOctaves="2" seed="3" result="n"/>
        <feDisplacementMap in="SourceGraphic" in2="n" scale="2.0"/>
      </filter>
    </defs>
    <g filter="url(#cku)" fill="none" stroke="#FDE68A" stroke-width="4" stroke-linecap="round" stroke-opacity="0.85">
      <path d="M 18 16 Q 95 8, 180 16 T 342 15"/>
      <path d="M 42 30 Q 120 24, 195 30 T 318 29" stroke-width="2.6" stroke-opacity="0.65"/>
    </g>
  </svg>`;
  vault.renderSvgToPng(underlineSvg, underlineOut, 360);

  // 三条带粉笔颗粒质感的板书分支连接线（端点精准指向右侧三行垂直中心）
  const makeBranch = (name, pathD) => {
    const p = path.join(ASSET_DIR, name);
    const s = `
    <svg xmlns="http://www.w3.org/2000/svg" width="320" height="180" viewBox="0 0 320 180">
      <defs>
        <filter id="ck" x="-10%" y="-10%" width="120%" height="120%">
          <feTurbulence type="fractalNoise" baseFrequency="0.7" numOctaves="2" seed="11" result="n"/>
          <feDisplacementMap in="SourceGraphic" in2="n" scale="2.4"/>
        </filter>
      </defs>
      <g filter="url(#ck)" fill="none" stroke="#A7F3D0" stroke-width="5.5" stroke-linecap="round">
        <path d="${pathD}"/>
      </g>
    </svg>`;
    return vault.renderSvgToPng(s, p, 360);
  };

  const lineUp = makeBranch("chalk_line_up.png", "M 16 158 C 110 152, 175 30, 296 26 M 278 12 L 300 26 L 280 42");
  const lineMid = makeBranch("chalk_line_mid.png", "M 16 90 L 296 90 M 278 74 L 300 90 L 278 106");
  const lineDown = makeBranch("chalk_line_down.png", "M 16 22 C 110 28, 175 150, 296 154 M 280 138 L 300 154 L 278 168");

  return { frogOut, underlineOut, lineUp, lineMid, lineDown };
}

// 预构建全部绘本与粉笔矢量资产
const BADGE_1 = buildLotusBadge(1);
const BADGE_2 = buildLotusBadge(2);
const BADGE_3 = buildLotusBadge(3);
const BADGE_4 = buildLotusBadge(4);
const COVER_POND = buildCoverPondScene();
const LOTUS_PAD_1 = buildInteractiveLotusPad(1);
const LOTUS_PAD_2 = buildInteractiveLotusPad(2);
const TADPOLE_PNG = buildTadpole();
const BUBBLE_PNG = buildBubble();
const DROPS_PNG = buildWaterDrops();
const RIPPLE_PAD = buildPondRipplePad();
const CHALK_ASSETS = buildChalkFrogAndLines();

const NOTO_FROG = vault.renderNoto("frog", 1024);
const NOTO_LOTUS = vault.renderNoto("lotus", 512);
const NOTO_DROPLET = vault.renderNoto("droplet", 256);
const NOTO_RAIN = vault.renderNoto("cloud-with-rain", 512);

const BG_STORY = vault.texturePath("watercolor_storybook");
const BG_CHALK = vault.texturePath("chalkboard_eye_care");
const VEC_TIANZIGE = vault.eduVectorPath("tianzige_red");
const VEC_PINYIN = vault.eduVectorPath("pinyin_four_lines");

// ============================================================================
// 2. 构建 6 页童话绘本剧场与粉笔黑板 PPTX (v2)
// ============================================================================
const pres = new PptxGenJS();
pres.layout = "LAYOUT_WIDE"; // 13.333" x 7.5"
pres.title = "统编版小学语文一年级上册《青蛙写诗》童话识字互动课件";
pres.author = "童趣绘本与粉笔黑板流派建造师";

const C_INK = "223830";
const C_LEAF_DARK = "2B5444";
const C_SUB = "4F7768";
const C_VERMILION = "C84B31";
const C_LAKE = "24749C";
const C_LEAF_BTN = "4A916E";
const C_LEAF_BTN2 = "3E8361";

const CK_WHITE = "F7FAF8";
const CK_YELLOW = "FDE68A";
const CK_MINT = "A7F3D0";
const CK_CORAL = "FCA5A5";

const F_ROUND = "YouYuan";
const F_KAI = "KaiTi";
const F_PINYIN = "Calibri";

/**
 * S2~S5 统一跨页锁死坐标的“小荷叶水珠关卡角标”（v2 放大增强辨识度）
 */
function addLotusStageCorner(slide, badgePng, stageTitle) {
  slide.addImage({
    path: badgePng,
    x: 0.54, y: 0.32, w: 0.96, h: 0.86,
  });
  slide.addText(stageTitle, {
    x: 1.56, y: 0.48, w: 3.2, h: 0.60,
    fontFace: F_ROUND, fontSize: 28, bold: true, color: C_LEAF_DARK,
    valign: "middle", margin: 0, isTextBox: true,
  });
}

// ----------------------------------------------------------------------------
// SLIDE 1：绘本剧场开场（水彩纸底 + 荷塘细雨小青蛙绘本主视觉 + 带拼音大标题）
// ----------------------------------------------------------------------------
{
  const s = pres.addSlide();
  s.background = { path: BG_STORY };

  s.addImage({ path: COVER_POND, x: 5.15, y: 1.15, w: 8.05, h: 5.80 });
  s.addImage({ objectName: "CoverFrog", path: NOTO_FROG, x: 7.55, y: 2.38, w: 2.55, h: 2.55 });
  s.addImage({ path: NOTO_LOTUS, x: 10.65, y: 3.55, w: 1.45, h: 1.45 });
  s.addImage({ path: NOTO_RAIN, x: 10.65, y: 0.65, w: 1.35, h: 1.35 });

  s.addText("一年级上册 · 第七课", {
    x: 1.08, y: 1.62, w: 5.2, h: 0.55,
    fontFace: F_ROUND, fontSize: 26, bold: true, color: C_SUB,
    margin: 0, isTextBox: true,
  });

  const coverChars = [
    { py: "qīng", hz: "青" },
    { py: "wā",   hz: "蛙" },
    { py: "xiě",  hz: "写" },
    { py: "shī",  hz: "诗" },
  ];
  coverChars.forEach((item, idx) => {
    const cx = 1.02 + idx * 1.42;
    s.addText(item.py, {
      x: cx, y: 2.55, w: 1.38, h: 0.62,
      fontFace: F_PINYIN, fontSize: 32, bold: true, color: C_VERMILION,
      align: "center", valign: "bottom", margin: 0, isTextBox: true,
    });
    s.addText(item.hz, {
      x: cx, y: 3.16, w: 1.38, h: 1.35,
      fontFace: F_ROUND, fontSize: 76, bold: true, color: C_INK,
      align: "center", valign: "top", margin: 0, isTextBox: true,
    });
  });

  s.addNotes(
    "【绘本剧场导入话术】\n" +
    "1. 听声入境：小朋友们，竖起小耳朵听——淅沥沥，沙啦啦！池塘里下起了温柔的小雨。\n" +
    "2. 看图识主角：瞧，大荷叶上坐着谁呀？（小青蛙！）小青蛙心情真好，它鼓起腮帮子说：“我要写诗啦！”\n" +
    "3. 齐读课题：伸出小手指，跟着老师拼读课题——qīng wā xiě shī，《青蛙写诗》。注意“诗（shī）”是翘舌音、整体认读音节，读得又轻又美！"
  );
}

// ----------------------------------------------------------------------------
// SLIDE 2：剧场拉幕 ("curtains") + 田字格拼音精识字（v2 像素级校准四线三格基线！）
// ----------------------------------------------------------------------------
{
  const s = pres.addSlide();
  s.background = { path: BG_STORY };
  addLotusStageCorner(s, BADGE_1, "雨天识字");

  s.addImage({ path: NOTO_DROPLET, x: 11.95, y: 0.52, w: 0.62, h: 0.62 });

  const vocab = [
    { id: 1, py: "xiě", hz: "写", word: "写字" },
    { id: 2, py: "shī", hz: "诗", word: "古诗" },
    { id: 3, py: "yǔ",  hz: "雨", word: "大雨" },
  ];

  const centers = [3.05, 6.67, 10.29];
  const pyW = 2.24, pyH = 0.84;
  const tzSize = 2.20;

  vocab.forEach((v, i) => {
    const cx = centers[i];

    // v2 校准：四线三格 y=1.68 (第2线=2.00", 第3线基线=2.23") -> 34pt Calibri 置于 y=1.80, h=0.76，基线严丝合缝踩准第3线！
    s.addImage({
      path: VEC_PINYIN,
      x: cx - pyW / 2, y: 1.68, w: pyW, h: pyH,
    });
    s.addText(v.py, {
      x: cx - pyW / 2, y: 1.80, w: pyW, h: 0.76,
      fontFace: F_PINYIN, fontSize: 34, bold: true, color: C_INK,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });

    // 标准红田字格 + 正中心 90pt 教科书大楷生字
    const tzY = 2.76;
    s.addImage({
      path: VEC_TIANZIGE,
      x: cx - tzSize / 2, y: tzY, w: tzSize, h: tzSize,
    });
    s.addText(v.hz, {
      objectName: `Char${v.id}`,
      x: cx - tzSize / 2, y: tzY + 0.01, w: tzSize, h: tzSize,
      fontFace: F_KAI, fontSize: 90, bold: false, color: C_INK,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });

    s.addText(v.word, {
      objectName: `Word${v.id}`,
      x: cx - 1.2, y: 5.24, w: 2.4, h: 0.65,
      fontFace: F_KAI, fontSize: 32, bold: true, color: C_SUB,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });
  });

  s.addNotes(
    "【田字格精识字讲稿与操作】\n" +
    "1. 切换效果：帷幕缓缓拉开（Curtains），桌面上摆好了三组标准的拼音四线三格和红田字格。\n" +
    "2. 拼读先行：先请小老师带大家拼读四线三格里的音节：xiě、shī、yǔ。\n" +
    "3. 点击第 1 下鼠标：三个生字宝宝“写、诗、雨”按 130ms 错峰柔和放大跳入红田字格正中心！\n" +
    "   - 识记“写”：认识新偏旁“秃宝盖（冖）”，和“宝盖头（宀）”比一比，头顶少了一小点哦！\n" +
    "   - 识记“诗”：言字旁加“寺”，古人用语言唱出的歌就是诗。\n" +
    "   - 识记“雨”：象形字，横像天空，框像窗户，里面四个小点就像淅沥沥落下的小雨滴！\n" +
    "4. 点击第 2 下鼠标：依次浮现三个常用词“写字、古诗、大雨”，全班拍手齐读两遍。"
  );
}

// ----------------------------------------------------------------------------
// SLIDE 3：池塘伙伴出场（ripple 水波荡漾切入 + Morph 起点页！）
// ----------------------------------------------------------------------------
{
  const s = pres.addSlide();
  s.background = { path: BG_STORY };
  addLotusStageCorner(s, BADGE_2, "池塘伙伴");

  s.addText("谁来帮忙当标点？", {
    x: 1.5, y: 1.32, w: 10.33, h: 0.85,
    fontFace: F_ROUND, fontSize: 44, bold: true, color: C_INK,
    align: "center", valign: "middle", margin: 0, isTextBox: true,
  });

  s.addImage({ path: RIPPLE_PAD, x: 1.15, y: 3.15, w: 11.0, h: 3.3 });

  // 好朋友 1：小蝌蚪 (!!Tadpole)
  s.addImage({
    objectName: "!!Tadpole",
    path: TADPOLE_PNG,
    x: 1.95, y: 2.98, w: 2.05, h: 2.05,
  });
  s.addText("小蝌蚪", {
    x: 1.72, y: 5.20, w: 2.5, h: 0.65,
    fontFace: F_KAI, fontSize: 34, bold: true, color: C_INK,
    align: "center", valign: "middle", margin: 0, isTextBox: true,
  });

  // 好朋友 2：水泡泡 (!!Bubble)
  s.addImage({
    objectName: "!!Bubble",
    path: BUBBLE_PNG,
    x: 5.64, y: 2.62, w: 2.05, h: 2.05,
  });
  s.addText("水泡泡", {
    x: 5.42, y: 4.86, w: 2.5, h: 0.65,
    fontFace: F_KAI, fontSize: 34, bold: true, color: C_INK,
    align: "center", valign: "middle", margin: 0, isTextBox: true,
  });

  // 好朋友 3：一串水珠 (!!Drops)
  s.addImage({
    objectName: "!!Drops",
    path: DROPS_PNG,
    x: 8.95, y: 3.18, w: 2.55, h: 1.45,
  });
  s.addText("一串水珠", {
    x: 8.88, y: 5.20, w: 2.7, h: 0.65,
    fontFace: F_KAI, fontSize: 34, bold: true, color: C_INK,
    align: "center", valign: "middle", margin: 0, isTextBox: true,
  });

  // 左下角荷叶座垫 (!!FrogPad) + 探头小青蛙 (!!MiniFrog)，下一页携手 Morph 放大登台吟诗！
  s.addImage({
    objectName: "!!FrogPad",
    path: LOTUS_PAD_1,
    x: 0.36, y: 6.45, w: 1.48, h: 0.80,
  });
  s.addImage({
    objectName: "!!MiniFrog",
    path: NOTO_FROG,
    x: 0.58, y: 5.76, w: 1.02, h: 1.02,
  });

  s.addNotes(
    "【观察猜想与 Morph 铺垫讲稿】\n" +
    "1. 情境设疑：青蛙写好了诗，可是没有标点符号，一口气读下来喘不过气，怎么办呢？瞧，池塘泛起水波（Ripple），游来了三位热心的好朋友！\n" +
    "2. 观察外形（指向大屏）：\n" +
    "   - 第一位是圆脑袋、弯尾巴的“小蝌蚪”；\n" +
    "   - 第二位是圆溜溜、亮晶晶的“水泡泡”；\n" +
    "   - 第三位是荷叶上一字排开的“一串水珠”（数一数，整整齐齐六颗小水珠呢！）。\n" +
    "3. 悬念揭晓：睁大眼睛别眨眼哦！按下翻页键——看三位好朋友怎样飞进青蛙的诗行里变成标点符号！"
  );
}

// ----------------------------------------------------------------------------
// SLIDE 4：神仙教学 Morph 变形页（900ms 平滑飞入诗行末尾化作 ， / 。 / ……）
// ----------------------------------------------------------------------------
{
  const s = pres.addSlide();
  s.background = { path: BG_STORY };
  addLotusStageCorner(s, BADGE_3, "青蛙写诗");

  // 左侧荷叶座垫 + 小青蛙通过 Morph 同步放大跃上舞台吟诗（稳坐荷叶绝不悬空！）
  s.addImage({
    objectName: "!!FrogPad",
    path: LOTUS_PAD_1,
    x: 0.45, y: 4.38, w: 2.85, h: 1.55,
  });
  s.addImage({
    objectName: "!!MiniFrog",
    path: NOTO_FROG,
    x: 0.82, y: 2.72, w: 2.10, h: 2.10,
  });

  // 行 1：“呱呱，” + !!Tadpole
  s.addText(
    [
      { text: "呱呱", options: { fontFace: F_KAI, fontSize: 44, color: C_INK } },
      { text: "，",   options: { fontFace: F_KAI, fontSize: 48, bold: true, color: C_VERMILION } },
    ],
    {
      x: 3.62, y: 2.02, w: 2.15, h: 0.92,
      valign: "middle", margin: 0, isTextBox: true,
    }
  );
  s.addImage({
    objectName: "!!Tadpole",
    path: TADPOLE_PNG,
    x: 5.64, y: 2.08, w: 0.82, h: 0.82,
  });

  // 行 2：“呱呱，呱呱呱。” + !!Bubble
  s.addText(
    [
      { text: "呱呱，呱呱呱", options: { fontFace: F_KAI, fontSize: 44, color: C_INK } },
      { text: "。",           options: { fontFace: F_KAI, fontSize: 48, bold: true, color: C_LAKE } },
    ],
    {
      x: 3.62, y: 3.45, w: 4.65, h: 0.92,
      valign: "middle", margin: 0, isTextBox: true,
    }
  );
  s.addImage({
    objectName: "!!Bubble",
    path: BUBBLE_PNG,
    x: 8.16, y: 3.50, w: 0.82, h: 0.82,
  });

  // 行 3：“呱呱，呱呱，呱呱呱……” + !!Drops
  s.addText(
    [
      { text: "呱呱，呱呱，呱呱呱", options: { fontFace: F_KAI, fontSize: 44, color: C_INK } },
      { text: "……",                 options: { fontFace: F_KAI, fontSize: 48, bold: true, color: C_VERMILION } },
    ],
    {
      x: 3.62, y: 4.88, w: 7.15, h: 0.92,
      valign: "middle", margin: 0, isTextBox: true,
    }
  );
  s.addImage({
    objectName: "!!Drops",
    path: DROPS_PNG,
    x: 10.72, y: 4.98, w: 1.30, h: 0.74,
  });

  s.addNotes(
    "【Morph 象形顿悟与节奏朗读指导】\n" +
    "1. 视觉顿悟：哇！大家看见了吗？\n" +
    "   - 小蝌蚪飞到第一行末尾，圆头弯尾巴，正好变成小逗号（，）！\n" +
    "   - 水泡泡飞到第二行末尾，圆圆亮晶晶，正好变成小句号（。）！\n" +
    "   - 一串六颗小水珠飞到第三行末尾，排成一排变成了省略号（……）！\n" +
    "2. 趣味朗读训练：\n" +
    "   - 遇到小逗号，轻轻停半拍（呱呱，）；\n" +
    "   - 遇到小句号，干脆停一拍（呱呱，呱呱呱。）；\n" +
    "   - 遇到省略号，声音轻轻拉长，好像小青蛙还在池塘里唱个不停呢（呱呱，呱呱，呱呱呱……）！"
  );
}

// ----------------------------------------------------------------------------
// SLIDE 5：荷叶盲盒随堂闯关（v2 手绘缺口真荷叶底托 + 单对象全热区原生触发按钮！）
// ----------------------------------------------------------------------------
{
  const s = pres.addSlide();
  s.background = { path: BG_STORY };
  addLotusStageCorner(s, BADGE_4, "闯关乐");

  const leaves = [
    {
      btnName: "Btn_Leaf1",
      ansName: "Ans_Leaf1",
      label: "小蝌蚪",
      x: 1.05, y: 1.78,
      padImg: LOTUS_PAD_1,
      btnFill: C_LEAF_BTN,
      mark: "， 逗号",
      markColor: C_VERMILION,
      readLine: "呱呱，",
      cardFill: "FDF3EF",
      cardStroke: "E8B4A6",
    },
    {
      btnName: "Btn_Leaf2",
      ansName: "Ans_Leaf2",
      label: "水泡泡",
      x: 5.02, y: 1.54,
      padImg: LOTUS_PAD_2,
      btnFill: C_LEAF_BTN2,
      mark: "。 句号",
      markColor: C_LAKE,
      readLine: "呱呱。",
      cardFill: "EEF7FB",
      cardStroke: "A6D1E6",
    },
    {
      btnName: "Btn_Leaf3",
      ansName: "Ans_Leaf3",
      label: "一串水珠",
      x: 8.98, y: 1.78,
      padImg: LOTUS_PAD_1,
      btnFill: C_LEAF_BTN,
      mark: "…… 省略号",
      markColor: C_LEAF_DARK,
      readLine: "呱呱……",
      cardFill: "EEF8F2",
      cardStroke: "A3D6B8",
    },
  ];

  leaves.forEach((lf) => {
    // 底层：手绘圆润缺口大荷叶（带放射叶脉、水波纹与露珠）
    s.addImage({
      path: lf.padImg,
      x: lf.x - 0.12, y: lf.y - 0.14, w: 3.54, h: 1.93,
    });

    // 顶层：单对象 Shape + Text 合一触发按钮（86% 透明柔光填充，既 100% 透出底层手绘荷叶细节，又保证全椭圆热区 100% 触发！）
    s.addText(lf.label, {
      objectName: lf.btnName,
      shape: pres.ShapeType.ellipse,
      x: lf.x, y: lf.y, w: 3.28, h: 1.65,
      fill: { color: lf.btnFill, transparency: 86 },
      line: { color: "FFFFFF", transparency: 100, width: 0 },
      fontFace: F_ROUND, fontSize: 34, bold: true, color: "FFFFFF",
      shadow: { type: "outer", color: "1A3D2C", blur: 4, offset: 1, angle: 90, opacity: 0.35 },
      align: "center", valign: "middle", margin: 0,
    });

    // 下方自由触发弹出的标点与朗读短句水波笺
    s.addText(
      [
        {
          text: lf.mark,
          options: { fontFace: F_KAI, fontSize: 40, bold: true, color: lf.markColor, breakLine: true },
        },
        {
          text: lf.readLine,
          options: { fontFace: F_KAI, fontSize: 30, bold: false, color: C_INK },
        },
      ],
      {
        objectName: lf.ansName,
        shape: pres.ShapeType.roundRect,
        rectRadius: 0.24,
        x: lf.x - 0.04, y: lf.y + 2.22, w: 3.36, h: 2.08,
        fill: { color: lf.cardFill },
        line: { color: lf.cardStroke, width: 2 },
        align: "center", valign: "middle", lineSpacingMultiple: 1.35, margin: 0.12,
      }
    );
  });

  s.addNotes(
    "【荷叶盲盒随堂闯关操作说明（原生自由顺序触发器）】\n" +
    "1. 交互机制：画面上方三片手绘大荷叶（Btn_Leaf1 / Btn_Leaf2 / Btn_Leaf3）均已绑定 PowerPoint 原生交互触发器，可按任意顺序自由点击！\n" +
    "2. 课堂玩法：请三位小朋友上讲台自己挑一片最喜欢的荷叶，先大声说出“它会变成什么标点”，老师（或学生触屏）点击该荷叶，下方即刻柔和弹出对应的标点符号与青蛙朗读短句，全班一起按标点语气接读！"
  );
}

// ----------------------------------------------------------------------------
// SLIDE 6：护眼粉笔黑板板书总结页（v2 拓宽列宽彻底消灭第 3 行孤字掉行！）
// ----------------------------------------------------------------------------
{
  const s = pres.addSlide();
  s.background = { path: BG_CHALK };

  // 左下角老师手绘彩色粉笔简笔小青蛙插图
  s.addImage({
    path: CHALK_ASSETS.frogOut,
    x: 1.05, y: 4.62, w: 2.30, h: 1.86,
  });

  // 板书左侧主干课题 + 手绘粉笔波浪着重线 + 副句
  s.addText("青蛙写诗", {
    x: 0.80, y: 2.28, w: 3.20, h: 0.95,
    fontFace: F_KAI, fontSize: 48, bold: true, color: CK_WHITE,
    align: "center", valign: "middle", margin: 0, isTextBox: true,
  });
  s.addImage({
    path: CHALK_ASSETS.underlineOut,
    x: 1.02, y: 3.20, w: 2.76, h: 0.34,
  });
  s.addText("呱呱吟唱", {
    x: 0.98, y: 3.64, w: 2.85, h: 0.62,
    fontFace: F_KAI, fontSize: 28, bold: true, color: CK_MINT,
    align: "center", valign: "middle", margin: 0, isTextBox: true,
  });

  // 中央三条粉笔手绘分支连接线（端点精准对准三行板书垂直中心 y=1.92 / 3.55 / 5.18）
  s.addImage({ objectName: "ChalkLine1", path: CHALK_ASSETS.lineUp,   x: 4.02, y: 1.74, w: 1.98, h: 1.25 });
  s.addImage({ objectName: "ChalkLine2", path: CHALK_ASSETS.lineMid,  x: 4.02, y: 2.98, w: 1.98, h: 1.15 });
  s.addImage({ objectName: "ChalkLine3", path: CHALK_ASSETS.lineDown, x: 4.02, y: 4.16, w: 1.98, h: 1.25 });

  // 右侧三行结构化粉笔板书（v2 拓宽 w=6.72"，单行挺拔零孤字掉行！）
  const boardRows = [
    { id: 1, y: 1.46, friend: "小蝌蚪",   punct: "，",   pName: "逗号",   pCol: CK_CORAL },
    { id: 2, y: 3.10, friend: "水泡泡",   punct: "。",   pName: "句号",   pCol: CK_MINT },
    { id: 3, y: 4.74, friend: "一串水珠", punct: "……", pName: "省略号", pCol: CK_YELLOW },
  ];

  boardRows.forEach((r) => {
    s.addText(
      [
        { text: `${r.friend}  `, options: { fontFace: F_KAI, fontSize: 38, bold: true, color: CK_YELLOW } },
        { text: `${r.punct} `,   options: { fontFace: F_KAI, fontSize: 42, bold: true, color: r.pCol } },
        { text: r.pName,         options: { fontFace: F_KAI, fontSize: 38, bold: true, color: CK_WHITE } },
      ],
      {
        objectName: `BoardRow${r.id}`,
        x: 6.18, y: r.y, w: 6.72, h: 0.92,
        valign: "middle", margin: 0, isTextBox: true,
      }
    );
  });

  s.addNotes(
    "【粉笔黑板板书总结与课堂收束讲稿】\n" +
    "1. 切换效果：从左向右擦亮护眼墨绿黑板（Wipe Right），呈现本课核心结构化板书。\n" +
    "2. 师生合作回顾（依次点击 3 次鼠标，粉笔连接线从左向右一笔划出，随即浮现对应板书）：\n" +
    "   - 点击 1：小蝌蚪游过来——当了小逗号（，）；\n" +
    "   - 点击 2：水泡泡飘过来——当了小句号（。）；\n" +
    "   - 点击 3：荷叶上的一串水珠——当了省略号（……）。\n" +
    "3. 课后小延展：放学路上看一看大自然，还有哪些景物长得像有趣的标点符号呢？下课！"
  );
}

pres.writeFile({ fileName: OUT_PPTX }).then(() => {
  console.log("PPTX_V2_BUILT_OK ->", OUT_PPTX);
});
