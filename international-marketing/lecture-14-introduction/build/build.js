// Build script: Lecture 14 — Introduction to International Marketing (Chapter 7)
// Arabic RTL, 16:9, editable shapes. Run: node build.js <assetsDir> <out.pptx>
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const lu = require("react-icons/lu");

const SKILL = process.env.PPTX_SKILL; // path to the pptx skill (for apply_theme.js)
const { applyTheme } = require(path.join(SKILL, "scripts/apply_theme.js"));

const ASSETS = process.argv[2];
const OUT = process.argv[3] || "deck.pptx";

const HEX = {
  ink: "14213D", ink2: "2B3A55", white: "FFFFFF", mist: "EEF2F7",
  gold: "C49A3A", maroon: "8E1B2C", teal: "2F7D78", coffee: "6F4E37",
  slate: "5E6B80", goldTint: "F3EAD3",
};
const THEME = {
  name: "Israa International Marketing",
  headFontFace: "Arial",
  bodyFontFace: "Arial",
  colors: {
    dk1: HEX.ink, lt1: HEX.white, dk2: HEX.ink2, lt2: HEX.mist,
    accent1: HEX.gold, accent2: HEX.maroon, accent3: HEX.teal,
    accent4: HEX.coffee, accent5: HEX.slate, accent6: HEX.goldTint,
    hlink: HEX.teal, folHlink: HEX.maroon,
  },
};
const FONT = "Arial";
const W = 13.333, H = 7.5, M = 0.6;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.rtlMode = true;
pres.title = "مدخل في التسويق الدولي — المحاضرة 14";
pres.subject = "التسويق الدولي الإلكتروني — الفصل السابع";
pres.author = "أ. مهند جمعة القانوع";
pres.company = "Israa University";
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
const C = pres.SchemeColor;
const COL = {
  ink: C.text1, ink2: C.text2, white: C.background1, mist: C.background2,
  gold: C.accent1, maroon: C.accent2, teal: C.accent3, coffee: C.accent4,
  slate: C.accent5, goldTint: C.accent6,
};

// ---------- asset helpers ----------
async function svgPng(svg, w, h) {
  return (await sharp(Buffer.from(svg)).resize(w, h).png().toBuffer());
}
const iconCache = {};
async function icon(name, hex, size = 256) {
  const key = name + hex;
  if (iconCache[key]) return iconCache[key];
  const Comp = lu[name];
  if (!Comp) throw new Error("missing icon " + name);
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(Comp, { color: "#" + hex, size: String(size) })
  );
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return (iconCache[key] = "image/png;base64," + buf.toString("base64"));
}
function ringsSvg(cx, cy, n, step, withDot = true) {
  let g = "";
  for (let i = 1; i <= n; i++) {
    const op = (0.34 - (i - 1) * (0.28 / n)).toFixed(3);
    g += `<circle cx="${cx}" cy="${cy}" r="${i * step}" fill="none" stroke="#${HEX.gold}" stroke-opacity="${op}" stroke-width="3"/>`;
  }
  if (withDot) g += `<circle cx="${cx}" cy="${cy}" r="14" fill="#${HEX.gold}" fill-opacity="0.9"/>`;
  return g;
}
async function backgrounds() {
  const w = 2667, h = 1500;
  const base = (inner) => `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}">
    <defs><radialGradient id="g" cx="0.85" cy="0.1" r="1.1"><stop offset="0" stop-color="#22385C"/><stop offset="1" stop-color="#${HEX.ink}"/></radialGradient></defs>
    <rect width="${w}" height="${h}" fill="url(#g)"/>${inner}</svg>`;
  const dark = await svgPng(base(ringsSvg(470, 980, 8, 150)), w, h);
  const section = await svgPng(base(ringsSvg(760, 750, 9, 120, false)), w, h);
  return {
    dark: "image/png;base64," + dark.toString("base64"),
    section: "image/png;base64," + section.toString("base64"),
  };
}
async function whiteLogo(file) {
  const img = sharp(file);
  const { width, height } = await img.metadata();
  const alpha = await img.clone().extractChannel(3).toBuffer();
  const buf = await sharp({ create: { width, height, channels: 3, background: "#FFFFFF" } })
    .joinChannel(alpha, { raw: undefined }).png().toBuffer().catch(async () => {
      const a = await sharp(file).extractChannel(3).raw().toBuffer();
      const rgba = Buffer.alloc(width * height * 4);
      for (let i = 0; i < width * height; i++) { rgba[i * 4] = 255; rgba[i * 4 + 1] = 255; rgba[i * 4 + 2] = 255; rgba[i * 4 + 3] = a[i]; }
      return sharp(rgba, { raw: { width, height, channels: 4 } }).png().toBuffer();
    });
  return "image/png;base64," + buf.toString("base64");
}

// ---------- text / shape helpers ----------
function tx(slide, text, o = {}) {
  const opts = Object.assign({
    fontFace: FONT, rtlMode: true, lang: "ar-SA", align: "right", valign: "top",
    margin: 0, isTextBox: true, color: COL.ink, fontSize: 16, lineSpacingMultiple: 1.12,
  }, o);
  slide.addText(text, opts);
}
function en(slide, text, o = {}) {
  tx(slide, text, Object.assign({ rtlMode: false, lang: "en-US" }, o));
}
function box(slide, x, y, w, h, fill, o = {}) {
  const opts = Object.assign({ x, y, w, h, fill: { color: fill }, line: { type: "none" }, rectRadius: 0.12 }, o);
  slide.addShape(o.shape || pres.shapes.ROUNDED_RECTANGLE, opts);
}
function softShadow() {
  return { type: "outer", color: "14213D", opacity: 0.12, blur: 10, offset: 3, angle: 90 };
}
function circle(slide, x, y, d, fill, o = {}) {
  slide.addShape(pres.shapes.OVAL, Object.assign({ x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" } }, o));
}
async function iconDot(slide, name, x, y, d, bg, fgHex, o = {}) {
  circle(slide, x, y, d, bg, o);
  const p = d * 0.28;
  slide.addImage({ data: await icon(name, fgHex), x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, altText: "" });
}
function badge(slide, n, x, y, d, bg, fg, size) {
  circle(slide, x, y, d, bg);
  tx(slide, String(n), { x, y, w: d, h: d, align: "center", valign: "middle", bold: true, color: fg, fontSize: size || Math.round(d * 30), rtlMode: false });
}
function arrowLeft(slide, x, y, w, h, color) {
  slide.addShape(pres.shapes.CHEVRON, { x, y, w, h, fill: { color }, line: { type: "none" }, flipH: true });
}
function bullets(items, o = {}) {
  return items.map((t, i) => ({
    text: t,
    options: Object.assign({ bullet: { indent: 18 }, breakLine: i < items.length - 1, paraSpaceAfter: 6 }, o),
  }));
}

// ---------- layouts ----------
const FOOTER = "التسويق الدولي الإلكتروني  |  المحاضرة 14: مدخل في التسويق الدولي";
function defineLayouts(bg, logoColor, logoWhite) {
  const logoH = 0.46, logoW = logoH * 250 / 58;
  pres.defineSlideMaster({
    title: "CONTENT",
    background: { color: COL.white },
    objects: [
      { image: { data: logoColor, x: M, y: 0.42, w: logoW, h: logoH, altText: "شعار جامعة الإسراء" } },
      { placeholder: { options: { name: "kicker", type: "body", x: 3.4, y: 0.34, w: W - M - 3.4, h: 0.34, fontFace: FONT, fontSize: 14, bold: true, color: COL.maroon, align: "right", valign: "middle", margin: 0, rtlMode: true }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 3.4, y: 0.68, w: W - M - 3.4, h: 0.72, fontFace: FONT, fontSize: 26, bold: true, color: COL.ink, align: "right", valign: "middle", margin: 0, rtlMode: true }, text: "" } },
      { text: { text: FOOTER, options: { x: W - M - 7, y: H - 0.5, w: 7, h: 0.3, fontFace: FONT, fontSize: 10, color: COL.slate, align: "right", valign: "middle", margin: 0, rtlMode: true, lang: "ar-SA" } } },
    ],
    slideNumber: { x: M, y: H - 0.5, w: 0.6, h: 0.3, fontFace: FONT, fontSize: 10, color: COL.slate, align: "left" },
  });
  pres.defineSlideMaster({
    title: "SECTION",
    background: { data: bg.section },
    objects: [
      { placeholder: { options: { name: "num", type: "body", x: 760 / 200 - 1.6, y: 750 / 200 - 0.85, w: 3.2, h: 1.7, fontFace: FONT, fontSize: 88, bold: true, color: COL.gold, align: "center", valign: "middle", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "kicker", type: "body", x: 6.9, y: 2.55, w: W - M - 6.9, h: 0.45, fontFace: FONT, fontSize: 18, bold: true, color: COL.gold, align: "right", valign: "middle", margin: 0, rtlMode: true }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 6.9, y: 3.0, w: W - M - 6.9, h: 1.25, fontFace: FONT, fontSize: 40, bold: true, color: COL.white, align: "right", valign: "middle", margin: 0, rtlMode: true }, text: "" } },
      { placeholder: { options: { name: "sub", type: "body", x: 6.9, y: 4.35, w: W - M - 6.9, h: 1.1, fontFace: FONT, fontSize: 18, color: COL.goldTint, align: "right", valign: "top", margin: 0, rtlMode: true }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "DARK",
    background: { data: bg.dark },
    objects: [
      { rect: { x: W - M - 2.75, y: 0.45, w: 2.75, h: 0.8, fill: { color: COL.white }, rectRadius: 0.4 } },
      { image: { data: logoColor, x: W - M - 2.75 + 0.3, y: 0.45 + 0.155, w: 2.15, h: 2.15 * 58 / 250, altText: "شعار جامعة الإسراء" } },
    ],
  });
  pres.defineSlideMaster({ title: "BLANK", background: { color: COL.white }, objects: [] });
}

function content(section, kicker, title) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(kicker, { placeholder: "kicker", rtlMode: true, lang: "ar-SA" });
  s.addText(title, { placeholder: "title", rtlMode: true, lang: "ar-SA" });
  return s;
}
function sectionSlide(section, num, kicker, title, sub, notes) {
  pres.addSection({ title: section });
  const s = pres.addSlide({ masterName: "SECTION", sectionTitle: section });
  s.addText(num, { placeholder: "num" });
  s.addText(kicker, { placeholder: "kicker", rtlMode: true, lang: "ar-SA" });
  s.addText(title, { placeholder: "title", rtlMode: true, lang: "ar-SA" });
  s.addText(sub, { placeholder: "sub", rtlMode: true, lang: "ar-SA" });
  s.addNotes(notes);
  return s;
}

// ======================================================================
async function build() {
  const bg = await backgrounds();
  const logoFile = path.join(ASSETS, "image8.png");
  const logoColor = "image/png;base64," + fs.readFileSync(logoFile).toString("base64");
  const logoWhite = await whiteLogo(logoFile);
  defineLayouts(bg, logoColor, logoWhite);

  const X0 = M, XW = W - 2 * M; // content frame
  const Y0 = 1.75;               // content top

  // ---------------- 1. Institutional cover ----------------
  pres.addSection({ title: "الافتتاح" });
  let s = pres.addSlide({ masterName: "BLANK", sectionTitle: "الافتتاح" });
  s.addImage({ path: path.join(ASSETS, "image1.jpeg"), x: 0, y: 0, w: W, h: H, altText: "غلاف دائرة التعليم الإلكتروني — جامعة الإسراء" });
  s.addNotes("شريحة الغلاف المؤسسي لدائرة التعليم الإلكتروني في جامعة الإسراء (من العرض الأصلي دون تعديل).");

  // ---------------- 2. Title ----------------
  s = pres.addSlide({ masterName: "DARK", sectionTitle: "الافتتاح" });
  tx(s, "التسويق الدولي الإلكتروني  ·  الفصل السابع  ·  المحاضرة (14)", { x: 5.2, y: 1.75, w: W - M - 5.2, h: 0.45, fontSize: 18, bold: true, color: COL.gold });
  tx(s, "مدخل في التسويق الدولي", { x: 3.4, y: 2.3, w: W - M - 3.4, h: 1.25, fontSize: 46, bold: true, color: COL.white, valign: "middle" });
  en(s, "Introduction to International Marketing", { x: 4.6, y: 3.55, w: W - M - 4.6, h: 0.55, fontSize: 24, color: COL.goldTint, align: "right" });
  const info = [
    ["LuUser", "محاضر المساق", "أ. مهند جمعة القانوع"],
    ["LuCalendar", "الفصل الدراسي", "الفصل الأول\n2026-2027"],
    ["LuGraduationCap", "الكلية والقسم", "كلية العلوم الإدارية والمالية\nقسم التجارة الإلكترونية والتسويق الرقمي"],
  ];
  const iw = [2.7, 2.7, 3.6], gapI = 0.35;
  let xr = W - M;
  for (let i = 0; i < info.length; i++) {
    const w = iw[i], x = xr - w;
    await iconDot(s, info[i][0], x + w - 0.55, 5.25, 0.55, COL.gold, HEX.ink);
    tx(s, info[i][1], { x, y: 5.22, w: w - 0.7, h: 0.3, fontSize: 12, color: COL.goldTint });
    tx(s, info[i][2], { x, y: 5.52, w: w - 0.7, h: 0.75, fontSize: 14, bold: true, color: COL.white });
    xr = x - gapI;
  }
  s.addNotes("مرحبًا بكم في المحاضرة الرابعة عشرة. نبدأ اليوم الفصل السابع: مدخل في التسويق الدولي. سننتقل من فكرة التسويق داخل الحدود إلى التسويق عبرها، ونختم بحالة عملية عن البن اليمني.");

  // ---------------- 3. Objectives ----------------
  s = content("الافتتاح", "أهداف المحاضرة", "بنهاية هذه المحاضرة سيكون الطالب قادرًا على");
  const objs = [
    ["LuBookOpen", "تعريف التسويق الدولي", "والتمييز بينه وبين التسويق المحلي"],
    ["LuShieldAlert", "شرح خصائصه الرئيسية", "المخاطر غير القابلة للتحكم، والتكيف"],
    ["LuTrendingUp", "بيان أهمية التسويق الدولي", "للدولة وللمؤسسة"],
    ["LuHistory", "تتبّع مراحل التطور الست", "من التبادل التجاري إلى التجارة الإلكترونية"],
    ["LuLayers", "التمييز بين درجات الالتزام", "بالأسواق الدولية (أبعاد العملية)"],
    ["LuScale", "تحليل المبادئ الخمسة", "وتطبيقها على حالة البن اليمني"],
  ];
  {
    const cw = (XW - 2 * 0.35) / 3, ch = 2.2, gy = 0.35;
    for (let i = 0; i < 6; i++) {
      const col = i % 3, row = Math.floor(i / 3);
      const x = W - M - (col + 1) * cw - col * 0.35, y = Y0 + 0.1 + row * (ch + gy);
      box(s, x, y, cw, ch, COL.mist);
      await iconDot(s, objs[i][0], x + cw - 0.95, y + 0.35, 0.7, COL.ink, HEX.gold);
      tx(s, String(i + 1).padStart(2, "0"), { x: x + 0.3, y: y + 0.3, w: 1, h: 0.6, fontSize: 28, bold: true, color: COL.gold, align: "left", rtlMode: false });
      tx(s, objs[i][1], { x: x + 0.3, y: y + 1.12, w: cw - 0.6, h: 0.42, fontSize: 17, bold: true });
      tx(s, objs[i][2], { x: x + 0.3, y: y + 1.55, w: cw - 0.6, h: 0.6, fontSize: 14, color: COL.slate });
    }
  }
  s.addNotes("اعرض الأهداف بإيجاز، واطلب من الطلاب العودة إليها في نهاية المحاضرة للتحقق من تحقيقها. الهدف السادس يربط النظرية بالتطبيق من خلال حالة البن اليمني.");

  // ---------------- 4. Agenda ----------------
  s = content("الافتتاح", "خريطة المحاضرة", "خمسة محاور تقودنا من المفهوم إلى التطبيق");
  const parts = [
    ["01", "المفهوم والخصائص", "تمهيد\nالتعريف\nالخصائص"],
    ["02", "الأهمية والتطور", "أهمية التسويق الدولي\nمراحل التطور الست"],
    ["03", "أبعاد عملية التسويق الدولي", "درجات التزام المؤسسة بالأسواق الدولية"],
    ["04", "مبادئ التسويق الدولي", "المبادئ الخمسة الحاكمة"],
    ["05", "حالة عملية", "البن اليمني"],
  ];
  {
    const gap = 0.25, cw = (XW - 4 * gap) / 5, y = Y0 + 0.35, ch = 4.3;
    for (let i = 0; i < 5; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      const dark = i === 0;
      box(s, x, y, cw, ch, i % 2 === 0 ? COL.ink : COL.ink2);
      tx(s, parts[i][0], { x: x + 0.25, y: y + 0.3, w: cw - 0.5, h: 0.9, fontSize: 44, bold: true, color: COL.gold, rtlMode: false, align: "right" });
      tx(s, parts[i][1], { x: x + 0.25, y: y + 1.35, w: cw - 0.5, h: 1.0, fontSize: 19, bold: true, color: COL.white, valign: "top" });
      tx(s, parts[i][2], { x: x + 0.25, y: y + 2.5, w: cw - 0.5, h: 1.6, fontSize: 14, color: COL.goldTint, paraSpaceAfter: 4 });
    }
  }
  s.addNotes("هذه خريطة المحاضرة. نبدأ بالمفهوم والخصائص، ثم الأهمية والتطور التاريخي، ثم درجات التزام المؤسسات بالأسواق الدولية، ثم المبادئ الخمسة، ونختم بحالة البن اليمني لربط المبادئ بالواقع.");

  // ======================= SECTION 01 =======================
  const S1 = "01 المفهوم والخصائص";
  sectionSlide(S1, "01", "المحور الأول", "المفهوم والخصائص", "من المقايضة إلى السوق الكوني: ما التسويق الدولي، وما الذي يميّزه عن التسويق المحلي؟",
    "ننتقل إلى المحور الأول: نبدأ بلمحة تاريخية، ثم التعريفات، ثم الخاصيتين الرئيسيتين للتسويق الدولي.");

  // ---------------- 6. Preface: evolution of exchange ----------------
  s = content(S1, "تمهيد", "من المقايضة إلى السوق الكوني");
  {
    const steps = [
      ["LuHandshake", "المقايضة", "أولى ملامح التسويق وبداياته على المستوى المحلي قديمًا"],
      ["LuRoute", "القوافل التجارية", "التصدير والاستيراد والتجارة البينية بين الدول المتجاورة: أهم مظاهر التسويق الدولي آنذاك"],
      ["LuGlobe", "التسويق الكوني", "مع نهاية القرن العشرين وبداية الألفية الثالثة اكتسب أهمية خاصة للشركات ومؤسسات الأعمال والحكومات"],
    ];
    const gap = 0.75, cw = (XW - 2 * gap) / 3, y = Y0 + 0.3, ch = 3.6;
    for (let i = 0; i < 3; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      const hi = i === 2;
      box(s, x, y, cw, ch, hi ? COL.ink : COL.mist);
      await iconDot(s, steps[i][0], x + cw / 2 - 0.5, y + 0.4, 1.0, hi ? COL.gold : COL.ink, hi ? HEX.ink : HEX.gold);
      tx(s, steps[i][1], { x: x + 0.2, y: y + 1.55, w: cw - 0.4, h: 0.5, fontSize: 19, bold: true, align: "center", color: hi ? COL.white : COL.ink });
      tx(s, steps[i][2], { x: x + 0.3, y: y + 2.15, w: cw - 0.6, h: 1.35, fontSize: 14.5, align: "center", color: hi ? COL.goldTint : COL.ink2 });
      if (i < 2) arrowLeft(s, x - gap + 0.2, y + ch / 2 - 0.3, 0.35, 0.6, COL.gold);
    }
    tx(s, "الفكرة الجوهرية: التسويق الدولي امتداد طبيعي لأقدم أشكال التبادل، اتسع نطاقه حتى أصبح يشمل العالم كله.",
      { x: X0, y: 5.9, w: XW, h: 0.5, fontSize: 16, color: COL.maroon, align: "center" });
  }
  s.addNotes("مثلما كانت المقايضة أول ملامح التسويق محليًا، كانت التجارة البينية بين الدول المتجاورة عبر القوافل التجارية أحد أهم مظاهر التسويق الدولي قديمًا. ومع نهاية القرن العشرين وبداية الألفية الثالثة أصبح للتسويق الدولي (الكوني) أهمية خاصة للشركات والحكومات. اسأل الطلاب: ما الذي تغيّر بين القوافل والتجارة الإلكترونية اليوم؟");

  // ---------------- 7. Why foreign markets matter ----------------
  s = content(S1, "تمهيد", "لماذا أصبحت الأسواق الأجنبية بهذه الأهمية؟");
  {
    const items = [
      ["LuGlobe", "حجم السوق", "أصبحت الأسواق الأجنبية تمثل جزءًا كبيرًا من السوق الكوني (العالمي)."],
      ["LuSwords", "شدة المنافسة", "صراع قائم بين المتنافسين على زيادة حصصهم السوقية من سوق إلى آخر."],
      ["LuCoins", "سلع منخفضة التكاليف", "تُعد الأسواق الأجنبية مصدرًا جيدًا للسلع منخفضة التكاليف."],
      ["LuFactory", "موارد وعوائد", "مصدر للتكنولوجيا ورأس المال والمواد الخام والمستلزمات السلعية الأخرى، وللأرباح."],
    ];
    const gx = 0.35, gy = 0.3, cw = (XW - gx) / 2, ch = 1.85;
    for (let i = 0; i < 4; i++) {
      const col = i % 2, row = Math.floor(i / 2);
      const x = W - M - (col + 1) * cw - col * gx, y = Y0 + row * (ch + gy);
      box(s, x, y, cw, ch, COL.mist);
      await iconDot(s, items[i][0], x + cw - 1.2, y + 0.42, 0.95, COL.ink, HEX.gold);
      tx(s, items[i][1], { x: x + 0.35, y: y + 0.35, w: cw - 1.8, h: 0.45, fontSize: 20, bold: true });
      tx(s, items[i][2], { x: x + 0.35, y: y + 0.85, w: cw - 1.8, h: 0.85, fontSize: 16, color: COL.ink2 });
    }
    tx(s, "تُستدل هذه الأهمية من إحصاءات الاستيراد والتصدير لبعض الدول، ومن المبيعات الأجنبية لبعض الشركات العالمية (يشير النص الأصلي إلى إحصاءات حتى منتصف التسعينيات).",
      { x: X0, y: 6.15, w: XW, h: 0.55, fontSize: 12, color: COL.slate });
  }
  s.addNotes("أربعة أسباب تفسر أهمية الأسواق الأجنبية: حجمها من السوق العالمي، والمنافسة على الحصص السوقية، وكونها مصدرًا للسلع منخفضة التكلفة، ومصدرًا للتكنولوجيا ورأس المال والمواد الخام والأرباح.\nملاحظة للمحاضر: يشير النص الأصلي إلى إحصاءات حتى منتصف التسعينيات دون عرضها؛ يُنصح بإضافة بيانات حديثة من مصدر موثوق (مثل منظمة التجارة العالمية) إن رغبت.");

  // ---------------- 8. Definition + concentric circles ----------------
  s = content(S1, "تعريف التسويق الدولي", "المفهوم نفسه… لكن بدائرة أوسع");
  {
    // definition card (right)
    const cx = 6.55, cw = W - M - cx;
    box(s, cx, Y0, cw, 2.9, COL.ink);
    tx(s, "”", { x: cx + cw - 0.9, y: Y0 + 0.05, w: 0.6, h: 0.8, fontSize: 60, bold: true, color: COL.gold, rtlMode: false });
    tx(s, "هو تلك الأنشطة التي تهتم بتحديد حاجات أو رغبات الناس، والعمل على إشباعها بطريقة لا تتعارض مع قوانين وتقاليد كل مجتمع، وتؤدي إلى تحقيق المنفعة المتبادلة.",
      { x: cx + 0.4, y: Y0 + 0.75, w: cw - 0.8, h: 1.95, fontSize: 19, color: COL.white, lineSpacingMultiple: 1.2 });
    box(s, cx, Y0 + 3.2, cw, 1.55, COL.goldTint);
    tx(s, [
      { text: "الاستنتاج: ", options: { bold: true, color: COL.maroon } },
      { text: "لا يختلف مفهوم التسويق الدولي عن مفهوم التسويق المحلي، غير أن دائرته في التسويق الدولي تتسع لتتجاوز الحدود الوطنية." },
    ], { x: cx + 0.35, y: Y0 + 3.4, w: cw - 0.7, h: 1.2, fontSize: 17, valign: "middle" });
    // concentric circles (left)
    const ccx = 3.3, ccy = 4.35;
    const rings = [[2.45, COL.ink, "التسويق الدولي", COL.white], [1.6, COL.teal, "التسويق المحلي", COL.white], [0.85, COL.gold, "المستهلك", COL.ink]];
    for (const [r, fill, label, fc] of rings) {
      circle(s, ccx - r, ccy - r, 2 * r, fill, { line: { color: COL.white, width: 2 } });
    }
    tx(s, "التسويق الدولي", { x: ccx - 1.5, y: ccy - 2.3, w: 3, h: 0.45, fontSize: 18, bold: true, color: COL.white, align: "center" });
    tx(s, "التسويق المحلي", { x: ccx - 1.3, y: ccy - 1.5, w: 2.6, h: 0.42, fontSize: 16, bold: true, color: COL.white, align: "center" });
    tx(s, "المستهلك", { x: ccx - 0.8, y: ccy - 0.25, w: 1.6, h: 0.5, fontSize: 18, bold: true, color: COL.ink, align: "center", valign: "middle" });
  }
  s.addNotes("التعريف: التسويق الدولي هو الأنشطة التي تهتم بتحديد حاجات الناس ورغباتهم وإشباعها بطريقة لا تتعارض مع قوانين كل مجتمع وتقاليده، وتحقق المنفعة المتبادلة.\nاستخدم الشكل: المستهلك في المركز، يحيط به التسويق المحلي، ثم التسويق الدولي الذي يوسّع الدائرة نفسها. الفكرة الرئيسية: المفهوم واحد، والنطاق هو ما يتسع.");

  // ---------------- 9. Other definitions ----------------
  s = content(S1, "تعريف التسويق الدولي", "تعريفات أخرى تُبرز زوايا مختلفة");
  {
    const defs = [
      ["LuArrowLeftRight", "زاوية التبادل عبر الحدود", "«مصطلح يشير إلى عمليات التبادل التي تتم عبر الحدود الدولية، بهدف إشباع الحاجات والرغبات الإنسانية.»"],
      ["LuTarget", "زاوية الربحية والأسواق", "«التسويق الدولي هو تلك الأنشطة التي تقوم بها المؤسسة لإيجاد علاقة بين الربحية والأسواق.»"],
      ["LuTrendingUp", "زاوية التنمية الاقتصادية", "«العملية التي يتم من خلالها خلق تمويل تبادل السلع بين المنتج والمستهلك، والتنمية الاقتصادية.» *"],
    ];
    const gap = 0.35, cw = (XW - 2 * gap) / 3, ch = 3.9, y = Y0 + 0.15;
    for (let i = 0; i < 3; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      box(s, x, y, cw, ch, COL.white, { line: { color: COL.mist, width: 1.5 }, shadow: softShadow() });
      await iconDot(s, defs[i][0], x + cw - 1.1, y + 0.35, 0.8, COL.goldTint, HEX.maroon);
      tx(s, defs[i][1], { x: x + 0.3, y: y + 1.3, w: cw - 0.6, h: 0.45, fontSize: 19, bold: true, color: COL.maroon });
      tx(s, defs[i][2], { x: x + 0.3, y: y + 1.85, w: cw - 0.6, h: 1.9, fontSize: 17, color: COL.ink, lineSpacingMultiple: 1.2 });
    }
    tx(s, "* صياغة هذا التعريف في المصدر الأصلي غير واضحة («خلق تمويل تبادل السلع»)؛ يُرجى مراجعتها في المرجع المعتمد للمساق.",
      { x: X0, y: 6.3, w: XW, h: 0.4, fontSize: 12, color: COL.slate });
  }
  s.addNotes("ثلاثة تعريفات إضافية، لكلٍّ منها زاوية: الأول يركّز على التبادل عبر الحدود لإشباع الحاجات، والثاني على العلاقة بين الربحية والأسواق، والثالث يربط التسويق الدولي بالتنمية الاقتصادية.\nتنبيه: صياغة التعريف الثالث في العرض الأصلي غير واضحة («خلق تمويل تبادل السلع»)، وقد يكون المقصود «خلق وتسهيل تبادل السلع». يُرجى التحقق من المرجع.");

  // ---------------- 10. Three steps ----------------
  s = content(S1, "تعريف التسويق الدولي", "التسويق الدولي في ثلاث خطوات رئيسية");
  {
    const st = [
      ["LuSearch", "المعرفة الجيدة للأسواق", "بالملاحظة والتحليل لكلٍّ من:", ["الطلب", "المنافسة", "الوسطاء", "المحيط القانوني والتقني والاقتصادي"]],
      ["LuTarget", "تحديد الغرض التجاري", "عمل مستهدف ومختار، والبحث عن أفضل وضعية لسياسات:", ["المنتج", "السعر", "التوزيع"]],
      ["LuMegaphone", "التسويق الجيد للمنتجات والخدمات", "عبر سياسة جيدة لـ:", ["الاتصال", "التوزيع", "وهي القواعد الأساسية للتسويق"]],
    ];
    const gap = 0.7, cw = (XW - 2 * gap) / 3, ch = 4.4, y = Y0 + 0.05;
    for (let i = 0; i < 3; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      box(s, x, y, cw, ch, COL.mist);
      badge(s, i + 1, x + cw - 0.95, y + 0.3, 0.7, COL.maroon, COL.white, 24);
      await iconDot(s, st[i][0], x + 0.3, y + 0.3, 0.7, COL.white, HEX.ink);
      tx(s, st[i][1], { x: x + 0.3, y: y + 1.2, w: cw - 0.6, h: 0.85, fontSize: 20, bold: true, valign: "middle" });
      tx(s, st[i][2], { x: x + 0.3, y: y + 2.1, w: cw - 0.6, h: 0.7, fontSize: 15, color: COL.slate });
      tx(s, bullets(st[i][3]), { x: x + 0.3, y: y + 2.8, w: cw - 0.6, h: 1.5, fontSize: 16, color: COL.ink });
      if (i < 2) arrowLeft(s, x - gap + 0.18, y + ch / 2 - 0.3, 0.34, 0.6, COL.gold);
    }
  }
  s.addNotes("الخطوة الأولى: فهم السوق بالملاحظة والتحليل (الطلب، المنافسة، الوسطاء، البيئة القانونية والتقنية والاقتصادية). الثانية: تحديد الغرض التجاري واختيار أفضل وضعية لسياسات المنتج والسعر والتوزيع. الثالثة: التنفيذ الجيد عبر سياسات الاتصال والتوزيع.\nمثال للنقاش: شركة فلسطينية تريد تصدير زيت الزيتون، ماذا تفعل في كل خطوة؟");

  // ---------------- 11. Characteristics overview ----------------
  s = content(S1, "خصائص التسويق الدولي", "خاصيتان رئيسيتان تميّزان التسويق الدولي");
  {
    const gap = 0.4, cw = (XW - gap) / 2, ch = 4.45, y = Y0;
    const ps = [
      ["LuShieldAlert", "1", "مواجهة مخاطر لا يمكن التحكم بها", "الحكومات ليست طرفًا محايدًا، والمخاطر السياسية في الأسواق الأجنبية قائمة.", COL.ink, COL.white, COL.goldTint, HEX.ink],
      ["LuShuffle", "2", "ضرورة التكيف مع ظروف كل سوق", "اختلاف الأسواق يفرض على الشركة استراتيجية تسويق خاصة بكل سوق.", COL.mist, COL.ink, COL.ink2, HEX.gold],
    ];
    for (let i = 0; i < 2; i++) {
      const p = ps[i], x = W - M - (i + 1) * cw - i * gap;
      box(s, x, y, cw, ch, p[4]);
      tx(s, p[1], { x: x + 0.45, y: y + 0.25, w: 1.5, h: 1.4, fontSize: 80, bold: true, color: COL.gold, align: "left", rtlMode: false });
      await iconDot(s, p[0], x + cw - 1.45, y + 0.45, 1.0, i === 0 ? COL.gold : COL.ink, p[7]);
      tx(s, p[2], { x: x + 0.45, y: y + 1.9, w: cw - 0.9, h: 1.0, fontSize: 26, bold: true, color: p[5], valign: "middle" });
      tx(s, p[3], { x: x + 0.45, y: y + 3.0, w: cw - 0.9, h: 1.1, fontSize: 17, color: p[6] });
    }
    tx(s, "الخاصية الثانية نابعة من الأولى: فاختلاف الحكومات والأسواق هو ما يفرض التكيف.",
      { x: X0, y: 6.4, w: XW, h: 0.35, fontSize: 14, color: COL.maroon, align: "center" });
  }
  s.addNotes("بصفة عامة للتسويق الدولي خاصيتان رئيسيتان: الأولى مواجهة مخاطر لا يمكن التحكم بها، والثانية ضرورة التكيف مع ظروف كل سوق، وهي نابعة من الأولى. سنفصّل كل خاصية في الشرائح التالية.");

  // ---------------- 12. Char 1a: governments ----------------
  s = content(S1, "الخاصية 1: مخاطر لا يمكن التحكم بها", "الحكومات تشجّع الصادرات وتقيّد الواردات");
  {
    const rx = 7.35, rw = W - M - rx;
    tx(s, bullets([
      "الشركة الراغبة في التصدير تدخل في علاقات جديدة؛ فالحكومات لا تقف محايدة أو سلبية، بل تؤدي دورًا أساسيًا من خلال أنظمتها وقوانينها السارية.",
      "رغم الخطابات والمطالبات المستمرة بحرية التجارة الخارجية، يعمل المسؤولون السياسيون باستمرار على زيادة الصادرات، ووضع العقبات أمام الواردات.",
      "الهدف الأساسي من هذا السلوك: تحقيق توازن ميزان المدفوعات الخارجية.",
    ], { paraSpaceAfter: 12 }), { x: rx, y: Y0 + 0.1, w: rw, h: 4.6, fontSize: 17, lineSpacingMultiple: 1.2 });
    // flow diagram (left)
    const lx = M, lw = 6.3;
    box(s, lx + 0.6, Y0 + 0.05, lw - 1.2, 0.85, COL.mist);
    tx(s, "↑ الصادرات      ↓ الواردات", { x: lx + 0.6, y: Y0 + 0.05, w: lw - 1.2, h: 0.85, fontSize: 19, bold: true, align: "center", valign: "middle" });
    s.addShape(pres.shapes.DOWN_ARROW, { x: lx + lw / 2 - 0.2, y: Y0 + 1.0, w: 0.4, h: 0.45, fill: { color: COL.gold }, line: { type: "none" } });
    box(s, lx + 0.6, Y0 + 1.55, lw - 1.2, 0.95, COL.ink);
    tx(s, "توازن ميزان المدفوعات", { x: lx + 0.6, y: Y0 + 1.55, w: lw - 1.2, h: 0.95, fontSize: 21, bold: true, color: COL.white, align: "center", valign: "middle" });
    s.addShape(pres.shapes.DOWN_ARROW, { x: lx + lw / 2 - 0.2, y: Y0 + 2.6, w: 0.4, h: 0.45, fill: { color: COL.gold }, line: { type: "none" } });
    const outs = [["LuBanknote", "ثبات قيمة العملة الوطنية"], ["LuGauge", "ثبات مستوى التضخم"], ["LuContainer", "تمويل الاستيراد الضروري"]];
    const ow = (lw - 0.4) / 3;
    for (let i = 0; i < 3; i++) {
      const x = lx + lw - (i + 1) * ow - i * 0.2, y = Y0 + 3.15;
      box(s, x, y, ow, 1.75, COL.goldTint);
      await iconDot(s, outs[i][0], x + ow / 2 - 0.3, y + 0.15, 0.6, COL.white, HEX.maroon);
      tx(s, outs[i][1], { x: x + 0.12, y: y + 0.82, w: ow - 0.24, h: 0.55, fontSize: 13, bold: true, align: "center", valign: "top" });
      if (i === 2) tx(s, "(مواد أولية، صناعة، طاقة)", { x: x + 0.08, y: y + 1.38, w: ow - 0.16, h: 0.35, fontSize: 11, color: COL.ink2, align: "center" });
    }
  }
  s.addNotes("الحكومات ليست محايدة؛ فهي تشجع الصادرات وتضع العقبات أمام الواردات رغم شعارات حرية التجارة، بهدف تحقيق توازن ميزان المدفوعات. وهذا التوازن أساس لثبات قيمة العملة الوطنية وثبات مستوى التضخم، ولتمويل الاستيراد الضروري من مواد أولية وصناعة وطاقة.\nهذه المخاطر خارج سيطرة الشركة، ولهذا تُسمى «مخاطر لا يمكن التحكم بها».");

  // ---------------- 13. Char 1b: home vs host governments ----------------
  s = content(S1, "الخاصية 1: مخاطر لا يمكن التحكم بها", "بين حكومة الدولة الأم وحكومات الأسواق الأجنبية");
  {
    const gap = 0.35, cw = (XW - gap) / 2, y = Y0, ch = 2.85;
    // right: home
    let x = W - M - cw;
    box(s, x, y, cw, ch, COL.mist);
    await iconDot(s, "LuLandmark", x + cw - 1.0, y + 0.3, 0.7, COL.ink, HEX.gold);
    tx(s, "الحكومة المحلية (دولة المُصدِّر)", { x: x + 0.3, y: y + 0.38, w: cw - 1.5, h: 0.55, fontSize: 19, bold: true });
    tx(s, "تتوقع الشركة المصدِّرة (أو الراغبة في التصدير) من حكومتها أن تسهّل لها هذه العملية من خلال إقامة العلاقات التجارية مع الدول الأخرى.",
      { x: x + 0.3, y: y + 1.2, w: cw - 0.6, h: 1.5, fontSize: 16, color: COL.ink2 });
    // left: host
    x = M;
    box(s, x, y, cw, ch, COL.mist);
    await iconDot(s, "LuGlobe", x + cw - 1.0, y + 0.3, 0.7, COL.ink, HEX.gold);
    tx(s, "حكومات الدول الأجنبية", { x: x + 0.3, y: y + 0.38, w: cw - 1.5, h: 0.55, fontSize: 19, bold: true });
    tx(s, [
      { text: "مُرحِّبة: ", options: { bold: true, color: COL.teal } },
      { text: "إذا سدّ المصدِّر عجزًا في منتجات ضرورية، أو قدّم سلعة أو خدمة تحمل تكنولوجيا جديدة.", options: { breakLine: true } },
      { text: "مُقيِّدة: ", options: { bold: true, color: COL.maroon } },
      { text: "تضع عقبات جمّة أمام الواردات رغم ادعاء حرية التجارة الخارجية." },
    ], { x: x + 0.3, y: y + 1.2, w: cw - 0.6, h: 1.55, fontSize: 16, color: COL.ink2, paraSpaceAfter: 8 });
    // bottom: political risk band
    const by = y + ch + 0.3, bh = 1.75;
    box(s, M, by, XW, bh, COL.ink);
    tx(s, "المخاطر والتوترات السياسية", { x: W - M - 4.2, y: by + 0.25, w: 3.9, h: 0.45, fontSize: 19, bold: true, color: COL.gold });
    const risks = ["الحروب", "الثورات", "الانقلابات"];
    for (let i = 0; i < 3; i++) {
      const cx = W - M - 4.2 + (2 - i) * 1.33;
      box(s, cx - 0.05 + 0.0, by + 0.9, 1.18, 0.5, COL.maroon, { rectRadius: 0.25 });
      tx(s, risks[i], { x: cx - 0.05, y: by + 0.9, w: 1.18, h: 0.5, fontSize: 15, bold: true, color: COL.white, align: "center", valign: "middle" });
    }
    tx(s, "قد تتعرض مشاريع الشركة ومخازنها أو صادراتها في هذه الدول للأضرار؛ لذا يجب على مسؤولي التسويق الدولي معرفة هذه المخاطر والفرص المتاحة، وإدراجها في استراتيجية الشركة.",
      { x: M + 0.35, y: by + 0.25, w: XW - 5.0, h: bh - 0.5, fontSize: 16, color: COL.white, valign: "middle" });
  }
  s.addNotes("الشركة المصدرة تتعامل مع طرفين حكوميين: حكومتها التي تتوقع منها التسهيل وإقامة العلاقات التجارية، وحكومات الدول الأجنبية التي قد ترحب بها (إذا سدّت عجزًا أو جلبت تكنولوجيا جديدة) أو تقيّدها رغم ادعاء حرية التجارة.\nأضف إلى ذلك المخاطر السياسية: الحروب والثورات والانقلابات، التي قد تضر بمشاريع الشركة ومخازنها وصادراتها؛ لذا يجب إدراجها في الاستراتيجية.");

  // ---------------- 14. Char 2: adaptation ----------------
  s = content(S1, "الخاصية 2: التكيف مع ظروف كل سوق", "لكل سوق ظروفه: التكيف ضرورة لا خيار");
  {
    tx(s, "التكيف مع الأسواق الدولية قد ينعكس على طبيعة التشغيل والتنظيم وأسلوبهما في الشركة؛ فالمنتج المقبول لدى نسبة كبيرة من المستهلكين في بلد ما، قد لا يرغب فيه إلا قلة في بلد أو سوق آخر.",
      { x: X0, y: Y0 - 0.05, w: XW, h: 0.85, fontSize: 17, color: COL.ink2 });
    const diffs = [
      ["LuStore", "طبيعة السوق ومضمونه"], ["LuLandmark", "البيئة السياسية والإدارية"], ["LuCoins", "الظروف الاقتصادية"],
      ["LuUsers", "القيم الاجتماعية"], ["LuShoppingCart", "عادات الشراء والاستهلاك"], ["LuHeart", "أذواق المستهلكين ورغباتهم"],
    ];
    const gx = 0.25, gy = 0.25, gw = 8.2, cw = (gw - 2 * gx) / 3, ch = 1.6, y0 = Y0 + 1.0;
    for (let i = 0; i < 6; i++) {
      const col = i % 3, row = Math.floor(i / 3);
      const x = W - M - (col + 1) * cw - col * gx, y = y0 + row * (ch + gy);
      box(s, x, y, cw, ch, COL.mist);
      await iconDot(s, diffs[i][0], x + cw / 2 - 0.32, y + 0.2, 0.64, COL.ink, HEX.gold);
      tx(s, diffs[i][1], { x: x + 0.1, y: y + 0.95, w: cw - 0.2, h: 0.5, fontSize: 15, bold: true, align: "center" });
    }
    const ex = M, ew = XW - gw - 0.35;
    box(s, ex, y0, ew, 2 * ch + gy, COL.goldTint);
    await iconDot(s, "LuSnowflake", ex + ew - 0.95, y0 + 0.3, 0.65, COL.maroon, HEX.white);
    tx(s, "مثال", { x: ex + 0.3, y: y0 + 0.38, w: ew - 1.4, h: 0.5, fontSize: 20, bold: true, color: COL.maroon });
    tx(s, "الوجبات الغذائية المجمدة وسريعة التحضير المستخدمة في أوروبا غير مقبولة في بلد مثل اليمن والسعودية.",
      { x: ex + 0.3, y: y0 + 1.15, w: ew - 0.6, h: 2.0, fontSize: 17, lineSpacingMultiple: 1.2 });
  }
  s.addNotes("الخاصية الثانية: ضرورة التكيف. الأسواق تختلف في طبيعتها، وفي بيئتها السياسية والإدارية والاقتصادية، وفي القيم الاجتماعية وعادات الشراء والأذواق. مثال المصدر: الوجبات المجمدة المنتشرة في أوروبا غير مقبولة في اليمن والسعودية.\nملاحظة: هذا المثال من المصدر الأصلي وقد يكون تعميمًا؛ يمكن أن تطلب من الطلاب أمثلة حديثة من السوق المحلي (مثل تكييف قوائم مطاعم الوجبات السريعة العالمية).");

  // ---------------- 15. Strategy requirements ----------------
  s = content(S1, "الخاصية 2: التكيف مع ظروف كل سوق", "ثلاث ركائز لاستراتيجية تسويق تتكيف مع كل سوق");
  {
    tx(s, "تفرض التغيرات والاختلافات في سلوك كل بلد أو سوق على الشركة وضع استراتيجية تسويق خاصة تتميز بما يلي:",
      { x: X0, y: Y0 - 0.05, w: XW, h: 0.5, fontSize: 17, color: COL.ink2 });
    const r = [
      ["LuRadar", "نظام فعّال لمراقبة الأسواق", "يُفضَّل أن تكون الرقابة مباشرة من خلال التواجد في هذه الأسواق، للتعرف على التغيرات الجديدة بسرعة."],
      ["LuZap", "الرد السريع على الطلبات الخاصة", "وهذا يتطلب تكييف وظيفة الإنتاج مع قرارات إدارة التسويق."],
      ["LuActivity", "نظام لمتابعة النتائج", "مراقبة فعّالة لسلوك المنتج، وللقرارات والحلول المتخذة تجاه الصعوبات المتعلقة بالتغيرات المحاسبية والمالية المسجلة في إدارة الشركة."],
    ];
    const gap = 0.35, cw = (XW - 2 * gap) / 3, ch = 3.9, y = Y0 + 0.65;
    for (let i = 0; i < 3; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      box(s, x, y, cw, ch, i === 1 ? COL.ink : COL.mist);
      const dk = i === 1;
      await iconDot(s, r[i][0], x + cw - 1.15, y + 0.35, 0.85, dk ? COL.gold : COL.ink, dk ? HEX.ink : HEX.gold);
      tx(s, String(i + 1).padStart(2, "0"), { x: x + 0.3, y: y + 0.4, w: 1.2, h: 0.7, fontSize: 30, bold: true, color: COL.gold, align: "left", rtlMode: false });
      tx(s, r[i][1], { x: x + 0.3, y: y + 1.4, w: cw - 0.6, h: 0.85, fontSize: 20, bold: true, color: dk ? COL.white : COL.ink, valign: "middle" });
      tx(s, r[i][2], { x: x + 0.3, y: y + 2.3, w: cw - 0.6, h: 1.5, fontSize: 14, color: dk ? COL.goldTint : COL.ink2 });
    }
  }
  s.addNotes("لكي تتكيف الشركة مع اختلافات الأسواق تحتاج إلى ثلاث ركائز: نظام مراقبة فعّال للأسواق (ويفضل التواجد المباشر)، وقدرة على الرد السريع على الطلبات الخاصة بتكييف الإنتاج مع قرارات التسويق، ونظام لمتابعة النتائج والقرارات المتخذة، بما فيها الجوانب المحاسبية والمالية.");

  // ======================= SECTION 02 =======================
  const S2 = "02 الأهمية والتطور";
  sectionSlide(S2, "02", "المحور الثاني", "الأهمية والتطور", "لماذا تتجه الدول والمؤسسات إلى الأسواق الدولية؟ وكيف تطوّر هذا النشاط عبر الزمن؟",
    "المحور الثاني: أهمية التسويق الدولي على مستويي الدولة والمؤسسة، ثم المراحل الست لتطوره.");

  // ---------------- 17. Importance: country ----------------
  s = content(S2, "أهمية التسويق الدولي", "على مستوى الدولة: مكاسب اقتصادية وتنموية");
  {
    box(s, M, Y0 - 0.05, XW, 1.05, COL.goldTint);
    tx(s, [
      { text: "تحرص دول كثيرة على إبرام الاتفاقيات التجارية لتشجيع التجارة الخارجية بشقّيها: الاستيراد والتصدير. " },
      { text: "وأوضح المكاسب: ", options: { bold: true, color: COL.maroon } },
      { text: "فتح المجال أمام الصناعات التي تتمتع فيها الدولة بمزايا على نظيراتها في الدول الأجنبية." },
    ], { x: M + 0.35, y: Y0 - 0.05, w: XW - 0.7, h: 1.05, fontSize: 16, valign: "middle" });
    const it = [
      ["LuBanknote", "العملة الصعبة", "التصدير وسيلة للحصول على العملة الصعبة لاستيراد ما لا يُنتَج محليًا؛ وهو كسب قومي يرفع مستوى المعيشة والتنمية والقدرة الشرائية للمستهلكين."],
      ["LuBuilding2", "الاستثمار الأجنبي المباشر", "تستفيد منه الدول النامية اقتصاديًا واجتماعيًا وسياسيًا، رغم أن الدول المستثمرة لا تفعل ذلك إلا لمصلحتها الخاصة."],
      ["LuSprout", "دعم عجلة التنمية", "لأن التسويق الدولي يحتاج إلى مهارات، ويخضع لاعتبارات متعددة."],
      ["LuBriefcase", "خلق فرص العمل", "من خلال توسع نشاط المؤسسات ورفع حجم الإنتاج بغية تحقيق أكبر عائد."],
    ];
    const gx = 0.35, gy = 0.25, cw = (XW - gx) / 2, ch = 1.85, y0 = Y0 + 1.3;
    for (let i = 0; i < 4; i++) {
      const col = i % 2, row = Math.floor(i / 2);
      const x = W - M - (col + 1) * cw - col * gx, y = y0 + row * (ch + gy);
      box(s, x, y, cw, ch, COL.mist);
      await iconDot(s, it[i][0], x + cw - 1.05, y + 0.3, 0.75, COL.ink, HEX.gold);
      tx(s, it[i][1], { x: x + 0.3, y: y + 0.3, w: cw - 1.5, h: 0.45, fontSize: 19, bold: true });
      tx(s, it[i][2], { x: x + 0.3, y: y + 0.8, w: cw - 1.5, h: 0.95, fontSize: 14.5, color: COL.ink2 });
    }
  }
  s.addNotes("على مستوى الدولة: الاتفاقيات التجارية تهدف لتشجيع الاستيراد والتصدير، وأوضح مكسب هو فتح المجال للصناعات التي تتمتع فيها الدولة بمزايا. ثم أربعة مكاسب: العملة الصعبة، والاستثمار الأجنبي المباشر للدول النامية (مع التنبيه إلى أن المستثمر يعمل لمصلحته)، ودعم التنمية، وخلق فرص العمل.");

  // ---------------- 18. Importance: firm ----------------
  s = content(S2, "أهمية التسويق الدولي", "على مستوى المؤسسة: فرص نمو خارجية");
  {
    const it = [
      ["LuPackage", "تصريف الفائض", "يسمح ببيع فائض إنتاج المؤسسة في الخارج."],
      ["LuChartLine", "زيادة رقم الأعمال", "توسيع قاعدة المبيعات والإيرادات."],
      ["LuFactory", "رفع حجم الإنتاج", "التوسع في النشاط بغية تحقيق أكبر عائد."],
      ["LuAward", "بناء السمعة", "سمعة جيدة للشركة على المستويين المحلي والدولي."],
      ["LuShield", "تخفيف الضغط المحلي", "تجنّب حدة المنافسة أو انخفاض الطلب في السوق المحلي."],
      ["LuLayers", "وفورات الحجم", "تشجيع الإنتاج على نطاق واسع، مما يخلق وفورات كبيرة."],
    ];
    const gx = 0.3, gy = 0.3, cw = (XW - 2 * gx) / 3, ch = 2.15;
    for (let i = 0; i < 6; i++) {
      const col = i % 3, row = Math.floor(i / 3);
      const x = W - M - (col + 1) * cw - col * gx, y = Y0 + 0.1 + row * (ch + gy);
      box(s, x, y, cw, ch, COL.white, { line: { color: COL.mist, width: 1.5 }, shadow: softShadow() });
      await iconDot(s, it[i][0], x + cw - 0.95, y + 0.3, 0.65, COL.goldTint, HEX.maroon);
      tx(s, it[i][1], { x: x + 0.3, y: y + 1.05, w: cw - 0.6, h: 0.45, fontSize: 19, bold: true });
      tx(s, it[i][2], { x: x + 0.3, y: y + 1.5, w: cw - 0.6, h: 0.6, fontSize: 15, color: COL.ink2 });
    }
  }
  s.addNotes("على مستوى المؤسسة: تصريف الفائض، وزيادة رقم الأعمال، ورفع حجم الإنتاج، وبناء سمعة محلية ودولية، والهروب من حدة المنافسة أو ضعف الطلب محليًا، وتحقيق وفورات الحجم عبر الإنتاج الواسع.\nملاحظة: «خلق فرص العمل» ورد مرتين في العرض الأصلي، فدُمج في شريحة مستوى الدولة.");

  // ---------------- 19. Evolution timeline ----------------
  s = content(S2, "تطور التسويق الدولي", "ست مراحل رسمت ملامح التسويق الدولي");
  {
    tx(s, "مرّ التسويق الدولي بعدة مراحل حتى وصل إلى حالته الراهنة من التعدد في عملياته وتشعّب ممارساته في الأسواق الدولية:",
      { x: X0, y: Y0 - 0.05, w: XW, h: 0.5, fontSize: 17, color: COL.ink2 });
    const st = [
      ["LuArrowLeftRight", "التبادل التجاري", "الخمسينيات – 1960"],
      ["LuNetwork", "التجمعات الاقتصادية", "السوق الأوروبية المشتركة، نافتا"],
      ["LuStore", "الشركات الصغيرة والمتوسطة", "بداية الثمانينيات"],
      ["LuGlobe", "السوق العالمي (شبه المنافسة)", "منذ 1985"],
      ["LuFileText", "التجارة الدولية", "اتفاقية الجات GATT"],
      ["LuMonitor", "التجارة الإلكترونية", "مطلع الألفية الثالثة"],
    ];
    const ly = Y0 + 1.85, seg = XW / 6;
    s.addShape(pres.shapes.LINE, { x: M + seg / 2, y: ly, w: XW - seg, h: 0, line: { color: COL.gold, width: 3 } });
    for (let i = 0; i < 6; i++) {
      const cx = W - M - seg * (i + 0.5);
      const d = 1.0;
      circle(s, cx - d / 2, ly - d / 2, d, i === 5 ? COL.gold : COL.ink, { line: { color: COL.white, width: 3 } });
      s.addImage({ data: await icon(st[i][0], i === 5 ? HEX.ink : HEX.gold), x: cx - 0.24, y: ly - 0.24, w: 0.48, h: 0.48 });
      tx(s, "المرحلة " + (i + 1), { x: cx - seg / 2 + 0.05, y: ly - 1.2, w: seg - 0.1, h: 0.4, fontSize: 14, bold: true, color: COL.maroon, align: "center" });
      tx(s, st[i][1], { x: cx - seg / 2 + 0.08, y: ly + 0.75, w: seg - 0.16, h: 0.95, fontSize: 17, bold: true, align: "center", valign: "top" });
      box(s, cx - seg / 2 + 0.12, ly + 1.8, seg - 0.24, 0.85, COL.mist);
      tx(s, st[i][2], { x: cx - seg / 2 + 0.17, y: ly + 1.8, w: seg - 0.34, h: 0.85, fontSize: 13, color: COL.ink2, align: "center", valign: "middle" });
    }
    tx(s, "المراحل تعكس محطات بارزة، وقد تتداخل زمنيًا (انظر ملاحظات المحاضر).", { x: X0, y: 6.45, w: XW, h: 0.35, fontSize: 12, color: COL.slate, align: "center" });
  }
  s.addNotes("نظرة شاملة على المراحل الست، من التبادل التجاري في الخمسينيات حتى التجارة الإلكترونية.\nتنبيه للمحاضر: المراحل في المصدر مرتّبة موضوعيًا أكثر منها زمنيًا؛ فاتفاقية الجات (GATT) وُقّعت عام 1947 أي قبل «المرحلة الأولى»، واتفاقية نافتا دخلت حيز التنفيذ عام 1994 أي بعد 1985. يُفضَّل توضيح ذلك للطلاب.");

  // ---------------- 20/21. Stage details ----------------
  const stages = [
    ["التبادل التجاري", "الخمسينيات حتى 1960م", "تشجيع التبادل التجاري بين الدول عن طريق تخفيض الرسوم الجمركية، وتوفير وسائل متعددة لتسهيل انتقال السلع والخدمات عبر الحدود الدولية."],
    ["التجمعات الاقتصادية", "بلا تاريخ محدد في المصدر", "ظهور التجمعات الاقتصادية في عدة مناطق من العالم، وحققت مزايا عديدة مثل زيادة حجم السوق ونمو الأعمال. أبرزها: السوق الأوروبية المشتركة، والتجمع الاقتصادي لدول أمريكا الشمالية (نافتا)."],
    ["ظهور الشركات الصغيرة والمتوسطة", "بداية الثمانينيات", "نشطت التجارة واستطاعت هذه الشركات النفاذ إلى الأسواق الخارجية، محققةً أرباحًا أفضل من تلك التي تحققها الشركات الكبيرة."],
    ["السوق العالمي (شبه المنافسة)", "منذ عام 1985م", "تقارب الطلب على السلع والخدمات بين الدول، وتقارب الخصائص الثقافية والاجتماعية؛ فضاقت الفجوة الاستهلاكية، وأصبحت المنتجات ذات طابع دولي بعد أن كانت محلية."],
    ["التجارة الدولية", "اتفاقية الجات GATT", "بدأت مع الاتفاقية العامة للتعريفات الجمركية والتجارة، المعروفة باسم «الجات» (GATT)، وتهدف إلى النفاذ إلى الأسواق دون قيود من الدول المضيفة."],
    ["التجارة الإلكترونية", "مطلع الألفية الثالثة", "انتشر استخدام نظم المعلومات والشبكة العنكبوتية (الإنترنت) بين المؤسسات والمنظمات والأفراد، فأتاحت فرصة أكبر لأن يكتسب نشاط التسويق صفة العالمية."],
  ];
  const stageNotes = [
    "المراحل الثلاث الأولى: (1) التبادل التجاري: الخمسينيات حتى 1960، بتخفيض الرسوم الجمركية وتسهيل انتقال السلع. (2) التجمعات الاقتصادية: زيادة حجم السوق ونمو الأعمال، مثل السوق الأوروبية المشتركة ونافتا. (3) الشركات الصغيرة والمتوسطة: مع بداية الثمانينيات نفذت إلى الأسواق الخارجية.\nتنبيهات: (أ) ينسب النص الأصلي تخفيض الرسوم الجمركية إلى «الشركات الأجنبية»، بينما تُقرّ الرسوم عادةً من قبل الحكومات؛ لذا صيغت العبارة بشكل محايد. (ب) عبارة «أرباح أفضل من الشركات الكبيرة» واردة في المصدر دون دليل، ويُستحسن تقديمها كرأي للمؤلف.",
    "المراحل الثلاث الأخيرة: (4) السوق العالمي منذ 1985: تقارب الأذواق والخصائص الثقافية. (5) التجارة الدولية مع اتفاقية الجات. (6) التجارة الإلكترونية مع انتشار الإنترنت.\nتصويبات: (أ) الاسم الصحيح للاتفاقية: General Agreement on Tariffs and Trade (ورد في الأصل: for Tariff & Trade). (ب) ورد في الأصل «بداية الألفية الثانية» والمقصود الألفية الثالثة (عام 2000 وما بعده). (ج) ورد «الشبكة العنقودية» والمقصود «الشبكة العنكبوتية». للمعلومة: حلّت منظمة التجارة العالمية محل الجات عام 1995.",
  ];
  for (let part = 0; part < 2; part++) {
    s = content(S2, "تطور التسويق الدولي", part === 0 ? "المراحل 1–3: من التبادل إلى الشركات الصغيرة" : "المراحل 4–6: من تقارب الأسواق إلى الإنترنت");
    const gap = 0.35, cw = (XW - 2 * gap) / 3, ch = 4.5, y = Y0 + 0.05;
    for (let k = 0; k < 3; k++) {
      const i = part * 3 + k, x = W - M - (k + 1) * cw - k * gap;
      box(s, x, y, cw, ch, COL.mist);
      badge(s, i + 1, x + cw - 1.0, y + 0.3, 0.75, i === 5 ? COL.gold : COL.ink, i === 5 ? COL.ink : COL.gold, 26);
      tx(s, stages[i][0], { x: x + 0.3, y: y + 1.2, w: cw - 0.6, h: 0.85, fontSize: 20, bold: true, valign: "middle" });
      box(s, x + 0.3, y + 2.1, cw - 0.6, 0.45, COL.goldTint, { rectRadius: 0.22 });
      tx(s, stages[i][1], { x: x + 0.3, y: y + 2.1, w: cw - 0.6, h: 0.45, fontSize: 13, bold: true, color: COL.maroon, align: "center", valign: "middle" });
      tx(s, stages[i][2], { x: x + 0.3, y: y + 2.75, w: cw - 0.6, h: 1.65, fontSize: 15, color: COL.ink2 });
    }
    s.addNotes(stageNotes[part]);
  }

  // ======================= SECTION 03 =======================
  const S3 = "03 أبعاد عملية التسويق الدولي";
  sectionSlide(S3, "03", "المحور الثالث", "أبعاد عملية التسويق الدولي", "من عميل أجنبي يطرق الباب… إلى النظر إلى العالم كله بوصفه سوقًا واحدة",
    "المحور الثالث: أبعاد عملية التسويق الدولي، أي الدرجات المتفاوتة لالتزام المؤسسة بالأسواق الدولية.");

  // ---------------- 23. Core of the process ----------------
  s = content(S3, "أبعاد عملية التسويق الدولي", "جوهر العملية: من الفرصة إلى الاستراتيجية");
  {
    const st = [["LuEye", "فهم الفرص الخارجية"], ["LuLightbulb", "استيعابها"], ["LuSearch", "تحديد الفرص المربحة وتحليلها"], ["LuSettings", "تصميم استراتيجية المنتجات والخدمات والأسعار"]];
    const gap = 0.5, cw = (XW - 3 * gap) / 4, ch = 2.6, y = Y0 + 0.1;
    for (let i = 0; i < 4; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      const last = i === 3;
      box(s, x, y, cw, ch, last ? COL.ink : COL.mist);
      await iconDot(s, st[i][0], x + cw / 2 - 0.4, y + 0.35, 0.8, last ? COL.gold : COL.ink, last ? HEX.ink : HEX.gold);
      tx(s, st[i][1], { x: x + 0.15, y: y + 1.3, w: cw - 0.3, h: 1.15, fontSize: 16, bold: true, align: "center", valign: "middle", color: last ? COL.white : COL.ink });
      if (i < 3) arrowLeft(s, x - gap + 0.12, y + ch / 2 - 0.25, 0.27, 0.5, COL.gold);
    }
    tx(s, "الهدف: تحقيق أفضل تبادل تجاري", { x: X0, y: y + ch + 0.2, w: XW, h: 0.45, fontSize: 18, bold: true, color: COL.teal, align: "center" });
    const qy = y + ch + 0.9;
    box(s, M, qy, XW, 1.35, COL.goldTint);
    await iconDot(s, "LuCircleHelp", W - M - 1.05, qy + 0.3, 0.75, COL.maroon, HEX.white);
    tx(s, "لكن ما أوجه التشابه والاختلاف في أنشطة التسويق الدولي بين المؤسسات؟ الإجابة: هناك درجات متفاوتة من الالتزام بغزو الأسواق الدولية، وهي ما تعكسه أبعاد التسويق الدولي.",
      { x: M + 0.35, y: qy, w: XW - 1.7, h: 1.35, fontSize: 17, valign: "middle" });
  }
  s.addNotes("العناصر الرئيسية لعملية التسويق الدولي (أو التبادل الدولي): القدرة على فهم الفرص الخارجية واستيعابها، وتحديد الفرص المربحة وتحليلها، كأساس لتصميم استراتيجية المنتجات والخدمات والأسعار لتحقيق أفضل تبادل تجاري.\nثم اطرح السؤال: هل تمارس كل المؤسسات التسويق الدولي بالدرجة نفسها؟ الإجابة تقودنا إلى «درجات الالتزام».");

  // ---------------- 24. Staircase overview ----------------
  const levels = [
    ["تصدير عَرَضي", "العملاء الأجانب يأتون بأنفسهم"],
    ["تصريف فائض مؤقت", "دون نية في التصدير"],
    ["صفقات غير منتظمة", "دون تمثيل دائم في الخارج"],
    ["التزام دائم", "طاقة إنتاجية ووسطاء دائمون"],
    ["منح التراخيص", "الإنتاج في السوق الأجنبي مقابل عائد"],
    ["العولمة", "العالم بأكمله سوق واحدة"],
  ];
  s = content(S3, "أبعاد عملية التسويق الدولي", "درجات التزام المؤسسة بالأسواق الدولية");
  {
    const n = 6, gap = 0.12, cw = (XW - (n - 1) * gap) / n, base = 6.6, stepH = 0.4, minH = 2.3;
    for (let i = 0; i < n; i++) {
      const x = W - M - (i + 1) * cw - i * gap, h = minH + i * stepH, y = base - h;
      const fill = i < 3 ? COL.mist : (i === 5 ? COL.gold : COL.ink);
      const fc = i < 3 ? COL.ink : (i === 5 ? COL.ink : COL.white);
      box(s, x, y, cw, h, fill, { rectRadius: 0.08 });
      tx(s, String(i + 1), { x: x + 0.15, y: y + 0.12, w: cw - 0.3, h: 0.55, fontSize: 26, bold: true, color: i < 3 ? COL.maroon : (i === 5 ? COL.ink : COL.gold), rtlMode: false, align: "right" });
      tx(s, levels[i][0], { x: x + 0.15, y: y + 0.62, w: cw - 0.3, h: 0.75, fontSize: 15.5, bold: true, color: fc });
      tx(s, levels[i][1], { x: x + 0.15, y: y + 1.42, w: cw - 0.3, h: 0.75, fontSize: 12.5, color: i < 3 ? COL.ink2 : (i === 5 ? COL.ink : COL.goldTint) });
    }
    // direction arrow
    s.addShape(pres.shapes.LEFT_ARROW, { x: W - M - 5.2, y: Y0 + 0.15, w: 5.2, h: 0.55, fill: { color: COL.goldTint }, line: { type: "none" } });
    tx(s, "تزايد درجة الالتزام", { x: W - M - 4.6, y: Y0 + 0.15, w: 4.3, h: 0.55, fontSize: 15, bold: true, color: COL.maroon, align: "center", valign: "middle" });
  }
  s.addNotes("هذا السلّم يلخّص أبعاد التسويق الدولي بوصفها درجات متصاعدة من الالتزام: من مؤسسة لا تبحث عن عملاء أجانب أصلًا، إلى مؤسسة ترى العالم كله سوقًا واحدة. العناوين المختصرة (مثل «تصدير عَرَضي») صياغة توضيحية للمحاضرة، والتفاصيل في الشريحتين التاليتين.");

  const lvlDetail = [
    ["LuDoorOpen", "لا تبذل المؤسسة أي جهد للبحث عن عملاء خارج الحدود الوطنية، ومع ذلك تبيع بعض منتجاتها لعملاء أجانب يسعون إليها بأنفسهم."],
    ["LuPackage", "عند وجود فائض مؤقت في الإنتاج، قد تلجأ المؤسسة إلى تصريفه في الأسواق الخارجية، دون نية في التصدير."],
    ["LuHandshake", "تستمر المؤسسة في محاولات التسويق خارج حدودها لتحقيق عائد أكبر، في شكل عقود وصفقات بيع غير منتظمة، دون أن يكون لها تمثيل دائم."],
    ["LuFactory", "امتلاك طاقة إنتاجية دائمة، واستخدام وسطاء دائمين للتسويق الخارجي، بهدف توسيع سوق المنتجات المسوَّقة محليًا، مع تعديل المنتج عند الحاجة لمراعاة ذوق المستهلك الأجنبي."],
    ["LuBadgeCheck", "منح تراخيص لمؤسسات أجنبية لتنتج بموجبها في أسواقها المحلية، وتكتفي المؤسسة المرخِّصة بعائد الترخيص."],
    ["LuGlobe", "تتلاشى فكرة الحدود الوطنية، وتصبح العولمة — بفضل نشاط التسويق الدولي — الوسيلة الأفضل لإلغاء هذه الحدود؛ إذ تنظر المؤسسة إلى العالم بأكمله على أنه سوق لمنتجاتها. *"],
  ];
  for (let part = 0; part < 2; part++) {
    s = content(S3, "أبعاد عملية التسويق الدولي", part === 0 ? "الدرجات 1–3: تسويق خارجي دون التزام دائم" : "الدرجات 4–6: من الالتزام الدائم إلى العولمة");
    const gap = 0.35, cw = (XW - 2 * gap) / 3, ch = 3.75, y = Y0 + 0.05;
    for (let k = 0; k < 3; k++) {
      const i = part * 3 + k, x = W - M - (k + 1) * cw - k * gap;
      const hi = i === 5;
      box(s, x, y, cw, ch, hi ? COL.ink : COL.mist);
      badge(s, i + 1, x + cw - 0.95, y + 0.3, 0.7, hi ? COL.gold : COL.maroon, hi ? COL.ink : COL.white, 24);
      await iconDot(s, lvlDetail[i][0], x + 0.3, y + 0.3, 0.7, hi ? COL.ink2 : COL.white, hi ? HEX.gold : HEX.ink);
      tx(s, levels[i][0], { x: x + 0.3, y: y + 1.2, w: cw - 0.6, h: 0.5, fontSize: 21, bold: true, color: hi ? COL.white : COL.ink });
      tx(s, lvlDetail[i][1], { x: x + 0.3, y: y + 1.8, w: cw - 0.6, h: ch - 2.0, fontSize: 15.5, color: hi ? COL.goldTint : COL.ink2, lineSpacingMultiple: 1.15 });
    }
    if (part === 0) {
      const by = y + ch + 0.25;
      box(s, M, by, XW, 0.95, COL.goldTint);
      tx(s, [
        { text: "القاسم المشترك: ", options: { bold: true, color: COL.maroon } },
        { text: "التسويق الخارجي في هذه الدرجات عَرَضي أو مؤقت، ودون تمثيل دائم للمؤسسة في الأسواق الأجنبية." },
      ], { x: M + 0.3, y: by, w: XW - 0.6, h: 0.95, fontSize: 15.5, valign: "middle" });
    }
    if (part === 1) {
      const by = y + ch + 0.25;
      box(s, M, by, XW, 0.95, COL.goldTint);
      s.addImage({ data: await icon("LuLightbulb", HEX.maroon), x: W - M - 0.8, y: by + 0.25, w: 0.45, h: 0.45 });
      tx(s, [
        { text: "مثال على منح التراخيص: ", options: { bold: true, color: COL.maroon } },
        { text: "منحت شركة كوكاكولا تراخيص لمؤسسات أجنبية في دول مختلفة لإنتاج المنتج نفسه، بالمواصفات والخصائص نفسها، وتحت العلامة التجارية نفسها." },
      ], { x: M + 0.3, y: by, w: XW - 1.3, h: 0.95, fontSize: 15.5, valign: "middle" });
    }
    s.addNotes(part === 0
      ? "الدرجات الثلاث الأولى لا تتضمن التزامًا دائمًا: (1) المؤسسة لا تبحث عن عملاء أجانب لكنها تبيع لمن يأتيها منهم. (2) تصريف فائض مؤقت دون نية للتصدير. (3) صفقات غير منتظمة دون تمثيل دائم.\nتصويب: ورد في الأصل «تتبع المؤسسة بعض منتجاتها»، والمقصود «تبيع»."
      : "(4) التزام دائم: طاقة إنتاجية ووسطاء دائمون، مع تعديل المنتج عند الحاجة. (5) منح التراخيص، ومثال كوكاكولا. (6) العولمة: العالم كله سوق واحدة.\n* تنبيه: ورد في الأصل «في هذه المرحلة تظهر فكرة الحدود الوطنية»، والسياق يدل على أن المقصود «تختفي/تتلاشى»، وقد صيغت كذلك؛ يُرجى التأكد من المرجع.");
  }

  // ======================= SECTION 04 =======================
  const S4 = "04 مبادئ التسويق الدولي";
  sectionSlide(S4, "04", "المحور الرابع", "مبادئ التسويق الدولي", "خمسة مبادئ رئيسية تطوّر في إطارها علم التسويق الدولي",
    "المحور الرابع: المبادئ الخمسة للتسويق الدولي. هذا هو قلب المحاضرة، وسنطبّقه لاحقًا على حالة البن اليمني.");

  // ---------------- Hub ----------------
  const principles = [
    ["LuGitMerge", "التخصص وتقسيم العمل"],
    ["LuScale", "توازن ميزان المدفوعات"],
    ["LuGrid2X2", "توازن المزيج التسويقي"],
    ["LuAward", "الميزة التنافسية للمنتج"],
    ["LuWallet", "القوة الشرائية في الدولة المستوردة"],
  ];
  s = content(S4, "مبادئ التسويق الدولي", "المبادئ الخمسة للتسويق الدولي");
  {
    tx(s, "نشأ علم التسويق الدولي حديثًا بوصفه أحد فروع المعرفة، استجابةً لتوجّه المؤسسات نحو دخول الأسواق الأجنبية، وتطوّر في إطار خمسة مبادئ رئيسية.",
      { x: 7.9, y: Y0 + 0.1, w: W - M - 7.9, h: 2.0, fontSize: 16, color: COL.ink2, lineSpacingMultiple: 1.25 });
    const hx = 4.6, hy = 4.25, R = 2.05, cd = 1.55, hd = 1.75;
    for (let i = 0; i < 5; i++) {
      const a = (-90 + i * 72) * Math.PI / 180;
      const px = hx + R * Math.cos(a), py = hy + R * Math.sin(a);
      s.addShape(pres.shapes.LINE, { x: Math.min(hx, px), y: Math.min(hy, py), w: Math.abs(px - hx) || 0.001, h: Math.abs(py - hy) || 0.001, flipH: (px < hx) !== (py < hy) ? true : false, line: { color: COL.gold, width: 2.5 } });
    }
    circle(s, hx - hd / 2, hy - hd / 2, hd, COL.ink, { line: { color: COL.white, width: 3 } });
    tx(s, "مبادئ التسويق الدولي", { x: hx - hd / 2 + 0.15, y: hy - hd / 2, w: hd - 0.3, h: hd, fontSize: 17, bold: true, color: COL.white, align: "center", valign: "middle" });
    for (let i = 0; i < 5; i++) {
      const a = (-90 + i * 72) * Math.PI / 180;
      const px = hx + R * Math.cos(a), py = hy + R * Math.sin(a);
      circle(s, px - cd / 2, py - cd / 2, cd, COL.goldTint, { line: { color: COL.white, width: 3 } });
      tx(s, String(i + 1), { x: px - 0.3, y: py - cd / 2 + 0.12, w: 0.6, h: 0.4, fontSize: 18, bold: true, color: COL.maroon, align: "center", rtlMode: false });
      tx(s, principles[i][1], { x: px - cd / 2 + 0.12, y: py - 0.25, w: cd - 0.24, h: 0.75, fontSize: 13, bold: true, align: "center", valign: "middle" });
    }
    // legend list (right)
    for (let i = 0; i < 5; i++) {
      const y = Y0 + 2.3 + i * 0.56;
      badge(s, i + 1, W - M - 0.42, y, 0.42, COL.ink, COL.gold, 14);
      tx(s, principles[i][1], { x: 7.9, y: y - 0.02, w: W - M - 7.9 - 0.6, h: 0.46, fontSize: 15, bold: true, valign: "middle" });
    }
  }
  s.addNotes("خمسة مبادئ: (1) التخصص وتقسيم العمل، (2) توازن ميزان المدفوعات، (3) توازن المزيج التسويقي، (4) الميزة التنافسية للمنتج، (5) القوة الشرائية في الدولة المستوردة. سنتناول كل مبدأ بالتفصيل.");

  // ---------------- P1a ----------------
  s = content(S4, "المبدأ 1: التخصص وتقسيم العمل", "كل دولة تُنتج ما تتميز فيه… وتبادل الباقي");
  {
    tx(s, "يقوم التبادل أساسًا على مبدأ التخصص الدولي؛ إذ تتخصص كل دولة في إنتاج سلعة أو مجموعة معينة من السلع وتبادلها مع غيرها من الدول. وترتبط ظاهرة التخصص ارتباطًا وثيقًا بظاهرة التجارة الدولية.",
      { x: X0, y: Y0 - 0.05, w: XW, h: 0.95, fontSize: 17, color: COL.ink2, lineSpacingMultiple: 1.2 });
    const fl = [["LuTarget", "التخصص الدولي"], ["LuTrendingUp", "زيادة الإنتاج"], ["LuPackage", "إنتاج يفوق الحاجات الاستهلاكية"], ["LuArrowLeftRight", "تبادل الفائض مع الدول الأخرى"]];
    const gap = 0.45, cw = (XW - 3 * gap) / 4, ch = 2.3, y = Y0 + 1.15;
    for (let i = 0; i < 4; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      box(s, x, y, cw, ch, i === 3 ? COL.ink : COL.mist);
      await iconDot(s, fl[i][0], x + cw / 2 - 0.4, y + 0.3, 0.8, i === 3 ? COL.gold : COL.ink, i === 3 ? HEX.ink : HEX.gold);
      tx(s, fl[i][1], { x: x + 0.2, y: y + 1.25, w: cw - 0.4, h: 0.85, fontSize: 17, bold: true, align: "center", valign: "middle", color: i === 3 ? COL.white : COL.ink });
      if (i < 3) arrowLeft(s, x - gap + 0.1, y + ch / 2 - 0.25, 0.25, 0.5, COL.gold);
    }
    const by = y + ch + 0.3;
    box(s, M, by, XW, 1.05, COL.goldTint);
    tx(s, [
      { text: "في المقابل: ", options: { bold: true, color: COL.maroon } },
      { text: "تترك الدولة إنتاج السلع التي لا تمتلك فيها ميزة تخصص أو تتفوق فيها دول أخرى، ويتم التبادل بين الدول على أساس تخصص كلٍّ منها." },
    ], { x: M + 0.35, y: by, w: XW - 0.7, h: 1.05, fontSize: 16.5, valign: "middle" });
  }
  s.addNotes("منطق التخصص: كل دولة تتخصص فيما تتميز فيه، فيزيد إنتاجها عن حاجتها الاستهلاكية، فتبادل الفائض مع غيرها، وتترك إنتاج ما تتفوق فيه دول أخرى.\nمثال للنقاش: ما السلع التي يمكن أن تتخصص فيها فلسطين تصديريًا؟ (زيت الزيتون، الحجر والرخام، التمور...).");

  // ---------------- P1b ----------------
  s = content(S4, "المبدأ 1: التخصص وتقسيم العمل", "من التخصص الوطني إلى الاتحاد الاقتصادي");
  {
    const rx = 6.9, rw = W - M - rx;
    tx(s, "لا يقتصر التخصص على دولة واحدة، بل قد يمتد إلى عدة دول فيما يُسمى «الاتحاد الاقتصادي»، وبموجبه:", { x: rx, y: Y0 - 0.05, w: rw, h: 0.8, fontSize: 16.5, color: COL.ink2 });
    const u = [
      ["LuLockOpen", "تُزال القيود على حركة السلع والخدمات وعناصر الإنتاج"],
      ["LuLink", "تتوحّد السياسات الاقتصادية بين الدول الأعضاء"],
      ["LuNetwork", "يتم التنسيق لوضع هيكل إنتاجي متكامل"],
      ["LuCoins", "يُحدَّد ما يُستورد على أسس اقتصادية: التكلفة الكلية للإنتاج مقارنةً بتكلفة الاستيراد"],
    ];
    for (let i = 0; i < 4; i++) {
      const y = Y0 + 0.85 + i * 1.05;
      box(s, rx, y, rw, 0.9, COL.mist);
      await iconDot(s, u[i][0], rx + rw - 0.8, y + 0.15, 0.6, COL.ink, HEX.gold);
      tx(s, u[i][1], { x: rx + 0.25, y, w: rw - 1.2, h: 0.9, fontSize: 15.5, bold: true, valign: "middle" });
    }
    // example card
    const ex = M, ew = rx - M - 0.4, ey = Y0 - 0.05, eh = 5.0;
    box(s, ex, ey, ew, eh, COL.ink);
    tx(s, "مثال من المصدر *", { x: ex + 0.35, y: ey + 0.25, w: ew - 0.7, h: 0.45, fontSize: 18, bold: true, color: COL.gold });
    const cs = ["اليابان", "كوريا الجنوبية", "ماليزيا", "سنغافورة", "تايوان", "هونغ كونغ"];
    const chw = (ew - 0.7 - 2 * 0.15) / 3;
    for (let i = 0; i < 6; i++) {
      const col = i % 3, row = Math.floor(i / 3);
      const x = ex + ew - 0.35 - (col + 1) * chw - col * 0.15, y = ey + 0.9 + row * 0.6;
      box(s, x, y, chw, 0.46, COL.ink2, { rectRadius: 0.23 });
      tx(s, cs[i], { x, y, w: chw, h: 0.46, fontSize: 14, bold: true, color: COL.white, align: "center", valign: "middle" });
    }
    tx(s, "ركّزت جهودها على إنتاج وتصدير:", { x: ex + 0.35, y: ey + 2.2, w: ew - 0.7, h: 0.4, fontSize: 15, color: COL.goldTint });
    const pr = [["LuShirt", "الغزل والنسيج"], ["LuPlug", "المعدات الكهربائية"], ["LuCpu", "الأجهزة الإلكترونية"]];
    const pw = (ew - 0.7 - 2 * 0.15) / 3;
    for (let i = 0; i < 3; i++) {
      const x = ex + ew - 0.35 - (i + 1) * pw - i * 0.15, y = ey + 2.7;
      await iconDot(s, pr[i][0], x + pw / 2 - 0.3, y, 0.6, COL.gold, HEX.ink);
      tx(s, pr[i][1], { x, y: y + 0.68, w: pw, h: 0.55, fontSize: 13.5, bold: true, color: COL.white, align: "center" });
    }
    tx(s, "النتيجة: أصبحت منتجاتها من أكثر المنتجات مبيعًا وأقواها منافسة في الأسواق العالمية.", { x: ex + 0.35, y: ey + 4.0, w: ew - 0.7, h: 0.8, fontSize: 15, bold: true, color: COL.white });
  }
  s.addNotes("يمتد التخصص إلى مجموعة دول عبر الاتحاد الاقتصادي: إزالة القيود، وتوحيد السياسات، وهيكل إنتاجي متكامل، واختيار الواردات على أساس مقارنة التكلفة الكلية للإنتاج بتكلفة الاستيراد.\n* تنبيه: يصف المصدر الدول الست بأنها «اتحاد اقتصادي»، لكنها لم تشكّل اتحادًا اقتصاديًا رسميًا؛ والأدق وصفها بتجربة اقتصادات شرق آسيا (النمور الآسيوية واليابان) التي تخصصت في التصنيع للتصدير. يُنصح بتوضيح ذلك للطلاب.");

  // ---------------- P2a ----------------
  s = content(S4, "المبدأ 2: توازن ميزان المدفوعات", "ميزان المدفوعات: سجل معاملات الدولة مع العالم");
  {
    box(s, M, Y0 - 0.05, XW, 0.95, COL.ink);
    tx(s, [
      { text: "ميزان المدفوعات: ", options: { bold: true, color: COL.gold } },
      { text: "إجمالي معاملات الدولة مع العالم الخارجي خلال فترة زمنية معينة.", options: { color: COL.white } },
    ], { x: M + 0.35, y: Y0 - 0.05, w: XW - 0.7, h: 0.95, fontSize: 19, valign: "middle" });
    tx(s, "ينقسم إلى ثلاثة أقسام:", { x: X0, y: Y0 + 1.1, w: XW, h: 0.4, fontSize: 16, bold: true, color: COL.maroon });
    const parts3 = [["LuArrowDownUp", "الحساب الجاري"], ["LuBuilding2", "حساب الصفقات الرأسمالية"], ["LuBanknote", "الحساب النقدي"]];
    const gap = 0.35, cw = (XW - 2 * gap) / 3, y = Y0 + 1.6;
    for (let i = 0; i < 3; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      box(s, x, y, cw, 1.15, COL.mist);
      await iconDot(s, parts3[i][0], x + cw - 0.95, y + 0.25, 0.65, COL.ink, HEX.gold);
      tx(s, parts3[i][1], { x: x + 0.3, y, w: cw - 1.4, h: 1.15, fontSize: 18, bold: true, valign: "middle" });
    }
    const y2 = y + 1.45, hw = (XW - 0.35) / 2;
    box(s, W - M - hw, y2, hw, 1.7, COL.goldTint);
    tx(s, [
      { text: "النتيجة: ", options: { bold: true, color: COL.maroon } },
      { text: "تسفر المعاملات مع العالم الخارجي إما عن عجز أو عن فائض، وفي الحالتين يتعين على الدولة تسوية قيمته مع الخارج." },
    ], { x: W - M - hw + 0.3, y: y2, w: hw - 0.6, h: 1.7, fontSize: 16, valign: "middle" });
    box(s, M, y2, hw, 1.7, COL.goldTint);
    tx(s, [
      { text: "دور التسويق الدولي: ", options: { bold: true, color: COL.teal } },
      { text: "يتيح للدولة الاستفادة من مزايا التصدير، فيساعد في الحصول على النقد الأجنبي اللازم لتمويل الاستيراد وسداد العجز." },
    ], { x: M + 0.3, y: y2, w: hw - 0.6, h: 1.7, fontSize: 16, valign: "middle" });
  }
  s.addNotes("ميزان المدفوعات هو سجل معاملات الدولة مع العالم خلال فترة معينة، وأقسامه: الحساب الجاري، وحساب الصفقات الرأسمالية، والحساب النقدي. النتيجة إما عجز أو فائض يجب تسويته. ودور التسويق الدولي هنا هو توفير النقد الأجنبي عبر التصدير.");

  // ---------------- P2b: balance scale ----------------
  s = content(S4, "المبدأ 2: توازن ميزان المدفوعات", "التوازن: ما يخرج من الدولة يقابله ما يدخل");
  {
    const cx = W / 2, beamY = 3.05;
    // stand
    s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: cx - 0.55, y: 5.35, w: 1.1, h: 0.75, fill: { color: COL.ink }, line: { type: "none" } });
    s.addShape(pres.shapes.RECTANGLE, { x: cx - 0.06, y: beamY, w: 0.12, h: 2.4, fill: { color: COL.ink }, line: { type: "none" } });
    s.addShape(pres.shapes.RECTANGLE, { x: cx - 4.3, y: beamY - 0.06, w: 8.6, h: 0.12, fill: { color: COL.ink }, line: { type: "none" } });
    circle(s, cx - 0.2, beamY - 0.2, 0.4, COL.gold);
    // pans (cards)
    const pw = 4.4, ph = 2.75, py = beamY + 0.35;
    // right pan: outflows
    box(s, W - M - pw, py, pw, ph, COL.mist);
    tx(s, "ما يخرج من الدولة", { x: W - M - pw + 0.3, y: py + 0.2, w: pw - 0.6, h: 0.5, fontSize: 19, bold: true, color: COL.maroon });
    tx(s, bullets(["قيم الواردات", "الفوائد والقروض", "مصروفات الشحن والتأمين"]), { x: W - M - pw + 0.3, y: py + 0.8, w: pw - 0.6, h: 1.8, fontSize: 17 });
    // left pan: inflows
    box(s, M, py, pw, ph, COL.mist);
    tx(s, "ما يدخل إلى الدولة", { x: M + 0.3, y: py + 0.2, w: pw - 0.6, h: 0.5, fontSize: 19, bold: true, color: COL.teal });
    tx(s, bullets(["إجمالي الصادرات خلال العام"]), { x: M + 0.3, y: py + 0.8, w: pw - 0.6, h: 1.8, fontSize: 17 });
    // strings
    for (const sx of [W - M - pw / 2, M + pw / 2]) s.addShape(pres.shapes.LINE, { x: sx, y: beamY, w: 0, h: 0.35, line: { color: COL.ink, width: 2 } });
    tx(s, "يُعدّ تحقيق هذا التوازن من أهم المبادئ الحاكمة لأنشطة التسويق الدولي، وأحد المعايير المهمة للحكم على مستوى فعاليته.",
      { x: X0, y: Y0 - 0.05, w: XW, h: 0.85, fontSize: 17, color: COL.ink2, align: "center" });
    tx(s, "يتيح التسويق الدولي للدولة كذلك الاستفادة من الاستثمار الأجنبي في تسوية الفائض أحيانًا. *",
      { x: X0, y: 6.45, w: XW, h: 0.35, fontSize: 12, color: COL.slate, align: "center" });
  }
  s.addNotes("المقصود بالتوازن: أن يتوازن إجمالي ما يخرج من الدولة (قيم الواردات والفوائد والقروض ومصروفات الشحن والتأمين) مع إجمالي ما يدخل إليها من الصادرات خلال العام. وهذا التوازن معيار للحكم على فعالية التسويق الدولي.\n* تنبيه: يذكر المصدر أن الاستثمار الأجنبي يساعد في «تسوية الفائض»، والمعتاد اقتصاديًا أن تدفقات الاستثمار الأجنبي تساعد في تمويل العجز؛ يُرجى مراجعة العبارة في المرجع. كذلك فإن إدراج «القروض» ضمن ما يخرج يُقصد به سداد القروض وأقساطها.");

  // ---------------- P3: marketing mix ----------------
  s = content(S4, "المبدأ 3: توازن المزيج التسويقي", "النجاح الدولي هو نجاح عناصر المزيج مجتمعة");
  {
    // 2x2 quadrant on left
    const qx = M, qy = Y0 + 0.05, qs = 2.35, g = 0.15;
    const q = [["LuBox", "المنتج"], ["LuTag", "السعر"], ["LuTruck", "التوزيع"], ["LuMegaphone", "الترويج"]];
    for (let i = 0; i < 4; i++) {
      const col = i % 2, row = Math.floor(i / 2);
      const x = qx + (1 - col) * (qs + g), y = qy + row * (qs + g);
      box(s, x, y, qs, qs, i % 3 === 0 ? COL.ink : COL.ink2, { rectRadius: 0.15 });
      await iconDot(s, q[i][0], x + qs / 2 - 0.4, y + (row === 0 ? 0.35 : 0.85), 0.8, COL.gold, HEX.ink);
      tx(s, q[i][1], { x, y: y + (row === 0 ? 1.25 : 1.75), w: qs, h: 0.45, fontSize: 20, bold: true, color: COL.white, align: "center" });
    }
    const cd = 1.35, ccx = qx + qs + g / 2, ccy = qy + qs + g / 2;
    circle(s, ccx - cd / 2, ccy - cd / 2, cd, COL.goldTint, { line: { color: COL.white, width: 4 } });
    tx(s, "توازن", { x: ccx - cd / 2, y: ccy - cd / 2, w: cd, h: cd, fontSize: 18, bold: true, color: COL.maroon, align: "center", valign: "middle" });
    // explanations (right)
    const rx = 6.1, rw = W - M - rx;
    const pts = [
      ["اهتمام متوازن بالعناصر الأربعة", "دون التركيز على أحدها على حساب الأخرى؛ فلا يكون المزيج متوازنًا إذا تركّز اهتمام الشركة على السعر مثلًا وأُهملت العناصر الثلاثة الأخرى."],
      ["ملاءمة قوى السوق الخارجية", "أن يناسب المزيج أذواق المستهلكين في الدولة الأجنبية وقدراتهم الشرائية، وأن يكون قادرًا على مواجهة المنافسين."],
      ["النجاح للمزيج ككل", "نجاح المنتج دوليًا يعني نجاح المزيج التسويقي ككل لا المنتج وحده؛ لذا يُصمَّم ويُنفَّذ بما يتناسب مع ثقافة المستهلك الأجنبي وقوة المنافسين."],
    ];
    for (let i = 0; i < 3; i++) {
      const y = Y0 + 0.05 + i * 1.62;
      badge(s, i + 1, W - M - 0.55, y + 0.05, 0.55, COL.maroon, COL.white, 18);
      tx(s, pts[i][0], { x: rx, y: y, w: rw - 0.8, h: 0.45, fontSize: 18, bold: true });
      tx(s, pts[i][1], { x: rx, y: y + 0.47, w: rw - 0.8, h: 1.05, fontSize: 14.5, color: COL.ink2 });
    }
  }
  s.addNotes("توازن المزيج التسويقي يعني الاهتمام بالعناصر الأربعة (المنتج، السعر، التوزيع، الترويج) دون التركيز على أحدها وإهمال البقية، مع ملاءمة المزيج لأذواق المستهلكين الأجانب وقدراتهم الشرائية والمنافسة. نجاح المنتج دوليًا هو نجاح المزيج كاملًا.\nسؤال للطلاب: ماذا يحدث لو خفّضت شركة سعرها كثيرًا في سوق أجنبي مع توزيع ضعيف وترويج لا يناسب ثقافة السوق؟");

  // ---------------- P4a: competitive advantage ----------------
  s = content(S4, "المبدأ 4: الميزة التنافسية للمنتج", "الميزة التنافسية: أبعد من مقارنة التكلفة");
  {
    box(s, M, Y0 - 0.05, XW, 1.4, COL.ink);
    tx(s, "يضيف هذا المبدأ بُعدًا جديدًا: لا تكتفي الدولة بإنتاج المنتجات التي تقل تكلفة إنتاجها محليًا عن تكلفة استيرادها، بل تختار المنتجات التي تحقق لها ميزة تنافسية في مواجهة المنتجات المنافسة في الأسواق الخارجية.",
      { x: M + 0.4, y: Y0 - 0.05, w: XW - 0.8, h: 1.4, fontSize: 18, color: COL.white, valign: "middle", lineSpacingMultiple: 1.2 });
    tx(s, "التنافسية على مستويين:", { x: X0, y: Y0 + 1.55, w: XW, h: 0.4, fontSize: 17, bold: true, color: COL.maroon });
    const gap = 0.4, cw = (XW - gap) / 2, y = Y0 + 2.1, ch = 2.55;
    const lv = [
      ["LuBuilding2", "الاقتصاد الجزئي (المؤسسة)", "قدرة المؤسسة على مواجهة المنافسة مع المؤسسات الأخرى داخل البلاد وخارجها، بالمحافظة على حصتها من السوق المحلي والدولي."],
      ["LuLandmark", "الاقتصاد الكلي (الدولة)", "قدرة الاقتصاد الوطني على تحقيق فائض تجاري بصفة مستمرة."],
    ];
    for (let i = 0; i < 2; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      box(s, x, y, cw, ch, COL.mist);
      await iconDot(s, lv[i][0], x + cw - 1.15, y + 0.35, 0.85, COL.ink, HEX.gold);
      tx(s, lv[i][1], { x: x + 0.35, y: y + 0.45, w: cw - 1.7, h: 0.6, fontSize: 20, bold: true, valign: "middle" });
      tx(s, lv[i][2], { x: x + 0.35, y: y + 1.35, w: cw - 0.7, h: 1.05, fontSize: 16, color: COL.ink2 });
    }
  }
  s.addNotes("الميزة التنافسية تتجاوز مجرد مقارنة تكلفة الإنتاج المحلي بتكلفة الاستيراد؛ فالدولة تختار المنتجات التي تنافس بها خارجيًا. وللتنافسية مستويان: جزئي (قدرة المؤسسة على الحفاظ على حصتها محليًا ودوليًا) وكلي (قدرة الاقتصاد الوطني على تحقيق فائض تجاري مستمر).");

  // ---------------- P4b: price vs non-price ----------------
  s = content(S4, "المبدأ 4: الميزة التنافسية للمنتج", "مصدران للتنافسية: السعر… وما وراء السعر");
  {
    const gap = 0.4, cw = (XW - gap) / 2, y = Y0 - 0.05, ch = 4.95;
    // right: price competition
    let x = W - M - cw;
    box(s, x, y, cw, ch, COL.mist);
    await iconDot(s, "LuPercent", x + cw - 1.0, y + 0.3, 0.7, COL.maroon, HEX.white);
    tx(s, "أ. المنافسة بالأسعار", { x: x + 0.35, y: y + 0.32, w: cw - 1.5, h: 0.5, fontSize: 19, bold: true });
    tx(s, "تأخذ في الاعتبار التطور المقارن للأسعار بين البلد وخارجه، وما يحددها من عوامل:", { x: x + 0.35, y: y + 1.1, w: cw - 0.7, h: 0.75, fontSize: 15, color: COL.slate });
    tx(s, bullets(["تكاليف الأجور للوحدة المنتجة", "التكاليف الجبائية (الضريبية) والاجتماعية", "تطور الإنتاج وسلوك المؤسسات", "تطور أسعار الصرف"], { paraSpaceAfter: 10 }),
      { x: x + 0.35, y: y + 1.95, w: cw - 0.7, h: 2.8, fontSize: 17 });
    // left: non-price
    x = M;
    box(s, x, y, cw, ch, COL.ink);
    await iconDot(s, "LuSparkles", x + cw - 1.0, y + 0.3, 0.7, COL.gold, HEX.ink);
    tx(s, "ب. المنافسة الهيكلية (غير السعرية)", { x: x + 0.35, y: y + 0.32, w: cw - 1.5, h: 0.5, fontSize: 19, bold: true, color: COL.white });
    tx(s, "وتعتمد على:", { x: x + 0.35, y: y + 1.1, w: cw - 0.7, h: 0.4, fontSize: 15, color: COL.goldTint });
    tx(s, bullets(["تخصص البلد", "الديناميكية التكنولوجية والتجارية للشركات المصدِّرة (الإبداع وتمييز المنتجات)", "الاهتمام بالنوعية (الجودة)", "خدمات ما بعد البيع", "نوعية تسيير (إدارة) الشركات", "كفاءة الموارد البشرية", "القدرة على التكيف مع البيئة التنافسية"], { paraSpaceAfter: 4 }),
      { x: x + 0.35, y: y + 1.55, w: cw - 0.7, h: 3.3, fontSize: 15.5, color: COL.white });
  }
  s.addNotes("ترتبط المنافسة بمجموعتين من العوامل: (أ) المنافسة بالأسعار: تكاليف الأجور للوحدة، والتكاليف الضريبية والاجتماعية، وتطور الإنتاج وسلوك المؤسسات، وأسعار الصرف. (ب) المنافسة الهيكلية غير السعرية: التخصص، والإبداع وتمييز المنتجات، والجودة، وخدمات ما بعد البيع، وجودة الإدارة، وكفاءة الموارد البشرية، والقدرة على التكيف.\nملاحظة لغوية: «الجبائية» و«تسيير» مصطلحان شائعان في المغرب العربي، ويقابلهما «الضريبية» و«إدارة».");

  // ---------------- P4c: Egypt example ----------------
  s = content(S4, "المبدأ 4: الميزة التنافسية للمنتج", "مثال: لماذا تستورد دولة ما يمكنها إنتاجه؟");
  {
    const cx = W / 2, cy = 3.85, d = 2.0;
    circle(s, cx - d / 2, cy - d / 2, d, COL.ink, { line: { color: COL.goldTint, width: 4 } });
    s.addImage({ data: await icon("LuMapPin", HEX.gold), x: cx - 0.25, y: cy - 0.75, w: 0.5, h: 0.5 });
    tx(s, "مصر", { x: cx - d / 2, y: cy - 0.2, w: d, h: 0.6, fontSize: 26, bold: true, color: COL.white, align: "center", valign: "middle" });
    // export (right side → outward arrow pointing right)
    s.addShape(pres.shapes.RIGHT_ARROW, { x: cx + d / 2 + 0.15, y: cy - 0.3, w: 1.2, h: 0.6, fill: { color: COL.teal }, line: { type: "none" } });
    const cw = 3.85;
    box(s, W - M - cw, Y0 + 0.4, cw, 3.4, COL.mist);
    await iconDot(s, "LuShirt", W - M - 1.0, Y0 + 0.65, 0.7, COL.teal, HEX.white);
    tx(s, "تُصدِّر", { x: W - M - cw + 0.3, y: Y0 + 0.7, w: cw - 1.4, h: 0.55, fontSize: 21, bold: true, color: COL.teal });
    tx(s, "المنسوجات والسلع الغذائية", { x: W - M - cw + 0.3, y: Y0 + 1.4, w: cw - 0.6, h: 0.8, fontSize: 18, bold: true });
    tx(s, "إذا امتلكت فيها ميزة تنافسية أكبر في الأسواق الخارجية: جودة أعلى أو أسعار أقل.", { x: W - M - cw + 0.3, y: Y0 + 2.3, w: cw - 0.6, h: 1.5, fontSize: 15.5, color: COL.ink2 });
    // import (left side → arrow pointing into center)
    s.addShape(pres.shapes.RIGHT_ARROW, { x: cx - d / 2 - 1.35, y: cy - 0.3, w: 1.2, h: 0.6, fill: { color: COL.maroon }, line: { type: "none" } });
    box(s, M, Y0 + 0.4, cw, 3.4, COL.mist);
    await iconDot(s, "LuWheat", M + cw - 1.0, Y0 + 0.65, 0.7, COL.maroon, HEX.white);
    tx(s, "تستورد", { x: M + 0.3, y: Y0 + 0.7, w: cw - 1.4, h: 0.55, fontSize: 21, bold: true, color: COL.maroon });
    tx(s, "القمح", { x: M + 0.3, y: Y0 + 1.4, w: cw - 0.6, h: 0.8, fontSize: 18, bold: true });
    tx(s, "رغم أنها قد تكون قادرة على إنتاجه بتكلفة أقل من استيراده، لتوجّه مواردها نحو ما تتميز فيه.", { x: M + 0.3, y: Y0 + 2.3, w: cw - 0.6, h: 1.5, fontSize: 15.5, color: COL.ink2 });
    box(s, M, 5.65, XW, 0.85, COL.goldTint);
    tx(s, [
      { text: "الدرس: ", options: { bold: true, color: COL.maroon } },
      { text: "الهدف هو التصدير وغزو الأسواق الخارجية، وليس مجرد سد احتياجات السوق المحلية." },
    ], { x: M + 0.35, y: 5.65, w: XW - 0.7, h: 0.85, fontSize: 17, valign: "middle", align: "center" });
  }
  s.addNotes("مثال افتراضي من المصدر: قد تكون مصر قادرة على إنتاج القمح بتكلفة أقل من استيراده، لكنها قد تفضّل توجيه مواردها إلى المنسوجات والسلع الغذائية إذا كانت ميزتها التنافسية فيها أكبر خارجيًا، فتستورد القمح وتصدّر المنسوجات. الهدف: التصدير وغزو الأسواق، لا مجرد الاكتفاء المحلي.\nملاحظة: المثال توضيحي بصيغة «قد»، ولا يصف بالضرورة السياسة الفعلية لمصر.");

  // ---------------- P5: purchasing power ----------------
  s = content(S4, "المبدأ 5: القوة الشرائية في الدولة المستوردة", "القوة الشرائية تحدد قرار الدخول وشكله");
  {
    const y = Y0 + 0.1, h = 4.6;
    // column 1 (right): source
    const c1w = 2.9;
    box(s, W - M - c1w, y, c1w, h, COL.ink);
    await iconDot(s, "LuWallet", W - M - c1w / 2 - 0.5, y + 0.6, 1.0, COL.gold, HEX.ink);
    tx(s, "القوة الشرائية للدولة المستوردة", { x: W - M - c1w + 0.25, y: y + 1.9, w: c1w - 0.5, h: 1.5, fontSize: 22, bold: true, color: COL.white, align: "center", valign: "middle" });
    tx(s, "يرتبط بها نجاح التسويق الدولي", { x: W - M - c1w + 0.25, y: y + 3.45, w: c1w - 0.5, h: 0.8, fontSize: 14, color: COL.goldTint, align: "center" });
    arrowLeft(s, W - M - c1w - 0.5, y + h / 2 - 0.3, 0.32, 0.6, COL.gold);
    // column 2: determines
    const c2x = 5.1, c2w = W - M - c1w - 0.65 - c2x;
    tx(s, "تُحدِّد:", { x: c2x, y, w: c2w, h: 0.45, fontSize: 17, bold: true, color: COL.maroon });
    const det = ["مدى جدوى دخول السوق الأجنبية على المدى الطويل", "قدرة المستورد على الدفع بالعملة المحلية", "سعر تحويل العملة المحلية إلى العملات الأجنبية"];
    for (let i = 0; i < 3; i++) {
      const yy = y + 0.6 + i * 1.35;
      box(s, c2x, yy, c2w, 1.15, COL.mist);
      tx(s, det[i], { x: c2x + 0.25, y: yy, w: c2w - 0.5, h: 1.15, fontSize: 16, bold: true, valign: "middle" });
    }
    arrowLeft(s, c2x - 0.5, y + h / 2 - 0.3, 0.32, 0.6, COL.gold);
    // column 3: decisions
    const c3x = M, c3w = c2x - 0.65 - M;
    tx(s, "وبناءً عليه يُحدَّد:", { x: c3x, y, w: c3w, h: 0.45, fontSize: 17, bold: true, color: COL.teal });
    const dec = ["حجم السوق", "جدوى دخوله"];
    for (let i = 0; i < 2; i++) {
      const yy = y + 0.6 + i * 0.75;
      box(s, c3x, yy, c3w, 0.6, COL.goldTint);
      tx(s, dec[i], { x: c3x + 0.2, y: yy, w: c3w - 0.4, h: 0.6, fontSize: 16, bold: true, valign: "middle" });
    }
    const yy = y + 2.1;
    box(s, c3x, yy, c3w, 2.5, COL.goldTint);
    tx(s, "شكل دخول الشركة إلى السوق:", { x: c3x + 0.2, y: yy + 0.15, w: c3w - 0.4, h: 0.45, fontSize: 16, bold: true });
    tx(s, bullets(["التصدير", "منح التراخيص لشركات وطنية", "المشاريع المشتركة مع شركات أخرى"], { paraSpaceAfter: 6 }), { x: c3x + 0.2, y: yy + 0.7, w: c3w - 0.4, h: 1.7, fontSize: 15.5 });
  }
  s.addNotes("المبدأ الخامس: نجاح التسويق الدولي مرتبط بالقوة الشرائية للدولة المستوردة، التي تحدد جدوى الدخول طويل المدى، وقدرة المستورد على الدفع، وسعر تحويل العملة. وبناءً على ذلك تحدد الشركة حجم السوق وجدوى دخوله وشكل الدخول: التصدير، أو منح التراخيص لشركات وطنية، أو المشاريع المشتركة.\nاربط ذلك بدرجات الالتزام التي ناقشناها في المحور الثالث.");

  // ======================= SECTION 05 =======================
  const S5 = "05 حالة عملية: البن اليمني";
  sectionSlide(S5, "05", "المحور الخامس: حالة عملية", "البن اليمني", "محصول صنع لليمن حضورًا عالميًا: كيف تتجسد فيه مبادئ التسويق الدولي؟",
    "ننتقل إلى الحالة العملية: البن اليمني. اطلب من الطلاب أثناء العرض أن يربطوا كل معلومة بأحد المبادئ الخمسة.");

  // ---------------- Coffee status/history ----------------
  s = content(S5, "حالة عملية: البن اليمني", "البن: المحصول الوطني الأول بحضور عالمي");
  {
    const rx = 7.3, rw = W - M - rx;
    const v = [
      ["LuSprout", "قيمة اقتصادية", "يكاد يكون هناك إجماع على أنه من أهم المحاصيل الوطنية، في موقع المحصول الوطني الأول."],
      ["LuHistory", "قيمة تاريخية ومعنوية", "مكانة استثنائية في ذاكرة اليمنيين، لما تتميز به شجرة البن وثمرتها من شهرة واسعة."],
    ];
    for (let i = 0; i < 2; i++) {
      const y = Y0 + i * 2.05;
      box(s, rx, y, rw, 1.85, COL.mist);
      await iconDot(s, v[i][0], rx + rw - 0.95, y + 0.3, 0.7, COL.coffee, HEX.white);
      tx(s, v[i][1], { x: rx + 0.3, y: y + 0.35, w: rw - 1.4, h: 0.5, fontSize: 19, bold: true });
      tx(s, v[i][2], { x: rx + 0.3, y: y + 0.9, w: rw - 0.6, h: 0.85, fontSize: 15, color: COL.ink2 });
    }
    // timeline (left)
    const lx = M, lw = rx - M - 0.45, ty = Y0;
    box(s, lx, ty, lw, 4.95, COL.ink);
    tx(s, "اليمن والبن عبر التاريخ", { x: lx + 0.35, y: ty + 0.25, w: lw - 0.7, h: 0.45, fontSize: 18, bold: true, color: COL.gold });
    const ev = [
      ["من أوائل القرن السادس الميلادي * حتى منتصف القرن التاسع عشر", "اليمن المصدر الأول للبن في العالم عبر ميناء المخا، الذي حمل البن اسمه إلى كل أنحاء العالم."],
      ["القرن التاسع عشر", "زراعة البن تجاريًا على نطاق واسع في جزر الهند الشرقية والبرازيل ← تراجع كبير في إنتاج اليمن، وتحوّل البن إلى محصول هامشي أمام القات."],
    ];
    for (let i = 0; i < 2; i++) {
      const y = ty + 0.95 + i * 1.95;
      circle(s, lx + lw - 0.6, y + 0.08, 0.28, i === 0 ? COL.gold : COL.maroon);
      if (i === 0) s.addShape(pres.shapes.LINE, { x: lx + lw - 0.46, y: y + 0.4, w: 0, h: 1.6, line: { color: COL.goldTint, width: 2, dashType: "dash" } });
      tx(s, ev[i][0], { x: lx + 0.35, y, w: lw - 1.15, h: 0.75, fontSize: 15, bold: true, color: COL.goldTint });
      tx(s, ev[i][1], { x: lx + 0.35, y: y + 0.8, w: lw - 1.15, h: 1.1, fontSize: 15, color: COL.white });
    }
  }
  s.addNotes("للبن مكانة اقتصادية وتاريخية ومعنوية في اليمن. تاريخيًا كان اليمن المصدر الأول للبن عبر ميناء المخا، الذي ارتبط اسمه بالبن عالميًا (Mocha). ثم أدى انتشار زراعته تجاريًا في جزر الهند الشرقية والبرازيل إلى تراجع إنتاج اليمن.\n* تنبيه مهم: يذكر المصدر «أوائل القرن السادس الميلادي»، بينما تشير المصادر التاريخية الشائعة إلى أن تجارة البن اليمني ازدهرت عبر المخا بين القرنين الخامس عشر والثامن عشر تقريبًا؛ وربما المقصود «القرن السادس عشر». يُرجى التحقق قبل العرض.");

  // ---------------- Decline causes ----------------
  s = content(S5, "حالة عملية: البن اليمني", "لماذا تراجعت زراعة البن في اليمن؟");
  {
    const gap = 0.35, cw = (XW - gap) / 2, ch = 1.6;
    const big = [
      ["LuGlobe", "منافسة خارجية", "إيجاد بدائل لليمن في زراعة البن على نطاق تجاري واسع في جزر الهند الشرقية والبرازيل."],
      ["LuSprout", "منافسة القات محليًا", "سهولة زراعته، وملاءمته المناخية، ومردوده الربحي السريع والكبير."],
    ];
    for (let i = 0; i < 2; i++) {
      const x = W - M - (i + 1) * cw - i * gap;
      box(s, x, Y0, cw, ch, COL.ink);
      await iconDot(s, big[i][0], x + cw - 1.0, Y0 + 0.3, 0.7, COL.gold, HEX.ink);
      tx(s, big[i][1], { x: x + 0.3, y: Y0 + 0.3, w: cw - 1.5, h: 0.45, fontSize: 19, bold: true, color: COL.gold });
      tx(s, big[i][2], { x: x + 0.3, y: Y0 + 0.8, w: cw - 1.5, h: 0.7, fontSize: 15, color: COL.white });
    }
    tx(s, "أسباب أخرى خلال العقود الماضية:", { x: X0, y: Y0 + 1.85, w: XW, h: 0.4, fontSize: 16, bold: true, color: COL.maroon });
    const sm = [
      ["LuDroplets", "ندرة المياه"], ["LuWrench", "تخلف أساليب الزراعة"], ["LuTreeDeciduous", "تقادم عمر الأشجار"], ["LuBug", "ضعف المكافحة الحيوية والكيميائية للآفات"],
      ["LuGrid2X2", "تفتت الملكية"], ["LuScissors", "غياب التقليم الدوري الحديث"], ["LuTruck", "تخلف أساليب التسويق والتصدير"],
    ];
    const n = 7, g2 = 0.18, w2 = (XW - (n - 1) * g2) / n, y2 = Y0 + 2.35, h2 = 2.0;
    for (let i = 0; i < n; i++) {
      const x = W - M - (i + 1) * w2 - i * g2;
      box(s, x, y2, w2, h2, i === 6 ? COL.goldTint : COL.mist);
      await iconDot(s, sm[i][0], x + w2 / 2 - 0.3, y2 + 0.2, 0.6, COL.coffee, HEX.white);
      tx(s, sm[i][1], { x: x + 0.06, y: y2 + 0.88, w: w2 - 0.12, h: 1.05, fontSize: 12.5, bold: true, align: "center" });
    }
    box(s, M, 6.42, XW, 0.5, COL.white, { line: { color: COL.coffee, width: 1.5 } });
    tx(s, "النتيجة: تراجعت الأهمية الاقتصادية للبن لدى معظم المزارعين، واتجهوا إلى زراعة بدائل أخرى أهمها القات.",
      { x: M + 0.3, y: 6.42, w: XW - 0.6, h: 0.5, fontSize: 14.5, bold: true, color: COL.coffee, align: "center", valign: "middle" });
  }
  s.addNotes("أسباب التراجع نوعان: منافسة خارجية (البرازيل وجزر الهند الشرقية) ومنافسة محلية من القات، إضافة إلى أسباب زراعية وإدارية: ندرة المياه، وتخلف أساليب الزراعة، وتقادم الأشجار، وضعف مكافحة الآفات، وتفتت الملكية، وغياب التقليم الحديث، وتخلف التسويق والتصدير.\nلاحظ أن السبب الأخير «تخلف أساليب التسويق والتصدير» هو صلب مادتنا. اسأل: أي هذه الأسباب يرتبط بمبدأ الميزة التنافسية؟");

  // ---------------- Quality & revival stats ----------------
  s = content(S5, "حالة عملية: البن اليمني", "جودة صمدت أمام التراجع… وبوادر انتعاش");
  {
    const rx = 7.55, rw = W - M - rx;
    box(s, rx, Y0, rw, 4.75, COL.ink);
    await iconDot(s, "LuCoffee", rx + rw - 1.25, Y0 + 0.4, 0.9, COL.gold, HEX.ink);
    tx(s, "جودة استثنائية", { x: rx + 0.4, y: Y0 + 0.55, w: rw - 1.8, h: 0.55, fontSize: 21, bold: true, color: COL.gold });
    tx(s, "احتفظ البن اليمني بموقعه كأفضل أنواع البن المنتج في العالم.", { x: rx + 0.4, y: Y0 + 1.55, w: rw - 0.8, h: 1.0, fontSize: 18, color: COL.white });
    tx(s, "وأطلقت شركات كثيرة اسم «موكا» (المخا) على البن الذي تسوّقه.", { x: rx + 0.4, y: Y0 + 2.65, w: rw - 0.8, h: 1.0, fontSize: 18, color: COL.white });
    tx(s, "علامة جغرافية تحوّلت إلى اسم تجاري عالمي", { x: rx + 0.4, y: Y0 + 3.85, w: rw - 0.8, h: 0.6, fontSize: 15, color: COL.goldTint });
    // stats
    const lx = M, lw = rx - M - 0.4;
    tx(s, "اهتمام حكومي في السنوات الأخيرة انعكس في زيادة المساحة والإنتاج:", { x: lx, y: Y0, w: lw, h: 0.75, fontSize: 16, bold: true, color: COL.ink2 });
    const st = [
      ["≈ 13", "ألف طن", "حجم إنتاج البن عام 2002م (تقريبًا)"],
      ["+6", "آلاف طن", "زيادة الإنتاج عن عام 1997م (تزيد على ذلك)"],
      ["+9", "آلاف هكتار", "زيادة المساحة عن عام 1997م (تزيد على ذلك)"],
    ];
    for (let i = 0; i < 3; i++) {
      const y = Y0 + 0.85 + i * 1.3;
      box(s, lx, y, lw, 1.15, COL.mist);
      tx(s, st[i][0], { x: lx + lw - 1.9, y, w: 1.65, h: 1.15, fontSize: 36, bold: true, color: COL.coffee, align: "center", valign: "middle", rtlMode: false });
      tx(s, st[i][1], { x: lx + lw - 3.25, y: y + 0.12, w: 1.3, h: 0.45, fontSize: 15, bold: true, color: COL.coffee });
      tx(s, st[i][2], { x: lx + 0.25, y: y + 0.55, w: lw - 2.2, h: 0.55, fontSize: 13, color: COL.ink2 });
    }
    tx(s, "المصدر: تقارير وزارة الزراعة والري اليمنية، وفق النص الأصلي للمحاضرة (بيانات عام 2002م).", { x: lx, y: 6.45, w: lw, h: 0.35, fontSize: 11, color: COL.slate });
  }
  s.addNotes("رغم التراجع احتفظ البن اليمني بسمعته كأفضل أنواع البن، وصار اسم «موكا» (المخا) علامة تستخدمها شركات عالمية. وتشير تقارير وزارة الزراعة والري إلى أن الإنتاج بلغ نحو 13 ألف طن عام 2002 بزيادة تزيد على 6 آلاف طن عن 1997، مع زيادة في المساحة تتجاوز 9 آلاف هكتار.\nتنبيه: هذه البيانات قديمة (2002) ولم يُذكر مرجعها التفصيلي؛ يُنصح بتحديثها من مصدر حديث (مثل قاعدة بيانات FAOSTAT) إن أمكن.");

  // ---------------- Varieties ----------------
  s = content(S5, "حالة عملية: البن اليمني", "«البن العربي»: اسم عالمي وأصناف متعددة");
  {
    box(s, M, Y0 - 0.05, XW, 1.1, COL.ink);
    tx(s, [
      { text: "يعرف العالم البن اليمني باسم ", options: { color: COL.white } },
      { text: "«البن العربي»", options: { color: COL.gold, bold: true } },
      { text: "، وهو أجود أنواع البن.", options: { color: COL.white } },
    ], { x: M + 0.4, y: Y0 - 0.05, w: XW - 0.8, h: 1.1, fontSize: 20, valign: "middle" });
    const gap = 0.4, cw = (XW - gap) / 2, y = Y0 + 1.35, ch = 3.4;
    const groups = [
      ["الأنواع الأكثر انتشارًا في البلاد", ["العديني", "الدوائري", "التفاحي", "البرعي"], COL.coffee, "LuCoffee"],
      ["أسماء تُنسب إلى مناطق زراعتها", ["الحمادي", "المطري", "الحيمي", "اليافعي", "البرعي", "الحرازي"], COL.teal, "LuMapPin"],
    ];
    for (let gi = 0; gi < 2; gi++) {
      const [ttl, names, colr, ic] = groups[gi];
      const x = W - M - (gi + 1) * cw - gi * gap;
      box(s, x, y, cw, ch, COL.mist);
      await iconDot(s, ic, x + cw - 0.95, y + 0.3, 0.65, colr, HEX.white);
      tx(s, ttl, { x: x + 0.3, y: y + 0.35, w: cw - 1.4, h: 0.55, fontSize: 19, bold: true });
      const per = 3, chw = (cw - 0.6 - (per - 1) * 0.2) / per;
      names.forEach((nm, j) => {
        const col = j % per, row = Math.floor(j / per);
        const cx = x + cw - 0.3 - (col + 1) * chw - col * 0.2, cy = y + 1.35 + row * 0.95;
        box(s, cx, cy, chw, 0.7, colr, { rectRadius: 0.35 });
        tx(s, nm, { x: cx, y: cy, w: chw, h: 0.7, fontSize: 17, bold: true, color: COL.white, align: "center", valign: "middle" });
      });
    }
  }
  s.addNotes("يعرف العالم البن اليمني باسم البن العربي. الأنواع الأكثر انتشارًا: العديني، والدوائري، والتفاحي، والبرعي. وهناك أسماء كثيرة تُنسب إلى مناطق الزراعة: الحمادي، والمطري، والحيمي، واليافعي، والبرعي، والحرازي.\nتنبيه: يذكر النص الأصلي «ثلاثة أنواع» ثم يعدد أربعة أسماء؛ يُرجى التحقق من المرجع. وللتوضيح: «أرابيكا» (Coffea arabica) اسم نوع نباتي يُزرع اليوم في بلدان كثيرة، لا في اليمن وحده.\nملاحظة: الشريحتان 25 و26 في العرض الأصلي كانتا متطابقتين، فدُمجتا في هذه الشريحة.");

  // ---------------- Discussion ----------------
  s = content(S5, "نقاش صفّي", "ناقش: المبادئ الخمسة في قصة البن اليمني");
  {
    const qs = [
      ["LuAward", "الميزة التنافسية", "ما مصادر الميزة التنافسية غير السعرية للبن اليمني؟ وكيف يمكن استثمارها؟"],
      ["LuGitMerge", "التخصص وتقسيم العمل", "كيف أثّر دخول البرازيل وجزر الهند الشرقية في مكانة اليمن كمصدر أول للبن؟"],
      ["LuGrid2X2", "توازن المزيج التسويقي", "كيف يمكن توظيف اسم «موكا/المخا» ضمن مزيج تسويقي متوازن؟"],
      ["LuScale", "ميزان المدفوعات", "كيف يمكن أن يسهم تصدير البن في توفير النقد الأجنبي لليمن؟"],
    ];
    const gx = 0.35, gy = 0.3, cw = (XW - gx) / 2, ch = 2.15;
    for (let i = 0; i < 4; i++) {
      const col = i % 2, row = Math.floor(i / 2);
      const x = W - M - (col + 1) * cw - col * gx, y = Y0 + 0.05 + row * (ch + gy);
      box(s, x, y, cw, ch, COL.white, { line: { color: COL.mist, width: 1.5 }, shadow: softShadow() });
      await iconDot(s, qs[i][0], x + cw - 1.05, y + 0.35, 0.75, COL.ink, HEX.gold);
      box(s, x + 0.3, y + 0.42, 2.9, 0.5, COL.goldTint, { rectRadius: 0.25 });
      tx(s, qs[i][1], { x: x + 0.3, y: y + 0.42, w: 2.9, h: 0.5, fontSize: 14, bold: true, color: COL.maroon, align: "center", valign: "middle" });
      tx(s, qs[i][2], { x: x + 0.3, y: y + 1.15, w: cw - 0.6, h: 0.85, fontSize: 17, bold: true });
    }
  }
  s.addNotes("نشاط صفّي (10 دقائق تقريبًا): قسّم الطلاب إلى أربع مجموعات، لكل مجموعة سؤال واحد، ثم تعرض كل مجموعة إجابتها في دقيقتين.\nإجابات مرشدة: (1) الجودة والسمعة التاريخية والاسم الجغرافي «موكا». (2) التخصص الدولي أتاح لدول أخرى إنتاجًا واسعًا بتكلفة أقل فتراجعت حصة اليمن. (3) المنتج عالي الجودة يحتاج تسعيرًا وتوزيعًا وترويجًا يعكس تميّزه. (4) الصادرات مصدر للعملة الصعبة لتمويل الواردات.");

  // ======================= CLOSING =======================
  pres.addSection({ title: "الختام" });
  s = content("الختام", "خلاصة المحاضرة", "ستّ أفكار يجب أن تبقى معك");
  {
    const tk = [
      "التسويق الدولي هو المفهوم نفسه للتسويق المحلي، لكن بدائرة أوسع تتجاوز الحدود الوطنية.",
      "يتميز بخاصيتين: مواجهة مخاطر لا يمكن التحكم بها، وضرورة التكيف مع ظروف كل سوق.",
      "أهميته مزدوجة: للدولة (عملة صعبة، تنمية، استثمار، فرص عمل) وللمؤسسة (نمو، سمعة، وفورات حجم).",
      "تطور عبر ست مراحل: من التبادل التجاري في الخمسينيات إلى التجارة الإلكترونية.",
      "تتدرج المؤسسات في التزامها: من تلبية طلبات عَرَضية إلى النظر إلى العالم كسوق واحدة.",
      "تحكمه خمسة مبادئ: التخصص، وتوازن ميزان المدفوعات، وتوازن المزيج، والميزة التنافسية، والقوة الشرائية.",
    ];
    const gx = 0.35, gy = 0.25, cw = (XW - gx) / 2, ch = 1.45;
    for (let i = 0; i < 6; i++) {
      const col = Math.floor(i / 3), row = i % 3;
      const x = W - M - (col + 1) * cw - col * gx, y = Y0 + 0.05 + row * (ch + gy);
      box(s, x, y, cw, ch, row % 2 === 0 ? COL.mist : COL.white, row % 2 === 0 ? {} : { line: { color: COL.mist, width: 1.5 } });
      badge(s, i + 1, x + cw - 0.9, y + ch / 2 - 0.32, 0.64, COL.ink, COL.gold, 20);
      tx(s, tk[i], { x: x + 0.3, y, w: cw - 1.35, h: ch, fontSize: 16, valign: "middle" });
    }
  }
  s.addNotes("لخّص المحاضرة في ست أفكار، واطلب من الطلاب العودة إلى أهداف المحاضرة في بدايتها للتحقق من تحقيقها.\nمهمة مقترحة: اختر منتجًا محليًا وحدّد أي المبادئ الخمسة يدعم فرص تصديره، وأيها يمثل عائقًا.");

  // closing dark
  s = pres.addSlide({ masterName: "DARK", sectionTitle: "الختام" });
  tx(s, "شكرًا لحسن الإصغاء", { x: 4.6, y: 2.45, w: W - M - 4.6, h: 1.2, fontSize: 52, bold: true, color: COL.white, valign: "middle" });
  tx(s, "أسئلة ونقاش", { x: 4.6, y: 3.65, w: W - M - 4.6, h: 0.6, fontSize: 26, color: COL.gold });
  tx(s, "أ. مهند جمعة القانوع  ·  التسويق الدولي الإلكتروني  ·  المحاضرة (14)", { x: 4.6, y: 5.6, w: W - M - 4.6, h: 0.45, fontSize: 15, color: COL.goldTint });
  tx(s, "كلية العلوم الإدارية والمالية — قسم التجارة الإلكترونية والتسويق الرقمي", { x: 4.6, y: 6.05, w: W - M - 4.6, h: 0.45, fontSize: 14, color: COL.goldTint });
  s.addNotes("افتح المجال للأسئلة. ذكّر الطلاب بمراجعة الفصل السابع والتحضير لمناقشة المهمة المقترحة في المحاضرة القادمة.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
}

build().catch((e) => { console.error(e); process.exit(1); });
