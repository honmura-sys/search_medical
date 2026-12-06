// おきとう歯科クリニック様 手土産（1回目の訪問用）
// トーン＆マナーは鉄道広告の提案書テンプレート（Axis様 追加のご提案）に合わせる
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const HERE = __dirname;
const OUT = path.join(HERE, "..", "36_おきとう歯科クリニック_手土産.pptx");
const LOGO = path.join(HERE, "logo.png");
const QR = path.join(HERE, "qr.png");
const IMG = (f) => path.join(HERE, "img", f);
// 画像（スクリーンショット）。高さ h に合わせて幅を決め、細い枠と出典を付ける
const SIZES = { "site_okito_top.png": [2560, 1560], "site_okito_building.png": [1020, 763], "meta_okito.png": [976, 1162], "meta_sakura.png": [976, 860], "meta_minamiaoyama.png": [972, 814] };
function shot(slide, file, x, y, h, caption, alt) {
  const [pw, ph] = SIZES[file];
  const w = h * pw / ph;
  slide.addImage({ path: IMG(file), x, y, w, h, altText: alt });
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { type: "none" }, line: { color: HEX.rule, width: 0.75 }, objectName: "shot-frame" });
  if (caption) slide.addText(caption, { x, y: y + h + 0.08, w: Math.max(w, 2.6), h: 0.25, fontSize: 9, color: C.accent3, margin: 0, isTextBox: true, objectName: "shot-caption" });
  return w;
}

const THEME = {
  name: "Tetsudo Proposal",
  headFontFace: "Noto Sans JP",
  bodyFontFace: "Noto Sans JP",
  colors: {
    dk1: "161616", lt1: "FFFFFF", dk2: "555555", lt2: "F4F6FA",
    accent1: "003F98", accent2: "9CBCEE", accent3: "8E8E8E", accent4: "D4D4D4",
    accent5: "5B7DB8", accent6: "1F3864", hlink: "003F98", folHlink: "5B7DB8",
  },
};
const HEX = { blue: "003F98", mark: "9CBCEE", gray: "8E8E8E", rule: "D4D4D4", ink: "161616", sub: "555555" };

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "おきとう歯科クリニック様 広告の見え方";
pres.author = "株式会社鉄道広告";
const C = pres.SchemeColor;

// ---- layouts ----
pres.defineSlideMaster({
  title: "COVER",
  background: { color: "FFFFFF" },
  objects: [
    { image: { x: 0.7, y: 0.6, w: 1.44, h: 0.36, path: LOGO, altText: "株式会社鉄道広告" } },
    { text: { text: "REPORT FOR OKITO DENTAL CLINIC", options: { x: 8.63, y: 0.68, w: 4.0, h: 0.25, fontSize: 8, color: C.accent3, align: "right", charSpacing: 3, margin: 0 } } },
    { line: { x: 0.7, y: 5.75, w: 11.93, h: 0, line: { color: C.accent4, width: 0.75 } } },
  ],
  slideNumber: undefined,
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: "FFFFFF" },
  margin: [0.5, 0.7, 0.9, 0.7],
  objects: [
    { line: { x: 0.7, y: 0.66, w: 0.28, h: 0, line: { color: C.accent1, width: 1 } } },
    { placeholder: { options: { name: "eyebrow", type: "body", x: 1.08, y: 0.53, w: 7, h: 0.27, fontSize: 10, bold: true, color: C.text1, margin: 0 }, text: "" } },
    { line: { x: 0.7, y: 6.85, w: 11.93, h: 0, line: { color: C.accent4, width: 0.75 } } },
    { image: { x: 0.7, y: 6.98, w: 0.96, h: 0.24, path: LOGO, altText: "株式会社鉄道広告" } },
    { text: { text: "REPORT", options: { x: 9.63, y: 7.0, w: 2.6, h: 0.22, fontSize: 8, color: C.accent3, align: "right", charSpacing: 3, margin: 0 } } },
  ],
  slideNumber: { x: 12.28, y: 7.0, w: 0.35, h: 0.22, fontSize: 8, bold: true, color: C.accent1, align: "right", margin: 0 },
});

// ---- helpers ----
const JW = 28 / 72; // 28pt 全角1文字の幅（インチ）
function charW(s, pt) {
  let w = 0;
  for (const ch of s) w += /[ -~]/.test(ch) ? 0.55 : 1.0;
  return w * pt / 72;
}
// 見出し（28pt）。marks: [[行番号, 開始文字, 終了文字]] に水色のマーカーを敷く
function title(slide, lines, marks = []) {
  const y0 = 0.95, lh = 0.51;
  for (const [li, a, b] of marks) {
    const line = lines[li];
    const x = 0.7 + charW(line.slice(0, a), 28);
    const w = charW(line.slice(a, b), 28);
    slide.addShape(pres.shapes.RECTANGLE, { x, y: y0 + li * lh + 0.32, w, h: 0.16, fill: { color: C.accent2 }, line: { type: "none" }, objectName: "title-marker" });
  }
  lines.forEach((t, i) => slide.addText(t, { x: 0.7, y: y0 + i * lh, w: 11.93, h: lh, fontSize: 28, bold: true, color: C.text1, margin: 0, valign: "middle", isTextBox: true, objectName: "title-" + i }));
}
function lead(slide, text, y) {
  slide.addText(text, { x: 0.7, y, w: 11.93, h: 0.4, fontSize: 13, color: C.text2, margin: 0, isTextBox: true, objectName: "lead" });
}
function note(slide, text, y = 6.35) {
  slide.addText(text, { x: 0.7, y, w: 11.93, h: 0.4, fontSize: 10, color: C.accent3, margin: 0, valign: "top", isTextBox: true, objectName: "note" });
}

// ---- 1 表紙（相手の状況を一言で） ----
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addText("OBSERVATION REPORT", { x: 0.7, y: 1.45, w: 6, h: 0.25, fontSize: 9, bold: true, color: C.accent1, charSpacing: 3, margin: 0, isTextBox: true });
  const L = ["315症例の実績を、", "もっと前に出せる", "余地があります"];
  s.addShape(pres.shapes.RECTANGLE, { x: 0.7, y: 2.54 + 0.43, w: charW("もっと前に出せる", 38), h: 0.22, fill: { color: C.accent2 }, line: { type: "none" }, objectName: "cover-marker" });
  L.forEach((t, i) => s.addText(t, { x: 0.7, y: 1.85 + i * 0.69, w: 7.4, h: 0.69, fontSize: 38, bold: true, color: C.text1, margin: 0, valign: "middle", isTextBox: true }));
  s.addShape(pres.shapes.LINE, { x: 0.7, y: 4.45, w: 0.4, h: 0, line: { color: C.accent1, width: 1.5 } });
  s.addText([
    { text: "おきとう歯科クリニック様のGoogle広告・Instagram広告と、", options: { breakLine: true } },
    { text: "福山でマウスピース矯正を打ち出す4院の広告を比べました。" },
  ], { x: 0.7, y: 4.7, w: 7.4, h: 0.7, fontSize: 13, color: C.text2, margin: 0, valign: "top", isTextBox: true });
  shot(s, "site_okito_building.png", 8.35, 1.45, 3.2, "医院サイトより", "おきとう歯科クリニックの外観");
  s.addText("おきとう歯科クリニック様　2026年12月", { x: 0.7, y: 5.95, w: 8, h: 0.25, fontSize: 10, color: C.text1, margin: 0, isTextBox: true });
}

// ---- 2 おきとう歯科の広告 ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("おきとう歯科の広告", { placeholder: "eyebrow" });
  title(s, ["Google広告は12本、1年継続。", "「探している人」への備えは、もう厚い"], [[1, 0, 8]]);
  lead(s, "一方で、広告からどれだけ相談が生まれたかを、サイト側で数える仕組みは見当たりません。", 2.2);

  const rows = [
    ["いつから", "2025年12月〜現在（約1年）", "2026年10月14日〜"],
    ["本数と形", "12本（検索・Googleマップ・画像・動画）", "1本（画像）"],
    ["誰に", "「インビザライン 福山」で探している人", "「目立つのは嫌」と感じ、まだ探していない人"],
    ["押した先", "医院サイトのインビザラインのページ", "Instagramの中の案内ページ"],
    ["成果の計測", "サイトに広告の計測コードは見当たらず", "Instagram内で完結し、サイトに来たか追えない"],
  ];
  const colX = [0.7, 2.9, 7.9], colW = [2.0, 4.8, 4.73];
  const top = 2.85;
  [["Google（探している人へ）", 1], ["Instagram（まだ探していない人へ）", 2]].forEach(([t, i]) => {
    s.addShape(pres.shapes.LINE, { x: colX[i], y: top, w: colW[i], h: 0, line: { color: C.accent1, width: 1.25 } });
    s.addText(t, { x: colX[i], y: top + 0.1, w: colW[i], h: 0.4, fontSize: 15, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  });
  const rh = 0.56;
  rows.forEach((r, k) => {
    const y = top + 0.6 + k * rh;
    const last = k === rows.length - 1;
    s.addShape(pres.shapes.LINE, { x: 0.7, y, w: 11.93, h: 0, line: { color: C.accent4, width: 0.75 } });
    if (last) s.addShape(pres.shapes.RECTANGLE, { x: 0.7, y: y + 0.01, w: 11.93, h: rh - 0.02, fill: { color: "EEF3FB" }, line: { type: "none" }, objectName: "highlight-row" });
    s.addText(r[0], { x: colX[0] + 0.05, y: y + 0.1, w: colW[0], h: rh - 0.15, fontSize: 11, color: last ? C.accent1 : C.accent3, bold: last, margin: 0, valign: "top", isTextBox: true });
    s.addText(r[1], { x: colX[1], y: y + 0.1, w: colW[1] - 0.15, h: rh - 0.15, fontSize: 13, color: C.text1, bold: last, margin: 0, valign: "top", isTextBox: true });
    s.addText(r[2], { x: colX[2], y: y + 0.1, w: colW[2], h: rh - 0.15, fontSize: 13, color: C.text1, bold: last, margin: 0, valign: "top", isTextBox: true });
  });
  note(s, "※ Google広告の透明性センター、Meta広告ライブラリ、医院サイト（okitodental.com）を2026年12月4〜6日に確認。計測コードは、ページを開いたときに読み込まれるものを見ています。", 6.35);
}


// ---- 2b 広告とサイトの実物 ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("広告とサイトの実物", { placeholder: "eyebrow" });
  title(s, ["Google・Instagram・サイトは、", "「315症例」で言葉がそろっている"], [[1, 0, 7]]);
  lead(s, "ただ、Instagramの広告は押してもサイトに来ない作りです。ここから先は数えられません。", 2.2);
  const top = 2.8, h = 3.2;
  // Google 検索広告（透明性センターのプレビューから書き起こし）
  const gx = 0.7, gw = 3.3;
  s.addShape(pres.shapes.RECTANGLE, { x: gx, y: top, w: gw, h, fill: { color: "FFFFFF" }, line: { color: HEX.rule, width: 0.75 }, objectName: "google-ad-box" });
  s.addText([
    { text: "スポンサー　okitodental.com", options: { fontSize: 9, color: HEX.sub, breakLine: true } },
    { text: "おきとう歯科クリニック - 福山インビザライン専門相談", options: { fontSize: 13, bold: true, color: "1A0DAB", breakLine: true } },
    { text: "2021年〜2026年（2026年9月22日時点）315症例・完了率98.4%（中断5名）", options: { fontSize: 10, color: HEX.ink, breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "Googleマップの広告", options: { fontSize: 9, color: HEX.sub, breakLine: true } },
    { text: "調整料込55万円～・完了率98.4%", options: { fontSize: 12, bold: true, color: HEX.ink, breakLine: true } },
    { text: "インビザラインのご相談は、おきとう歯科クリニックへ。目立たない矯正の話からお伺いします。", options: { fontSize: 10, color: HEX.ink } },
  ], { x: gx + 0.2, y: top + 0.2, w: gw - 0.4, h: h - 0.4, valign: "top", margin: 0, paraSpaceAfter: 4, isTextBox: true, objectName: "google-ad-text" });
  s.addText("Google広告（透明性センターの表示から書き起こし）", { x: gx, y: top + h + 0.08, w: gw + 0.3, h: 0.25, fontSize: 9, color: C.accent3, margin: 0, isTextBox: true });
  const mw = shot(s, "meta_okito.png", gx + gw + 0.3, top, h, "Instagram広告（Meta広告ライブラリ）", "おきとう歯科クリニックのInstagram広告");
  const sx = gx + gw + 0.3 + mw + 0.3;
  const sw = 12.63 - sx;
  shot(s, "site_okito_top.png", sx, top, sw * 1560 / 2560, "医院サイト インビザラインのページ", "おきとう歯科クリニックのサイト");
  note(s, "※ 2026年12月6日に各サービスの公開ページで確認。", 6.5);
}

// ---- 3 福山のマウスピース矯正の広告 ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("福山のマウスピース矯正の広告", { placeholder: "eyebrow" });
  title(s, ["Instagramの矯正広告、", "この2か月で3院が出稿を始めた"], [[1, 0, 9]]);
  lead(s, "検索はさくら歯科と2強。12月2日には、大手チェーンがInstagramに加わりました。", 2.2);

  const hdr = ["医院", "Google広告", "Instagram・Facebook", "押した先", "サイトでの計測"];
  const data = [
    ["おきとう歯科クリニック（神辺町）", "12本", "画像（10月14日〜）", "Instagram内の案内ページ", "見当たらず"],
    ["さくら歯科クリニック（府中市）", "26本", "動画（11月17日〜）", "医院サイト → Web予約", "Google・Metaとも"],
    ["南青山マウスピース矯正歯科 福山院", "なし", "動画（12月2日〜）", "医院サイト → Web予約・LINE", "Meta・アクセス解析"],
    ["すずき歯科クリニック（春日町）", "5本", "画像・動画", "Instagramのプロフィール", "確認できず"],
    ["越智歯科昭和町医院", "3本", "動画（5月〜）", "医院サイト → Web予約", "アクセス解析のみ"],
  ];
  const head = hdr.map((t) => ({ text: t, options: { bold: true, color: C.accent1, fontSize: 11, border: [{ type: "none" }, { type: "none" }, { pt: 1.25, color: HEX.blue }, { type: "none" }] } }));
  const body = data.map((r, i) => r.map((t, j) => ({
    text: t,
    options: {
      fontSize: 12, color: C.text1, bold: i === 0 && j === 0,
      fill: i === 0 ? { color: "EEF3FB" } : undefined,
      border: [{ type: "none" }, { type: "none" }, { pt: 0.75, color: HEX.rule }, { type: "none" }],
    },
  })));
  s.addTable([head, ...body], { x: 0.7, y: 2.85, w: 11.93, colW: [3.25, 1.2, 2.35, 3.0, 2.13], rowH: 0.48, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "competitor-table" });
  note(s, "※ 2026年12月4日時点。本数は各サービスの公開ページで見つかった広告の数、開始日は見つかった広告の開始日です。「確認できず」は、広告の行き先がサイト外のため調べられなかったものです。", 6.2);
}


// ---- 3b 3院のInstagram広告を並べる ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("福山の矯正のInstagram広告", { placeholder: "eyebrow" });
  title(s, ["3院とも「目立たない矯正」を、", "似た言葉で呼びかけている"], [[1, 0, 5]]);
  lead(s, "違いが出ているのは、症例数（おきとう）、月々の金額（さくら）、女性の医師（南青山）の3点です。", 2.2);
  const top = 2.8, h = 3.2;
  let x = 0.7;
  [["meta_okito.png", "おきとう歯科（10月14日〜）"], ["meta_sakura.png", "さくら歯科（11月17日〜）"], ["meta_minamiaoyama.png", "南青山マウスピース矯正歯科 福山院（12月2日〜）"]].forEach(([f, cap]) => {
    x += shot(s, f, x, top, h, cap, cap + "のInstagram広告") + 0.4;
  });
  note(s, "※ Meta広告ライブラリで2026年12月6日に確認。動画の広告は、ライブラリ上で再生されない部分を省いています。", 6.5);
}

// ---- 4 全国の歯科のMeta広告 ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("全国の歯科のMeta広告 79件", { placeholder: "eyebrow" });
  title(s, ["半年以上続く広告は「通いやすさ」を語り、", "「無料」をほとんど語らない"], [[0, 9, 16]]);
  lead(s, "反応のない広告は止められます。長く残っている言葉ほど、患者に効いている可能性が高いと言えます。", 2.2);

  const cats = ["通いやすさ（駅・土日・駐車場）", "料金を出している", "症例数・実績", "医師の資格（認定医など）", "痛み・不安への配慮", "無料相談", "キャンペーン・期間限定"];
  s.addChart(pres.charts.BAR, [
    { name: "半年以上続いている広告（42件）", labels: cats, values: [36, 17, 17, 14, 12, 2, 2] },
    { name: "始まって2か月未満の広告（14件）", labels: cats, values: [14, 21, 7, 0, 0, 29, 29] },
  ], {
    x: 0.6, y: 2.75, w: 8.0, h: 3.5, barDir: "bar", barGrouping: "clustered", barGapWidthPct: 60,
    catAxisOrientation: "maxMin", valAxisHidden: true, valAxisMaxVal: 40, valAxisMinVal: 0,
    chartColors: [HEX.blue, HEX.mark],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0"%"', dataLabelFontSize: 10, dataLabelColor: HEX.ink, dataLabelFontFace: "+mn-lt",
    catAxisLabelFontSize: 11, catAxisLabelColor: HEX.ink, catAxisLabelFontFace: "+mn-lt", catAxisLineShow: false,
    valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showLegend: true, legendPos: "t", legendFontSize: 10, legendColor: HEX.sub, legendFontFace: "+mn-lt",
    showTitle: false, objectName: "trend-chart",
  });
  const stats = [
    ["36%", "半年以上続く広告のうち、「通いやすさ」を伝えている割合"],
    ["2%", "同じく、「無料相談」を打ち出している割合"],
    ["4院中3院", "福山でマウスピース矯正の広告を出す医院のうち、「無料相談」を打ち出している数"],
  ];
  stats.forEach(([n, b], i) => {
    const y = 2.85 + i * 1.12;
    s.addShape(pres.shapes.LINE, { x: 9.0, y, w: 3.63, h: 0, line: { color: C.accent1, width: 1 } });
    s.addText(n, { x: 9.0, y: y + 0.06, w: 3.63, h: 0.5, fontSize: 26, bold: true, color: C.accent1, margin: 0, isTextBox: true });
    s.addText(b, { x: 9.0, y: y + 0.56, w: 3.63, h: 0.5, fontSize: 11, color: C.text2, margin: 0, valign: "top", isTextBox: true });
  });
  note(s, "※ 2026年に配信中だった全国の医療系Meta広告448件のうち歯科79件を、広告文の言葉で分類。件数が少ないため傾向の目安です。福山の4院は、南青山・おきとう・さくら・すずきの各歯科。", 6.35);
}

// ---- 5 次回お聞きしたいこと ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("次回お聞きしたいこと", { placeholder: "eyebrow" });
  title(s, ["数字の答え合わせを、させてください"], [[0, 3, 8]]);
  const cols = [
    ["01", "相談の数", ["広告を始めて、相談は増えたか", "GoogleとInstagram、どちら経由が多いか"]],
    ["02", "来院の理由", ["どこから、何をきっかけに来たか", "他院と比べてから来た人はいるか"]],
    ["03", "選ばれる理由", ["315症例のほかに、伝えたい強みは", "いまの広告で引っかかっている点は"]],
  ];
  cols.forEach(([n, h, qs], i) => {
    const x = 0.7 + i * 4.08;
    s.addShape(pres.shapes.LINE, { x, y: 1.85, w: 3.78, h: 0, line: { color: C.accent3, width: 1 } });
    s.addText(n, { x, y: 2.0, w: 1, h: 0.45, fontSize: 24, bold: true, color: C.accent1, margin: 0, isTextBox: true });
    s.addText(h, { x, y: 2.55, w: 3.78, h: 0.35, fontSize: 15, bold: true, color: C.text1, margin: 0, isTextBox: true });
    s.addText(qs.map((q, k) => ({ text: q, options: { bullet: true, breakLine: k < qs.length - 1 } })), { x, y: 2.98, w: 3.78, h: 0.95, fontSize: 12, color: C.text2, margin: 0, valign: "top", paraSpaceAfter: 4, isTextBox: true });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.7, y: 4.35, w: 11.93, h: 1.95, fill: { color: "FFFFFF" }, line: { color: C.text1, width: 1 }, objectName: "contact-box" });
  s.addImage({ path: LOGO, x: 1.05, y: 5.1, w: 1.44, h: 0.36, altText: "株式会社鉄道広告" });
  s.addText([
    { text: "〒722-0051 広島県尾道市東尾道10番地12", options: { fontSize: 11, breakLine: true } },
    { text: "TEL 0848-20-2202（平日 8:45〜17:15）", options: { fontSize: 14, bold: true, breakLine: true } },
    { text: "MAIL info@tetsudo-ad.co.jp", options: { fontSize: 11, breakLine: true } },
    { text: "お問い合わせフォーム：tetsudo-ad.co.jp/contact/", options: { fontSize: 11 } },
  ], { x: 5.2, y: 4.55, w: 5.5, h: 1.5, color: C.text1, align: "right", valign: "middle", margin: 0, paraSpaceAfter: 3, isTextBox: true });
  s.addImage({ path: QR, x: 11.0, y: 4.6, w: 1.2, h: 1.21, altText: "お問い合わせフォームのQRコード" });
  s.addText("フォームをひらく", { x: 10.9, y: 5.85, w: 1.4, h: 0.22, fontSize: 8, color: C.accent3, align: "center", margin: 0, isTextBox: true });
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
