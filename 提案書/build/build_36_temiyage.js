// おきとう歯科クリニック様 手土産（1回目の訪問用）
// トーン＆マナーは鉄道広告の提案書テンプレート（Axis様 追加のご提案）に合わせる
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const HERE = __dirname;
const OUT = path.join(HERE, "..", "36_おきとう歯科クリニック_手土産.pptx");
const LOGO = path.join(HERE, "logo.png");
const QR = path.join(HERE, "qr.png");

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

// ---- 1 表紙 ----
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addText("OBSERVATION REPORT", { x: 0.7, y: 1.45, w: 6, h: 0.25, fontSize: 9, bold: true, color: C.accent1, charSpacing: 3, margin: 0, isTextBox: true });
  const L = ["先生の医院と、", "福山の矯正の広告を", "外から見てみました"];
  // マーカー：2行目「福山の矯正の広告」
  s.addShape(pres.shapes.RECTANGLE, { x: 0.7, y: 2.54 + 0.43, w: charW("福山の矯正の広告", 38), h: 0.22, fill: { color: C.accent2 }, line: { type: "none" }, objectName: "cover-marker" });
  L.forEach((t, i) => s.addText(t, { x: 0.7, y: 1.85 + i * 0.69, w: 10, h: 0.69, fontSize: 38, bold: true, color: C.text1, margin: 0, valign: "middle", isTextBox: true }));
  s.addShape(pres.shapes.LINE, { x: 0.7, y: 4.45, w: 0.4, h: 0, line: { color: C.accent1, width: 1.5 } });
  s.addText([
    { text: "Googleとインスタグラムに出ている広告を、患者さんの目線で調べてまとめました。", options: { breakLine: true } },
    { text: "お話をうかがうときのたたき台にしていただければ幸いです。" },
  ], { x: 0.7, y: 4.7, w: 11, h: 0.7, fontSize: 13, color: C.text2, margin: 0, valign: "top", isTextBox: true });
  s.addText("おきとう歯科クリニック様　2026年12月", { x: 0.7, y: 5.95, w: 8, h: 0.25, fontSize: 10, color: C.text1, margin: 0, isTextBox: true });
}

// ---- 2 先生の医院の広告の今 ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("先生の医院の広告の今", { placeholder: "eyebrow" });
  const L = ["Googleでは1年続けて、", "すでに探している人に届いています"];
  title(s, L, [[1, 0, 8]]);
  lead(s, "見つかった広告をもとに、広告ごとに「誰に」「どこへ案内しているか」を整理しました。", 2.2);

  const rows = [
    ["期間", "2025年12月から今も続いている（約1年）", "2026年10月14日から"],
    ["種類と数", "検索・Googleマップ・画像・動画で12件", "インスタグラムの画像で1件"],
    ["話しかけている相手", "「インビザライン 福山」などで探している人", "「目立つのは嫌」と感じている、まだ探していない人"],
    ["押したあとの行き先", "医院のインビザラインのページ、電話、道案内", "インスタグラムの中の案内ページ"],
  ];
  const colX = [0.7, 2.9, 7.9], colW = [2.0, 4.8, 4.73];
  const top = 2.95;
  // 列見出し
  [["", 0], ["Google広告", 1], ["インスタグラム広告", 2]].forEach(([t, i]) => {
    if (!t) return;
    s.addShape(pres.shapes.LINE, { x: colX[i], y: top, w: colW[i], h: 0, line: { color: C.accent1, width: 1.25 } });
    s.addText(t, { x: colX[i], y: top + 0.1, w: colW[i], h: 0.4, fontSize: 15, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  });
  const rh = 0.66;
  rows.forEach((r, k) => {
    const y = top + 0.6 + k * rh;
    s.addShape(pres.shapes.LINE, { x: 0.7, y, w: 11.93, h: 0, line: { color: C.accent4, width: 0.75 } });
    s.addText(r[0], { x: colX[0], y: y + 0.08, w: colW[0], h: rh - 0.12, fontSize: 11, color: C.accent3, margin: 0, valign: "top", isTextBox: true });
    s.addText(r[1], { x: colX[1], y: y + 0.08, w: colW[1] - 0.15, h: rh - 0.12, fontSize: 13, color: C.text1, margin: 0, valign: "top", isTextBox: true });
    s.addText(r[2], { x: colX[2], y: y + 0.08, w: colW[2], h: rh - 0.12, fontSize: 13, color: C.text1, margin: 0, valign: "top", isTextBox: true });
  });
  note(s, "※ Googleの広告の透明性センターと、Metaの広告ライブラリで公開されている広告を、2026年12月4日に調べました。見つからなかった広告もあり得ます。", 6.3);
}

// ---- 3 周りの医院の動き ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("周りの医院の動き", { placeholder: "eyebrow" });
  const L = ["福山のマウスピース矯正の広告は、", "検索でもインスタグラムでも増えています"];
  title(s, L, [[1, 0, 10]]);
  lead(s, "同じ商圏で、マウスピース矯正の広告を出している医院を並べました（2026年12月4日時点）。", 2.2);

  const hdr = ["医院", "Googleの広告", "インスタ・Facebookの広告", "押したあとの行き先", "効果の計測"];
  const data = [
    ["おきとう歯科クリニック（神辺町）", "12件", "画像1件（10月から）", "インスタグラムの中の案内ページ", "確認できず"],
    ["さくら歯科クリニック（府中市）", "26件", "動画（11月から）", "医院のページ → Web予約", "GoogleとMetaの両方"],
    ["南青山マウスピース矯正歯科 福山院", "なし", "動画（12月2日から）", "医院のページ → Web予約・LINE", "Metaとアクセス解析"],
    ["すずき歯科クリニック（春日町）", "5件", "画像・動画", "インスタグラムのプロフィール", "確認できず"],
    ["越智歯科昭和町医院", "3件", "動画（5月から）", "医院のページ → Web予約", "アクセス解析のみ"],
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
  s.addTable([head, ...body], { x: 0.7, y: 2.85, w: 11.93, colW: [3.15, 1.25, 2.35, 2.95, 2.23], rowH: 0.44, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "competitor-table" });
  s.addText([
    { text: "検索の広告は、さくら歯科と先生の医院が中心です。", options: { breakLine: true } },
    { text: "インスタグラム・Facebookには、12月から大手チェーンも加わりました。" },
  ], { x: 0.7, y: 5.68, w: 11.93, h: 0.6, fontSize: 13, color: C.text1, margin: 0, valign: "top", isTextBox: true });
  note(s, "※ 効果の計測は、広告から開くページに計測のしくみが入っているかを外から見たものです。広告の中で完結するページや、開けなかったページは「確認できず」としています。", 6.4);
}

// ---- 4 全国の傾向 ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("全国の歯科の広告の傾向", { placeholder: "eyebrow" });
  const L = ["長く続いている歯科の広告は、", "「通いやすさ」と「安心」を伝えています"];
  title(s, L, [[1, 0, 16]]);
  lead(s, "反応がない広告は止められるので、長く続いている広告ほど、反応がある言葉を使っていると考えられます。", 2.2);

  const cats = ["通いやすさ（駅・土日・駐車場）", "料金を出している", "症例数・実績", "医師の資格（認定医など）", "痛み・不安への配慮", "無料相談", "キャンペーン・期間限定"];
  s.addChart(pres.charts.BAR, [
    { name: "180日以上続いている広告（42件）", labels: cats, values: [36, 17, 17, 14, 12, 2, 2] },
    { name: "始まって60日未満の広告（14件）", labels: cats, values: [14, 21, 7, 0, 0, 29, 29] },
  ], {
    x: 0.6, y: 2.75, w: 8.2, h: 3.55, barDir: "bar", barGrouping: "clustered", barGapWidthPct: 60,
    catAxisOrientation: "maxMin", valAxisHidden: true, valAxisMaxVal: 40, valAxisMinVal: 0,
    chartColors: [HEX.blue, HEX.mark],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0"%"', dataLabelFontSize: 10, dataLabelColor: HEX.ink, dataLabelFontFace: "+mn-lt",
    catAxisLabelFontSize: 11, catAxisLabelColor: HEX.ink, catAxisLabelFontFace: "+mn-lt", catAxisLineShow: false,
    valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showLegend: true, legendPos: "t", legendFontSize: 10, legendColor: HEX.sub, legendFontFace: "+mn-lt",
    showTitle: false, objectName: "trend-chart",
  });
  // 右側：読み取り
  const items = [
    ["1", "長く続く広告", "通いやすさ・資格・痛みへの配慮を伝える"],
    ["2", "新しい広告", "「無料相談」「キャンペーン」が多い"],
    ["3", "福山では", "矯正の多くが「無料相談」を前に出す"],
  ];
  items.forEach(([n, h, b], i) => {
    const y = 2.85 + i * 1.12;
    s.addShape(pres.shapes.LINE, { x: 9.2, y, w: 3.43, h: 0, line: { color: C.accent1, width: 1 } });
    s.addText(n, { x: 9.2, y: y + 0.08, w: 0.4, h: 0.4, fontSize: 18, bold: true, color: C.accent1, margin: 0, isTextBox: true });
    s.addText(h, { x: 9.6, y: y + 0.1, w: 3.0, h: 0.32, fontSize: 13, bold: true, color: C.text1, margin: 0, isTextBox: true });
    s.addText(b, { x: 9.2, y: y + 0.48, w: 3.43, h: 0.55, fontSize: 11, color: C.text2, margin: 0, valign: "top", isTextBox: true });
  });
  note(s, "※ 2026年に配信中だった全国の医療系のMeta広告448件のうち、歯科の79件を、広告文に出てくる言葉で分類した割合です。件数が少ないため、傾向の目安としてご覧ください。", 6.4);
}

// ---- 5 お聞きしたいこと ----
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText("お聞きしたいこと", { placeholder: "eyebrow" });
  title(s, ["先生のお考えをお聞かせください"], [[0, 0, 7]]);
  const cols = [
    ["01", "広告の手ごたえ", ["広告を始めて、矯正の相談は増えましたか", "Googleとインスタ、どちらからの方が多いですか"]],
    ["02", "患者さんのこと", ["どちらから、どんなきっかけで来られますか", "ほかの医院と比べて来られた方はいますか"]],
    ["03", "伝えたいこと", ["一番伝えたい医院の強みは何ですか", "いまの広告で気になることはありますか"]],
  ];
  cols.forEach(([n, h, qs], i) => {
    const x = 0.7 + i * 4.08;
    s.addShape(pres.shapes.LINE, { x, y: 1.85, w: 3.78, h: 0, line: { color: C.accent3, width: 1 } });
    s.addText(n, { x, y: 2.0, w: 1, h: 0.45, fontSize: 24, bold: true, color: C.accent1, margin: 0, isTextBox: true });
    s.addText(h, { x, y: 2.55, w: 3.78, h: 0.35, fontSize: 15, bold: true, color: C.text1, margin: 0, isTextBox: true });
    s.addText(qs.map((q, k) => ({ text: q, options: { bullet: true, breakLine: k < qs.length - 1 } })), { x, y: 2.98, w: 3.78, h: 0.95, fontSize: 12, color: C.text2, margin: 0, valign: "top", paraSpaceAfter: 4, isTextBox: true });
  });
  // 連絡先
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
