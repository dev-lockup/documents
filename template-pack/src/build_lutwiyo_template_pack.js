const fs = require("fs");
const path = require("path");
const PptxGenJS = require("pptxgenjs");
const {
  warnIfSlideHasOverlaps,
  warnIfSlideElementsOutOfBounds,
} = require("../pptxgenjs_helpers");

const ROOT = path.resolve(__dirname, "..");
const OUTPUT_DIR = path.join(ROOT, "output");
const OUTPUT_FILE = path.join(OUTPUT_DIR, "LUTWIYO_提案資料テンプレート集_v1.pptx");
const ASSET_DIR = path.join(ROOT, "assets");

const logoMark = path.join(ASSET_DIR, "logo_mark.png");
const logoWordmarkDarkCropped = path.join(ASSET_DIR, "logo_wordmark_dark_cropped.png");
const footerLogoLight = path.join(ASSET_DIR, "footer_logo_light.png");

const FONT = "游ゴシック";
const FONT_BOLD = "Yu Gothic";

const COLORS = {
  black: "101010",
  white: "FFFFFF",
  red: "E6000E",
  redPanel: "CF001C",
  green: "2DA037",
  blue: "003287",
  yellow: "FAC800",
  orange: "F06400",
  lightGray: "F4F4F4",
  cardGray: "F7F7F7",
  softGray: "E8E8E8",
  midGray: "6A6A6A",
  paleRed: "F7ECEC",
  paleBlue: "EEF3FA",
  paleGreen: "EDF5EC",
  paleYellow: "FFF8E2",
};

const pptx = new PptxGenJS();
pptx.defineLayout({ name: "LUTWIYO_STANDARD", width: 13.333333, height: 7.5 });
pptx.layout = "LUTWIYO_STANDARD";
pptx.author = "Codex";
pptx.company = "LU.TWIYO";
pptx.subject = "LUTWIYO proposal template pack";
pptx.title = "LUTWIYO 提案資料テンプレート集";
pptx.lang = "ja-JP";
pptx.theme = {
  headFontFace: FONT,
  bodyFontFace: FONT,
  lang: "ja-JP",
};

const SAFE_FRAME = {
  x: 0.347,
  y: 0.986,
  w: 12.723,
  h: 5.943,
};

function addFooter(slide, dark = false) {
  if (!dark) {
    slide.addImage({
      path: footerLogoLight,
      x: 0.178,
      y: 6.965,
      w: 3.422,
      h: 0.414,
    });
  }
  slide.addShape(pptx.ShapeType.rect, {
    x: 3.665,
    y: 7.174,
    w: 7.979,
    h: 0.02,
    line: { color: COLORS.red, transparency: 100 },
    fill: { color: COLORS.red },
  });

  const swatches = [COLORS.red, COLORS.green, COLORS.blue, COLORS.yellow, COLORS.orange];
  swatches.forEach((color, index) => {
    slide.addShape(pptx.ShapeType.rect, {
      x: 11.645 + index * 0.174,
      y: 7.174,
      w: 0.174,
      h: 0.02,
      line: { color, transparency: 100 },
      fill: { color },
    });
  });
}

function addSafeFrame(slide) {
  slide.addShape(pptx.ShapeType.rect, {
    x: SAFE_FRAME.x,
    y: SAFE_FRAME.y,
    w: SAFE_FRAME.w,
    h: SAFE_FRAME.h,
    line: { color: "0070C0", width: 0.5 },
    fill: { color: COLORS.white, transparency: 100 },
  });
}

function buildGuideText(guide = {}) {
  const { useCase = "", note = "", point = "" } = guide;
  const parts = [];
  if (useCase) {
    parts.push(`使いどころ: ${useCase}`);
  }
  if (note) {
    parts.push(`メモ: ${note}`);
  }
  if (point) {
    parts.push(`ポイント: ${point}`);
  }
  return parts.join(" / ");
}

function addWhiteChrome(slide, title, guide = {}) {
  slide.background = { color: COLORS.white };
  addSafeFrame(slide);
  slide.addText(title, {
    x: 0.246,
    y: 0.21,
    w: 4.2,
    h: 0.34,
    fontFace: FONT_BOLD,
    fontSize: 18,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  slide.addShape(pptx.ShapeType.rect, {
    x: 0.333,
    y: 0.775,
    w: 12.03,
    h: 0.02,
    line: { color: COLORS.red, transparency: 100 },
    fill: { color: COLORS.red },
  });
  slide.addImage({
    path: logoMark,
    x: 12.503,
    y: 0.148,
    w: 0.596,
    h: 0.662,
    transparency: 0,
  });
  const guideText = buildGuideText(guide);
  if (guideText) {
    slide.addText(`利用ガイド [削除して使う] | ${guideText}`, {
      x: 4.58,
      y: 0.12,
      w: 7.64,
      h: 0.52,
      fontFace: FONT,
      fontSize: 11,
      bold: true,
      color: COLORS.black,
      margin: 0.05,
      fill: { color: COLORS.yellow },
      line: { color: COLORS.red, width: 1 },
      valign: "mid",
    });
  }
  addFooter(slide, false);
}

function addSectionSlide(title, subtitle) {
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.black };
  slide.addShape(pptx.ShapeType.rect, {
    x: 0,
    y: 0,
    w: 1.851,
    h: 7.5,
    line: { color: COLORS.redPanel, transparency: 100 },
    fill: { color: COLORS.redPanel },
  });
  const bars = [COLORS.green, COLORS.blue, COLORS.yellow, COLORS.orange];
  bars.forEach((color, index) => {
    slide.addShape(pptx.ShapeType.rect, {
      x: index * 0.179,
      y: 0,
      w: 0.192,
      h: 7.5,
      line: { color, transparency: 100 },
      fill: { color },
    });
  });
  slide.addText(title, {
    x: 2.254,
    y: 3.498,
    w: 4.6,
    h: 0.505,
    fontFace: FONT_BOLD,
    fontSize: 24,
    bold: true,
    color: COLORS.white,
    margin: 0,
  });
  if (subtitle) {
    slide.addText(subtitle, {
      x: 2.254,
      y: 4.18,
      w: 6.2,
      h: 0.22,
      fontFace: FONT,
      fontSize: 11,
      color: "D9D9D9",
      margin: 0,
    });
  }
  slide.addImage({
    path: logoWordmarkDarkCropped,
    x: 11.36,
    y: 6.855,
    w: 1.944,
    h: 0.423,
  });
  finalizeSlide(slide, { skipOverlap: true });
  return slide;
}

function addCard(slide, opts) {
  const {
    x,
    y,
    w,
    h,
    title,
    body,
    fill = COLORS.cardGray,
    accent = COLORS.red,
    titleColor = COLORS.black,
  } = opts;
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h,
    rectRadius: 0.04,
    line: { color: COLORS.softGray, width: 1 },
    fill: { color: fill },
  });
  slide.addShape(pptx.ShapeType.rect, {
    x: x + 0.12,
    y: y + 0.15,
    w: 0.04,
    h: 0.34,
    line: { color: accent, transparency: 100 },
    fill: { color: accent },
  });
  slide.addText(title, {
    x: x + 0.23,
    y: y + 0.16,
    w: w - 0.35,
    h: 0.32,
    fontFace: FONT_BOLD,
    fontSize: 14,
    bold: true,
    color: titleColor,
    margin: 0,
    valign: "mid",
  });
  slide.addText(body, {
    x: x + 0.16,
    y: y + 0.62,
    w: w - 0.32,
    h: h - 0.8,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.black,
    margin: 0,
    breakLine: false,
    valign: "top",
  });
}

function addChip(slide, text, x, y, w, fill) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h: 0.38,
    rectRadius: 0.04,
    line: { color: fill, transparency: 100 },
    fill: { color: fill },
  });
  slide.addText(text, {
    x: x + 0.08,
    y: y + 0.1,
    w: w - 0.16,
    h: 0.18,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.black,
    margin: 0,
    align: "center",
  });
}

function addInfoStrip(slide, opts) {
  const { x, y, w, title, body, fill = COLORS.lightGray, accent = COLORS.red } = opts;
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h: 0.82,
    rectRadius: 0.03,
    line: { color: COLORS.softGray, width: 1 },
    fill: { color: fill },
  });
  slide.addShape(pptx.ShapeType.rect, {
    x: x + 0.12,
    y: y + 0.15,
    w: 0.04,
    h: 0.24,
    line: { color: accent, transparency: 100 },
    fill: { color: accent },
  });
  slide.addText(title, {
    x: x + 0.23,
    y: y + 0.12,
    w: w - 0.35,
    h: 0.18,
    fontFace: FONT_BOLD,
    fontSize: 11,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  slide.addText(body, {
    x: x + 0.23,
    y: y + 0.42,
    w: w - 0.35,
    h: 0.16,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.black,
    margin: 0,
  });
}

function addJourneyColumn(slide, opts) {
  const { x, title, touchpoint, feeling, opportunity, color } = opts;
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y: 1.55,
    w: 2.34,
    h: 1.08,
    rectRadius: 0.03,
    line: { color, transparency: 100 },
    fill: { color },
  });
  slide.addText(title, {
    x: x + 0.1,
    y: 1.7,
    w: 2.14,
    h: 0.22,
    fontFace: FONT_BOLD,
    fontSize: 11,
    bold: true,
    color: COLORS.black,
    align: "center",
    margin: 0,
  });
  slide.addText(touchpoint, {
    x: x + 0.12,
    y: 2.05,
    w: 2.1,
    h: 0.34,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.black,
    align: "center",
    margin: 0,
  });
  addCard(slide, {
    x,
    y: 2.78,
    w: 2.34,
    h: 1.18,
    title: "感情",
    body: feeling,
    fill: COLORS.white,
    accent: color,
  });
  addCard(slide, {
    x,
    y: 4.0,
    w: 2.34,
    h: 2.28,
    title: "企画の打ち手",
    body: opportunity,
    fill: COLORS.lightGray,
    accent: color,
  });
}

function finalizeSlide(slide, opts = {}) {
  if (!opts.skipOverlap) {
    warnIfSlideHasOverlaps(slide, pptx);
  }
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

function buildSlides() {
  const cover = pptx.addSlide();
  cover.background = { color: COLORS.white };
  cover.addImage({ path: logoMark, x: 1.597, y: 2.089, w: 1.732, h: 1.924 });
  cover.addText("社内用", {
    x: 3.955,
    y: 2.93,
    w: 1.72,
    h: 0.404,
    fontFace: FONT_BOLD,
    fontSize: 16,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  cover.addText("LUTWIYO テンプレート集", {
    x: 3.914,
    y: 3.413,
    w: 4.9,
    h: 0.505,
    fontFace: FONT_BOLD,
    fontSize: 24,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  cover.addShape(pptx.ShapeType.rect, {
    x: 4.954,
    y: 3.75,
    w: 4.847,
    h: 0.02,
    line: { color: COLORS.red, transparency: 100 },
    fill: { color: COLORS.red },
  });
  cover.addShape(pptx.ShapeType.rect, {
    x: 9.739,
    y: 3.75,
    w: 2.802,
    h: 0.02,
    line: { color: COLORS.black, transparency: 100 },
    fill: { color: COLORS.black },
  });
  cover.addText("提案 / 説明用", {
    x: 8.203,
    y: 4.158,
    w: 2.38,
    h: 0.278,
    fontFace: FONT_BOLD,
    fontSize: 10.5,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  cover.addText("2026/03/22", {
    x: 10.743,
    y: 4.158,
    w: 1.022,
    h: 0.278,
    fontFace: FONT_BOLD,
    fontSize: 10.5,
    bold: true,
    color: COLORS.black,
    align: "right",
    margin: 0,
  });
  cover.addText("VERSION.01", {
    x: 10.889,
    y: 4.364,
    w: 1.04,
    h: 0.18,
    fontFace: FONT_BOLD,
    fontSize: 8,
    bold: true,
    color: "9F9F9F",
    align: "right",
    margin: 0,
  });
  cover.addShape(pptx.ShapeType.rect, {
    x: 0,
    y: 6.103,
    w: 11.361,
    h: 0.595,
    line: { color: COLORS.red, transparency: 100 },
    fill: { color: COLORS.red },
  });
  [
    [11.361, 0.48, COLORS.green],
    [11.841, 0.48, COLORS.blue],
    [12.321, 0.48, COLORS.yellow],
    [12.801, 0.532, COLORS.orange],
  ].forEach(([x, w, color]) => {
    cover.addShape(pptx.ShapeType.rect, {
      x,
      y: 6.103,
      w,
      h: 0.595,
      line: { color, transparency: 100 },
      fill: { color },
    });
  });
  cover.addShape(pptx.ShapeType.rect, {
    x: 0,
    y: 6.699,
    w: 13.333,
    h: 0.801,
    line: { color: COLORS.black, transparency: 100 },
    fill: { color: COLORS.black },
  });
  cover.addImage({ path: logoWordmarkDarkCropped, x: 11.361, y: 6.861, w: 1.944, h: 0.423 });
  finalizeSlide(cover, { skipOverlap: true });

  const guide = pptx.addSlide();
  addWhiteChrome(
    guide,
    "このテンプレート集の使い方",
    {
      useCase: "どの型から始めるか迷った時の早見表",
      note: "最初にこのページで目的に近いスライドを選び、必要なものだけ複製して使う",
    }
  );
  addCard(guide, {
    x: 0.42,
    y: 1.14,
    w: 5.85,
    h: 4.66,
    title: "運用の基本",
    body:
      "1. 会社概要は既存テンプレートを使う\n2. 迷ったら『提案サマリー』から着手する\n3. 文字が増えたら図解か比較に置き換える\n4. 提出前は AI チェックを必ず通す\n5. クライアント指定フォーマットがある時はそちらを優先する",
    fill: COLORS.cardGray,
    accent: COLORS.red,
  });
  addCard(guide, {
    x: 6.52,
    y: 1.14,
    w: 6.24,
    h: 4.66,
    title: "入っているテンプレート",
    body:
      "提案の骨子\n- 提案サマリー / 課題整理 / 発見・インサイト / ターゲット像\n- カスタマージャーニー / コンセプト定義 / 方向性比較\n\n進め方\n- 施策全体像 / ロードマップ / 成果物と体制\n- 確認事項 / 次のアクション / ビジュアル方向性サンプル\n\nSNS運用\n- SNS運用提案 / 運用スケジュール\n\n機能提案・ベンチマーク\n- 機能説明 / ベンチマーク説明",
    fill: COLORS.lightGray,
    accent: COLORS.blue,
  });
  addChip(guide, "数字より図解で伝える", 0.6, 5.98, 2.55, COLORS.paleYellow);
  addChip(guide, "1 スライド 1 メッセージ", 3.32, 5.98, 2.65, COLORS.paleGreen);
  addChip(guide, "IT に強くなくても使いやすい", 6.14, 5.98, 2.95, COLORS.paleBlue);
  addChip(guide, "使いどころを各ページに明記", 9.26, 5.98, 3.0, COLORS.paleRed);
  finalizeSlide(guide);

  addSectionSlide("提案の骨子");

  const summary = pptx.addSlide();
  addWhiteChrome(
    summary,
    "提案サマリー",
    {
      useCase: "初回提案で全体像を 1 枚にまとめたい時",
      note: "背景、提案、期待する変化を短く整理して、冒頭の理解速度を上げる",
      point:
        "数字を詰め込むより、読み手が『なるほど、この提案はこういう話か』と理解できることを優先する",
    }
  );
  summary.addText("この 1 枚で、案件の狙いと提案の方向がつかめる状態にする", {
    x: 0.45,
    y: 1.14,
    w: 7.5,
    h: 0.28,
    fontFace: FONT_BOLD,
    fontSize: 16,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  addCard(summary, {
    x: 0.48,
    y: 1.66,
    w: 3.95,
    h: 4.72,
    title: "背景 / いま起きていること",
    body: "・この提案が必要になった背景\n・クライアントが抱えている温度感\n・今のやり方で止まっている点",
    fill: COLORS.cardGray,
    accent: COLORS.red,
  });
  addCard(summary, {
    x: 4.69,
    y: 1.66,
    w: 3.95,
    h: 4.72,
    title: "提案の核 / どう解くか",
    body: "・今回の企画の中心メッセージ\n・何を変える提案なのか\n・図解やビジュアルで強みを見せる方針",
    fill: COLORS.paleRed,
    accent: COLORS.red,
  });
  addCard(summary, {
    x: 8.9,
    y: 1.66,
    w: 3.9,
    h: 4.72,
    title: "期待する変化 / どう良くなるか",
    body: "・読み手にとってのメリット\n・実施後の見え方や体験の変化\n・次の会話につながる価値",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  finalizeSlide(summary);

  const issue = pptx.addSlide();
  addWhiteChrome(
    issue,
    "課題整理",
    {
      useCase: "現状、課題、影響をわかりやすく分けたい時",
      note: "ヒアリング後の整理や、提案の前提共有に向く型",
      point: "問題の数を増やすより、意思決定に効く課題だけに絞る",
    }
  );
  addCard(issue, {
    x: 0.48,
    y: 1.16,
    w: 3.9,
    h: 5.28,
    title: "現状",
    body: "・今の見せ方は情報が散っている\n・魅力はあるが、伝わる順番が整っていない\n・提案の全体像が読み手に届きにくい",
    fill: COLORS.cardGray,
    accent: COLORS.black,
  });
  addCard(issue, {
    x: 4.7,
    y: 1.16,
    w: 3.9,
    h: 5.28,
    title: "課題",
    body: "・読み手が迷う箇所がある\n・見出しが結論になっていない\n・提案の価値がページごとに弱まっている",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });
  addCard(issue, {
    x: 8.92,
    y: 1.16,
    w: 3.9,
    h: 5.28,
    title: "放置した場合の影響",
    body: "・納得感が弱くなる\n・会議中に補足説明が増える\n・本来の強みより、読みづらさが印象に残る",
    fill: COLORS.paleRed,
    accent: COLORS.red,
  });
  finalizeSlide(issue);

  const insight = pptx.addSlide();
  addWhiteChrome(
    insight,
    "発見 / インサイト",
    {
      useCase: "調査や会話から見えてきた示唆を整理したい時",
      note: "事実を並べるだけでなく、企画にどうつながるかまで書く",
    }
  );
  addCard(insight, {
    x: 0.48,
    y: 1.1,
    w: 5.08,
    h: 5.42,
    title: "見えてきたこと",
    body:
      "・情報はあるが、優先順位が見えにくい\n・読み手は詳しい説明より『要するに何が良いのか』を早く知りたい\n・世界観と実務の説明が別々に見えてしまっている",
    fill: COLORS.cardGray,
    accent: COLORS.blue,
  });
  addCard(insight, {
    x: 5.82,
    y: 1.1,
    w: 3.25,
    h: 2.52,
    title: "示唆",
    body: "提案の強みは、要素の多さではなく、意味づけと順番づけにある",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  addCard(insight, {
    x: 9.33,
    y: 1.1,
    w: 3.45,
    h: 2.52,
    title: "企画に落とすと",
    body: "冒頭で期待値を合わせ、中盤で世界観と施策を接続し、最後に進め方で安心感を出す",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });
  addCard(insight, {
    x: 5.82,
    y: 3.8,
    w: 6.96,
    h: 2.72,
    title: "書き方のコツ",
    body:
      "『調査結果』で終わらせず、『だからこう提案する』までを 1 枚の中でつなぐ。引用や事実を置く場合も、最後にひと言で意味づけを入れる。",
    fill: COLORS.lightGray,
    accent: COLORS.red,
  });
  finalizeSlide(insight);

  const target = pptx.addSlide();
  addWhiteChrome(
    target,
    "ターゲット像",
    {
      useCase: "誰に向けた提案かをぶらさず共有したい時",
      note: "ペルソナを重く作り込みすぎず、提案に必要な情報だけに絞る",
    }
  );
  addCard(target, {
    x: 0.48,
    y: 1.12,
    w: 3.18,
    h: 5.36,
    title: "基本情報",
    body: "・役割\n・置かれている状況\n・意思決定の立場\n・ふだん見ている情報",
    fill: COLORS.cardGray,
    accent: COLORS.red,
  });
  addCard(target, {
    x: 3.94,
    y: 1.12,
    w: 4.25,
    h: 2.38,
    title: "考えていること",
    body: "・何に期待しているか\n・何に不安があるか\n・どこで比較するか",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });
  addCard(target, {
    x: 8.47,
    y: 1.12,
    w: 4.29,
    h: 2.38,
    title: "困りごと",
    body: "・情報が多いと判断しづらい\n・結論が遅いと会議で迷う\n・魅力より手間が目に入る",
    fill: COLORS.paleRed,
    accent: COLORS.red,
  });
  addCard(target, {
    x: 3.94,
    y: 3.62,
    w: 4.25,
    h: 2.86,
    title: "行動",
    body: "・まず要点を見る\n・社内説明しやすい材料を探す\n・決めやすい比較軸がほしい",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  addCard(target, {
    x: 8.47,
    y: 3.62,
    w: 4.29,
    h: 2.86,
    title: "刺さる言葉",
    body: "・全体像がつかめる\n・社内共有しやすい\n・進め方まで見えて安心できる",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });
  finalizeSlide(target);

  const journey = pptx.addSlide();
  addWhiteChrome(
    journey,
    "カスタマージャーニー",
    {
      useCase: "体験の流れと打ち手をセットで見せたい時",
      note: "接点が複数ある提案や、説明資料の構造整理に向く",
    }
  );
  const columns = [
    {
      title: "認知",
      touchpoint: "最初に触れる\nきっかけ",
      feeling: "存在は知るが\n違いはまだ弱い",
      opportunity: "最初の一言で\n期待値を合わせる",
      color: COLORS.paleRed,
      x: 0.48,
    },
    {
      title: "興味",
      touchpoint: "詳しく見る\n入口",
      feeling: "面白そうだが\n全体像が知りたい",
      opportunity: "背景と価値を\n短く示す",
      color: COLORS.paleYellow,
      x: 2.99,
    },
    {
      title: "比較",
      touchpoint: "他案と\n見比べる",
      feeling: "何が違うかを\n整理したい",
      opportunity: "比較表より\n方向性比較で見せる",
      color: COLORS.paleBlue,
      x: 5.5,
    },
    {
      title: "参加",
      touchpoint: "実施や導入を\n検討する",
      feeling: "進め方に\n安心感がほしい",
      opportunity: "体制と流れを\n見せる",
      color: COLORS.paleGreen,
      x: 8.01,
    },
    {
      title: "継続",
      touchpoint: "次の施策へ\nつなぐ",
      feeling: "次回への視点を\n持ちたい",
      opportunity: "次の一手を\n言葉にする",
      color: COLORS.lightGray,
      x: 10.52,
    },
  ];
  columns.forEach((column) => addJourneyColumn(journey, column));
  finalizeSlide(journey);

  const concept = pptx.addSlide();
  addWhiteChrome(
    concept,
    "コンセプト定義",
    {
      useCase: "提案の中心メッセージを一段強くしたい時",
      note: "中盤で提案の軸を定義すると、後半の施策説明がぶれにくくなる",
    }
  );
  concept.addShape(pptx.ShapeType.roundRect, {
    x: 0.74,
    y: 1.3,
    w: 11.9,
    h: 1.76,
    rectRadius: 0.05,
    line: { color: COLORS.red, width: 1.5 },
    fill: { color: COLORS.paleRed },
  });
  concept.addText("ひと目で価値が伝わり、社内でも説明しやすい提案にする", {
    x: 1.08,
    y: 1.86,
    w: 11.2,
    h: 0.42,
    fontFace: FONT_BOLD,
    fontSize: 18,
    bold: true,
    align: "center",
    color: COLORS.black,
    margin: 0,
  });
  addCard(concept, {
    x: 0.74,
    y: 3.42,
    w: 3.72,
    h: 2.86,
    title: "約束する価値",
    body: "読み手にどんな良い変化を約束するのかを短く書く",
    fill: COLORS.cardGray,
    accent: COLORS.red,
  });
  addCard(concept, {
    x: 4.81,
    y: 3.42,
    w: 3.72,
    h: 2.86,
    title: "表現トーン",
    body: "上品 / 伝わる / 図解で理解しやすい など、表現の方向を明記する",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  addCard(concept, {
    x: 8.88,
    y: 3.42,
    w: 3.72,
    h: 2.86,
    title: "体験の要素",
    body: "何を見せ、どの順番で納得させ、何を持ち帰ってもらうかを整理する",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });
  finalizeSlide(concept);

  const compare = pptx.addSlide();
  addWhiteChrome(
    compare,
    "方向性比較",
    {
      useCase: "複数案を並べて相談しながら決めたい時",
      note: "色味、トーン、打ち出し方の違いをざっくり比較するための型",
    }
  );
  [
    {
      x: 0.48,
      title: "A案: 王道で信頼感を出す",
      body: "向いている場面\n・説明責任が重い時\n・関係者が多い時\n\n特徴\n・白ベース\n・要点先行\n・堅めでも伝わる構成",
      fill: COLORS.cardGray,
      accent: COLORS.red,
    },
    {
      x: 4.4,
      title: "B案: 体験価値を強める",
      body: "向いている場面\n・クリエイティブの温度感を見せたい時\n・世界観も評価対象になる時\n\n特徴\n・図解と余白\n・言葉を絞る\n・印象に残る見せ方",
      fill: COLORS.paleBlue,
      accent: COLORS.blue,
    },
    {
      x: 8.32,
      title: "C案: 社内共有しやすくする",
      body: "向いている場面\n・先方が社内展開する時\n・決裁説明が必要な時\n\n特徴\n・比較しやすい\n・見出しが結論\n・次の判断がしやすい",
      fill: COLORS.paleGreen,
      accent: COLORS.green,
    },
  ].forEach((item) =>
    addCard(compare, {
      x: item.x,
      y: 1.34,
      w: 3.5,
      h: 5.02,
      title: item.title,
      body: item.body,
      fill: item.fill,
      accent: item.accent,
    })
  );
  finalizeSlide(compare);

  addSectionSlide("進め方");

  const systemMap = pptx.addSlide();
  addWhiteChrome(
    systemMap,
    "施策全体像",
    {
      useCase: "複数の打ち手を 1 枚で俯瞰したい時",
      note: "提案の全体像を見せてから、各施策の詳細へつなぐ",
    }
  );
  systemMap.addShape(pptx.ShapeType.roundRect, {
    x: 4.52,
    y: 1.18,
    w: 4.2,
    h: 0.88,
    rectRadius: 0.04,
    line: { color: COLORS.red, width: 1.5 },
    fill: { color: COLORS.paleRed },
  });
  systemMap.addText("提案全体の中心メッセージ", {
    x: 4.72,
    y: 1.47,
    w: 3.8,
    h: 0.18,
    fontFace: FONT_BOLD,
    fontSize: 15,
    bold: true,
    color: COLORS.black,
    margin: 0,
    align: "center",
  });
  const mapCards = [
    {
      x: 1.05,
      y: 2.55,
      title: "認知をつくる",
      body: "告知、ティザー、ファーストビューなど、最初の接点を整える",
      fill: COLORS.cardGray,
      accent: COLORS.red,
    },
    {
      x: 7.0,
      y: 2.55,
      title: "理解を深める",
      body: "比較、説明、導線設計で、納得の材料をそろえる",
      fill: COLORS.paleBlue,
      accent: COLORS.blue,
    },
    {
      x: 1.05,
      y: 4.45,
      title: "参加しやすくする",
      body: "申し込み、体験、問い合わせなど、次の行動を起こしやすくする",
      fill: COLORS.paleGreen,
      accent: COLORS.green,
    },
    {
      x: 7.0,
      y: 4.45,
      title: "継続につなげる",
      body: "実施後の共有、二次展開、振り返りまでを設計する",
      fill: COLORS.paleYellow,
      accent: COLORS.yellow,
    },
  ];
  mapCards.forEach((card) =>
    addCard(systemMap, {
      x: card.x,
      y: card.y,
      w: 5.25,
      h: 1.82,
      title: card.title,
      body: card.body,
      fill: card.fill,
      accent: card.accent,
    })
  );
  finalizeSlide(systemMap);

  const roadmap = pptx.addSlide();
  addWhiteChrome(
    roadmap,
    "ロードマップ",
    {
      useCase: "進め方と優先順位を安心感のある形で見せたい時",
      note: "詳細タスク表ではなく、フェーズごとの目的と成果物を示す",
    }
  );
  const phases = [
    ["Phase 1", "整理", "背景確認\n要件整理", COLORS.paleRed],
    ["Phase 2", "設計", "構成案\n試作", COLORS.paleYellow],
    ["Phase 3", "制作", "本制作\n確認", COLORS.paleBlue],
    ["Phase 4", "展開", "提出\n次回提案", COLORS.paleGreen],
  ];
  phases.forEach((phase, index) => {
    const x = 0.66 + index * 3.05;
    slidePhase(roadmap, x, phase[0], phase[1], phase[2], phase[3]);
  });
  roadmap.addText("期間の目安", {
    x: 0.7,
    y: 6.16,
    w: 1.0,
    h: 0.22,
    fontFace: FONT_BOLD,
    fontSize: 11,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  roadmap.addText("1 週", { x: 2.12, y: 6.16, w: 0.78, h: 0.22, fontFace: FONT, fontSize: 11, margin: 0 });
  roadmap.addText("2 週", { x: 5.12, y: 6.16, w: 0.78, h: 0.22, fontFace: FONT, fontSize: 11, margin: 0 });
  roadmap.addText("3 週", { x: 8.19, y: 6.16, w: 0.78, h: 0.22, fontFace: FONT, fontSize: 11, margin: 0 });
  roadmap.addText("4 週", { x: 11.25, y: 6.16, w: 0.78, h: 0.22, fontFace: FONT, fontSize: 11, margin: 0 });
  finalizeSlide(roadmap);

  const delivery = pptx.addSlide();
  addWhiteChrome(
    delivery,
    "成果物と体制",
    {
      useCase: "何を作り、誰が進めるかを明快にしたい時",
      note: "資料後半で安心感を作るためのスライド",
    }
  );
  addCard(delivery, {
    x: 0.48,
    y: 1.16,
    w: 5.78,
    h: 2.52,
    title: "成果物",
    body: "・提案資料本編\n・要約版または共有用抜粋\n・実施時のクリエイティブ方向メモ",
    fill: COLORS.cardGray,
    accent: COLORS.red,
  });
  addCard(delivery, {
    x: 0.48,
    y: 3.84,
    w: 5.78,
    h: 2.54,
    title: "進め方",
    body: "・初回整理\n・方向確認\n・制作\n・提出前レビュー\n・最終調整",
    fill: COLORS.lightGray,
    accent: COLORS.blue,
  });
  const roles = [
    ["PM", "進行管理 / 合意形成", COLORS.paleRed],
    ["Planner", "構成 / 論点整理", COLORS.paleYellow],
    ["Creative", "図解 / 表現整理", COLORS.paleBlue],
    ["Partner", "確認 / フィードバック", COLORS.paleGreen],
  ];
  roles.forEach((role, index) => {
    const x = 6.6 + (index % 2) * 3.05;
    const y = 1.16 + Math.floor(index / 2) * 2.7;
    addCard(delivery, {
      x,
      y,
      w: 2.78,
      h: 2.52,
      title: role[0],
      body: role[1],
      fill: role[2],
      accent: COLORS.black,
    });
  });
  finalizeSlide(delivery);

  const nextAction = pptx.addSlide();
  addWhiteChrome(
    nextAction,
    "確認事項 / 次のアクション",
    {
      useCase: "会議後の認識ずれを減らしたい時",
      note: "最後に『何を決め、何を持ち帰り、次に何をするか』を整理する",
    }
  );
  addCard(nextAction, {
    x: 0.48,
    y: 1.26,
    w: 3.9,
    h: 5.12,
    title: "今回合意したいこと",
    body: "・提案の方向性\n・優先順位\n・次回までに深掘りする論点",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });
  addCard(nextAction, {
    x: 4.7,
    y: 1.26,
    w: 3.9,
    h: 5.12,
    title: "持ち帰り事項",
    body: "・先方確認が必要な点\n・情報待ちの項目\n・比較のために追加したい材料",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });
  addCard(nextAction, {
    x: 8.92,
    y: 1.26,
    w: 3.9,
    h: 5.12,
    title: "次回までの準備",
    body: "・修正版の作成\n・追加ビジュアルの整理\n・会議用の論点メモ作成",
    fill: COLORS.paleRed,
    accent: COLORS.red,
  });
  finalizeSlide(nextAction);

  const moodboard = pptx.addSlide();
  addWhiteChrome(
    moodboard,
    "ビジュアル方向性サンプル",
    {
      useCase: "世界観やトーンを言葉だけでなく見た目でも共有したい時",
      note: "参考イメージの置き場として使い、あとから写真やスクリーンショットに差し替える",
    }
  );
  const boards = [
    ["上質", "余白を多く取り、情報を絞って見せる", COLORS.paleRed, 0.48, 1.28],
    ["信頼", "白ベースと整った整列で安心感を出す", COLORS.paleBlue, 6.72, 1.28],
    ["軽やか", "色数を絞り、視線の抜けをつくる", COLORS.paleGreen, 0.48, 4.02],
    ["熱量", "赤を要所に効かせ、提案の推進力を見せる", COLORS.paleYellow, 6.72, 4.02],
  ];
  boards.forEach(([title, text, fill, x, y]) => {
    moodboard.addShape(pptx.ShapeType.roundRect, {
      x,
      y,
      w: 5.62,
      h: 2.28,
      rectRadius: 0.04,
      line: { color: COLORS.softGray, width: 1 },
      fill: { color: fill },
    });
    moodboard.addShape(pptx.ShapeType.rect, {
      x: x + 0.16,
      y: y + 0.22,
      w: 2.3,
      h: 1.56,
      line: { color: COLORS.white, width: 1 },
      fill: { color: COLORS.white, transparency: 4 },
    });
    moodboard.addText(title, {
      x: x + 2.72,
      y: y + 0.28,
      w: 2.5,
      h: 0.22,
      fontFace: FONT_BOLD,
      fontSize: 13,
      bold: true,
      color: COLORS.black,
      margin: 0,
    });
    moodboard.addText(text, {
      x: x + 2.72,
      y: y + 0.7,
      w: 2.55,
      h: 0.58,
      fontFace: FONT,
      fontSize: 11,
      color: COLORS.black,
      margin: 0,
    });
    moodboard.addText("ここに参考写真やトーン見本を配置", {
      x: x + 0.3,
      y: y + 0.94,
      w: 2.02,
      h: 0.18,
      fontFace: FONT,
      fontSize: 11,
      color: COLORS.midGray,
      margin: 0,
      align: "center",
    });
  });
  finalizeSlide(moodboard);

  addSectionSlide("SNS運用提案");

  const snsOps = pptx.addSlide();
  addWhiteChrome(
    snsOps,
    "SNS運用提案",
    {
      useCase: "Instagram などの運用方針を提案したい時",
      note: "投稿テーマ、見せ方、運用体制を一枚で共有する",
      point: "投稿本数だけでなく、どんな空気感で続けるかまで示す",
    }
  );
  addCard(snsOps, {
    x: 0.48,
    y: 1.18,
    w: 3.18,
    h: 2.46,
    title: "運用の目的",
    body: "・認知を広げる\n・接点を増やす\n・ブランド理解を深める",
    fill: COLORS.cardGray,
    accent: COLORS.red,
  });
  addCard(snsOps, {
    x: 3.94,
    y: 1.18,
    w: 4.25,
    h: 2.46,
    title: "投稿の柱",
    body: "・実績 / 事例\n・裏側 / 制作の考え\n・人柄 / 空気感\n・告知 / 参加導線",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });
  addCard(snsOps, {
    x: 8.47,
    y: 1.18,
    w: 4.29,
    h: 2.46,
    title: "届けたい相手",
    body: "・誰に見てほしいか\n・どんなタイミングで届くと良いか\n・見た人に何を感じてほしいか",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  addCard(snsOps, {
    x: 0.48,
    y: 3.92,
    w: 6.12,
    h: 2.56,
    title: "見せ方のルール",
    body: "・写真と文字の温度感をそろえる\n・1 投稿 1 メッセージで迷わせない\n・毎月のテーマを先に決める\n・保存したくなる情報を混ぜる",
    fill: COLORS.paleRed,
    accent: COLORS.red,
  });
  addCard(snsOps, {
    x: 6.88,
    y: 3.92,
    w: 5.92,
    h: 2.56,
    title: "体制 / 進め方",
    body: "・月初にテーマ決定\n・週ごとに素材回収と制作\n・投稿前に確認フローを入れる\n・月末に反応を振り返り、次月へつなぐ",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });
  finalizeSlide(snsOps);

  const opsSchedule = pptx.addSlide();
  addWhiteChrome(
    opsSchedule,
    "運用スケジュール",
    {
      useCase: "月間の投稿計画や確認タイミングを説明したい時",
      note: "制作だけでなく、確認と振り返りの場も見せる",
      point: "投稿本数より、無理なく続けられる運用リズムを示す",
    }
  );
  [
    {
      x: 0.48,
      title: "1週目: 企画",
      body: "・テーマ決定\n・素材の当たりを出す\n・必要な撮影 / 制作を整理",
      fill: COLORS.paleRed,
      accent: COLORS.red,
    },
    {
      x: 3.66,
      title: "2週目: 制作",
      body: "・原稿 / 画像の叩き台\n・確認戻し\n・投稿順の調整",
      fill: COLORS.paleYellow,
      accent: COLORS.yellow,
    },
    {
      x: 6.84,
      title: "3週目: 投稿",
      body: "・投稿 / 配信\n・コメント確認\n・必要に応じて差し替え",
      fill: COLORS.paleBlue,
      accent: COLORS.blue,
    },
    {
      x: 10.02,
      title: "4週目: 振り返り",
      body: "・反応を見る\n・次月に活かすポイント整理\n・改善案を合意",
      fill: COLORS.paleGreen,
      accent: COLORS.green,
    },
  ].forEach((item) =>
    addCard(opsSchedule, {
      x: item.x,
      y: 1.56,
      w: 2.78,
      h: 4.9,
      title: item.title,
      body: item.body,
      fill: item.fill,
      accent: item.accent,
    })
  );
  finalizeSlide(opsSchedule);

  addSectionSlide("機能提案");

  const feature = pptx.addSlide();
  addWhiteChrome(
    feature,
    "機能説明",
    {
      useCase: "PM / PO 向けに、機能の価値と判断材料を整理したい時",
      note: "技術用語より、できること・メリット・注意点・工数感に寄せて説明する",
      point: "実装の細部より、意思決定に必要な材料を先に置く",
    }
  );
  feature.addShape(pptx.ShapeType.roundRect, {
    x: 0.74,
    y: 1.18,
    w: 11.9,
    h: 0.96,
    rectRadius: 0.05,
    line: { color: COLORS.blue, width: 1.5 },
    fill: { color: COLORS.paleBlue },
  });
  feature.addText("この機能で、誰が何をしやすくなるのかを最初にひと言で示す", {
    x: 1.02,
    y: 1.5,
    w: 11.34,
    h: 0.24,
    fontFace: FONT_BOLD,
    fontSize: 18,
    bold: true,
    color: COLORS.black,
    align: "center",
    margin: 0,
  });
  addCard(feature, {
    x: 0.48,
    y: 2.46,
    w: 3.9,
    h: 2.82,
    title: "できること",
    body: "・ユーザーが何を操作できるか\n・どんな場面で役立つか\n・今までより何が楽になるか",
    fill: COLORS.cardGray,
    accent: COLORS.red,
  });
  addCard(feature, {
    x: 4.7,
    y: 2.46,
    w: 3.9,
    h: 2.82,
    title: "メリット",
    body: "・運用が楽になる\n・判断が早くなる\n・見落としや手戻りが減る",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });
  addCard(feature, {
    x: 8.92,
    y: 2.46,
    w: 3.9,
    h: 2.82,
    title: "気になる点",
    body: "・運用ルールの整理が必要\n・最初に決める項目がある\n・対象範囲を広げると工数が増える",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });
  addInfoStrip(feature, {
    x: 0.48,
    y: 5.66,
    w: 3.9,
    title: "工数感",
    body: "小 / 中 / 大 のどこかで整理",
    fill: COLORS.paleRed,
    accent: COLORS.red,
  });
  addInfoStrip(feature, {
    x: 4.7,
    y: 5.66,
    w: 3.9,
    title: "費用感",
    body: "概算レンジで比較できる形にする",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  addInfoStrip(feature, {
    x: 8.92,
    y: 5.66,
    w: 3.9,
    title: "判断ポイント",
    body: "今やる価値 / 後回し条件を明記",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });
  finalizeSlide(feature);

  addSectionSlide("ベンチマーク");

  const benchmark = pptx.addSlide();
  addWhiteChrome(
    benchmark,
    "ベンチマーク説明",
    {
      useCase: "参考にしたいサイトやサービスを共有したい時",
      note: "左に PC / SP のキャプチャ、右に良い点と学びを整理する",
      point: "感想だけで終わらせず、自社提案にどう活かすかまで書く",
    }
  );
  benchmark.addShape(pptx.ShapeType.roundRect, {
    x: 0.48,
    y: 1.18,
    w: 5.46,
    h: 5.3,
    rectRadius: 0.04,
    line: { color: COLORS.softGray, width: 1 },
    fill: { color: COLORS.cardGray },
  });
  benchmark.addText("キャプチャ", {
    x: 0.72,
    y: 1.32,
    w: 1.6,
    h: 0.24,
    fontFace: FONT_BOLD,
    fontSize: 14,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  benchmark.addShape(pptx.ShapeType.rect, {
    x: 0.78,
    y: 1.76,
    w: 4.86,
    h: 2.36,
    line: { color: COLORS.blue, width: 1.2, dash: "dash" },
    fill: { color: COLORS.white },
  });
  benchmark.addText("PC キャプチャを配置", {
    x: 1.92,
    y: 2.8,
    w: 2.56,
    h: 0.22,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.midGray,
    align: "center",
    margin: 0,
  });
  benchmark.addShape(pptx.ShapeType.rect, {
    x: 0.78,
    y: 4.46,
    w: 1.98,
    h: 1.64,
    line: { color: COLORS.blue, width: 1.2, dash: "dash" },
    fill: { color: COLORS.white },
  });
  benchmark.addShape(pptx.ShapeType.rect, {
    x: 2.98,
    y: 4.46,
    w: 1.98,
    h: 1.64,
    line: { color: COLORS.blue, width: 1.2, dash: "dash" },
    fill: { color: COLORS.white },
  });
  benchmark.addText("SP", {
    x: 1.53,
    y: 5.12,
    w: 0.48,
    h: 0.18,
    fontFace: FONT_BOLD,
    fontSize: 11,
    bold: true,
    color: COLORS.midGray,
    align: "center",
    margin: 0,
  });
  benchmark.addText("SP", {
    x: 3.73,
    y: 5.12,
    w: 0.48,
    h: 0.18,
    fontFace: FONT_BOLD,
    fontSize: 11,
    bold: true,
    color: COLORS.midGray,
    align: "center",
    margin: 0,
  });
  addCard(benchmark, {
    x: 6.24,
    y: 1.18,
    w: 6.56,
    h: 1.78,
    title: "ベンチマーク概要",
    body: "・サイト名 / サービス名\n・どの点を見ているか\n・今回の提案と関係する理由",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  addCard(benchmark, {
    x: 6.24,
    y: 3.18,
    w: 6.56,
    h: 1.42,
    title: "参考になる点",
    body: "・見せ方\n・導線\n・情報の順番\n・トーンや世界観",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });
  addCard(benchmark, {
    x: 6.24,
    y: 4.84,
    w: 6.56,
    h: 1.64,
    title: "提案に活かすなら",
    body: "・そのまま真似するのでなく、何を自社向けに置き換えるか\n・採用する点 / 採用しない点 / 試したい点を書く",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });
  finalizeSlide(benchmark);
}

function slidePhase(slide, x, phaseLabel, title, body, fill) {
  slide.addText(phaseLabel, {
    x,
    y: 1.34,
    w: 2.55,
    h: 0.16,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.midGray,
    align: "center",
    margin: 0,
  });
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y: 1.64,
    w: 2.55,
    h: 4.26,
    rectRadius: 0.04,
    line: { color: COLORS.softGray, width: 1 },
    fill: { color: fill },
  });
  slide.addText(title, {
    x: x + 0.16,
    y: 1.88,
    w: 2.23,
    h: 0.24,
    fontFace: FONT_BOLD,
    fontSize: 14,
    bold: true,
    color: COLORS.black,
    align: "center",
    margin: 0,
  });
  slide.addText(body, {
    x: x + 0.2,
    y: 2.42,
    w: 2.15,
    h: 0.5,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.black,
    align: "center",
    margin: 0,
  });
  slide.addShape(pptx.ShapeType.rect, {
    x: x + 0.28,
    y: 3.2,
    w: 1.98,
    h: 0.02,
    line: { color: COLORS.red, transparency: 100 },
    fill: { color: COLORS.red },
  });
  slide.addText("成果物例", {
    x: x + 0.18,
    y: 3.44,
    w: 2.18,
    h: 0.16,
    fontFace: FONT_BOLD,
    fontSize: 11,
    bold: true,
    color: COLORS.black,
    align: "center",
    margin: 0,
  });
  slide.addText("見出し案 / 叩き台 / 本資料 / 最終確認", {
    x: x + 0.18,
    y: 3.7,
    w: 2.18,
    h: 0.56,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.black,
    align: "center",
    margin: 0,
  });
}

async function main() {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  buildSlides();
  await pptx.writeFile({ fileName: OUTPUT_FILE });
  console.log(`Wrote ${OUTPUT_FILE}`);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
