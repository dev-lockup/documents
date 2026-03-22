const fs = require("fs");
const path = require("path");
const PptxGenJS = require("pptxgenjs");

const ROOT = path.resolve(__dirname, "..");
const OUTPUT_DIR = path.join(ROOT, "output", "ai-testcases");
const ASSET_DIR = path.join(ROOT, "assets");

const logoMark = path.join(ASSET_DIR, "logo_mark.png");
const footerLogoLight = path.join(ASSET_DIR, "footer_logo_light.png");

const FONT = "游ゴシック";
const FONT_BOLD = "Yu Gothic";
const SHAPE_RECT = "rect";
const SHAPE_ROUND_RECT = "roundRect";
const COLORS = {
  black: "101010",
  white: "FFFFFF",
  red: "E6000E",
  blue: "003287",
  green: "2DA037",
  yellow: "FAC800",
  orange: "F06400",
  lightGray: "F4F4F4",
  softGray: "E8E8E8",
  paleRed: "F7ECEC",
  paleBlue: "EEF3FA",
  paleGreen: "EDF5EC",
  paleYellow: "FFF8E2",
  midGray: "6A6A6A",
};

function createDeck(title) {
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: "LUTWIYO_STANDARD", width: 13.333333, height: 7.5 });
  pptx.layout = "LUTWIYO_STANDARD";
  pptx.author = "Codex";
  pptx.company = "LU.TWIYO";
  pptx.subject = title;
  pptx.title = title;
  pptx.lang = "ja-JP";
  pptx.theme = {
    headFontFace: FONT,
    bodyFontFace: FONT,
    lang: "ja-JP",
  };
  return pptx;
}

function addFooter(slide) {
  slide.addImage({
    path: footerLogoLight,
    x: 0.178,
    y: 6.965,
    w: 3.422,
    h: 0.414,
  });
  slide.addShape(SHAPE_RECT, {
    x: 3.665,
    y: 7.174,
    w: 7.979,
    h: 0.02,
    line: { color: COLORS.red, transparency: 100 },
    fill: { color: COLORS.red },
  });
  [COLORS.red, COLORS.green, COLORS.blue, COLORS.yellow, COLORS.orange].forEach((color, index) => {
    slide.addShape(SHAPE_RECT, {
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
  slide.addShape(SHAPE_RECT, {
    x: 0.347,
    y: 0.986,
    w: 12.723,
    h: 5.943,
    line: { color: "0070C0", width: 0.5 },
    fill: { color: COLORS.white, transparency: 100 },
  });
}

function addChrome(slide, title, note) {
  slide.background = { color: COLORS.white };
  addSafeFrame(slide);
  slide.addText(title, {
    x: 0.246,
    y: 0.21,
    w: 4.7,
    h: 0.34,
    fontFace: FONT_BOLD,
    fontSize: 18,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  slide.addShape(SHAPE_RECT, {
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
  });
  slide.addText(note, {
    x: 5.05,
    y: 0.13,
    w: 7.1,
    h: 0.5,
    fontFace: FONT,
    fontSize: 11,
    bold: true,
    color: COLORS.black,
    margin: 0.05,
    fill: { color: COLORS.yellow },
    line: { color: COLORS.red, width: 1 },
    valign: "mid",
  });
  addFooter(slide);
}

function addCover(slide, title, subtitle, purpose) {
  slide.background = { color: COLORS.white };
  slide.addImage({ path: logoMark, x: 1.597, y: 2.089, w: 1.732, h: 1.924 });
  slide.addText(subtitle, {
    x: 3.955,
    y: 2.93,
    w: 2.4,
    h: 0.24,
    fontFace: FONT_BOLD,
    fontSize: 14,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  slide.addText(title, {
    x: 3.914,
    y: 3.413,
    w: 5.8,
    h: 0.505,
    fontFace: FONT_BOLD,
    fontSize: 22,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  slide.addShape(SHAPE_RECT, {
    x: 4.954,
    y: 3.75,
    w: 4.847,
    h: 0.02,
    line: { color: COLORS.red, transparency: 100 },
    fill: { color: COLORS.red },
  });
  slide.addShape(SHAPE_RECT, {
    x: 9.739,
    y: 3.75,
    w: 2.802,
    h: 0.02,
    line: { color: COLORS.black, transparency: 100 },
    fill: { color: COLORS.black },
  });
  slide.addText(purpose, {
    x: 8.203,
    y: 4.158,
    w: 2.7,
    h: 0.26,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.black,
    margin: 0,
  });
  slide.addText("AI prompt test case", {
    x: 10.74,
    y: 4.158,
    w: 1.75,
    h: 0.22,
    fontFace: FONT,
    fontSize: 10,
    color: COLORS.black,
    align: "right",
    margin: 0,
  });
  slide.addShape(SHAPE_RECT, {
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
    slide.addShape(SHAPE_RECT, {
      x,
      y: 6.103,
      w,
      h: 0.595,
      line: { color, transparency: 100 },
      fill: { color },
    });
  });
  slide.addShape(SHAPE_RECT, {
    x: 0,
    y: 6.699,
    w: 13.333,
    h: 0.801,
    line: { color: COLORS.black, transparency: 100 },
    fill: { color: COLORS.black },
  });
}

function addCard(slide, opts) {
  const {
    x,
    y,
    w,
    h,
    title,
    body,
    fill = COLORS.lightGray,
    accent = COLORS.red,
    titleFont = FONT_BOLD,
    titleSize = 14,
    bodyFont = FONT,
    bodySize = 11,
    bodyColor = COLORS.black,
  } = opts;
  slide.addShape(SHAPE_ROUND_RECT, {
    x,
    y,
    w,
    h,
    rectRadius: 0.04,
    line: { color: COLORS.softGray, width: 1 },
    fill: { color: fill },
  });
  slide.addShape(SHAPE_RECT, {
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
    fontFace: titleFont,
    fontSize: titleSize,
    bold: true,
    color: COLORS.black,
    margin: 0,
    valign: "mid",
  });
  slide.addText(body, {
    x: x + 0.16,
    y: y + 0.62,
    w: w - 0.32,
    h: h - 0.8,
    fontFace: bodyFont,
    fontSize: bodySize,
    color: bodyColor,
    margin: 0,
    valign: "top",
  });
}

function buildOverallReviewDeck() {
  const pptx = createDeck("LUTWIYO AIチェック 総合チェック用NGサンプル");

  addCover(
    pptx.addSlide(),
    "総合チェック用 NG サンプル",
    "LUTWIYO AIチェック テストケース",
    "誤字・文体混在・情報過多・見た目不整合をまとめて再現"
  );

  const slide2 = pptx.addSlide();
  addChrome(
    slide2,
    "背景と課題",
    "総合チェックで引っかかってほしい要素を 1 枚目から混ぜたサンプル"
  );
  addCard(slide2, {
    x: 0.48,
    y: 1.2,
    w: 6.0,
    h: 2.3,
    title: "現状の整理",
    body:
      "・情報がいろんな所に散っていて、見た人が結局どこを見ればよいか分からないです。\n・担当者ごとに伝え方が違うため、説明のトーンもバラついております。\n・問い合わせの導線も弱く、なんとなく見られて終わってしまう事が多い。",
    fill: COLORS.paleRed,
    accent: COLORS.red,
  });
  addCard(slide2, {
    x: 6.78,
    y: 1.2,
    w: 6.02,
    h: 2.3,
    title: "この資料で言いたいこと",
    body:
      "・まずは全体像を整理したい\n・ブランド理解を深めたい\n・問い合わせ数を増やす\n・でも雰囲気も大事\n・そのうえで運用もしやすくしたい\n・あと採用にも効かせたい",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });
  slide2.addText("このへんをいい感じに整えて、ちゃんと伝わる提案にしていきます。", {
    x: 0.54,
    y: 3.9,
    w: 8.8,
    h: 0.24,
    fontFace: FONT,
    fontSize: 16,
    color: COLORS.black,
    margin: 0,
  });
  slide2.addText(
    "なお、本提案では SNS、サイト、営業資料、採用広報、イベント導線、問い合わせフォーム、社内共有導線、更新体制、分析観点、今後の展開可能性までを一度に説明しており、かなり多くの論点を入れているため、読み手によっては何が重要なのかが掴みにくい可能性があります。",
    {
      x: 0.54,
      y: 4.36,
      w: 12.1,
      h: 1.16,
      fontFace: FONT,
      fontSize: 11,
      color: COLORS.black,
      margin: 0,
    }
  );

  const slide3 = pptx.addSlide();
  addChrome(slide3, "施策案", "見出しと本文の整合やフォント不整合が見えやすいようにしたサンプル");
  addCard(slide3, {
    x: 0.48,
    y: 1.2,
    w: 4.0,
    h: 4.9,
    title: "SNS",
    body:
      "・投稿の軸を整理する\n・保存される情報を入れる\n・世界観もちゃんと見せる\n・まずはやってみる\n・月次で改善していく予定です",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  addCard(slide3, {
    x: 4.72,
    y: 1.2,
    w: 4.0,
    h: 4.9,
    title: "WEB",
    body:
      "・TOP で価値を伝える\n・導線を整理する\n・フォーム改善\n・FAQ追加\n・成果計測環境の再整理\n・まずは導線改善を優先",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
    bodyFont: "Times New Roman",
    bodySize: 13,
  });
  addCard(slide3, {
    x: 8.96,
    y: 1.2,
    w: 3.84,
    h: 4.9,
    title: "営業資料",
    body:
      "・提案の切り口を統一\n・案件ごとに少しカスタマイズ\n・話しやすい構成にしておく\n・結論は最後にまとめる",
    fill: COLORS.paleRed,
    accent: COLORS.red,
    titleFont: "Courier New",
    titleSize: 16,
  });
  slide3.addText("※急ぎで追記したメモ", {
    x: 8.98,
    y: 5.64,
    w: 2.9,
    h: 0.18,
    fontFace: "Arial Black",
    fontSize: 11,
    color: COLORS.orange,
    margin: 0,
  });

  const slide4 = pptx.addSlide();
  addChrome(slide4, "まとめ", "1 スライド 1 メッセージと訴求の弱さを確認するためのサンプル");
  slide4.addText("まとめ", {
    x: 0.56,
    y: 1.3,
    w: 1.6,
    h: 0.24,
    fontFace: FONT_BOLD,
    fontSize: 18,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  slide4.addText(
    "いろいろ課題はありますが、全体的には良くなる余地があり、今後の運用やサイト改善、営業資料再整理などをまとめてやることによって、ブランド理解や問い合わせ、社内共有などにも良い影響が出る可能性があるため、前向きに検討いただけますと幸いです。",
    {
      x: 0.56,
      y: 1.86,
      w: 11.9,
      h: 0.92,
      fontFace: FONT,
      fontSize: 12,
      color: COLORS.black,
      margin: 0,
    }
  );
  slide4.addText("で、結局最優先はどれなのかは別途会話しながら決める想定です。", {
    x: 0.56,
    y: 3.08,
    w: 7.2,
    h: 0.24,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.black,
    margin: 0,
  });

  return {
    pptx,
    fileName: path.join(OUTPUT_DIR, "LUTWIYO_AIチェック_01_総合チェック用NGサンプル.pptx"),
  };
}

function buildToneCheckDeck() {
  const pptx = createDeck("LUTWIYO AIチェック 話し言葉・書き言葉混在用NGサンプル");

  addCover(
    pptx.addSlide(),
    "文体混在チェック用 NG サンプル",
    "LUTWIYO AIチェック テストケース",
    "話し言葉・書き言葉・語尾のぶれを意図的に混在"
  );

  const slide2 = pptx.addSlide();
  addChrome(slide2, "企画の狙い", "口語と書き言葉の混在が分かりやすい文章を配置");
  addCard(slide2, {
    x: 0.48,
    y: 1.2,
    w: 12.32,
    h: 5.08,
    title: "説明文",
    body:
      "今回の企画では、まず見た人に『なんか良さそう』と思ってもらうことが大事です。一方で、社内説明にも耐えうる整理された構成にする必要があります。\n\nそのため、世界観だけを押し出すのではなく、ちゃんと何が変わるのかを明示していく予定です。とはいえ、あまり固すぎると読まれないので、そのへんのバランスも見ながら進めていければと思います。\n\n最終的には、提案の温度感が伝わる資料に仕上げたいと考えてます。",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });

  const slide3 = pptx.addSlide();
  addChrome(slide3, "スライド本文サンプル", "文末のぶれ、軽い口語、説明不足が混ざるサンプル");
  addCard(slide3, {
    x: 0.48,
    y: 1.2,
    w: 5.9,
    h: 5.0,
    title: "文章 A",
    body:
      "・最初に価値が分かる見せ方にします\n・読み手が迷わないよう整理。\n・このへんは図にした方がよさそう\n・社内でも説明しやすい状態を目指していく",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });
  addCard(slide3, {
    x: 6.62,
    y: 1.2,
    w: 6.18,
    h: 5.0,
    title: "文章 B",
    body:
      "本施策により、訴求の起点を明確化する。\nまた、見せ方をちゃんと整えることで、比較検討時の納得感も高めたいです。\nその結果、問い合わせだけでなく、その後の会話も進めやすくなる想定。",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });

  const slide4 = pptx.addSlide();
  addChrome(slide4, "短文チェック", "個別文章チェックにそのまま貼りやすい短文を並べたサンプル");
  [
    "まずはこの3案でいこうと思います。",
    "貴社における判断負荷の軽減を目的とする。",
    "このへんの説明は、次回もう少しちゃんと詰めます。",
    "導線設計を再整理し、比較しやすい情報構造へ改める予定です。",
    "結局どこが強みなの？となりづらい見せ方にする。",
  ].forEach((text, index) => {
    slide4.addText(text, {
      x: 0.72,
      y: 1.34 + index * 0.86,
      w: 11.6,
      h: 0.28,
      fontFace: FONT,
      fontSize: 14,
      color: COLORS.black,
      margin: 0,
    });
  });

  return {
    pptx,
    fileName: path.join(OUTPUT_DIR, "LUTWIYO_AIチェック_02_話し言葉書き言葉混在用NGサンプル.pptx"),
  };
}

function buildBrushUpDeck() {
  const pptx = createDeck("LUTWIYO AIチェック ブラッシュアップ壁打ち用サンプル");

  addCover(
    pptx.addSlide(),
    "ブラッシュアップ壁打ち用 サンプル",
    "LUTWIYO AIチェック テストケース",
    "構成の弱さ・見出しの甘さ・訴求ぼやけを再現"
  );

  const slide2 = pptx.addSlide();
  addChrome(slide2, "概要", "見出しが弱く、提案の価値が見えづらい構成サンプル");
  addCard(slide2, {
    x: 0.48,
    y: 1.2,
    w: 12.32,
    h: 4.9,
    title: "概要",
    body:
      "今回のご相談に対して、いくつかの施策を組み合わせて進めていく方向を想定しています。SNS、サイト、営業資料、社内説明、運用フローなど複数の観点が関係するため、広い視点で全体最適を目指すのがよさそうです。\n\nただ、どこから着手するかはまだ検討中であり、まずは方向性を揃えながら、必要に応じて優先順位を決める予定です。",
    fill: COLORS.paleBlue,
    accent: COLORS.blue,
  });

  const slide3 = pptx.addSlide();
  addChrome(slide3, "詳細", "論点が多く、1スライド1メッセージになっていないサンプル");
  addCard(slide3, {
    x: 0.48,
    y: 1.2,
    w: 3.9,
    h: 5.0,
    title: "施策案 1",
    body: "SNS運用、発信トーン整理、投稿テーマ設計、制作フロー、撮影方針、分析観点の整理などを含む",
    fill: COLORS.paleRed,
    accent: COLORS.red,
  });
  addCard(slide3, {
    x: 4.7,
    y: 1.2,
    w: 3.9,
    h: 5.0,
    title: "施策案 2",
    body: "サイト導線の改善、訴求の整理、フォーム改善、FAQ再設計、回遊導線の見直しなどを含む",
    fill: COLORS.paleYellow,
    accent: COLORS.yellow,
  });
  addCard(slide3, {
    x: 8.92,
    y: 1.2,
    w: 3.9,
    h: 5.0,
    title: "施策案 3",
    body: "営業資料の構造整理、話し方の統一、社内共有観点、比較しやすい資料づくりなどを含む",
    fill: COLORS.paleGreen,
    accent: COLORS.green,
  });

  const slide4 = pptx.addSlide();
  addChrome(slide4, "まとめ", "代替見出しや図解化提案が出やすいサンプル");
  slide4.addText("結論として、いろいろ整えると良くなる。", {
    x: 0.54,
    y: 1.34,
    w: 6.2,
    h: 0.28,
    fontFace: FONT_BOLD,
    fontSize: 18,
    bold: true,
    color: COLORS.black,
    margin: 0,
  });
  slide4.addText(
    "現状は複数の課題が重なっているため、全部つながっていると捉えることが大事です。そのうえで、どの施策を先に見せると納得感が出るのか、どの説明順なら社内共有しやすいのか、どこを図で見せるべきか、という観点でブラッシュアップしていきたいです。",
    {
      x: 0.54,
      y: 1.92,
      w: 12.02,
      h: 1.08,
      fontFace: FONT,
      fontSize: 11,
      color: COLORS.black,
      margin: 0,
    }
  );
  slide4.addText("まだ提案の核がひと目で伝わらないので、見出しから再設計したい。", {
    x: 0.54,
    y: 3.3,
    w: 7.8,
    h: 0.24,
    fontFace: FONT,
    fontSize: 14,
    color: COLORS.black,
    margin: 0,
  });

  return {
    pptx,
    fileName: path.join(OUTPUT_DIR, "LUTWIYO_AIチェック_03_ブラッシュアップ壁打ち用サンプル.pptx"),
  };
}

async function writeDeck(deck) {
  await deck.pptx.writeFile({ fileName: deck.fileName });
  console.log(`Wrote ${deck.fileName}`);
}

async function main() {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  const decks = [buildOverallReviewDeck(), buildToneCheckDeck(), buildBrushUpDeck()];
  for (const deck of decks) {
    await writeDeck(deck);
  }
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
