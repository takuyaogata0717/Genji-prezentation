const pptxgen = require("pptxgenjs");

const SUMI = "1A1A1A";
const KINARI = "F7F3EA";
const CRIMSON = "C0392B";
const AOMIDORI = "2E5E4E";
const WHITE = "FFFFFF";
const MUTED = "8A8578";

const FONT = "IPAGothic";

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.defineLayout({ name: "WIDE", width: 13.333, height: 7.5 });
pres.layout = "WIDE";

const W = 13.333;
const H = 7.5;

function pageNumber(slide, n) {
  slide.addText(String(n).padStart(2, "0") + " / 12", {
    x: W - 1.4, y: H - 0.55, w: 1.1, h: 0.35,
    fontFace: FONT, fontSize: 10, color: MUTED, align: "right", margin: 0,
  });
}

function darkSlide() {
  const s = pres.addSlide();
  s.background = { color: SUMI };
  return s;
}

function lightSlide() {
  const s = pres.addSlide();
  s.background = { color: KINARI };
  return s;
}

// seal (hanko-style circle) with a character inside
function seal(slide, char, opts) {
  const { x, y, d = 2.3, fill = CRIMSON, fontSize = 64, textColor = KINARI } = opts;
  slide.addShape("ellipse", { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" } });
  slide.addText(char, {
    x, y, w: d, h: d, align: "center", valign: "middle",
    fontFace: FONT, fontSize, bold: true, color: textColor, margin: 0,
  });
}

function tagPill(slide, text, opts) {
  const { x, y, w = 2.3, h = 0.42, fill = SUMI, color = KINARI, fontSize = 12 } = opts;
  slide.addShape("roundRect", { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { type: "none" } });
  slide.addText(text, {
    x, y, w, h, align: "center", valign: "middle",
    fontFace: FONT, fontSize, bold: true, color, margin: 0, charSpacing: 1,
  });
}

// small fact row with 史実/考察 chip + text
function factRow(slide, x, y, w, kind, text) {
  const chipW = 0.78, chipH = 0.34;
  const fill = kind === "史実" ? SUMI : AOMIDORI;
  slide.addShape("roundRect", { x, y, w: chipW, h: chipH, rectRadius: 0.06, fill: { color: fill }, line: { type: "none" } });
  slide.addText(kind, {
    x, y, w: chipW, h: chipH, align: "center", valign: "middle",
    fontFace: FONT, fontSize: 10, bold: true, color: KINARI, margin: 0,
  });
  slide.addText(text, {
    x: x + chipW + 0.22, y: y - 0.05, w: w - chipW - 0.22, h: 0.5,
    fontFace: FONT, fontSize: 13.5, color: SUMI, valign: "middle", margin: 0, lineSpacingMultiple: 1.05,
  });
}

function eraContentSlide(n, { tag, titleLines, message, facts, sealChar, sealFill, notes }) {
  const s = lightSlide();

  tagPill(s, tag, { x: 0.7, y: 0.6, w: 2.6, fill: CRIMSON });

  s.addText(titleLines, {
    x: 0.7, y: 1.35, w: 7.4, h: 1.9,
    fontFace: FONT, fontSize: 40, bold: true, color: SUMI, margin: 0, lineSpacingMultiple: 1.15,
  });

  s.addText(message, {
    x: 0.7, y: 3.25, w: 7.6, h: 0.6,
    fontFace: FONT, fontSize: 16.5, italic: true, color: AOMIDORI, margin: 0,
  });

  seal(s, sealChar, { x: 9.9, y: 1.5, d: 2.35, fill: sealFill || CRIMSON });

  let fy = 4.55;
  facts.forEach(([kind, text]) => {
    factRow(s, 0.7, fy, 11.9, kind, text);
    fy += 0.72;
  });

  pageNumber(s, n);
  if (notes) s.addNotes(notes);
  return s;
}

// ================= Slide 1: Hook =================
{
  const s = darkSlide();
  tagPill(s, "0:00 — フック", { x: 0.95, y: 0.7, w: 2.4, fill: CRIMSON });
  s.addText("紫式部が書いた文字は、\n一字も残っていない。", {
    x: 0.9, y: 2.5, w: 11.5, h: 2.7,
    fontFace: FONT, fontSize: 44, bold: true, color: KINARI, margin: 0, lineSpacingMultiple: 1.25,
  });
  s.addText("原本ゼロ。それでも物語は、1000年、生き続けている。", {
    x: 0.95, y: 5.55, w: 11.0, h: 0.6,
    fontFace: FONT, fontSize: 17, italic: true, color: MUTED, margin: 0,
  });
  pageNumber(s, 1);
  s.addNotes(
    "「紫式部が書いた文字は、一字も残っていません。」ここから始めます。彼女の直筆はおろか、生きている間に作られたはずの清書本さえ、今は存在しません。1009年、宮中の火災で失われたと考えられています。普通なら、そこで終わる話です。原本が消えた物語は、消えるはずです。ところが『源氏物語』は消えませんでした。"
  );
}

// ================= Slide 2: 1008→2026 =================
{
  const s = darkSlide();
  s.addText("1008 → 2026", {
    x: 0.9, y: 1.5, w: 11.5, h: 1.5,
    fontFace: FONT, fontSize: 60, bold: true, color: KINARI, margin: 0, charSpacing: 1,
  });
  s.addText("原本 0　×　メディア 10以上　×　時間 1000年以上", {
    x: 0.95, y: 3.05, w: 11.2, h: 0.8,
    fontFace: FONT, fontSize: 22, color: CRIMSON, margin: 0, bold: true,
  });
  s.addText("これは、源氏物語がいかに素晴らしいか、という話ではありません。", {
    x: 0.95, y: 4.15, w: 11.0, h: 0.6,
    fontFace: FONT, fontSize: 16, italic: true, color: MUTED, margin: 0,
  });
  s.addText("これは、イノベーション研究です。", {
    x: 0.95, y: 4.85, w: 11.0, h: 0.6,
    fontFace: FONT, fontSize: 18, bold: true, color: KINARI, margin: 0,
  });
  pageNumber(s, 2);
  s.addNotes(
    "それどころか、写本になり、絵巻になり、能になり、版本になり、現代語訳になり、英訳になり、映画になり、漫画になり、アニメになり、デジタルアーカイブになり、いま生成AIの話題にまで登場しています。原本ゼロ、メディア数十、時間にして1000年以上。今日私が話したいのは、この作品がいかに素晴らしいか、ではありません。"
  );
}

// ================= Slide 3: 本当の問い =================
{
  const s = darkSlide();
  tagPill(s, "本当の問い", { x: 0.95, y: 1.1, w: 2.4, fill: CRIMSON });
  s.addText("「生き残る」とは、\n何をし続けることなのか。", {
    x: 0.9, y: 2.0, w: 11.4, h: 2.3,
    fontFace: FONT, fontSize: 42, bold: true, color: KINARI, margin: 0, lineSpacingMultiple: 1.2,
  });
  s.addText("イノベーションとは、新しさを生む力ではない。\n「何を変え、何を変えないかを決め続ける力」である。", {
    x: 0.95, y: 4.6, w: 11.2, h: 1.3,
    fontFace: FONT, fontSize: 20, italic: true, color: AOMIDORI, margin: 0, lineSpacingMultiple: 1.3, bold: true,
  });
  pageNumber(s, 3);
  s.addNotes(
    "今日の問いは、これです。「生き残る」とは、いったい何をし続けることなのか。何かが1000年生き残るとき、そこには必ず「変え続けたもの」と「変えなかったもの」があります。その境界線を引き続ける力こそが、私は「イノベーション」の正体だと考えています。今日はこの1点を、源氏物語という1000年分のデータを使って検証します。"
  );
}

// ================= Slide 4: 1000年を60秒で =================
{
  const s = lightSlide();
  tagPill(s, "1:10 — 圧縮モンタージュ", { x: 0.7, y: 0.6, w: 2.9, fill: SUMI });
  s.addText("1000年を、60秒で。", {
    x: 0.7, y: 1.15, w: 11.9, h: 1.0,
    fontFace: FONT, fontSize: 34, bold: true, color: SUMI, margin: 0,
  });

  const nodes = [
    ["写", "写本", "1008〜"], ["絵", "絵巻", "12c〜"], ["能", "能", "室町〜"], ["版", "版本", "江戸〜"],
    ["訳", "翻訳", "明治〜"], ["映", "映像", "昭和〜"], ["蔵", "デジタル", "平成〜"], ["AI", "生成AI", "2020s〜"],
  ];
  const nodeD = 1.15;
  const usableW = 11.9;
  const gap = (usableW - nodes.length * nodeD) / (nodes.length - 1);
  const yLine = 3.3;
  const startX = 0.7;

  s.addShape("line", {
    x: startX + nodeD / 2, y: yLine + nodeD / 2, w: usableW - nodeD, h: 0,
    line: { color: MUTED, width: 1.5, dashType: "dash" },
  });

  nodes.forEach(([sealText, label, era], i) => {
    const x = startX + i * (nodeD + gap);
    const fill = i % 2 === 0 ? CRIMSON : AOMIDORI;
    seal(s, sealText, { x, y: yLine, d: nodeD, fill, fontSize: sealText.length > 1 ? 22 : 32 });
    s.addText(label, {
      x: x - 0.4, y: yLine + nodeD + 0.1, w: nodeD + 0.8, h: 0.4,
      align: "center", fontFace: FONT, fontSize: 13, bold: true, color: SUMI, margin: 0,
    });
    s.addText(era, {
      x: x - 0.4, y: yLine + nodeD + 0.5, w: nodeD + 0.8, h: 0.35,
      align: "center", fontFace: FONT, fontSize: 10.5, color: MUTED, margin: 0,
    });
  });

  s.addText("止まったことは、一度もない。", {
    x: 0.7, y: 5.9, w: 11.9, h: 0.6,
    align: "center", fontFace: FONT, fontSize: 18, italic: true, color: CRIMSON, margin: 0, bold: true,
  });

  pageNumber(s, 4);
  s.addNotes(
    "まず、1000年を60秒で駆け抜けます。1008年、写本。12世紀、絵巻――読む物語が見る物語になります。室町、能――物語が身体と舞台を手に入れます。江戸、版本――一冊が千冊になります。明治、現代語訳。20世紀、英訳――日本語の外に出ます。戦後、映画・漫画・アニメ。平成、デジタルアーカイブ。そして2020年代、生成AI。止まったことは一度もありません。"
  );
}

// ================= Slide 5: ケース1 原本消失 =================
eraContentSlide(5, {
  tag: "ケース① 平安時代",
  titleLines: "原本は燃えた。\n物語は、死ななかった。",
  message: "生き残ったのは「モノ」ではなく、「型」だった。",
  facts: [
    ["史実", "一条天皇へ献上の清書本は、翌年の内裏火災で焼失したとされる(諸説)。"],
    ["考察", "構造・人物関係という「型」が複数の写本に分散していたため、全体は死ななかった。"],
  ],
  sealChar: "写",
  notes:
    "ここで3つだけ、深掘りします。1つ目。原本は燃えて消えました。でも物語は死ななかった。ここからわかるのは、生き残ったのは「モノ」ではなく「型」だったということです。物語の構造、人物関係、和歌のやり取り――この「型」さえ複数の写本に分散して残っていれば、どれか1冊が消えても全体は死にません。",
});

// ================= Slide 6: ケース2 能の誤読 =================
eraContentSlide(6, {
  tag: "ケース② 室町時代",
  titleLines: "忠実な再現ではなく、\n大胆な誤読が観客を作った。",
  message: "能「葵上」は原作に忠実ではない。だからこそ新しい観客を得た。",
  facts: [
    ["史実", "「葵」巻を翻案。六条御息所の生霊など、原作にない独自の脚色。"],
    ["考察", "忠実さより「大胆な誤読」の方が、新しいメディアの観客を連れてきた。"],
  ],
  sealChar: "能",
  sealFill: AOMIDORI,
  notes:
    "2つ目。室町時代の能「葵上」。これは源氏物語の「葵」の巻を題材にしていますが、実は原作に忠実ではありません。生霊が正妻を苦しめるという設定を誇張し、原作にいない登場人物まで加えています。つまり「大胆な誤読」です。忠実な再現ではなく、大胆な誤読の方が、能という新しい観客を連れてきました。",
});

// ================= Slide 7: ケース3 江戸の複製 =================
eraContentSlide(7, {
  tag: "ケース③ 江戸時代",
  titleLines: "一冊が、千冊になる。\n技術だけでは、説明できない。",
  message: "識字・出版・流通・制度――すべてが同時に動いて初めて起きた。",
  facts: [
    ["史実", "版本・注釈書・パロディ(見立て)が普及。読者は貴族から武家・町人へ。"],
    ["考察", "版木という技術単体ではなく、貸本・識字率・出版という商売が同時に変化した。"],
  ],
  sealChar: "版",
  notes:
    "3つ目。江戸時代、版本による大量複製です。手で写すしかなかった物語が、版木で何百部、何千部と刷られるようになる。読者は貴族から武家、町人へ広がります。ここで起きたのは技術革新だけではありません。識字率、出版という商売、貸本という流通、そして「読む」という行為そのものの民主化です。",
});

// ================= Slide 8: 核心 6つの法則 =================
{
  const s = lightSlide();
  tagPill(s, "核心", { x: 0.7, y: 0.55, w: 1.6, fill: CRIMSON });
  s.addText("20の法則から選んだ、6つ。", {
    x: 0.7, y: 1.05, w: 11.9, h: 0.9,
    fontFace: FONT, fontSize: 30, bold: true, color: SUMI, margin: 0,
  });
  s.addText("基準は3つ：常識に反すること／反証できること／他分野に転用できること。", {
    x: 0.7, y: 1.85, w: 11.9, h: 0.5,
    fontFace: FONT, fontSize: 13.5, italic: true, color: AOMIDORI, margin: 0,
  });

  const laws = [
    ["1", "保存でなく、翻訳。", "文化は保存されるのではなく、翻訳されることで生き残る。"],
    ["2", "モノでなく、型。", "オリジナルは消えてよい。生き残るのは「型」である。"],
    ["3", "未完成であり続ける。", "解釈の余地を失った古典から、死んでいく。"],
    ["4", "真の革新者は二次創作者。", "歴史を変えるのは原作者ではなく、作り変えた者。"],
    ["5", "唯一の正解は、文化を弱める。", "複数の解釈が競争し合うことで、文化は強くなる。"],
    ["6", "驚きを、再生産できるか。", "耐久性の正体は、毎世代への「発見」の再生産力。"],
  ];
  const colW = 3.85, rowH = 1.55, gapX = 0.15, gapY = 0.18;
  const startX = 0.7, startY = 2.55;
  laws.forEach(([num, title, desc], i) => {
    const col = i % 3, row = Math.floor(i / 3);
    const x = startX + col * (colW + gapX);
    const y = startY + row * (rowH + gapY);
    s.addShape("roundRect", { x, y, w: colW, h: rowH, rectRadius: 0.06, fill: { color: WHITE }, line: { color: MUTED, width: 0.5 } });
    seal(s, num, { x: x + 0.18, y: y + 0.18, d: 0.55, fill: i % 2 === 0 ? CRIMSON : AOMIDORI, fontSize: 20 });
    s.addText(title, {
      x: x + 0.9, y: y + 0.15, w: colW - 1.05, h: 0.65,
      fontFace: FONT, fontSize: 15.5, bold: true, color: SUMI, margin: 0, valign: "top", lineSpacingMultiple: 1.05,
    });
    s.addText(desc, {
      x: x + 0.18, y: y + 0.85, w: colW - 0.36, h: 0.62,
      fontFace: FONT, fontSize: 10.5, color: MUTED, margin: 0, lineSpacingMultiple: 1.1,
    });
  });

  pageNumber(s, 8);
  s.addNotes(
    "この3つの事例を含む受容史全体から、私は20の法則を抽出しました。今日はその中から、最も応用範囲が広い6つだけをお見せします。1つ目、文化は保存されるのではなく、翻訳されることで生き残る。2つ目、オリジナルは消えてよい。生き残るのは「モノ」ではなく「型」である。3つ目、生き残る作品は常に「未完成」として扱われる。解釈の余地を失った古典から死んでいきます。4つ目、歴史上の真のイノベーターは原作者ではなく、それを勝手に作り変えた二次創作者です。5つ目、唯一の正解訳は文化を弱める。複数の解釈が競争し合うことで文化は強くなります。6つ目、耐久性の正体は保存技術ではなく、毎世代、新しい読者に「発見される驚き」を再生産できるかどうかです。"
  );
}

// ================= Slide 9: 他分野への照射 =================
{
  const s = lightSlide();
  tagPill(s, "検証", { x: 0.7, y: 0.55, w: 1.6, fill: SUMI });
  s.addText("あなたが今日も使っているものに、\n同じ法則が動いている。", {
    x: 0.7, y: 1.1, w: 11.9, h: 1.5,
    fontFace: FONT, fontSize: 28, bold: true, color: SUMI, margin: 0, lineSpacingMultiple: 1.2,
  });

  const items = [
    ["Apple", "法則2・6", "iPhoneという「モノ」でなく、iOSという「型」を守り続けている。"],
    ["Wikipedia", "法則3・1", "「完成させない」ことを設計原理にした、唯一の百科事典。"],
    ["Netflix", "法則5", "同じIPを複数形態で競わせ、単一の決定版に頼らず寿命を延ばす。"],
    ["Nintendo / YouTube", "法則4", "真の革新者は公式チームでなく、実況者・二次創作者である。"],
    ["ChatGPT", "法則6／リスク", "仲介者として難解さの死因を防ぐ。一方、唯一の正解への収斂は法則5と緊張関係にある。"],
  ];
  let cy = 2.85;
  items.forEach(([name, law, desc]) => {
    s.addShape("roundRect", { x: 0.7, y: cy, w: 2.4, h: 0.78, rectRadius: 0.07, fill: { color: SUMI }, line: { type: "none" } });
    s.addText(name, { x: 0.7, y: cy, w: 2.4, h: 0.78, align: "center", valign: "middle", fontFace: FONT, fontSize: 15, bold: true, color: KINARI, margin: 0 });
    s.addShape("roundRect", { x: 3.25, y: cy, w: 1.15, h: 0.78, rectRadius: 0.07, fill: { color: CRIMSON }, line: { type: "none" } });
    s.addText(law, { x: 3.25, y: cy, w: 1.15, h: 0.78, align: "center", valign: "middle", fontFace: FONT, fontSize: 12, bold: true, color: KINARI, margin: 0 });
    s.addText(desc, { x: 4.6, y: cy, w: 8.0, h: 0.78, valign: "middle", fontFace: FONT, fontSize: 13, color: SUMI, margin: 0, lineSpacingMultiple: 1.1 });
    cy += 0.92;
  });

  pageNumber(s, 9);
  s.addNotes(
    "これは源氏物語だけの話でしょうか。試しに、みなさんが毎日使っているものに当てはめてみます。Appleは、iPhoneという「モノ」を守っているのではなく、iOSという「型」を守っています。ホームボタンが消えてもFace IDが来ても、「触れば分かる」という体験の型は変えません。Wikipediaは「未完成であり続ける」ことを設計原理にした、唯一の百科事典です。Netflixは、DVD郵送という死んだメディアの物流網の上に、ストリーミングを接木してスタートしました。任天堂やYouTubeの本当のイノベーターは、公式チームだけでなく実況者やクリエイターという二次創作者です。そしてChatGPTは、専門知識への「対話的な仲介者」として、難解さという死因を防ぐ役割を果たし始めています。"
  );
}

// ================= Slide 10: 進化の加速 =================
{
  const s = lightSlide();
  tagPill(s, "歴史比較", { x: 0.7, y: 0.55, w: 1.8, fill: AOMIDORI });
  s.addText("大衆化までの時間は、\n桁違いに短縮している。", {
    x: 0.7, y: 1.1, w: 11.9, h: 1.4,
    fontFace: FONT, fontSize: 30, bold: true, color: SUMI, margin: 0, lineSpacingMultiple: 1.2,
  });

  const bars = [
    ["源氏物語", 600, CRIMSON],
    ["活版印刷", 125, AOMIDORI],
    ["インターネット", 22, SUMI],
    ["生成AI", 3, CRIMSON],
  ];
  const maxLog = Math.log10(600);
  const scale = 8.8 / maxLog;
  let by = 2.85;
  bars.forEach(([label, years, color]) => {
    const barW = Math.max(0.5, Math.log10(years) * scale);
    s.addText(label, {
      x: 0.7, y: by, w: 2.1, h: 0.55, valign: "middle",
      fontFace: FONT, fontSize: 15, bold: true, color: SUMI, margin: 0,
    });
    s.addShape("roundRect", { x: 2.9, y: by + 0.05, w: barW, h: 0.45, rectRadius: 0.05, fill: { color }, line: { type: "none" } });
    s.addText(`約${years}年`, {
      x: 2.9 + barW + 0.15, y: by, w: 1.6, h: 0.55, valign: "middle",
      fontFace: FONT, fontSize: 14, bold: true, color: MUTED, margin: 0,
    });
    by += 0.85;
  });

  s.addText("保存の主体も変わった――寺社・国家(数百年の時間軸)から、四半期決算の民間企業へ。", {
    x: 0.7, y: 6.45, w: 11.9, h: 0.6,
    fontFace: FONT, fontSize: 13.5, italic: true, color: AOMIDORI, margin: 0,
  });

  pageNumber(s, 10);
  s.addNotes(
    "では、この進化のパターンは、いつの時代も同じ速さで起きたのでしょうか。源氏物語が貴族の物語から庶民の物語になるまで、約600年かかりました。活版印刷が一部の教会・知識人のものから庶民のものになるまで、約100年から150年。インターネットが軍事・学術ネットワークから一般家庭に届くまで、約20年。そして生成AIが専門家の道具から世界中の日常道具になるまで、わずか数年。大衆化までの時間は、桁違いに短縮し続けています。同時に、それを保存する主体も変わりました。源氏物語は寺社や国が長い時間軸で守りましたが、生成AIを保存しているのは四半期決算で動く民間企業です。"
  );
}

// ================= Slide 11: AI時代への示唆 =================
{
  const s = darkSlide();
  tagPill(s, "AI時代への示唆", { x: 0.95, y: 0.75, w: 2.6, fill: CRIMSON });
  s.addText("「唯一の正解」は、\n文化の寿命を縮める。", {
    x: 0.9, y: 1.7, w: 11.4, h: 2.0,
    fontFace: FONT, fontSize: 38, bold: true, color: KINARI, margin: 0, lineSpacingMultiple: 1.2,
  });
  s.addText("源氏物語には「決定版」がなかった。写本ごとに違う本文、訳者ごとに違う解釈――\nそのバラつきこそが、1000年生きた理由だった。", {
    x: 0.95, y: 3.85, w: 11.2, h: 1.1,
    fontFace: FONT, fontSize: 16, color: MUTED, margin: 0, lineSpacingMultiple: 1.35,
  });
  s.addText("AI時代に文化が起こすべきイノベーションは、\n便利な唯一の答えを作ることではなく、複数の解釈が競争し続ける仕組みを設計し直すことだ。", {
    x: 0.95, y: 5.3, w: 11.2, h: 1.2,
    fontFace: FONT, fontSize: 17, italic: true, color: CRIMSON, bold: true, margin: 0, lineSpacingMultiple: 1.3,
  });
  pageNumber(s, 11);
  s.addNotes(
    "ここにAI時代への示唆があります。源氏物語が1000年生きられた理由の一つは、「唯一の正解」が存在しなかったことです。写本ごとに違う本文、翻訳者ごとに違う解釈――このバラつきこそが生命力でした。もしAIが、あらゆる問いに対して「最も洗練された一つの答え」だけを返し続けたら、私たちの文化は逆に、バラつきを失い、寿命を縮めるかもしれません。AI時代に文化が起こすべきイノベーションは、もっと便利な唯一の答えを作ることではなく、あえて複数の解釈が共存し、競争し続ける仕組みを、意図的に設計し直すことだと、私は考えています。"
  );
}

// ================= Slide 12: Closing =================
{
  const s = darkSlide();
  tagPill(s, "結論", { x: 0.95, y: 1.0, w: 2.0, fill: CRIMSON });
  s.addText("イノベーションとは、\n何を変え、何を変えないかを\n決め続ける力である。", {
    x: 0.9, y: 1.85, w: 11.4, h: 3.0,
    fontFace: FONT, fontSize: 36, bold: true, color: KINARI, margin: 0, lineSpacingMultiple: 1.3,
  });
  s.addText("源氏物語は、物語という「型」を変えないまま、\nそれを運ぶ「メディア」だけを1000年間、変え続けてきた。", {
    x: 0.95, y: 5.05, w: 11.0, h: 0.9,
    fontFace: FONT, fontSize: 15, color: MUTED, margin: 0, lineSpacingMultiple: 1.3,
  });
  s.addText("それは、何を変え、何を守ろうとしているのか。", {
    x: 0.95, y: 6.0, w: 11.0, h: 0.55,
    fontFace: FONT, fontSize: 17, italic: true, color: AOMIDORI, margin: 0,
  });
  s.addText("ご清聴ありがとうございました", {
    x: 0.95, y: 6.85, w: 11.0, h: 0.4,
    fontFace: FONT, fontSize: 11, color: MUTED, margin: 0,
  });
  pageNumber(s, 12);
  s.addNotes(
    "最後にまとめます。イノベーションとは、新しいものを生み出す力ではありません。何を変え、何を変えないかを、決め続ける力です。源氏物語は、物語という「型」を変えないまま、それを運ぶ「メディア」だけを1000年間、変え続けてきました。みなさんが明日出会うどんな技術、どんなサービスも、この問いから逃れられません。それは、何を変え、何を守ろうとしているのか。ご清聴ありがとうございました。"
  );
}

pres.writeFile({ fileName: "/home/user/Genji-prezentation/源氏物語はなぜ千年生き残ったのか.pptx" }).then(() => {
  console.log("done");
});
