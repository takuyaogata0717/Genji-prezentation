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
  slide.addText(String(n).padStart(2, "0"), {
    x: W - 1.0, y: H - 0.55, w: 0.7, h: 0.35,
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

// ---------- Slide 1: Title ----------
{
  const s = darkSlide();
  s.addText("1008 → 2026", {
    x: 0.9, y: 2.55, w: 11.5, h: 1.6,
    fontFace: FONT, fontSize: 66, bold: true, color: KINARI, margin: 0, charSpacing: 1,
  });
  s.addText("千年、生き続ける物語。", {
    x: 0.95, y: 3.95, w: 11.0, h: 0.9,
    fontFace: FONT, fontSize: 26, color: CRIMSON, margin: 0,
  });
  s.addText("『源氏物語』はなぜ千年生き残ったのか", {
    x: 0.95, y: 0.7, w: 11.0, h: 0.5,
    fontFace: FONT, fontSize: 15, color: MUTED, margin: 0, charSpacing: 1,
  });
  s.addText("メディア・イノベーションの歴史から未来を考える", {
    x: 0.95, y: 6.55, w: 11.0, h: 0.5,
    fontFace: FONT, fontSize: 12, color: MUTED, margin: 0,
  });
  pageNumber(s, 1);
  s.addNotes(
    "みなさん、こんにちは。今日お話しするのは、今から1000年以上前の平安時代に書かれた『源氏物語』が、なぜ2026年の今も読まれ、アニメになり、AIの話題にまで登場するのか、というテーマです。"
  );
}

// ---------- Slide 2: The Question ----------
{
  const s = darkSlide();
  tagPill(s, "今日の問い", { x: 0.95, y: 1.6, w: 2.4, fill: CRIMSON });
  s.addText("文化は、なぜ\n千年生き残るのか？", {
    x: 0.9, y: 2.5, w: 11.2, h: 2.6,
    fontFace: FONT, fontSize: 46, bold: true, color: KINARI, margin: 0, lineSpacingMultiple: 1.2,
  });
  s.addText("そしてAI時代の文化創造へ、どんな示唆を与えてくれるのか。", {
    x: 0.95, y: 5.3, w: 11.0, h: 0.6,
    fontFace: FONT, fontSize: 16, italic: true, color: MUTED, margin: 0,
  });
  pageNumber(s, 2);
  s.addNotes(
    "私が今日みなさんと一緒に考えたいのは、「源氏物語ってすごい作品だよね」という感想ではありません。もっと大きな問いです。「文化は、どんなイノベーションを繰り返すことで、千年間も生き残るのか」。そしてその原理は、私たちがこれから迎えるAI時代の文化創造にも、何かヒントをくれるはずです。"
  );
}

// ---------- Slide 3: 写本 ----------
eraContentSlide(3, {
  tag: "平安時代・1008年頃",
  titleLines: "写本\n手で、広がる。",
  message: "手で書き写すことが、最初の「拡散装置」だった。",
  facts: [
    ["史実", "1008年『紫式部日記』に、物語の冊子作りの記述。"],
    ["史実", "一条天皇へ献上の清書本は、翌年の内裏火災で焼失(諸説)。"],
  ],
  sealChar: "写",
  notes:
    "まず【史実】から確認します。『源氏物語』が文献上初めて登場するのは1008年、紫式部が仕えていた中宮彰子のもとで、物語の冊子作りが行われたという記録です。当時は印刷技術がありませんでしたから、物語は「写本」、つまり人の手で書き写すことでしか広まりませんでした。実は、一条天皇に献上された豪華な清書本は、その翌年の内裏の火災で失われてしまったと考えられています。原本が残っていないのに、物語だけが生き残った。これが最初の不思議です。",
});

// ---------- Slide 4: 絵巻 ----------
eraContentSlide(4, {
  tag: "平安末期・12世紀",
  titleLines: "絵巻\n読む物語が、見る物語に。",
  message: "「読む」という体験を「見る」という体験に翻訳した。",
  facts: [
    ["史実", "12世紀成立、現存最古の物語絵巻とされる。"],
    ["史実", "徳川美術館・五島美術館に伝わる国宝。"],
  ],
  sealChar: "絵",
  sealFill: AOMIDORI,
  notes:
    "次に平安末期、12世紀に「源氏物語絵巻」が生まれます。文字だけだった物語が、絵として「見る物語」に変わった瞬間です。現存する日本最古の物語絵巻とされ、現在は徳川美術館と五島美術館に伝わっています。ここで起きたイノベーションは、「読む」という体験を「見る」という体験に翻訳したことです。",
});

// ---------- Slide 5: 能 ----------
eraContentSlide(5, {
  tag: "室町時代",
  titleLines: "能「葵上」\n物語が、身体を得る。",
  message: "物語が「演じられる身体」と「舞台」を獲得した。",
  facts: [
    ["史実", "源氏物語「葵」巻を翻案、世阿弥期に整えられたとされる。"],
    ["史実", "六条御息所の生霊など、原作と異なる独自の脚色。"],
  ],
  sealChar: "能",
  notes:
    "中世になると、今度は能の世界に入ります。「葵上」という能の演目は、源氏物語の「葵」の巻を題材にしていますが、実は原作をそのまま演じているわけではありません。六条御息所の生霊が正妻・葵上を苦しめるという設定を借りながら、能独自の登場人物や演出を加えて、まったく新しい劇的世界を作っています。つまり、物語が「身体」と「舞台」というメディアを獲得したのです。",
});

// ---------- Slide 6: 版本 ----------
eraContentSlide(6, {
  tag: "江戸時代",
  titleLines: "版本\n一冊が、千冊になる。",
  message: "手写しから「大量複製」へ、読者層が町人へ拡大した。",
  facts: [
    ["史実", "版本・注釈書・パロディ(見立て)が普及。"],
    ["考察", "読者層が貴族から武家・町人へ拡大。"],
  ],
  sealChar: "版",
  sealFill: AOMIDORI,
  notes:
    "江戸時代には出版文化が花開き、源氏物語は版本として大量に複製されるようになります。貴族だけのものだった物語が、より広い読者層に届くようになった時代です。",
});

// ---------- Slide 7: 現代語訳 ----------
eraContentSlide(7, {
  tag: "明治〜昭和初期",
  titleLines: "現代語訳\n古語の壁を、超える。",
  message: "古語の壁を超える「国内翻訳」が新しい読者を作った。",
  facts: [
    ["史実", "与謝野晶子・谷崎潤一郎・円地文子・瀬戸内寂聴らが現代語訳。"],
  ],
  sealChar: "訳",
  notes:
    "近代に入ると、今度は「翻訳」という発明が起きます。古語で書かれた源氏物語は、多くの現代人にとってそのままでは読めません。与謝野晶子や谷崎潤一郎といった作家たちが現代語訳を手がけ、新しい読者を生み出しました。",
});

// ---------- Slide 8: 海外翻訳 ----------
eraContentSlide(8, {
  tag: "1925〜2001年",
  titleLines: "海外翻訳\n世界文学になる。",
  message: "日本語の外に出て、異文化間の「翻訳可能性」を証明した。",
  facts: [
    ["史実", "Waley(1925-33)・Seidensticker(1976)・Tyler(2001)の英訳。"],
  ],
  sealChar: "英",
  sealFill: AOMIDORI,
  notes:
    "さらに20世紀には、アーサー・ウェイリー、エドワード・サイデンステッカー、ロイヤル・タイラーらによる英訳が登場し、源氏物語は日本語の外に出て「世界文学」になりました。",
});

// ---------- Slide 9: 映画・漫画・アニメ ----------
eraContentSlide(9, {
  tag: "昭和〜平成",
  titleLines: "映画・漫画・アニメ\n大衆の物語になる。",
  message: "「読む」から「観る」大衆文化へ、若年層に浸透した。",
  facts: [
    ["史実", "複数回の映画化、大和和紀『あさきゆめみし』などの漫画化。"],
    ["考察", "アニメ化により、より多く・より若い読者に浸透。"],
  ],
  sealChar: "衆",
  notes:
    "戦後から現代にかけては、映画化、そして大和和紀の漫画『あさきゆめみし』のような作品、アニメ化を通じて、源氏物語はより多くの、より若い読者に届くようになります。",
});

// ---------- Slide 10: デジタルアーカイブ ----------
eraContentSlide(10, {
  tag: "平成〜令和",
  titleLines: "デジタルアーカイブ\n秘蔵が、公共財になる。",
  message: "限られた研究者だけのものが、誰でも見られる公共財になる。",
  facts: [
    ["史実", "国文学研究資料館・国立国会図書館等が古典籍デジタル化を推進。"],
    ["考察", "具体的な公開範囲は機関ごとに異なり、要最新確認。"],
  ],
  sealChar: "蔵",
  sealFill: AOMIDORI,
  notes:
    "今、国文学研究資料館などの機関が古典籍のデジタル化を進めており、かつては限られた研究者しか見られなかった写本の画像が、誰でもインターネットで見られる時代になりつつあります。",
});

// ---------- Slide 11: 生成AI ----------
eraContentSlide(11, {
  tag: "2020年代〜",
  titleLines: "生成AI\n次の書き手は、誰か。",
  message: "AIが「新しい書き手」「新しい読者」になろうとしている。",
  facts: [
    ["考察", "現代語訳支援・対話型鑑賞・多言語同時翻訳の可能性。"],
  ],
  sealChar: "AI",
  notes:
    "生成AIは今、古典の現代語訳を助けたり、対話形式で物語を鑑賞する新しい体験を作ったりし始めています。もしかしたら、AIは源氏物語にとって「次の写本」であり「次の絵巻」なのかもしれません。",
});

// ---------- Slide 12: メディア変遷図まとめ ----------
{
  const s = lightSlide();
  tagPill(s, "まとめ", { x: 0.7, y: 0.6, w: 2.0, fill: SUMI });
  s.addText("15の姿に変わっても、\n同じ物語であり続けた。", {
    x: 0.7, y: 1.15, w: 11.9, h: 1.6,
    fontFace: FONT, fontSize: 32, bold: true, color: SUMI, margin: 0, lineSpacingMultiple: 1.2,
  });

  const nodes = [
    ["写本", "写本"], ["絵巻", "絵巻"], ["能", "能"], ["版本", "版本"],
    ["翻訳", "翻訳"], ["映画", "映画"], ["電子", "デジタル"], ["AI", "AI"],
  ];
  const nodeD = 1.05;
  const usableW = 11.9;
  const gap = (usableW - nodes.length * nodeD) / (nodes.length - 1);
  const yLine = 3.9;
  const startX = 0.7;

  // connecting line
  s.addShape("line", {
    x: startX + nodeD / 2, y: yLine + nodeD / 2, w: usableW - nodeD, h: 0,
    line: { color: MUTED, width: 1.5, dashType: "dash" },
  });

  nodes.forEach(([sealText, label], i) => {
    const x = startX + i * (nodeD + gap);
    const fill = i % 2 === 0 ? CRIMSON : AOMIDORI;
    seal(s, sealText, {
      x, y: yLine, d: nodeD, fill, fontSize: sealText.length > 1 ? 24 : 34,
    });
    s.addText(label, {
      x: x - 0.35, y: yLine + nodeD + 0.12, w: nodeD + 0.7, h: 0.5,
      align: "center", fontFace: FONT, fontSize: 12, bold: true, color: SUMI, margin: 0,
    });
  });

  s.addText("写本 → 絵巻 → 能 → 版本 → 翻訳 → 映画 → デジタル → AI", {
    x: 0.7, y: 5.85, w: 11.9, h: 0.5,
    align: "center", fontFace: FONT, fontSize: 13, italic: true, color: MUTED, margin: 0,
  });

  pageNumber(s, 12);
  s.addNotes(
    "ここまでの流れを図にまとめると、こうなります。写本、絵巻、能、版本、現代語訳、海外翻訳、映画、漫画、アニメ、デジタルアーカイブ——実に多くの姿に形を変えながら、物語そのものは変わらず生き続けてきました。"
  );
}

// ---------- Slide 13: 5つの要素 ----------
{
  const s = lightSlide();
  tagPill(s, "考察", { x: 0.7, y: 0.6, w: 1.6, fill: AOMIDORI });
  s.addText("生き残りの5要素", {
    x: 0.7, y: 1.15, w: 11.9, h: 1.0,
    fontFace: FONT, fontSize: 34, bold: true, color: SUMI, margin: 0,
  });
  s.addText("生き残った文化には、共通の型が繰り返し現れる。", {
    x: 0.7, y: 2.05, w: 11.9, h: 0.5,
    fontFace: FONT, fontSize: 15, italic: true, color: AOMIDORI, margin: 0,
  });

  const items = [
    ["翻", "翻訳", "言葉や形式の壁を超える"],
    ["編", "再編集", "新しいメディアに合わせて作り直す"],
    ["教", "教育", "学校や注釈を通じて次世代へ渡す"],
    ["共", "共同体", "愛好者・研究者が支え続ける"],
    ["録", "記録媒体", "写本から紙、デジタルへ"],
  ];
  const colW = 2.28, gap = 0.15;
  const startX = 0.7;
  items.forEach(([ch, label, desc], i) => {
    const x = startX + i * (colW + gap);
    const fill = [CRIMSON, AOMIDORI, SUMI, CRIMSON, AOMIDORI][i];
    seal(s, ch, { x: x + colW / 2 - 0.55, y: 2.85, d: 1.1, fill, fontSize: 32 });
    s.addText(label, {
      x, y: 4.15, w: colW, h: 0.5, align: "center",
      fontFace: FONT, fontSize: 18, bold: true, color: SUMI, margin: 0,
    });
    s.addText(desc, {
      x, y: 4.65, w: colW, h: 1.3, align: "center",
      fontFace: FONT, fontSize: 12, color: MUTED, margin: 0, lineSpacingMultiple: 1.2,
    });
  });

  pageNumber(s, 13);
  s.addNotes(
    "ここで【考察】として、私が見出した共通の型をお伝えします。生き残った文化には、5つの要素が繰り返し現れます。翻訳(言葉や形式の壁を超える)、再編集(新しいメディアに合わせて作り直す)、教育(学校や注釈を通じて次世代に手渡す)、共同体(愛好者や研究者が支え続ける)、そして記録媒体(写本から紙、デジタルへ)です。"
  );
}

// ---------- Slide 14: 現代との比較 ----------
{
  const s = lightSlide();
  tagPill(s, "比較", { x: 0.7, y: 0.6, w: 1.6, fill: SUMI });
  s.addText("あなたが今日使っているものと、\n同じ構造。", {
    x: 0.7, y: 1.15, w: 11.9, h: 1.5,
    fontFace: FONT, fontSize: 30, bold: true, color: SUMI, margin: 0, lineSpacingMultiple: 1.2,
  });

  const rows = [
    ["写本", "SNS", "拡散・共有という構造が共通"],
    ["絵巻", "YouTube", "テキストを視覚・時系列で再構成"],
    ["注釈書", "Wikipedia", "原典を後世の読者へ解説・体系化"],
  ];
  let ry = 3.15;
  rows.forEach(([src, mod, desc]) => {
    const cardW = 3.1, cardH = 0.95;
    // source card
    s.addShape("roundRect", { x: 0.7, y: ry, w: cardW, h: cardH, rectRadius: 0.08, fill: { color: SUMI }, line: { type: "none" } });
    s.addText(src, { x: 0.7, y: ry, w: cardW, h: cardH, align: "center", valign: "middle", fontFace: FONT, fontSize: 20, bold: true, color: KINARI, margin: 0 });
    // arrow
    s.addShape("rightArrow", { x: 4.05, y: ry + cardH / 2 - 0.15, w: 0.7, h: 0.3, fill: { color: MUTED }, line: { type: "none" } });
    // modern card
    s.addShape("roundRect", { x: 4.95, y: ry, w: cardW, h: cardH, rectRadius: 0.08, fill: { color: CRIMSON }, line: { type: "none" } });
    s.addText(mod, { x: 4.95, y: ry, w: cardW, h: cardH, align: "center", valign: "middle", fontFace: FONT, fontSize: 20, bold: true, color: KINARI, margin: 0 });
    // description
    s.addText(desc, { x: 8.3, y: ry, w: 4.3, h: cardH, valign: "middle", fontFace: FONT, fontSize: 13.5, color: SUMI, margin: 0, lineSpacingMultiple: 1.15 });
    ry += 1.25;
  });

  pageNumber(s, 14);
  s.addNotes(
    "これは実は、今の私たちの生活とも重なります。写本はSNSでの拡散に、絵巻はYouTubeのような映像文化に、注釈書はWikipediaに、たとえることができます。"
  );
}

// ---------- Slide 15: Closing ----------
{
  const s = darkSlide();
  tagPill(s, "結論", { x: 0.95, y: 1.15, w: 2.0, fill: CRIMSON });
  s.addText("文化は、\n与えられ続けることで生きる。", {
    x: 0.9, y: 2.0, w: 11.3, h: 2.6,
    fontFace: FONT, fontSize: 40, bold: true, color: KINARI, margin: 0, lineSpacingMultiple: 1.25,
  });
  s.addText("メディア・翻訳・再編集・教育・共同体によって、\n何度も新しい価値を与えられることで、文化は生き残る。", {
    x: 0.95, y: 4.55, w: 11.0, h: 1.0,
    fontFace: FONT, fontSize: 15, color: MUTED, margin: 0, lineSpacingMultiple: 1.3,
  });
  s.addText("そしてAI時代も、その原理は変わらない。", {
    x: 0.95, y: 5.7, w: 11.0, h: 0.6,
    fontFace: FONT, fontSize: 18, italic: true, color: CRIMSON, margin: 0,
  });
  s.addText("ご清聴ありがとうございました", {
    x: 0.95, y: 6.75, w: 11.0, h: 0.4,
    fontFace: FONT, fontSize: 11, color: MUTED, margin: 0,
  });
  pageNumber(s, 15);
  s.addNotes(
    "最後に、AI時代への示唆です。生成AIは今、古典の現代語訳を助けたり、対話形式で物語を鑑賞する新しい体験を作ったりし始めています。今日、みなさんに持ち帰ってほしいメッセージは一つです。文化は、メディア・翻訳・再編集・教育・共同体によって、何度も新しい価値を与えられることで生き残る。そしてAI時代も、その原理は変わりません。ご清聴ありがとうございました。"
  );
}

pres.writeFile({ fileName: "/home/user/Genji-prezentation/源氏物語はなぜ千年生き残ったのか.pptx" }).then(() => {
  console.log("done");
});
