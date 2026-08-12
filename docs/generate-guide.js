const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  LevelFormat, PageBreak, convertMillimetersToTwip
} = require('docx');

const JP = 'Hiragino Kaku Gothic ProN';
const MONO = 'Menlo';

const ORANGE = 'C25A18';
const CYAN = '1B7F86';
const GREY = '555C66';
const DARK = '1E232A';
const HDRBG = 'EDEFF2';
const ACCBG = 'FBF3E9';

// --- ページ設定（A4・余白20mm）---
const MARGIN = convertMillimetersToTwip(20);
const CONTENT_W = convertMillimetersToTwip(210) - MARGIN * 2; // ≈ 9639 DXA

/* ---------- 段落ヘルパ ---------- */
function p(text, opt = {}) {
  const runs = Array.isArray(text) ? text : [new TextRun({ text: String(text), font: opt.font || JP, size: opt.size || 20, color: opt.color, bold: opt.bold })];
  return new Paragraph({
    children: runs,
    alignment: opt.align,
    spacing: { before: opt.before != null ? opt.before : 60, after: opt.after != null ? opt.after : 60, line: opt.line || 300 },
    indent: opt.indent,
    border: opt.border,
    keepNext: opt.keepNext,
  });
}
function t(text, o = {}) {
  return new TextRun({ text: String(text), font: o.mono ? MONO : JP, size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color, highlight: o.highlight });
}
function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [t(text, { size: 30, bold: true, color: DARK })],
    spacing: { before: 400, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: ORANGE, space: 6 } },
    keepNext: true,
  });
}
function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [t(text, { size: 23, bold: true, color: ORANGE })],
    spacing: { before: 280, after: 100 },
    keepNext: true,
  });
}
function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    children: [t(text, { size: 21, bold: true, color: CYAN })],
    spacing: { before: 200, after: 70 },
    keepNext: true,
  });
}
function bullet(runs, level = 0) {
  return new Paragraph({
    children: Array.isArray(runs) ? runs : [t(runs)],
    numbering: { reference: 'dot', level },
    spacing: { before: 40, after: 40, line: 290 },
  });
}
// 章ごとに 1. から振り直すため、リストごとに別インスタンスを使う
let LI = 0;
const startList = () => { LI += 1; };
function num(runs, level = 0) {
  return new Paragraph({
    children: Array.isArray(runs) ? runs : [t(runs)],
    numbering: { reference: 'steps', level, instance: LI },
    spacing: { before: 50, after: 50, line: 290 },
  });
}
function note(title, body) {
  return new Table({
    columnWidths: [CONTENT_W],
    width: { size: CONTENT_W, type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: 'E0C9A8' },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: 'E0C9A8' },
      left: { style: BorderStyle.SINGLE, size: 18, color: ORANGE },
      right: { style: BorderStyle.SINGLE, size: 4, color: 'E0C9A8' },
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    },
    rows: [new TableRow({
      children: [new TableCell({
        width: { size: CONTENT_W, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill: ACCBG },
        margins: { top: 120, bottom: 120, left: 180, right: 180 },
        children: [
          p([t(title, { bold: true, size: 19, color: ORANGE })], { before: 0, after: 40 }),
          ...body.map((b) => p(Array.isArray(b) ? b : [t(b, { size: 19 })], { before: 0, after: 0 })),
        ],
      })],
    })],
  });
}

/* ---------- 表ヘルパ ---------- */
function table(widths, header, rows, opt = {}) {
  const mk = (children, o = {}) => new TableCell({
    width: { size: o.w, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: o.fill || 'FFFFFF' },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    verticalAlign: 'center',
    children,
  });
  const headRow = new TableRow({
    tableHeader: true,
    children: header.map((htxt, i) => mk([p([t(htxt, { bold: true, size: 19, color: DARK })], { before: 0, after: 0, line: 260 })], { w: widths[i], fill: HDRBG })),
  });
  const bodyRows = rows.map((r, ri) => new TableRow({
    children: r.map((c, i) => mk(
      (Array.isArray(c) ? c : [c]).map((line, li) =>
        p(Array.isArray(line) ? line : [t(line, { size: 19, mono: opt.mono && i === 0 })], { before: 0, after: 0, line: 260 })),
      { w: widths[i], fill: ri % 2 ? 'F7F8FA' : 'FFFFFF' },
    )),
  }));
  return new Table({
    columnWidths: widths,
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 6, color: 'B9C0CA' },
      bottom: { style: BorderStyle.SINGLE, size: 6, color: 'B9C0CA' },
      left: { style: BorderStyle.SINGLE, size: 6, color: 'B9C0CA' },
      right: { style: BorderStyle.SINGLE, size: 6, color: 'B9C0CA' },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: 'D6DAE0' },
      insideVertical: { style: BorderStyle.SINGLE, size: 4, color: 'D6DAE0' },
    },
    rows: [headRow, ...bodyRows],
  });
}
const gap = (n) => new Paragraph({ children: [], spacing: { before: 0, after: n || 120 } });

/* ============================================================
   本文
   ============================================================ */
const W = CONTENT_W;
const body = [];

/* --- 表紙 --- */
body.push(new Paragraph({ children: [], spacing: { after: 1400 } }));
body.push(p([t('TW-1  TWEAK SYNTH', { size: 52, bold: true, color: DARK })], { align: AlignmentType.CENTER, after: 80 }));
body.push(p([t('シーケンサー操作ガイド', { size: 30, bold: true, color: ORANGE })], { align: AlignmentType.CENTER, after: 40 }));
body.push(p([t('64ステップ・シーケンサー ／ モーションREC ／ アルペジエーター', { size: 19, color: GREY })], { align: AlignmentType.CENTER, after: 900 }));
body.push(p([t('https://fumiakim.github.io/tw1-synth/', { size: 19, color: CYAN, mono: true })], { align: AlignmentType.CENTER, after: 200 }));
body.push(p([t('ブラウザだけで動くアナログ・モノシンセ・シミュレーター', { size: 18, color: GREY })], { align: AlignmentType.CENTER, after: 0 }));
body.push(new Paragraph({ children: [new PageBreak()] }));

/* --- 目次 --- */
body.push(h1('目次'));
const toc = [
  ['1.', 'シーケンサーとは / 画面の場所'],
  ['2.', '再生と停止 — まずは鳴らしてみる'],
  ['3.', 'ステップ入力の3つの方法'],
  ['4.', 'ACCENT / TIE / SLIDE — 打ち込みの表情づけ'],
  ['5.', 'パターンの長さと4ページ（最大64ステップ）'],
  ['6.', 'RATE・GATE・SWING・TRANS'],
  ['7.', 'パターン A〜D の使い分け'],
  ['8.', 'モーションREC — ツマミの動きを記録する'],
  ['9.', 'アルペジエーターとの違い・併用'],
  ['10.', '保存と書き出し'],
  ['11.', 'キーボードショートカット一覧'],
  ['12.', '作例：アシッド・ベースラインを作る'],
  ['13.', '困ったときは'],
];
toc.forEach(([n, s]) => body.push(p([t(n + '  ', { bold: true, color: ORANGE, size: 20 }), t(s, { size: 20 })], { before: 30, after: 30 })));

/* --- 1 --- */
body.push(h1('1. シーケンサーとは / 画面の場所'));
body.push(p('シーケンサーは「弾いた演奏を覚えさせる装置」ではなく、ステップ（マス目）にひとつずつ音程を置いていく打ち込み装置です。TW-1 のシーケンサーは 1980年代のアナログ・シーケンサーと同じ考え方で作られていて、置いた音が等間隔に、指定したテンポで繰り返し再生されます。'));
body.push(p('画面のまん中より少し下、ツマミの並んだパネルの真下がシーケンサー部です。上から順に次の3段になっています。'));
body.push(gap(60));
body.push(table([1500, 8139], ['段', '内容'], [
  ['上段', 'PATTERN（A〜D）／ PAGE（1〜4）と LEN ／ RATE・GATE・SWING・TRANS ／ STEP REC・MOTION などのボタン'],
  ['中段', '16個のステップ・パッド。ここに音程を置いていきます'],
  ['下段', '選択中のステップを編集するボタン（ON/OFF・ACCENT・TIE・SLIDE・NOTE・OCT ほか）'],
]));
body.push(gap(120));
body.push(h3('ステップ・パッドの見方'));
body.push(p('1つのパッドが1ステップです。パッドに表示されている情報は次のとおりです。'));
body.push(gap(60));
body.push(table([2100, 7539], ['表示', '意味'], [
  ['左上の小さな数字', 'ステップ番号（1〜64）'],
  ['中央の文字', 'そのステップの音程（例：C2 = 低いド）。休符のときは「—」'],
  ['オレンジ色に光る', 'そのステップに音が入っている（ON）'],
  ['暗いまま', '休符（OFF）。何も鳴りません'],
  ['水色の枠', '編集対象として選択中'],
  ['白く明るく光る', 'いま再生中のステップ'],
  ['右上の小さな点', '赤=ACCENT ／ 水色=TIE ／ 紫=SLIDE ／ 緑=モーション記録あり'],
]));
body.push(gap(120));
body.push(note('パッドの操作は2種類だけ', [
  [t('クリック', { bold: true, size: 19 }), t('   … そのステップを「編集対象」として選ぶ（水色の枠がつく）', { size: 19 })],
  [t('ダブルクリック', { bold: true, size: 19 }), t('   … そのステップの ON / OFF（音を出す／休符）を切り替える', { size: 19 })],
]));

/* --- 2 --- */
body.push(h1('2. 再生と停止 — まずは鳴らしてみる'));
body.push(p('初期状態ではパターン A にアシッド・ベースのフレーズが入っています。まず鳴らして、シーケンサーの動きを確認しましょう。'));
startList();
body.push(num([t('画面を一度クリックして音を有効にします（最初の「CLICK TO START」）。')]));
body.push(num([t('画面上部の ', {}), t('▶ PLAY', { bold: true }), t(' を押します。'), t('キーボードの ', {}), t('Space', { mono: true, bold: true }), t(' キーでも同じです。')]));
body.push(num([t('パッドが左から順に白く光り、音が鳴ります。もう一度押すと停止します。')]));
body.push(p([t('テンポは PLAY の右にある '), t('TEMPO', { bold: true }), t(' の数値欄で変えられます。数字を直接入力するほか、'), t('TAP', { bold: true }), t(' ボタンを曲に合わせて2回以上叩くと、その速さがテンポになります（タップテンポ）。')]));
body.push(gap(60));
body.push(note('音が出ないときは', [
  '・画面を一度クリックしましたか？ ブラウザは最初のクリックまで音を鳴らせない仕様です。',
  '・パネル右端 REVERB / OUT の VOLUME が下がっていませんか？',
  '・パッドがすべて暗い（全部休符）状態ではありませんか？',
]));

/* --- 3 --- */
body.push(h1('3. ステップ入力の3つの方法'));
body.push(p('音程の入力方法は3通りあります。慣れてきたら「方法B（STEP REC）」がいちばん速く打ち込めます。'));

body.push(h2('方法A：パッドを選んでボタンで動かす'));
startList();
body.push(num([t('入力したいパッドを ', {}), t('クリック', { bold: true }), t('（水色の枠がつきます）')]));
body.push(num([t('下段の ', {}), t('NOTE − / ＋', { bold: true }), t(' で半音ずつ、'), t('OCT − / ＋', { bold: true }), t(' で1オクターブずつ音程を動かします')]));
body.push(num([t('動かすたびに音が鳴って確認できます。そのステップは自動的に ON になります')]));
body.push(p([t('休符にしたいときは '), t('REST', { bold: true }), t(' を押します（そのステップが OFF になり、選択が次へ進みます）。ステップの内容をまるごと消したいときは '), t('CLR STEP', { bold: true }), t(' です。')]));

body.push(h2('方法B：STEP REC で鍵盤から入れる（おすすめ）'));
startList();
body.push(num([t('入力を始めたいパッドをクリックして選択します')]));
body.push(num([t('上段の ', {}), t('STEP REC', { bold: true }), t(' ボタンを押して赤く点灯させます')]));
body.push(num([t('画面下の鍵盤、または PC キーボード（', {}), t('Z S X D C V G B H N J M', { mono: true, bold: true }), t('）で音を弾きます')]));
body.push(num([t('弾いた音程がステップに入り、選択が自動的に次のステップへ進みます。続けて弾けばどんどん入力できます')]));
body.push(num([t('休符を入れたいところでは ', {}), t('REST', { bold: true }), t(' を押します')]));
body.push(num([t('入力が終わったら ', {}), t('STEP REC', { bold: true }), t(' をもう一度押して消灯させます')]));
body.push(gap(60));
body.push(note('STEP REC 中の注意', [
  'STEP REC が点灯している間は、鍵盤を弾いても「入力」になるだけで通常の演奏はできません。演奏に戻るときは必ず消灯させてください。',
  '再生しながらでも入力できます（リアルタイムに音が差し替わります）。',
]));

body.push(h2('方法C：ランダム生成から作る'));
body.push(p([t('上段の '), t('RND SEQ', { bold: true }), t(' を押すと、マイナー・ペンタトニックの音階でフレーズが自動生成されます。ACCENT・TIE・SLIDE も一緒にばらまかれるので、そこから気に入らない部分だけを方法A・Bで直していくと、ゼロから打ち込むより速く形になります。')]));
body.push(p([t('パターンを白紙に戻したいときは '), t('CLEAR', { bold: true }), t(' を押します（確認ダイアログが出ます）。')]));

/* --- 4 --- */
body.push(h1('4. ACCENT / TIE / SLIDE — 打ち込みの表情づけ'));
body.push(p('この3つが、単調な連打を「フレーズ」に変える要です。編集したいパッドを選んでから、下段のボタンで切り替えます。もう一度押すと解除されます。'));
body.push(gap(60));
body.push(table([1500, 1100, 7039], ['機能', '目印', '効果と使いどころ'], [
  ['ACCENT', '赤い点', 'そのステップだけ強く鳴ります。音量が上がり、フィルターも少し開くので、粒立ちのよい「アタマ」を作れます。4ステップに1回など、拍のアタマに置くとノリが出ます。'],
  ['TIE', '水色の点', '前のステップの音を切らずに、そのまま伸ばします。音の長さを2倍・3倍にしたいときに使います。TIE を付けたステップは自動的に ON になります。'],
  ['SLIDE', '紫の点', '前の音程から滑らかにつながります（ポルタメント）。TB-303 的な「ニュイーン」という動きになり、アシッド・ベースの決め手になります。'],
]));
body.push(gap(120));
body.push(note('TIE と SLIDE の違い', [
  'TIE は「音を切らない」（発音しなおさない）。SLIDE は「発音しなおすが、ピッチを滑らせる」。',
  '両方を同じステップに付けると、音を伸ばしたまま音程だけが滑るという表現になります。',
  'SLIDE の滑らかさは VCO セクションの PORTA（ポルタメント）ツマミでも調整できます。',
]));

/* --- 5 --- */
body.push(h1('5. パターンの長さと4ページ（最大64ステップ）'));
body.push(p('画面に見えているのは16ステップですが、パターンは最大64ステップまで作れます。'));
body.push(gap(60));
body.push(table([1400, 8239], ['項目', '説明'], [
  ['PAGE 1〜4', '表示するステップの範囲を切り替えます。1=ステップ1〜16、2=17〜32、3=33〜48、4=49〜64。再生中は再生位置に合わせて自動でページが切り替わります。'],
  ['LEN', 'パターンの長さ（何ステップで先頭に戻るか）を 1〜64 で指定します。初期値は 16 です。'],
]));
body.push(gap(120));
body.push(p([t('LEN で指定した長さを超えるパッドは、うすく暗く表示されます（再生されません）。たとえば LEN を 12 にすると 3拍子っぽい変則的なループになり、'), t('LEN を 15 や 7 などにすると、ドラムと組み合わせたときにフレーズが少しずつズレていくポリリズムが作れます。')]));

/* --- 6 --- */
body.push(h1('6. RATE・GATE・SWING・TRANS'));
body.push(p('上段の中ほどにある、シーケンサー全体にかかる4つの設定です。'));
body.push(gap(60));
body.push(table([1400, 8239], ['設定', '説明'], [
  ['RATE', '1ステップの長さ。1/4（4分音符）〜1/32（32分音符）から選びます。1/8T・1/16T は3連符です。初期値は 1/16。テンポを変えずに倍速・半速にしたいときはここを使います。'],
  ['GATE', '1音の長さ（発音時間）。左に回すとスタッカート気味、右に回すと隣の音とつながるくらい長くなります。TIE を使わずに全体の歯切れを調整したいときに。'],
  ['SWING', '偶数番目のステップを後ろにずらして、ハネたリズムにします。0 で機械的、右に回すほどシャッフル感が強くなります。'],
  ['TRANS', 'パターン全体を半音単位で移調します（−24〜+24半音）。打ち込みを変えずにキーだけ変えたいときに使います。'],
]));

/* --- 7 --- */
body.push(h1('7. パターン A〜D の使い分け'));
body.push(p([t('パターンは A・B・C・D の4つを同時に持てます。ボタンを押すとその場で切り替わり、再生中でも切り替えられます（次の小節を待たず、すぐに切り替わります）。')]));
body.push(bullet('A＝Aメロ、B＝サビ、C＝ブレイク… のように場面ごとに作っておき、演奏中に押して展開を作る'));
body.push(bullet('A を作ってから B に少しだけ違うバリエーションを打ち込み、交互に切り替える'));
body.push(bullet('LEN の違うパターンを用意しておき、切り替えでリズムの印象を変える'));
body.push(gap(60));
body.push(note('注意', [
  'CLEAR（パターン消去）と RND SEQ（ランダム生成）は、いま選ばれているパターンにだけ効きます。',
  '4つのパターンは EXPORT でまとめて1つのファイルに保存されます（第10章）。',
]));

/* --- 8 --- */
body.push(h1('8. モーションREC — ツマミの動きを記録する'));
body.push(p('TW-1 のいちばん面白い機能です。再生しながらツマミを動かすと、その動きが「ステップごとの値」として記録され、次のループから自動的に再現されます。フィルターがうねるフレーズや、途中でエンベロープが変わる展開を、手を離しても繰り返させることができます。'));

body.push(h2('記録のしかた'));
startList();
body.push(num([t('シーケンサーを再生します（', {}), t('▶ PLAY', { bold: true }), t('）')]));
body.push(num([t('上段の ', {}), t('MOTION', { bold: true }), t(' ボタンを押して緑に点灯させます')]));
body.push(num([t('再生を聴きながら、記録したいツマミ（例：VCF の ', {}), t('CUTOFF', { bold: true }), t('）をゆっくり動かします')]));
body.push(num([t('動かした瞬間に再生されていたステップに、その値が書き込まれます。パッドの右上に', {}), t('緑の点', { bold: true, color: '2E7D32' }), t('が付きます')]));
body.push(num([t('1周したら ', {}), t('MOTION', { bold: true }), t(' を消灯させます。以降、そのツマミは記録どおりに自動で動きます')]));

body.push(h2('消しかた'));
body.push(p([t('上段の '), t('CLR MOT', { bold: true }), t(' を押すと、そのパターンに記録されたモーションがすべて消えます（音程やACCENT等は残ります）。特定のステップだけ消したいときは、そのパッドを選んで '), t('CLR STEP', { bold: true }), t(' を押します（ただしそのステップの音程も一緒に消えます）。')]));

body.push(h2('仕組みと注意点'));
body.push(bullet('記録されるのは「動かした瞬間の値」1点だけです。連続したなめらかな軌跡ではなく、ステップごとに値が切り替わる階段状の変化になります。これは往年のハードウェアと同じ挙動で、独特の質感になります。'));
body.push(bullet('値は次にモーションが書かれたステップに来るまで保持されます。ステップ3に「カットオフ低め」、ステップ11に「カットオフ高め」を記録すれば、3〜10は低いまま、11〜2は高いまま、という2段階の変化になります。'));
body.push(bullet('フェーダー・ノブであればどれでも記録できます（カットオフ、レゾナンス、ディケイ、PWM、ディレイMIX など）。'));
body.push(bullet('再生を停止すると、ツマミは再生前の値に戻ります。 モーションで音色が上書きされたまま残ることはありません。'));
body.push(gap(60));
body.push(note('よく効くモーション記録の対象', [
  '・VCF の CUTOFF … いちばん効果がわかりやすい。フレーズの起伏になります',
  '・VCF の RESO … 特定のステップだけ「キュン」と鳴らす',
  '・ENV の DECAY … 短い音と長い音を混ぜてリズムに変化をつける',
  '・SOURCE MIXER の SUB / NOISE … 途中で音色そのものを差し替える',
]));

/* --- 9 --- */
body.push(h1('9. アルペジエーターとの違い・併用'));
body.push(p('アルペジエーター（ARPEGGIATOR セクション）は、押さえた鍵盤の音を自動的に順番に鳴らす機能です。シーケンサーとは別の仕組みで、同時に動かすこともできます。'));
body.push(gap(60));
body.push(table([2200, 3719, 3720], ['', 'シーケンサー', 'アルペジエーター'], [
  ['音の決め方', '事前にステップへ打ち込む', '押さえている鍵盤から自動生成'],
  ['演奏中の操作', '不要（放っておいても鳴る）', '鍵盤を押さえ続ける必要がある（HOLD で保持可）'],
  ['テンポ', '共通の TEMPO と RATE', '共通の TEMPO と、ARP 側の RATE'],
  ['向いている用途', 'ベースライン、決まったリフ', 'コードを分散させた伴奏、上モノ'],
]));
body.push(gap(120));
body.push(p([t('ARP を ON にしている間は、鍵盤を弾いても単音では鳴らず、アルペジオになります。通常の演奏に戻すときは ARP を OFF にしてください。シーケンサーを再生しながら ARP で上のパートを重ねる、といった使い方もできます（ただし発音数は4声までなので、片方の音が途切れることがあります）。')]));

/* --- 10 --- */
body.push(h1('10. 保存と書き出し'));
body.push(gap(40));
body.push(table([1700, 7939], ['機能', '内容'], [
  ['SAVE', '現在の音色をブラウザ内（このパソコンのこのブラウザ）に保存します。名前を付けると、PRESET のリストの USER 欄に追加されます。※音色のみで、シーケンス・パターンは含まれません。'],
  ['EXPORT', '音色と4つのパターンをまとめて JSON ファイル（tw1-patch.json）として書き出します。バックアップや、他のパソコンへ持っていくときに使います。'],
  ['IMPORT', '書き出した JSON ファイルを読み込みます。音色もパターンもまとめて復元されます。'],
]));
body.push(gap(120));
body.push(note('作ったフレーズを残したいときは EXPORT', [
  'ブラウザの履歴やサイトデータを消すと SAVE した音色は失われます。大事なパターンは EXPORT でファイルとして保存しておいてください。',
]));

/* --- 11 --- */
body.push(h1('11. キーボードショートカット一覧'));
body.push(gap(40));
body.push(table([2400, 7239], ['キー', '動作'], [
  ['Space', 'シーケンサーの再生 / 停止'],
  ['← / →', '編集するステップを1つ前 / 次へ移動'],
  ['Shift + ← / →', '鍵盤のオクターブを下げる / 上げる'],
  ['Z S X D C V G B H N J M , L . ; /', '鍵盤（下のオクターブ）'],
  ['Q 2 W 3 E R 5 T 6 Y 7 U I', '鍵盤（上のオクターブ）'],
  ['Esc', '鳴っている音をすべて止める（パニック）'],
  ['?', 'ヘルプを表示'],
], { mono: true }));
body.push(gap(120));
body.push(h3('ツマミ・フェーダーの共通操作'));
body.push(bullet('上下にドラッグ／マウスホイールで値を変える'));
body.push(bullet([t('Shift', { mono: true, bold: true }), t(' を押しながらだと微調整になる')]));
body.push(bullet('ダブルクリックで初期値に戻る'));

/* --- 12 --- */
body.push(h1('12. 作例：アシッド・ベースラインを作る'));
body.push(p('第1章〜第8章の内容を使って、実際に1つフレーズを作ってみましょう。所要 5分程度です。'));
startList();
body.push(num([t('上部の PRESET から ', {}), t('ACID BASS', { bold: true }), t(' を選びます（音色の下ごしらえが済みます）')]));
body.push(num([t('PATTERN の ', {}), t('B', { bold: true }), t(' を選び、'), t('CLEAR', { bold: true }), t(' で白紙にします')]));
body.push(num([t('LEN が 16、RATE が 1/16 になっていることを確認します')]));
body.push(num([t('ステップ1をクリック → ', {}), t('STEP REC', { bold: true }), t(' を点灯 → 鍵盤で16音ぶん弾いて入力します。同じ音（ルート）を多めに、ときどき5度や1オクターブ上を混ぜるとベースらしくなります')]));
body.push(num([t('STEP REC を消灯し、', {}), t('▶ PLAY', { bold: true }), t(' で聴いてみます')]));
body.push(num([t('ステップ 1・5・9・13 を選んで ', {}), t('ACCENT', { bold: true }), t(' を付けます（拍のアタマが立ちます）')]));
body.push(num([t('音程が跳ねているステップを2〜3か所選んで ', {}), t('SLIDE', { bold: true }), t(' を付けます。ここでアシッドらしい滑りが出ます')]));
body.push(num([t('VCF の ', {}), t('CUTOFF', { bold: true }), t(' と '), t('RESO', { bold: true }), t(' を動かして、いちばん気持ちいいところを探します')]));
body.push(num([t('再生したまま ', {}), t('MOTION', { bold: true }), t(' を点灯 → 1周かけて CUTOFF をゆっくり上げ下げ → 消灯。フレーズが勝手にうねり始めます')]));
body.push(num([t('気に入ったら ', {}), t('EXPORT', { bold: true }), t(' でファイルに保存します')]));
body.push(gap(60));
body.push(note('もう一歩', [
  '・SWING を 20〜35% ほど上げるとグルーヴが出ます',
  '・TIE を1〜2か所入れて、音の長さに緩急をつけます',
  '・DELAY を P.P（ピンポン）にして MIX を少しだけ上げると、空間が広がります',
]));

/* --- 13 --- */
body.push(h1('13. 困ったときは'));
body.push(gap(40));
body.push(table([3400, 6239], ['症状', '確認すること'], [
  ['音が出ない', '最初に画面を1度クリックしましたか（ブラウザの制約）。VOLUME は上がっていますか。パッドがすべて休符になっていませんか。'],
  ['鍵盤を弾いても音が出ない', 'STEP REC が点灯していませんか（入力モードになっています）。ARP が ON になっていませんか。'],
  ['音が鳴りっぱなしになった', 'Esc キー、または鍵盤左の PANIC ボタンを押してください。'],
  ['ツマミが勝手に動く', 'モーションREC が記録されているパターンを再生しています。CLR MOT で消せます。'],
  ['打ち込んだのに鳴らないステップがある', 'LEN の値を超えていませんか（うすく暗いパッドは再生されません）。'],
  ['音がひずむ', 'VOLUME、DRIVE、VCF の DRIVE を下げてみてください。POLY / CHORD で和音を重ねると音量が上がります。'],
  ['フィルターの効きが弱い気がする', '画面右下の表示が BIQUAD VCF になっている場合、簡易フィルターで動作しています。別のブラウザ（Chrome 等）でお試しください。'],
]));
body.push(gap(200));
body.push(p([t('— TW-1 TWEAK SYNTH  シーケンサー操作ガイド —', { size: 18, color: GREY })], { align: AlignmentType.CENTER }));

/* ============================================================ */
const doc = new Document({
  creator: 'TW-1 TWEAK SYNTH',
  title: 'TW-1 TWEAK SYNTH シーケンサー操作ガイド',
  description: 'TW-1 TWEAK SYNTH の64ステップ・シーケンサーとモーションRECの操作ガイド',
  styles: {
    default: {
      document: { run: { font: JP, size: 20, color: '22262C' } },
    },
  },
  numbering: {
    config: [
      {
        reference: 'dot',
        levels: [
          { level: 0, format: LevelFormat.BULLET, text: '●', alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 420, hanging: 240 } }, run: { font: JP, size: 16, color: ORANGE } } },
          { level: 1, format: LevelFormat.BULLET, text: '○', alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 840, hanging: 240 } }, run: { font: JP, size: 16, color: ORANGE } } },
        ],
      },
      {
        reference: 'steps',
        levels: [
          { level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 480, hanging: 300 } }, run: { font: JP, bold: true, color: ORANGE } } },
        ],
      },
    ],
  },
  sections: [{
    properties: {
      page: { margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN } },
    },
    children: body,
  }],
});

const out = process.argv[2] || 'out.docx';
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(out, buf);
  console.log('written:', out, buf.length, 'bytes');
});
