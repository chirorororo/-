<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>産婦人科シミュレーション支援ツール</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/docx/8.5.0/docx.umd.min.js"></script>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Hiragino Kaku Gothic ProN','Meiryo',sans-serif;background:#f4f6fa;color:#1a1a2e;padding:1.5rem 1rem;min-height:100vh}
.container{max-width:720px;margin:0 auto}
.app-title{font-size:1.4rem;font-weight:700;color:#1F4E79;margin-bottom:.2rem}
.app-sub{font-size:.85rem;color:#666;margin-bottom:1.5rem}
.tabs{display:flex;gap:4px;border-bottom:2px solid #dde3ee;margin-bottom:1.25rem}
.tab{padding:8px 18px;background:none;border:none;border-bottom:3px solid transparent;margin-bottom:-2px;font-size:.88rem;font-weight:600;color:#888;cursor:pointer;font-family:inherit;transition:all .15s}
.tab.on{color:#1F4E79;border-bottom-color:#1F4E79}
.panel{display:none}.panel.on{display:block}
.card{background:#fff;border:1px solid #dde3ee;border-radius:10px;padding:1.1rem 1.25rem;margin-bottom:1rem}
.card-label{font-size:.7rem;font-weight:700;text-transform:uppercase;letter-spacing:.08em;color:#2E75B6;margin-bottom:.75rem}
label{display:block;font-size:.82rem;font-weight:600;color:#444;margin:10px 0 4px}
label:first-of-type{margin-top:0}
input[type=text],textarea,select{width:100%;padding:7px 10px;border:1px solid #ccd4e0;border-radius:7px;font-size:.85rem;font-family:inherit;color:#1a1a2e;background:#fafbfd;outline:none;transition:border-color .15s}
input[type=text]:focus,textarea:focus,select:focus{border-color:#2E75B6;background:#fff}
textarea{resize:vertical;min-height:60px}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.tags{display:flex;flex-wrap:wrap;gap:6px;margin-top:4px}
.tag{padding:4px 12px;border-radius:20px;font-size:.78rem;border:1px solid #ccd4e0;background:#f4f6fa;cursor:pointer;user-select:none;color:#555;transition:all .15s}
.tag.on{background:#1F4E79;color:#fff;border-color:#1F4E79}
.btn-gen{width:100%;padding:11px;background:#1F4E79;color:#fff;border:none;border-radius:9px;font-size:.95rem;font-weight:700;cursor:pointer;font-family:inherit;transition:background .15s;margin-top:4px}
.btn-gen:hover{background:#2E75B6}
.btn-gen:disabled{background:#8aabcc;cursor:not-allowed}
.status{display:none;margin-top:10px;padding:10px 14px;border-radius:8px;font-size:.85rem;align-items:flex-start;gap:10px}
.status.loading{display:flex;background:#EBF3FC;border:1px solid #b5d4f4;color:#1F4E79}
.status.ok{display:flex;background:#EAF3DE;border:1px solid #C0DD97;color:#3B6D11}
.status.err{display:flex;background:#FCEBEB;border:1px solid #F7C1C1;color:#A32D2D}
.spin{width:16px;height:16px;border:2px solid #b5d4f4;border-top-color:#1F4E79;border-radius:50%;animation:spin .7s linear infinite;flex-shrink:0;margin-top:2px}
@keyframes spin{to{transform:rotate(360deg)}}
.btn-dl{display:inline-block;margin-top:8px;padding:7px 16px;background:#3B6D11;color:#fff;border:none;border-radius:7px;font-size:.82rem;font-weight:600;cursor:pointer;font-family:inherit}
.btn-dl:hover{background:#27500A}
.gl-section{margin-bottom:1.5rem}
.gl-head{font-size:.7rem;font-weight:700;text-transform:uppercase;letter-spacing:.08em;color:#fff;background:#1F4E79;padding:3px 10px;border-radius:5px 5px 0 0;display:inline-block}
.gl-list{border:1px solid #dde3ee;border-radius:0 8px 8px 8px;overflow:hidden}
.gl-item{display:flex;align-items:flex-start;gap:10px;padding:10px 14px;border-bottom:1px solid #eef1f7;text-decoration:none;color:inherit;cursor:pointer;background:#fff;transition:background .12s}
.gl-item:last-child{border-bottom:none}
.gl-item:hover{background:#f0f5fb}
.badge{flex-shrink:0;font-size:.65rem;font-weight:700;padding:2px 7px;border-radius:4px;margin-top:2px}
.b-ja{background:#EBF3FC;color:#1F4E79}
.b-mhlw{background:#EAF3DE;color:#3B6D11}
.b-intl{background:#FFF8E1;color:#854F0B}
.b-comp{background:#F3EEFE;color:#534AB7}
.gl-body{flex:1;min-width:0}
.gl-title{font-size:.85rem;font-weight:600;color:#1a1a2e;margin-bottom:2px;line-height:1.4}
.gl-meta{font-size:.72rem;color:#999}
.gl-arr{color:#bbb;font-size:.85rem;flex-shrink:0;margin-top:2px}
.note{font-size:.72rem;color:#888;background:#f8fafc;border:1px solid #e8ecf3;border-radius:7px;padding:8px 12px;margin-top:1rem;line-height:1.6}
</style>
</head>
<body>
<div class="container">
  <div class="app-title">🏥 産婦人科シミュレーション支援ツール</div>
  <div class="app-sub">シミュレーション資料の自動生成 ＆ ガイドライン・提言参照</div>

  <div class="tabs">
    <button class="tab on" onclick="switchTab('gen',this)">📄 資料ジェネレーター</button>
    <button class="tab" onclick="switchTab('gl',this)">📚 ガイドライン・提言集</button>
  </div>

  <!-- ジェネレーター -->
  <div id="p-gen" class="panel on">
    <div class="card">
      <div class="card-label">シナリオ設定</div>
      <label>シミュレーションテーマ</label>
      <input type="text" id="theme" placeholder="例：肩甲難産、弛緩出血、新生児蘇生、羊水塞栓…">
      <label>対象スタッフ</label>
      <div class="tags" id="staffTags">
        <span class="tag on" data-val="産科医">産科医</span>
        <span class="tag on" data-val="麻酔科医">麻酔科医</span>
        <span class="tag on" data-val="助産師">助産師</span>
        <span class="tag on" data-val="看護師">看護師</span>
      </div>
      <div class="grid2">
        <div>
          <label>クリニック規模</label>
          <select id="scale">
            <option>小規模（常勤医1〜2名）</option>
            <option>中規模（常勤医3〜5名）</option>
            <option>大規模（総合病院レベル）</option>
          </select>
        </div>
        <div>
          <label>難易度</label>
          <select id="difficulty">
            <option value="基本（標準的な症例）">基本</option>
            <option value="応用（合併症あり・複数問題）">応用</option>
            <option value="高難度（大量出血・複合）">高難度</option>
          </select>
        </div>
      </div>
      <label>所要時間</label>
      <select id="duration">
        <option>30分</option><option>60分</option><option>90分</option>
      </select>
      <label>追加メモ（任意）</label>
      <textarea id="notes" placeholder="例：妊娠週数を指定したい、特定の合併症を含めたい など"></textarea>
    </div>
    <button class="btn-gen" id="genBtn" onclick="generate()">📄 シナリオを生成してWordファイルを作成</button>
    <div class="status" id="status">
      <div class="spin" id="spin"></div>
      <div id="statusMsg"></div>
    </div>
  </div>

  <!-- ガイドライン -->
  <div id="p-gl" class="panel">
    <div class="gl-section">
      <div class="gl-head">🇯🇵 日本産科婦人科学会・日本産婦人科医会</div>
      <div class="gl-list">
        <a class="gl-item" href="https://www.jsog.or.jp/medical/410/" target="_blank" rel="noopener">
          <span class="badge b-ja">GL</span>
          <div class="gl-body"><div class="gl-title">産婦人科診療ガイドライン 産科編 2023</div><div class="gl-meta">日本産科婦人科学会・日本産婦人科医会 ／ 2023年8月発行</div></div>
          <span class="gl-arr">↗</span>
        </a>
        <a class="gl-item" href="https://minds.jcqhc.or.jp/summary/c00801/" target="_blank" rel="noopener">
          <span class="badge b-ja">Minds</span>
          <div class="gl-body"><div class="gl-title">産婦人科診療ガイドライン 産科編 2023（Mindsライブラリ版）</div><div class="gl-meta">Mindsガイドラインライブラリ ／ 2024年1月掲載</div></div>
          <span class="gl-arr">↗</span>
        </a>
        <a class="gl-item" href="https://www.jaog.or.jp/notes/note18502/" target="_blank" rel="noopener">
          <span class="badge b-ja">研修</span>
          <div class="gl-body"><div class="gl-title">No.110 帝王切開 Q&A 私はこうしている</div><div class="gl-meta">日本産婦人科医会 研修ノート ／ 2023年発行</div></div>
          <span class="gl-arr">↗</span>
        </a>
      </div>
    </div>
    <div class="gl-section">
      <div class="gl-head">🏛 産科医療補償制度・再発防止提言</div>
      <div class="gl-list">
        <a class="gl-item" href="http://www.sanka-hp.jcqhc.or.jp/documents/prevention/index.html" target="_blank" rel="noopener">
          <span class="badge b-comp">提言</span>
          <div class="gl-body"><div class="gl-title">再発防止に関する報告書（第1〜15回）</div><div class="gl-meta">日本医療機能評価機構 ／ 胎児心拍・緊急帝切・新生児管理テーマ別分析</div></div>
          <span class="gl-arr">↗</span>
        </a>
        <a class="gl-item" href="http://www.sanka-hp.jcqhc.or.jp/documents/prevention/proposition/index.html" target="_blank" rel="noopener">
          <span class="badge b-comp">提言</span>
          <div class="gl-body"><div class="gl-title">再発防止委員会からの提言・リーフレット集</div><div class="gl-meta">日本医療機能評価機構 ／ FHR判定・分娩誘発・新生児管理など実務向け教材</div></div>
          <span class="gl-arr">↗</span>
        </a>
        <a class="gl-item" href="https://www.medsafe.or.jp/teigen/teigen21.pdf" target="_blank" rel="noopener">
          <span class="badge b-comp">提言</span>
          <div class="gl-body"><div class="gl-title">提言第21号：産科危機的出血に係る妊産婦死亡事例の分析</div><div class="gl-meta">医療事故調査・支援センター ／ 2025年10月</div></div>
          <span class="gl-arr">↗</span>
        </a>
      </div>
    </div>
    <div class="gl-section">
      <div class="gl-head">🏥 厚生労働省・行政指針</div>
      <div class="gl-list">
        <a class="gl-item" href="https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/kenkou_iryou/iryou/i-anzen/sanka-iryou/" target="_blank" rel="noopener">
          <span class="badge b-mhlw">通知</span>
          <div class="gl-body"><div class="gl-title">産科医療補償制度について（厚生労働省）</div><div class="gl-meta">厚生労働省 ／ 制度概要・再発防止への取り組み</div></div>
          <span class="gl-arr">↗</span>
        </a>
        <a class="gl-item" href="https://www.mhlw.go.jp/content/10800000/000898759.pdf" target="_blank" rel="noopener">
          <span class="badge b-mhlw">指針</span>
          <div class="gl-body"><div class="gl-title">医療安全管理者の業務指針および研修プログラム作成指針（改定版）</div><div class="gl-meta">厚生労働省医政局 ／ 2020年3月</div></div>
          <span class="gl-arr">↗</span>
        </a>
        <a class="gl-item" href="https://www.midwife.or.jp/user/media/midwife/page/guilde-line/tab01/josangl2024_PW.pdf" target="_blank" rel="noopener">
          <span class="badge b-mhlw">GL</span>
          <div class="gl-body"><div class="gl-title">助産業務ガイドライン 2024</div><div class="gl-meta">日本助産師会（厚生労働省補助事業） ／ 異常時対応・連携手順を含む</div></div>
          <span class="gl-arr">↗</span>
        </a>
      </div>
    </div>
    <div class="gl-section">
      <div class="gl-head">🌐 国際ガイドライン（ACOG・WHO）</div>
      <div class="gl-list">
        <a class="gl-item" href="https://www.acog.org/clinical/clinical-guidance/practice-bulletin" target="_blank" rel="noopener">
          <span class="badge b-intl">ACOG</span>
          <div class="gl-body"><div class="gl-title">ACOG Practice Bulletins（産科分野一覧）</div><div class="gl-meta">American College of Obstetricians and Gynecologists</div></div>
          <span class="gl-arr">↗</span>
        </a>
        <a class="gl-item" href="https://iris.who.int/items/3f14236d-a390-4174-9820-e0c6b6cc0a30" target="_blank" rel="noopener">
          <span class="badge b-intl">WHO</span>
          <div class="gl-body"><div class="gl-title">WHO recommendations: Non-clinical interventions to reduce unnecessary caesarean sections</div><div class="gl-meta">World Health Organization ／ 2018年</div></div>
          <span class="gl-arr">↗</span>
        </a>
      </div>
    </div>
    <div class="note">⚠️ ガイドラインは定期的に改訂されます。最新版は各学会・機関の公式サイトでご確認ください。</div>
  </div>
</div>

<script>
function switchTab(id, btn) {
  document.querySelectorAll('.panel').forEach(p => p.classList.remove('on'));
  document.querySelectorAll('.tab').forEach(b => b.classList.remove('on'));
  document.getElementById('p-' + id).classList.add('on');
  btn.classList.add('on');
}

document.querySelectorAll('#staffTags .tag').forEach(t =>
  t.addEventListener('click', () => t.classList.toggle('on'))
);

function getStaff() {
  return [...document.querySelectorAll('#staffTags .tag.on')].map(t => t.dataset.val).join('・') || '産科医・麻酔科医・助産師・看護師';
}

function setStatus(type, msg) {
  const el = document.getElementById('status');
  el.className = 'status ' + type;
  document.getElementById('statusMsg').innerHTML = msg;
  document.getElementById('spin').style.display = type === 'loading' ? 'block' : 'none';
}

async function generate() {
  const theme = document.getElementById('theme').value.trim();
  if (!theme) { alert('シミュレーションテーマを入力してください'); return; }
  const staff = getStaff();
  const scale = document.getElementById('scale').value;
  const difficulty = document.getElementById('difficulty').value;
  const duration = document.getElementById('duration').value;
  const notes = document.getElementById('notes').value.trim();

  document.getElementById('genBtn').disabled = true;
  setStatus('loading', 'Claudeがシナリオを生成中...');

  const prompt = `あなたは産婦人科の医療シミュレーション専門家です。以下の条件で緊急対応シミュレーション資料のコンテンツをJSON形式で生成してください。
【条件】テーマ：${theme} ／ スタッフ：${staff} ／ 規模：${scale} ／ 難易度：${difficulty} ／ 時間：${duration} ／ メモ：${notes||'なし'}
JSONのみ出力。説明文不要。
{"theme":"テーマ名","patient":{"name":"仮名","age":32,"weeks":"39週2日","blood_type":"A型Rh(+)","allergy":"なし","history":"特記なし","admission_reason":"入院経緯1〜2文","last_meal":"最終食事"},"timeline":[{"time":"X時00分","event":"経過内容","vitals":"バイタル所見"},{"time":"X時05分","event":"経過","vitals":"所見"},{"time":"X時10分","event":"経過","vitals":"所見"},{"time":"X時15分","event":"緊急対応判断","vitals":"所見"},{"time":"目標","event":"対応完了目標","vitals":"—"}],"objectives":["目標1","目標2","目標3","目標4","目標5"],"facilitator_info":{"diagnosis":"真の臨床診断","incidents":["インシデント1","インシデント2","インシデント3"],"pass_criteria":"合格ライン1文"},"roles":[{"role":"リーダー（産科医）","person":"常勤産科医","duties":"主な責務"},{"role":"麻酔科医","person":"麻酔科医","duties":"主な責務"},{"role":"助産師","person":"チーフ助産師","duties":"主な責務"},{"role":"看護師","person":"手術室看護師","duties":"主な責務"}],"checklist":{"phase1":{"title":"0〜5分：判断・宣言フェーズ","items":["項目1（担当）","項目2（担当）","項目3（担当）","項目4（担当）"]},"phase2":{"title":"5〜15分：患者準備フェーズ","items":["項目1","項目2","項目3","項目4","項目5"]},"phase3":{"title":"15〜25分：処置・準備フェーズ","items":["項目1","項目2","項目3","項目4"]},"phase4":{"title":"25分〜：対応完了フェーズ","items":["項目1","項目2","項目3"]}},"sbar":{"s":"Situation報告文","b":"Background報告文","a":"Assessment報告文","r":"Recommendation報告文"}}`;

  try {
    const res = await fetch('/api/generate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model: 'claude-sonnet-4-20250514',
        max_tokens: 4000,
        messages: [{ role: 'user', content: prompt }]
      })
    });
    if (!res.ok) throw new Error('API error ' + res.status);
    const json = await res.json();
    const raw = json.content[0].text.replace(/```json|```/g, '').trim();
    const d = JSON.parse(raw);

    setStatus('loading', 'Wordファイルを組み立て中...');
    const blob = await buildDocx(d, staff, scale, difficulty, duration);
    const url = URL.createObjectURL(blob);
    const fname = d.theme + '_シミュレーション資料.docx';
    setStatus('ok', `生成完了！ <button class="btn-dl" onclick="dl('${url}','${fname}')">⬇️ Wordファイルをダウンロード</button>`);
  } catch(e) {
    setStatus('err', '❌ エラー：' + e.message);
  } finally {
    document.getElementById('genBtn').disabled = false;
  }
}

function dl(url, name) {
  const a = document.createElement('a'); a.href = url; a.download = name; a.click();
}

async function buildDocx(d, staff, scale, difficulty, duration) {
  const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
    AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
    VerticalAlign, PageBreak, LevelFormat } = docx;
  const CW = 9026;
  const bdr = { style: BorderStyle.SINGLE, size: 4, color: "AAAAAA" };
  const bdrs = { top: bdr, bottom: bdr, left: bdr, right: bdr };
  const h1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 360, after: 120 }, children: [new TextRun({ text: t, bold: true, size: 32, font: "MS Gothic", color: "1F4E79" })] });
  const h2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 80 }, children: [new TextRun({ text: t, bold: true, size: 26, font: "MS Gothic", color: "2E75B6" })] });
  const h3 = t => new Paragraph({ spacing: { before: 200, after: 60 }, children: [new TextRun({ text: t, bold: true, size: 24, font: "MS Gothic", color: "404040" })] });
  const body = (t, opts={}) => new Paragraph({ spacing: { before: 40, after: 40 }, children: [new TextRun({ text: t, size: 22, font: "MS Gothic", ...opts })] });
  const sp = (pt=120) => new Paragraph({ spacing: { before: 0, after: pt }, children: [] });
  const pb = () => new Paragraph({ children: [new PageBreak()] });
  const mkTable = (headers, rows, widths) => {
    const hRow = new TableRow({ children: headers.map((h,i) => new TableCell({ borders: bdrs, width: { size: widths[i], type: WidthType.DXA }, shading: { fill: "2E75B6", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: h, bold: true, size: 20, font: "MS Gothic", color: "FFFFFF" })] })] })) });
    const dRows = rows.map((row, ri) => new TableRow({ children: row.map((cell, ci) => new TableCell({ borders: bdrs, width: { size: widths[ci], type: WidthType.DXA }, shading: { fill: ri%2===0 ? "EBF3FC" : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: String(cell), size: 20, font: "MS Gothic" })] })] })) }));
    return new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: widths, rows: [hRow, ...dRows] });
  };
  const cbTable = items => new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [800, CW-800], rows: items.map((item, i) => new TableRow({ children: [new TableCell({ borders: bdrs, width: { size: 800, type: WidthType.DXA }, shading: { fill: i%2===0?"F5F5F5":"FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 120, right: 60 }, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "□", size: 22, font: "MS Gothic" })] })] }), new TableCell({ borders: bdrs, width: { size: CW-800, type: WidthType.DXA }, shading: { fill: i%2===0?"F5F5F5":"FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: item, size: 20, font: "MS Gothic" })] })] })] })) });
  const sbarBox = s => new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [CW], rows: [new TableRow({ children: [new TableCell({ borders: bdrs, width: { size: CW, type: WidthType.DXA }, shading: { fill: "EBF3FC", type: ShadingType.CLEAR }, margins: { top: 120, bottom: 120, left: 180, right: 180 }, children: [["S（Situation：状況）",s.s],["B（Background：背景）",s.b],["A（Assessment：評価）",s.a],["R（Recommendation：提案）",s.r]].flatMap(([l,t]) => [new Paragraph({ spacing: { before: 60, after: 20 }, children: [new TextRun({ text: l, bold: true, size: 22, font: "MS Gothic", color: "C00000" })] }), new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: `「${t}」`, size: 22, font: "MS Gothic" })] })]) })] })] });
  const emptyBox = (rows=5) => new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [CW], rows: [new TableRow({ children: [new TableCell({ borders: bdrs, width: { size: CW, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 120, right: 120 }, children: Array(rows).fill(null).map(() => new Paragraph({ children: [new TextRun({ text: "", size: 22 })] })) })] })] });

  const doc = new Document({
    numbering: { config: [{ reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "・", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 560, hanging: 280 } } } }] }] },
    styles: { default: { document: { run: { font: "MS Gothic", size: 22 } } }, paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 32, bold: true, font: "MS Gothic", color: "1F4E79" }, paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 26, bold: true, font: "MS Gothic", color: "2E75B6" }, paragraph: { spacing: { before: 240, after: 80 }, outlineLevel: 1 } }
    ]},
    sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1200, right: 1200, bottom: 1200, left: 1200 } } }, children: [
      sp(720),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 200 }, children: [new TextRun({ text: d.theme, size: 60, bold: true, font: "MS Gothic", color: "1F4E79" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 120 }, children: [new TextRun({ text: "シミュレーション資料", size: 40, bold: true, font: "MS Gothic", color: "2E75B6" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 600 }, children: [new TextRun({ text: `産婦人科クリニック向け（${scale}・${staff}）`, size: 24, font: "MS Gothic", color: "555555" })] }),
      mkTable(["項目","内容"],[["対象スタッフ",staff],["クリニック規模",scale],["シナリオ難易度",difficulty],["所要時間",duration],["作成日",new Date().toLocaleDateString("ja-JP")]],[3000,6026]),
      pb(),
      h1("1. シナリオ設定"), sp(80),
      h2("1-1. 患者基本情報"),
      mkTable(["項目","内容"],[["氏名（仮名）",d.patient.name],["年齢",String(d.patient.age)+"歳"],["妊娠週数",d.patient.weeks],["血液型",d.patient.blood_type],["アレルギー",d.patient.allergy],["既往歴",d.patient.history],["入院経緯",d.patient.admission_reason],["最終食事",d.patient.last_meal]],[3000,6026]),
      sp(160), h2("1-2. 臨床経過"),
      mkTable(["時刻","経過","バイタル / モニター所見"],d.timeline.map(t=>[t.time,t.event,t.vitals]),[1800,4200,3026]),
      sp(160), h2("1-3. 学習目標"),
      ...d.objectives.map(o=>new Paragraph({ numbering:{reference:"bullets",level:0}, spacing:{before:30,after:30}, children:[new TextRun({text:o,size:22,font:"MS Gothic"})] })),
      sp(160), h2("1-4. ファシリテーター専用情報"),
      new Table({ width:{size:CW,type:WidthType.DXA}, columnWidths:[CW], rows:[new TableRow({ children:[new TableCell({ borders:bdrs, width:{size:CW,type:WidthType.DXA}, shading:{fill:"FFF8E1",type:ShadingType.CLEAR}, margins:{top:120,bottom:120,left:180,right:180}, children:[
        new Paragraph({spacing:{before:0,after:60},children:[new TextRun({text:"【真の臨床診断】",bold:true,size:22,font:"MS Gothic"})]}),
        new Paragraph({spacing:{before:0,after:100},children:[new TextRun({text:d.facilitator_info.diagnosis,size:22,font:"MS Gothic"})]}),
        new Paragraph({spacing:{before:0,after:60},children:[new TextRun({text:"【注入すべきインシデント】",bold:true,size:22,font:"MS Gothic"})]}),
        ...d.facilitator_info.incidents.map(inc=>new Paragraph({spacing:{before:0,after:40},children:[new TextRun({text:"・"+inc,size:22,font:"MS Gothic"})]})),
        new Paragraph({spacing:{before:60,after:40},children:[new TextRun({text:"【合格ライン】",bold:true,size:22,font:"MS Gothic"})]}),
        new Paragraph({spacing:{before:0,after:0},children:[new TextRun({text:d.facilitator_info.pass_criteria,size:22,font:"MS Gothic"})]})
      ]})]})] }),
      pb(),
      h1("2. チェックリスト（役割分担表）"), sp(80),
      h2("2-1. 役割分担"),
      mkTable(["役割","担当者","主な責務"],d.roles.map(r=>[r.role,r.person,r.duties]),[2400,2600,4026]),
      sp(160), h2("2-2. フェーズ別チェックリスト"),
      ...[d.checklist.phase1,d.checklist.phase2,d.checklist.phase3,d.checklist.phase4].flatMap(ph=>[sp(60),h3("▶ "+ph.title),cbTable(ph.items),sp(40)]),
      pb(),
      h1("3. コミュニケーション手順（SBAR）"), sp(80),
      body("緊急対応時の報告は必ずSBAR形式を使用してください。"), sp(80),
      sbarBox(d.sbar),
      pb(),
      h1("4. 振り返りシート（デブリーフィング）"), sp(80),
      body("シミュレーション終了後、全員で15〜20分かけて実施してください。"),
      body("ファシリテーターは批判でなく「学び」に焦点を当てて進行します。",{bold:true}), sp(120),
      h2("4-1. 基本情報"),
      mkTable(["項目","記入欄"],[["実施日時","　　　年　　月　　日　　：　　〜　　：　　"],["参加者",""],["ファシリテーター",""],["目標達成","　　　分（目標達成：　　）"]],[3000,6026]),
      sp(160), h2("4-2. パフォーマンス評価"),
      mkTable(["評価項目","できた","部分的","要改善","コメント"],[["判断・宣言のタイミング","□","□","□",""],["SBARを用いた報告","□","□","□",""],["患者への説明・同意取得","□","□","□",""],["役割分担の明確さ","□","□","□",""],["チェックリストの遵守","□","□","□",""],["タイムアウトの実施","□","□","□",""],["目標時間の達成","□","□","□",""],["チームコミュニケーション","□","□","□",""]],[3600,800,800,800,3026]),
      sp(160), h2("4-3. ディスカッション（Keep / Problem / Try）"),
      h3("【よかった点 / Keep】"), emptyBox(3), sp(100),
      h3("【改善点 / Problem】"), emptyBox(3), sp(100),
      h3("【改善アクション / Try】"),
      mkTable(["アクション内容","担当者","実施期限"],[["","",""],["","",""],["","",""]],[5000,2000,2026]),
      sp(160), h2("4-4. 個人振り返りメモ"), emptyBox(8), sp(160),
      h2("4-5. 次回シミュレーション計画"),
      mkTable(["項目","内容"],[["次回実施予定日",""],["次回テーマ",""],["追加トレーニング項目",""],["担当ファシリテーター",""]],[3000,6026]),
      sp(200),
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "── 以上 ──", size: 22, font: "MS Gothic", color: "888888" })] }),
    ]}]
  });
  const buf = await Packer.toBuffer(doc);
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
</script>
</body>
</html>
