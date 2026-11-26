/* 単語クイズ コアロジック（ブラウザ / Node 共用）
 * wordquize_v12.0.py の出題・採点ルールを移植したもの。
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.WQ = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- 出題・採点ルール（.py と同じ） ----------

  // 学習度 = 全単語の状態値の2乗和（.py: sumsquare）
  function learnDegree(words) {
    let s = 0;
    for (const w of words) s += w.status ** 2;
    return s;
  }

  // 状態値の2乗に比例した重みで1語選ぶ（.py: select）
  // r = random()*総和、累積が r 以上になった最初の番号を返す。
  // 唯一の違い：累積 0 の単語（状態 0）は選ばない（random()==0.0 のときの .py の端の挙動を除外）。
  function selectIndex(words, rnd) {
    const total = learnDegree(words);
    if (total <= 0) return -1;
    const r = (rnd === undefined ? Math.random() : rnd) * total;
    let acc = 0;
    let last = -1;
    for (let n = 0; n < words.length; n++) {
      const wt = words[n].status ** 2;
      if (wt <= 0) continue;
      acc += wt;
      last = n;
      if (acc >= r) return n;
    }
    return last; // 浮動小数の誤差対策
  }

  // 解答の正規化：〜(U+301C) と ～(U+FF5E) を同一視、前後の空白を除去
  function normalizeAnswer(s) {
    return String(s == null ? '' : s).replace(/\u301C/g, '\uFF5E').trim();
  }

  // 完全一致判定（.py: quiz == word_list[i][1]、上記正規化のみ追加）
  function isCorrect(input, answer) {
    return normalizeAnswer(input) === normalizeAnswer(answer);
  }

  // 1問の結果を反映（.py: vocab_study）。words[i] を書き換え、変化を返す。
  function applyResult(word, correct) {
    const before = word.status;
    word.count = (Number(word.count) || 0) + 1; // 出題回数 +1
    if (correct) {
      word.status /= 1.5;
      if (word.status <= 1) word.status = 0;
    } else {
      word.status *= 2;
    }
    return { before: before, after: word.status };
  }

  // 不正解として反映済みの1問を「正解扱い」に直す（アプリ独自の追加機能）
  function overrideToCorrect(word, before) {
    word.status = before / 1.5;
    if (word.status <= 1) word.status = 0;
    return { before: before, after: word.status };
  }

  // 表示用：Python の round(x,1) 相当
  function fmtStatus(x) {
    if (x === 0) return '0';
    return (Math.round(x * 10) / 10).toFixed(1);
  }
  // 表示用："{:.0f}".format(x) 相当
  function fmtLearn(x) {
    return String(Math.round(x));
  }

  // ---------- Excel 読み込み（SheetJS） ----------

  const SHEET_NAME = '単語帳';

  function pickSheetName(wb) {
    if (wb.SheetNames.indexOf(SHEET_NAME) >= 0) return SHEET_NAME;
    // .py は ws = wb.active。単語帳シートが無いときだけアクティブシートを使う
    let idx = 0;
    try {
      const v = wb.Workbook && wb.Workbook.WBView && wb.Workbook.WBView[0];
      if (v && typeof v.activeTab === 'number') idx = v.activeTab;
    } catch (e) { /* ignore */ }
    return wb.SheetNames[idx] || wb.SheetNames[0];
  }

  // 2行目から最終行まで。B(単語) が空、または D(状態) が数値でない行は飛ばす（.py と同じ）
  function parseWorkbook(XLSX, data) {
    const wb = XLSX.read(data, { type: 'array', cellFormula: true });
    const sheetName = pickSheetName(wb);
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) throw new Error('シート「' + sheetName + '」が空です');
    const range = XLSX.utils.decode_range(ws['!ref']);
    const words = [];
    for (let r = 2; r <= range.e.r + 1; r++) {
      const b = ws['B' + r], c = ws['C' + r], d = ws['D' + r], e = ws['E' + r];
      if (!b || b.v === undefined || b.v === null || b.v === '') continue;
      // openpyxl は数式セルを文字列 "=..." として返すので .py では数値扱いにならない
      if (!d || d.t !== 'n' || d.f) continue;
      words.push({
        row: r,
        word: String(b.v),
        meaning: c && c.v !== undefined && c.v !== null ? String(c.v) : '',
        status: d.v,
        count: e && e.t === 'n' ? e.v : 0,
      });
    }
    return { sheetName: sheetName, words: words };
  }

  // ---------- Excel 書き出し（元の zip の該当セルだけ書き換え） ----------

  function escRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

  function xmlUnescape(s) {
    return s.replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
      .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
      .replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>').replace(/&amp;/g, '&');
  }

  function attr(tag, name) {
    const m = tag.match(new RegExp('\\s' + escRe(name) + '\\s*=\\s*("([^"]*)"|\'([^\']*)\')'));
    return m ? xmlUnescape(m[2] !== undefined ? m[2] : m[3]) : null;
  }

  // workbook.xml と rels からシート名 → zip 内パスを解決
  async function resolveSheetPath(zip, sheetName) {
    const wbXml = await zip.file('xl/workbook.xml').async('string');
    const relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const sheets = wbXml.match(/<(?:\w+:)?sheet\b[^>]*>/g) || [];
    let rid = null;
    for (const t of sheets) {
      if (attr(t, 'name') === sheetName) { rid = attr(t, 'r:id'); break; }
    }
    if (!rid) throw new Error('workbook.xml にシート「' + sheetName + '」が見つかりません');
    const rels = relsXml.match(/<(?:\w+:)?Relationship\b[^>]*>/g) || [];
    let target = null;
    for (const t of rels) if (attr(t, 'Id') === rid) { target = attr(t, 'Target'); break; }
    if (!target) throw new Error('シートの参照先が見つかりません');
    let path;
    if (target.startsWith('/')) path = target.slice(1);
    else {
      const parts = ('xl/' + target).split('/');
      const out = [];
      for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.' && p !== '') out.push(p); }
      path = out.join('/');
    }
    if (!zip.file(path)) throw new Error('シートファイル ' + path + ' が zip 内にありません');
    return path;
  }

  function colToNum(col) {
    let n = 0;
    for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }

  function numStr(v) {
    if (!isFinite(v)) throw new Error('数値ではない値: ' + v);
    return String(v);
  }

  // 1行の XML 文字列内で、指定セルを数値セルに置き換える（無ければ列順に挿入）
  function patchRow(rowXml, ref, value, formulaTest) {
    const openEnd = rowXml.indexOf('>');
    const selfClosing = rowXml[openEnd - 1] === '/';
    let head = selfClosing ? rowXml.slice(0, openEnd - 1) + '>' : rowXml.slice(0, openEnd + 1);
    let body = selfClosing ? '' : rowXml.slice(openEnd + 1, rowXml.lastIndexOf('</'));
    const tail = selfClosing ? '</row>' : rowXml.slice(rowXml.lastIndexOf('</'));

    // セルを分解
    const cells = [];
    const re = /<c\b[^>]*?(\/>|>[\s\S]*?<\/c>)/g;
    let m;
    let lastIdx = 0;
    const between = [];
    while ((m = re.exec(body))) {
      between.push(body.slice(lastIdx, m.index));
      cells.push(m[0]);
      lastIdx = re.lastIndex;
    }
    const trailer = body.slice(lastIdx);

    const targetCol = colToNum(ref.replace(/\d+$/, ''));
    let found = -1, insertAt = cells.length;
    for (let k = 0; k < cells.length; k++) {
      const openTag = cells[k].match(/^<c\b[^>]*?\/?>/)[0];
      const r = attr(openTag, 'r');
      if (r === ref) { found = k; break; }
      if (r && colToNum(r.replace(/\d+$/, '')) > targetCol && insertAt === cells.length) insertAt = k;
    }
    let newCell;
    if (formulaTest) {
      // 数式は残し、キャッシュ値 <v> だけ更新（数式が想定どおりのときのみ）
      if (found < 0) return rowXml;
      const cell = cells[found];
      const fm = cell.match(/<f\b[^>]*>([\s\S]*?)<\/f>/);
      const cached = fm ? formulaTest(xmlUnescape(fm[1])) : null;
      if (cached === null || cached === undefined || cached === false) return rowXml;
      value = cached;
      const openTag = cell.match(/^<c\b[^>]*?\/?>/)[0];
      let attrs = openTag.replace(/^<c\b/, '').replace(/\/?>$/, '').replace(/\st\s*=\s*("[^"]*"|'[^']*')/, '');
      cells[found] = '<c' + attrs + '>' + fm[0] + '<v>' + numStr(value) + '</v></c>';
    } else if (found >= 0) {
      const openTag = cells[found].match(/^<c\b[^>]*?\/?>/)[0];
      // t 属性（文字列型など）を外し、他の属性（スタイル s など）は残す
      let attrs = openTag.replace(/^<c\b/, '').replace(/\/?>$/, '');
      attrs = attrs.replace(/\st\s*=\s*("[^"]*"|'[^']*')/, '');
      newCell = '<c' + attrs + '><v>' + numStr(value) + '</v></c>';
      cells[found] = newCell;
    } else {
      newCell = '<c r="' + ref + '"><v>' + numStr(value) + '</v></c>';
      cells.splice(insertAt, 0, newCell);
      between.splice(insertAt, 0, '');
    }
    let rebuilt = '';
    for (let k = 0; k < cells.length; k++) rebuilt += (between[k] || '') + cells[k];
    rebuilt += trailer;
    return head + rebuilt + tail;
  }

  // シート XML 全体に対してセル値を一括反映。updates: [{row, col, value}]
  function patchSheetXml(xml, updates) {
    const byRow = new Map();
    for (const u of updates) {
      if (!byRow.has(u.row)) byRow.set(u.row, []);
      byRow.get(u.row).push(u);
    }
    const rowRe = /<row\b[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g;
    const seen = new Set();
    const out = xml.replace(rowRe, (rowXml) => {
      const openTag = rowXml.match(/^<row\b[^>]*?\/?>/)[0];
      const r = parseInt(attr(openTag, 'r'), 10);
      const ups = byRow.get(r);
      if (!ups) return rowXml;
      seen.add(r);
      let x = rowXml;
      for (const u of ups) x = patchRow(x, u.col + r, u.value, u.formulaTest);
      return x;
    });
    for (const r of byRow.keys()) if (!seen.has(r)) throw new Error(r + ' 行目がシートにありません');
    return out;
  }

  // Excel を開いたときに数式（G列・H列・進捗シート）を再計算させる
  function setFullCalcOnLoad(wbXml) {
    const m = wbXml.match(/<calcPr\b[^>]*?\/?>/);
    if (m) {
      let tag = m[0];
      if (/\sfullCalcOnLoad\s*=/.test(tag)) tag = tag.replace(/(\sfullCalcOnLoad\s*=\s*)("[^"]*"|'[^']*')/, '$1"1"');
      else tag = tag.replace(/^<calcPr\b/, '<calcPr fullCalcOnLoad="1"');
      return wbXml.replace(m[0], tag);
    }
    const after = wbXml.search(/<(oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\b/);
    const ins = '<calcPr fullCalcOnLoad="1"/>';
    if (after >= 0) return wbXml.slice(0, after) + ins + wbXml.slice(after);
    return wbXml.replace(/<\/workbook>\s*$/, ins + '</workbook>');
  }

  // 元の xlsx に D(状態)・E(Count) だけを書き戻した新しい xlsx（Uint8Array）を作る
  async function exportWorkbook(JSZip, original, sheetName, words) {
    const zip = await JSZip.loadAsync(original);
    const path = await resolveSheetPath(zip, sheetName);
    const xml = await zip.file(path).async('string');
    const updates = [];
    for (const w of words) {
      updates.push({ row: w.row, col: 'D', value: w.status });
      updates.push({ row: w.row, col: 'E', value: Number(w.count) || 0 });
    }
    // G列(=Dn^2)・H列(=Gn/SUM(G$2:G$N)) のキャッシュ値も更新（Excel 以外のプレビューで古い値が見えないように）。
    // 数式の形が想定どおりのときだけ。数式そのものは変えない。
    const sqByRow = new Map(words.map((w) => [w.row, w.status ** 2]));
    for (const w of words) {
      const r = w.row;
      updates.push({ row: r, col: 'G', formulaTest: (f) => (f.replace(/\$/g, '') === 'D' + r + '^2' ? sqByRow.get(r) : null) });
      updates.push({ row: r, col: 'H', formulaTest: (f) => {
        const m = f.replace(/\$/g, '').match(/^G(\d+)\/SUM\(G(\d+):G(\d+)\)$/);
        if (!m || +m[1] !== r) return null;
        let tot = 0;
        for (let k = +m[2]; k <= +m[3]; k++) { if (!sqByRow.has(k)) return null; tot += sqByRow.get(k); }
        return tot > 0 ? sqByRow.get(r) / tot : null;
      } });
    }
    zip.file(path, patchSheetXml(xml, updates), { createFolders: false });
    const wbXml = await zip.file('xl/workbook.xml').async('string');
    zip.file('xl/workbook.xml', setFullCalcOnLoad(wbXml), { createFolders: false });
    return zip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }

  return {
    learnDegree, selectIndex, normalizeAnswer, isCorrect, applyResult, overrideToCorrect,
    fmtStatus, fmtLearn, parseWorkbook, exportWorkbook, patchSheetXml, patchRow,
    setFullCalcOnLoad, resolveSheetPath, SHEET_NAME,
  };
});
