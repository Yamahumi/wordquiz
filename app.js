/* 単語クイズ UI */
(function () {
  'use strict';
  const K_BOOK = 'wq.book.v1', K_SESSION = 'wq.session.v1', K_HIST = 'wq.history.v1';
  const $ = (id) => document.getElementById(id);
  let book = load(K_BOOK);       // {fileName, xlsxB64, sheetName, words, importedAt, dirty}
  let session = load(K_SESSION); // {total, done, cur, phase, last, log, learnBefore, startedAt}
  let history = load(K_HIST) || [];

  function load(k) { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } }
  function save(k, v) {
    try {
      if (v === null) localStorage.removeItem(k); else localStorage.setItem(k, JSON.stringify(v));
    } catch (e) { toast('保存に失敗しました: ' + e.message); }
  }
  function toast(msg, ms) {
    const t = $('toast'); t.textContent = msg; t.hidden = false;
    clearTimeout(toast._t); toast._t = setTimeout(() => { t.hidden = true; }, ms || 2500);
  }
  function b64FromBytes(bytes) {
    let s = ''; const CH = 0x8000;
    for (let i = 0; i < bytes.length; i += CH) s += String.fromCharCode.apply(null, bytes.subarray(i, i + CH));
    return btoa(s);
  }
  function bytesFromB64(b64) {
    const s = atob(b64); const u = new Uint8Array(s.length);
    for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i);
    return u;
  }
  function fmtDate(t) {
    const d = new Date(t);
    return d.toLocaleString('ja-JP', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' });
  }
  function show(id) { for (const s of ['home', 'quiz', 'result']) $(s).hidden = s !== id; window.scrollTo(0, 0); }

  // ---------- ホーム ----------
  function renderHome() {
    const has = !!(book && book.words);
    $('noBook').hidden = has; $('bookInfo').hidden = !has;
    $('startCard').hidden = !has; $('exportBtn').hidden = !has;
    if (has) {
      const w = book.words;
      $('bkName').textContent = book.fileName;
      $('bkCount').textContent = w.length + ' 語';
      $('bkActive').textContent = w.filter((x) => x.status > 0).length + ' 語';
      $('bkUnasked').textContent = w.filter((x) => x.status > 0 && !(x.count > 0)).length + ' 語';
      $('bkLearn').textContent = WQ.fmtLearn(WQ.learnDegree(w));
      $('bkDate').textContent = fmtDate(book.importedAt);
      $('dirtyNote').hidden = !book.dirty;
      $('startBtn').disabled = WQ.learnDegree(w) === 0;
    }
    $('resumeBtn').hidden = !(session && has);
    if (session) $('resumeBtn').textContent = '途中から再開（' + session.done + '/' + session.total + ' 問済み）';
    $('historyCard').hidden = history.length === 0;
    $('historyList').innerHTML = '';
    for (const h of history.slice(0, 15)) {
      const li = document.createElement('li');
      li.textContent = fmtDate(h.date) + '　' + h.correct + '/' + h.n + ' 正解　学習度 ' +
        WQ.fmtLearn(h.learnBefore) + ' → ' + WQ.fmtLearn(h.learnAfter);
      $('historyList').appendChild(li);
    }
    show('home');
  }

  document.querySelectorAll('.chip').forEach((b) => b.addEventListener('click', () => {
    $('nInput').value = b.dataset.n;
    document.querySelectorAll('.chip').forEach((c) => c.classList.toggle('on', c === b));
  }));

  $('fileInput').addEventListener('change', async (ev) => {
    const f = ev.target.files[0]; ev.target.value = '';
    if (!f) return;
    if (book && book.dirty && !confirm('書き出していない学習結果があります。破棄して新しい単語帳を読み込みますか？')) return;
    try {
      const buf = new Uint8Array(await f.arrayBuffer());
      const parsed = WQ.parseWorkbook(XLSX, buf);
      if (!parsed.words.length) throw new Error('単語が見つかりません（B列に単語、D列に状態が必要です）');
      book = { fileName: f.name, xlsxB64: b64FromBytes(buf), sheetName: parsed.sheetName,
        words: parsed.words, importedAt: Date.now(), dirty: false };
      save(K_BOOK, book); session = null; save(K_SESSION, null);
      toast(parsed.words.length + ' 語を読み込みました');
      renderHome();
    } catch (e) { alert('読み込みに失敗しました: ' + e.message); }
  });

  async function doExport() {
    if (!book) return;
    try {
      const out = await WQ.exportWorkbook(JSZip, bytesFromB64(book.xlsxB64), book.sheetName, book.words);
      const name = book.fileName || 'E_to_J.xlsx';
      const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      const file = new File([out], name, { type: type });
      if (navigator.canShare && navigator.canShare({ files: [file] })) {
        try { await navigator.share({ files: [file] }); }
        catch (e) { if (e.name === 'AbortError') return; throw e; }
      } else {
        const url = URL.createObjectURL(file);
        const a = document.createElement('a'); a.href = url; a.download = name;
        document.body.appendChild(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 10000);
      }
      // 書き出したファイルを次回の書き出し元にする（以後も同じ形式で上書きできる）
      book.xlsxB64 = b64FromBytes(out); book.dirty = false; save(K_BOOK, book);
      toast('書き出しました');
      if (!$('home').hidden) renderHome();
    } catch (e) { alert('書き出しに失敗しました: ' + e.message); }
  }
  $('exportBtn').addEventListener('click', doExport);
  $('rExportBtn').addEventListener('click', doExport);

  // ---------- 出題 ----------
  $('startBtn').addEventListener('click', () => {
    const n = parseInt($('nInput').value, 10);
    if (!(n > 0)) { toast('問題数を入力してください'); return; }
    if (session && !confirm('途中のセッションを破棄して新しく始めますか？')) return;
    session = { total: n, done: 0, cur: -1, phase: 'ask', last: null, log: [],
      learnBefore: WQ.learnDegree(book.words), startedAt: Date.now() };
    nextQuestion();
  });
  $('resumeBtn').addEventListener('click', () => { renderQuiz(); });

  function nextQuestion() {
    // .py: 各問の前に学習度が0なら終了、規定回数に達したら終了
    if (session.done >= session.total || WQ.learnDegree(book.words) === 0) return finish();
    session.cur = WQ.selectIndex(book.words);
    session.phase = 'ask'; session.last = null;
    save(K_SESSION, session);
    renderQuiz();
  }

  function renderQuiz() {
    const w = book.words[session.cur];
    if (!w) { session = null; save(K_SESSION, null); return renderHome(); }
    show('quiz');
    $('qWord').textContent = w.word;
    $('qLearn').textContent = WQ.fmtLearn(WQ.learnDegree(book.words));
    const asking = session.phase === 'ask';
    $('qNum').textContent = '第 ' + (session.done + (asking ? 1 : 0)) + '/' + session.total + ' 問';
    $('answerForm').hidden = !asking; $('feedback').hidden = asking;
    if (asking) {
      $('answerInput').value = '';
      setTimeout(() => $('answerInput').focus(), 50);
    } else renderFeedback();
  }

  function renderFeedback() {
    const L = session.last, w = book.words[session.cur];
    $('fbMark').className = 'mark ' + (L.correct ? 'ok' : 'ng');
    $('fbMark').textContent = L.correct ? (L.overridden ? '⭕ 正解（正解にしました）' : '⭕ 正解') :
      (L.dunno ? '❌ わからない' : '❌ 不正解');
    $('fbAnswer').textContent = L.correct && !L.overridden ? w.meaning : '正解は「' + w.meaning + '」' +
      (L.input && !L.correct ? '（あなたの答え：' + L.input + '）' : '');
    $('fbStatus').textContent = '状態 ' + WQ.fmtStatus(L.before) + ' → ' + WQ.fmtStatus(L.after) +
      '　／　学習度 ' + WQ.fmtLearn(WQ.learnDegree(book.words));
    $('overrideBtn').hidden = L.correct || L.dunno;
    $('qLearn').textContent = WQ.fmtLearn(WQ.learnDegree(book.words));
    setTimeout(() => $('nextBtn').focus(), 50);
  }

  function answer(input, dunno) {
    if (session.phase !== 'ask') return;
    const w = book.words[session.cur];
    const correct = !dunno && WQ.isCorrect(input, w.meaning);
    const ch = WQ.applyResult(w, correct);
    session.done += 1; session.phase = 'feedback';
    session.last = { idx: session.cur, word: w.word, meaning: w.meaning, input: dunno ? '' : input,
      correct: correct, dunno: !!dunno, before: ch.before, after: ch.after, overridden: false };
    session.log.push(session.last);
    book.dirty = true; save(K_BOOK, book); save(K_SESSION, session);
    renderQuiz();
  }

  // IME 変換中の Enter で送信しないようにする
  $('answerInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.isComposing || e.keyCode === 229)) e.preventDefault();
  });
  $('answerForm').addEventListener('submit', (e) => {
    e.preventDefault();
    const v = $('answerInput').value;
    if (!WQ.normalizeAnswer(v)) { toast('答えを入力するか「わからない」を押してください'); return; }
    answer(v, false);
  });
  $('dunnoBtn').addEventListener('click', () => answer('', true));
  $('nextBtn').addEventListener('click', () => {
    if (WQ.learnDegree(book.words) === 0) return finish(); // .py: 回答後に学習度0なら終了
    nextQuestion();
  });
  $('overrideBtn').addEventListener('click', () => {
    const L = session.last; if (!L || L.correct) return;
    const w = book.words[L.idx];
    const ch = WQ.overrideToCorrect(w, L.before);
    L.after = ch.after; L.correct = true; L.overridden = true;
    session.log[session.log.length - 1] = L;
    save(K_BOOK, book); save(K_SESSION, session);
    renderFeedback();
  });
  $('quitBtn').addEventListener('click', () => {
    if (session && session.phase === 'feedback' && session.done >= session.total) return finish();
    renderHome();
  });

  // ---------- 結果 ----------
  function finish() {
    const s = session; if (!s) return renderHome();
    const after = WQ.learnDegree(book.words);
    const correct = s.log.filter((x) => x.correct).length;
    if (s.log.length) {
      history.unshift({ date: Date.now(), n: s.log.length, correct: correct, learnBefore: s.learnBefore, learnAfter: after });
      history = history.slice(0, 50); save(K_HIST, history);
    }
    session = null; save(K_SESSION, null);
    show('result');
    $('rScore').textContent = correct + ' / ' + s.log.length + ' 正解';
    $('rLearn').textContent = WQ.fmtLearn(s.learnBefore) + ' → ' + WQ.fmtLearn(after);
    $('rAllDone').hidden = after !== 0;
    const ol = $('rList'); ol.innerHTML = '';
    for (const x of s.log) {
      const li = document.createElement('li');
      const m = document.createElement('span'); m.className = x.correct ? 'ok' : 'ng';
      m.textContent = x.correct ? '⭕ ' : '❌ ';
      li.appendChild(m);
      li.appendChild(document.createTextNode(x.word + '：' + x.meaning +
        (x.correct ? '' : (x.input ? '（' + x.input + '）' : '（わからない）')) +
        '　' + WQ.fmtStatus(x.before) + '→' + WQ.fmtStatus(x.after)));
      ol.appendChild(li);
    }
  }
  $('rHomeBtn').addEventListener('click', renderHome);

  // ---------- 起動 ----------
  if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => navigator.serviceWorker.register('./sw.js').catch(() => {}));
  }
  if (session && book) renderQuiz(); else renderHome();
})();
