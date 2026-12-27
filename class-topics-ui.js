/* 課堂講義：主題闖關畫面（左側欄、闖關地圖、單元關卡、完成關）
 * 依賴 class.html 的全域：ALL、SHOWN、TAUGHT、applyFilter、unitHtml、renderResults、saveTaught、esc、$
 * 純邏輯在 class-topics.js（ClassTopicsCore）。
 */
(function (root) {
  'use strict';
  var C = root.ClassTopicsCore;
  var TOPICS = [], STATE = { mode: 'home' }, inited = false;
  var LAST_KEY = 'ziyin_topic_last_v1';

  function h(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function island(cat) { return TOPICS.filter(function (t) { return t.cat === cat; })[0] || null; }
  function unitOf(st) { var isl = island(st.cat); return isl ? isl.units.filter(function (u) { return u.grade === st.grade; })[0] || null : null; }
  function qid(q) { return String(q['題目ID'] || q['題號']); }
  function hasApply(q) { return !!(root.GuidedApply && root.GuidedApply.has(qid(q))); }
  /* 過關狀態：''／'started'／'passed' */
  function statusOf(q) { return root.ClassResults ? root.ClassResults.status(qid(q), hasApply(q)) : ''; }
  function starCount(qs) { return qs.filter(function (q) { return statusOf(q) === 'passed'; }).length; }
  function taughtCount(qs) { return qs.filter(function (q) { return TAUGHT.has(String(q['題目ID'] || q['題號'])); }).length; }
  function gradeShort(g) { return g.replace('年級', ''); }

  function saveLast() {
    if (STATE.mode !== 'unit') return;
    try { root.localStorage.setItem(LAST_KEY, JSON.stringify(STATE)); } catch (e) { /* 存不了沒關係 */ }
  }
  function loadLast() {
    try { var v = JSON.parse(root.localStorage.getItem(LAST_KEY) || 'null'); return v && v.mode === 'unit' && unitOf(v) ? v : null; } catch (e) { return null; }
  }

  /* 切換畫面：寫進網址（可上一頁、重新整理）、套用篩選、重畫 */
  function go(st, push) {
    if (st.mode === 'unit' && !unitOf(st)) st = { mode: 'home' };
    if (st.mode === 'unit') {
      var n = unitOf(st).questions.length;
      st.idx = Math.max(0, Math.min(st.idx || 0, n));
    }
    var prevMode = STATE.mode;
    STATE = st;
    var q = C.stateQuery(st) || location.pathname.split('/').pop();
    try {
      if (push) history.pushState(st, '', q); else history.replaceState(st, '', q);
    } catch (e) { /* file:// 等情況 */ }
    document.body.classList.toggle('topic-all', st.mode === 'all');
    document.body.classList.toggle('topic-mode', st.mode !== 'all');
    document.body.classList.remove('topic-nav-open');
    if (st.mode === 'unit') {
      ['fYear', 'fDiff', 'fTaught'].forEach(function (id) { $(id).value = ''; });
      $('fKaoguti').checked = false; $('fKw').value = '';
      $('fCat').value = st.cat; $('fGrade').value = st.grade;
      saveLast();
    } else if (st.mode === 'all' && prevMode !== 'all') {
      ['fGrade', 'fYear', 'fCat', 'fDiff', 'fTaught'].forEach(function (id) { $(id).value = ''; });
      $('fKaoguti').checked = false; $('fKw').value = '';
    }
    if (st.mode === 'all') $('fKw').value = st.kw || '';
    if (st.mode === 'home') $('fKw').value = '';
    renderNav();
    applyFilter();                   // 會呼叫 renderList → render()
    if (push) window.scrollTo(0, 0);
  }

  function search() {
    var kw = $('fKw').value.trim();
    if (!inited) return;
    if (STATE.mode !== 'all') {
      if (kw) go({ mode: 'all', kw: kw }, true);
      return;
    }
    STATE = kw ? { mode: 'all', kw: kw } : { mode: 'all' };
    try { history.replaceState(STATE, '', C.stateQuery(STATE)); } catch (e) { /* file:// */ }
    applyFilter();
  }

  /* ── 左側欄 ── */
  function renderNav() {
    var nav = $('topicNav');
    if (!nav) return;
    var html = '<button class="tn-home' + (STATE.mode === 'home' ? ' on' : '') + '" data-tn="home">🗺️ 闖關地圖</button>';
    TOPICS.forEach(function (isl) {
      var open = STATE.mode === 'unit' && STATE.cat === isl.cat;
      html += '<div class="tn-isl' + (open ? ' open' : '') + '" style="--cat:' + isl.color + '">' +
        '<button class="tn-isl-head" data-tn="isl" data-cat="' + h(isl.cat) + '"><span class="tn-ico">' + isl.icon + '</span><span class="tn-name">' + h(isl.cat) + '</span><span class="tn-cnt">' + isl.total + '</span></button>' +
        '<div class="tn-units">' + isl.units.map(function (u) {
          var on = open && STATE.grade === u.grade;
          var t = taughtCount(u.questions), s = starCount(u.questions);
          return '<button class="tn-unit' + (on ? ' on' : '') + '" data-tn="unit" data-cat="' + h(isl.cat) + '" data-grade="' + h(u.grade) + '">' +
            h(u.grade) + '<small>' + u.questions.length + ' 題' + (s ? '・⭐ ' + s : '') + (t ? '・已教 ' + t : '') + '</small></button>';
        }).join('') + '</div></div>';
    });
    html += '<button class="tn-all' + (STATE.mode === 'all' ? ' on' : '') + '" data-tn="all">📋 全部題目（篩選、列印、快速測驗）</button>';
    nav.innerHTML = html;
  }

  /* ── 闖關地圖 ── */
  function homeHtml() {
    var last = loadLast();
    var lastBtn = '';
    if (last) {
      var lu = unitOf(last), lq = lu.questions[last.idx];
      lastBtn = '<button class="tp-continue" data-tn="unit" data-cat="' + h(last.cat) + '" data-grade="' + h(last.grade) + '" data-idx="' + last.idx + '">▶ 繼續上次：' +
        h(last.cat) + '・' + h(last.grade) + (lq ? '　第 ' + (last.idx + 1) + ' 關（' + h(C.shortLabel(lq)) + '）' : '　完成關') + '</button>';
    }
    return '<div class="tp-hero"><div><h2>字音形・闖關地圖</h2><p>選一座島、選年級出發。每一題是一關：先自己做 → 一起動腦 → 換個句子，新句子第一次就全對就過關 ⭐。</p>' + lastBtn + '</div></div>' +
      '<div class="tp-map">' + TOPICS.map(function (isl) {
        return '<div class="tp-isl" style="--cat:' + isl.color + '"><div class="tp-isl-head"><span class="tp-ico">' + isl.icon + '</span><div><b>' + h(isl.cat) + '</b><small>' + h(isl.tag) + '</small></div></div>' +
          isl.units.map(function (u) {
            var t = taughtCount(u.questions), n = u.questions.length, s = starCount(u.questions);
            return '<button class="tp-unit" data-tn="unit" data-cat="' + h(isl.cat) + '" data-grade="' + h(u.grade) + '"><span class="tp-g">' + gradeShort(u.grade) + '</span><span class="tp-un">' + h(u.grade) + '</span>' +
              '<span class="tp-prog"><i style="width:' + Math.round(t / n * 100) + '%"></i></span><small>' + (s ? '⭐ ' + s + '・' : '') + (t ? '已教 ' + t + '/' : '') + n + ' 題</small></button>';
          }).join('') + '</div>';
      }).join('') + '</div>';
  }

  /* ── 單元：橫幅＋關卡＋這一關 ── */
  function unitHtmlTop(isl, u) {
    var n = u.questions.length, idx = STATE.idx;
    var steps = u.questions.map(function (q, i) {
      var done = TAUGHT.has(String(q['題目ID'] || q['題號']));
      return '<button class="tp-step' + (i === idx ? ' on' : '') + (done ? ' done' : '') + '" data-tn="step" data-idx="' + i + '" title="' + h(q['題目重點'] || '') + '">' +
        '<span class="tp-dot">' + (done ? '✓' : (i + 1)) + markHtml(q) + '</span><span class="tp-lab">' + h(C.shortLabel(q)) + '</span></button>';
    }).join('') + '<button class="tp-step fin' + (idx === n ? ' on' : '') + '" data-tn="step" data-idx="' + n + '"><span class="tp-dot">🏁</span><span class="tp-lab">完成</span></button>';
    return '<div class="tp-banner" style="--cat:' + isl.color + '"><span class="tp-ico big">' + isl.icon + '</span><div class="tp-btext">' +
      '<span class="tp-pill">' + h(isl.cat) + '</span><h2>' + h(isl.cat) + '・' + h(u.grade) + '</h2><p>' + h(isl.tag) + '</p>' +
      '<button class="tp-back" data-tn="home">← 回闖關地圖</button><button class="tp-navbtn" data-tn="navtoggle">☰ 主題</button></div></div>' +
      '<div class="tp-steps" style="--cat:' + isl.color + '">' + steps + '</div>';
  }

  function markHtml(q) {
    var s = statusOf(q);
    return '<i class="tp-mark" data-mark="' + h(qid(q)) + '">' + (s === 'passed' ? '<span aria-label="過關">⭐</span>' : s ? '<span aria-label="再練練">↻</span>' : '') + '</i>';
  }

  /* 做完一題 → 更新關卡和側欄的星星（不重畫題目，學生可能正在做） */
  function refreshMarks() {
    if (!inited || STATE.mode === 'all') return;
    renderNav();
    var u = STATE.mode === 'unit' && unitOf(STATE);
    if (!u) return;
    u.questions.forEach(function (q) {
      var el = document.querySelector('.tp-mark[data-mark="' + qid(q) + '"]');
      if (el) el.outerHTML = markHtml(q);
    });
  }

  /* ── 這一關的題目卡：先自己做，再看比較表 ──
     沿用 class.html 的 unitHtml，只調整單元畫面的順序；「全部題目」、投影、列印不受影響。 */
  var TRY = {};     // 題目ID → { picks: [選過的], unsure, table }，只留在這個分頁

  function guidedName(q) {
    return ['GuidedPY', 'GuidedCZ', 'GuidedCY', 'GuidedXJ', 'GuidedSD'].filter(function (k) { return root[k] && root[k].qualifies(q); })[0] || '';
  }

  function tryState(q) {
    var s = TRY[qid(q)] || (TRY[qid(q)] = { picks: [], unsure: false, table: false });
    var ans = String(getAnswer(q) || ''), last = s.picks[s.picks.length - 1];
    s.right = s.picks.length > 0 && last === ans;
    // 有一起動腦的題選一次就往下走；沒有的可以再想一次
    s.done = s.right || s.unsure || s.picks.length >= (guidedName(q) ? 1 : 2);
    return s;
  }

  function tryHtml(q) {
    var s = tryState(q), text = q['完整題目與選項'], opts = parseOptions(text), ans = String(getAnswer(q));
    var guided = !!guidedName(q), reveal = s.right || (s.done && !guided);
    var stem = text.slice(0, text.search(/[（(][1-4１-４][)）]/)).trim();
    var msg = '';
    if (s.right) msg = '✅ 答對了！' + (guided ? (hasApply(q) ? '換沒看過的句子，看看是不是真的會了。' : '到「一起動腦」說說看為什麼。') : '');
    else if (s.done && guided) msg = (s.unsure ? '不確定沒關係。' : '這個選項不對，先別急著看答案。') + '到「一起動腦」一步一步找出原因。';
    else if (s.done) msg = '答案是 (' + h(ans) + ')。看看下面的比較表，想想為什麼。';
    else if (s.picks.length) msg = '這個選項不對。再讀一次題目，還可以選一次。';
    if (s.done && !guided && String(q['記憶訣竅'] || '').trim()) msg += '<div class="tp-tip">🧠 ' + h(q['記憶訣竅']) + '</div>';
    return '<div class="q-text">' + h(stem) + '</div><div class="tp-opts">' + opts.map(function (o) {
      var key = String(o.key), cls = reveal && key === ans ? ' ok' : s.picks.indexOf(key) >= 0 ? ' no' : '';
      return '<button type="button" class="tp-opt' + cls + '" data-tn="try" data-key="' + key + '"' + (s.done || cls ? ' disabled' : '') + '><b>(' + key + ')</b> ' + h(o.text) + '</button>';
    }).join('') + '</div>' +
      (msg ? '<div class="tp-msg' + (s.right ? ' ok' : '') + '" role="status" tabindex="-1">' + msg + '</div>' : '') +
      (s.done ? '<button type="button" class="tp-small" data-tn="retry">↺ 重選</button>'
        : '<button type="button" class="tp-small" data-tn="try" data-key="?">🤔 我不確定</button>');
  }

  function canTry(q) {
    var opts = parseOptions(q['完整題目與選項']);
    return !!(opts && opts.length === 4 && getAnswer(q));
  }

  function paintTry(q) {
    var card = document.querySelector('.tp-card .lesson-unit');
    if (!card) return;
    var s = tryState(q), box = card.querySelector('.tp-try');
    if (box) box.innerHTML = tryHtml(q);
    var guided = card.querySelector('.tp-do .btn-guided'), apply = card.querySelector('[data-tn="apply"]');
    if (apply) { apply.hidden = !s.right; }
    if (guided) guided.classList.toggle('tp-main', s.done && !(s.right && apply));
    var table = card.querySelector('.table-section'), more = card.querySelector('.tp-more');
    if (table && more) {
      var open = s.table || (s.done && !guided);
      table.classList.toggle('tp-shut', !open);
      more.setAttribute('aria-expanded', open);
      more.textContent = open ? '📊 收起比較表' : '📊 看比較表（裡面有答案，做完再看）';
    }
  }

  function arrangeCard(q) {
    var card = document.querySelector('.tp-card .lesson-unit');
    var ask = card && card.querySelector('.question-section'), table = card && card.querySelector('.table-section');
    if (!ask) return;
    if (canTry(q)) {
      ask.querySelector('.q-label').textContent = '📝 先自己做做看';
      ask.querySelector('.q-text').classList.add('tp-full');      // 完整題目只留給列印
      ask.insertAdjacentHTML('beforeend', '<div class="tp-try"></div>');
    }
    var acts = document.createElement('div');
    acts.className = 'tp-do';
    if (hasApply(q)) acts.innerHTML = '<button type="button" class="tp-main" data-tn="apply" hidden>換個句子用用看 →</button>';
    card.querySelectorAll('.unit-head .btn-guided, .unit-head .btn-zhu').forEach(function (b) { acts.appendChild(b); });
    if (acts.children.length) ask.appendChild(acts);
    if (table) {
      card.insertBefore(ask, table);
      if (table.textContent.trim()) table.insertAdjacentHTML('beforebegin', '<button type="button" class="tp-more" data-tn="table"></button>');
    }
    var ans = ask.querySelector('.ans-wrap'), ref = card.querySelector('.ref-toggle');   // 給老師的放一起
    if (ans && ref) { ref.parentNode.insertBefore(ans, ref); ans.querySelector('.ans-toggle').textContent = '👁 顯示答案（給老師）'; }
    paintTry(q);
  }

  function currentQuestion() {
    var u = STATE.mode === 'unit' && unitOf(STATE);
    return (u && u.questions[STATE.idx]) || null;
  }

  function pickOption(key) {
    var q = currentQuestion();
    if (!q) return;
    var s = tryState(q);
    if (s.done) return;
    if (key === '?') s.unsure = true; else s.picks.push(key);
    tryState(q);
    if (root.ClassResults && s.picks.length + (s.unsure ? 1 : 0) === 1) ClassResults.add(qid(q), 'try', s.right ? 1 : 0, 1);
    paintTry(q);
    var msg = document.querySelector('.tp-msg');
    if (msg) msg.focus({ preventScroll: true });
    var acts = document.querySelector('.tp-do');      // 接下來要按的按鈕要看得到
    if (acts && s.done) acts.scrollIntoView({ block: 'nearest' });
  }

  /* 「換個句子」做完後接下一關；不在單元裡或正在投影就回傳 null */
  function nextStep(uid) {
    var q = currentQuestion(), proj = $('projector');
    if (!q || qid(q) !== String(uid) || (proj && proj.classList.contains('active'))) return null;
    return { label: STATE.idx === unitOf(STATE).questions.length - 1 ? '完成這個單元 →' : '下一關 →' };
  }
  /* 換關：關卡列貼齊畫面上緣，題目和選項才看得完整 */
  function goStep(idx) {
    go({ mode: 'unit', cat: STATE.cat, grade: STATE.grade, idx: idx }, true);
    var bar = document.querySelector('.tp-steps');
    if (bar) window.scrollTo(0, Math.max(0, bar.getBoundingClientRect().top + window.pageYOffset - 6));
  }
  function goNext() { goStep(STATE.idx + 1); }

  function stepFoot(n) {
    var idx = STATE.idx;
    return '<div class="tp-foot">' +
      (idx > 0 ? '<button class="tp-prev" data-tn="step" data-idx="' + (idx - 1) + '">← 上一關</button>' : '<span></span>') +
      (idx < n ? '<button class="tp-next" data-tn="step" data-idx="' + (idx + 1) + '">' + (idx === n - 1 ? '完成這個單元 →' : '下一關 →') + '</button>' : '') + '</div>';
  }

  function doneHtml(isl, u) {
    var rows = u.questions.map(function (q, i) {
      var id = String(q['題目ID'] || q['題號']);
      var line = root.ClassResults ? ClassResults.line(id) : '';
      return '<li><button class="tp-dlink" data-tn="step" data-idx="' + i + '">' + ({ passed: '⭐', started: '↻' }[statusOf(q)] || '○') + ' 第 ' + (i + 1) + ' 關　' + h(C.shortLabel(q)) +
        '<small>' + h(q['年度']) + ' 年第 ' + h(q['題號']) + ' 題' + (TAUGHT.has(id) ? '・已教過' : '') + '</small></button>' + (line ? '<div class="tp-dres">📊 ' + h(line) + '</div>' : '') + '</li>';
    }).join('');
    var t = taughtCount(u.questions), n = u.questions.length, s = starCount(u.questions);
    return '<div class="tp-done"><h3>🏁 ' + h(isl.cat) + '・' + h(u.grade) + '：⭐ 過關 ' + s + ' / ' + n + ' 題</h3>' +
      '<p class="tp-note">' + (s === n ? '全部過關了！過幾天再回來做一次，看看是不是還記得。' : '⭐ 過關　↻ 再練練　○ 還沒做。點一下就能回到那一關。') + '</p>' +
      '<ul class="tp-dlist">' + rows + '</ul>' +
      '<h4 class="tp-forteacher">給老師（已教 ' + t + ' / ' + n + ' 題）</h4><div class="tp-actions">' +
      '<button class="tp-act" data-tn="markall">✅ 這個單元全部標記已教</button>' +
      '<a class="tp-act" href="words.html?taught=1">📝 產生複習短文（已教過的題目）</a>' +
      '<button class="tp-act" data-tn="proj">▶ 投影這個單元</button>' +
      '<button class="tp-act" data-tn="print">🖨️ 列印這個單元講義</button></div>' +
      '<p class="tp-note">隔幾天後回到這個單元，打開題目的「一起動腦」做「換個句子」，📊 會顯示「第一次 → 隔天」的對照。</p></div>';
  }

  /* class.html 的 renderList 先問這裡：回傳 true 表示已畫好（闖關地圖／單元），false 用原本的全部列表 */
  function render() {
    if (!inited || STATE.mode === 'all') return false;
    var grid = $('grid');
    if (STATE.mode === 'home') { grid.innerHTML = homeHtml(); return true; }
    var isl = island(STATE.cat), u = unitOf(STATE);
    if (!u) { go({ mode: 'home' }, false); return true; }
    var n = u.questions.length;
    var body = STATE.idx < n ? unitHtml(u.questions[STATE.idx]) : doneHtml(isl, u);
    grid.innerHTML = unitHtmlTop(isl, u) + '<div class="tp-card">' + body + '</div>' + stepFoot(n);
    if (STATE.idx < n) arrangeCard(u.questions[STATE.idx]);
    if (root.renderResults) renderResults();
    var on = grid.querySelector('.tp-step.on');
    if (on && on.scrollIntoView) { try { on.scrollIntoView({ block: 'nearest', inline: 'center' }); } catch (e) { /* 舊瀏覽器 */ } }
    return true;
  }

  function onClick(e) {
    var b = e.target.closest('[data-tn]');
    if (!b) return;
    var a = b.getAttribute('data-tn');
    if (a === 'home') return go({ mode: 'home' }, true);
    if (a === 'all') return go({ mode: 'all' }, true);
    if (a === 'navtoggle') { document.body.classList.toggle('topic-nav-open'); return; }
    if (a === 'isl') {
      var isl = island(b.getAttribute('data-cat'));
      if (isl) go({ mode: 'unit', cat: isl.cat, grade: isl.units[0].grade, idx: 0 }, true);
      return;
    }
    if (a === 'unit') return go({ mode: 'unit', cat: b.getAttribute('data-cat'), grade: b.getAttribute('data-grade'), idx: Number(b.getAttribute('data-idx')) || 0 }, true);
    if (a === 'try') return pickOption(b.getAttribute('data-key'));
    if (a === 'retry' || a === 'table') {
      var cq = currentQuestion();
      if (!cq) return;
      if (a === 'retry') delete TRY[qid(cq)];
      else TRY[qid(cq)].table = b.getAttribute('aria-expanded') !== 'true';
      paintTry(cq);
      if (a === 'retry') { var first = document.querySelector('.tp-opt'); if (first) first.focus({ preventScroll: true }); }
      return;
    }
    if (a === 'apply') return root.GuidedApply.open(qid(currentQuestion()), { mod: guidedName(currentQuestion()) });
    if (a === 'step') return goStep(Number(b.getAttribute('data-idx')));
    if (a === 'markall') {
      var u = unitOf(STATE);
      if (!u || !confirm('把「' + STATE.cat + '・' + STATE.grade + '」' + u.questions.length + ' 題全部標記為已教過？')) return;
      u.questions.forEach(function (q) { TAUGHT.add(String(q['題目ID'] || q['題號'])); });
      saveTaught(); renderNav(); render();
      return;
    }
    if (a === 'proj') { if (root.enterProjector) enterProjector(); return; }
    if (a === 'print') return printUnit();
  }

  /* 列印這個單元：暫時把單元所有題目卡畫出來再印，印完回到原畫面 */
  function printUnit() {
    var grid = $('grid');
    grid.innerHTML = SHOWN.map(function (q) { return unitHtml(q); }).join('');
    if (root.renderResults) renderResults();
    document.body.classList.add('topic-printing');
    var restore = function () { document.body.classList.remove('topic-printing'); render(); };
    window.addEventListener('afterprint', restore, { once: true });
    window.print();
  }

  /* 從資料載入完成後呼叫：建島、讀網址（含 ?guided= ?q= 直接進那題的單元） */
  function init() {
    TOPICS = C.buildTopics(ALL);
    inited = true;
    var st = C.parseState(location.search), p;
    try { p = new URLSearchParams(location.search); } catch (e) { p = null; }
    var deep = p && (p.get('guided') || p.get('q'));
    if (deep) {
      var loc = C.locate(TOPICS, deep);
      if (loc) st = { mode: 'unit', cat: loc.cat, grade: loc.grade, idx: loc.idx };
    }
    if (!document.getElementById('topicNav')) return false;
    var bar = document.querySelector('.action-bar');
    if (bar && !bar.querySelector('.tn-backmap')) bar.insertAdjacentHTML('afterbegin', '<button class="btn btn-reset tn-backmap" data-tn="home">🗺️ 闖關地圖</button>');
    document.addEventListener('click', onClick);
    window.addEventListener('popstate', function (e) { go(e.state || C.parseState(location.search), false); });
    // 已教過（另一個分頁或卡片上的按鈕）變了 → 側欄與關卡打勾更新
    window.addEventListener('storage', function (e) { if (e.key === 'taught_questions_v1' && STATE.mode !== 'all') renderNav(); });
    window.addEventListener('class-results-change', refreshMarks);
    // 保留 ?guided= 讓 openFromUrl 接著打開一起動腦
    if (st.mode === 'home' && $('fKw').value.trim()) st = { mode: 'all', kw: $('fKw').value.trim() };
    go(st, false);
    if (deep) { try { history.replaceState(STATE, '', C.stateQuery(STATE) + (p.get('guided') ? '&guided=' + encodeURIComponent(deep) : '')); } catch (e) { /* 略 */ } }
    return true;
  }

  root.ClassTopics = { nextStep: nextStep, goNext: goNext, init: init, render: render, go: go, search: search, state: function () { return STATE; }, refreshNav: function () { if (inited) renderNav(); }, printUnit: printUnit };
})(typeof window !== 'undefined' ? window : globalThis);
