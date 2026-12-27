// zhu-board.js — 首頁與各畫面切換 ＋ 查一個字 ＋ 選好的語詞
(function () {
  'use strict';

  ZhuCore.init(window.localStorage);
  var boardState = ZhuCore.state;
  var supExpanded = false;

  var $ = function (id) { return document.getElementById(id); };
  var index, radicals;

  function renderPrep() {
    if (!window.ZhuPrep) return;
    window.ZhuPrep.render($('view-prep'), {
      getSelectedChars: ZhuCore.getSelectedChars,
      getTaughtChars: ZhuCore.getTaughtChars,
      isTaughtChar: ZhuCore.isTaughtChar,
      onToggleChar: function (char, questionId) {
        var selected = ZhuCore.getSelectedChars().some(function (entry) { return entry.char === char; });
        if (selected) ZhuCore.removeSelectedChar(char);
        else ZhuCore.addSelectedChar(char, questionId);
        renderPrep();
      },
      onClearSelection: function () {
        ZhuCore.setSelectedChars([]);
        renderPrep();
      },
      onToggleTaught: function (char) {
        if (!ZhuCore.setTaughtChar(char, !ZhuCore.isTaughtChar(char), null)) {
          alert('已教紀錄無法儲存，請確認瀏覽器儲存空間。');
          return;
        }
        renderPrep();
        renderTaughtButton();
      },
      onResetTaught: function () {
        if (!confirm('確定要清除字主板手動標記的已教字嗎？\n（講義上標記「已教過」的題目不受影響，要取消請到講義。）')) return;
        if (!ZhuCore.resetTaughtChars()) {
          alert('已教紀錄無法清除，請確認瀏覽器儲存空間。');
          return;
        }
        renderPrep();
        renderTaughtButton();
      },
      onStart: function () {
        enterSelectedBoard(true);
      },
    });
  }

  /* 畫面：home 首頁／lead 帶全班練／sheet 印練習紙／board 查一個字／prep 挑字／practice 整張練習卷／projector 上課畫面 */
  var VIEWS = {
    home: { title: '字主板' },
    lead: { title: '帶全班練', back: 'home', label: '← 首頁' },
    sheet: { title: '印練習紙', back: 'home', label: '← 首頁' },
    board: { title: '查一個字', back: 'home', label: '← 首頁' },
    prep: { title: '從考過的字裡挑', back: 'board', label: '← 查一個字' },
    practice: { title: '照課本範圍出練習卷', back: 'sheet', label: '← 印練習紙' },
    projector: { title: '帶全班練' },
  };
  var currentMode = 'home';
  var leadFrom = 'lead';       // 上課畫面按「回去」要回哪裡

  function switchMode(mode, fromHistory) {
    if (mode === 'projector' && !boardState.char) mode = 'lead';
    if (mode === 'projector' && currentMode !== 'projector') leadFrom = currentMode === 'board' ? 'board' : 'lead';
    var changed = mode !== currentMode;
    currentMode = mode;
    // 平板的「上一頁」要能回到前一個畫面，不是整個離開
    if (!fromHistory && changed) try { window.history.pushState({ zhu: mode }, ''); } catch (e) {}

    Object.keys(VIEWS).forEach(function (name) { $('view-' + name).classList.toggle('hidden', name !== mode); });
    document.body.setAttribute('data-view', mode);
    $('viewTitle').textContent = VIEWS[mode].title;
    $('btnBack').classList.toggle('hidden', !VIEWS[mode].back);
    $('btnBack').textContent = VIEWS[mode].label || '';
    if (window.ZhuProjector) window.ZhuProjector.exit();
    if (changed && !fromHistory) window.scrollTo(0, 0);
    renderView();
    renderBasket();
  }

  function renderView() {
    if (currentMode === 'practice' && window.ZhuPractice) { window.ZhuPractice.render($('view-practice')); return; }
    if (!index) return;        // 題庫還在載入，載好會再畫一次
    if (currentMode === 'lead') renderLead();
    if (currentMode === 'sheet') renderSheetPick();
    if (currentMode === 'prep') renderPrep();
    if (currentMode === 'board') render();
    if (currentMode === 'projector') {
      window.ZhuProjector.enter($('view-projector'), boardState, index, ZhuCore.getStore(), function () {
        alert('筆跡空間已滿，請先回首頁清除筆跡。');
      }, {
        backLabel: leadFrom === 'board' ? '← 回去看字' : '← 題目清單',
        onBack: function () { switchMode(leadFrom); },
        onDone: function () {
          if (!ZhuCore.setQuestionTaught(boardState.contextQuestionId, true)) alert('已教過的紀錄沒有存進去，請確認瀏覽器儲存空間。');
          switchMode('lead');
        },
      });
    }
  }

  function renderLead() {
    var taught = ZhuCore.taughtQuestionIds();
    ZhuPick.render($('leadList'), {
      mode: 'lead',
      isTaught: function (id) { return taught.indexOf(id) >= 0; },
      onStart: function (entry) { startLead(entry.chars[0], entry.id); },
    });
  }

  function renderSheetPick() {
    ZhuPick.render($('sheetList'), { mode: 'sheet', isTaught: function () { return false; }, onBasket: renderBasket });
  }

  function startLead(char, questionId) {
    boardState.char = char;
    boardState.contextQuestionId = questionId ? String(questionId) : null;
    switchMode('projector');
  }

  function enterBoardFromPrep(char, questionId) {
    switchMode('board');
    showChar(char, questionId);
  }

  function enterSelectedBoard(useQuestionContext) {
    var selected = ZhuCore.getSelectedChars();
    if (!selected.length) {
      switchMode('board');
      return;
    }
    var active = Math.min(ZhuCore.getActiveSelectedIndex(), selected.length - 1);
    ZhuCore.setActiveSelectedIndex(active);
    enterBoardFromPrep(
      selected[active].char,
      useQuestionContext ? selected[active].contextQuestionId : null
    );
  }

  document.querySelectorAll('[data-mode]').forEach(function (btn) {
    btn.onclick = function () {
      var mode = btn.getAttribute('data-mode');
      if (mode === 'board') openLookup();
      else switchMode(mode);
    };
  });
  $('btnBack').onclick = function () { switchMode(VIEWS[currentMode].back); };
  window.addEventListener('popstate', function (e) {
    var mode = e.state && e.state.zhu;
    if (VIEWS[mode]) switchMode(mode, true);
  });

  /* 從首頁按「查一個字」：從空的開始，游標直接放在輸入格 */
  function openLookup() {
    boardState.char = null;
    boardState.contextQuestionId = null;
    $('kw').value = '';
    if ($('noCharsNote')) $('noCharsNote').remove();
    showTab('words');
    switchMode('board');
    $('kw').focus();
  }

  // ── 載入 ────────────────────────────────────────────────
  function boot() {
    $('status').textContent = '載入題庫中…';
    $('status').classList.remove('hidden');

    ZhuCore.boot(function () {
      index = ZhuCore.getIndex();
      radicals = ZhuCore.getRadicals();
      $('status').classList.add('hidden');
      if (!openFromUrl()) switchMode(currentMode, true);
      // 辭典詞條晚一點到：讀音分欄改用辭典的，不重畫手寫區（學生可能已經在寫）
      ZhuCore.loadDict(function (ok) { if (ok && boardState.char) { renderCompare(); renderSupWords(); } });
    }, function (err) {
      $('status').innerHTML = '';
      var msg = document.createElement('p');
      msg.textContent = '載入失敗：' + err.message + '（請確認網路連線）';
      var retry = document.createElement('button');
      retry.className = 'btn btn-primary';
      retry.textContent = '重試';
      retry.onclick = boot;
      $('status').appendChild(msg);
      $('status').appendChild(retry);
    });
  }

  /* 從講義「✍️ 寫寫看」進來：zhu.html?q=題目ID（帶題目情境、考點字加入佇列）或 ?char=字 */
  function openFromUrl() {
    var params;
    try { params = new URLSearchParams(window.location.search); } catch (e) { return false; }
    var qid = params.get('q'), ch = params.get('char');
    if (qid) {
      var chars = ZhuCore.charsOfQuestion(qid);
      if (chars.length) {
        // 只排這一題的字；以前是一直往後加，越用越長
        ZhuCore.setSelectedChars(chars.map(function (c) { return { char: c, contextQuestionId: qid }; }));
        switchMode('board', true);
        showChar(chars[0], qid);
        if (ZhuCore.getLesson().kind === 'sound') { showTab('words'); return true; }
        // 講義按「寫寫看」進來：這一題的語詞直接擺好，不用再按一次
        // 上一題自動擺進來的先收掉（筆跡還在），自己選的留著，才不會越積越多
        var store = ZhuCore.getStore(), added = [];
        store.get('lessonAuto', []).forEach(function (w) { ZhuCore.removeFromBasket(w.word, w.char); });
        lessonWords = {};
        chars.forEach(function (c) {
          ZhuData.optionWords(index, { char: c, contextQuestionId: qid }).forEach(function (w) {
            var had = ZhuCore.isInBasket(w.word, w.char);
            if (!had && !ZhuCore.addToBasket(w)) return;
            if (!had) added.push({ word: w.word, char: w.char });
            lessonWords[w.word + '@' + w.char] = true;
          });
        });
        store.set('lessonAuto', added);
        render();
        renderBasket();
        showTab('write');
        return true;
      }
      switchMode('board', true);
      showNoChars(qid);
      return true;
    }
    if (ch && /^[\u3400-\u9fff]$/.test(ch)) { switchMode('board', true); showChar(ch, null); return true; }
    var view = params.get('view');
    if (VIEWS[view] && view !== 'projector') { switchMode(view, true); return true; }
    return false;
  }

  /* 成語、詞義這類題目沒有單一的考點字：說清楚，並帶回講義 */
  function showNoChars(qid) {
    var note = document.createElement('div');
    note.id = 'noCharsNote';
    var p = document.createElement('p');
    p.textContent = '這一題考的不是單一個字的寫法或讀音，不適合在這裡練。';
    var link = document.createElement('a');
    link.className = 'btn btn-primary';
    link.href = 'class.html?guided=' + encodeURIComponent(qid);
    link.textContent = '到講義用「一起動腦」練這一題';
    note.appendChild(p);
    note.appendChild(link);
    $('boardEmpty').insertBefore(note, $('boardEmpty').firstChild);
  }

  // 講義在另一個分頁改了「已教過」→ 這裡馬上更新
  window.addEventListener('storage', function (e) {
    if (e.key !== 'taught_questions_v1' || !index) return;
    renderTaughtButton();
    if (currentMode === 'prep') renderPrep();
    if (currentMode === 'lead') renderLead();
  });

  // ── 字主板渲染 ──────────────────────────────────────────
  function showChar(char, contextQuestionId) {
    boardState.char = char;
    boardState.contextQuestionId = contextQuestionId || null;
    var selected = ZhuCore.getSelectedChars();
    var selectedIndex = selected.findIndex(function (entry) { return entry.char === char; });
    if (selectedIndex >= 0) ZhuCore.setActiveSelectedIndex(selectedIndex);
    supExpanded = false;
    render();
  }

  function renderQueueNav() {
    var nav = $('queueNav');
    if (!nav) return;
    var selected = ZhuCore.getSelectedChars();
    nav.innerHTML = '';
    // 查的是別的字就不顯示，免得和挑好的那幾個字混在一起
    var inQueue = selected.some(function (entry) { return entry.char === boardState.char; });
    nav.classList.toggle('hidden', !inQueue);
    if (!inQueue) return;

    var active = Math.min(ZhuCore.getActiveSelectedIndex(), selected.length - 1);
    if (active !== ZhuCore.getActiveSelectedIndex()) ZhuCore.setActiveSelectedIndex(active);

    var heading = document.createElement('div');
    heading.className = 'queue-heading';
    heading.innerHTML = '<strong>挑好的字</strong><span>' + (active + 1) + '／' + selected.length + '</span>';
    nav.appendChild(heading);

    var chars = document.createElement('div');
    chars.className = 'queue-chars';
    selected.forEach(function (entry, i) {
      var button = document.createElement('button');
      button.className = 'queue-char' + (i === active ? ' active' : '');
      button.textContent = (i + 1) + '. ' + entry.char;
      button.setAttribute('aria-label', '第 ' + (i + 1) + ' 個考點字：' + entry.char);
      button.setAttribute('aria-current', i === active ? 'true' : 'false');
      button.onclick = function () {
        ZhuCore.setActiveSelectedIndex(i);
        showChar(entry.char, entry.contextQuestionId);
      };
      chars.appendChild(button);
    });
    nav.appendChild(chars);

    // 目前字卡水平定位：只動 .queue-chars 的 scrollLeft，不碰 window.scrollY。
    // 禁用 scrollIntoView（會連 document 一起垂直捲動）。
    // queueNav 隱藏時 clientWidth/scrollWidth 皆為 0，條件不成立自動跳過。
    var activeChip = chars.children[active];
    if (activeChip && chars.scrollWidth > chars.clientWidth) {
      var charsRect = chars.getBoundingClientRect();
      var chipRect = activeChip.getBoundingClientRect();
      var chipLeft = chipRect.left - charsRect.left + chars.scrollLeft;
      var target = chipLeft - (chars.clientWidth - activeChip.offsetWidth) / 2;
      var maxScroll = chars.scrollWidth - chars.clientWidth;
      chars.scrollLeft = Math.min(maxScroll, Math.max(0, target));
    }

    var controls = document.createElement('div');
    controls.className = 'queue-controls';
    var previous = document.createElement('button');
    previous.className = 'btn';
    previous.textContent = '← 上一字';
    previous.disabled = active === 0;
    previous.onclick = function () {
      if (active === 0) return;
      var next = active - 1;
      ZhuCore.setActiveSelectedIndex(next);
      showChar(selected[next].char, selected[next].contextQuestionId);
    };
    var nextButton = document.createElement('button');
    nextButton.className = 'btn btn-primary';
    nextButton.textContent = '下一字 →';
    nextButton.disabled = active >= selected.length - 1;
    nextButton.onclick = function () {
      if (active >= selected.length - 1) return;
      var next = active + 1;
      ZhuCore.setActiveSelectedIndex(next);
      showChar(selected[next].char, selected[next].contextQuestionId);
    };
    controls.appendChild(previous);
    controls.appendChild(nextButton);
    nav.appendChild(controls);
  }

  /* 從講義進來時，這一題的語詞排前面；以前選的收在下面，才不會一打開看到別題的字 */
  var lessonWords = {};
  function renderWrite(words) {
    var full = function () { alert('筆跡空間已滿，請先回首頁清除筆跡。'); };
    var isLesson = function (w) { return lessonWords[w.word + '@' + w.char]; };
    var now = words.filter(isLesson), old = words.filter(function (w) { return !isLesson(w); });
    var split = now.length && old.length;
    ZhuWrite.renderWriteBoard($('writeBoard'), split ? now : words, ZhuCore.getStore(), full);
    if (!split) return;
    var more = document.createElement('details'), title = document.createElement('summary'), box = document.createElement('div');
    more.className = 'write-old';
    title.textContent = '之前選的語詞（' + old.length + ' 個）';
    more.appendChild(title);
    more.appendChild(box);
    ZhuWrite.renderWriteBoard(box, old, ZhuCore.getStore(), full);
    $('writeBoard').appendChild(more);
  }

  /* 還沒選語詞的時候，告訴老師下一步，並提供一鍵加入 */
  function renderWriteHint() {
    var box = $('writeBoard');
    if (ZhuCore.getBasket().length || !boardState.char || !index) return;
    var words = ZhuData.optionWords(index, boardState);
    var label = '＋ 寫這一題的語詞（' + words.length + ' 個）';
    if (!words.length) {
      var pub = typeof ZhuPublisherWords !== 'undefined' ? ZhuPublisherWords.wordsOf(boardState.char) : [];
      words = ZhuData.mergeSupplementWords(index, boardState, pub).slice(0, 4);
      label = '＋ 先寫這 ' + words.length + ' 個語詞';
    }
    box.innerHTML = '';
    box.className = 'write-empty';
    var p = document.createElement('p');
    p.textContent = '先選要寫的語詞，再到這裡寫：先看字描，再遮住字自己寫，最後對答案。';
    box.appendChild(p);
    if (!words.length) return;
    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'btn btn-primary';
    btn.id = 'btnQuickBasket';
    btn.textContent = label;
    btn.onclick = function () {
      for (var i = 0; i < words.length; i++) {
        if (!ZhuCore.isInBasket(words[i].word, words[i].char) && !ZhuCore.addToBasket(words[i])) {
          alert('儲存空間已滿，語詞沒存進去。請回首頁按「清除選好的語詞和筆跡」後再試。');
          break;
        }
      }
      render();
      renderBasket();
    };
    box.appendChild(btn);
  }

  function render() {
    var hasChar = Boolean(boardState.char);
    $('app').classList.toggle('hidden', !hasChar);
    $('boardEmpty').classList.toggle('hidden', hasChar);
    if (!hasChar) return;
    renderQueueNav();
    var basketWithReading = ZhuCore.getBasket().map(function (w) {
      return Object.assign({}, w, { read: readingInWord(w, w.char) });
    });
    renderWrite(basketWithReading);
    renderWriteHint();
    renderTaughtButton();
    renderBigChar();
    renderCompare();
    renderQuestions();
    renderOptionWords();
    renderSupWords();
    renderTabs();
  }

  /* 語詞／考過的題／寫寫看：一次只看一塊，不用往下捲 */
  var tab = 'words';
  function showTab(name) { tab = name; renderTabs(); }
  function renderTabs() {
    var counts = { words: 0, questions: index && boardState.char ? index.questionsOf(boardState.char).length : 0, write: ZhuCore.getBasket().length };
    document.querySelectorAll('#charTabs [data-tab]').forEach(function (b) {
      var name = b.getAttribute('data-tab'), on = name === tab;
      b.classList.toggle('active', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
      b.querySelector('span').textContent = counts[name] ? '（' + counts[name] + '）' : '';
      $('tab-' + name).classList.toggle('hidden', !on);
    });
  }

  function renderTaughtButton() {
    var button = $('btnTaught');
    if (!button) return;
    var char = boardState.char;
    button.classList.toggle('hidden', !char);
    if (!char) return;
    var taught = ZhuCore.isTaughtChar(char);
    button.classList.toggle('is-taught', taught);
    button.textContent = taught ? '✓ 已教｜取消' : '標記已教';
    button.setAttribute('aria-label', (taught ? '取消已教：' : '標記已教：') + char);
    button.setAttribute('aria-pressed', taught ? 'true' : 'false');
    var note = $('taughtNote');
    if (!note) {
      note = document.createElement('div');
      note.id = 'taughtNote';
      note.className = 'taught-note';
      button.parentNode.insertBefore(note, button.nextSibling);
    }
    var qs = ZhuCore.taughtQuestionsOf(char);
    note.textContent = qs.length
      ? '講義已教過：' + qs.map(function (q) { return q['年度'] + '年' + q['年級'] + '第' + q['題號'] + '題'; }).join('、')
      : (boardState.contextQuestionId && !taught ? '標記後，講義上這一題也會變成已教過' : '');
  }

  function renderBigChar() {
    $('bigChar').textContent = boardState.char;
    var lesson = ZhuCore.getLesson();
    $('soundNote').classList.toggle('hidden', !lesson || lesson.kind !== 'sound');   // 看這題考什麼，不是看字有幾個音

    var bits = [];
    var rad = radicals.radicalOf(boardState.char);
    if (rad) bits.push(rad + '部');   // 衝突或抓不到 → 不顯示，不硬掰

    var readings = charReadings(boardState.char);
    if (readings.length) bits.push(readings.join('／') + (readings.length > 1 ? '（多音字）' : ''));

    $('charMeta').innerHTML = '';
    if (bits.length) {
      $('charMeta').appendChild(document.createTextNode(bits.join('　')));
    }

    // 以錯字進入時要標出來，並顯示對應正字
    var asWrong = wrongCharInfo(boardState.char);
    if (asWrong) {
      var b = document.createElement('span');
      b.className = 'badge-wrong';
      b.textContent = '寫「' + asWrong.word + '」時，常把「' + asWrong.correct + '」寫成「' + boardState.char + '」';
      $('charMeta').appendChild(document.createElement('br'));
      $('charMeta').appendChild(b);
    }
  }

  /* 這個字的所有讀音：教育部《國語辭典簡編本》（zhu-concised-chars.js）；沒有資料才退回題庫語詞的第一個讀音 */
  function charReadings(char) {
    var rs = (typeof ZhuConcisedChars !== 'undefined' && ZhuConcisedChars[char]) || [];
    if (rs.length) return rs.slice();
    var one = firstBopomofo(char);
    return one ? [one] : [];
  }

  /* 統一輕聲寫法：˙ 放前面（簡編本寫法） */
  function normReading(r) {
    r = String(r || '').replace(/\s+/g, '');
    if (r.length > 1 && r.charAt(r.length - 1) === '˙') r = '˙' + r.slice(0, -1);
    return r;
  }

  /* 語詞裡這個字讀什麼：題庫破音字細目的注音優先，其次簡編本詞條，最後才是共用詞庫（有少數錯音） */
  function readingInWord(entry, char) {
    if (entry.bopomofo && !/\s/.test(entry.bopomofo.trim())) return normReading(entry.bopomofo);
    var entries = ZhuCore.dictWord(entry.word);
    if (entries.length) return ZhuLesson.readingIn(entry.word, char, { dict: ZhuCore.dictWord });
    if (typeof ZhuBopo === 'undefined' || !ZhuBopo.lookup) return '';
    var syl = ZhuBopo.lookup(entry.word);
    var at = entry.word.indexOf(char);
    return syl.length === entry.word.length && at >= 0 ? normReading(syl[at]) : '';
  }

  function firstBopomofo(char) {
    var w = index.wordsOf(char).filter(function (x) { return x.bopomofo; });
    return w.length ? w[0].bopomofo : '';
  }

  // 這個字是否曾被誤寫進別的語詞？（字本身沒有錯，只是用錯地方）
  // 正字直接讀索引帶過來的 correctChar —— 不要試圖從語詞回推，推不出來。
  function wrongCharInfo(char) {
    var hit = index.wordsOf(char).find(function (w) {
      return w.source === 'mistake' && w.wrongChar === char && w.correctChar;
    });
    return hit ? { correct: hit.correctChar, word: hit.word } : null;
  }

  function renderQuestions() {
    var box = $('questions');
    box.innerHTML = '';
    var qs = index.questionsOf(boardState.char);
    if (!qs.length) {
      box.textContent = '（題庫裡沒有這個字）';
      return;
    }
    qs.forEach(function (q) {
      var d = document.createElement('div');
      d.className = 'qcard' + (String(q['題目ID']) === String(boardState.contextQuestionId) ? ' active' : '');
      var meta = document.createElement('div');
      meta.className = 'qmeta';
      meta.textContent = q['年級'] + '　' + q['年度'] + ' 年　第 ' + q['題號'] + ' 題　' + q['類別'];
      var body = document.createElement('div');
      body.textContent = q['完整題目與選項'] || '';
      var link = document.createElement('a');
      link.className = 'qlink';
      link.href = 'class.html?guided=' + encodeURIComponent(q['題目ID']);
      link.textContent = '到講義看這一題';
      link.title = '回到課堂講義的這一題；有一起動腦的題目會直接打開';
      link.onclick = function (e) { e.stopPropagation(); };
      var lead = document.createElement('button');
      lead.type = 'button';
      lead.className = 'btn btn-primary qlead';
      lead.textContent = '▶ 帶全班練這一題';
      lead.onclick = function (e) { e.stopPropagation(); startLead(boardState.char, q['題目ID']); };
      d.appendChild(meta);
      d.appendChild(body);
      d.appendChild(lead);
      d.appendChild(link);
      if (q['教學策略']) {
        // 教學步驟是寫給老師的，只放這裡，不投影給學生
        var tips = document.createElement('details');
        tips.className = 'qtips';
        tips.onclick = function (e) { e.stopPropagation(); };
        var summary = document.createElement('summary');
        summary.textContent = '教學提示（老師看）';
        tips.appendChild(summary);
        tips.appendChild(document.createTextNode(q['教學策略']));
        d.appendChild(tips);
      }
      d.onclick = function () {
        // 再點一次同一題＝取消教學情境
        var same = String(q['題目ID']) === String(boardState.contextQuestionId);
        showChar(boardState.char, same ? null : q['題目ID']);
      };
      box.appendChild(d);
    });
  }

  function renderOptionWords() {
    var words = ZhuData.optionWords(index, boardState);
    // 直接查字（沒有教學情境）時整區不顯示 —— 沒有「本題」這回事
    $('optionPanel').classList.toggle('hidden', words.length === 0);
    var box = $('optionWords');
    box.innerHTML = '';
    words.forEach(function (w) { box.appendChild(chipFor(w, false)); });
  }

  function renderSupWords() {
    var publisherWords = typeof ZhuPublisherWords !== 'undefined' ? ZhuPublisherWords.wordsOf(boardState.char) : [];
    var all = ZhuData.mergeSupplementWords(index, boardState, publisherWords);
    var limit = ZhuData.SUPPLEMENT_VISIBLE;
    var readings = charReadings(boardState.char).map(normReading);
    var shown = supExpanded ? all : readings.length > 1 ? firstOfEachReading(all, readings) : all.slice(0, limit);

    var box = $('supWords');
    box.innerHTML = '';
    if (!shown.length) box.textContent = '（沒有補充詞）';
    if (readings.length > 1 && shown.length) {
      // 多音字：同一個讀音的語詞排在一起，方便比較「意思不同，讀音就不同」
      var groups = {}, other = [];
      readings.forEach(function (r) { groups[r] = []; });
      shown.forEach(function (w) {
        var r = readingInWord(w, boardState.char);
        if (groups[r]) groups[r].push(w); else other.push(w);
      });
      readings.concat(['']).forEach(function (r) {
        var list = r ? groups[r] : other;
        if (!list.length) return;
        var col = document.createElement('div');
        col.className = 'sup-reading-group';
        var head = document.createElement('div');
        head.className = 'sup-reading-head';
        head.textContent = r ? '讀 ' + r : '讀音未標';
        col.appendChild(head);
        list.forEach(function (w) { col.appendChild(chipFor(w, true)); });
        box.appendChild(col);
      });
    } else {
      shown.forEach(function (w) { box.appendChild(chipFor(w, true)); });
    }

    var btn = $('btnMore');
    var rest = all.length - shown.length;
    if (rest > 0 && !supExpanded) {
      btn.textContent = '還有 ' + rest + ' 個 ▾';
      btn.classList.remove('hidden');
      btn.onclick = function () { supExpanded = true; renderSupWords(); };
    } else {
      btn.classList.add('hidden');
    }
  }

  /* 多音字收合時，每個讀音各留 3 個，才比得出差別 */
  function firstOfEachReading(all, readings) {
    var count = {};
    return all.filter(function (w) {
      var r = readingInWord(w, boardState.char);
      if (readings.indexOf(r) < 0) return false;
      count[r] = (count[r] || 0) + 1;
      return count[r] <= 3;
    });
  }

  /* 容易混淆的字並排：考題考的就是分辨，不能一次只看一個字 */
  function renderCompare() {
    var panel = $('comparePanel'), box = $('compareGroups');
    if (!panel) return;
    var lesson = ZhuCore.getLesson();
    var seen = {};
    var groups = lesson ? lesson.groups.filter(function (g) {
      var key = g.cands.slice().sort().join('');   // 同一組字考過好幾題，只排一次
      if (g.kind !== 'shape' || seen[key]) return false;
      return (seen[key] = true);
    }) : [];
    panel.classList.toggle('hidden', !groups.length);
    box.innerHTML = '';
    groups.forEach(function (g) {
      var row = document.createElement('div');
      row.className = 'compare-group';
      g.cands.forEach(function (c) {
        var it = g.items.find(function (x) { return x.char === c; });
        var card = document.createElement('button');
        card.type = 'button';
        card.className = 'compare-card' + (c === boardState.char ? ' active' : '');
        card.title = '看「' + c + '」的語詞';
        [['strong', '', c], ['span', 'compare-word', it ? it.word + (it.read ? '　' + it.read : '') : ''], ['small', '', it ? it.why : (g.wrongChar === c ? '常被誤寫成這個字' : '')]].forEach(function (x) {
          if (!x[2]) return;
          var node = document.createElement(x[0]);
          node.className = x[1];
          node.textContent = x[2];
          card.appendChild(node);
        });
        card.onclick = function () { showChar(c, boardState.contextQuestionId); };
        row.appendChild(card);
      });
      box.appendChild(row);
    });
  }

  function sourceLabel(sources) {
    var groups = {};
    var publisherOrder = ['康軒', '翰林', '南一'];
    (sources || []).forEach(function (source) {
      if (!source || !source.publisher || !source.volume) return;
      if (!groups[source.publisher]) groups[source.publisher] = {};
      if (!groups[source.publisher][source.volume]) groups[source.publisher][source.volume] = [];
      if (source.source && groups[source.publisher][source.volume].indexOf(source.source) === -1) {
        groups[source.publisher][source.volume].push(source.source);
      }
    });
    return publisherOrder.filter(function (publisher) { return groups[publisher]; }).map(function (publisher) {
      var volumes = Object.keys(groups[publisher]).map(function (volume) {
        var kinds = groups[publisher][volume];
        return volume + (kinds.length ? '（' + kinds.join('、') + '）' : '');
      });
      return publisher + volumes.join('、');
    }).join('｜');
  }

  function displayBopomofo(entry) {
    if (entry.bopomofo) return entry.bopomofo;
    if (typeof ZhuBopo === 'undefined' || !ZhuBopo.lookup) return '';
    var syllables = ZhuBopo.lookup(entry.word);
    return syllables.length === entry.word.length ? syllables.join(' ') : '';
  }

  function chipFor(entry, isSup) {
    var c = document.createElement('span');
    c.className = 'chip' + (isSup ? ' sup' : '');
    var inBasket = ZhuCore.isInBasket(entry.word, entry.char);
    if (inBasket) c.classList.add('in-basket');
    var main = document.createElement('span');
    main.className = 'chip-main';
    var bopomofo = displayBopomofo(entry);
    main.textContent = entry.word + (bopomofo ? '（' + bopomofo + '）' : '');
    var action = document.createElement('button');
    action.type = 'button';
    action.className = 'chip-action';
    action.textContent = inBasket ? '✓' : '＋';
    action.setAttribute('aria-label', (inBasket ? '不要這個語詞：' : '選這個語詞：') + entry.word);
    action.title = inBasket ? '不要這個語詞' : '選這個語詞';
    c.appendChild(main);
    c.appendChild(action);
    var sourceText = sourceLabel(entry.publisherSources);
    if (sourceText) {
      var source = document.createElement('small');
      source.className = 'publisher-source';
      source.textContent = sourceText;
      c.appendChild(source);
    }
    var sourceTitle = (entry.publisherSources || []).map(function (item) {
      return item.publisher + item.volume + (item.source ? '（' + item.source + '）' : '');
    }).join('、');
    c.title = [entry.gloss, sourceTitle].filter(Boolean).join('\n');
    c.setAttribute('aria-label', entry.word + (sourceText ? '，來源：' + sourceText : ''));
    // 選取改由 ＋/✓ 小按鈕負責；chip 本體＝開解釋卡（spec A19 決議）
    action.onclick = function (ev) {
      ev.stopPropagation();
      if (inBasket) { ZhuCore.removeFromBasket(entry.word, entry.char); }
      else if (!ZhuCore.addToBasket(entry)) { alert('儲存空間已滿，語詞沒存進去。請回首頁按「清除選好的語詞和筆跡」後再試。'); }
      render();
      renderBasket();
    };
    c.onclick = function () {
      if (window.LookupCard) LookupCard.open(entry.word);
    };
    return c;
  }

  // ── 選好的語詞 ────────────────────────────────────────────────
  function renderBasket() {
    var basket = ZhuCore.getBasket();
    var show = basket.length > 0 && (currentMode === 'board' || currentMode === 'sheet');
    $('basket').classList.toggle('hidden', !show);
    document.body.classList.toggle('has-basket', show);   // 查字圓鈕往上讓，不擋「預覽列印」
    $('basketCount').textContent = basket.length;
    var box = $('basketItems');
    box.innerHTML = '';
    ZhuData.basketOps.sortByGrade(basket).forEach(function (item) {
      var s = document.createElement('span');
      s.className = 'chip';
      s.textContent = item.word + ' ×';
      s.onclick = function () {
        ZhuCore.removeFromBasket(item.word, item.char);
        renderView();
        renderBasket();
      };
      box.appendChild(s);
    });
    $('btnWordApplication').disabled = basket.length === 0;
  }

  // ── 事件 ────────────────────────────────────────────────
  $('btnLead').onclick = function () { switchMode('projector'); };
  document.querySelectorAll('#charTabs [data-tab]').forEach(function (b) { b.onclick = function () { showTab(b.getAttribute('data-tab')); }; });
  $('btnSearch').onclick = function () {
    var c = $('kw').value.trim();
    if (!index || !/^[\u3400-\u9fff]$/.test(c)) { $('kw').focus(); return; }
    showTab('words');
    showChar(c, null);   // 從搜尋進入 → 沒有題目情境
    $('kw').blur();
  };
  $('kw').addEventListener('keydown', function (e) {
    if (e.key === 'Enter' && !e.isComposing) $('btnSearch').click();
  });
  $('grade').value = boardState.grade;
  $('grade').onchange = function () {
    ZhuCore.setGrade(this.value);
    render();
  };
  $('btnTaught').onclick = function () {
    if (!boardState.char) return;
    var wasTaught = ZhuCore.isTaughtChar(boardState.char);
    if (!ZhuCore.setTaughtChar(boardState.char, !wasTaught, boardState.contextQuestionId)) {
      alert('已教紀錄無法儲存，請確認瀏覽器儲存空間。');
      return;
    }
    renderTaughtButton();
    if (wasTaught && ZhuCore.isTaughtChar(boardState.char)) {
      alert('這個字所屬的題目在講義標了「已教過」，所以仍顯示已教。\n要取消，請到課堂講義把那一題改回「未教過」。');
    }
  };
  $('btnClear').onclick = function () {
    if (!confirm('選好的語詞、挑好的字、寫過的筆跡和語詞應用的內容都會清掉；已教過的紀錄會保留。確定嗎？')) return;
    ZhuCore.clearAll();
    renderBasket();
  };
  $('btnBasketClear').onclick = function () {
    if (!confirm('要把選好的語詞全部拿掉嗎？（寫過的筆跡會留著）')) return;
    ZhuCore.clearBasket();
    renderView();
    renderBasket();
  };
  $('btnWordApplication').onclick = function () {
    if (!ZhuCore.getBasket().length) return;
    ZhuApplication.open(ZhuCore.getBasket(), $('btnWordApplication'));
  };
  $('btnPrint').onclick = function () {
    if (window.ZhuPrint) ZhuPrint.openPreview({ basket: ZhuCore.getBasket() });
    else ZhuWrite.printSheet(ZhuCore.getBasket());
  };

  try { window.history.replaceState({ zhu: 'home' }, ''); } catch (e) {}
  switchMode('home', true);
  boot();
})();
