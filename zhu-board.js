// zhu-board.js — 字主板 UI ＋ boardState ＋ 詞籃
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

  function switchMode(mode) {
    document.querySelectorAll('#modeTabs .tab').forEach(function (btn) {
      var active = btn.getAttribute('data-mode') === mode;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
    });
    $('view-prep').classList.toggle('hidden', mode !== 'prep');
    $('view-board').classList.toggle('hidden', mode !== 'board');
    $('view-practice').classList.toggle('hidden', mode !== 'practice');
    $('view-projector').classList.toggle('hidden', mode !== 'projector');
    // 投影時模式列固定在畫面最上方（手機頁首較高，sticky 會卡在投影畫面中間）
    document.body.classList.toggle('proj-mode', mode === 'projector');
    // 詞籃屬於字主板，跟產練習卷無關；留著會跟釘在底部的動作列疊在一起
    var basket = $('basket');
    if (basket) basket.classList.toggle('hidden', mode === 'practice' || !ZhuCore.getBasket().length);
    if (mode === 'prep') renderPrep();
    if (mode === 'practice' && window.ZhuPractice) {
      window.ZhuPractice.render($('view-practice'));
    }
    if (mode === 'projector' && window.ZhuProjector) {
      window.ZhuProjector.enter($('view-projector'), boardState, index, ZhuCore.getStore(), function () {
        alert('筆跡空間已滿，請先清除全部資料。');
      });
    }
    if (mode !== 'projector' && window.ZhuProjector) window.ZhuProjector.exit();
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

  document.querySelectorAll('#modeTabs .tab').forEach(function (btn) {
    btn.onclick = function () {
      var mode = btn.getAttribute('data-mode');
      if (mode === 'board' && $('view-board').classList.contains('hidden') && ZhuCore.getSelectedChars().length) {
        enterSelectedBoard(true);
      }
      else switchMode(mode);
    };
  });

  // ── 載入 ────────────────────────────────────────────────
  function boot() {
    $('status').textContent = '載入題庫中…';
    $('status').classList.remove('hidden');
    $('app').classList.add('hidden');
    $('boardEmpty').classList.add('hidden');

    ZhuCore.boot(function () {
      index = ZhuCore.getIndex();
      radicals = ZhuCore.getRadicals();
      $('status').classList.add('hidden');
      renderBasket();
      if (!openFromUrl()) render();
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
    if (qid && window.ZhuPrep && window.ZhuPrep.charsOfQuestion) {
      var chars = window.ZhuPrep.charsOfQuestion(index, qid);
      if (chars.length) {
        chars.forEach(function (c) { ZhuCore.addSelectedChar(c, qid); });
        showChar(chars[0], qid);
        return true;
      }
    }
    if (ch && /^[\u3400-\u9fff]$/.test(ch)) { showChar(ch, null); return true; }
    return false;
  }

  // 講義在另一個分頁改了「已教過」→ 這裡馬上更新
  window.addEventListener('storage', function (e) {
    if (e.key !== 'taught_questions_v1' || !index) return;
    renderTaughtButton();
    if (!$('view-prep').classList.contains('hidden')) renderPrep();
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
    nav.classList.toggle('hidden', selected.length === 0);
    if (!selected.length) return;

    var active = Math.min(ZhuCore.getActiveSelectedIndex(), selected.length - 1);
    if (active !== ZhuCore.getActiveSelectedIndex()) ZhuCore.setActiveSelectedIndex(active);

    var heading = document.createElement('div');
    heading.className = 'queue-heading';
    heading.innerHTML = '<strong>逐字備課</strong><span>' + (active + 1) + '／' + selected.length + '</span>';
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

  /* 詞籃空的時候，告訴老師下一步，並提供一鍵加入 */
  function renderWriteHint() {
    var box = $('writeBoard');
    if (ZhuCore.getBasket().length || !boardState.char || !index) return;
    var words = ZhuData.optionWords(index, boardState);
    var label = '＋ 把這一題的選項詞都加入（' + words.length + ' 個）';
    if (!words.length) {
      var pub = typeof ZhuPublisherWords !== 'undefined' ? ZhuPublisherWords.wordsOf(boardState.char) : [];
      words = ZhuData.mergeSupplementWords(index, boardState, pub).slice(0, 4);
      label = '＋ 先加入前 ' + words.length + ' 個補充詞';
    }
    box.innerHTML = '';
    box.className = 'write-empty';
    var p = document.createElement('p');
    p.textContent = '詞籃是空的。點上面語詞旁的「＋」加入詞籃，就能在這裡一格一格寫。';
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
          alert('儲存空間已滿，詞籃沒存進去。請按「清除全部資料」後再試。');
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
    ZhuWrite.renderWriteBoard($('writeBoard'), ZhuCore.getBasket(), ZhuCore.getStore(), function () {
      alert('筆跡空間已滿，請先清除全部資料。');
    });
    renderWriteHint();
    renderTaughtButton();
    renderBigChar();
    renderQuestions();
    renderOptionWords();
    renderSupWords();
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
      b.textContent = '✗ 常見錯字，正確是「' + asWrong + '」';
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

  /* 語詞裡這個字讀什麼：題庫破音字細目的注音優先，其次共用詞庫逐字注音 */
  function readingInWord(entry, char) {
    if (entry.bopomofo && !/\s/.test(entry.bopomofo.trim())) return normReading(entry.bopomofo);
    if (typeof ZhuBopo === 'undefined' || !ZhuBopo.lookup) return '';
    var syl = ZhuBopo.lookup(entry.word);
    var at = entry.word.indexOf(char);
    return syl.length === entry.word.length && at >= 0 ? normReading(syl[at]) : '';
  }

  function firstBopomofo(char) {
    var w = index.wordsOf(char).filter(function (x) { return x.bopomofo; });
    return w.length ? w[0].bopomofo : '';
  }

  // 這個字是否曾以「錯字」身分出現？是的話回它對應的正字。
  // 正字直接讀索引帶過來的 correctChar —— 不要試圖從語詞回推，推不出來。
  function wrongCharInfo(char) {
    var hit = index.wordsOf(char).find(function (w) {
      return w.source === 'mistake' && w.wrongChar === char && w.correctChar;
    });
    return hit ? hit.correctChar : null;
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
      link.textContent = '↗ 到講義這一題（一起動腦）';
      link.title = '回到課堂講義的這一題；有一起動腦的題目會直接打開';
      link.onclick = function (e) { e.stopPropagation(); };
      d.appendChild(meta);
      d.appendChild(body);
      d.appendChild(link);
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
    var shown = supExpanded ? all : all.slice(0, limit);

    var box = $('supWords');
    box.innerHTML = '';
    if (!shown.length) box.textContent = '（沒有補充詞）';
    var readings = charReadings(boardState.char).map(normReading);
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
    var rest = all.length - limit;
    if (rest > 0 && !supExpanded) {
      btn.textContent = '還有 ' + rest + ' 個 ▾';
      btn.classList.remove('hidden');
      btn.onclick = function () { supExpanded = true; renderSupWords(); };
    } else {
      btn.classList.add('hidden');
    }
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
    action.setAttribute('aria-label', (inBasket ? '從詞籃移除：' : '加入詞籃：') + entry.word);
    action.title = inBasket ? '從詞籃移除' : '加入詞籃';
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
    // 選取（加/移出詞籃）改由 ＋/✓ 小按鈕負責；chip 本體＝開解釋卡（spec A19 決議）
    action.onclick = function (ev) {
      ev.stopPropagation();
      if (inBasket) { ZhuCore.removeFromBasket(entry.word, entry.char); }
      else if (!ZhuCore.addToBasket(entry)) { alert('儲存空間已滿，詞籃沒存進去。請按「清除全部資料」後再試。'); }
      render();
      renderBasket();
    };
    c.onclick = function () {
      if (window.LookupCard) LookupCard.open(entry.word);
    };
    return c;
  }

  // ── 詞籃 ────────────────────────────────────────────────
  function renderBasket() {
    var basket = ZhuCore.getBasket();
    $('basket').classList.toggle('hidden', !basket.length || !$('view-practice').classList.contains('hidden'));
    $('basketCount').textContent = basket.length;
    var box = $('basketItems');
    box.innerHTML = '';
    ZhuData.basketOps.sortByGrade(basket).forEach(function (item) {
      var s = document.createElement('span');
      s.className = 'chip';
      s.textContent = item.word + ' ×';
      s.onclick = function () {
        ZhuCore.removeFromBasket(item.word, item.char);
        render();
        renderBasket();
      };
      box.appendChild(s);
    });
    $('btnWordApplication').disabled = basket.length === 0;
  }

  // ── 事件 ────────────────────────────────────────────────
  $('btnChoosePrep').onclick = function () { switchMode('prep'); };
  $('btnSearch').onclick = function () {
    var c = $('kw').value.trim();
    if (c) {
      switchMode('board');
      showChar(c, null);
    }   // 從搜尋進入 → 沒有教學情境
  };
  $('kw').addEventListener('keydown', function (e) {
    if (e.key === 'Enter') $('btnSearch').click();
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
    if (!confirm('詞籃、筆跡、偏好與語詞應用結果都會清掉；已教紀錄會保留。確定嗎？')) return;
    ZhuCore.clearAll();
    renderBasket();
    render();
  };
  $('btnWordApplication').onclick = function () {
    if (!ZhuCore.getBasket().length) return;
    ZhuApplication.open(ZhuCore.getBasket(), $('btnWordApplication'));
  };
  $('btnPrint').onclick = function () {
    if (window.ZhuPrint) ZhuPrint.openPreview({ basket: ZhuCore.getBasket() });
    else ZhuWrite.printSheet(ZhuCore.getBasket());
  };

  boot();
})();
