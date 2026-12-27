// zhu-projector.js — 投影：先想 → 找線索 → 對答案 → 換你試試
var ZhuProjector = (function () {
  'use strict';

  /* 四步固定，每一步都先讓學生想，點了才看得到答案 */
  function buildSteps(lesson) {
    var sound = lesson && lesson.kind === 'sound';
    return [
      { type: 'question', label: '想一想', ask: '先自己選，用手指比出你的答案。' },
      { type: 'clues', label: '找線索', ask: sound ? '念念看，□裡的字該讀哪個音？說說理由，再點卡片對答案。' : '□裡該放哪個字？說說理由，再點卡片對答案。' },
      { type: 'answer', label: '對答案', ask: '回頭看你剛才的選擇，要不要改？' },
      { type: 'try', label: '換你試試', ask: sound ? '這些是新語詞。先念出來，再點卡片對答案。' : '看讀音，把□裡的字寫出來，再對答案。點格子可以上台寫。' },
    ];
  }

  // ── 以下是 DOM，Node 測試不會走到 ──────────────────────
  var LAST = 3;
  var stepIndex = 0;
  var keyHandler = null;
  var ctx = null;

  function el(tag, className, content) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (content !== undefined) node.textContent = content;
    return node;
  }

  /* nav：{ backLabel, onBack, onDone }；最後一步按「教完了」會呼叫 onDone */
  function enter(container, boardState, index, store, onQuotaFull, nav) {
    exit();
    stepIndex = 0;
    ctx = { container: container, state: boardState, index: index, store: store, onQuotaFull: onQuotaFull, nav: nav || {}, answerShown: false, touched: false };
    container.onpointerdown = function () { if (ctx) ctx.touched = true; };
    render();
    keyHandler = function (e) {
      if (document.querySelector('.write-modal-backdrop')) return;   // 正在寫字時不換頁
      if (e.key === 'ArrowRight') { e.preventDefault(); move(1); }
      if (e.key === 'ArrowLeft') { e.preventDefault(); move(-1); }
    };
    document.addEventListener('keydown', keyHandler);
    // 新語詞的讀音要查辭典；已經動手寫或翻卡就不重畫，免得蓋掉學生寫的字
    var mine = ctx;
    ZhuCore.loadDict(function () { if (ctx === mine && (stepIndex === 0 || (stepIndex === LAST && !ctx.touched))) render(); });
  }

  function exit() {
    if (keyHandler) document.removeEventListener('keydown', keyHandler);
    keyHandler = null;
    ctx = null;
  }

  function move(delta) {
    var next = Math.max(0, Math.min(LAST, stepIndex + delta));
    if (next === stepIndex) return;
    stepIndex = next;
    ctx.touched = false;
    render();
    ctx.container.scrollTop = 0;
  }

  function render() {
    var container = ctx.container;
    container.innerHTML = '';
    container.appendChild(topBar());
    if (!ctx.state.char || !ctx.index) {
      container.appendChild(el('p', 'projempty', '還沒有選題目，請先回去選一題。'));
      return;
    }
    var lesson = ZhuCore.getLesson();
    var step = buildSteps(lesson)[stepIndex];
    container.appendChild(el('div', 'projlabel', step.label + '（' + (stepIndex + 1) + '/' + (LAST + 1) + '）'));
    var ask = el('p', 'projask', step.ask);
    container.appendChild(ask);
    var body = el('div', 'projstep');
    container.appendChild(body);

    if (step.type === 'question') renderQuestion(body, lesson, ask);
    else if (step.type === 'clues') renderClues(body, lesson, ask);
    else if (step.type === 'answer') renderAnswer(body, lesson, ask);
    else renderTry(body, lesson, ask);

    var controls = el('div', 'projcontrols');
    controls.appendChild(button('← 上一步', 'projbtn', function () { move(-1); }, stepIndex === 0));
    if (stepIndex < LAST) controls.appendChild(button('下一步 →', 'projbtn projbtn-next', function () { move(1); }));
    else if (lesson.question && ctx.nav.onDone) controls.appendChild(button('✓ 教完了，換一題', 'projbtn projbtn-next projbtn-done', ctx.nav.onDone));
    container.appendChild(controls);
  }

  function topBar() {
    var bar = el('div', 'projtop');
    if (ctx.nav.onBack) bar.appendChild(button(ctx.nav.backLabel || '← 回去', 'projbtn projback', ctx.nav.onBack));
    var lesson = ctx.index && ctx.state.contextQuestionId && ZhuCore.getLesson();
    if (lesson && lesson.question) bar.appendChild(el('span', 'projwhere', ZhuPick.metaText(lesson.question)));
    return bar;
  }

  function button(label, className, onClick, disabled) {
    var b = el('button', className, label);
    b.type = 'button';
    b.disabled = Boolean(disabled);
    b.onclick = onClick;
    return b;
  }

  function questionBox(question, answer) {
    var parts = ZhuLesson.splitQuestion(question['完整題目與選項']);
    var box = el('div', 'projquestion');
    box.appendChild(el('p', 'projstem', parts.stem));
    var list = el('ol', 'projoptions');
    parts.options.forEach(function (text, i) {
      var li = el('li', answer === String(i + 1) ? 'is-answer' : '');
      li.appendChild(el('span', 'projoption-no', String(i + 1)));
      li.appendChild(el('span', '', text));
      list.appendChild(li);
    });
    box.appendChild(list);
    return box;
  }

  function renderQuestion(body, lesson, ask) {
    if (lesson.question) { body.appendChild(questionBox(lesson.question)); return; }
    // 從搜尋進來、沒有選題目：列出這個字考過的題，點一題就投影那一題
    var qs = ctx.index.questionsOf(ctx.state.char);
    if (!qs.length) {
      ask.textContent = '「' + ctx.state.char + '」沒有考過的題目，按「下一步」直接練習。';
      return;
    }
    ask.textContent = '「' + ctx.state.char + '」考過 ' + qs.length + ' 題，點一題開始：';
    qs.forEach(function (q) {
      body.appendChild(button(q['年度'] + ' 年　' + q['年級'] + '　第 ' + q['題號'] + ' 題　' + (q['類別'] || ''), 'projpick', function () {
        ctx.state.contextQuestionId = String(q['題目ID']);
        render();
      }));
    });
  }

  /* 遮住的語詞卡：點一下才翻出答案，再點一次蓋回去 */
  function flipCard(it, kind) {
    var card = el('button', 'projcard');
    card.type = 'button';
    var front = el('span', 'projcard-word');
    var detail = el('span', 'projcard-detail');
    card.appendChild(front);
    card.appendChild(detail);
    function paint(open) {
      card.classList.toggle('open', open);
      card.setAttribute('aria-expanded', open ? 'true' : 'false');
      front.innerHTML = '';
      var shown = it.context || it.word;
      if (kind === 'sound') {
        shown.split('').forEach(function (c) { front.appendChild(el('span', c === it.char ? 'projtarget' : '', c)); });
      } else {
        (it.context || ZhuLesson.mask(it.word, it.char)).split('').forEach(function (c) {
          front.appendChild(el('span', c === '□' ? 'projtarget' : '', c === '□' && open ? it.char : c));
        });
      }
      detail.textContent = open ? [it.read, it.why].filter(Boolean).join('　') || '✓' : '點一下對答案';
    }
    paint(false);
    card.onclick = function () { paint(!card.classList.contains('open')); };
    return card;
  }

  function renderClues(body, lesson, ask) {
    if (!lesson.groups.length) { ask.textContent = '這裡沒有可以比較的字，按「下一步」。'; return; }
    if (lesson.kind === 'sound') ask.textContent = '念念看，黃色的字該讀哪個音？說說理由，再點卡片對答案。';
    if (lesson.groups.every(function (g) { return !g.items.length; })) ask.textContent = '這幾個字哪裡一樣、哪裡不一樣？各說一個語詞。';
    lesson.groups.forEach(function (g) {
      var group = el('section', 'projgroup');
      var cands = el('div', 'projcands ' + g.kind);
      g.cands.forEach(function (c) { cands.appendChild(el('span', 'projcand', c)); });
      group.appendChild(cands);
      var cards = el('div', 'projcards');
      g.items.forEach(function (it) { cards.appendChild(flipCard(it, g.kind)); });
      group.appendChild(cards);
      body.appendChild(group);
    });
  }

  function renderAnswer(body, lesson, ask) {
    var q = lesson.question;
    if (!q) { ask.textContent = '沒有選題目，按「下一步」換你試試。'; return; }
    var answer = String(q['答案'] || '').trim();
    body.appendChild(questionBox(q, ctx.answerShown ? answer : ''));
    if (!ctx.answerShown) {
      body.appendChild(button('看答案', 'projbtn projreveal', function () { ctx.answerShown = true; render(); }));
      return;
    }
    body.appendChild(el('p', 'projanswer', '答案是（' + answer + '）'));
    if (q['記憶訣竅']) body.appendChild(el('p', 'projtip', '💡 ' + q['記憶訣竅']));
  }

  /* 老師選好的詞優先；沒有才用自動挑的新語詞 */
  function tryList(lesson) {
    var chars = [];
    lesson.groups.forEach(function (g) { chars = chars.concat(g.cands, g.char || []); });
    if (!chars.length) chars = [ctx.state.char];
    var env = { dict: ZhuCore.dictWord, readingsOf: function (c) { return (typeof ZhuConcisedChars !== 'undefined' && ZhuConcisedChars[c]) || []; } };
    // 從講義進來時自動擺好的詞是題目裡的，不算老師選的
    var auto = ZhuCore.getStore().get('lessonAuto', []).map(function (w) { return w.word + '@' + w.char; });
    var picked = ZhuCore.getBasket().filter(function (w) { return auto.indexOf(w.word + '@' + w.char) < 0 && chars.indexOf(w.char) >= 0 && w.word.indexOf(w.char) >= 0; })
      .map(function (w) {
        var own = /^[ㄅ-ㄩ˙ˊˇˋ]+$/.test(w.bopomofo || '') ? ZhuLesson.normReading(w.bopomofo) : '';
        return { kind: lesson.kind, char: w.char, word: w.word, read: own || ZhuLesson.readingIn(w.word, w.char, env) };
      }).filter(function (w) { return w.read; }).slice(0, 8);
    return picked.length ? picked : lesson.tries;
  }

  function renderTry(body, lesson, ask) {
    var list = tryList(lesson);
    if (!list.length) { ask.textContent = '這個字找不到合適的新語詞。可以到「查一個字」挑幾個語詞，再回來練。'; return; }
    if (lesson.kind === 'sound') ask.textContent = '這些是新語詞。先念出黃色的字，再點卡片對答案。';
    var grid = el('div', 'projtry');
    list.forEach(function (it) {
      if (lesson.kind === 'sound' || it.kind === 'sound') { grid.appendChild(flipCard(it, 'sound')); return; }
      var card = el('div', 'projwritecard');
      card.appendChild(el('span', 'projcard-word', ZhuLesson.mask(it.word, it.char)));
      card.appendChild(el('span', 'projread', it.read));
      var cell = ZhuWrite.renderRecallCell(it, ctx.store, ctx.onQuotaFull);
      card.appendChild(cell.el);
      var checked = false;
      var b = button('對答案', 'projbtn', function () {
        checked = !checked;
        if (checked) cell.check(); else cell.again();
        b.textContent = checked ? '再寫一次' : '對答案';
      });
      card.appendChild(b);
      grid.appendChild(card);
    });
    body.appendChild(grid);
  }

  var api = { buildSteps: buildSteps, enter: enter, exit: exit };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  return api;
})();
