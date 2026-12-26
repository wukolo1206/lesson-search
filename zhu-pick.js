// zhu-pick.js — 選題清單：「帶全班練」點一題就開始；「印練習紙」勾語詞
var ZhuPick = (function () {
  'use strict';

  var GRADES = [['', '全部'], ['三年級', '三年級'], ['四年級', '四年級'], ['五年級', '五年級'], ['六年級', '六年級']];
  var KINDS = [['', '全部'], ['形近字辨析', '形近字'], ['同音字辨析', '同音字'], ['常見錯別字', '錯別字'], ['多音字', '多音字']];
  var PAGE = 20;

  function kindLabel(category) {
    var hit = KINDS.find(function (k) { return k[0] === category; });
    return hit && hit[0] ? hit[1] : category;
  }

  /* 能練的題＝抓得到考點字的題。成語、詞義題不在這裡（要到講義練） */
  function practicable(questions, charsOf) {
    return (questions || []).map(function (q) {
      return { q: q, id: String(q['題目ID']), chars: charsOf(q['題目ID']) };
    }).filter(function (x) { return x.chars.length; });
  }

  function filter(list, f, isTaught) {
    return list.filter(function (x) {
      return (!f.grade || x.q['年級'] === f.grade)
        && (!f.kind || x.q['類別'] === f.kind)
        && (!f.untaught || !isTaught(x.id));
    });
  }

  /* 清單左邊的大字。錯別字題不顯示：老師常開著大螢幕選題，寫對的字就是答案 */
  function tileText(entry) {
    return entry.q['類別'] === '常見錯別字' ? '' : entry.chars.slice(0, 4).join('');
  }

  /* 一題裡可以印的語詞（同一個詞只留一次） */
  function wordsOf(entry, optionWords) {
    var seen = {}, out = [];
    entry.chars.forEach(function (c) {
      optionWords(c, entry.id).forEach(function (w) {
        if (seen[w.word]) return;
        seen[w.word] = true;
        out.push(w);
      });
    });
    return out;
  }

  // ── 以下是 DOM，Node 測試不會走到 ──────────────────────
  var state = null;
  var shown = PAGE;
  var cache = null;

  function el(tag, className, content) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (content !== undefined) node.textContent = content;
    return node;
  }

  function saved() {
    if (!state) {
      var p = ZhuCore.getStore().get('pick', {}) || {};
      state = { grade: p.grade || '', kind: p.kind || '', untaught: Boolean(p.untaught) };
    }
    return state;
  }

  function pills(label, options, current, onPick) {
    var row = el('div', 'pick-pills');
    row.setAttribute('role', 'group');
    row.setAttribute('aria-label', label);
    row.appendChild(el('span', 'pick-pills-label', label));
    options.forEach(function (o) {
      var b = el('button', 'pick-pill' + (o[0] === current ? ' active' : ''), o[1]);
      b.type = 'button';
      b.setAttribute('aria-pressed', o[0] === current ? 'true' : 'false');
      b.onclick = function () { onPick(o[0]); };
      row.appendChild(b);
    });
    return row;
  }

  function metaText(q) {
    return q['年度'] + ' 年　' + q['年級'] + '　第 ' + q['題號'] + ' 題　' + kindLabel(q['類別']);
  }

  /* 題幹常常長得一樣（「哪個使用正確？」），所以連選項一起列 */
  function stemOf(q) {
    var parts = ZhuLesson.splitQuestion(q['完整題目與選項']);
    return [parts.stem].concat(parts.options).join('　');
  }

  /* opts：{ mode:'lead'|'sheet', isTaught(id), onStart(entry), onBasket() } */
  function render(container, opts) {
    var f = saved();
    var sheet = opts.mode === 'sheet';
    if (!cache) cache = practicable(ZhuCore.getTables().questions, ZhuCore.charsOfQuestion);
    var kinds = sheet ? KINDS.filter(function (k) { return k[0] !== '多音字'; }) : KINDS;
    var use = { grade: f.grade, kind: sheet && f.kind === '多音字' ? '' : f.kind, untaught: !sheet && f.untaught };

    function change(key, value) {
      f[key] = value;
      ZhuCore.getStore().set('pick', f);
      shown = PAGE;
      render(container, opts);
    }

    container.innerHTML = '';
    var bar = el('div', 'pick-filters');
    bar.appendChild(pills('年級', GRADES, use.grade, function (v) { change('grade', v); }));
    bar.appendChild(pills('題型', kinds, use.kind, function (v) { change('kind', v); }));
    if (!sheet) bar.appendChild(pills('進度', [[false, '全部'], [true, '還沒教過']], use.untaught, function (v) { change('untaught', v); }));
    container.appendChild(bar);

    var list = filter(cache, use, opts.isTaught);
    if (sheet) list = list.filter(function (x) { return x.q['類別'] !== '多音字'; });
    container.appendChild(el('p', 'pick-count', list.length + ' 題' + (sheet ? '。點語詞就會放進練習紙。多音字考的是讀音，寫字練不到，請用「帶全班練」。' : '。點一題就開始。')));

    var box = el('div', sheet ? 'pick-list sheet' : 'pick-list');
    list.slice(0, shown).forEach(function (x) { box.appendChild(sheet ? sheetCard(x, opts) : leadCard(x, opts)); });
    if (!list.length) box.appendChild(el('p', 'pick-empty', '這個條件沒有題目，換一個年級或題型看看。'));
    container.appendChild(box);

    if (list.length > shown) {
      var more = el('button', 'btn pick-more', '再看 ' + Math.min(PAGE, list.length - shown) + ' 題');
      more.type = 'button';
      more.onclick = function () { var y = window.scrollY; shown += PAGE; render(container, opts); window.scrollTo(0, y); };
      container.appendChild(more);
    }
  }

  function tile(x) {
    var t = tileText(x);
    return el('span', 'pick-tile' + (t ? '' : ' words') + (t.length > 2 ? ' many' : ''), t || '改錯字');
  }

  function leadCard(x, opts) {
    var taught = opts.isTaught(x.id);
    var card = el('button', 'pick-card' + (taught ? ' taught' : ''));
    card.type = 'button';
    card.setAttribute('data-qid', x.id);
    card.appendChild(tile(x));
    var body = el('span', 'pick-body');
    var meta = el('span', 'pick-meta', metaText(x.q));
    if (taught) meta.appendChild(el('span', 'pick-taught', '✓ 已教過'));
    body.appendChild(meta);
    body.appendChild(el('span', 'pick-stem', stemOf(x.q)));
    card.appendChild(body);
    card.onclick = function () { opts.onStart(x); };
    return card;
  }

  function sheetCard(x, opts) {
    var words = wordsOf(x, function (c, id) { return ZhuData.optionWords(ZhuCore.getIndex(), { char: c, contextQuestionId: id }); });
    var card = el('section', 'pick-card');
    card.setAttribute('data-qid', x.id);
    card.appendChild(tile(x));
    var body = el('div', 'pick-body');
    body.appendChild(el('span', 'pick-meta', metaText(x.q)));
    var row = el('div', 'pick-words');
    body.appendChild(row);
    card.appendChild(body);

    function toggle(w, on) {
      if (!on) { ZhuCore.removeFromBasket(w.word, w.char); return true; }
      if (ZhuCore.addToBasket(w)) return true;
      alert('儲存空間已滿，語詞沒存進去。請回首頁按「清除選好的語詞和筆跡」後再試。');
      return false;
    }
    function paint() {
      row.innerHTML = '';
      words.forEach(function (w) {
        var on = ZhuCore.isInBasket(w.word, w.char);
        var b = el('button', 'pick-word' + (on ? ' on' : ''), (on ? '✓ ' : '') + w.word);
        b.type = 'button';
        b.setAttribute('aria-pressed', on ? 'true' : 'false');
        b.onclick = function () { toggle(w, !on); paint(); opts.onBasket(); };
        row.appendChild(b);
      });
      if (words.length < 2) return;
      var all = words.every(function (w) { return ZhuCore.isInBasket(w.word, w.char); });
      var b = el('button', 'pick-all', all ? '全部不要' : '全部都要');
      b.type = 'button';
      b.onclick = function () {
        words.every(function (w) { return ZhuCore.isInBasket(w.word, w.char) !== all || toggle(w, !all); });
        paint();
        opts.onBasket();
      };
      row.appendChild(b);
    }
    paint();
    if (!words.length) body.appendChild(el('span', 'pick-stem', '這一題沒有可以印的語詞。'));
    return card;
  }

  var api = { practicable: practicable, filter: filter, tileText: tileText, wordsOf: wordsOf, kindLabel: kindLabel, metaText: metaText, render: render };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  return api;
})();
