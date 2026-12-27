/* 一起動腦第 7 步：換個句子用用看（四種一起動腦共用）
 * 原題答對後，把剛學到的規則用在沒看過的句子：破音字選讀音、錯別字／形近字選字、詞義成語選詞或選意思。
 * 教材依據：各教材統整活動「回到新的句子再用一次」（3-1-3、3-1-5 統整；4-1-3「選一選，是哪一個意思」「我會完成句子」）
 * 資料：guided-apply-data.js（scripts/build_guided_apply.py 產生；句子由 Claude 撰寫，讀音、詞條、解釋以簡編本查證）
 * 樣式沿用 guided-py.css 的 gp-*。
 */
(function (root) {
  'use strict';

  var DATA = null;
  function data() { return DATA || root.GUIDED_APPLY_DATA || {}; }
  function setData(d) { DATA = d; }
  function items(uid) { return data()[String(uid)] || []; }
  function has(uid) { return items(uid).length > 0; }

  /* 句子顯示用的片段：read 把「詞」框出並標出字；char 的 □；word 的 ＿＿；mean 的「詞」 */
  function practiceSets(list) {
    var main = [], extension = [];
    var hasComparison = list.some(function (item) { return item.t === 'compare'; });
    list.forEach(function (item, index) {
      (hasComparison && item.t !== 'compare' ? extension : main).push(index);
    });
    return {
      primary: { kind: hasComparison ? 'applyRead' : 'apply', indexes: main },
      extension: extension.length ? { kind: 'applyWrite', indexes: extension } : null
    };
  }

  function parts(it) {
    if (it.t === 'compare') return { pair: it.pair };
    var s = it.s;
    if (it.t === 'char') { var i = s.indexOf('□'); return { before: s.slice(0, i), blank: '□', after: s.slice(i + 1) }; }
    if (it.t === 'word') { var j = s.indexOf('＿＿'); return { before: s.slice(0, j), blank: '＿＿', after: s.slice(j + 2) }; }
    var m = s.match(/「(.+?)」/);
    return { before: s.slice(0, m.index), word: m[1], after: s.slice(m.index + m[0].length) };
  }

  var core = { has: has, items: items, parts: parts, practiceSets: practiceSets, setData: setData };
  if (typeof module !== 'undefined' && module.exports) { module.exports = core; return; }

  var S = null, audio = null;
  var SOURCE = '各教材統整活動：把學到的方法用在新的句子（4-1-3「我會完成句子」、3-1-5 統整活動）';
  var ASK = {
    compare: function () { return '兩個標出來的字，讀音相同嗎？'; },
    read: function (it) { return '「' + h(it.w) + '」的「' + h(it.ch) + '」在這裡讀什麼？'; },
    char: function () { return '□ 裡要填哪一個字？'; },
    word: function () { return '＿＿ 裡放哪一個最合適？'; },
    mean: function (it) { return '「' + h(parts(it).word) + '」在這句話裡是什麼意思？'; }
  };
  var HINT = {
    compare: '先把兩個語詞各念一次，再注意標出來的字。',
    read: '想想這個語詞的意思，它和哪一個讀音的意思一樣？',
    char: '先想這個詞是什麼意思，再看哪一個字的部首和意思有關。',
    word: '找找句子裡的線索，把每個選項放進去讀讀看。',
    mean: '找找句子裡的線索，把每個意思放回句子讀讀看。'
  };

  function h(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function shuffleIdx(n) { var a = []; for (var i = 0; i < n; i++) a.push(i); for (var k = n - 1; k > 0; k--) { var j = Math.floor(Math.random() * (k + 1)); var t = a[k]; a[k] = a[j]; a[j] = t; } return a; }

  function tone(ok) {
    try {
      audio = audio || new (window.AudioContext || window.webkitAudioContext)();
      var o = audio.createOscillator(), g = audio.createGain();
      o.type = 'sine'; o.frequency.value = ok ? 880 : 330;
      g.gain.setValueAtTime(0.12, audio.currentTime);
      g.gain.exponentialRampToValueAtTime(0.001, audio.currentTime + (ok ? 0.25 : 0.35));
      o.connect(g); g.connect(audio.destination); o.start(); o.stop(audio.currentTime + 0.4);
    } catch (e) { /* 沒有音效也能用 */ }
  }

  function overlay() {
    var el = document.getElementById('gp-overlay');
    if (!el) {
      el = document.createElement('div'); el.id = 'gp-overlay';
      el.setAttribute('role', 'dialog'); el.setAttribute('aria-modal', 'true');
      document.body.appendChild(el);
    }
    if (!el._apBound) {
      el.addEventListener('click', onClick);
      el.addEventListener('submit', submitGroup);
      el._apBound = true;
    }
    return el;
  }

  /* opts：{ mod: 'GuidedPY'…, next: 下一題的題目ID } */
  function open(uid, opts) {
    var list = items(uid);
    if (!list.length) return;
    ['GuidedPY', 'GuidedCZ', 'GuidedCY', 'GuidedXJ', 'GuidedSD'].forEach(function (k) { if (root[k] && root[k].close) root[k].close(); });
    var sets = practiceSets(list);
    S = { uid: String(uid), list: list, opts: opts || {}, pick: {}, tries: {}, done: {}, first: {}, hint: {},
          active: sets.primary, sets: sets, recorded: {},
          order: list.map(function (it) { return shuffleIdx(it.c.length); }) };
    document.body.classList.add('gp-open');
    render();
  }

  function close() {
    var el = document.getElementById('gp-overlay');
    if (el && S) { el.innerHTML = ''; root.GuidedFlow.release(); }
    document.body.classList.remove('gp-open');
    S = null;
  }

  function sentence(it, i) {
    if (it.t === 'compare') {
      var index = 0;
      return h(it.s).replace(/「(.+?)」/g, function (_, word) {
        var target = h(it.pair[index++].ch);
        return '「' + word.replace(target, '<span class="gp-mark">' + target + '</span>') + '」';
      });
    }
    var p = parts(it);
    if (it.t === 'read') {
      var w = h(p.word).replace(h(it.ch), '<span class="gp-mark">' + h(it.ch) + '</span>');
      return h(p.before) + '<u class="gp-ap-w">' + w + '</u>' + h(p.after);
    }
    if (it.t === 'mean') {
      var clue = S.tries[i] >= 2 && it.clue;
      var after = h(p.after);
      if (clue) after = after.replace(h(clue), '<mark class="gp-evidence">' + h(clue) + '</mark>');
      return h(p.before) + '<span class="gp-mark">' + h(p.word) + '</span>' + after;
    }
    var fill = S.done[i] ? '<span class="gp-mark gp-swap">' + h(it.c[it.a]) + '</span>' : '<span class="gp-mark">' + h(p.blank) + '</span>';
    return h(p.before) + fill + h(p.after);
  }

  function allDone() { return S.active.indexes.every(function (index) { return S.done[index]; }); }

  function peerRound() {
    var peer = S.peer;
    var word = peer.words[peer.index];
    var first = peer.index === 0;
    var reader = first ? '甲' : '乙';
    var partner = first ? '乙' : '甲';
    return '<div class="gp-srow"><p class="gp-ask">第 ' + (peer.index + 1) + ' 輪 · ' + reader + '念，' + partner + '核對</p>' +
      '<div class="gp-stext gp-sent">' + h(word.w) + '</div>' +
      (peer.revealed
        ? '<div class="gp-good" role="status">「' + h(word.ch) + '」讀 <b class="gp-bopo">' + h(word.read) + '</b>。' +
          '請' + partner + '核對剛才聽到的讀音和聲調。有差別時，請' + reader + '再念一遍。</div>' +
          '<button type="button" class="gp-next" data-act="pair-next">' + (first ? '核對完畢，交換角色' : '核對完畢') + '</button>'
        : '<p class="gp-note">請' + reader + '先念出整個語詞。等' + reader + '念完，再由' + partner + '顯示注音。</p>' +
          '<button type="button" class="gp-next" data-act="pair-reveal">念完了，顯示注音</button>') +
      '</div>';
  }

  var EDIT_SLOTS = [
    { original: '校門口', replacement: '教室門口', hint: '你改了地點。他仍然站在原地，再看看哪裡寫出他做了什麼。' },
    { original: '站著', replacement: '來回走動' },
    { original: '等了很久', replacement: '只等了一下', hint: '你改了等待時間，動作還是站著。試著改能看出腳步怎麼動的地方。' }
  ];

  function editRound() {
    var edit = S.edit;
    var confirmed = edit.checked && !EDIT_SLOTS[edit.index].hint;
    var parts = EDIT_SLOTS.map(function (slot, i) {
      return i === edit.index ? '<mark class="gp-evidence">' + h(slot.replacement) + '</mark>' : h(slot.original);
    });
    var controls = EDIT_SLOTS.map(function (slot, i) {
      return '<button type="button" class="gp-choice sm' + (i === edit.index ? ' is-on' : '') + '" data-act="edit-slot" data-i="' + i +
        '" aria-pressed="' + (i === edit.index) + '"' + (confirmed ? ' disabled' : '') +
        '>改「' + h(slot.original) + '」</button>';
    }).join('');
    var feedback = '';
    if (edit.checked) {
      feedback = confirmed ? '<div class="gp-good" role="status">只改動作就成立了。人在同一處附近來回走動，就可以說他在「徘徊」。</div>'
        : '<div class="gp-hint" role="status">' + h(EDIT_SLOTS[edit.index].hint) + '</div>';
    }
    return '<div class="gp-srow"><p class="gp-ask">只改一處，讓「徘徊」能用來描述他的動作。</p>' +
      '<div class="gp-stext gp-sent" aria-live="polite">他在' + parts[0] + parts[1] + '等同學，' + parts[2] + '。</div>' +
      '<div class="gp-choices">' + controls + '</div>' + feedback +
      '<button type="button" class="gp-next" data-act="edit-check"' +
      (edit.index === null || edit.checked ? ' disabled' : '') + '>檢查這個改法</button></div>';
  }

  function groupRound() {
    var group = S.group;
    var author = group.author;
    var reviewer = group.reviewer;
    if (reviewer) {
      return '<div class="gp-srow"><p class="gp-ask">' + (author.decision === reviewer.decision ? '兩組判斷相同' : '兩組判斷不同') + '</p>' +
        '<div class="gp-stext gp-sent gp-group-sentence">' + h(author.sentence) + '</div>' +
        '<p data-group-author><b>出題組：</b>' + (author.decision === 'yes' ? '適合' : '不適合') + '。線索是「' + h(author.clue) + '」。</p>' +
        '<p data-group-reviewer><b>作答組：</b>' + (reviewer.decision === 'yes' ? '適合' : '不適合') + '。線索是「' + h(reviewer.clue) + '」。</p>' +
        '<p class="gp-note">請兩組說說各自的線索。想一想，句子有寫到人在同一處附近來回走動嗎？</p></div>';
    }
    return '<form class="gp-srow gp-group-form" data-group-form>' +
      (author ? '<p class="gp-ask">作答組先讀例句，再選判斷和線索。</p>' +
        '<div class="gp-stext gp-sent gp-group-sentence">' + h(author.sentence) + '</div>'
        : '<p class="gp-ask">出題組寫一個等人的例句。先別寫「徘徊」，也不用寫真實姓名。</p>' +
          '<label>例句<textarea name="sentence" rows="2" maxlength="100" required></textarea></label>') +
      '<label>' + (author ? '' : '出題組的判斷 · ') + '能用「徘徊」描述這個人的動作嗎？' +
        '<select name="decision" required><option value="">請選擇</option><option value="yes">適合</option><option value="no">不適合</option></select></label>' +
      '<label>從例句抄一小段作為線索<input name="clue" type="text" maxlength="40" required></label>' +
      '<p class="gp-hint" role="alert" hidden></p>' +
      '<button type="submit" class="gp-next">' + (author ? '送出，看兩組的判斷' : '藏好判斷，交給另一組') + '</button>' +
      (author ? '' : '<p class="gp-note">送出後，把這台裝置交給另一組。</p>') + '</form>';
  }

  function submitGroup(ev) {
    var form = ev.target;
    if (!S || !S.group || !form.hasAttribute('data-group-form')) return;
    ev.preventDefault();
    var group = S.group;
    var draft = form.elements.sentence;
    var sentenceText = draft ? draft.value.trim() : group.author.sentence;
    var clue = form.elements.clue.value.trim();
    var error = form.querySelector('[role="alert"]');
    if (!sentenceText || (draft && sentenceText.includes('徘徊'))) {
      error.textContent = '請寫一句例句，先把「徘徊」留給另一組判斷。';
      error.hidden = false;
      draft.focus();
      return;
    }
    if (!clue || clue === sentenceText || !sentenceText.includes(clue)) {
      error.textContent = '請從例句抄一小段作為線索。';
      error.hidden = false;
      form.elements.clue.focus();
      return;
    }
    var answer = { decision: form.elements.decision.value, clue: clue };
    if (draft) {
      answer.sentence = sentenceText;
      group.author = answer;
    } else group.reviewer = answer;
    render();
  }

  function render() {
    if (!S) return;
    var el = overlay();
    var kind = S.active.kind;
    var step = S.peer ? 'peer' : S.edit ? 'edit' : S.group ? 'group' : kind;
    var before = root.GuidedFlow.snapshot(el, step);
    var intro = kind === 'applyWrite' ? '讀音比較做完了，接著可以練習看意思選字。'
      : '剛才學到的方法，換一個沒看過的句子也用得上嗎？';
    var body = S.peer ? peerRound() : S.edit ? editRound() : S.group ? groupRound() : '<p class="gp-ask">' + intro + '</p>' + S.active.indexes.map(function (i, position) {
      var it = S.list[i];
      var done = S.done[i];
      var big = it.t === 'char' ? ' gp-big' : '';
      var btns = S.order[i].map(function (k) {
        var on = S.pick[i] === k, cls = on ? (k === it.a ? ' is-ok' : ' is-no') : '';
        var lab = it.t === 'read' ? '<b class="gp-bopo">' + h(it.c[k]) + '</b>' : h(it.c[k]);
        return '<button class="gp-choice' + big + (it.t === 'mean' || it.t === 'word' ? ' sm' : '') + cls + '" data-act="ap" data-i="' + i + '" data-k="' + k + '"' + (done ? ' disabled' : '') + '>' + lab + '</button>';
      }).join('');
      var info = done && it.y ? '<div class="gp-good">' + (it.w ? '簡編本「' + h(it.yw || it.w) + '」：' : '簡編本：') + h(it.y) + '</div>' : '';
      return '<div class="gp-srow"><div class="gp-stext gp-sent">' + (position + 1) + '. ' + sentence(it, i) + '</div>' +
        '<p class="gp-ask" style="margin:6px 0 8px;font-size:.9em">' + ASK[it.t](it) + '</p>' +
        '<div class="gp-choices' + (it.t === 'mean' ? ' col' : '') + '">' + btns + '</div>' +
        (S.hint[i] ? '<div class="gp-hint">' + S.hint[i] + '</div>' : '') + info + '</div>';
    }).join('');
    var nextInFooter = '';
    if (step === kind && allDone()) {
      var n = S.active.indexes.length, f = 0, shown = 0;
      S.active.indexes.forEach(function (i) {
        if (S.first[i]) f++;
        if (S.tries[i] >= 3) shown++;
      });
      if (!S.recorded[kind] && root.ClassResults) {
        S.recorded[kind] = root.ClassResults.add(S.uid, kind, f, n);
      }
      var nx = S.opts.next, mod = S.opts.mod;
      var label = kind === 'applyRead' ? '讀音比較' : kind === 'applyWrite' ? '字形延伸' : '換個句子';
      var pilot = S.uid === '104' || (S.uid === '3' && kind === 'applyRead');
      // 在單元裡就接著下一關；投影或「全部題目」維持換一題
      var unitStep = root.ClassTopics && root.ClassTopics.nextStep && root.ClassTopics.nextStep(S.uid);
      var nextButton = unitStep ? '<button type="button" class="gp-next glow" data-act="unitnext">' + h(unitStep.label) + '</button>' : nx && mod && root[mod]
        ? '<button type="button" class="gp-next glow" data-act="apnext">' + (pilot ? '下一題' : '換一題再試試 →') + '</button>' : '';
      var extension = kind === 'applyRead' && S.sets.extension
        ? '<button type="button" class="gp-back" data-act="extension">' + (pilot ? '字形延伸' : '選做字形延伸 →') + '</button>' : '';
      var passed = kind !== 'applyWrite' && f === n && root.ClassResults && root.ClassResults.status(S.uid, true) === 'passed';
      body += '<h3 class="gp-complete" role="status" tabindex="-1">' + (passed ? '⭐ 過關！第一次就全部答對。' : '這輪練習已完成') + '</h3>';
      body += '<div class="gp-sum"><div class="gp-frame-lbl">📋 ' + label + '做得怎麼樣</div>' +
        '<div>新句子一次就答對：' + f + ' / ' + n + ' 句</div>' +
        '<div>第 2、3 次才答對：' + (n - f - shown) + ' 句；看示範後完成：' + shown + ' 句</div></div>';
      if (pilot) {
        var activities = S.uid === '104'
          ? '<button type="button" class="gp-back" data-act="edit-start">只改一處，讓句子成立</button>' +
            '<button type="button" class="gp-back" data-act="group-start">出給別組判</button>'
          : (S.peerDone ? '<p class="gp-note" data-peer-done tabindex="-1">已完成兩輪同伴核對</p>'
            : '<button type="button" class="gp-back" data-act="pair-start">兩人輪流念</button>') + extension;
        body += '<section class="gp-extensions" aria-labelledby="gp-extensions-title">' +
          '<h3 id="gp-extensions-title">選做活動</h3><div class="gp-choices">' + activities + '</div></section>';
      } else {
        body += '<p class="gp-note">' + (f < n ? '錯了也沒關係，記住剛才的提示。改天再做一次，第一次就全對就過關 ⭐。' : passed || kind === 'applyWrite' ? '你會把學到的方法用在新句子了。' : '這次全部答對了！改天再做一次，第一次就全對就過關 ⭐。') +
          '</p>' + extension;
      }
      nextInFooter = nextButton;
    }
    var backAct = S.peer ? 'pair-back' : S.edit ? 'edit-back' : S.group ? 'group-back' : 'close';
    var backLabel = backAct === 'close' ? '回到講義' : '回到練習結果';
    var backButton = '<button type="button" class="gp-back" data-act="' + backAct + '">' + backLabel + '</button>';
    el.innerHTML =
      '<div class="gp-panel" data-kind="apply">' +
        '<div class="gp-top"><div class="gp-title">✏️ ' + (S.peer ? '一人先念，一人核對' : S.edit ? '只改一處，讓句子成立' : S.group ? '自己找例子，出給別組判' : kind === 'applyRead' ? '換個句子・讀音比較' : kind === 'applyWrite' ? '字形延伸' : '換個句子用用看') + '</div>' +
          '<button class="gp-close" data-act="close" aria-label="離開">✕ 離開</button></div>' +
        root.GuidedFlow.source(h(SOURCE), '讀音、詞語與解釋：教育部《國語辭典簡編本》') +
        '<div class="gp-body">' + body + '</div>' +
        '<div class="gp-foot">' + (nextInFooter ? backButton + nextInFooter : '<span></span>' + backButton) + '</div>' +
      '</div>';
    root.GuidedFlow.paint(el, step, before);
  }

  function secondHint(item) {
    if (item.clue) return '再讀一次標出的「' + h(item.clue) + '」，想想它描述了什麼動作。';
    if (item.t === 'compare') return '先比兩個字的注音符號，再比聲調。兩項都一樣才選讀音相同。';
    if (item.t === 'read') return '先讀整句，說出畫線語詞在這裡的意思，再對照聲調。';
    if (item.t === 'char') return '把候選字分別放進空格，想想哪個字組成的詞符合句意。';
    return '找關鍵字詞，把選項代入原句再讀一次。';
  }

  function onClick(ev) {
    if (!S) return;
    var b = ev.target.closest('[data-act]');
    if (!b || b.disabled) return;
    var act = b.getAttribute('data-act');
    if (act === 'close') return close();
    if (act === 'group-start' && S.uid === '104' && allDone()) {
      S.group = {};
      return render();
    }
    if (act === 'group-back' && S.group) {
      S.group = null;
      render();
      return overlay().querySelector('[data-act="group-start"]').focus();
    }
    if (act === 'edit-start' && S.uid === '104' && allDone()) {
      S.edit = { index: null, checked: false };
      return render();
    }
    if (S.edit) {
      if (act === 'edit-slot') {
        S.edit.index = Number(b.getAttribute('data-i'));
        S.edit.checked = false;
        return render();
      }
      if (act === 'edit-check') {
        S.edit.checked = true;
        render();
        if (!EDIT_SLOTS[S.edit.index].hint) {
          return overlay().querySelector('[data-act="edit-back"]').focus();
        }
        return;
      }
      if (act === 'edit-back') {
        S.edit = null;
        render();
        return overlay().querySelector('[data-act="edit-start"]').focus();
      }
      return;
    }
    if (act === 'pair-start' && S.uid === '3' && S.active.kind === 'applyRead' && allDone()) {
      S.peer = { words: S.list[S.active.indexes[0]].pair, index: 0, revealed: false };
      render();
      return overlay().querySelector('[data-act="pair-reveal"]').focus();
    }
    if (S.peer) {
      if (act === 'pair-reveal' && !S.peer.revealed) {
        S.peer.revealed = true;
        render();
        return overlay().querySelector('[data-act="pair-next"]').focus();
      }
      if (act === 'pair-next' && S.peer.revealed) {
        S.peer.index++;
        if (S.peer.index < S.peer.words.length) {
          S.peer.revealed = false;
          render();
          return overlay().querySelector('[data-act="pair-reveal"]').focus();
        }
        S.peerDone = true;
        S.peer = null;
        render();
        return overlay().querySelector('[data-peer-done]').focus();
      }
      if (act === 'pair-back') {
        S.peer = null;
        render();
        return overlay().querySelector('[data-act="pair-start"]').focus();
      }
      return;
    }
    if (act === 'extension' && S.active.kind === 'applyRead' && S.sets.extension && allDone()) {
      S.active = S.sets.extension;
      return render();
    }
    if (act === 'unitnext') { close(); return root.ClassTopics.goNext(); }
    if (act === 'apnext') { var mod = S.opts.mod, nx = S.opts.next; close(); return root[mod].open(nx); }
    if (act === 'ap') {
      var i = Number(b.getAttribute('data-i')), k = Number(b.getAttribute('data-k')), it = S.list[i];
      if (S.done[i]) return;
      S.pick[i] = k;
      if (k === it.a) { S.done[i] = true; if (!S.tries[i]) S.first[i] = true; S.hint[i] = ''; tone(true); }
      else {
        S.tries[i] = (S.tries[i] || 0) + 1; tone(false);
        if (S.tries[i] === 1) S.hint[i] = HINT[it.t];
        else if (S.tries[i] === 2) S.hint[i] = secondHint(it);
        else { S.done[i] = true; S.pick[i] = it.a; S.hint[i] = '答案是「' + h(it.c[it.a]) + '」，已經幫你選好了。' + (it.y ? '看看下面的解釋。' : '再讀一次整句。'); }
      }
      render();
      var completion = overlay().querySelector('.gp-complete');
      if (completion) completion.focus();
    }
  }

  document.addEventListener('keydown', function (e) { if (S && e.key === 'Escape') close(); });

  root.GuidedApply = { open: open, close: close, has: has };
})(typeof window !== 'undefined' ? window : globalThis);
