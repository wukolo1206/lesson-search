/* 課堂講義「一起動腦」共用導覽、回饋與視窗焦點。 */
(function (root) {
  'use strict';

  function answerFinal(state, answer, correct) {
    var right = answer === correct;
    if (state.finalPick == null) state.finalFirst = right;
    if (!right) state.finalTries = (state.finalTries || 0) + 1;
    state.finalShown = !right && state.finalTries >= 3;
    state.finalPick = state.finalShown ? correct : answer;
    state.finalOk = right || state.finalShown;
    return state.finalOk;
  }

  function completion(state) {
    if (state.finalShown) return '看示範後完成';
    return state.finalFirst ? '第一次就答對' : '第 ' + ((state.finalTries || 0) + 1) + ' 次才答對';
  }

  function finalMessage(state, success, firstHint, secondHint) {
    if (state.finalShown) {
      return '<div class="gp-hint" role="status">請看標出的正確選項。' + secondHint + '</div>';
    }
    if (state.finalOk) return '<div class="gp-good" role="status">' + success + '</div>';
    if (state.finalPick == null) return '';
    return '<div class="gp-hint" role="status">' + (state.finalTries === 1 ? firstHint : secondHint) + '</div>';
  }

  function reflection(state, reasons, options) {
    function choice(act, value, label, picked) {
      return '<button type="button" class="gp-choice sm' + (picked ? ' is-on' : '') + '" data-act="' + act +
        '" data-v="' + value + '" aria-pressed="' + Boolean(picked) + '">' + label + '</button>';
    }
    var settings = options || {};
    var change = settings.skipComparison ? '' : '<h3>現在的想法</h3><div class="gp-choices">' +
      choice('reflect', 'keep', '我維持原來的想法', state.reflection === 'keep') +
      choice('reflect', 'change', '我改了想法', state.reflection === 'change') +
      '</div>';
    return '<section class="gp-reflect">' + change + '<h3>' +
      (settings.question || '哪一項線索幫了你？') + '</h3><div class="gp-choices">' +
      reasons.map(function (label, i) { return choice('reason', i, label, state.reason === String(i)); }).join('') + '</div></section>';
  }

  /* 先讓學生自己說，按了才出現參考說法。 */
  function say(state, ask, reference) {
    return '<section class="gp-say-first"><div class="gp-frame-lbl">🗣️ 先自己說說看，說給同學或自己聽</div><p class="gp-ask">' + ask + '</p>' +
      (state.said
        ? '<div class="gp-frame"><div class="gp-frame-lbl">可以這樣說，和你剛才說的比一比</div>' + reference + '</div>'
        : '<button type="button" class="gp-next glow" data-act="said">我說完了，看參考說法</button>') + '</section>';
  }

  /* 教學依據給老師看，平常收起來。 */
  var sourceOpen = false;
  function source(text, step) {
    return '<details class="gp-src"' + (sourceOpen ? ' open' : '') + '><summary>📘 教學依據（給老師）</summary>' + text +
      '<span class="gp-src-step">' + step + '</span></details>';
  }

  function restartButton(state) {
    return state.step > 0 ? '<button type="button" class="gp-close" data-act="restart">↺ 從頭做</button>' : '';
  }

  /* 做完原題後的主要按鈕，固定放在視窗底部。 */
  function finalAction(canApply, nextId) {
    if (canApply) return '<button type="button" class="gp-next glow" data-act="apply" data-next="' + nextId + '">換個句子用用看 →</button>';
    if (nextId) return '<button type="button" class="gp-next glow" data-act="another" data-id="' + nextId + '">換一題再試試 →</button>';
    return '<button type="button" class="gp-next glow" data-act="close">完成，回到題目</button>';
  }

  /* 中途離開時記住做到哪一步；做完或按「從頭做」就清掉。只留在這個分頁。 */
  var parked = {};
  function park(uid, state) {
    if (state.step > 0 && !state.finalOk) parked[uid] = state;
    else delete parked[uid];
  }
  function resume(uid) {
    var state = parked[uid] || null;
    delete parked[uid];
    return state;
  }

  /* todo：還不能往下時，說明還差什麼；action：做完原題後的主要按鈕 */
  function navigation(state, finalStep, done, todo, action) {
    var back = state.step === finalStep
      ? '<button class="gp-back" data-act="evidence">← 回看線索</button>'
      : state.step > 0 && !state.reviewing ? '<button class="gp-back" data-act="back">← 上一步</button>' : '<span></span>';
    var next = state.step < finalStep
      ? '<button class="gp-next' + (done ? ' glow' : '') + '" data-act="next"' + (done ? '' : ' disabled') +
        '>' + (state.reviewing ? '回到原題 →' : '下一步 →') + '</button>' : (done && action) || '';
    if (!done && todo) next = '<span class="gp-foot-next"><span class="gp-todo">' + todo + '</span>' + next + '</span>';
    return '<div class="gp-foot">' + back + next + '</div>';
  }

  function navigate(state, action, value, finalStep, evidenceStep, done) {
    if (action === 'reflect') { state.reflection = value; return true; }
    if (action === 'reason') { state.reason = value; return true; }
    if (action === 'said') { state.said = true; return true; }
    if (action === 'evidence') {
      state.reviewing = true;
      state.step = evidenceStep;
      return true;
    }
    if (action === 'back') { state.step--; return true; }
    if (action === 'next' && done) {
      state.step = state.reviewing ? finalStep : state.step + 1;
      state.reviewing = false;
      return true;
    }
    return false;
  }

  var api = {
    answerFinal: answerFinal, completion: completion, finalMessage: finalMessage,
    reflection: reflection, navigation: navigation, navigate: navigate,
    say: say, source: source, restartButton: restartButton, finalAction: finalAction, park: park, resume: resume,
  };
  if (typeof module !== 'undefined' && module.exports) { module.exports = api; return; }

  var doc = root.document;
  var opener = null;

  function snapshot(el, step) {
    var body = el.querySelector('.gp-body');
    var active = doc.activeElement;
    if (!body) opener = active;
    return {
      sameStep: Boolean(body) && el.dataset.guideStep === String(step),
      scroll: body ? body.scrollTop : 0,
      focus: el.contains(active) ? Array.from(active.attributes).filter(function (a) {
        return a.name.startsWith('data-');
      }).map(function (a) { return [a.name, a.value]; }) : [],
    };
  }

  function paint(el, step, before) {
    el.dataset.guideStep = step;
    var title = el.querySelector('.gp-title');
    var heading = el.querySelector('.gp-step.is-now') || title;
    title.id = 'guided-dialog-title';
    el.setAttribute('aria-labelledby', title.id);
    heading.tabIndex = -1;
    el.querySelectorAll('.gp-bin[data-act]').forEach(function (bin) {
      bin.tabIndex = 0;
      bin.setAttribute('role', 'button');
      bin.setAttribute('aria-label', bin.querySelector('.gp-bin-head')?.textContent || '放到這一組');
    });
    var body = el.querySelector('.gp-body');
    if (before.sameStep) {
      body.scrollTop = before.scroll;
      var replacement = before.focus.length && Array.from(el.querySelectorAll('[data-act]:not([disabled])')).find(function (control) {
        return before.focus.every(function (entry) { return control.getAttribute(entry[0]) === entry[1]; });
      });
      if (replacement && replacement.getClientRects().length) {
        replacement.focus({ preventScroll: true });
      } else if (before.focus.length) {
        var hint = Array.from(body.querySelectorAll('.gp-hint')).find(function (node) { return node.getClientRects().length; });
        var next = el.querySelector('[data-act="next"]:not([disabled])');
        var target = hint || next || heading;
        if (hint) hint.tabIndex = -1;
        target.focus({ preventScroll: true });
      } else if (!el.contains(doc.activeElement)) {
        heading.focus({ preventScroll: true });
      }
    } else {
      heading.focus({ preventScroll: true });
    }
  }

  function release() {
    var target = opener;
    opener = null;
    if (target && target.isConnected) target.focus({ preventScroll: true });
  }

  function groupPager(el, state, before) {
    var body = el.querySelector('.gp-body');
    var rows = Array.from(body.querySelectorAll(':scope > .gp-srow'));
    if (state.step > 3 || rows.length < 2) return;
    if (!before.sameStep) state.group = 0;
    var pager = doc.createElement('div');
    pager.className = 'gp-group-pager';
    pager.innerHTML = '<button type="button" class="gp-back">上一組</button><span aria-live="polite"></span><button type="button" class="gp-back">下一組</button>';
    rows[0].before(pager);
    var previous = pager.firstElementChild, count = previous.nextElementSibling, next = pager.lastElementChild;
    function show() {
      rows.forEach(function (row, i) { row.classList.toggle('gp-mobile-hide', i !== state.group); });
      count.textContent = (state.group + 1) + '／' + rows.length;
      previous.disabled = state.group === 0;
      next.disabled = state.group === rows.length - 1;
    }
    previous.onclick = function () { state.group--; show(); if (previous.disabled) next.focus(); };
    next.onclick = function () { state.group++; show(); if (next.disabled) previous.focus(); };
    show();
  }

  doc.addEventListener('toggle', function (event) {
    if (event.target.matches && event.target.matches('.gp-src') && event.target.isConnected) sourceOpen = event.target.open;
  }, true);

  doc.addEventListener('keydown', function (event) {
    var el = doc.getElementById('gp-overlay');
    if (!el || !el.firstElementChild) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopImmediatePropagation();
      el.querySelector('.gp-close').click();
      return;
    }
    var active = doc.activeElement;
    if ((event.key === 'Enter' || event.key === ' ') && active.matches('.gp-bin[data-act]')) {
      event.preventDefault();
      active.click();
      return;
    }
    if (event.key !== 'Tab') return;
    var controls = Array.from(el.querySelectorAll('button:not([disabled]), textarea, input, select, a[href], summary, [tabindex="0"]')).filter(function (node) {
      return node.getClientRects().length;
    });
    if (!controls.length) return;
    var index = controls.indexOf(active);
    if (index < 0 || (event.shiftKey ? index === 0 : index === controls.length - 1)) {
      event.preventDefault();
      controls[event.shiftKey ? controls.length - 1 : 0].focus();
    }
  }, true);

  api.snapshot = snapshot;
  api.paint = paint;
  api.release = release;
  api.groupPager = groupPager;
  root.GuidedFlow = api;
})(typeof window !== 'undefined' ? window : globalThis);
