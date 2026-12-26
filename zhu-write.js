// zhu-write.js — 手寫格元件（描紅格）＋ 列印練習紙
var ZhuWrite = (function () {
  'use strict';

  // 描紅格三段：描紅 → 淡描 → 空白
  function buildCells(word) {
    if (!word) return [];
    var chars = word.split('');
    var out = [];
    ['trace', 'faint'].forEach(function (style) {
      chars.forEach(function (c) { out.push({ char: c, style: style }); });
    });
    chars.forEach(function () { out.push({ char: '', style: 'blank' }); });
    return out;
  }

  function inkKeyFor(word, char, cellIndex) {
    return word + '@' + char + '#' + cellIndex;
  }

  function loadInk(store, word, char, cellIndex) {
    var all = store.get('ink', {});
    var value = all[inkKeyFor(word, char, cellIndex)];
    return value === undefined ? null : value;
  }

  function saveInk(store, word, char, cellIndex, dataUrl) {
    var all = store.get('ink', {});
    all[inkKeyFor(word, char, cellIndex)] = dataUrl;
    return store.set('ink', all);
  }

  function clearInkForWord(store, word, char) {
    var all = store.get('ink', {});
    var prefix = word + '@' + char + '#';
    Object.keys(all).forEach(function (key) {
      if (key.indexOf(prefix) === 0) delete all[key];
    });
    return store.set('ink', all);
  }

  function clearInkCell(store, word, char, cellIndex) {
    var all = store.get('ink', {});
    delete all[inkKeyFor(word, char, cellIndex)];
    return store.set('ink', all);
  }

  /* 遮住字時的提示：把要寫的字換成□，附上讀音 */
  function recallCue(item) {
    var word = item.word || '', char = item.char || '';
    if (word.indexOf(char) < 0 || !char) return '想一想，把這個詞寫出來';
    if (word === char) return '□' + (item.read ? '（讀 ' + item.read + '）' : '');
    return word.split(char).join('□') + (item.read ? '（□ 讀 ' + item.read + '）' : '');
  }

  // ── 以下是 DOM，Node 測試不會走到 ──────────────────────
  function renderRow(item) {
    var row = document.createElement('div');
    row.className = 'wrow';

    var label = document.createElement('div');
    label.className = 'wlabel';
    label.textContent = item.word;
    row.appendChild(label);

    var cells = document.createElement('div');
    cells.className = 'wcells';
    buildCells(item.word).forEach(function (cell, i) {
      var d = document.createElement('div');
      d.className = 'wcell ' + cell.style;
      // 每一段之間留空隙
      if (i > 0 && i % item.word.length === 0) d.classList.add('wgap');
      d.textContent = cell.char;
      cells.appendChild(d);
    });
    row.appendChild(cells);
    return row;
  }

  var CELL_PX = 96;
  var MODAL_PX = 640;
  var MODAL_WORD_PX = 320;
  var wholeWordMode = false;

  function openWriteModal(item, cellIndex, cell, previewCanvas, store, onQuotaFull, heading) {
    var backdrop = document.createElement('div');
    backdrop.className = 'write-modal-backdrop';

    var card = document.createElement('div');
    card.className = 'write-modal-card';
    backdrop.appendChild(card);

    var title = document.createElement('div');
    title.className = 'write-modal-title';
    title.textContent = heading || item.word + '（第 ' + (cellIndex + 1) + ' 格）';
    card.appendChild(title);

    var wrap = document.createElement('div');
    wrap.className = 'write-modal-canvas-wrap ' + cell.style;
    card.appendChild(wrap);

    var guide = document.createElement('span');
    guide.className = 'wguide';
    guide.textContent = cell.char;
    wrap.appendChild(guide);

    var canvas = document.createElement('canvas');
    canvas.width = MODAL_PX;
    canvas.height = MODAL_PX;
    canvas.className = 'write-modal-canvas';
    wrap.appendChild(canvas);

    var ctx = canvas.getContext('2d');
    var saved = loadInk(store, item.word, item.char, cellIndex);
    if (saved) {
      var img = new Image();
      img.onload = function () { ctx.drawImage(img, 0, 0, canvas.width, canvas.height); };
      img.src = saved;
    }

    var drawing = false;
    function pos(e) {
      var rect = canvas.getBoundingClientRect();
      return {
        x: (e.clientX - rect.left) * (canvas.width / rect.width),
        y: (e.clientY - rect.top) * (canvas.height / rect.height),
      };
    }
    canvas.addEventListener('pointerdown', function (e) {
      e.preventDefault();
      drawing = true;
      if (canvas.setPointerCapture) canvas.setPointerCapture(e.pointerId);
      var point = pos(e);
      ctx.beginPath();
      ctx.moveTo(point.x, point.y);
    });
    canvas.addEventListener('pointermove', function (e) {
      if (!drawing) return;
      e.preventDefault();
      var point = pos(e);
      ctx.lineTo(point.x, point.y);
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.lineWidth = 8;
      ctx.strokeStyle = '#1e293b';
      ctx.stroke();
    });
    function finishStroke(e) {
      if (!drawing) return;
      e.preventDefault();
      drawing = false;
    }
    canvas.addEventListener('pointerup', finishStroke);
    canvas.addEventListener('pointercancel', finishStroke);

    function commitAndClose() {
      var previewCtx = previewCanvas.getContext('2d');
      previewCtx.clearRect(0, 0, previewCanvas.width, previewCanvas.height);
      previewCtx.drawImage(canvas, 0, 0, previewCanvas.width, previewCanvas.height);
      var ok = saveInk(store, item.word, item.char, cellIndex, previewCanvas.toDataURL('image/webp', 0.6));
      if (!ok && onQuotaFull) onQuotaFull();
      document.body.removeChild(backdrop);
      document.removeEventListener('keydown', onKeydown);
    }

    var actions = document.createElement('div');
    actions.className = 'write-modal-actions';
    card.appendChild(actions);

    var clearBtn = document.createElement('button');
    clearBtn.className = 'btn write-clear';
    clearBtn.textContent = '清除';
    clearBtn.onclick = function () { ctx.clearRect(0, 0, canvas.width, canvas.height); };
    actions.appendChild(clearBtn);

    var doneBtn = document.createElement('button');
    doneBtn.className = 'btn';
    doneBtn.textContent = '完成';
    doneBtn.onclick = commitAndClose;
    actions.appendChild(doneBtn);

    function onKeydown(e) {
      if (e.key === 'Escape') commitAndClose();
    }
    document.addEventListener('keydown', onKeydown);

    document.body.appendChild(backdrop);
  }

  function openWriteModalForWord(item, cells, previewCanvases, store, onQuotaFull, heading) {
    var backdrop = document.createElement('div');
    backdrop.className = 'write-modal-backdrop';

    var card = document.createElement('div');
    card.className = 'write-modal-card';
    backdrop.appendChild(card);

    var title = document.createElement('div');
    title.className = 'write-modal-title';
    title.textContent = heading || item.word;
    card.appendChild(title);

    var cellsRow = document.createElement('div');
    cellsRow.className = 'write-modal-word-cells';
    card.appendChild(cellsRow);

    var wordLen = item.word.length;
    var bigCanvases = cells.map(function (cell, i) {
      var wrap = document.createElement('div');
      wrap.className = 'write-modal-cell-wrap ' + cell.style;
      if (i > 0 && i % wordLen === 0) wrap.classList.add('wgap');
      cellsRow.appendChild(wrap);

      var guide = document.createElement('span');
      guide.className = 'wguide';
      guide.textContent = cell.char;
      wrap.appendChild(guide);

      var canvas = document.createElement('canvas');
      canvas.width = MODAL_WORD_PX;
      canvas.height = MODAL_WORD_PX;
      canvas.className = 'write-modal-cell-canvas';
      wrap.appendChild(canvas);

      var ctx = canvas.getContext('2d');
      var saved = loadInk(store, item.word, item.char, i);
      if (saved) {
        var img = new Image();
        img.onload = function () { ctx.drawImage(img, 0, 0, canvas.width, canvas.height); };
        img.src = saved;
      }

      var drawing = false;
      function pos(e) {
        var rect = canvas.getBoundingClientRect();
        return {
          x: (e.clientX - rect.left) * (canvas.width / rect.width),
          y: (e.clientY - rect.top) * (canvas.height / rect.height),
        };
      }
      canvas.addEventListener('pointerdown', function (e) {
        e.preventDefault();
        drawing = true;
        if (canvas.setPointerCapture) canvas.setPointerCapture(e.pointerId);
        var point = pos(e);
        ctx.beginPath();
        ctx.moveTo(point.x, point.y);
      });
      canvas.addEventListener('pointermove', function (e) {
        if (!drawing) return;
        e.preventDefault();
        var point = pos(e);
        ctx.lineTo(point.x, point.y);
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.lineWidth = 5;
        ctx.strokeStyle = '#1e293b';
        ctx.stroke();
      });
      function finishStroke(e) {
        if (!drawing) return;
        e.preventDefault();
        drawing = false;
      }
      canvas.addEventListener('pointerup', finishStroke);
      canvas.addEventListener('pointercancel', finishStroke);

      return canvas;
    });

    function commitAndClose() {
      var allOk = true;
      bigCanvases.forEach(function (canvas, i) {
        var previewCanvas = previewCanvases[i];
        var previewCtx = previewCanvas.getContext('2d');
        previewCtx.clearRect(0, 0, previewCanvas.width, previewCanvas.height);
        previewCtx.drawImage(canvas, 0, 0, previewCanvas.width, previewCanvas.height);
        var ok = saveInk(store, item.word, item.char, i, previewCanvas.toDataURL('image/webp', 0.6));
        if (!ok) allOk = false;
      });
      if (!allOk && onQuotaFull) onQuotaFull();
      document.body.removeChild(backdrop);
      document.removeEventListener('keydown', onKeydown);
    }

    var actions = document.createElement('div');
    actions.className = 'write-modal-actions';
    card.appendChild(actions);

    var clearBtn = document.createElement('button');
    clearBtn.className = 'btn write-clear';
    clearBtn.textContent = '清除';
    clearBtn.onclick = function () {
      bigCanvases.forEach(function (canvas) {
        canvas.getContext('2d').clearRect(0, 0, canvas.width, canvas.height);
      });
    };
    actions.appendChild(clearBtn);

    var doneBtn = document.createElement('button');
    doneBtn.className = 'btn';
    doneBtn.textContent = '完成';
    doneBtn.onclick = commitAndClose;
    actions.appendChild(doneBtn);

    function onKeydown(e) {
      if (e.key === 'Escape') commitAndClose();
    }
    document.addEventListener('keydown', onKeydown);

    document.body.appendChild(backdrop);
  }

  function renderCanvasRow(item, store, onQuotaFull) {
    var row = document.createElement('div');
    row.className = 'wrow writable';

    var heading = document.createElement('div');
    heading.className = 'write-row-heading';
    var label = document.createElement('div');
    label.className = 'wlabel';
    label.textContent = item.word;
    heading.appendChild(label);

    var headingButtons = document.createElement('div');
    headingButtons.className = 'write-row-buttons';
    var coverBtn = document.createElement('button');
    coverBtn.className = 'btn btn-primary write-cover';
    headingButtons.appendChild(coverBtn);
    var clearBtn = document.createElement('button');
    clearBtn.className = 'btn write-clear';
    clearBtn.textContent = '清除本列';
    headingButtons.appendChild(clearBtn);
    heading.appendChild(headingButtons);
    row.appendChild(heading);

    /* 看字描 → 遮住字自己寫 → 對答案。遮住時整列都不能出現答案，才知道學生記不記得 */
    var stage = 'copy';
    var cue = recallCue(item);
    function setStage(next) {
      stage = next;
      row.classList.toggle('covered', stage === 'cover');
      row.classList.toggle('checking', stage === 'check');
      label.textContent = stage === 'cover' ? cue : item.word;
      coverBtn.textContent = stage === 'copy' ? '🙈 遮住字，自己寫' : stage === 'cover' ? '👀 對答案' : '↺ 回到看字描';
    }

    var cellsBox = document.createElement('div');
    cellsBox.className = 'wcells screen-cells';
    row.appendChild(cellsBox);

    var cells = buildCells(item.word);
    var canvases = cells.map(function (cell, i) {
      var wrap = document.createElement('div');
      wrap.className = 'wcanvasWrap ' + cell.style;
      if (i > 0 && i % item.word.length === 0) wrap.classList.add('wgap');

      var guide = document.createElement('span');
      guide.className = 'wguide';
      // 空白格也放字，但只有「對答案」時才看得到
      guide.textContent = cell.char || item.word.charAt(i % item.word.length);
      wrap.appendChild(guide);

      var canvas = document.createElement('canvas');
      canvas.width = CELL_PX;
      canvas.height = CELL_PX;
      canvas.className = 'wcanvas';
      canvas.setAttribute('aria-label', item.word + ' 第 ' + (i + 1) + ' 格手寫區');
      wrap.appendChild(canvas);
      cellsBox.appendChild(wrap);

      var ctx = canvas.getContext('2d');
      var saved = loadInk(store, item.word, item.char, i);
      if (saved) {
        var img = new Image();
        img.onload = function () { ctx.drawImage(img, 0, 0); };
        img.src = saved;
      }

      wrap.addEventListener('click', function () {
        // 遮住時只開單格，整詞視窗會把描紅字露出來
        if (stage === 'cover') {
          openWriteModal(item, i, cell, canvas, store, onQuotaFull, cue);
        } else if (wholeWordMode && item.word.length > 1) {
          openWriteModalForWord(item, cells, canvases, store, onQuotaFull);
        } else {
          openWriteModal(item, i, cell, canvas, store, onQuotaFull);
        }
      });
      return canvas;
    });

    function clearFinal() {
      cells.forEach(function (cell, i) {
        if (cell.style !== 'blank') return;
        clearInkCell(store, item.word, item.char, i);
        canvases[i].getContext('2d').clearRect(0, 0, CELL_PX, CELL_PX);
      });
    }
    coverBtn.onclick = function () {
      if (stage === 'copy') { clearFinal(); setStage('cover'); }   // 上次寫的字要擦掉，不然就是看著舊答案寫
      else setStage(stage === 'cover' ? 'check' : 'copy');
    };
    setStage('copy');

    clearBtn.onclick = function () {
      clearInkForWord(store, item.word, item.char);
      canvases.forEach(function (canvas) {
        canvas.getContext('2d').clearRect(0, 0, canvas.width, canvas.height);
      });
    };

    return row;
  }

  /* 投影：看讀音和語詞，自己把□寫出來，再對答案。只寫要練的那個字 */
  function renderRecallCell(item, store, onQuotaFull) {
    var at = Math.max(0, item.word.indexOf(item.char));
    var cellIndex = item.word.length * 2 + at;      // 跟字主板的空白格共用筆跡
    var wrap = document.createElement('div');
    wrap.className = 'projcell-wrap blank';
    var guide = document.createElement('span');
    guide.className = 'projcell-guide';
    wrap.appendChild(guide);
    var canvas = document.createElement('canvas');
    canvas.width = CELL_PX;
    canvas.height = CELL_PX;
    canvas.className = 'projcell-canvas';
    canvas.setAttribute('aria-label', '點一下，上台寫這個字');
    wrap.appendChild(canvas);
    wrap.addEventListener('click', function () {
      openWriteModal(item, cellIndex, { char: '', style: 'blank' }, canvas, store, onQuotaFull, recallCue(item));
    });
    clearInkCell(store, item.word, item.char, cellIndex);
    return {
      el: wrap,
      check: function () { guide.textContent = item.char; wrap.classList.add('checked'); },
      again: function () {
        guide.textContent = '';
        wrap.classList.remove('checked');
        clearInkCell(store, item.word, item.char, cellIndex);
        canvas.getContext('2d').clearRect(0, 0, CELL_PX, CELL_PX);
      },
    };
  }

  function renderWriteBoard(container, basket, store, onQuotaFull) {
    container.innerHTML = '';
    if (!basket.length) {
      container.className = 'write-empty';
      container.textContent = '還沒有選語詞。';
      return;
    }
    container.className = '';

    var toggle = document.createElement('label');
    toggle.className = 'write-mode-toggle';
    var checkbox = document.createElement('input');
    checkbox.type = 'checkbox';
    checkbox.checked = wholeWordMode;
    checkbox.onchange = function () { wholeWordMode = checkbox.checked; };
    toggle.appendChild(checkbox);
    toggle.appendChild(document.createTextNode(' 整詞一起寫（點格子彈出整個詞）'));
    container.appendChild(toggle);

    ZhuData.basketOps.sortByGrade(basket).forEach(function (item) {
      container.appendChild(renderCanvasRow(item, store, onQuotaFull));
    });
  }

  function printSheet(basket) {
    if (!basket || !basket.length) {
      alert('還沒有選語詞，先點幾個語詞再列印。');
      return;
    }
    var sheet = document.getElementById('printSheet');
    sheet.innerHTML = '';

    var h = document.createElement('h1');
    h.className = 'wtitle';
    h.textContent = '語詞練習';
    sheet.appendChild(h);

    ZhuData.basketOps.sortByGrade(basket).forEach(function (item) {
      sheet.appendChild(renderRow(item));
    });

    window.print();
  }

  var api = {
    buildCells: buildCells,
    printSheet: printSheet,
    inkKeyFor: inkKeyFor,
    loadInk: loadInk,
    saveInk: saveInk,
    clearInkForWord: clearInkForWord,
    renderWriteBoard: renderWriteBoard,
    recallCue: recallCue,
    clearInkCell: clearInkCell,
    renderRecallCell: renderRecallCell,
    openWriteModal: openWriteModal,
    openWriteModalForWord: openWriteModalForWord,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  return api;
})();
