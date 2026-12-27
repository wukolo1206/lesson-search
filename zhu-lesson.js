// zhu-lesson.js — 一題（或一個字）怎麼練：分出「比讀音」「比字形」的小組，並挑新語詞讓學生自己試
// 資料優先用已依簡編本查證的 guided-sound-data.js／guided-xj-data.js，沒有才用試算表細目。
var ZhuLesson = (function () {
  'use strict';

  var MAX_TRY = 6;

  function text(v) { return String(v === null || v === undefined ? '' : v); }

  /* 輕聲統一寫在前面（簡編本寫法） */
  function normReading(r) {
    r = text(r).replace(/\s+/g, '');
    if (r.length > 1 && r.charAt(r.length - 1) === '˙') r = '˙' + r.slice(0, -1);
    return r;
  }

  /* 題幹與四個選項分開，投影時一行一個選項 */
  function splitQuestion(raw) {
    var t = text(raw).trim().replace(/^\d+\.\s*/, '');
    var parts = t.split(/[（(][1-4][)）]/);
    return { stem: parts[0].trim(), options: parts.slice(1).map(function (s) { return s.trim(); }) };
  }

  function mask(word, char) { return text(word).split(char).join('□'); }

  /* 辭典釋義只留第一個意思，去掉例句，投影才讀得完 */
  function shortMeaning(def) {
    var t = text(def).replace(/_x000D_/g, '').split(/\r?\n/)[0];
    t = t.replace(/^\s*1\.\s*/, '').split('[例]')[0].split('△')[0].split('◎')[0].trim();
    var end = t.indexOf('。');
    if (end >= 0) t = t.slice(0, end + 1);
    return t.length > 45 ? '' : t;
  }

  function unique(list) {
    return list.filter(function (x, i) { return x && list.indexOf(x) === i; });
  }

  /* 候選字／讀音固定用字碼排，不跟語詞的順序走，學生不能照順序猜 */
  function sorted(list) { return unique(list).sort(); }

  function radicalHint(rad, meaning) {
    if (!rad || !meaning) return '';
    return '「' + rad + '」部，' + meaning;
  }

  function soundGroup(char, items, readingsOf) {
    var reads = unique(items.map(function (it) { return it.read; }));
    if (reads.length < 2) reads = unique(reads.concat((readingsOf ? readingsOf(char) : []).map(normReading))).slice(0, 3);
    return { kind: 'sound', char: char, cands: sorted(reads), items: items };
  }

  function shapeGroup(items, extra) {
    return { kind: 'shape', cands: sorted(items.map(function (it) { return it.char; }).concat(extra || [])), items: items };
  }

  function item(char, word, read, why, context) {
    return { char: char, word: text(word), read: normReading(read), why: why || '', context: context || '' };
  }

  /* 只有一個字的「詞」遮住就沒線索了，改用題目原句 */
  function halfOf(ctx, i, char) {
    var halves = text(ctx).split(/[／╱]/);
    return (halves[i] || halves[0] || '').replace('「' + char + '」', '□').replace(/[「」]/g, '');
  }

  function fromCompare(entry, readingsOf) {
    return entry.pairs.map(function (p) {
      var items = [p.a, p.b].map(function (s, i) {
        return item(s.ch, s.word, s.read, shortMeaning(s.def), text(s.word).length === 1 ? halfOf(s.ctx, i, s.ch) : '');
      });
      return p.a.ch === p.b.ch ? soundGroup(p.a.ch, items, readingsOf) : shapeGroup(items);
    });
  }

  function fromShapePairs(entry) {
    return entry.pairs.map(function (p) {
      return shapeGroup([[p.a, p.aw], [p.b, p.bw]].map(function (x) {
        var d = p[x[0]] || {};
        return item(x[0], x[1], d.read, radicalHint(d.rad, d.radMean) || shortMeaning(d.wordDef));
      }));
    });
  }

  function fromShapeRows(rows) {
    var items = (rows || []).filter(function (r) { return text(r['字']).trim() && text(r['語詞']).indexOf(text(r['字']).trim()) >= 0; })
      .map(function (r) { return item(text(r['字']).trim(), text(r['語詞']).trim(), '', text(r['解釋']).trim()); });
    if (items.length < 2) return items.length ? [shapeGroup(items)] : [];
    // 細目把容易混淆的字排在一起：超過 4 個時，兩個兩個一組
    if (items.length <= 4) return [shapeGroup(items)];
    var out = [];
    for (var i = 0; i < items.length; i += 2) out.push(shapeGroup(items.slice(i, i + 2)));
    return out;
  }

  /* 一句有好幾個□時，只留第 k 個，其他改成＿，才知道在問哪一格 */
  function onlyBlank(sentence, k) {
    var n = -1;
    return text(sentence).replace(/□/g, function () { n += 1; return n === k ? '□' : '＿'; });
  }

  function fromPick(entry, shapeRows) {
    if (entry.mode === 'fill') {
      return [shapeGroup(entry.slots.map(function (s, k) {
        return item(s.ch, s.word, s.read, radicalHint(s.rad, s.radMean) || shortMeaning(s.def), s.by || text(s.word).length === 1 ? onlyBlank(entry.sentence, k) : '');
      }), [].concat.apply([], entry.slots.map(function (s) { return s.cands || []; })))];
    }
    var target = item(entry.target, entry.word, entry.read, radicalHint(entry.rad, entry.radMean) || shortMeaning(entry.def));
    var others = [].concat.apply([], fromShapeRows(shapeRows).map(function (g) { return g.items; }))
      .filter(function (it) { return it.char !== entry.target; });
    return [shapeGroup([target].concat(others))];
  }

  /* 錯別字：把寫錯的字和正確的字放在一起選；句子裡的【】換成□ */
  function fromMistakes(rows, parse) {
    return (rows || []).map(function (r) {
      var p = parse(r);
      if (!p.wrongChar || !p.correctChar || p.wrongChar === p.correctChar) return null;
      var why = /—\s*.\s*[（(]([^（()）]+)[)）]/.exec(text(r['字義說明']));
      var g = shapeGroup([item(p.correctChar, r['正確詞語'], '', why ? why[1] : '', text(r['錯誤寫法']).replace(/【.】/, '□'))], [p.wrongChar]);
      g.wrongChar = p.wrongChar;
      return g;
    }).filter(Boolean);
  }

  function fromSoundRows(rows, readingsOf) {
    var by = {};
    (rows || []).forEach(function (r) {
      var c = text(r['破音字']).trim();
      if (!c) return;
      (by[c] = by[c] || []).push(item(c, text(r['詞語']).trim(), r['注音'], shortMeaning(r['字義說明'])));
    });
    return Object.keys(by).map(function (c) { return soundGroup(c, by[c], readingsOf); });
  }

  /* 都沒有細目時，用題目重點括號裡的字，例如「(拆/折)」 */
  function fromTopic(topic) {
    var m = /[（(]([^（()）]+)[)）]/.exec(text(topic));
    if (!m) return [];
    return m[1].split(/[；;]/).map(function (part) {
      var chars = unique(part.split('/').map(function (s) { return s.trim(); }).filter(function (s) { return /^[\u3400-\u9fff]$/.test(s); }));
      return chars.length > 1 ? { kind: 'shape', cands: chars.sort(), items: [] } : null;
    }).filter(Boolean);
  }

  function dedupe(groups) {
    groups.forEach(function (g) {
      g.items = g.items.filter(function (it, i) {
        return g.items.findIndex(function (x) { return x.word === it.word && x.char === it.char; }) === i;
      });
    });
    return groups;
  }

  function groupsOfQuestion(questionId, src) { return dedupe(findGroups(questionId, src)); }

  /* src：{ questions, sound, shape, mistake（試算表各列）, guidedSound, guidedShape, parseMistake, readingsOf } */
  function findGroups(questionId, src) {
    var id = text(questionId), gs = src.guidedSound || {}, gx = src.guidedShape || {};
    function mine(rows) { return (rows || []).filter(function (r) { return text(r['題目ID']) === id; }); }
    if (gs.py && gs.py[id]) return fromSoundRows(gs.py[id], src.readingsOf);
    if (gx[id]) return fromShapePairs(gx[id]);
    if (gs.cmp && gs.cmp[id]) return fromCompare(gs.cmp[id], src.readingsOf);
    if (gs.pick && gs.pick[id]) return fromPick(gs.pick[id], mine(src.shape));
    var mistakes = src.parseMistake ? fromMistakes(mine(src.mistake), src.parseMistake) : [];
    if (mistakes.length) return mistakes;
    var sound = fromSoundRows(mine(src.sound), src.readingsOf);
    if (sound.length) return sound;
    var shape = fromShapeRows(mine(src.shape));
    if (shape.length) return shape;
    var q = mine(src.questions)[0];
    return q && /同音|形近/.test(text(q['類別'])) ? fromTopic(q['題目重點']) : [];
  }

  /* 沒有指定題目時：把這個字考過的各組混淆字收在一起（同一組只留一次） */
  function groupsOfChar(char, questionIds, src) {
    var seen = {}, out = [];
    (questionIds || []).forEach(function (id) {
      groupsOfQuestion(id, src).forEach(function (g) {
        if (g.kind === 'sound' ? g.char !== char : g.cands.indexOf(char) < 0) return;
        var key = g.kind + g.cands.join('') + g.items.map(function (it) { return it.word; }).join('|');
        if (seen[key]) return;
        seen[key] = true;
        out.push(g);
      });
    });
    return out.slice(0, 4);
  }

  /* 這一題要教的字：只放正確的字，寫錯的字不當成教學字 */
  function charsOfGroups(groups) {
    return unique([].concat.apply([], (groups || []).map(function (g) {
      return g.items.length ? g.items.map(function (it) { return it.char; }) : g.cands;
    })));
  }

  /* 細目和題目對不起來（整題沒有一個字出現在題目裡）時不使用；有查證過的資料就換上 */
  function repairShapeRows(tables, src) {
    var byId = {};
    (tables.questions || []).forEach(function (q) {
      // 用注音出題時字不在題幹裡，所以也看題目重點括號內的字（括號外的「辨析」不算）
      byId[text(q['題目ID'])] = text(q['完整題目與選項']) + ((/[（(].*[)）]/.exec(text(q['題目重點'])) || [''])[0]);
    });
    var ok = {};
    (tables.shape || []).forEach(function (r) {
      var id = text(r['題目ID']);
      if (!byId[id] || byId[id].indexOf(text(r['字']).trim()) >= 0) ok[id] = true;
    });
    var bad = unique((tables.shape || []).map(function (r) { return text(r['題目ID']); })).filter(function (id) { return !ok[id]; });
    var rows = (tables.shape || []).filter(function (r) { return ok[text(r['題目ID'])]; });
    bad.forEach(function (id) {
      groupsOfQuestion(id, { guidedSound: src.guidedSound, guidedShape: src.guidedShape }).forEach(function (g) {
        if (g.kind !== 'shape') return;
        g.items.forEach(function (it) { rows.push({ '題目ID': id, '字': it.char, '語詞': it.word, '解釋': it.why }); });
      });
    });
    return { rows: rows, replaced: bad };
  }

  /* 穩定但看不出規律的順序，避免答案照順序排 */
  function scatter(list) {
    function h(s) { var n = 7; for (var i = 0; i < s.length; i++) n = (n * 31 + s.charCodeAt(i)) % 9973; return n; }
    return list.slice().sort(function (a, b) { return h(a.word) - h(b.word) || (a.word < b.word ? -1 : 1); });
  }

  function roundRobin(lists, max) {
    var out = [], i = 0, more = true;
    while (more && out.length < max) {
      more = false;
      for (var k = 0; k < lists.length && out.length < max; k++) {
        if (lists[k].length > i) { out.push(lists[k][i]); more = true; }
      }
      i += 1;
    }
    return out;
  }

  /* 換新語詞自己試。env：{ wordsOf(char)→[詞]（由易到難）, dict(word)→[[注音,釋義]], readingsOf(char), used:題目文字 }
     規則：題目和小組裡出現過的詞不用；換成同組另一個字也成詞的不用；讀音查不到就不用（不猜讀音）。 */
  function readingIn(word, char, env) {
    var at = word.indexOf(char);
    if (at < 0) return '';
    var d = env.dict ? env.dict(word) : [];
    if (d && d.length) {
      var reads = unique(d.map(function (e) {
        var s = text(e[0]).replace(/（.*?）/g, '').trim().split(/[\s　]+/);
        return s.length === word.length ? normReading(s[at]) : '';
      }));
      return reads.length === 1 ? reads[0] : '';
    }
    var all = env.readingsOf ? env.readingsOf(char) : [];
    return all.length === 1 ? normReading(all[0]) : '';
  }

  /* 補上資料裡沒寫的讀音（查得到才補） */
  function fillReadings(groups, env) {
    groups.forEach(function (g) {
      g.items.forEach(function (it) { if (!it.read) it.read = readingIn(it.word, it.char, env); });
    });
    return groups;
  }

  function tryItems(groups, env) {
    var used = text(env.used);
    function fresh(word, char) {
      if (env.dict && !(env.dict(word) || []).length) return false;   // 辭典沒收的詞不拿來考學生
      return word.length >= 2 && word.length <= 4 && word.split(char).length === 2 && used.indexOf(word) < 0 &&
        !groups.some(function (g) { return g.items.some(function (it) { return it.word === word; }); });
    }
    var lists = [];
    (groups || []).forEach(function (g) {
      if (g.kind === 'sound') {
        var by = {};
        env.wordsOf(g.char).forEach(function (w) {
          if (!fresh(w, g.char)) return;
          var r = readingIn(w, g.char, env);
          if (g.cands.indexOf(r) < 0) return;
          (by[r] = by[r] || []).push({ kind: 'sound', char: g.char, word: w, read: r, cands: g.cands });
        });
        g.cands.forEach(function (r) { if (by[r]) lists.push(by[r]); });
        return;
      }
      g.cands.forEach(function (c) {
        var others = g.cands.filter(function (x) { return x !== c; });
        lists.push(env.wordsOf(c).filter(function (w) {
          return fresh(w, c) && !others.some(function (o) {
            var swapped = w.replace(c, o);
            return env.wordsOf(o).indexOf(swapped) >= 0 || (env.dict && (env.dict(swapped) || []).length);
          });
        }).map(function (w) {
          return { kind: 'shape', char: c, word: w, read: readingIn(w, c, env), cands: g.cands };
        }).filter(function (it) { return it.read; }));
      });
    });
    var seen = {};
    return scatter(roundRobin(lists, MAX_TRY).filter(function (it) {
      if (seen[it.word]) return false;
      seen[it.word] = true;
      return true;
    }));
  }

  var api = {
    normReading: normReading, splitQuestion: splitQuestion, mask: mask, shortMeaning: shortMeaning,
    groupsOfQuestion: groupsOfQuestion, groupsOfChar: groupsOfChar, charsOfGroups: charsOfGroups,
    repairShapeRows: repairShapeRows, readingIn: readingIn, fillReadings: fillReadings, tryItems: tryItems,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  return api;
})();
