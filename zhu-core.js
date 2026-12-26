// zhu-core.js — 各畫面共用：開機、索引、boardState、選好的語詞
var ZhuCore = (function () {
  'use strict';

  var store = null;
  var index = null;
  var radicals = null;
  var tables = null;
  var basket = [];
  var selectedChars = [];
  var taughtChars = [];          // 字主板手動標記的已教字（zhu.taught.v1）
  var activeSelectedIndex = 0;
  var lsImpl = null;
  // 講義「已教過」（以題記）。全站共用這一份：字主板讀它推算已教字，標記時有題目情境也寫回它。
  var CLASS_TAUGHT_KEY = 'taught_questions_v1';

  var state = {
    char: null,
    contextQuestionId: null,
    grade: '三年級',
    publisher: '康軒',
  };

  function init(localStorageImpl) {
    lsImpl = localStorageImpl || (typeof window !== 'undefined' ? window.localStorage : null);
    store = ZhuStore.create(localStorageImpl);
    state.grade = (store.get('prefs', {}).grade) || '三年級';
    basket = store.get('basket', []);
    selectedChars = normalizeSelectedChars(store.get('selection', []));
    taughtChars = normalizeTaughtChars(store.get('taught', []));
    activeSelectedIndex = 0;
    return store;
  }

  function normalizeSelectedChars(queue) {
    var out = [];
    (Array.isArray(queue) ? queue : []).forEach(function (entry) {
      if (!entry || !entry.char || out.some(function (item) { return item.char === entry.char; })) return;
      out.push({
        char: String(entry.char),
        contextQuestionId: entry.contextQuestionId === null || entry.contextQuestionId === undefined ? null : String(entry.contextQuestionId),
      });
    });
    return out;
  }

  function persistSelectedChars() {
    return store.set('selection', selectedChars);
  }

  function normalizeTaughtChars(chars) {
    var out = [];
    (Array.isArray(chars) ? chars : []).forEach(function (char) {
      char = String(char || '').trim();
      if (!/^[\u3400-\u9fff]$/.test(char) || out.indexOf(char) !== -1) return;
      out.push(char);
    });
    return out;
  }

  function boot(onReady, onError) {
    ZhuData.loadAll().then(function (loaded) {
      if (typeof ZhuLesson !== 'undefined') {
        // 細目和題目對不起來的，改用查證過的資料（試算表本身不動）
        loaded.shape = ZhuLesson.repairShapeRows(loaded, guidedData()).rows;
      }
      tables = loaded;
      index = ZhuData.buildIndex(loaded);
      radicals = ZhuData.buildRadicalIndex(loaded.shape, loaded.mistake);
      onReady();
    }).catch(onError);
  }

  function guidedData() {
    return {
      guidedSound: typeof GUIDED_SOUND_DATA !== 'undefined' ? GUIDED_SOUND_DATA : null,
      guidedShape: typeof GUIDED_XJ_DATA !== 'undefined' ? GUIDED_XJ_DATA : null,
    };
  }
  function readingsOf(char) {
    return ((typeof ZhuConcisedChars !== 'undefined' && ZhuConcisedChars[char]) || []).slice();
  }
  function dictWord(word) {
    return (typeof ZhuConcisedWords !== 'undefined' && ZhuConcisedWords[word]) || [];
  }

  /* 教育部簡編本詞條（約 2MB）：用到才載入。載不到時 done(false)，畫面照樣能用 */
  var dictWaiting = null;
  function loadDict(done) {
    if (typeof ZhuConcisedWords !== 'undefined') { done(true); return; }
    if (dictWaiting) { dictWaiting.push(done); return; }
    dictWaiting = [done];
    var finish = function (ok) { var list = dictWaiting; dictWaiting = null; list.forEach(function (fn) { fn(ok); }); };
    var s = document.createElement('script');
    s.src = 'zhu-concised-words.js';
    s.onload = function () { finish(typeof ZhuConcisedWords !== 'undefined'); };
    s.onerror = function () { finish(false); };
    document.head.appendChild(s);
  }

  /* 三個版本課本裡含這個字的語詞，低年級先出現的排前面 */
  var VOLUMES = ['一上', '一下', '二上', '二下', '三上', '三下', '四上', '四下', '五上', '五下', '六上', '六下'];
  var wordCache = {};
  function textbookWords(char) {
    if (!wordCache[char]) {
      var list = typeof ZhuPublisherWords !== 'undefined' ? ZhuPublisherWords.wordsOf(char) : [];
      wordCache[char] = list.map(function (w, order) {
        return { word: w.word, order: order, at: Math.min.apply(null, w.sources.map(function (x) { return VOLUMES.indexOf(x.volume); })) };
      }).sort(function (a, b) { return a.at - b.at || a.order - b.order; }).map(function (w) { return w.word; });
    }
    return wordCache[char];
  }

  /* 目前這一題（或這個字）要怎麼練：{ question, kind, groups, tries } */
  function getLesson() {
    if (!index || !state.char || typeof ZhuLesson === 'undefined') return null;
    var src = guidedData();
    ['questions', 'sound', 'shape', 'mistake'].forEach(function (key) { src[key] = tables[key]; });
    src.parseMistake = ZhuData.parseMistakeRow;
    src.readingsOf = readingsOf;
    var question = (tables.questions || []).find(function (q) { return String(q['題目ID']) === String(state.contextQuestionId); }) || null;
    var groups = question
      ? ZhuLesson.groupsOfQuestion(question['題目ID'], src)
      : ZhuLesson.groupsOfChar(state.char, index.questionsOf(state.char).map(function (q) { return q['題目ID']; }), src);
    var env = { wordsOf: textbookWords, dict: typeof ZhuConcisedWords !== 'undefined' ? dictWord : null,
      readingsOf: readingsOf, used: question ? question['完整題目與選項'] : '' };
    ZhuLesson.fillReadings(groups, env);
    var tryFrom = groups;
    if (!groups.length) {
      var reads = readingsOf(state.char).map(ZhuLesson.normReading);
      tryFrom = [{ kind: reads.length > 1 ? 'sound' : 'shape', char: state.char, cands: reads.length > 1 ? reads : [state.char], items: [] }];
    }
    var kind = tryFrom.every(function (g) { return g.kind === 'sound'; }) ? 'sound' : 'shape';
    return { question: question, kind: kind, groups: groups, tries: ZhuLesson.tryItems(tryFrom, env) };
  }

  /* 這一題要教的字（不含寫錯的那個字） */
  function charsOfQuestion(questionId) {
    if (!tables || typeof ZhuLesson === 'undefined') return [];
    var src = guidedData();
    ['questions', 'sound', 'shape', 'mistake'].forEach(function (key) { src[key] = tables[key]; });
    src.parseMistake = ZhuData.parseMistakeRow;
    src.readingsOf = readingsOf;
    return ZhuLesson.charsOfGroups(ZhuLesson.groupsOfQuestion(questionId, src));
  }

  function getIndex() { return index; }
  function getRadicals() { return radicals; }
  function getTables() { return tables; }
  function getBasket() { return basket.slice(); }
  function getStore() { return store; }
  function getSelectedChars() { return selectedChars.map(function (entry) { return { char: entry.char, contextQuestionId: entry.contextQuestionId }; }); }
  function getActiveSelectedIndex() { return activeSelectedIndex; }
  function readClassTaught() {
    try {
      var v = JSON.parse((lsImpl && lsImpl.getItem(CLASS_TAUGHT_KEY)) || '[]');
      return Array.isArray(v) ? v.map(String) : [];
    } catch (e) { return []; }
  }
  function writeClassTaught(ids) {
    try { lsImpl.setItem(CLASS_TAUGHT_KEY, JSON.stringify(ids)); return true; } catch (e) { return false; }
  }
  function taughtQuestionIds() { return readClassTaught(); }
  function setQuestionTaught(questionId, taught) {
    if (questionId === null || questionId === undefined || questionId === '') return true;
    var id = String(questionId), ids = readClassTaught(), at = ids.indexOf(id);
    if (taught && at === -1) ids.push(id);
    if (!taught && at !== -1) ids.splice(at, 1);
    return writeClassTaught(ids);
  }
  /* 這個字考過的題目裡，講義標了已教過的 */
  function taughtQuestionsOf(char) {
    if (!index) return [];
    var set = readClassTaught();
    return index.questionsOf(char).filter(function (q) { return set.indexOf(String(q['題目ID'])) !== -1; });
  }
  function isManualTaughtChar(char) { return taughtChars.indexOf(char) !== -1; }
  function isTaughtChar(char) { return isManualTaughtChar(char) || taughtQuestionsOf(char).length > 0; }
  function getTaughtChars() {
    var out = taughtChars.slice();
    if (index) index.allChars().forEach(function (c) { if (out.indexOf(c) === -1 && taughtQuestionsOf(c).length) out.push(c); });
    return out;
  }

  /* 標記／取消已教：字主板手動標記；有題目情境時同一題也寫回講義。
     取消時若這個字還有其他題在講義標了已教過，仍會顯示已教（要到講義取消）。 */
  function setTaughtChar(char, taught, contextQuestionId) {
    char = String(char || '').trim();
    if (!/^[\u3400-\u9fff]$/.test(char)) return false;
    var next = taughtChars.slice();
    var indexValue = next.indexOf(char);
    if (taught && indexValue === -1) next.push(char);
    if (!taught && indexValue !== -1) next.splice(indexValue, 1);
    if (!store.set('taught', next)) return false;
    taughtChars = next;
    return setQuestionTaught(contextQuestionId, taught);
  }

  function resetTaughtChars() {
    if (!store.set('taught', [])) return false;
    taughtChars = [];
    return true;
  }

  function setSelectedChars(queue) {
    selectedChars = normalizeSelectedChars(queue);
    activeSelectedIndex = Math.min(activeSelectedIndex, Math.max(0, selectedChars.length - 1));
    return persistSelectedChars();
  }

  function addSelectedChar(char, contextQuestionId) {
    if (!char || selectedChars.some(function (entry) { return entry.char === char; })) return true;
    selectedChars.push({
      char: String(char),
      contextQuestionId: contextQuestionId === null || contextQuestionId === undefined ? null : String(contextQuestionId),
    });
    return persistSelectedChars();
  }

  function removeSelectedChar(char) {
    var removedIndex = selectedChars.findIndex(function (entry) { return entry.char === char; });
    if (removedIndex === -1) return true;
    selectedChars.splice(removedIndex, 1);
    if (removedIndex < activeSelectedIndex) activeSelectedIndex -= 1;
    activeSelectedIndex = Math.min(activeSelectedIndex, Math.max(0, selectedChars.length - 1));
    return persistSelectedChars();
  }

  function setActiveSelectedIndex(indexValue) {
    var max = Math.max(0, selectedChars.length - 1);
    activeSelectedIndex = Math.max(0, Math.min(max, Number(indexValue) || 0));
    return activeSelectedIndex;
  }

  function setGrade(grade) {
    state.grade = grade;
    store.set('prefs', { grade: grade });
  }

  function addToBasket(entry) {
    basket = ZhuData.basketOps.add(basket, entry);
    return store.set('basket', basket);
  }

  function removeFromBasket(word, char) {
    basket = ZhuData.basketOps.remove(basket, word, char);
    return store.set('basket', basket);
  }

  function clearBasket() {
    basket = [];
    return store.set('basket', basket);
  }

  function isInBasket(word, char) {
    var key = word + '@' + char;
    return basket.some(function (x) { return x.word + '@' + x.char === key; });
  }

  function getWordApplicationResult() {
    return store.get('wordApplication', null);
  }

  function setWordApplicationResult(result) {
    return store.set('wordApplication', result);
  }

  function clearAll() {
    store.clearAll();
    basket = [];
    selectedChars = [];
    activeSelectedIndex = 0;
  }

  return {
    state: state,
    init: init,
    boot: boot,
    loadDict: loadDict,
    dictWord: dictWord,
    getLesson: getLesson,
    charsOfQuestion: charsOfQuestion,
    getIndex: getIndex,
    getRadicals: getRadicals,
    getTables: getTables,
    getBasket: getBasket,
    getStore: getStore,
    getSelectedChars: getSelectedChars,
    getTaughtChars: getTaughtChars,
    isTaughtChar: isTaughtChar,
    isManualTaughtChar: isManualTaughtChar,
    taughtQuestionsOf: taughtQuestionsOf,
    taughtQuestionIds: taughtQuestionIds,
    setQuestionTaught: setQuestionTaught,
    setTaughtChar: setTaughtChar,
    resetTaughtChars: resetTaughtChars,
    setSelectedChars: setSelectedChars,
    addSelectedChar: addSelectedChar,
    removeSelectedChar: removeSelectedChar,
    getActiveSelectedIndex: getActiveSelectedIndex,
    setActiveSelectedIndex: setActiveSelectedIndex,
    setGrade: setGrade,
    addToBasket: addToBasket,
    removeFromBasket: removeFromBasket,
    clearBasket: clearBasket,
    isInBasket: isInBasket,
    getWordApplicationResult: getWordApplicationResult,
    setWordApplicationResult: setWordApplicationResult,
    clearAll: clearAll,
  };
})();
if (typeof module !== 'undefined' && module.exports) module.exports = ZhuCore;
