// 실행: node tests/regression.cjs — 실제 Google 서비스나 유료 API를 호출하지 않음.
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const source = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
new vm.Script(source, {filename: 'Code.gs'});
let passed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log('PASS ' + name); }
  catch (e) { console.error('FAIL ' + name); throw e; }
}
const workTab = '2학년 2학기 영어II 세특 작업';
function textStyle(fields = {}) {
  return {
    fields, copy: () => styleBuilder(fields),
    getForegroundColorObject: () => fields.color == null ? null : fields.color.startsWith('theme:')
      ? {getColorType: () => 'THEME', asThemeColor: () => ({getThemeColorType: () => fields.color.slice(6)})}
      : {getColorType: () => 'RGB', asRgbColor: () => ({asHexString: () => fields.color})},
    getFontFamily: () => fields.fontFamily, getFontSize: () => fields.fontSize,
    isBold: () => fields.bold, isItalic: () => fields.italic,
    isStrikethrough: () => fields.strikethrough, isUnderline: () => fields.underline
  };
}
function styleBuilder(original = {}) {
  const fields = {...original}, b = {build: () => textStyle({...fields})};
  b.setForegroundColor = value => {fields.color = value; return b;};
  b.setForegroundColorObject = b.setForegroundColor;
  for (const key of ['FontFamily', 'FontSize', 'Bold', 'Italic', 'Strikethrough', 'Underline']) {
    b['set' + key] = value => {fields[key[0].toLowerCase() + key.slice(1)] = value; return b;};
  }
  return b;
}
function richBuilder(text = '', styles = [], links = []) {
  styles = styles.slice(); links = links.slice();
  return {
    setText(value) {text = value; styles = []; links = []; return this;},
    setTextStyle(start, end, style) {for (let i = start; i < end; i++) styles[i] = style; return this;},
    setLinkUrl(start, end, link) {for (let i = start; i < end; i++) links[i] = link; return this;},
    build() {
      const styleAt = i => styles[i] || textStyle();
      return {
        getText: () => text, copy: () => richBuilder(text, styles, links), styleAt, linkAt: i => links[i],
        getRuns() {
          const runs = [];
          for (let start = 0; start < text.length;) {
            let end = start + 1;
            while (end < text.length && styles[start] === styles[end]) end++;
            const a = start, b = end;
            runs.push({getStartIndex: () => a, getEndIndex: () => b, getTextStyle: () => styleAt(a)});
            start = end;
          }
          return runs;
        }
      };
    }
  };
}
function env(options = {}) {
  const properties = {PROVIDER: 'gemini', GEMINI_API_KEY: 'fake-test-key', GEMINI_MODEL: 'gemini-3.8-flash',
    KOREAN_BYTE: '3', ...options.properties};
  const grid = new Map(), writes = [], alerts = [], requests = [], sleeps = [], cache = new Map(), history = [];
  let selected = [{getRow: () => 3, getNumRows: () => 1}];
  let html = '', now = Date.UTC(2026, 9, 11), released = 0;
  const historySheet = {getSheetId: () => 10,
    getRange: () => ({getValues: () => [history[0]]}),
    appendRow(row) { if (options.backupFails) throw new Error('백업 저장 실패'); history.push(row); }};
  const set = (row, col, value, formula = null) => grid.set(row + ':' + col, {value, formula, note: get(row, col).note});
  const get = (row, col) => grid.get(row + ':' + col) || {value: '', formula: null, note: ''};
  const note = (row, col, value) => grid.set(row + ':' + col, {...get(row, col), note: value});
  const sheet = {getSheetId: () => 9, getName: () => options.sheetName || workTab, getMaxRows: () => 300,
    getMaxColumns: () => options.maxColumns || 30,
    getLastRow: () => Math.max(2, ...Array.from(grid.keys(), key => Number(key.split(':')[0]))),
    getRange(row, col, height = 1, width = 1) {
      return {
        getValues: () => Array.from({length: height}, (_, r) =>
          Array.from({length: width}, (_, c) => get(row + r, col + c).value)),
        getValue: () => get(row, col).value, getFormula: () => get(row, col).formula,
        getFormulas: () => Array.from({length: height}, (_, r) =>
          Array.from({length: width}, (_, c) => get(row + r, col + c).formula || '')),
        setFormula(formula) {
          writes.push({row, col, height: 1, width: 1, formula});
          set(row, col, '', formula);
        },
        getNote: () => get(row, col).note, setNote: value => note(row, col, value), clearNote: () => note(row, col, ''),
        clearContent: () => set(row, col, ''), setValue: value => set(row, col, value),
        getRichTextValue: () => get(row, col).rich || null,
        getTextStyle: () => textStyle(),
        setRichTextValue(rich) {
          if (col === 21 && options.richFailure) throw new Error('부분 서식 쓰기 실패');
          grid.set(row + ':' + col, {value: rich.getText(), formula: null, note: get(row, col).note, rich});
        },
        setValues(values) {
          writes.push({row, col, height, width, values});
          for (let r = 0; r < height; r++) for (let c = 0; c < width; c++) set(row + r, col + c, values[r][c]);
        }
      };
    }};
  const store = {getProperty: key => properties[key] ?? null,
    setProperty(key, value) { properties[key] = value; },
    setProperties(values) { Object.assign(properties, values); },
    deleteProperty(key) { delete properties[key]; }};
  const ui = {ButtonSet: {OK: 'OK'}, alert: (...args) => alerts.push(args), showModalDialog: () => {}};
  class MockDate extends Date {
    constructor(...args) { super(...(args.length ? args : [now])); }
    static now() { return now; }
  }
  const c = {
    Date: MockDate, PropertiesService: {getDocumentProperties: () => store},
    LockService: {getDocumentLock: () => ({tryLock: () => true, releaseLock: () => released++})},
    CacheService: {getScriptCache: () => ({get: key => cache.get(key) || null, put: (key, value) => cache.set(key, value)})},
    SpreadsheetApp: {getUi: () => ui, getActiveSheet: () => sheet, flush: () => {},
      newRichTextValue: () => richBuilder(), newTextStyle: () => styleBuilder(), ThemeColorType: {ACCENT1: 'ACCENT1'},
      newColor: () => ({setThemeColor(theme) {return {build: () => 'theme:' + theme};}}),
      getActiveSpreadsheet: () => ({toast: () => {}, getSheetById: id => id === 9 ? sheet : null,
        getActiveSheet: () => sheet, getActiveRangeList: () => ({getRanges: () => selected}),
        getSheetByName: name => name === '이상 명단 확인' && !options.missingRoster ? {
          getLastRow: () => 9 + (options.roster || []).length,
          getRange: () => ({getValues: () => options.roster || []})
        } : name === workTab || name === '2학년 2학기 영어II 수행점수 전체(함수버전)' ? sheet
          : name === '수식정보 백업' && options.backupRows ? {
            getLastRow: () => options.backupRows.length + 1,
            getRange: () => ({getValues: () => options.backupRows})
          } : name === '세특 재작성 기록' && history.length ? historySheet : null,
        insertSheet: () => historySheet, setActiveSheet: () => {}})},
    HtmlService: {createHtmlOutput(value) {
      html = value; return {setWidth() {return this;}, setHeight() {return this;}};
    }},
    Utilities: {sleep(ms) {sleeps.push(ms); now += ms;}, formatDate(date) {return date.toISOString();}},
    UrlFetchApp: {fetch(url, opts) {
      requests.push({url, opts, payload: opts.payload ? JSON.parse(opts.payload) : null});
      const reply = options.fetch ? options.fetch(url, opts, requests.length) : gemini(modelText(opts));
      if (reply.throw) throw new Error(reply.throw);
      return {getResponseCode: () => reply.code ?? 200,
        getContentText: () => reply.body ?? JSON.stringify(reply.json)};
    }}
  };
  vm.createContext(c); vm.runInContext(source, c);
  function student(row, fields = {}) {
    const columns = {A: 1, B: 2, C: 3, D: 4, I: 9, L: 12, M: 13, N: 14, O: 15,
      P: 16, Q: 17, R: 18, S: 19, T: 20, U: 21, V: 22, W: 23};
    const defaults = {A: 2, B: 1, C: row - 2, D: '가상 학생', I: '', L: '', M: '', N: 0, O: original,
      P: 120, Q: 3, R: 2, S: 6, T: '', U: '이전 세특', V: 99};
    for (const [column, value] of Object.entries({...defaults, ...fields})) set(row, columns[column], value);
  }
  return {c, sheet, properties, grid, writes, alerts, requests, sleeps, cache, history, set, get, note, student,
    select: rows => { selected = rows.map(row => ({getRow: () => row, getNumRows: () => 1})); },
    advance: ms => {now += ms;}, getHtml: () => html, released: () => released};
}
const first = '영작 수행평가에서 시민과학과 연계한 대기질 관측 연구 계획서를 영작함.';
const goodText = first + ' 시민의 관측 자료를 비교하는 계획을 구체적인 어휘로 설명함.';
const original = 'Citizens collect and compare air quality data for our research project.';
const datum = {writing: original, wordNum: 120, targetScore: 3,
  grammarScore: 2, sentence: 6, contentScores: [], krByte: 3, maxBytes: 1500};
function draft(text = goodText, changes = {}) {
  const body = text.slice(first.length).trim();
  return JSON.stringify({participation_only: false, topic: '대기질 관측', topic_evidence: 'air quality',
    sentences: (body.match(/[^.]+\./g) || []).map(s => ({text: s.trim(), kind: 'content',
      quotes: ['collect and compare air quality data'], score_fields: []})), ...changes});
}
function audit(prompt, supported = true) {
  const claims = JSON.parse(prompt.match(/검사 문장, JSON 배열: (.+)/)[1]);
  return JSON.stringify({checks: claims.map(c => ({index: c.index, supported, reason: supported ? '' : '원문에 없는 주장'}))});
}
function modelText(opts) {
  const payload = JSON.parse(opts.payload);
  const schema = payload.generationConfig?.responseJsonSchema || payload.text?.format?.schema;
  if (!schema) return goodText;
  return schema.properties.checks ? audit(payload.input || payload.contents[0].parts[0].text) : draft();
}
function gemini(text, extra = {}) {return {json: {modelVersion: 'gemini-3.8-flash',
  candidates: [{finishReason: 'STOP', content: {parts: [{text}]}}],
  usageMetadata: {promptTokenCount: 800, candidatesTokenCount: 100, thoughtsTokenCount: 20}, ...extra}};}
const literal = value => JSON.parse(JSON.stringify(value));

test('실제 오류 사례의 단어·조사가 그대로 보존됨', () => {
  const {c} = env();
  const examples = ['글의 흐름이 자연스럽고 메시지가 명확함.', '자원봉사자와 지역 사회를 연결함.',
    '봉사자들이 쉽게 참여함.', '경쟁 업체 대비 자사 서비스의 우수성을 부각함.',
    '부모들의 관심을 기업의 핵심 강점이자 시장의 기회로 제시함.',
    '글로벌 트렌드 분석 능력을 자사의 강점으로 설명함.'];
  for (const text of examples) assert.equal(c.cleanup(text), text);
  assert.equal(c.cleanup('글의\n흐름이 자연스럽고\t명확함.'), '글의 흐름이 자연스럽고 명확함.');
});
test('단어 수 언급은 치환하지 않고 위반으로 검출', () => {
  const {c} = env();
  const text = first + ' 50단어를 작성함.';
  assert.equal(c.cleanup(text), text);
  assert.ok(c.validateSetuk_(text, {...datum, wordNum: 50}, true).includes('170단어 미만 학생의 단어·글자 수 노출'));
  assert.deepEqual(literal(c.validateSetuk_(first + ' 자원봉사자와 자사의 자료를 비교함.', datum, true)), []);
});
test('첫 문장의 활동·연구 주제·완결 골격 검사', () => {
  const {c} = env();
  assert.equal(c.firstSentenceOK(goodText), true);
  assert.equal(c.firstSentenceOK('영작 수행평가 투자 내용을 분석함.'), false);
  assert.equal(c.firstSentenceOK('영작 수행평가에서 시민과학과 연계한 [연구 주제] 연구 계획서를 영작함.'), false);
  assert.deepEqual(literal(c.validateSetuk_(goodText, datum, true)), []);
});
test('완결된 문장만 남기며 마지막 단어를 자르지 않음', () => {
  const {c} = env();
  const next = ' 시민의 관측 자료를 비교하는 구체적인 방법을 설명함.';
  const cap = c.byteLength(first, 3) + 20;
  assert.equal(c.fitCompleteSentences_(first + next, cap, 3), first);
  assert.equal(c.fitCompleteSentences_(first, 20, 3), '');
  assert.equal(c.splitSentences_('측정값 1.5도를 비교함. 연구 계획을 작성함.').sentences.length, 2);
});
test('길이 초과는 완결 문장만 남기고 실제 저장 문장을 검증', () => {
  const {c} = env(); let calls = 0;
  const long = first + ' 관측 자료를 영어로 구체적으로 설명함.'.repeat(15);
  c.callLLM = (prompt, schema, name) => {calls++; return name === 'setuk_audit' ? audit(prompt) : draft(long);};
  const result = c.generateSetuk({...datum, maxBytes: c.byteLength(first, 3) + 50});
  assert.equal(result, first); assert.equal(calls, 2); assert.ok(result.endsWith('함.'));
});
test('검증 API가 실패하면 확인되지 않은 초안을 저장하지 않음', () => {
  const {c} = env(); let calls = 0;
  c.callLLM = () => { if (++calls === 1) return draft(); throw new Error('검증 연결 오류'); };
  assert.throws(() => c.generateSetuk(datum), /검증 연결 오류/);
});
test('형식이 잘못된 JSON 초안은 한 번 보정 후 근거 검증', () => {
  const {c} = env(); let calls = 0;
  c.callLLM = (prompt, schema, name) => ++calls === 1 ? '연구 계획을 작성함.' : name === 'setuk_audit' ? audit(prompt) : draft();
  assert.equal(c.generateSetuk(datum), goodText); assert.equal(calls, 3);
});
test('첫 문장조차 못 들어가면 불완전한 출력 저장 금지', () => {
  const {c} = env(); c.callLLM = () => draft();
  assert.throws(() => c.generateSetuk({...datum, maxBytes: 20}), /검증 실패/);
});
test('평가 불가능한 원문은 참가 문장 허용, 69단어를 자동 참가 처리하지 않음', () => {
  const {c} = env();
  const participation = vm.runInContext('CONFIG.PARTICIPATION_TEXT', c);
  assert.deepEqual(literal(c.validateSetuk_(participation, datum, true)), []);
  assert.equal(c.wordGuidance(69, 1000).levelLabel, '기본미달');
  assert.equal(c.wordGuidance(300, 1000).levelLabel, '최극상');
});
test('분수 점수와 1.5점 구분, 잘못된 점수 검출', () => {
  const {c} = env();
  assert.equal(c.parseNumber_('2/3'), 2); assert.equal(c.parseNumber_('3/3'), 3);
  assert.equal(c.parseScore_('1.5점', [1, 1.5, 2], 'R'), 1.5);
  assert.equal(c.parseScore_('', [1, 2, 3], 'Q'), null);
  assert.throws(() => c.parseScore_('23', [1, 2, 3], 'Q'), /점수/);
});
test('새 채점표와 과제 반영, 무오류 단정과 과거 목표 구문 제거', () => {
  const {c} = env(); const prompt = c.buildPrompt(datum);
  for (const token of ['시민과학', 'If it had not been for', '복합 관계대명사', '오류 3개 이하', '4~8개', '5문장 이하', '70~99단어']) assert.ok(prompt.includes(token));
  assert.ok(!prompt.includes('현재완료 진행형')); assert.ok(!prompt.includes('기업 투자 제안서'));
  assert.ok(c.validateSetuk_(first + ' 문법 오류 없이 내용을 표현함.', datum, true).length);
  assert.deepEqual(literal(c.validateSetuk_(first + ' 자료 부족에 대한 해결 방안을 서술함.', datum, true)), []);
});
test('전체 수식은 보존하고 U·V만 저장', () => {
  const e = env(); e.student(3); e.set(3, 14, 0, '=LEN(M3)*3');
  e.set(3, 16, 120, '=WORDCOUNT(O3)'); e.set(3, 19, 6, '=SENTENCES(O3)');
  e.c.processRows([3], e.sheet);
  assert.ok(e.writes.length); assert.ok(e.writes.every(w => w.col === 21 && w.width === 2));
  assert.equal(e.get(3, 16).formula, '=WORDCOUNT(O3)');
  assert.equal(e.get(3, 19).formula, '=SENTENCES(O3)');
  assert.equal(e.get(3, 21).value, goodText);
  assert.equal(e.properties.PENDING_SETUK_RUN, undefined);
  assert.equal(e.released(), 1);
});
test('I와 L이 모두 길면 실제 연결 공백을 포함해 1,500바이트까지만 저장', () => {
  const e = env();
  const l = '매우  충실한 학습태도를 지님.';
  const bytesForI = 1500 - e.c.byteLength(l + ' ' + goodText + ' ', 3);
  const i = '가'.repeat(Math.floor(bytesForI / 3)) + '.'.repeat(bytesForI % 3);
  e.student(3, {L: l, I: i});
  e.c.processRows([3]);
  assert.equal(e.get(3, 21).value, l + ' ' + goodText + ' ' + i);
  assert.equal(e.get(3, 22).value, 1500);
});
test('학습태도가 지나치게 길면 API 요청 없이 기존 결과 유지', () => {
  const e = env(); e.student(3, {L: '가'.repeat(499)}); e.c.processRows([3]);
  assert.equal(e.requests.length, 0); assert.equal(e.get(3, 21).value, '이전 세특');
  assert.deepEqual(JSON.parse(e.properties.PENDING_SETUK_RUN).rows, [3]);
});
test('부정행위·미제출은 API 설정 없이도 강제 비움, 참가함은 고정 문장', () => {
  const e = env({properties: {PROVIDER: '', GEMINI_API_KEY: ''}});
  e.student(3, {T: '부정행위', L: '학습태도 문구'}); e.student(4, {T: '미제출'});
  e.student(5, {T: '참가함', I: '말하기 문구', L: '학습태도 문구'}); e.c.processRows([3, 4, 5]);
  assert.equal(e.get(3, 21).value, ''); assert.equal(e.get(3, 22).value, 0);
  assert.equal(e.get(4, 21).value, ''); assert.match(e.get(5, 21).value, /영작 수행평가에 참가함\.$/);
  assert.ok(!e.get(5, 21).value.includes('문구')); assert.equal(e.requests.length, 0);
});
test('원문 빈칸은 기존 결과 보존', () => {
  const e = env(); e.student(3, {O: ''}); e.c.processRows([3]);
  assert.equal(e.get(3, 21).value, '이전 세특'); assert.equal(e.requests.length, 0);
  assert.equal(JSON.parse(e.properties.LAST_SETUK_USAGE).skipped, 1);
});
test('API 빈 본문은 실패로 처리하고 재실행 행 기록', () => {
  const e = env({fetch: () => gemini('')}); e.student(3); e.c.processRows([3]);
  assert.equal(e.get(3, 21).value, '이전 세특'); assert.equal(e.writes.length, 0);
  assert.deepEqual(JSON.parse(e.properties.PENDING_SETUK_RUN).rows, [3]);
  assert.ok(e.alerts.some(args => args.join(' ').includes('빈 본문')));
});
test('대량 처리 중단에도 앞선 행은 저장되며 원래 시트에서 재개', () => {
  const e = env(); e.student(3); e.student(4); e.student(5);
  e.c.generateSetuk = () => {e.advance(241000); return goodText;};
  e.c.processRows([3, 4, 5]); assert.equal(e.get(3, 21).value, goodText);
  assert.equal(e.get(4, 21).value, '이전 세특');
  assert.deepEqual(JSON.parse(e.properties.PENDING_SETUK_RUN), {sheetId: 9, rows: [4, 5], profile: 'gemini'});
  e.c.generateSetuk = () => goodText; e.c.resumePendingRows();
  assert.equal(e.get(4, 21).value, goodText); assert.equal(e.get(5, 21).value, goodText);
  assert.equal(e.properties.PENDING_SETUK_RUN, undefined);
});
test('Gemini 3.8에는 LOW 사고 수준과 공통 토큰 상한 적용', () => {
  const e = env(); e.student(3); e.c.processRows([3]);
  const payload = e.requests[0].payload;
  assert.equal(payload.generationConfig.maxOutputTokens, 3000);
  assert.deepEqual(payload.generationConfig.thinkingConfig, {thinkingLevel: 'LOW'});
  assert.equal(payload.generationConfig.temperature, undefined);
  const stats = JSON.parse(e.properties.LAST_SETUK_USAGE);
  assert.equal(stats.inputTokens, 1600); assert.equal(stats.outputTokens, 240);
  assert.equal(stats.thinkingTokens, 40); assert.equal(stats.groundingChecks, 1);
  assert.deepEqual(stats.actualModels, ['gemini-3.8-flash']);
});
test('Gemini 2.5 Flash의 사고 끄기 요청은 별도로 유지', () => {
  const e = env(); e.c.callGemini('test', {key: 'fake', model: 'gemini-2.5-flash'});
  assert.deepEqual(e.requests[0].payload.generationConfig.thinkingConfig, {thinkingBudget: 0});
});
test('HTTP 429·503은 재시도, 인증 실패는 재시도하지 않음', () => {
  const e = env({fetch: (_, __, n) => n < 3 ? {code: n === 1 ? 429 : 503, json: {error: {message: 'busy'}}} : gemini(goodText)});
  assert.equal(e.c.callGemini('test', {key: 'fake', model: 'gemini-3.8-flash'}), goodText);
  assert.equal(e.requests.length, 3); assert.deepEqual(e.sleeps, [2000, 4000]);
  const denied = env({fetch: () => ({code: 401, json: {error: {message: 'key fake-test-key is invalid'}}})});
  assert.throws(() => denied.c.callGemini('test', {key: 'fake-test-key', model: 'gemini-3.8-flash'}), /API 키 숨김/);
  assert.equal(denied.requests.length, 1);
});
test('MAX_TOKENS로 잘린 API 응답을 성공으로 저장하지 않음', () => {
  const e = env({fetch: () => gemini(goodText, {candidates: [{finishReason: 'MAX_TOKENS', content: {parts: [{text: goodText}]}}]})});
  e.student(3); e.c.processRows([3]); assert.equal(e.writes.length, 0);
  assert.equal(e.get(3, 21).value, '이전 세특');
});
test('인증·할당량 오류는 뒤 학생의 반복 호출을 중단하고 남은 행 보존', () => {
  for (const code of [401, 429]) {
    const e = env({fetch: () => ({code, json: {error: {message: 'request denied'}}})});
    e.student(3); e.student(4); e.c.processRows([3, 4]);
    assert.equal(e.requests.length, code === 401 ? 1 : 3);
    assert.equal(e.get(3, 21).value, '이전 세특'); assert.equal(e.get(4, 21).value, '이전 세특');
    assert.deepEqual(JSON.parse(e.properties.PENDING_SETUK_RUN).rows, [3, 4]);
  }
});
test('Gemini 모델 목록은 다음 페이지와 최신 3.8까지 조회', () => {
  const e = env({fetch: (_, __, n) => ({json: n === 1 ? {models: [
    {name: 'models/gemini-3.5-flash', supportedGenerationMethods: ['generateContent']},
    {name: 'models/gemini-3.8-flash-tts', supportedGenerationMethods: ['generateContent']}], nextPageToken: 'p2'}
    : {models: [{name: 'models/gemini-3.8-flash', supportedGenerationMethods: ['generateContent']}]}})});
  assert.deepEqual(literal(e.c.listModels('fake', 'gemini')), ['gemini-3.8-flash', 'gemini-3.5-flash']);
  assert.ok(e.requests[1].url.includes('pageToken=p2'));
});
test('Claude 모델 목록은 페이지와 은퇴 여부 처리', () => {
  const e = env({fetch: (_, __, n) => ({json: n === 1 ? {data: [{id: 'claude-sonnet-4-5', lifecycle: 'retired'}], has_more: true, last_id: 'p1'}
    : {data: [{id: 'claude-sonnet-5-5', lifecycle: 'active'}], has_more: false}})});
  assert.deepEqual(literal(e.c.listModels('fake', 'anthropic')), ['claude-sonnet-5-5']);
  assert.ok(e.requests[1].url.includes('after_id=p1'));
});
test('OpenAI Responses API의 출력·추론 사용량과 토큰 상한', () => {
  const e = env({properties: {PROVIDER: 'openai', OPENAI_API_KEY: 'fake', OPENAI_MODEL: 'gpt-6-luna'}, fetch: (_, opts) => ({json: {
    model: 'gpt-6-sol', status: 'completed', output: [{type: 'reasoning'},
      {type: 'message', content: [{type: 'output_text', text: modelText(opts)}]}],
    usage: {input_tokens: 500, input_tokens_details: {cached_tokens: 50}, output_tokens: 200,
      output_tokens_details: {reasoning_tokens: 30}}}})});
  e.student(3); e.c.processRows([3], e.sheet, 'sol');
  assert.equal(e.requests[0].url, 'https://api.openai.com/v1/responses');
  assert.equal(e.requests[0].payload.max_output_tokens, 3000); assert.equal(e.requests[0].payload.store, false);
  assert.deepEqual(e.requests[0].payload.reasoning, {effort: 'low'});
  assert.equal(e.get(3, 21).value, goodText);
  const stats = JSON.parse(e.properties.LAST_SETUK_USAGE);
  assert.equal(stats.outputTokens, 400); assert.equal(stats.thinkingTokens, 60);
  assert.equal(e.requests[0].payload.model, 'gpt-6-sol');
  assert.equal(e.requests[0].payload.text.format.type, 'json_schema');
  assert.equal(e.requests[0].payload.text.format.strict, true);
});
test('OpenAI 미완료 응답은 저장하지 않음', () => {
  const e = env({fetch: () => ({json: {status: 'incomplete', incomplete_details: {reason: 'max_output_tokens'}}})});
  assert.throws(() => e.c.callOpenAI('test', {model: 'gpt-6-luna', key: 'fake'}), /max_output_tokens/);
});
test('Claude 사고 끄기 지원 메타데이터와 최신 모델 요청', () => {
  const e = env({properties: {PROVIDER: 'anthropic', ANTHROPIC_API_KEY: 'fake', ANTHROPIC_MODEL: 'claude-sonnet-5-5'},
    fetch: (_, opts) => opts.method === 'get' ? {json: {capabilities: {thinking: {types: {disabled: {supported: true}}}}}}
      : {json: {model: 'claude-sonnet-5-5', stop_reason: 'end_turn', content: [{type: 'text', text: goodText}],
        usage: {input_tokens: 300, cache_read_input_tokens: 20, output_tokens: 100}}}});
  e.c.callAnthropic('test', {key: 'fake', model: 'claude-sonnet-5-5'});
  assert.equal(e.requests[1].payload.max_tokens, 3000);
  assert.deepEqual(e.requests[1].payload.thinking, {type: 'disabled'});
  assert.equal(e.requests[1].payload.temperature, undefined);
});
test('항상 사고가 켜진 Claude는 supported 메타데이터에 따라 LOW로 요청', () => {
  const e = env({fetch: (_, opts) => opts.method === 'get' ? {json: {capabilities: {
    thinking: {types: {disabled: {supported: false}, adaptive: {supported: true}}}, effort: {low: {supported: true}}}}}
    : {json: {stop_reason: 'end_turn', content: [{type: 'text', text: goodText}]}}});
  e.c.callAnthropic('test', {key: 'fake', model: 'claude-opus-5-5'});
  assert.deepEqual(e.requests[1].payload.thinking, {type: 'adaptive'});
  assert.deepEqual(e.requests[1].payload.output_config, {effort: 'low'});
});
test('보고되지 않은 사고 토큰은 0으로 확정하지 않고 별도 표시', () => {
  const e = env({fetch: (_, opts) => gemini(modelText(opts), {usageMetadata: {promptTokenCount: 100, candidatesTokenCount: 80}})});
  e.student(3); e.c.processRows([3]);
  assert.equal(JSON.parse(e.properties.LAST_SETUK_USAGE).unknownThinkingResponses, 2);
  e.c.showLastUsage();
  assert.ok(e.alerts.some(args => args.join(' ').includes('세부 수치를 보고하지 않은 응답: 2회')));
});
test('설정창 스크립트 문법과 상태 JSON 안전성', () => {
  const e = env({properties: {GEMINI_MODEL: '</script><script>alert(1)</script>'}});
  e.c.showSettings(); const html = e.getHtml();
  const script = html.match(/<script>([\s\S]*?)<\/script>/)[1]; new vm.Script(script);
  assert.ok(script.includes('\\u003c/script>')); assert.ok(!script.includes('fake-test-key'));
});
test('설정 저장은 기존 키 유지, 바이트·내용 열 검증, 리셋 후 기본 제공사 복구 안 함', () => {
  const e = env(); e.c.saveSettings({provider: 'gemini', model: 'gemini-3.8-flash', apiKey: '', krByte: 3, contentCols: ''});
  assert.equal(e.properties.GEMINI_API_KEY, 'fake-test-key');
  assert.throws(() => e.c.saveSettings({provider: 'gemini', model: 'gemini-3.8-flash', krByte: 0}), /바이트/);
  assert.throws(() => e.c.parseContentColumns_('U,W,X,Y,Z'), /결과 열/);
  assert.throws(() => e.c.parseContentColumns_('W,X,Y,Z,AA'), /결과 열/);
  e.c.resetApiSettings(); assert.equal(e.c.getProvider(), ''); assert.equal(e.properties.KOREAN_BYTE, '3');
});
test('범위는 전체 일치와 유효 행만 허용', () => {
  const {c} = env();
  assert.deepEqual(literal(c.parseRowsFromInput('U3:U5')), [3, 4, 5]);
  assert.deepEqual(literal(c.parseRowsFromInput('3')), [3]);
  assert.deepEqual(literal(c.parseRowsFromInput('0:3')), []);
  assert.deepEqual(literal(c.parseRowsFromInput('noise U3:U5 extra')), []);
  assert.deepEqual(literal(c.parseRowsFromInput('1:999999999')), []);
});
function openaiResponse(opts) {
  return {json: {model: 'gpt-6-sol', status: 'completed',
    output: [{type: 'message', content: [{type: 'output_text', text: modelText(opts)}]}],
    usage: {input_tokens: 500, output_tokens: 100, output_tokens_details: {reasoning_tokens: 10}}}};
}
test('기본 메뉴는 저장된 Claude·과거 Gemini 모델과 무관하게 Gemini 3.8 사용', () => {
  const e = env({properties: {PROVIDER: 'anthropic', GEMINI_MODEL: 'gemini-3.5-flash'}});
  e.student(3); e.c.runOnSelection();
  assert.equal(e.requests.length, 2);
  assert.ok(e.requests.every(r => r.url.includes('/gemini-3.8-flash:generateContent')));
  assert.equal(e.properties.PROVIDER, 'anthropic');
  assert.equal(e.properties.GEMINI_MODEL, 'gemini-3.5-flash');
});
test('Sol은 비연속 선택 행만 재작성하며 이전 결과·새 결과를 백업', () => {
  const e = env({properties: {OPENAI_API_KEY: 'fake-sol', OPENAI_MODEL: 'gpt-6-luna'},
    fetch: (_, opts) => openaiResponse(opts)});
  for (const row of [3, 4, 5, 6]) e.student(row);
  e.select([4, 6, 4]); e.c.runSelectedWithSol();
  assert.equal(e.requests.length, 4); assert.ok(e.requests.every(r => r.payload.model === 'gpt-6-sol'));
  assert.equal(e.get(3, 21).value, '이전 세특'); assert.equal(e.get(5, 21).value, '이전 세특');
  assert.equal(e.get(4, 21).value, goodText); assert.equal(e.get(6, 21).value, goodText);
  assert.equal(e.history.length, 3);
  assert.deepEqual(e.history.slice(1).map(r => r[3]), [4, 6]);
  assert.equal(e.history[1][5], '이전 세특'); assert.equal(e.history[1][7], goodText);
  assert.equal(e.properties.PROVIDER, 'gemini'); assert.equal(e.properties.OPENAI_MODEL, 'gpt-6-luna');
  // AI가 평가 불가능한 제출물로 판정한 참가 결과도 재작성 백업에 포함.
  e.student(7, {O: 'hello', P: 1});
  const participation = vm.runInContext('CONFIG.PARTICIPATION_TEXT', e.c);
  e.c.generateSetuk = () => participation; e.c.processRows([7], e.sheet, 'sol');
  assert.equal(e.history[3][7], participation);
});
test('Sol 재작성 후 기본 메뉴를 누르면 다시 Gemini 3.8 사용', () => {
  const e = env({properties: {PROVIDER: 'openai', OPENAI_API_KEY: 'fake-sol'},
    fetch: (url, opts) => url.includes('openai') ? openaiResponse(opts) : gemini(modelText(opts))});
  e.student(3); e.student(4); e.select([3]); e.c.runSelectedWithSol();
  e.select([4]); e.c.runOnSelection();
  assert.ok(e.requests.slice(2).every(r => r.url.includes('gemini-3.8-flash')));
});
test('Sol 작업을 중단·재개해도 다른 모델로 바뀌지 않음', () => {
  const e = env({properties: {OPENAI_API_KEY: 'fake-sol'}, fetch: (_, opts) => openaiResponse(opts)});
  e.student(3); e.student(4);
  e.c.generateSetuk = () => {e.advance(241000); return goodText;};
  e.c.processRows([3, 4], e.sheet, 'sol');
  assert.deepEqual(JSON.parse(e.properties.PENDING_SETUK_RUN), {sheetId: 9, rows: [4], profile: 'sol'});
  e.properties.PROVIDER = 'gemini';
  // 새 실행의 컨텍스트를 확인하는 생성 함수를 사용; 실제 API는 위 메뉴 테스트에서 검증.
  e.c.generateSetuk = () => {
    assert.equal(vm.runInContext('RUN_CONTEXT_.model', e.c), 'gpt-6-sol'); return goodText;
  };
  e.c.resumePendingRows(); assert.equal(e.get(4, 21).value, goodText);
  assert.equal(e.properties.PENDING_SETUK_RUN, undefined);
});
test('OpenAI 키가 없으면 Gemini로 몰래 대체하지 않고 기존 결과 보존', () => {
  const e = env(); e.student(3); e.c.processRows([3], e.sheet, 'sol');
  assert.equal(e.requests.length, 0); assert.equal(e.writes.length, 0);
  assert.equal(e.get(3, 21).value, '이전 세특'); assert.equal(e.history.length, 0);
  assert.ok(e.alerts.some(a => a.join(' ').includes('GPT-6 Sol용 API 키')));
});
test('Gemini와 Sol의 작성 프롬프트·검증 프롬프트·문체 규칙은 동일', () => {
  const g = env(), s = env({properties: {OPENAI_API_KEY: 'fake-sol'}, fetch: (_, opts) => openaiResponse(opts)});
  g.student(3); s.student(3); g.c.processRows([3]); s.c.processRows([3], s.sheet, 'sol');
  for (let i = 0; i < 2; i++) {
    assert.equal(g.requests[i].payload.contents[0].parts[0].text, s.requests[i].payload.input);
    assert.equal(g.requests[i].payload.systemInstruction.parts[0].text, s.requests[i].payload.instructions);
    assert.deepEqual(g.requests[i].payload.generationConfig.responseJsonSchema, s.requests[i].payload.text.format.schema);
  }
  assert.equal(g.get(3, 21).value, s.get(3, 21).value);
  assert.ok(!source.includes('Math.random'));
});
test('원문에 없는 인용·미입력 점수·한 항목의 여러 문장을 거부', () => {
  const {c} = env(); const value = JSON.parse(draft());
  value.topic_evidence = 'Citizens use statistical software.';
  assert.throws(() => c.prepareDraft_(JSON.stringify(value), datum), /인용이 원문에 없음/);
  value.topic_evidence = 'air quality'; value.sentences[0].quotes = ['an invented quotation'];
  assert.throws(() => c.prepareDraft_(JSON.stringify(value), datum), /인용이 원문에 없음/);
  value.sentences[0].quotes = ['air quality']; value.sentences[0].score_fields = ['C1'];
  assert.throws(() => c.prepareDraft_(JSON.stringify(value), datum), /미입력 점수/);
  value.sentences[0].score_fields = []; value.sentences[0].text += ' 결과를 발표함.';
  assert.throws(() => c.prepareDraft_(JSON.stringify(value), datum), /완결 문장 하나/);
});
test('실제 원문 인용을 붙였어도 의미 검증에서 근거 없으면 보정', () => {
  const e = env(); e.student(3); let drafts = 0;
  e.c.callLLM = (prompt, schema, name) => {
    if (name === 'setuk_audit') return audit(prompt, drafts > 1);
    drafts++;
    return drafts === 1 ? draft(first + ' 통계 분석을 완료하고 오염 감소 성과를 입증함.') : draft();
  };
  e.c.processRows([3]); assert.equal(e.get(3, 21).value, goodText);
  const stats = JSON.parse(e.properties.LAST_SETUK_USAGE);
  assert.equal(stats.groundingChecks, 2); assert.equal(stats.groundingRejected, 1); assert.equal(stats.repaired, 1);
});
test('근거 없는 초안이 보정 후에도 남으면 U·V를 쓰지 않음', () => {
  const e = env(); e.student(3);
  e.c.callLLM = (prompt, schema, name) => name === 'setuk_audit' ? audit(prompt, false)
    : draft(first + ' 공동 연구를 수행하고 성과를 발표함.');
  e.c.processRows([3]); assert.equal(e.writes.length, 0);
  assert.equal(e.get(3, 21).value, '이전 세특'); assert.equal(e.get(3, 22).value, 99);
  assert.deepEqual(JSON.parse(e.properties.PENDING_SETUK_RUN).rows, [3]);
  assert.ok(e.alerts.some(a => a.join(' ').includes('검증 실패')));
});
test('검증 응답의 빠진 문장·중복 번호·문자열 판정은 저장 거부', () => {
  const invalid = [{checks: [{index: 0, supported: true, reason: ''}]},
    {checks: [{index: 0, supported: true, reason: ''}, {index: 0, supported: true, reason: ''}]},
    {checks: [{index: 0, supported: 'true', reason: ''}, {index: 1, supported: true, reason: ''}]}];
  for (const value of invalid) {
    const e = env(); e.student(3);
    e.c.callLLM = (_, __, name) => name === 'setuk_audit' ? JSON.stringify(value) : draft();
    e.c.processRows([3]); assert.equal(e.writes.length, 0); assert.equal(e.get(3, 21).value, '이전 세특');
  }
});
test('주제만 확인되는 글은 분량을 채우지 않고 첫 문장만 저장 가능', () => {
  const e = env(); e.student(3, {O: 'My research topic is air quality.', P: 7, Q: '', R: '', S: 1});
  e.c.callLLM = (prompt, _, name) => name === 'setuk_audit' ? audit(prompt) : draft(first, {sentences: []});
  e.c.processRows([3]); assert.equal(e.get(3, 21).value, first);
  assert.equal(e.get(3, 22).value, e.c.byteLength(first, 3));
});
test('원문이 충분한데 참가만 기록하려는 초안도 검증 후 보정', () => {
  const {c} = env(); let count = 0;
  c.callLLM = (prompt, _, name) => {
    count++;
    if (name === 'setuk_audit') return audit(prompt, count !== 2);
    return count === 1 ? JSON.stringify({participation_only: true, topic: '', topic_evidence: '', sentences: []}) : draft();
  };
  assert.equal(c.generateSetuk(datum), goodText); assert.equal(count, 4);
});
test('Sol 백업이 실패하면 검증된 새 결과도 기존 결과를 덮어쓰지 않음', () => {
  const e = env({properties: {OPENAI_API_KEY: 'fake-sol'}, backupFails: true, fetch: (_, opts) => openaiResponse(opts)});
  e.student(3); e.c.processRows([3], e.sheet, 'sol');
  assert.equal(e.writes.length, 0); assert.equal(e.get(3, 21).value, '이전 세특');
  assert.deepEqual(JSON.parse(e.properties.PENDING_SETUK_RUN).rows, [3]);
});
test('Sol 메뉴에서도 부정행위·미제출은 백업·API 설정 없이 강제 비움', () => {
  const e = env({properties: {GEMINI_API_KEY: ''}, backupFails: true});
  e.student(3, {T: '부정행위'}); e.student(4, {T: '미제출'}); e.student(5, {T: '참가함'});
  e.c.processRows([3, 4, 5], e.sheet, 'sol');
  assert.equal(e.get(3, 21).value, ''); assert.equal(e.get(4, 21).value, '');
  assert.equal(e.get(3, 22).value, 0); assert.equal(e.requests.length, 0); assert.equal(e.history.length, 0);
  assert.match(e.get(5, 21).value, /영작 수행평가에 참가함\.$/);
});
test('내용보다 언어를 먼저 쓰거나 과장된 칭찬을 붙이면 거부', () => {
  const {c} = env(); const value = JSON.parse(draft());
  value.sentences[0].kind = 'language';
  value.sentences.push({...value.sentences[0], kind: 'content'});
  assert.throws(() => c.prepareDraft_(JSON.stringify(value), datum), /공통 전개 순서/);
  assert.ok(c.validateSetuk_(first + ' 독보적인 연구 역량을 발휘함.', datum, true).length);
});

test('최종 U 한 번만 검사하고 L·작문·I 검출 위치와 사유 표시, API는 기존 2회', () => {
  const writingResult = first + ' 다음 검색으로 자료를 찾는 방법을 설명함.';
  const attitudeText = '토익과 TOEIC을 활용한 어휘 학습을 제안함.';
  const speakingText = '줌 회의를 활용해 발표함.';
  const teacherM = '기존 수기 문구.';
  const e = env({fetch: (_, opts) => {
    const payload = JSON.parse(opts.payload);
    const prompt = payload.contents[0].parts[0].text;
    return gemini(payload.generationConfig.responseJsonSchema.properties.checks ? audit(prompt) : draft(writingResult));
  }});
  e.student(3, {L: attitudeText, I: speakingText, M: teacherM, O: original + ' Unused token Google.'});
  const seen = [], check = e.c.checkSetcLocalRules;
  e.c.checkSetcLocalRules = value => {seen.push(value); return check(value);};
  e.c.runOnSelection();
  const u = e.get(3, 21), final = [attitudeText, writingResult, speakingText].join(' ');
  assert.deepEqual(seen, [final]);
  assert.equal(u.value, final);
  assert.equal(e.get(3, 22).value, e.c.byteLength(final, 3));
  assert.equal(e.get(3, 13).value, teacherM);
  assert.equal(e.requests.length, 2);
  assert.equal(JSON.parse(e.properties.LAST_SETUK_USAGE).localFlagged, 1);
  const w = e.get(3, 23).value;
  assert.match(w, /다음.*사기업 명칭/);
  assert.match(w, /토익 \/ TOEIC.*공인어학시험/);
  assert.match(w, /TOEIC.*영어\/외국어 표기/);
  assert.match(w, /줌.*사기업 명칭/);
  assert.ok(!w.includes('Google'));
  const red = ['다음', '토익', 'TOEIC', '줌'].flatMap(word => Array.from({length: word.length}, (_, i) => final.indexOf(word) + i));
  for (let i = 0; i < final.length; i++) assert.equal(u.rich.styleAt(i).fields.color, red.includes(i) ? '#ff0000' : undefined);
});
test('겹친 범위, UTF-16, 기존 색·강조·링크와 해소된 검출 표시 처리', () => {
  const e = env(), value = '대기질😊 토익과 TOEIC을 설명함.';
  const a = value.indexOf('TOEIC'), emoji = value.indexOf('😊');
  const u = e.sheet.getRange(3, 21);
  u.setRichTextValue(richBuilder().setText(value)
    .setTextStyle(0, 3, textStyle({color: '#0000ff', italic: true}))
    .setTextStyle(a, a + 5, textStyle({color: 'theme:ACCENT1', bold: true}))
    .setTextStyle(value.length - 1, value.length, textStyle({color: '#ff0000'}))
    .setLinkUrl(a, a + 5, 'https://example.test').build());
  e.set(3, 22, e.c.byteLength(value, 3));
  e.c.reviewFinalU_(e.sheet, 3);
  let rich = e.get(3, 21).rich;
  assert.equal(rich.styleAt(emoji).fields.color, '#ff0000');
  assert.equal(rich.styleAt(emoji + 1).fields.color, '#ff0000');
  assert.deepEqual(rich.styleAt(a).fields, {color: '#ff0000', bold: true});
  assert.equal(rich.linkAt(a), 'https://example.test');
  assert.deepEqual(rich.styleAt(0).fields, {color: '#0000ff', italic: true});
  e.c.checkSetcLocalRules = () => [];
  e.c.reviewFinalU_(e.sheet, 3);
  rich = e.get(3, 21).rich;
  assert.equal(rich.getText(), value);
  assert.deepEqual(rich.styleAt(a).fields, {color: 'theme:ACCENT1', bold: true});
  assert.equal(rich.linkAt(a), 'https://example.test');
  assert.equal(rich.styleAt(emoji).fields.color, undefined);
  assert.equal(rich.styleAt(value.length - 1).fields.color, '#ff0000');
  assert.equal(e.get(3, 22).value, e.c.byteLength(value, 3));
  assert.equal(e.get(3, 23).value, '');
  assert.equal(e.get(3, 23).note, '');
  assert.equal(e.requests.length, 0);
});
test('미제출 빈 U는 검사기가 쓴 W만 비우고 외부 W는 보존', () => {
  const e = env(); e.student(3, {T: '미제출', U: '토익 준비를 설명함.'});
  e.student(4, {T: '부정행위', W: '교사 확인'});
  e.c.reviewFinalU_(e.sheet, 3);
  assert.match(e.get(3, 23).value, /토익/);
  e.c.processRows([3, 4]);
  assert.equal(e.get(3, 21).value, '');
  assert.equal(e.get(3, 22).value, 0);
  assert.equal(e.get(3, 23).value, '');
  assert.equal(e.get(3, 23).note, '');
  assert.equal(e.get(4, 23).value, '교사 확인');
  assert.equal(JSON.parse(e.properties.LAST_SETUK_USAGE).localConflicts, 1);
  assert.equal(e.requests.length, 0);
});
test('W 기존 값·빈 결과 수식·메모·수기 덮어쓰기는 검증기가 건드리지 않음', () => {
  const e = env();
  for (const row of [3, 4, 5, 6]) e.student(row, {U: '토익을 언급함.'});
  e.set(3, 23, 0);
  e.set(4, 23, '', '=IF(TRUE,"","값")');
  e.note(5, 23, '교사 메모');
  e.c.reviewFinalU_(e.sheet, 6);
  e.set(6, 23, '교사가 수정한 사유');
  for (const row of [3, 4, 5, 6]) e.c.reviewFinalU_(e.sheet, row);
  assert.equal(e.get(3, 23).value, 0);
  assert.equal(e.get(4, 23).formula, '=IF(TRUE,"","값")');
  assert.equal(e.get(5, 23).note, '교사 메모');
  assert.equal(e.get(6, 23).value, '교사가 수정한 사유');
  for (const row of [3, 4, 5]) assert.equal(e.get(row, 21).rich, undefined);
});
test('U 부분 서식 오류는 W에 남기고 완료된 U·V나 API 흐름을 되돌리지 않음', () => {
  const e = env({richFailure: true});
  e.student(3, {I: '토익을 언급함.'});
  e.c.processRows([3]);
  const final = goodText + ' 토익을 언급함.';
  assert.equal(e.get(3, 21).value, final);
  assert.equal(e.get(3, 22).value, e.c.byteLength(final, 3));
  assert.match(e.get(3, 23).value, /^검증 실패/);
  assert.equal(e.requests.length, 2);
  assert.equal(e.properties.PENDING_SETUK_RUN, undefined);
  const stats = JSON.parse(e.properties.LAST_SETUK_USAGE);
  assert.equal(stats.localFailed, 1);
  assert.equal(stats.failed, 0);
  assert.equal(stats.done, 1);
});
test('W 열 자체가 없는 경우 생성만 저장하고 검사 충돌을 보고', () => {
  const e = env({maxColumns: 22});
  e.student(3, {I: '토익을 언급함.'});
  e.c.processRows([3]);
  assert.equal(e.get(3, 21).value, goodText + ' 토익을 언급함.');
  assert.equal(JSON.parse(e.properties.LAST_SETUK_USAGE).localConflicts, 1);
  assert.equal(e.requests.length, 2);
});
test('생성 실패 시 기존 W와 U 표시를 보존', () => {
  const e = env({fetch: () => gemini('')}); e.student(3, {U: '토익을 언급함.'});
  e.c.reviewFinalU_(e.sheet, 3);
  const u = e.get(3, 21), w = e.get(3, 23);
  e.c.processRows([3]);
  assert.equal(e.get(3, 21), u);
  assert.equal(e.get(3, 23), w);
  assert.equal(e.get(3, 22).value, 99);
});
test('머리글·다른 탭·다른 탭의 재개 요청은 쓰기와 API 호출 차단', () => {
  const e = env({sheetName: '2학년 2학기 영어II 수행점수 전체(함수버전)'});
  e.student(3); e.select([3]); e.c.runOnSelection();
  e.properties.PENDING_SETUK_RUN = JSON.stringify({sheetId: 9, rows: [3], profile: 'sol'});
  e.c.resumePendingRows();
  assert.equal(e.writes.length, 0);
  assert.equal(e.requests.length, 0);
  const h = env(); h.student(2, {T: '미제출'}); h.student(3);
  h.c.processRows([1, 2, 3]);
  assert.equal(h.get(2, 21).value, '이전 세특');
  assert.equal(h.get(3, 21).value, goodText);
});
test('실제 이상 명단 확인 탭의 한쪽 누락·번호 중복을 건너뛰고 점수 빈칸만 있는 정상 행은 처리', () => {
  const entries = [['세특 작업에만 있음', '세특 작업', 3, 2, 1, 1],
    ['번호 중복', '함수버전', 10, 2, 1, 2], ['번호 누락', '세특 작업', 5, 2, 1, '']];
  const e = env({roster: entries});
  for (const row of [3, 4, 5, 6]) e.student(row, row === 5 ? {C: '', T: '미제출'} : {Q: '', R: ''});
  e.student(7, {A: '', B: '', C: '', D: ''});
  e.c.processRows([3, 4, 5, 6, 7, 8]);
  for (const row of [3, 4, 5, 7]) assert.equal(e.get(row, 21).value, '이전 세특');
  assert.equal(e.get(6, 21).value, goodText);
  assert.equal(e.requests.length, 2);
  assert.equal(JSON.parse(e.properties.LAST_SETUK_USAGE).rosterSkipped, 4);
  entries.shift();
  e.c.processRows([3]);
  assert.equal(e.get(3, 21).value, goodText);
});

test('이상 명단 확인 탭 누락·수식 오류 시 생성과 기존 결과 변경을 차단', () => {
  for (const options of [{missingRoster: true}, {roster: [['#REF!']]}]) {
    const e = env(options); e.student(3);
    assert.throws(() => e.c.processRows([3]), /이상 명단 확인/);
    assert.equal(e.requests.length, 0);
    assert.equal(e.writes.length, 0);
    assert.equal(e.get(3, 21).value, '이전 세특');
    assert.equal(e.released(), 1);
  }
});

// 실제 백업 T3의 기준 수식. 점수·기입 정책을 바꾸지 않고 행 참조만 이동해야 한다.
const levelTemplate = '=IF(COUNTA($A3:$D3)<4,"",IF(AND(COUNTIFS(\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$A$3:$A,$A3,\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$B$3:$B,$B3,\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$C$3:$C,$C3,\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$D$3:$D,$D3)=1,COUNTIFS(\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$A$3:$A,$A3,\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$B$3:$B,$B3,\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$C$3:$C,$C3,\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$D$3:$D,$D3,\'2학년 2학기 영어II 수행점수 전체(함수버전)\'!$U$3:$U,"미응시")=1),"미제출",""))';
const levelBackup = () => [[workTab, 'T3', '반복 수식', levelTemplate, 'T3:T988', '']];

test('T 복원은 신규 수동 값·기존 수식·메모를 보존하고 학생이 있는 빈 셀에만 적용', () => {
  const e = env({backupRows: levelBackup()});
  assert.equal(e.c.levelAutoFormula_(3), levelTemplate);
  for (const [row, value] of [[3, '참가함'], [10, '미제출'], [20, '부정행위'],
    [45, 0], [151, false], [192, ' '], [299, '추후 신규 수동 입력']]) {
    e.student(row, {T: value});
  }
  e.student(4); e.student(5); e.student(6);
  e.set(5, 20, '', '=IF(TRUE,"","")');
  e.note(6, 20, '교사가 비워 둔 칸');
  e.student(7, {D: ''});
  const before = new Map([...e.grid].map(([key, value]) => [key, {...value}]));
  assert.equal(e.c.restoreMissingLevelFormulas(), 1);
  assert.equal(e.get(4, 20).formula, levelTemplate.replace(/\$([A-D])3\b/g, (_, col) => '$' + col + '4'));
  for (const [key, value] of before) if (key !== '4:20') assert.deepEqual(e.grid.get(key), value, key);
  assert.equal(e.writes.length, 1);
  assert.equal(e.writes[0].col, 20);
  assert.equal(e.requests.length, 0);
  assert.equal(e.released(), 1);
});

test('T 복원 직전 추가한 수동 값도 덮어쓰지 않음', () => {
  const e = env({backupRows: levelBackup()}); e.student(3);
  const getRange = e.sheet.getRange;
  e.sheet.getRange = function(row, col, ...rest) {
    if (row === 3 && col === 20 && !rest.length) e.set(3, 20, '참가함');
    return getRange(row, col, ...rest);
  };
  assert.equal(e.c.restoreMissingLevelFormulas(), 0);
  assert.equal(e.get(3, 20).value, '참가함');
  assert.equal(e.writes.length, 0);
  assert.equal(e.requests.length, 0);
});

test('백업 누락·중복·변경 시 T 복원을 중단하고 입력과 결과 보존', () => {
  for (const entries of [[], [...levelBackup(), ...levelBackup()],
    [[workTab, 'T3', '반복 수식', '=1', 'T3:T988', '']]]) {
    const e = env({backupRows: entries}); e.student(3);
    assert.throws(() => e.c.restoreMissingLevelFormulas(), /기준 수식/);
    assert.equal(e.writes.length, 0);
    assert.equal(e.get(3, 21).value, '이전 세특');
    assert.equal(e.requests.length, 0);
    assert.equal(e.released(), 1);
  }
});

const speaking = '말하기 수행평가에서 우수한 발음의 정확성과 유창성을 보임.';
const attitude = '매우  충실한 학습태도를 지님.';
const shortSpeaking = '말하기에서 발음이 정확하고 유창함.';
function longDraftBase(c) {
  let body = first + ' 시민의 관측 자료를 ';
  while (c.byteLength(body + '비교함.', 3) < 1330) body += '가';
  return body + '비교함.';
}
test('150단어 이상에서 새로 확인된 근거가 들어갈 때만 I 축약, L과 수기 M 보존', () => {
  const extra = ' 지역별 차이를 비교하는 계획을 구체화함.';
  for (const {words, novel, supported, kind, manual, short, useCompact} of [
    {words: 149}, {words: 150, novel: true, supported: true, useCompact: true},
    {words: 150, novel: false, supported: true}, {words: 150, novel: true, supported: false},
    {words: 150, novel: true, supported: true, kind: 'overall'},
    {words: 150, novel: true, supported: true, manual: true}, {words: 150, short: true},
    {words: '', novel: true, supported: true, useCompact: true}
  ]) {
    const e = env(); const calls = [];
    const m = '교사가 기존 M에 남긴 별도 문구.';
    const i = manual ? speaking + ' 말하기 중 피드백을 반영함.' : speaking;
    const base = short ? goodText : longDraftBase(e.c);
    const originalWriting = original + ' We compare regional differences.' + (words === '' ? ' reading'.repeat(150) : '');
    e.student(3, {I: i, L: attitude, M: m, P: words, O: originalWriting});
    e.c.callLLM = (prompt, schema, name) => {
      calls.push(name);
      if (name === 'setuk_draft') {
        const result = JSON.parse(draft(short ? base : base + extra));
        if (!short) {
          result.sentences[1].kind = kind || 'content';
          result.sentences[1].quotes = ['compare regional differences'];
        }
        return JSON.stringify(result);
      }
      const claims = JSON.parse(prompt.match(/검사 문장, JSON 배열: (.+)/)[1]);
      const compare = (words >= 150 || words === '') && !kind && !manual && !short;
      assert.equal(!!schema.properties.checks.items.properties.new_evidence, compare);
      assert.equal(claims.length, compare ? 3 : 2);
      return JSON.stringify({checks: claims.map(item => ({
        index: item.index, supported: item.index === 2 ? supported : true,
        reason: item.index === 2 && !supported ? '근거 불일치' : '',
        ...(compare ? {new_evidence: item.index === 2 && novel} : {})
      }))});
    };
    e.c.processRows([3]);
    const expected = attitude + ' ' + base + (useCompact ? extra + ' ' + shortSpeaking : ' ' + i);
    assert.equal(e.get(3, 21).value, expected);
    assert.equal(e.get(3, 13).value, m);
    assert.equal(e.get(3, 12).value, attitude);
    assert.equal(e.get(3, 9).value, i);
    assert.equal(e.get(3, 22).value, e.c.byteLength(expected, 3));
    assert.ok(e.get(3, 22).value <= 1500);
    assert.deepEqual(calls, ['setuk_draft', 'setuk_audit']);
    assert.equal(JSON.parse(e.properties.LAST_SETUK_USAGE).compressedSpeaking, useCompact ? 1 : 0);
  }
});
test('말하기 축약은 확인된 발음의 정확성과 유창성만 보존', () => {
  const {c} = env();
  assert.equal(c.compactSpeaking_(speaking, 3), shortSpeaking);
  assert.equal(c.compactSpeaking_('말하기 수행평가에서 우수한 발음의 정확성을 보임.', 3), '말하기에서 발음이 정확함.');
  assert.equal(c.compactSpeaking_('말하기 수행평가에서 우수한 발음의 유창성을 보임.', 3), '말하기에서 발음이 유창함.');
  assert.equal(c.compactSpeaking_(speaking + ' 교사 관찰을 덧붙임.', 3), '');
});
test('I 또는 L이 비었으면 있는 문구만 연결하고 M에만 있는 문구는 가져오지 않음', () => {
  const e = env(), m = 'M에만 있는 수기 문구.';
  e.student(3, {L: attitude, I: ' ', M: m});
  e.student(4, {L: '', I: speaking, M: m});
  e.student(5, {M: m});
  e.c.processRows([3, 4, 5]);
  assert.equal(e.get(3, 21).value, attitude + ' ' + goodText);
  assert.equal(e.get(4, 21).value, goodText + ' ' + speaking);
  assert.equal(e.get(5, 21).value, goodText);
  for (const row of [3, 4, 5]) assert.equal(e.get(row, 13).value, m);
});

console.log('\n' + passed + ' regression checks passed. No external API requests made.');
