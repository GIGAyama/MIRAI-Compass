/**
 * 「AI一括コメント」に、子どもの「ふりかえり」が届くことのテスト。
 *
 * 2027-01-01 まで、ふりかえりの文はどこにも渡っていなかった。紙面には書く欄があり、
 * 保存先の列も、AI へ送る文面も、プライバシーの説明もあったのに、提出のときに
 * 送る項目からだけ抜けていた。だから AI が見ていたのは ◎◯△ だけで、しかも
 * エラーが出ないので、だれも気づけなかった。
 *
 * ここでは code.gs をまるごと動かして、提出 → 保存 → AI へ送る文 → 先生の画面 を通しで見る。
 */
import { test } from 'node:test';
import assert from 'node:assert/strict';
import vm from 'node:vm';
import { readFileSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const SERVER = readFileSync(join(ROOT, 'code.gs'), 'utf8');
const SCREEN = readFileSync(join(ROOT, 'js_worksheet.html'), 'utf8');

const TEACHER = 'teacher@school.example';
const AOI = 'aoi@school.example';
const BANRI = 'banri@school.example';

/** セルに入れる。本物と同じく、先頭の ' は「文字として入れる」印、= は計算式として読む。 */
const toCell = (v) => {
  if (typeof v !== 'string') return v ?? '';
  if (v.startsWith("'")) return v.slice(1);
  return v.startsWith('=') ? '#ERROR!' : v;
};

class FakeSheet {
  constructor(header) { this.rows = [header.slice()]; }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return this.rows[0].length; }
  getMaxColumns() { return this.rows[0].length; }
  appendRow(values) { this.rows.push(values.map(toCell)); return this; }
  getDataRange() { return this.getRange(1, 1, this.rows.length, this.rows[0].length); }
  getRange(row, col, numRows = 1, numCols = 1) {
    const sheet = this;
    if (row === 'A:A') {
      return {
        createTextFinder: (text) => ({
          matchEntireCell() { return this; },
          findNext() {
            const at = sheet.rows.findIndex((r) => String(r[0]) === text);
            return at < 0 ? null : { getRow: () => at + 1 };
          },
        }),
      };
    }
    const cells = (fn) => Array.from({ length: numRows }, (_, r) => Array.from({ length: numCols }, (_, c) => fn(row - 1 + r, col - 1 + c)));
    return {
      getValues: () => cells((r, c) => (sheet.rows[r] || [])[c] ?? ''),
      getValue: () => (sheet.rows[row - 1] || [])[col - 1] ?? '',
      setValues(values) { cells((r, c) => { sheet.rows[r][c] = toCell(values[r - row + 1][c - col + 1]); }); return this; },
      setValue(v) { sheet.rows[row - 1][col - 1] = toCell(v); return this; },
    };
  }
}

/** code.gs を、Google の代役といっしょに動かす。 */
function startServer({ roster, reply }) {
  const props = { GEMINI_API_KEY: 'dummy', TEACHER_EMAILS: JSON.stringify([TEACHER]) };
  const asked = [];
  let uuid = 0;
  const server = vm.createContext({
    console,
    Logger: { log() {} },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => props[k] ?? null, setProperty: (k, v) => { props[k] = v; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    Utilities: { getUuid: () => `id-${++uuid}`, formatDate: () => '' },
    Session: { getActiveUser: () => ({ getEmail: () => server.me }), getEffectiveUser: () => ({ getEmail: () => TEACHER }) },
    GigaGemini: { call: (request) => { asked.push(request.prompt); return reply; } },
  });
  vm.runInContext(SERVER, server, { filename: 'code.gs' });
  const schema = vm.runInContext('DB_SCHEMA', server);
  const sheets = Object.fromEntries(Object.values(schema).map((t) => [t.name, new FakeSheet([...t.headers])]));
  roster.forEach((name, i) => sheets.StudentRoster.appendRow([`r${i}`, '1組', i + 1, name, true, '', '']));
  sheets.Worksheets.appendRow(['task-1', '電流のはたらき', 'モーターを回そう']);
  server.getSpreadsheet = () => ({ getSheetByName: (name) => sheets[name] || null });
  return {
    asked,
    sheets,
    as(email, fn, ...args) { server.me = email; return server[fn](...args); },
  };
}

const answer = (over) => ({
  taskId: 'task-1', studentName: '山田 あおい', canvasImage: '', canvasJson: '{}', textContent: '[わかった: ◎] ',
  answersJson: '["ここは問題の答え"]', reflectionText: '', status: 'submitted', isPublic: true, ...over,
});

test('書いた「ふりかえり」が、記録に残り、AI に届き、先生の画面にも出る', () => {
  const server = startServer({
    roster: ['山田 あおい', '鈴木 ばんり'],
    reply: '```json\n[{"index":1,"comment":"児童Aさん、児童Bさんとたしかめられたね。"},{"index":2,"comment":"児童Bさん、よく書けたね。"}]\n```',
  });
  // はじめは書かずに出し、あとから書いて出し直した子（上書き）と、1 回で出した子（新しい行）
  server.as(AOI, 'saveStudentResponse', answer({}));
  server.as(AOI, 'saveStudentResponse', answer({ reflectionText: '電池を二つにしたら速く回った。\nばんりさんと たしかめた。' }));
  server.as(BANRI, 'saveStudentResponse', answer({ studentName: '鈴木 ばんり', reflectionText: '=むずかしかった' }));

  const saved = server.sheets.Responses;
  const column = saved.rows[0].indexOf('reflectionText');
  assert.equal(saved.rows.length, 3, '同じ子の出し直しは、行を増やさない');
  assert.equal(saved.rows[1][column], '電池を二つにしたら速く回った。\nばんりさんと たしかめた。');
  assert.equal(saved.rows[2][column], '=むずかしかった', '「=」で始まる文も、計算式にならず、そのまま残る');

  const { comments } = server.as(TEACHER, 'generateBatchComments', 'task-1');
  const prompt = server.asked[0];
  assert.ok(prompt.includes('1. 児童A | 自己評価: [わかった: ◎]  | ふりかえり: 電池を二つにしたら速く回った。 児童Bさんと たしかめた。\n'),
    'AI へ送る文に、ふりかえりが入っている');
  assert.ok(!/山田|あおい|鈴木|ばんり/.test(prompt), '名前は送らない（友だちを下の名前で呼んだところも）');
  assert.ok(!prompt.includes('ここは問題の答え'), '問題の答えは送らない');
  assert.equal(comments[0].reflection, '電池を二つにしたら速く回った。\nばんりさんと たしかめた。', '先生には、本人が書いたとおりに見せる');
  assert.equal(comments[0].aiComment, '山田 あおいさん、鈴木 ばんりさんとたしかめられたね。', '案の中の仮名は、名前にもどす');
});

test('AI の返答が読めないときは、空の欄を並べずに、わけを知らせる', () => {
  for (const reply of ['すみません、作れません。', '[{"index":1,"comment":"とちゅうで', '[]']) {
    const server = startServer({ roster: ['山田 あおい'], reply });
    server.as(AOI, 'saveStudentResponse', answer({}));
    assert.throws(() => server.as(TEACHER, 'generateBatchComments', 'task-1'), /読み取れませんでした/, reply);
  }
});

test('友だちの名前は、名字だけ・下の名前だけで書かれていても送らない', () => {
  const server = startServer({ roster: [], reply: '[]' });
  const masked = (names, text) => {
    const { aliases } = server.as(TEACHER, 'createStudentAliases_', names);
    return server.as(TEACHER, 'redactStudentText_', text, aliases);
  };
  const CLASS = ['山田 あおい', '鈴木 太陽', '林 はな', '石川 レン', 'さとう みな'];
  const cases = [
    // 「さん」などが続けば、名字でも下の名前でも仮名になる
    ['あおいさんと 鈴木くんに 聞いた', '児童Aさんと 児童Bくんに 聞いた'],
    ['林さんと さとうさん', '児童Cさんと 児童Eさん'],
    // 呼びすて。漢字・カタカナは消し、ひらがなは普通の言葉かもしれないので残す
    ['鈴木に 教えて、レンと 走った', '児童Bに 教えて、児童Dと 走った'],
    ['あおい空と 白い はな', 'あおい空と 白い はな'],
    // 名前と同じ形の、普通の言葉
    ['たくさんの みなさんと おとうさん', 'たくさんの みなさんと おとうさん'],
    ['太陽の 動きを 石川県で 調べた', '太陽の 動きを 石川県で 調べた'],
    ['太陽さんが 発表した', '児童Bさんが 発表した'],
    ['小林さんと 森林の 店長さん', '小林さんと 森林の 店長さん'],
    ['名前は 出てこない', '名前は 出てこない'],
  ];
  for (const [text, expected] of cases) assert.equal(masked(CLASS, text), expected);

  // 名字と名前のあいだに空白が無い名簿でも、「さん」が続けば仮名になる
  assert.equal(masked(['山田葵', '林太郎'], '葵さんと 山田さんと 林さんと 太郎くん'), '児童Aさんと 児童Aさんと 児童Bさんと 児童Bくん');
  // 同じ呼び名の子が 2 人いて、だれのことか決まらないとき
  assert.equal(masked(['山田 あおい', '山田 はる'], '山田さんと はるさん'), '友だちと 児童Bさん');
});

test('提出のときに画面が送る項目と、サーバーが受けとる項目がそろっている', () => {
  const call = /Server\.call\('saveStudentResponse', \{([\s\S]*?)\n {4}\}\)/.exec(SCREEN);
  assert.ok(call, 'js_worksheet.html から、提出の呼び出しを取り出せない');
  const sent = [...call[1].matchAll(/^ {6}(\w+):/gm)].map((m) => m[1]).sort();
  const start = SERVER.indexOf('function saveStudentResponse(');
  const received = [...new Set([...SERVER.slice(start, SERVER.indexOf('\n}\n', start)).matchAll(/\bdata\.(\w+)/g)].map((m) => m[1]))].sort();
  assert.deepEqual(sent, received);
});

test('開き直しても、前に押した自己評価（◎◯△）が押したままになっている', () => {
  const rows = [['わかった', 1], ['考えた', null], ['わかった', 2], ['進んで\n取り組んだ', 0]].map(([label, pressed]) => [
    { innerText: label },
    ['△', '◯', '◎'].map((mark, i) => ({
      mark, pressed: i === pressed, innerText: mark, getAttribute: () => mark,
      classList: { contains() { return buttonOf(this).pressed; } },
    })),
  ]);
  const buttonOf = (classList) => rows.flatMap((r) => r[1]).find((b) => b.classList === classList);
  const pick = (name) => {
    const start = SCREEN.indexOf(`  function ${name}(`);
    assert.ok(start >= 0, `js_worksheet.html に function ${name} が無い`);
    return SCREEN.slice(start, SCREEN.indexOf('\n  }\n', start) + 4);
  };
  // eslint-disable-next-line no-new-func
  const screen = new Function('eachSelfEvaluationRow', 'pressEvalButton',
    `${['selfEvaluationOf', 'collectSelfEvaluation', 'restoreSelfEvaluation'].map(pick).join('\n')}
     return { collectSelfEvaluation, restoreSelfEvaluation };`)(
    (callback) => rows.forEach(([label, buttons]) => callback(label, buttons)),
    (button) => { button.pressed = true; },
  );

  const before = screen.collectSelfEvaluation();
  assert.equal(before, '[わかった: ◯] [わかった: ◎] [進んで\n取り組んだ: △] ');
  rows.forEach((r) => r[1].forEach((b) => { b.pressed = false; })); // 開き直した
  assert.equal(screen.collectSelfEvaluation(), '');
  screen.restoreSelfEvaluation(before);
  assert.equal(screen.collectSelfEvaluation(), before);
});
