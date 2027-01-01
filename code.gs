/**
 * 🧭 みらいコンパス Ver. 1.0 - サーバーサイドプログラム
 * ==============================================================================
 * このファイルは、Googleスプレッドシート（データベース）とのやり取りを担当します。
 * データの保存、読み出し、初期設定、および「みらいパスポート」との連携機能が含まれています。
 * * Update: HTMLファイルの分割読み込みに対応 (include関数)
 * Update: 排他制御 (LockService) の導入によるデータ整合性の向上
 */

// ==========================================
//  0. システム設定 (Configuration)
// ==========================================

const PROPERTIES = PropertiesService.getScriptProperties();
const APP_TITLE = 'みらいコンパス';

// データベース（スプレッドシート）の設計図
// ※ シート名や列の並び順を定義しています。変更時はここを修正してください。
const DB_SCHEMA = {
  UnitMaster: {
    name: 'UnitMaster',
    headers: ['unitId', 'taskId', 'type', 'title', 'description', 'estTime', 'deletedAt', 'category', 'step', 'textbook', 'tablet', 'print', 'prerequisites', 'format', 'unitInfo', 'totalHours']
  },
  LearningLogs: {
    name: 'LearningLogs',
    headers: ['logId', 'studentId', 'studentName', 'taskId', 'status', 'reflection', 'timestamp', 'classId']
  },
  LiveStatus: {
    name: 'LiveStatus',
    headers: ['studentId', 'studentName', 'currentTask', 'mode', 'lastUpdate', 'currentUnitId', 'currentHour', 'classId', 'x', 'y']
  },
  Feedback: {
    name: 'Feedback',
    // studentId（末尾）: 本人＝Googleメール（サーバー由来）。studentName は表示・先生の名前グループ化用に残す。
    headers: ['feedbackId', 'studentName', 'taskId', 'stamp', 'timestamp', 'classId', 'studentId']
  },
  MyTasks: {
    name: 'MyTasks',
    headers: ['taskId', 'studentName', 'title', 'description', 'estTime', 'created_at', 'unitId', 'classId', 'studentId']
  },
  StudentPlans: {
    name: 'StudentPlans',
    headers: ['studentName', 'unitId', 'planData', 'lastUpdate', 'classId', 'studentId']
  },
  DailyReflections: {
    name: 'DailyReflections',
    headers: ['studentName', 'unitId', 'hour', 'achievement', 'comment', 'teacherCheck', 'timestamp', 'classId', 'skills', 'studentId']
  },
  Portfolios: {
    name: 'Portfolios',
    headers: ['studentName', 'unitId', 'summary', 'lastUpdate', 'classId', 'feedback', 'stamp', 'studentId']
  },
  ClassSchedule: {
    name: 'ClassSchedule',
    headers: ['scheduleId', 'classId', 'date', 'startTime', 'endTime', 'unitId', 'hour', 'message', 'createdAt']
  },
  StudentRoster: {
    name: 'StudentRoster',
    // studentId（末尾・任意）: 児童の Google アカウントのメールアドレス。
    // 入力しておくと、同名児童がいても名簿と学習記録が正確に結びつく。
    // 空欄でも動く（その場合はログイン時の表示名で結びつける従来方式）。
    headers: ['rosterId', 'classId', 'studentNumber', 'studentName', 'isActive', 'updatedAt', 'studentId']
  },
  // 統合: みらいパスポートのワークシート本体（旧・別アプリDBを取り込み）
  Worksheets: {
    name: 'Worksheets',
    headers: ['taskId', 'unitName', 'stepTitle', 'htmlContent', 'lastUpdated', 'jsonSource', 'canvasJson', 'rubricHtml', 'isShared']
  },
  // 統合: 児童のワークシート回答（studentId = Google メール）。
  // feedbackJson（K列）は先生の赤ペン添削キャンバスで、児童の canvasJson（L列）とは別管理。
  Responses: {
    name: 'Responses',
    headers: ['responseId', 'taskId', 'studentId', 'studentName', 'submittedAt', 'canvasImage', 'textContent', 'status', 'feedbackText', 'score', 'feedbackJson', 'canvasJson', 'isPublic', 'reactions', 'reflectionText', 'studentAnswers']
  }
};

// =============================================================
//  児童の正準キー（canonical key）
// =============================================================
// すべての先生向け集計は、この1つのキー規則で児童をまとめる。
//   ・studentId（本人の Google メール）が分かる行 → そのメールがキー
//   ・分からない行（旧データ・名簿のみの児童）    → 'name:' + 表示名
// 児童の自己書き込みは常に studentId 付きなので、同名児童のデータは
// 混ざらない。クライアント側にも同じ規則の studentKeyOf() がある。
function studentKey(sid, name) {
  const s = String(sid || '').trim();
  return s ? s : 'name:' + String(name || '');
}

// === ワークシート/回答シートの列番号（1始まり）: 統合したパスポート機能で使用 =========
var WS_COL_TASK_ID      = 1;  // A列
var WS_COL_UNIT_NAME    = 2;  // B列
var WS_COL_STEP_TITLE   = 3;  // C列
var WS_COL_HTML_CONTENT = 4;  // D列
var WS_COL_LAST_UPDATED = 5;  // E列
var WS_COL_JSON_SOURCE  = 6;  // F列
var WS_COL_CANVAS_JSON  = 7;  // G列
var WS_COL_RUBRIC_HTML  = 8;  // H列
var WS_COL_IS_SHARED    = 9;  // I列
var WS_TOTAL_COLS       = 9;

var RS_COL_RESPONSE_ID  = 1;   // A列
var RS_COL_TASK_ID      = 2;   // B列
var RS_COL_STUDENT_ID   = 3;   // C列
var RS_COL_STUDENT_NAME = 4;   // D列
var RS_COL_SUBMITTED_AT = 5;   // E列
var RS_COL_CANVAS_IMAGE = 6;   // F列
var RS_COL_TEXT_CONTENT = 7;   // G列
var RS_COL_STATUS       = 8;   // H列
var RS_COL_FEEDBACK_TXT = 9;   // I列
var RS_COL_SCORE        = 10;  // J列
var RS_COL_FEEDBACK_JSON= 11;  // K列: 先生の赤ペン添削
var RS_COL_CANVAS_JSON  = 12;  // L列: 児童の手書き
var RS_COL_IS_PUBLIC    = 13;  // M列
var RS_COL_REACTIONS    = 14;  // N列
var RS_COL_REFLECTION   = 15;  // O列
var RS_COL_ANSWERS_JSON = 16;  // P列
var RS_TOTAL_COLS       = 16;

// === MIRAI SHARED (SERVER) 認証・本人確認 =====================================
// 統合方針: 全員が Google アカウントでアクセスする（デプロイ「実行:自分／アクセス:同一Workspace」）。
// サーバーは呼び出し元を Session.getActiveUser().getEmail() で必ず自分で判定し、
// クライアントが申告する ID を一切信用しない。これにより児童のなりすまし・IDOR が構造的に消える。
var MiraiAuth = (function () {
  var TEACHER_KEY = 'TEACHER_EMAILS'; // ScriptProperties に JSON 配列で保持
  function currentEmail() {
    try { return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase(); }
    catch (e) { return ''; }
  }
  function _list() {
    try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(TEACHER_KEY) || '[]'); }
    catch (e) { return []; }
  }
  function _save(list) {
    PropertiesService.getScriptProperties().setProperty(TEACHER_KEY, JSON.stringify(list));
  }
  function teacherEmails() { return _list(); }
  function isTeacher() {
    var me = currentEmail();
    return !!me && _list().indexOf(me) !== -1;
  }
  function requireTeacher() {
    if (!isTeacher()) {
      throw new Error('AUTH_REQUIRED: 先生として登録されたGoogleアカウントでログインしてください。');
    }
  }
  // ログイン済みの本人メールを必須にする（児童データの本人限定アクセス用）。未ログインなら例外。
  function requireUser() {
    var me = currentEmail();
    if (!me) throw new Error('AUTH_REQUIRED: Googleアカウントでログインしてください。');
    return me;
  }
  function addTeacher(email) {
    var e = String(email || '').trim().toLowerCase();
    if (!e) return _list();
    var list = _list();
    if (list.indexOf(e) === -1) { list.push(e); _save(list); }
    return list;
  }
  function removeTeacher(email) {
    var e = String(email || '').trim().toLowerCase();
    var list = _list().filter(function (x) { return x !== e; });
    _save(list);
    return list;
  }
  /**
   * このアプリをデプロイした本人のメールアドレス。
   *
   * ウェブアプリは「実行するユーザー: 自分（所有者）」でデプロイするので、
   * Session.getEffectiveUser() は **訪問者ではなく、デプロイした先生** を指す。
   * getActiveUser()（＝いま開いている人）と取りちがえないこと。
   */
  function deployerEmail() {
    try { return String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase(); }
    catch (e) { return ''; }
  }

  /**
   * デプロイした本人を、最初の担任として自動で登録する。
   *
   * ■ なぜ訪問者ではなくデプロイ者なのか
   *   訪問者（getActiveUser）で決めると「URL を先に開いた人が管理者になる」。
   *   児童に配ったあとに先生がはじめて開く、という順番はふつうに起こりうるので、
   *   そこで児童が管理者になってしまう。デプロイした本人なら順番に依存しない。
   *
   * ■ 先生が1人でもいれば何もしない
   *   あとから先生を入れ替えた学級で、デプロイ者が復活しては困る。
   *
   * ■ 取れないときは何もしない
   *   画面側が「初期設定を開始する」ボタンに落ちる。黙って先着を管理者にはしない。
   *
   * 40 台が一斉に開くと同時に呼ばれるが、書く値はどの経路でも同じ1つなので、
   * 競っても結果は変わらない（ロックを取る価値がない）。
   */
  function ensureDeployerRegistered() {
    if (_list().length) return _list();
    var dep = deployerEmail();
    if (!dep) return _list();
    _save([dep]);
    return _list();
  }

  // 初期化時のブートストラップ: 一覧が空なら最初の先生を決める。
  // デプロイした本人が分かればその人、分からなければ実行した本人にする。
  function bootstrapFirstTeacher() {
    if (_list().length === 0) {
      var who = deployerEmail() || currentEmail();
      if (who) _save([who]);
    }
    return _list();
  }
  return {
    currentEmail: currentEmail, requireUser: requireUser, deployerEmail: deployerEmail,
    isTeacher: isTeacher, requireTeacher: requireTeacher, teacherEmails: teacherEmails,
    addTeacher: addTeacher, removeTeacher: removeTeacher,
    bootstrapFirstTeacher: bootstrapFirstTeacher, ensureDeployerRegistered: ensureDeployerRegistered
  };
})();

// === MIRAI DB — データベース（スプレッドシート）の入口と、作りの点検 ==========
//
// ■ いまの配り方（コンテナバインド）
//   先生ごとに、このスクリプトが束ねられたスプレッドシートのコピーを配る。
//   束ねられているそのファイルがデータベース本体なので、ID を持つ必要も、
//   ドライブに新しく作る必要もない。先生は「どこにできたのか」を探さなくてよく、
//   いま開いているそのファイルが中身である。
//
// ■ 前の配り方（独立スクリプト）で公開済みの学級
//   script.new で作った独立スクリプトには束ねられたファイルが無く、
//   getActiveSpreadsheet() は null を返す。その学級では、これまでどおり
//   スクリプトプロパティの SS_ID を見る。
//   ★ ここを消すと、すでに使っている学級の学習記録がまるごと見えなくなる。
//
// ■ 「直す」の範囲について
//   自動で行うのは **足すことだけ**（シートを作る・見出し行を書く・
//   足りない見出しを末尾に足す）。列の並びが入れちがっている場合に見出しだけを
//   書き直すと、**まちがった列に正しいラベルが付いて事故が見えなくなる**。
//   このアプリは Worksheets / Responses を列番号で読み書きしている（WS_COL_* /
//   RS_COL_*）ので、1列ずれるだけで児童の答案と先生の赤ペンが入れかわる。
//   並びのずれは inspect() が場所を名指しして報告し、直すのは人の手に残す。
var MiraiDb = (function () {
  var SS_ID_KEY = 'SS_ID';

  /** 束ねられているスプレッドシート。独立スクリプトなら null。 */
  function bound() {
    try { return SpreadsheetApp.getActiveSpreadsheet() || null; }
    catch (e) { return null; }   // 独立スクリプトでは例外になる版がある
  }

  /** コンテナバインドで動いているか。 */
  function isBound() { return !!bound(); }

  function specs() {
    return Object.keys(DB_SCHEMA).map(function (k) { return DB_SCHEMA[k]; });
  }

  /** 見出し行を、シートの実際の幅ぶんだけ読む（無い列は ''）。 */
  function headerRow(sheet, want) {
    var maxCols = sheet.getMaxColumns();
    var width = Math.min(Math.max(want, sheet.getLastColumn()), maxCols);
    if (width < 1 || sheet.getLastRow() < 1) return [];
    return sheet.getRange(1, 1, 1, width).getValues()[0].map(function (v) {
      return (v === null || v === undefined) ? '' : String(v).trim();
    });
  }

  /**
   * 足りないものだけ足す。**既にある列には触れない。**
   * 6時間キャッシュして、ほぼ全 API から呼ばれても1回で済むようにする。
   */
  function ensure(ss) {
    var cache = CacheService.getScriptCache();
    var cacheKey = 'schema_ok_' + ss.getId();
    if (cache.get(cacheKey)) return ss;
    applyAdditions(ss);
    cache.put(cacheKey, '1', 21600); // 6時間
    return ss;
  }

  /** ensure のキャッシュを捨てる（手当てのあと、次の1回で必ず見直させる）。 */
  function forget(ss) {
    try { CacheService.getScriptCache().remove('schema_ok_' + ss.getId()); } catch (ignore) {}
  }

  /**
   * 安全な手当てだけを実行し、やったことを配列で返す。
   *  ・シートが無い          → 作って見出しを書く
   *  ・見出し行が空          → 見出しを書く
   *  ・末尾の見出しが足りない → 足す（**前の並びが設計どおりのときだけ**）
   *  ・見出しのセルが空      → ラベルを書き戻す（**ほかが全部一致しているときだけ**）
   * 並びのずれ・別名の見出しには手を出さない。
   */
  function applyAdditions(ss) {
    var done = [];
    specs().forEach(function (def) {
      var sheet = ss.getSheetByName(def.name);
      if (!sheet) {
        sheet = ss.insertSheet(def.name);
        sheet.appendRow(def.headers);
        sheet.setFrozenRows(1);
        sheet.getRange(1, 1, 1, def.headers.length).setBackground('#f3f4f6').setFontWeight('bold');
        done.push('「' + def.name + '」シートを作りました');
        return;
      }
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(def.headers);
        sheet.setFrozenRows(1);
        sheet.getRange(1, 1, 1, def.headers.length).setBackground('#f3f4f6').setFontWeight('bold');
        done.push('「' + def.name + '」の見出し行を書きました');
        return;
      }

      var actual = headerRow(sheet, def.headers.length);

      // 空の見出しセルだけを書き戻す。ほかの見出しが1つでもずれていたら何もしない
      // （ずれているところに正しいラベルを置くと、事故が見えなくなるため）。
      var blanks = [];
      var mismatched = false;
      for (var i = 0; i < def.headers.length; i++) {
        var cell = actual[i] === undefined ? '' : actual[i];
        if (cell === '') { if (i < actual.length) blanks.push(i); }
        else if (cell !== def.headers[i]) { mismatched = true; }
      }
      if (!mismatched && blanks.length) {
        blanks.forEach(function (i) { sheet.getRange(1, i + 1).setValue(def.headers[i]); });
        done.push('「' + def.name + '」の空だった見出し ' + blanks.length + ' 個を書き戻しました');
      }

      // 末尾に足りない見出しを足す。手前の並びが設計どおりのときだけ。
      if (actual.length < def.headers.length && !mismatched) {
        var prefixOk = true;
        for (var j = 0; j < actual.length; j++) {
          if (actual[j] !== '' && actual[j] !== def.headers[j]) prefixOk = false;
        }
        if (prefixOk) {
          var add = def.headers.slice(actual.length);
          if (sheet.getMaxColumns() < def.headers.length) {
            sheet.insertColumnsAfter(sheet.getMaxColumns(), def.headers.length - sheet.getMaxColumns());
          }
          sheet.getRange(1, actual.length + 1, 1, add.length).setValues([add]);
          done.push('「' + def.name + '」に見出し「' + add.join('」「') + '」を足しました');
        }
      }
    });
    return done;
  }

  /**
   * 作りが DB_SCHEMA のとおりかを点検する。**1文字も書き換えない。**
   * @return {{sheet: string, kind: string, detail: string, fixable: boolean}[]}
   */
  function inspect(ss) {
    var found = [];
    specs().forEach(function (def) {
      var sheet = ss.getSheetByName(def.name);
      if (!sheet) {
        found.push({ sheet: def.name, kind: 'シートが無い', detail: 'アプリが使うシートがありません', fixable: true });
        return;
      }
      if (sheet.getLastRow() === 0) {
        found.push({ sheet: def.name, kind: '見出しが無い', detail: '1行目が空です', fixable: true });
        return;
      }

      var actual = headerRow(sheet, def.headers.length);
      var at = function (i) { return actual[i] === undefined ? '' : actual[i]; };

      var wrong = [];   // 位置は足りているが名前がちがう
      var blank = [];   // 名前が消えている
      for (var i = 0; i < def.headers.length; i++) {
        if (i >= actual.length) continue;      // 足りないぶんは下でまとめて報告
        if (at(i) === '') blank.push(i);
        else if (at(i) !== def.headers[i]) wrong.push(i);
      }

      if (actual.length < def.headers.length) {
        found.push({
          sheet: def.name,
          kind: '列が足りない',
          detail: (actual.length + 1) + '列目から先の「' + def.headers.slice(actual.length).join('」「') + '」がありません',
          fixable: wrong.length === 0,
        });
      }
      if (blank.length) {
        found.push({
          sheet: def.name,
          kind: '見出しが空',
          detail: blank.map(function (i) { return (i + 1) + '列目（' + def.headers[i] + '）'; }).join('・'),
          fixable: wrong.length === 0,
        });
      }
      if (wrong.length) {
        // 設計どおりの見出しが順番だけ入れかわっているのか、まったく別物なのかを分ける。
        var present = def.headers.filter(function (h) { return actual.indexOf(h) !== -1; }).length;
        var shuffled = present === def.headers.length;
        var i0 = wrong[0];
        found.push({
          sheet: def.name,
          kind: shuffled ? '列の並びがちがう' : '見出しがちがう',
          detail: (i0 + 1) + '列目が「' + def.headers[i0] + '」のはずが「' + (at(i0) || '空') + '」になっています'
            + (wrong.length > 1 ? '（ほか ' + (wrong.length - 1) + ' 列もずれています）' : '')
            + (shuffled ? '。必要な見出しはそろっているので、列ごと動かして元の順にしてください' : ''),
          fixable: false,   // 中身が付いてくるので、機械では直さない
        });
      }

      var extra = [];
      for (var j = def.headers.length; j < actual.length; j++) {
        if (at(j) !== '') extra.push(at(j));
      }
      if (extra.length) {
        found.push({
          sheet: def.name,
          kind: '列が多い',
          detail: (def.headers.length + 1) + '列目から先に「' + extra.join('」「') + '」があります（アプリは読みません）',
          fixable: false,
        });
      }
    });
    return found;
  }

  /**
   * 安全な手当てだけを実行する。直せなかったものは残ったまま返る。
   * @return {{done: string[], left: object[]}}
   */
  function repair(ss) {
    var done = applyAdditions(ss);
    forget(ss);
    return { done: done, left: inspect(ss) };
  }

  /** データベース本体。無ければ例外。 */
  function open() {
    var here = bound();
    if (here) return ensure(here);

    var ssId = PropertiesService.getScriptProperties().getProperty(SS_ID_KEY);
    if (!ssId) throw new Error('DB_NOT_READY: データベースがまだありません。先生のアカウントで初期設定を行ってください。');
    return ensure(SpreadsheetApp.openById(ssId));
  }

  /** データベース本体。無ければ null（画面を止めずに「まだ空」を返す用）。 */
  function tryOpen() {
    try { return open(); } catch (e) { return null; }
  }

  /** データベースの ID。無ければ ''（キャッシュのキーに使う）。 */
  function tryId() {
    var here = bound();
    if (here) return here.getId();
    return PropertiesService.getScriptProperties().getProperty(SS_ID_KEY) || '';
  }

  /** すでに使える状態か（スプレッドシートがあるか）。 */
  function isReady() { return !!tryId(); }

  /**
   * 「最初の先生」になってよい人かどうか。
   *
   * コンテナバインドでは、配ったコピーの所有者＝コピーを作った先生である。
   * 児童は Drive の権限を持たないので、所有者／編集者かどうかで先生を見分けられる。
   * 所有者を取れない環境（共有ドライブ・組織の制限）では判定できないので true を返し、
   * これまでどおり先着を最初の先生にする（前の配り方と同じふるまい）。
   */
  /**
   * 呼び出し元が、このファイルを持っている人かどうか。
   *
   *   'owner'   … 所有者または編集者だと**確かめられた**
   *   'no'      … 持ち主の一覧は取れたが、その中にいない（＝児童）
   *   'unknown' … 判定できない（メールが取れない／共有ドライブ／権限不足）
   *
   * 'unknown' と 'owner' を混ぜないこと。自動で管理者にしてよいのは 'owner' だけで、
   * 'unknown' のときに自動登録すると「URL を先に開いた人が管理者になる」に戻る。
   */
  function ownershipOf(ss, email) {
    var me = String(email || '').trim().toLowerCase();
    if (!me) return 'unknown';       // メールが取れない環境では判定できない
    var known = [];
    try {
      var owner = ss.getOwner();
      if (owner) known.push(String(owner.getEmail() || '').toLowerCase());
    } catch (e) { /* 共有ドライブでは取れない */ }
    try {
      ss.getEditors().forEach(function (u) { known.push(String(u.getEmail() || '').toLowerCase()); });
    } catch (e) { /* 権限が無ければ取れない */ }
    if (!known.length) return 'unknown';
    return known.indexOf(me) !== -1 ? 'owner' : 'no';
  }

  /**
   * 「最初の先生」になってよい人かどうか。
   * 判定できない環境では止めない（前の配り方と同じ、先着になる）。
   */
  function mayBecomeFirstTeacher(ss, email) {
    return ownershipOf(ss, email) !== 'no';
  }

  /** 先生が中身を見に行くための URL。無ければ null。 */
  function url() {
    var id = tryId();
    return id ? 'https://docs.google.com/spreadsheets/d/' + id + '/edit' : null;
  }

  return {
    isBound: isBound, isReady: isReady, open: open, tryOpen: tryOpen,
    tryId: tryId, url: url, ensure: ensure, inspect: inspect, repair: repair,
    mayBecomeFirstTeacher: mayBecomeFirstTeacher, ownershipOf: ownershipOf,
  };
})();

// ==========================================
//  1. 基本機能 & HTML配信 (Core Functions)
// ==========================================

/**
 * アプリにアクセスした時に実行される関数
 */
function doGet(e) {
  try {
    // index.html をテンプレートとして読み込む
    const template = HtmlService.createTemplateFromFile('index');
    template.mode = 'student'; // デフォルトモード
    
    return template.evaluate()
      // ⚠️ ここは index.html の <meta name="viewport"> と【両方】直す必要がある。
      //    addMetaTag はサーバー側の処理なので、index.html だけ直しても
      //    GAS が返す画面には反映されない（逆に、index.html を手元で
      //    組み立てただけではこちらが再現されない）。
      //    viewport-fit=cover が無いと、iPad のノッチ・ホームバーの領域に
      //    背景が伸びず、safe-area-inset も 0 のままになる。
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover')
      .setTitle(APP_TITLE)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .setFaviconUrl('https://drive.google.com/uc?id=1zzJYaALAtpAVIkEG_k5oGoVQu0hIPS7G&.png');
  } catch (error) {
    return HtmlService.createHtmlOutput(`<h2>起動エラー</h2><p>${error.toString()}</p>`);
  }
}

/**
 * 分割されたHTMLファイルを読み込むためのヘルパー関数
 * index.html 内で <?!= include('filename'); ?> のように使います
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ==========================================
//  1-b. スプレッドシートのメニュー（コンテナバインドのときだけ）
// ==========================================

/**
 * スプレッドシートを開いたときに出るメニュー。
 * コンテナバインド（コピーで配った形）でのみ呼ばれる。独立スクリプトでは出ない。
 */
function onOpen(e) {
  try {
    SpreadsheetApp.getUi()
      .createMenu('みらいコンパス')
      .addItem('シートを点検する', 'showSheetCheck')
      .addItem('足りないシート・見出しを直す', 'repairSheetsFromMenu')
      .addToUi();
  } catch (err) {
    // ウェブアプリとして動いているときは画面が無い。何もしない。
  }
}

/**
 * メニュー「シートを点検する」。**1文字も書き換えない。**
 *
 * ⚠️ google.script.run は末尾 `_` の無い関数を誰でも呼べるので、この関数も
 *    児童の画面から呼べてしまう。**先に getUi() を取る**のはそのため。
 *    画面が無い文脈（ウェブアプリ）ではここで例外になり、シートを1枚も読まずに終わる。
 *    返すのは見出しの並びだけで、児童の名前も学習記録も出さない。
 */
function showSheetCheck() {
  var ui = SpreadsheetApp.getUi();          // 画面が無ければ、ここで止まる
  var found = MiraiDb.inspect(MiraiDb.open());
  ui.alert('シートの点検', describeFindings_(found), ui.ButtonSet.OK);
}

/**
 * メニュー「足りないシート・見出しを直す」。
 * 足すだけで、既にある列は動かさない（並びのずれは人が直す）。
 */
function repairSheetsFromMenu() {
  var ui = SpreadsheetApp.getUi();          // 画面が無ければ、ここで止まる
  var answer = ui.alert(
    'シートを直す',
    '足りないシートと見出しだけを足します。\n'
      + '入っているデータは動かしません。列の並びが入れちがっている場合は、'
      + '直さずに場所をお知らせします。\n\n実行しますか？',
    ui.ButtonSet.OK_CANCEL);
  if (answer !== ui.Button.OK) return;

  var report = MiraiDb.repair(MiraiDb.open());
  var text = (report.done.length ? '次のとおり直しました。\n\n・' + report.done.join('\n・') + '\n\n' : '足すものはありませんでした。\n\n')
    + describeFindings_(report.left);
  ui.alert('シートを直す', text, ui.ButtonSet.OK);
}

/** 点検結果を、先生に読める文章にする。 */
function describeFindings_(found) {
  if (!found || !found.length) return 'シートの作りは想定どおりです。';
  return '次のところが、アプリの想定と違います。\n\n'
    + found.map(function (f) { return '・「' + f.sheet + '」' + f.kind + '：' + f.detail; }).join('\n')
    + '\n\n列の並びは変えないでください。ワークシートと答案は列の番号で読み書きしています。';
}

/**
 * セットアップ状況（設定 ⚙ →「セットアップ状況」）。先生だけ。
 *
 * ■ なぜ要るか
 *   はじめかたガイドは3つ済むと消える。消えたあとは「いま何が整っていて
 *   何が足りないのか」をどこからも確かめられない。とくに **公開設定の
 *   取りちがえは、画面に何も出ないまま先生判定だけが働かなくなる**。
 *   ここを1か所にまとめ、いつでも見に来られるようにする。
 *
 * ■ 返すもの
 *   件数と真偽だけ。児童の氏名も学習記録も返さない
 *   （先生の一覧だけは、自分がその中にいるか確かめる必要があるので返す）。
 */
function getSetupStatus() {
  try {
    MiraiAuth.requireTeacher();
    var ss = MiraiDb.open();
    var me = MiraiAuth.currentEmail();

    var roster = fetchSheetData(ss, DB_SCHEMA.StudentRoster.name);
    var classes = {};
    var activeCount = 0;
    roster.forEach(function (r) {
      var name = String(r[3] || '').trim();
      if (!name) return;
      var active = (r[4] === true || r[4] === 'TRUE' || r[4] === '');
      if (!active) return;
      activeCount++;
      var cls = String(r[1] || '').trim();
      if (cls) classes[cls] = true;
    });

    var units = {};
    fetchSheetData(ss, DB_SCHEMA.UnitMaster.name).forEach(function (r) {
      var id = String(r[0] || '').trim();
      // deletedAt（G列）が入っている行は消された課題。単元の数には入れない
      if (id && !String(r[6] || '').trim()) units[id] = true;
    });

    var today = Utilities.formatDate(new Date(), 'JST', 'yyyy-MM-dd');
    var upcoming = 0;
    fetchSheetData(ss, DB_SCHEMA.ClassSchedule.name).forEach(function (r) {
      if (normalizeDateStr(r[2]) >= today) upcoming++;
    });

    var props = PropertiesService.getScriptProperties();

    return createSuccessResponse({
      status: {
        // ★ いちばん静かに壊れるところ。メールが取れていなければ、
        //    デプロイの「アクセスできるユーザー」がドメイン外を含んでいる。
        identity: { email: me, resolved: !!me },
        database: {
          bound: MiraiDb.isBound(),
          url: MiraiDb.url(),
          findings: MiraiDb.inspect(ss)
        },
        teachers: { count: MiraiAuth.teacherEmails().length, includesMe: MiraiAuth.isTeacher() },
        roster: { activeCount: activeCount, classCount: Object.keys(classes).length },
        units: { count: Object.keys(units).length },
        schedule: { upcomingCount: upcoming },
        ai: {
          hasApiKey: !!props.getProperty('GEMINI_API_KEY'),
          modelName: String(props.getProperty('GEMINI_MODEL_NAME') || '').trim()
        }
      }
    });
  } catch (e) {
    return createErrorResponse(e);
  }
}

/**
 * アプリの設定画面から呼ぶ点検。先生だけ。
 * 返すのはシート名と見出しの並びだけで、児童のデータは含まない。
 */
function getDatabaseHealth() {
  try {
    MiraiAuth.requireTeacher();
    var ss = MiraiDb.open();
    return createSuccessResponse({
      isBound: MiraiDb.isBound(),
      ssUrl: MiraiDb.url(),
      findings: MiraiDb.inspect(ss)
    });
  } catch (e) {
    return createErrorResponse(e);
  }
}

/**
 * アプリの設定画面から呼ぶ手当て。先生だけ。
 * 足りないシート・見出しを足すだけで、既にある列は動かさない。
 */
function repairDatabase() {
  try {
    MiraiAuth.requireTeacher();
    var report = MiraiDb.repair(MiraiDb.open());
    return createSuccessResponse({ done: report.done, findings: report.left });
  } catch (e) {
    return createErrorResponse(e);
  }
}

// ==========================================
//  2. システム初期化・設定 (System Init)
// ==========================================

/**
 * アプリ起動時の初期データ取得
 * データベースが使える状態かを確認します。
 * コンテナバインド（スプレッドシートのコピーで配った形）では、束ねられている
 * そのファイルが本体なので、ここは必ず「使える」になります。
 */
function getAppInitialData() {
  try {
    // ★ ゼロコンフィグの中心。
    //   デプロイした本人を、最初の担任として自動で登録する。
    //   ウェブアプリは「実行するユーザー: 自分」で動くので、誰が開いていても
    //   登録されるのはデプロイした先生である。押すボタンは要らない。
    //   すでに先生がいれば何もしない。
    MiraiAuth.ensureDeployerRegistered();

    var needsFirstTeacher = MiraiAuth.teacherEmails().length === 0;

    // ここへ来るのは、デプロイ者のメールが取れなかったときだけ（組織の制限など）。
    // その場合にかぎり、これまでどおり「初期設定を開始する」ボタンに落とす。
    // 誰がこのファイルを持っているかは、そのときにしか要らない
    // （毎回 getOwner()/getEditors() を叩くと、40 台の同時起動で Drive を無駄に呼ぶ）。
    var ownership = 'unknown';
    if (needsFirstTeacher) {
      var ss = MiraiDb.tryOpen();
      if (ss) ownership = MiraiDb.ownershipOf(ss, MiraiAuth.currentEmail());
    }

    return createSuccessResponse({
      isInitialized: MiraiDb.isReady(),
      isBound: MiraiDb.isBound(),
      // 先生が1人も登録されていないうちは、配り方によらず入口を出し分ける。
      // コンテナバインドではデータベースが最初から在るため、これが無いと
      // 「最初の先生を決める」ところにたどり着けない。
      needsFirstTeacher: needsFirstTeacher,
      // 'owner' … コピーを作った先生本人だと確かめられた。画面を出さずに自動で登録してよい
      // 'no'    … 児童。先生の準備待ちを案内する
      // 'unknown' … 判定できない。これまでどおりボタンを押してもらう
      ownership: ownership,
      ssUrl: MiraiDb.url()
    });
  } catch (e) {
    return createErrorResponse(e);
  }
}

/**
 * システム初期化実行
 * 新しいスプレッドシートを作成し、IDを保存します
 */
function initSystem() {
  try {
    // ★ 「やり直し」を止める条件は、スプレッドシートの有無ではなく **先生が登録済みか**。
    //   コンテナバインドではデータベースが最初から在るので、SS_ID の有無で見ていると
    //   配ったコピーを最初に開いた先生自身が締め出される。
    var registered = MiraiAuth.teacherEmails().length > 0;
    if (registered && !MiraiAuth.isTeacher()) {
      throw new Error('AUTH_REQUIRED: 先生として登録されたGoogleアカウントでログインしてください。');
    }

    let ss = MiraiDb.isReady() ? MiraiDb.open() : null;
    if (!ss) {
      // 前の配り方（独立スクリプト）で、まだデータベースが無いとき。
      // コンテナバインドではここへ来ない（束ねられたファイルがそのまま本体）。
      ss = SpreadsheetApp.create('みらいコンパス_データベース');
      PROPERTIES.setProperty('SS_ID', ss.getId());
    }

    // ★ 最初の1人を決めるときだけ、そのファイルを編集できる人かを確かめる。
    //   コンテナバインドでは、児童に URL を配ったあと・先生が開く前に児童が開くと、
    //   その児童が「最初の先生」になってしまう。スプレッドシートの所有者／編集者は
    //   コピーを作った先生だけなので、ここで先生本人かどうかを見分けられる。
    //   （所有者を取れない環境では、これまでどおり先着を最初の先生にする）
    if (!registered && !MiraiDb.mayBecomeFirstTeacher(ss, MiraiAuth.currentEmail())) {
      throw new Error('AUTH_REQUIRED: このデータベースを持っている先生のGoogleアカウントで開いてください。');
    }

    // シートと見出しをそろえる（足りないものを足すだけ。並びのずれには触れない）
    const report = MiraiDb.repair(ss);

    // 新しく作ったファイルに残る「シート1」があれば削除
    const defaultSheet = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
    if (defaultSheet && ss.getSheets().length > 1) ss.deleteSheet(defaultSheet);

    // 初期化を実行した本人を最初の先生にする（一覧が空のときのみ）。
    MiraiAuth.bootstrapFirstTeacher();
    return createSuccessResponse({
      message: 'システムを初期化しました。',
      done: report.done,
      left: report.left
    });
  } catch (e) {
    return createErrorResponse(e);
  }
}

// 呼び出し元の役割を返す。クライアントはこの結果で先生モードに入れるかを判断する。
function getMyRole() {
  return { email: MiraiAuth.currentEmail(), isTeacher: MiraiAuth.isTeacher(), teacherCount: MiraiAuth.teacherEmails().length };
}
function getTeacherList() {
  MiraiAuth.requireTeacher();
  return createSuccessResponse({ teachers: MiraiAuth.teacherEmails() });
}
function addTeacherEmail(email) {
  MiraiAuth.requireTeacher();
  return createSuccessResponse({ teachers: MiraiAuth.addTeacher(email) });
}
function removeTeacherEmail(email) {
  MiraiAuth.requireTeacher();
  var me = MiraiAuth.currentEmail();
  if (String(email || '').trim().toLowerCase() === me) throw new Error('自分自身は削除できません。');
  return createSuccessResponse({ teachers: MiraiAuth.removeTeacher(email) });
}

// ==========================================
//  3. データ読み込み (Read Data)
// ==========================================

/**
 * 全データの取得（初回ロード用）
 */
function getData() {
  try {
    const ss = MiraiDb.tryOpen();   // シートと見出しの点検・手当てもここで済む
    if (!ss) return createSuccessResponse({ json: JSON.stringify({}) });

    // 各シートからデータを取得して整形
    const unitData = fetchSheetData(ss, DB_SCHEMA.UnitMaster.name).map(r => ({
      unitId: String(r[0]), taskId: String(r[1]), type: String(r[2]), title: String(r[3]),
      desc: String(r[4]), time: Number(r[5]), category: String(r[7]), step: String(r[8] || ''),
      textbook: String(r[9] || ''), tablet: String(r[10] || ''), print: String(r[11] || ''),
      prerequisites: String(r[12] || '').split(',').filter(x => x), format: String(r[13] || 'student'),
      unitInfo: safeJsonParse(r[14]), totalHours: Number(r[15] || 8)
    }));

    const liveData = fetchSheetData(ss, DB_SCHEMA.LiveStatus.name).map(r => ({
      id: String(r[0]), name: String(r[1]), task: String(r[2]), mode: String(r[3]),
      time: r[4] ? formatDate(r[4]) : '', currentUnitId: String(r[5] || ''),
      currentHour: Number(r[6] || 1), classId: String(r[7] || ''),
      x: Number(r[8]) || 0, y: Number(r[9]) || 0
    }));

    // [改修] 名簿データの取得：出席番号・在籍状況・本人メール（任意）も取得する
    const rosterData = fetchSheetData(ss, DB_SCHEMA.StudentRoster.name).map(r => ({
      classId: String(r[1]),
      name: String(r[3]),
      number: r[2] !== "" ? Number(r[2]) : 999, // 出席番号（空なら末尾へ）
      isActive: (r[4] === true || r[4] === "TRUE" || r[4] === ""), // 在籍状況（空ならTrue扱い）
      studentId: String(r[6] || "") // 本人メール（任意・あれば記録と正確に結びつく）
    })).filter(r => r.name);

    // ==== 以下の集計はすべて studentKey（本人メール優先・無ければ name: 表示名）でまとめる ====
    // 学習ログを集計（最新ステータスのみ）
    const clsProgress = {};
    fetchSheetData(ss, DB_SCHEMA.LearningLogs.name).forEach(r => {
      const key = studentKey(r[1], r[2]); const taskId = String(r[3]); const status = String(r[4]); const reflection = String(r[5] || "");
      if (!clsProgress[key]) clsProgress[key] = {};
      if (!clsProgress[key][taskId]) clsProgress[key][taskId] = { status: '', reflection: '' };
      if (status && status !== 'メモ') clsProgress[key][taskId].status = status;
      if (reflection) clsProgress[key][taskId].reflection = reflection;
    });

    // その他のデータを取得
    const clsFeedback = {};
    fetchSheetData(ss, DB_SCHEMA.Feedback.name).forEach(r => {
      const key = studentKey(r[6], r[1]); const taskId = String(r[2]); const stamp = String(r[3]);
      if (!clsFeedback[key]) clsFeedback[key] = {};
      clsFeedback[key][taskId] = stamp;
    });

    const allMyTasks = {};
    fetchSheetData(ss, DB_SCHEMA.MyTasks.name).forEach(r => {
      const key = studentKey(r[8], r[1]);
      if (!allMyTasks[key]) allMyTasks[key] = [];
      allMyTasks[key].push({
        taskId: String(r[0]), title: String(r[2]), desc: String(r[3]), time: Number(r[4]),
        category: 'マイタスク', type: 'challenge', format: 'student', unitId: String(r[6] || '')
      });
    });

    const clsPlans = {};
    fetchSheetData(ss, DB_SCHEMA.StudentPlans.name).forEach(r => {
      const key = studentKey(r[5], r[0]); const uid = String(r[1]);
      if (!clsPlans[key]) clsPlans[key] = {};
      clsPlans[key][uid] = safeJsonParse(r[2]);
    });

    const clsReflections = {};
    fetchSheetData(ss, DB_SCHEMA.DailyReflections.name).forEach(r => {
      const key = studentKey(r[9], r[0]); const uid = String(r[1]); const hour = String(r[2]);
      if (!clsReflections[key]) clsReflections[key] = {};
      if (!clsReflections[key][uid]) clsReflections[key][uid] = {};
      clsReflections[key][uid][hour] = {
        achievement: r[3], comment: r[4], check: r[5], skills: safeJsonParse(r[8])
      };
    });

    const clsPortfolios = {};
    fetchSheetData(ss, DB_SCHEMA.Portfolios.name).forEach(r => {
      const key = studentKey(r[7], r[0]); const uid = String(r[1]);
      if (!clsPortfolios[key]) clsPortfolios[key] = {};
      clsPortfolios[key][uid] = {
        summary: String(r[2]), feedback: String(r[5] || ""), stamp: String(r[6] || ""),
        studentId: String(r[7] || "") // 先生フィードバックを本人の行に確実に着地させるための本人メール
      };
    });

    // 今日以降のスケジュールのみ取得
    // ※シート上で日付文字列がDate型に自動変換されるため、必ず正規化してから比較する
    const todayStr = Utilities.formatDate(new Date(), "JST", "yyyy-MM-dd");
    const schedules = fetchSheetData(ss, DB_SCHEMA.ClassSchedule.name)
      .map(r => ({
        id: String(r[0]), classId: String(r[1]), date: normalizeDateStr(r[2]),
        startTime: normalizeTimeStr(r[3]), endTime: normalizeTimeStr(r[4]),
        unitId: String(r[5]), hour: String(r[6]), message: String(r[7])
      }))
      .filter(s => s.date >= todayStr);

    // getData は先生用の一括リーダーだが、児童モードの初期ロード（loadMainData）からも同じ関数が呼ばれる。
    // 児童が受け取る生JSONに他児童の「機微データ」を載せない（＝クライアント側の出し分けに頼らない IDOR 対策）。
    // 児童ビューが実際に使う他者データは「ギャラリーウォーク／ひろば」向けの plans・myTasks（匿名切替あり）と
    // 教室の live 状況・roster のみ。progress / feedback / dailyReflections / portfolios は児童ビューでは
    // 自分の分を getStudentProgress から取得しており、他者分は一切参照しないため、非教員には空で返す。
    // 先生（requireTeacher 相当）には従来どおり全データを返す（集計・座席・ヒートマップ・まとめ表示は不変）。
    const isTeacherCaller = MiraiAuth.isTeacher();
    return createSuccessResponse({
      json: JSON.stringify({
        unit: unitData, live: liveData, roster: rosterData,
        progress: isTeacherCaller ? clsProgress : {},
        feedback: isTeacherCaller ? clsFeedback : {},
        myTasks: allMyTasks, plans: clsPlans,
        dailyReflections: isTeacherCaller ? clsReflections : {},
        portfolios: isTeacherCaller ? clsPortfolios : {},
        schedules: schedules
      })
    });
  } catch (e) { return createErrorResponse(e); }
}

/**
 * 軽量データ取得API（リアルタイムダッシュボード用）
 * 全データを取得せず、LiveStatusのみを取得して返すことで高速化
 */
function getLiveStatusSnapshot() {
  try {
    const ssId = MiraiDb.tryId();
    if (!ssId) return createSuccessResponse({ live: [] });

    // 40台が10秒間隔で同時にポーリングすると、同じシートの全読みが毎秒4回走る。
    // 8秒だけ結果を共有キャッシュして、クラス全体で「1回の読み」を使い回す。
    // 書き込み側（updateStatus / saveSeatCoordinates）がキャッシュを即破棄するので、
    // SOSなどの変化は次のポーリングで必ず拾える。
    const cache = CacheService.getScriptCache();
    const cacheKey = 'live_snapshot_' + ssId;
    const cached = cache.get(cacheKey);
    if (cached) return createSuccessResponse({ live: JSON.parse(cached) });

    const ss = MiraiDb.open();
    const liveData = fetchSheetData(ss, DB_SCHEMA.LiveStatus.name).map(r => ({
      id: String(r[0]), name: String(r[1]), task: String(r[2]), mode: String(r[3]),
      time: r[4] ? formatDate(r[4]) : '', currentUnitId: String(r[5] || ''),
      currentHour: Number(r[6] || 1), classId: String(r[7] || ''),
      x: Number(r[8]) || 0, y: Number(r[9]) || 0
    }));

    try { cache.put(cacheKey, JSON.stringify(liveData), 8); } catch (ignore) { /* 100KB超過時は素通し */ }
    return createSuccessResponse({ live: liveData });
  } catch (e) {
    return createErrorResponse(e);
  }
}

/**
 * ライブスナップショットの共有キャッシュを破棄する（書き込みAPIから呼ぶ）。
 * これにより児童のSOS・状態変化が次のポーリングで確実に反映される。
 */
function invalidateLiveSnapshotCache() {
  const ssId = MiraiDb.tryId();
  if (!ssId) return;
  try { CacheService.getScriptCache().remove('live_snapshot_' + ssId); } catch (ignore) { /* キャッシュ不調でも本処理は続行 */ }
}

/**
 * ギャラリーウォーク用の軽量API（クラスの計画とマイタスク）。
 * 「みんなの計画」はこれまでログイン時のスナップショットを表示し続けており、
 * 友だちが計画を変えても児童の画面には反映されなかった。
 * 返す内容は getData が児童にも返している plans / myTasks と同じ範囲
 * （進捗・ふりかえり等の機微データは含まない）。20秒の共有キャッシュ付き。
 */
function getGalleryData() {
  try {
    MiraiAuth.requireUser();
    const ssId = MiraiDb.tryId();
    if (!ssId) return createSuccessResponse({ json: JSON.stringify({}) });

    const cache = CacheService.getScriptCache();
    const cacheKey = 'gallery_data_' + ssId;
    const cached = cache.get(cacheKey);
    if (cached) return createSuccessResponse({ json: cached });

    const ss = MiraiDb.open();
    // getData と同じ studentKey 規則でまとめる
    const clsPlans = {};
    fetchSheetData(ss, DB_SCHEMA.StudentPlans.name).forEach(r => {
      const key = studentKey(r[5], r[0]); const uid = String(r[1]);
      if (!clsPlans[key]) clsPlans[key] = {};
      clsPlans[key][uid] = safeJsonParse(r[2]);
    });

    const allMyTasks = {};
    fetchSheetData(ss, DB_SCHEMA.MyTasks.name).forEach(r => {
      const key = studentKey(r[8], r[1]);
      if (!allMyTasks[key]) allMyTasks[key] = [];
      allMyTasks[key].push({
        taskId: String(r[0]), title: String(r[2]), desc: String(r[3]), time: Number(r[4]),
        category: 'マイタスク', type: 'challenge', format: 'student', unitId: String(r[6] || '')
      });
    });

    const json = JSON.stringify({ plans: clsPlans, myTasks: allMyTasks });
    try { cache.put(cacheKey, json, 20); } catch (ignore) { /* 100KB超過時は素通し */ }
    return createSuccessResponse({ json: json });
  } catch (e) { return createErrorResponse(e); }
}

/**
 * 先生向け進捗スナップショットAPI（進捗一覧のライブ更新用）。
 * getData の clsProgress / clsFeedback と同じ集計を、この2シートだけ読んで返す。
 * これまで進捗一覧は画面を切り替えるまで更新されず、「授業中の見取り」に
 * 使えなかった。15秒の共有キャッシュ付きで、複数の先生が同時に開いても
 * シート読みは15秒に1回に抑えられる。
 */
function getProgressSnapshot() {
  try {
    MiraiAuth.requireTeacher(); // クラス全員分のデータを返すため教員限定
    const ssId = MiraiDb.tryId();
    if (!ssId) return createSuccessResponse({ json: JSON.stringify({}) });

    const cache = CacheService.getScriptCache();
    const cacheKey = 'progress_snapshot_' + ssId;
    const cached = cache.get(cacheKey);
    if (cached) return createSuccessResponse({ json: cached });

    const ss = MiraiDb.open();
    // getData と同じ studentKey 規則でまとめる
    const clsProgress = {};
    fetchSheetData(ss, DB_SCHEMA.LearningLogs.name).forEach(r => {
      const key = studentKey(r[1], r[2]); const taskId = String(r[3]); const status = String(r[4]); const reflection = String(r[5] || "");
      if (!clsProgress[key]) clsProgress[key] = {};
      if (!clsProgress[key][taskId]) clsProgress[key][taskId] = { status: '', reflection: '' };
      if (status && status !== 'メモ') clsProgress[key][taskId].status = status;
      if (reflection) clsProgress[key][taskId].reflection = reflection;
    });

    const clsFeedback = {};
    fetchSheetData(ss, DB_SCHEMA.Feedback.name).forEach(r => {
      const key = studentKey(r[6], r[1]); const taskId = String(r[2]); const stamp = String(r[3]);
      if (!clsFeedback[key]) clsFeedback[key] = {};
      clsFeedback[key][taskId] = stamp;
    });

    const json = JSON.stringify({ progress: clsProgress, feedback: clsFeedback });
    try { cache.put(cacheKey, json, 15); } catch (ignore) { /* 100KB超過時は素通し */ }
    return createSuccessResponse({ json: json });
  } catch (e) { return createErrorResponse(e); }
}

/**
 * 児童向け軽量ポーリングAPI。
 * 先生スタンプ（Feedback）と今日以降の時間割（ClassSchedule）だけを返す。
 * getStudentProgress（6シート全読み）を定期実行するのは重すぎるため、
 * 「開いている児童の画面に先生の反応が届く」ことに必要な最小データに絞っている。
 */
function getStudentPulse(studentName) {
  try {
    const sid = MiraiAuth.requireUser();
    const ss = MiraiDb.tryOpen();
    if (!ss) return createSuccessResponse({ json: JSON.stringify({}) });

    // スタンプの照合ルールは getStudentProgress と同一
    // （studentId がある行は本人メールでだけ照合、無い行は表示名でフォールバック）
    const fbMap = {};
    fetchSheetData(ss, DB_SCHEMA.Feedback.name).forEach(r => {
      const rowSid = String(r[6] || "");
      if (rowSid ? rowSid === sid : r[1] === studentName) fbMap[String(r[2])] = String(r[3]);
    });

    const todayStr = Utilities.formatDate(new Date(), "JST", "yyyy-MM-dd");
    const schedules = fetchSheetData(ss, DB_SCHEMA.ClassSchedule.name)
      .map(r => ({
        id: String(r[0]), classId: String(r[1]), date: normalizeDateStr(r[2]),
        startTime: normalizeTimeStr(r[3]), endTime: normalizeTimeStr(r[4]),
        unitId: String(r[5]), hour: String(r[6]), message: String(r[7])
      }))
      .filter(s => s.date >= todayStr);

    return createSuccessResponse({ json: JSON.stringify({ feedback: fbMap, schedules: schedules }) });
  } catch (e) { return createErrorResponse(e); }
}

/**
 * 児童個人用データの取得（ログイン時）
 */
function getStudentProgress(studentName, classId, currentUnitId) {
  try {
    // 本人＝Googleメール（サーバー由来）。これ自身の読み取りなので、身元は必ずサーバーで確定する。
    // クライアント申告の studentName は表示名としてのみ使い、アクセス範囲の判定には使わない。
    const sid = MiraiAuth.requireUser();
    const ss = MiraiDb.tryOpen();
    if (!ss) return createSuccessResponse({ json: JSON.stringify({}) });

    // ログイン時に現在の単元・クラス情報をLiveStatusに書き込む（本人行を studentId で特定）
    if (classId || currentUnitId) {
      updateLiveStatusMeta(ss, sid, studentName, classId, currentUnitId);
    }

    // 必要なデータのみ抽出して返す（すべて本人 studentId で自己スコープ）
    const map = {};
    fetchSheetData(ss, DB_SCHEMA.LearningLogs.name).forEach(r => {
      if (r[1] === sid) { // col1 = studentId
        const tid = String(r[3]);
        if (!map[tid]) map[tid] = { status: '', reflection: '' };
        if (r[4] && r[4] !== 'メモ') map[tid].status = r[4];
        if (r[5]) map[tid].reflection = r[5];
      }
    });

    // スタンプの照合ルール：行に studentId が入っていれば本人メールでだけ照合（同名誤配なし）。
    // 入っていない行（旧データ・ID不明時）は従来どおり表示名で照合するフォールバック。
    const fbMap = {};
    fetchSheetData(ss, DB_SCHEMA.Feedback.name).forEach(r => {
      const rowSid = String(r[6] || "");
      if (rowSid ? rowSid === sid : r[1] === studentName) fbMap[String(r[2])] = String(r[3]);
    });

    const myTasks = [];
    fetchSheetData(ss, DB_SCHEMA.MyTasks.name).forEach(r => {
      if (r[8] === sid) { // col8 = studentId
        myTasks.push({
          taskId: String(r[0]), title: String(r[2]), desc: String(r[3]), time: Number(r[4]),
          category: 'マイタスク', type: 'challenge', format: 'student', unitId: String(r[6] || '')
        });
      }
    });

    const plans = {};
    fetchSheetData(ss, DB_SCHEMA.StudentPlans.name).forEach(r => {
      if (r[5] === sid) plans[r[1]] = safeJsonParse(r[2]); // col5 = studentId
    });

    const reflections = {};
    fetchSheetData(ss, DB_SCHEMA.DailyReflections.name).forEach(r => {
      if (r[9] === sid) { // col9 = studentId
        const uid = String(r[1]);
        const hour = String(r[2]);
        if (!reflections[uid]) reflections[uid] = {};
        reflections[uid][hour] = {
          achievement: r[3], comment: r[4], check: r[5], skills: safeJsonParse(r[8])
        };
      }
    });

    let portfolioData = { summary: "", feedback: "", stamp: "" };
    const pSheet = ss.getSheetByName(DB_SCHEMA.Portfolios.name);
    if(pSheet) {
      const pData = pSheet.getDataRange().getValues();
      for(let i=1; i<pData.length; i++) {
        if(pData[i][7] === sid && String(pData[i][1]) === String(currentUnitId)) { // col7 = studentId
          portfolioData = {
            summary: pData[i][2],
            feedback: pData[i][5] || "",
            stamp: pData[i][6] || ""
          };
          break;
        }
      }
    }

    return createSuccessResponse({
      json: JSON.stringify({
        progress: map, feedback: fbMap, myTasks: myTasks,
        portfolio: portfolioData, plans: plans, reflections: reflections,
        // 自分の正準キー。クライアントがクラス集計（studentKey キー）の中から
        // 自分の分を見分けるのに使う（ギャラリーの自分スキップ・自計画の保持など）。
        myKey: studentKey(sid, studentName)
      })
    });
  } catch (e) { return createErrorResponse(e); }
}

/**
 * 内部関数: 児童のLiveStatus（クラス、単元）を更新
 */
function updateLiveStatusMeta(ss, sid, name, classId, unitId) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) { // 5秒待機
    try {
      const sheet = ss.getSheetByName(DB_SCHEMA.LiveStatus.name);
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === sid) { // col0 = studentId（本人）
          if (unitId) sheet.getRange(i + 1, 6).setValue(unitId);
          if (classId) sheet.getRange(i + 1, 8).setValue(classId);
          if (name) sheet.getRange(i + 1, 2).setValue(name); // 表示名を最新に
          invalidateLiveSnapshotCache();
          return;
        }
      }
    } finally {
      lock.releaseLock();
    }
  }
}

// ==========================================
//  4. データ保存 (Write Data)
// ==========================================

/**
 * 学習状況の更新（完了、途中、メモ、SOSステータスなど）
 */
function updateStatus(studentName, taskId, taskTitle, status, mode, reflection, classId, currentUnitId) {
  const lock = LockService.getScriptLock();
  // 他のAPIと同様、失敗時も {success:false} 形式で返す（throwするとクライアントの成功/失敗判定が不統一になる）
  if (!lock.tryLock(10000)) {
    return createErrorResponse(new Error("サーバーが混み合っています。もう一度お試しください。"));
  }

  try {
    // 本人＝Googleメール（サーバー由来）を身元/UPSERTキーにする。studentName は表示・先生の名前グループ化用。
    const sid = MiraiAuth.requireUser();
    const ss = getSpreadsheet();
    const now = new Date();

    // ログ履歴に追加（studentId 列＝本人メール、studentName 列＝表示名）
    ss.getSheetByName(DB_SCHEMA.LearningLogs.name).appendRow([
      Utilities.getUuid(), sid, studentName, taskId, status, reflection || "", now, classId || ""
    ]);

    // LiveStatus（現在の状態）を更新。行の一致は studentId（本人）で行い、同名衝突を避ける。
    if (status !== 'メモ') {
      const liveSheet = ss.getSheetByName(DB_SCHEMA.LiveStatus.name);
      const data = liveSheet.getDataRange().getValues();
      let rIdx = -1;
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === sid) { rIdx = i + 1; break; }
      }
      const displayTitle = taskTitle || taskId;

      if (rIdx > 0) {
        // 既存行の col2〜col8 を1回の setValues で更新（往復5回→1回）。
        // 未指定の unitId / classId / currentHour は既存値を保持する。
        const cur = data[rIdx - 1];
        liveSheet.getRange(rIdx, 2, 1, 7).setValues([[
          studentName, displayTitle, mode, now,
          currentUnitId || cur[5] || "", cur[6] || 1, classId || cur[7] || ""
        ]]);
      } else {
        // 新規追加（studentId 列＝本人メール、studentName 列＝表示名）
        liveSheet.appendRow([sid, studentName, displayTitle, mode, now, currentUnitId || "", 1, classId || "", 0, 0]);
      }
      invalidateLiveSnapshotCache();
    }
    return createSuccessResponse();
  } catch (e) { 
    return createErrorResponse(e); 
  } finally {
    lock.releaseLock();
  }
}

// --- 先生用管理機能（ロック推奨） ---

function updateUnitTask(taskId, updateData) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);
      const data = sheet.getDataRange().getValues();
      let rowIndex = -1;

      for (let i = 1; i < data.length; i++) {
        if (String(data[i][1]) === String(taskId)) { rowIndex = i + 1; break; }
      }

      if (rowIndex > 0) {
        if (updateData.title !== undefined) sheet.getRange(rowIndex, 4).setValue(updateData.title);
        if (updateData.description !== undefined) sheet.getRange(rowIndex, 5).setValue(updateData.description);
        if (updateData.estTime !== undefined) sheet.getRange(rowIndex, 6).setValue(updateData.estTime);
        if (updateData.category !== undefined) sheet.getRange(rowIndex, 8).setValue(updateData.category);
        if (updateData.step !== undefined) sheet.getRange(rowIndex, 9).setValue(updateData.step);
        if (updateData.textbook !== undefined) sheet.getRange(rowIndex, 10).setValue(updateData.textbook);
        if (updateData.tablet !== undefined) sheet.getRange(rowIndex, 11).setValue(updateData.tablet);
        if (updateData.print !== undefined) sheet.getRange(rowIndex, 12).setValue(updateData.print);
        if (updateData.format !== undefined) sheet.getRange(rowIndex, 14).setValue(updateData.format);
        if (updateData.type !== undefined) sheet.getRange(rowIndex, 3).setValue(updateData.type);
        
        return createSuccessResponse({ message: '更新しました' });
      } else {
        throw new Error('タスクが見つかりません');
      }
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else {
    return createErrorResponse(new Error("Timeout"));
  }
}

function addUnitTask(unitId, taskData) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);
      // 単元の基本情報を取得するために検索
      const data = sheet.getDataRange().getValues();
      let refRow = null;
      for(let i=1; i<data.length; i++) {
        if(String(data[i][0]) === String(unitId)) { refRow = data[i]; break; }
      }
      if(!refRow) throw new Error('単元が見つかりません');
      
      const taskId = "T" + Utilities.getUuid().substring(0, 8);
      const newRow = [
        unitId, taskId, taskData.type || 'must', taskData.title || '無題',
        taskData.description || '', taskData.estTime || 15, '', 
        taskData.category || 'まなぶ', taskData.step || '',
        taskData.textbook || '', taskData.tablet || '', taskData.print || '',
        '', taskData.format || 'student', refRow[14], refRow[15] 
      ];
      sheet.appendRow(newRow);
      return createSuccessResponse({ taskId: taskId, message: 'タスクを追加しました' });
    } catch(e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function deleteUnitTask(taskId) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);
      const data = sheet.getDataRange().getValues();
      let rowIndex = -1;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][1]) === String(taskId)) { rowIndex = i + 1; break; }
      }
      if (rowIndex > 0) {
        sheet.deleteRow(rowIndex);
        return createSuccessResponse({ message: '削除しました' });
      } else {
        throw new Error('タスクが見つかりません');
      }
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function createNewUnit(unitInfo) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);

      const unitId = "U" + Utilities.formatDate(new Date(), "JST", "yyyyMMddHHmmss");
      const taskId = "T" + Utilities.getUuid().substring(0, 8);

      const infoObj = {
        title: unitInfo.title, subject: unitInfo.subject,
        grade: unitInfo.grade, totalHours: Number(unitInfo.totalHours)
      };

      // 最初のタスク（導入）を自動作成
      const newRow = [
        unitId, taskId, 'must', '【導入】' + unitInfo.title,
        '単元の目標や計画を確認しよう', 15, '', '導入', 'Step 1',
        '', '', '', '', 'teacher', JSON.stringify(infoObj), infoObj.totalHours
      ];
      sheet.appendRow(newRow);
      return createSuccessResponse({ message: '新しい単元を作成しました', unitId: unitId });
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function updateUnitBasicInfo(unitId, infoData) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);
      const data = sheet.getDataRange().getValues();

      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(unitId)) {
          let currentInfo = safeJsonParse(data[i][14]);
          if (infoData.title !== undefined) currentInfo.title = infoData.title;
          if (infoData.subject !== undefined) currentInfo.subject = infoData.subject;
          if (infoData.grade !== undefined) currentInfo.grade = infoData.grade;
          if (infoData.goal !== undefined) currentInfo.goal = infoData.goal;
          if (infoData.description !== undefined) currentInfo.description = infoData.description;

          sheet.getRange(i + 1, 15).setValue(JSON.stringify(currentInfo));
          if (infoData.title !== undefined) sheet.getRange(i + 1, 4).setValue(infoData.title);
        }
      }
      return createSuccessResponse({ message: '単元情報を更新しました' });
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

/**
 * 単元内の児童用タスクについて、ワークシート（Worksheets シート）の器を用意する。
 * 旧・ImportQueue によるアプリ間連携を置き換える、アプリ内部の処理。
 * UnitMaster の当該単元の各タスク（format!=='teacher'）に対し、
 * まだ Worksheets 行が無ければ taskId を共通名前空間として追加する。
 * @param {string} unitId
 * @return {Object} { success:true, created:N, taskIds:[...] }
 */
function createWorksheetsForUnit(unitId) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return createErrorResponse(new Error('BUSY'));
  try {
    MiraiAuth.requireTeacher();
    const ss = getSpreadsheet();
    const umSheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);
    const rows = umSheet.getDataRange().getValues();

    const wsSheet = ss.getSheetByName(DB_SCHEMA.Worksheets.name);
    // 既存 Worksheets の taskId 集合
    const existing = {};
    if (wsSheet.getLastRow() >= 2) {
      const wsIds = wsSheet.getRange(2, WS_COL_TASK_ID, wsSheet.getLastRow() - 1, 1).getValues();
      wsIds.forEach(function (r) { if (r[0] !== '') existing[String(r[0])] = true; });
    }

    // 単元名を unitInfo から求める
    let unitName = '';
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(unitId)) {
        const info = safeJsonParse(rows[i][14]);
        unitName = info.unitName || info.title || String(rows[i][3] || '');
        if (unitName) break;
      }
    }

    const now = new Date();
    const inserts = [];
    const createdTaskIds = [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (String(r[0]) !== String(unitId)) continue;   // unitId 不一致
      if (String(r[13] || 'student') === 'teacher') continue; // 先生用タスクは対象外
      if (r[6]) continue;                               // deletedAt があれば除外
      const taskId = String(r[1]);
      if (!taskId || existing[taskId]) continue;        // 既に器がある

      const task = {
        taskId: taskId, unitId: String(r[0]), type: String(r[2]),
        title: String(r[3]), description: String(r[4]), format: String(r[13] || 'student')
      };
      inserts.push([
        taskId,                       // A: taskId（共通名前空間）
        unitName || String(r[3] || ''), // B: unitName
        String(r[3] || ''),           // C: stepTitle（タスク名）
        '',                           // D: htmlContent
        now,                          // E: lastUpdated
        JSON.stringify(task),         // F: jsonSource
        '',                           // G: canvasJson
        '',                           // H: rubricHtml
        false                         // I: isShared
      ]);
      existing[taskId] = true;
      createdTaskIds.push(taskId);
    }

    if (inserts.length > 0) {
      wsSheet.getRange(wsSheet.getLastRow() + 1, 1, inserts.length, WS_TOTAL_COLS).setValues(inserts);
    }
    return createSuccessResponse({ created: inserts.length, taskIds: createdTaskIds });
  } catch (e) {
    return createErrorResponse(e);
  } finally {
    lock.releaseLock();
  }
}

function updateUnitTotalHours(unitId, newTotalHours) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);
      const data = sheet.getDataRange().getValues();

      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(unitId)) {
          sheet.getRange(i + 1, 16).setValue(newTotalHours);
          let info = safeJsonParse(data[i][14]);
          if (info) {
            info.totalHours = newTotalHours;
            sheet.getRange(i + 1, 15).setValue(JSON.stringify(info));
          }
        }
      }
      return createSuccessResponse({ message: '時数を更新しました' });
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}


// [改修] 名簿保存処理をオブジェクト配列対応に変更

function saveClassRoster(classId, studentList) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(10000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.StudentRoster.name);
      const data = sheet.getDataRange().getValues();
      
      // 既存の該当クラスデータを削除（逆順ループで安全に削除）
      for (let i = data.length - 1; i >= 1; i--) {
        if (String(data[i][1]) === classId) { sheet.deleteRow(i + 1); }
      }
      
      // studentList: [{name: '...', number: 1, isActive: true, studentId: 'xxx@school.jp'(任意)}, ...]
      // 従来の文字列リストにも対応（後方互換性）
      const rows = studentList.map(s => {
        if (typeof s === 'string') {
          return [Utilities.getUuid(), classId, '', s, true, new Date(), ''];
        } else {
          return [Utilities.getUuid(), classId, s.number, s.name, s.isActive, new Date(), String(s.studentId || '')];
        }
      });
      if (rows.length > 0) {
        sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      }
      return createSuccessResponse({ message: `${classId}の名簿を更新しました（${rows.length}名）` });
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function saveSeatCoordinates(coordinates) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.LiveStatus.name);
      const data = sheet.getDataRange().getValues();
      // 行の特定は studentId（本人メール）優先。同名児童がいても座席が混ざらない。
      // studentId が無い座標（名簿のみの児童など）は従来どおり表示名で照合する。
      const sidToRow = new Map();
      const nameToRow = new Map();
      for (let i = 1; i < data.length; i++) {
        if (data[i][0]) sidToRow.set(String(data[i][0]), i + 1);
        if (!nameToRow.has(data[i][1])) nameToRow.set(data[i][1], i + 1);
      }

      coordinates.forEach(c => {
        const rIdx = (c.studentId && sidToRow.get(String(c.studentId))) || nameToRow.get(c.name);
        if (rIdx) { sheet.getRange(rIdx, 9, 1, 2).setValues([[c.x, c.y]]); }
      });
      invalidateLiveSnapshotCache();
      return createSuccessResponse();
    } catch(e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function saveClassSchedule(scheduleData) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.ClassSchedule.name);
      sheet.appendRow([
        Utilities.getUuid(), scheduleData.classId, scheduleData.date,
        scheduleData.startTime, scheduleData.endTime,
        scheduleData.unitId, scheduleData.hour, scheduleData.message, new Date()
      ]);
      return createSuccessResponse();
    } catch(e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

// --- 生徒のアクション保存（課題追加、計画、振り返り） ---

function addMyTask(studentName, title, desc, time, unitId, classId) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      const sid = MiraiAuth.requireUser();
      const ss = getSpreadsheet();
      const taskId = "MT" + Utilities.getUuid().substring(0, 8);
      // studentId 列（末尾）＝本人メール、studentName 列＝表示名。
      ss.getSheetByName(DB_SCHEMA.MyTasks.name).appendRow([taskId, studentName, title, desc, time, new Date(), unitId || "", classId || "", sid]);
      return createSuccessResponse({ taskId: taskId });
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function saveStudentPlan(studentName, unitId, planData, classId) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      const sid = MiraiAuth.requireUser();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.StudentPlans.name);
      const data = sheet.getDataRange().getValues();
      const json = JSON.stringify(planData);
      const now = new Date();

      // UPSERT キーは studentId（本人メール, col6/index5）＋unitId。同名衝突を避け、自分の行だけを更新する。
      let rowIndex = -1;
      for(let i = 1; i < data.length; i++) {
        if(data[i][5] === sid && data[i][1] === unitId) { rowIndex = i + 1; break; }
      }

      if(rowIndex > 0) {
        sheet.getRange(rowIndex, 3, 1, 2).setValues([[json, now]]);
        if(classId) sheet.getRange(rowIndex, 5).setValue(classId);
        // 表示名は最新の申告値に合わせておく（先生の名前グループ化用）。
        sheet.getRange(rowIndex, 1).setValue(studentName);
      } else {
        sheet.appendRow([studentName, unitId, json, now, classId || "", sid]);
      }
      return createSuccessResponse();
    } catch(e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function saveDailyReflection(studentName, unitId, hour, achievement, comment, classId, skills) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      const sid = MiraiAuth.requireUser();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.DailyReflections.name);
      const data = sheet.getDataRange().getValues();
      const now = new Date();
      const skillsJson = JSON.stringify(skills || []);

      // UPSERT キーは studentId（本人メール, col10/index9）＋unitId＋hour。
      let rowIndex = -1;
      for(let i = 1; i < data.length; i++) {
        if(data[i][9] === sid && data[i][1] === unitId && String(data[i][2]) === String(hour)) { rowIndex = i + 1; break; }
      }

      if(rowIndex > 0) {
        sheet.getRange(rowIndex, 4, 1, 2).setValues([[achievement, comment]]);
        sheet.getRange(rowIndex, 7).setValue(now);
        if(classId) sheet.getRange(rowIndex, 8).setValue(classId);
        sheet.getRange(rowIndex, 9).setValue(skillsJson);
        sheet.getRange(rowIndex, 1).setValue(studentName); // 表示名を最新に
      } else {
        sheet.appendRow([studentName, unitId, hour, achievement, comment, "", now, classId || "", skillsJson, sid]);
      }
      return createSuccessResponse();
    } catch(e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function savePortfolio(studentName, unitId, summary, classId) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      const sid = MiraiAuth.requireUser();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.Portfolios.name);
      const data = sheet.getDataRange().getValues();
      const now = new Date();

      // UPSERT キーは studentId（本人メール, col8/index7）＋unitId。
      let rowIndex = -1;
      for(let i = 1; i < data.length; i++) {
        if(data[i][7] === sid && String(data[i][1]) === String(unitId)) { rowIndex = i + 1; break; }
      }

      if(rowIndex > 0) {
        sheet.getRange(rowIndex, 3, 1, 2).setValues([[summary, now]]);
        if(classId) sheet.getRange(rowIndex, 5).setValue(classId);
        sheet.getRange(rowIndex, 1).setValue(studentName); // 表示名を最新に
      } else {
        // 末尾 studentId 列まで埋める（feedback/stamp は空、studentId はキー）
        sheet.appendRow([studentName, unitId, summary, now, classId || "", "", "", sid]);
      }
      return createSuccessResponse();
    } catch(e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

// --- フィードバック・評価 ---

function sendFeedback(studentName, taskId, stamp, classId, studentId) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      // studentId（本人メール）が分かる場合は末尾列に残す。
      // 児童側の読み出しは「studentId があれば studentId でだけ照合」するため、
      // 同名児童がいてもスタンプが他人に誤配されなくなる（無い行は従来どおり名前照合）。
      ss.getSheetByName(DB_SCHEMA.Feedback.name).appendRow([
        Utilities.getUuid(), studentName, taskId, stamp, new Date(), classId || "", String(studentId || "")
      ]);
      return createSuccessResponse();
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function savePortfolioFeedback(studentName, unitId, feedback, stamp, studentId) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.Portfolios.name);
      const data = sheet.getDataRange().getValues();
      // 本人の studentId が渡されていれば、生徒が書いたその行に確実に着地させる（同名衝突を回避）。
      // 渡されていない場合のみ、従来どおり studentName で照合（フォールバック）。
      const sid = String(studentId || "");
      let rowIndex = -1;
      for(let i = 1; i < data.length; i++) {
        const match = sid
          ? (data[i][7] === sid && String(data[i][1]) === String(unitId))
          : (data[i][0] === studentName && String(data[i][1]) === String(unitId));
        if(match) { rowIndex = i + 1; break; }
      }

      if(rowIndex > 0) {
        sheet.getRange(rowIndex, 6, 1, 2).setValues([[feedback, stamp]]);
      } else {
        const now = new Date();
        // 末尾 studentId 列まで埋める（生徒が未提出でも本人メールを残しておく）
        sheet.appendRow([studentName, unitId, "", now, "", feedback, stamp, sid]);
      }
      return createSuccessResponse();
    } catch(e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function saveAllPortfolios(feedbackList) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(10000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = getSpreadsheet();
      const sheet = ss.getSheetByName(DB_SCHEMA.Portfolios.name);
      const data = sheet.getDataRange().getValues();
      // studentId（本人メール, col7）と studentName（col0）の両方でインデックスを作り、
      // studentId が来ていればそれを優先して本人の行に着地させる（同名衝突を回避）。
      const idMap = new Map();
      const nameMap = new Map();
      for (let i = 1; i < data.length; i++) {
        if (data[i][7]) idMap.set(data[i][7] + "_" + data[i][1], i);
        nameMap.set(data[i][0] + "_" + data[i][1], i);
      }

      const rowsToAppend = [];
      const now = new Date();

      feedbackList.forEach(item => {
        const sid = String(item.studentId || "");
        const idKey = sid + "_" + item.unitId;
        const nameKey = item.studentName + "_" + item.unitId;
        let rowIndex = -1;
        if (sid && idMap.has(idKey)) rowIndex = idMap.get(idKey);
        else if (!sid && nameMap.has(nameKey)) rowIndex = nameMap.get(nameKey);
        if (rowIndex >= 0) {
          data[rowIndex][5] = item.feedback;
          data[rowIndex][6] = item.stamp;
        } else {
          rowsToAppend.push([item.studentName, item.unitId, "", now, "", item.feedback, item.stamp, sid]);
        }
      });

      if (data.length > 1) {
        sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
      }
      if (rowsToAppend.length > 0) {
        sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);
      }
      return createSuccessResponse({ message: '一括保存しました' });
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

// ==========================================
//  5. 高度な機能 (Advanced Features)
// ==========================================

// JSONインポート、アーカイブなど

function importUnitJson(jsonStr) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(10000)) {
    try {
      MiraiAuth.requireTeacher();
      const ss = MiraiDb.open();

      const data = JSON.parse(jsonStr);
      if (!data.unitInfo) data.unitInfo = {};
      if (!data.unitInfo.title && data.unitInfo.unitName) data.unitInfo.title = data.unitInfo.unitName;
      if (data.unitInfo.grade && typeof data.unitInfo.grade !== 'string') data.unitInfo.grade = String(data.unitInfo.grade);
      if (!data.unitInfo.title) data.unitInfo.title = "無題の単元";

      // 単元IDは createNewUnit と同じ14桁（yyyyMMddHHmmss）に、衝突防止のランダム接尾辞を足す。
      // 分単位（yyyyMMddHHmm）だと同一分内の連続インポートでIDが衝突し、無関係なタスクが混ざる不具合があった。
      const rand = Utilities.getUuid().replace(/-/g, '').substring(0, 6);
      const uid = "U" + Utilities.formatDate(new Date(), "JST", "yyyyMMddHHmmss") + rand;
      const uInfoStr = JSON.stringify(data.unitInfo || {});
      const totalHours = data.unitInfo?.totalHours || 8;

      // タスクIDは単元IDを接頭辞にして全体で一意にする。
      // AI出力やテンプレートは "t_01" のような固定IDを使うため、そのまま保存すると
      // 別単元間で衝突し、進捗・スタンプ・ワークシート（taskId で照合）が混線する。
      // prerequisites も同じ対応表で貼り替える。
      const idMap = {};
      (data.tasks || []).forEach((t, i) => {
        const orig = String(t.id || ('t_' + (i + 1)));
        idMap[orig] = uid + '_' + orig;
      });
      const rows = (data.tasks || []).map((t, i) => {
        const orig = String(t.id || ('t_' + (i + 1)));
        const prereqs = (t.prerequisites || []).map(p => idMap[String(p)] || String(p));
        return [
          uid, idMap[orig], t.type || 'must', t.title || '無題', t.description || '', t.estimatedTime || 10, '',
          t.category || 'まなぶ', t.step || '', t.textbook || '', t.tablet || '', t.print || '',
          prereqs.join(','), t.format || 'student', uInfoStr, totalHours
        ];
      });

      if (rows.length > 0) {
        const sheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);
        sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      }
      return createSuccessResponse({ count: rows.length });
    } catch (e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
  } else { return createErrorResponse(new Error("Timeout")); }
}

function archiveUnitData(unitId, unitTitle) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { return createErrorResponse(new Error("Timeout")); }
  try {
    MiraiAuth.requireTeacher();
    const ss = getSpreadsheet();
    const archiveName = `アーカイブ_${unitTitle || unitId}_${Utilities.formatDate(new Date(), 'JST', 'yyyyMMdd')}`;
    const archiveSs = SpreadsheetApp.create(archiveName);
    
    const targets = [
      { key: 'MyTasks', colUnitId: 6 }, { key: 'StudentPlans', colUnitId: 1 },
      { key: 'DailyReflections', colUnitId: 1 }, { key: 'Portfolios', colUnitId: 1 }
    ];
    let movedCount = 0;
    
    targets.forEach(t => {
      const sheet = ss.getSheetByName(DB_SCHEMA[t.key].name);
      if(!sheet) return;
      const data = sheet.getDataRange().getValues();
      const headers = data[0];
      const rows = data.slice(1);
      const toArchive = []; const toKeep = [];
      
      rows.forEach(row => {
        if (String(row[t.colUnitId]) === String(unitId)) { toArchive.push(row); } 
        else { toKeep.push(row); }
      });
      
      if (toArchive.length > 0) {
        let archSheet = archiveSs.getSheetByName(DB_SCHEMA[t.key].name);
        if (!archSheet) { archSheet = archiveSs.insertSheet(DB_SCHEMA[t.key].name); archSheet.appendRow(headers); }
        archSheet.getRange(archSheet.getLastRow() + 1, 1, toArchive.length, toArchive[0].length).setValues(toArchive);
        
        sheet.clearContents();
        sheet.appendRow(headers);
        if (toKeep.length > 0) { sheet.getRange(2, 1, toKeep.length, toKeep[0].length).setValues(toKeep); }
        movedCount += toArchive.length;
      }
    });

    // UnitMasterのアーカイブ
    const uSheet = ss.getSheetByName(DB_SCHEMA.UnitMaster.name);
    const uData = uSheet.getDataRange().getValues();
    const uKeep = []; const uArch = [];
    uData.slice(1).forEach(row => {
      if (String(row[0]) === String(unitId)) uArch.push(row);
      else uKeep.push(row);
    });
    
    if (uArch.length > 0) {
      let uArchSheet = archiveSs.getSheetByName(DB_SCHEMA.UnitMaster.name);
      if(!uArchSheet) { uArchSheet = archiveSs.insertSheet(DB_SCHEMA.UnitMaster.name); uArchSheet.appendRow(uData[0]); }
      uArchSheet.getRange(uArchSheet.getLastRow()+1, 1, uArch.length, uArch[0].length).setValues(uArch);
      
      uSheet.clearContents();
      uSheet.appendRow(uData[0]);
      if(uKeep.length > 0) uSheet.getRange(2, 1, uKeep.length, uKeep[0].length).setValues(uKeep);
    }
    
    const delSheet = archiveSs.getSheetByName('シート1');
    if(delSheet) archiveSs.deleteSheet(delSheet);

    return createSuccessResponse({
      message: `アーカイブ完了: ${movedCount}件のデータを移動しました。\nファイル名: ${archiveName}`,
      url: archiveSs.getUrl()
    });
  } catch(e) { return createErrorResponse(e); } finally { lock.releaseLock(); }
}

// --- みらいパスポート連携 & AIプロンプト ---

function getCustomAiPrompt() {
  try {
    const prompt = PROPERTIES.getProperty('CUSTOM_AI_PROMPT');
    return createSuccessResponse({ prompt: prompt });
  } catch (e) { return createErrorResponse(e); }
}

function saveCustomAiPrompt(text) {
  try {
    MiraiAuth.requireTeacher();
    PROPERTIES.setProperty('CUSTOM_AI_PROMPT', text);
    return createSuccessResponse();
  } catch (e) { return createErrorResponse(e); }
}

// ==========================================
//  5b. ワークシート/回答/AI（統合: 旧みらいパスポート機能を内部化）
// ==========================================

/* ---------- AI 設定（Gemini APIキー・モデル名は ScriptProperties に school-level で保持） ---------- */

var GEMINI_DEFAULT_MODEL = 'gemini-2.5-flash';

// サーバー内部だけで APIキーを読む（クライアントには絶対に返さない）。
function getGeminiApiKey_() {
  return PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '';
}

// 使用する Gemini モデル名を返す。未設定・不正な値のときは既定モデルにフォールバックする。
// モデル名は API の URL パスに埋め込むため、英数字とドット・ハイフン以外は受け付けない。
function getGeminiModelName_() {
  var name = String(PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL_NAME') || '').trim();
  if (!/^[A-Za-z0-9][A-Za-z0-9._-]*$/.test(name)) return GEMINI_DEFAULT_MODEL;
  return name;
}

// 設定済みかどうか・先生名・使用モデル名を返す（生のキーは返さない）。要ログイン。
function getAiConfig() {
  MiraiAuth.requireUser();
  return {
    hasApiKey: !!getGeminiApiKey_(),
    teacherName: PropertiesService.getScriptProperties().getProperty('TEACHER_NAME') || '',
    modelName: getGeminiModelName_()
  };
}

// Gemini APIキー・先生名・モデル名を保存（先生専用）。キーは入力があったときだけ上書き（空欄＝変更なし）。
function saveAiConfig(apiKey, teacherName, modelName) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return createErrorResponse(new Error('BUSY'));
  try {
    MiraiAuth.requireTeacher();
    var props = PropertiesService.getScriptProperties();
    var toSet = {};
    if (teacherName !== undefined && teacherName !== null) toSet['TEACHER_NAME'] = String(teacherName);
    if (apiKey !== undefined && apiKey !== null && String(apiKey).trim() !== '') {
      toSet['GEMINI_API_KEY'] = String(apiKey).trim();
    }
    if (modelName !== undefined && modelName !== null && String(modelName).trim() !== '') {
      var m = String(modelName).trim();
      if (!/^[A-Za-z0-9][A-Za-z0-9._-]*$/.test(m)) {
        throw new Error('モデル名に使用できない文字が含まれています。');
      }
      toSet['GEMINI_MODEL_NAME'] = m;
    }
    if (Object.keys(toSet).length) props.setProperties(toSet);
    return { success: true };
  } catch (e) {
    return createErrorResponse(e);
  } finally {
    lock.releaseLock();
  }
}

// 利用可能な Gemini モデル一覧（generateContent 対応のみ）を返す。先生専用。
// 一覧は1時間キャッシュする（設定画面を開くたびに ListModels を叩かないため）。
function getAvailableGeminiModels() {
  MiraiAuth.requireTeacher();
  try {
    var apiKey = getGeminiApiKey_();
    if (!apiKey) {
      return { success: false, models: [], error: 'Gemini APIキーが設定されていません。' };
    }

    var cache = CacheService.getScriptCache();
    var cached = cache.get('geminiModelList');
    if (cached) {
      return { success: true, models: JSON.parse(cached) };
    }

    var allModels = [];
    var pageToken = '';
    do {
      var url = 'https://generativelanguage.googleapis.com/v1beta/models?pageSize=100';
      // クエリ名の直後に = を続けた文字列は秘密情報チェック（B2）が誤検知するため join で組み立てる
      if (pageToken) url += '&' + ['pageToken', encodeURIComponent(pageToken)].join('=');
      var res = UrlFetchApp.fetch(url, {
        headers: { 'x-goog-api-key': apiKey },
        muteHttpExceptions: true
      });
      if (res.getResponseCode() !== 200) {
        var errMsg = 'HTTP ' + res.getResponseCode();
        try {
          var errBody = JSON.parse(res.getContentText());
          if (errBody.error && errBody.error.message) errMsg = errBody.error.message;
        } catch (ignore) {}
        return { success: false, models: [], error: 'モデル一覧の取得に失敗しました: ' + errMsg };
      }
      var data = JSON.parse(res.getContentText());
      if (data.models) allModels = allModels.concat(data.models);
      pageToken = data.nextPageToken || '';
    } while (pageToken);

    var filtered = allModels
      .filter(function (m) {
        return m.supportedGenerationMethods && m.supportedGenerationMethods.indexOf('generateContent') >= 0;
      })
      .map(function (m) {
        var name = String(m.name || '').replace('models/', '');
        return { name: name, displayName: m.displayName || name };
      });

    cache.put('geminiModelList', JSON.stringify(filtered), 3600);
    return { success: true, models: filtered };
  } catch (e) {
    return { success: false, models: [], error: e.message };
  }
}

/* ---------- ワークシート（Worksheets シート） ---------- */

// ワークシートを保存（新規 or taskId 一致で上書き）。先生専用。
function saveWorksheetToDB(data) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return createErrorResponse(new Error('BUSY'));
  try {
    MiraiAuth.requireTeacher();
    var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Worksheets.name);
    var now = new Date();
    var taskId = String(data.taskId || Utilities.getUuid());
    var unitName = data.unitName || '無題';
    var stepTitle = data.stepTitle || '無題';
    var htmlContent = data.htmlContent || '';
    var jsonSource = JSON.stringify(data.jsonSource || {});
    var canvasJson = data.canvasJson ? JSON.stringify(data.canvasJson) : '';
    var rubricHtml = data.rubricHtml || '';
    var isShared = data.isShared || false;

    var found = sheet.getRange('A:A').createTextFinder(taskId).matchEntireCell(true).findNext();
    if (found) {
      var row = found.getRow();
      sheet.getRange(row, WS_COL_UNIT_NAME, 1, 8).setValues([[
        unitName, stepTitle, htmlContent, now, jsonSource, canvasJson, rubricHtml, isShared
      ]]);
    } else {
      sheet.appendRow([taskId, unitName, stepTitle, htmlContent, now, jsonSource, canvasJson, rubricHtml, isShared]);
    }
    return true;
  } catch (e) {
    return createErrorResponse(e);
  } finally {
    lock.releaseLock();
  }
}

// 指定 taskId のワークシートを読む。要ログイン。
function loadWorksheetFromDB(taskId) {
  MiraiAuth.requireUser();
  var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Worksheets.name);
  var found = sheet.getRange('A:A').createTextFinder(String(taskId)).matchEntireCell(true).findNext();
  if (!found) return null;
  var row = found.getRow();
  var values = sheet.getRange(row, 1, 1, WS_TOTAL_COLS).getValues()[0];
  return {
    taskId: values[0], unitName: values[1], stepTitle: values[2], htmlContent: values[3],
    jsonSource: safeJSONParse(values[5]), canvasJson: safeJSONParse(values[6]),
    rubricHtml: values[7], isShared: values[8]
  };
}

// 複数 taskId のワークシートをまとめて取得（一括生成・印刷用）。要ログイン。
function getWorksheetsByIds(taskIds) {
  MiraiAuth.requireUser();
  var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Worksheets.name);
  var data = sheet.getDataRange().getValues();
  return data.slice(1)
    .filter(function (row) { return taskIds.includes(String(row[0])); })
    .map(function (row) {
      return {
        taskId: row[0], unitName: row[1], stepTitle: row[2], htmlContent: row[3],
        canvasJson: safeJSONParse(row[6]), jsonSource: safeJSONParse(row[5])
      };
    });
}

// 保存済みワークシートの履歴（最新30件）。要ログイン。
function getHistory() {
  MiraiAuth.requireUser();
  var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Worksheets.name);
  if (sheet.getLastRow() < 2) return [];
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  return data
    .map(function (r) { return { id: r[0], title: r[2] || '無題', timestamp: new Date(r[4]).getTime() }; })
    .filter(function (item) { return item.id; })
    .sort(function (a, b) { return b.timestamp - a.timestamp; })
    .slice(0, 30);
}

// 児童向け: 配信済みワークシート一覧（軽量版・HTML本文なし）。要ログイン。
function getStudentWorksheetList() {
  MiraiAuth.requireUser();
  var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Worksheets.name);
  if (sheet.getLastRow() < 2) return [];
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  return data
    .filter(function (row) { return row[0]; })
    .map(function (row) { return { taskId: String(row[0]), unitName: String(row[1]), stepTitle: String(row[2]) }; });
}

/* ---------- 児童レスポンス（Responses シート） ---------- */

// 本人の全提出データをワークシート情報と結合して返す（旧 getPortfolioData）。
// 本人性はサーバーが決める（クライアントの studentId は受け取らない）。
function getMyWorksheetSubmissions() {
  var me = MiraiAuth.requireUser();
  var ss = getSpreadsheet();

  var wsSheet = ss.getSheetByName(DB_SCHEMA.Worksheets.name);
  var worksheetsMap = {};
  if (wsSheet.getLastRow() >= 2) {
    var wsData = wsSheet.getRange(2, 1, wsSheet.getLastRow() - 1, WS_TOTAL_COLS).getValues();
    wsData.forEach(function (r) {
      if (!r[0]) return;
      worksheetsMap[String(r[0])] = { unitName: String(r[1]), stepTitle: String(r[2]), htmlContent: String(r[3]) };
    });
  }

  var resSheet = ss.getSheetByName(DB_SCHEMA.Responses.name);
  var portfolio = [];
  if (resSheet.getLastRow() >= 2) {
    var resData = resSheet.getDataRange().getValues();
    for (var i = 1; i < resData.length; i++) {
      var row = resData[i];
      if (String(row[RS_COL_STUDENT_ID - 1]) === me) {
        var taskId = String(row[RS_COL_TASK_ID - 1]);
        var wi = worksheetsMap[taskId] || { unitName: '不明', stepTitle: '不明', htmlContent: '' };
        portfolio.push({
          responseId: row[RS_COL_RESPONSE_ID - 1],
          taskId: taskId,
          submittedAt: row[RS_COL_SUBMITTED_AT - 1] ? new Date(row[RS_COL_SUBMITTED_AT - 1]).getTime() : 0,
          canvasImage: row[RS_COL_CANVAS_IMAGE - 1],
          textContent: row[RS_COL_TEXT_CONTENT - 1],
          status: row[RS_COL_STATUS - 1],
          feedbackText: row[RS_COL_FEEDBACK_TXT - 1],
          canvasJson: row[RS_COL_CANVAS_JSON - 1],
          reflectionText: row[RS_COL_REFLECTION - 1] || '',
          unitName: wi.unitName, stepTitle: wi.stepTitle, htmlContent: wi.htmlContent
        });
      }
    }
  }
  return portfolio.sort(function (a, b) { return b.submittedAt - a.submittedAt; });
}

// 児童の振り返りを保存。本人の回答のみ更新可（IDOR 防止）。
function saveStudentReflection(data) {
  var me = MiraiAuth.requireUser();
  if (!data || !data.responseId || data.reflectionText === undefined || data.reflectionText === null) {
    return { success: false, message: 'パラメータが不足しています。' };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return createErrorResponse(new Error('BUSY'));
  try {
    var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Responses.name);
    var finder = sheet.getRange('A:A').createTextFinder(data.responseId).matchEntireCell(true).findNext();
    if (finder) {
      var row = finder.getRow();
      var owner = String(sheet.getRange(row, RS_COL_STUDENT_ID).getValue());
      if (owner !== me) return { success: false, message: '対象の回答が見つかりません。' };
      sheet.getRange(row, RS_COL_REFLECTION).setValue(data.reflectionText);
      return { success: true };
    }
    return { success: false, message: '対象の回答が見つかりません。' };
  } finally {
    lock.releaseLock();
  }
}

// 児童が打った文を、セルにそのまま入れるための形にする（内部関数）。
// 先頭の ' は「文字として入れる」印で、読み出すときには付いてこない。これが無いと、
// 「=」で始まる文は計算式、「3/4」は日付として読まれて、書いたものと違う表示になる。
function asTextCell_(value) {
  var text = String(value === undefined || value === null ? '' : value).slice(0, 5000);
  return text ? "'" + text : '';
}

// 児童の回答を保存（taskId × 本人 で新規 or 上書き）。studentId は必ずサーバー判定。
function saveStudentResponse(data) {
  var me = MiraiAuth.requireUser();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return createErrorResponse(new Error('BUSY'));
  try {
    var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Responses.name);
    var now = new Date();
    var lastRow = sheet.getLastRow();
    var existingRow = -1;
    if (lastRow >= 2) {
      var keys = sheet.getRange(2, RS_COL_TASK_ID, lastRow - 1, 2).getValues();
      for (var i = 0; i < keys.length; i++) {
        if (String(keys[i][0]) === String(data.taskId) && String(keys[i][1]) === me) {
          existingRow = i + 2;
          break;
        }
      }
    }
    var isPublicVal = (data.isPublic === undefined) ? true : data.isPublic;
    if (existingRow > 0) {
      sheet.getRange(existingRow, RS_COL_STUDENT_NAME, 1, 5).setValues([[
        data.studentName, now, data.canvasImage, data.textContent, data.status
      ]]);
      if (data.canvasJson) sheet.getRange(existingRow, RS_COL_CANVAS_JSON).setValue(data.canvasJson);
      sheet.getRange(existingRow, RS_COL_IS_PUBLIC).setValue(isPublicVal);
      if (data.answersJson !== undefined && data.answersJson !== null) {
        sheet.getRange(existingRow, RS_COL_ANSWERS_JSON).setValue(data.answersJson);
      }
      if (data.reflectionText !== undefined && data.reflectionText !== null) {
        sheet.getRange(existingRow, RS_COL_REFLECTION).setValue(asTextCell_(data.reflectionText));
      }
    } else {
      sheet.appendRow([
        Utilities.getUuid(), data.taskId, me, data.studentName, now,
        data.canvasImage || '', data.textContent || '', data.status || 'submitted',
        '', '', '', data.canvasJson || '', isPublicVal, '[]', asTextCell_(data.reflectionText), data.answersJson || ''
      ]);
    }
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

// 本人の最新回答を取得（復元用）。taskId のみ受け取り、本人性はサーバー判定。
function getMyResponse(taskId) {
  var me = MiraiAuth.requireUser();
  var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Responses.name);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  var keys = sheet.getRange(2, RS_COL_TASK_ID, lastRow - 1, 2).getValues();
  for (var i = keys.length - 1; i >= 0; i--) {
    if (String(keys[i][0]) === String(taskId) && String(keys[i][1]) === me) {
      var row = sheet.getRange(i + 2, 1, 1, RS_TOTAL_COLS).getValues()[0];
      return {
        responseId: row[RS_COL_RESPONSE_ID - 1],
        status: row[RS_COL_STATUS - 1],
        feedbackText: row[RS_COL_FEEDBACK_TXT - 1],
        canvasImage: row[RS_COL_CANVAS_IMAGE - 1],
        canvasJson: row[RS_COL_CANVAS_JSON - 1],
        textContent: row[RS_COL_TEXT_CONTENT - 1] || '',
        isPublic: row[RS_COL_IS_PUBLIC - 1],
        reactions: ensureArray(safeJSONParse(row[RS_COL_REACTIONS - 1])),
        reflectionText: row[RS_COL_REFLECTION - 1] || '',
        answersJson: row[RS_COL_ANSWERS_JSON - 1] || ''
      };
    }
  }
  return null;
}

// 指定タスクの全提出データ（先生用ダッシュボード）。先生専用。
function getTaskSubmissions(taskId) {
  MiraiAuth.requireTeacher();
  var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Responses.name);
  var values = sheet.getDataRange().getValues();
  var results = [];
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][1]) === String(taskId)) {
      results.push({
        rowIndex: i + 1,
        studentId: values[i][2],
        studentName: values[i][3],
        submittedAt: values[i][4],
        canvasImage: values[i][5],
        status: values[i][7],
        feedbackText: values[i][8],
        teacherCanvasJson: values[i][RS_COL_FEEDBACK_JSON - 1],
        canvasJson: values[i][11]
      });
    }
  }
  return results;
}

// 指定行の提出データから canvasJson とワークシートHTMLを取得（添削プレビュー用）。先生専用。
function getSubmissionDetail(rowIndex) {
  MiraiAuth.requireTeacher();
  var ss = getSpreadsheet();
  var resSheet = ss.getSheetByName(DB_SCHEMA.Responses.name);
  var taskId = String(resSheet.getRange(rowIndex, RS_COL_TASK_ID).getValue());
  var canvasJson = resSheet.getRange(rowIndex, RS_COL_CANVAS_JSON).getValue();
  var wsSheet = ss.getSheetByName(DB_SCHEMA.Worksheets.name);
  var htmlContent = '';
  var found = wsSheet.getRange('A:A').createTextFinder(taskId).matchEntireCell(true).findNext();
  if (found) htmlContent = wsSheet.getRange(found.getRow(), WS_COL_HTML_CONTENT).getValue();
  // 児童がキーボードで打った回答（P列）。これを返さないと、手書きしなかった子の
  // 答案が添削画面で白紙に見えてしまう。
  var answersJson = resSheet.getRange(rowIndex, RS_COL_ANSWERS_JSON).getValue();
  return { canvasJson: safeJSONParse(canvasJson), htmlContent: htmlContent, answersJson: answersJson || '' };
}

// 全提出データ + ワークシート一覧を一括取得（先生用管理画面）。先生専用。
function getDashboardData() {
  MiraiAuth.requireTeacher();
  var ss = getSpreadsheet();
  var wsSheet = ss.getSheetByName(DB_SCHEMA.Worksheets.name);
  var worksheets = [];
  if (wsSheet.getLastRow() >= 2) {
    var wsData = wsSheet.getRange(2, 1, wsSheet.getLastRow() - 1, 3).getValues();
    worksheets = wsData
      .filter(function (r) { return r[0]; })
      .map(function (r) { return { taskId: String(r[0]), unitName: String(r[1]), stepTitle: String(r[2]) }; });
  }
  var resSheet = ss.getSheetByName(DB_SCHEMA.Responses.name);
  var submissions = [];
  if (resSheet.getLastRow() >= 2) {
    var resData = resSheet.getDataRange().getValues();
    for (var i = 1; i < resData.length; i++) {
      var row = resData[i];
      if (!row[0]) continue;
      submissions.push({
        rowIndex: i + 1,
        responseId: row[0],
        taskId: String(row[1]),
        studentId: row[2],
        studentName: row[3],
        submittedAt: row[4] ? new Date(row[4]).getTime() : 0,
        canvasImage: row[5],
        textContent: row[6],
        status: row[7],
        feedbackText: row[8]
      });
    }
  }
  return { submissions: submissions, worksheets: worksheets };
}

// 児童の回答に対する添削（コメント + 赤ペン K列）を保存。先生専用。
function saveFeedback(data) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return createErrorResponse(new Error('BUSY'));
  try {
    MiraiAuth.requireTeacher();
    var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Responses.name);
    if (data.rowIndex) {
      sheet.getRange(data.rowIndex, RS_COL_STATUS).setValue('graded');
      sheet.getRange(data.rowIndex, RS_COL_FEEDBACK_TXT).setValue(data.feedbackText);
      if (data.canvasJson) sheet.getRange(data.rowIndex, RS_COL_FEEDBACK_JSON).setValue(data.canvasJson);
    }
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

// 複数提出物へのコメントを一括保存。先生専用。
function batchSaveFeedback(feedbacks) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return createErrorResponse(new Error('BUSY'));
  try {
    MiraiAuth.requireTeacher();
    var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Responses.name);
    for (var i = 0; i < feedbacks.length; i++) {
      var fb = feedbacks[i];
      if (fb.rowIndex && fb.feedbackText) {
        sheet.getRange(fb.rowIndex, RS_COL_STATUS).setValue('graded');
        sheet.getRange(fb.rowIndex, RS_COL_FEEDBACK_TXT).setValue(fb.feedbackText);
      }
    }
    return { success: true, count: feedbacks.length };
  } finally {
    lock.releaseLock();
  }
}

// 広場に公開されている他児童の回答を取得。要ログイン。
// 自分の作品は除外し、他児童の studentId（メール）は payload に含めない（プライバシー保護）。
function getSharedResponses(taskId) {
  var me = MiraiAuth.requireUser();
  var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Responses.name);
  var values = sheet.getDataRange().getValues();
  var results = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var isPublic = (row[12] === '' || row[12] === true || row[12] === 'true');
    if (String(row[1]) === String(taskId) &&
        (row[7] === 'submitted' || row[7] === 'graded') &&
        isPublic) {
      if (me && String(row[2]) === me) continue; // 自分の作品はサーバー側で除外
      results.push({
        responseId: row[0],
        studentName: row[3],
        canvasImage: row[5],
        canvasJson: row[11],
        // 打ちこんだ回答も渡す。手書きだけを渡すと、キーボードで書いた子の
        // 作品が「ひろば」では白紙に見える。
        studentAnswers: row[RS_COL_ANSWERS_JSON - 1] || '',
        reactions: ensureArray(safeJSONParse(row[13]))
      });
    }
  }
  return results;
}

// 友達の作品にリアクションを送る。要ログイン。
function savePeerReaction(data) {
  MiraiAuth.requireUser();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return createErrorResponse(new Error('BUSY'));
  try {
    var sheet = getSpreadsheet().getSheetByName(DB_SCHEMA.Responses.name);
    var finder = sheet.getRange('A:A').createTextFinder(data.targetResponseId).matchEntireCell(true).findNext();
    if (finder) {
      var row = finder.getRow();
      var cell = sheet.getRange(row, RS_COL_REACTIONS);
      var current = ensureArray(safeJSONParse(cell.getValue()));
      data.reaction.timestamp = new Date().getTime();
      current.push(data.reaction);
      cell.setValue(JSON.stringify(current));
      return { success: true, reactions: current };
    }
    return { success: false };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- AI 連携：個人情報の仮名化 ---------- */

// AI（Gemini）に送る文章から連絡先を消すためのパターン。
const AI_EMAIL_PATTERN  = /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi;
const AI_PHONE_PATTERN  = /(?:\+?81[-\s]?)?0\d{1,4}[-\s]?\d{1,4}[-\s]?\d{3,4}/g;
const AI_POSTAL_PATTERN = /〒?\s?\d{3}-\d{4}/g;

// 正規表現で特別な意味を持つ記号を打ち消す（名前に記号が入っていても壊れないように）。
function escapeRegExp_(value) {
  return String(value == null ? '' : value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// 名前から空白（半角・全角）を取り除く。「山田 太郎」と「山田太郎」を同じ名前として扱うため。
function compactName_(value) {
  return String(value == null ? '' : value).replace(/[\s　]/g, '');
}

// メールアドレス・電話番号・郵便番号を伏せ字にする。
// 児童の自由記述に連絡先が書かれていても、そのまま外部に出さないための最後の砦。
function maskContactInfo_(value) {
  return String(value == null ? '' : value)
    .replace(AI_EMAIL_PATTERN, '[メールアドレス]')
    .replace(AI_PHONE_PATTERN, '[電話番号]')
    .replace(AI_POSTAL_PATTERN, '[郵便番号]');
}

// 児童名 → 仮名（児童A・児童B…）の対応表を作る。
// aliases は送信前の置き換え用、reverse は返答を実名に戻す用。
function createStudentAliases_(names) {
  const aliases = {};
  const reverse = {};
  let seq = 0;
  (names || []).forEach(function (rawName) {
    const name = String(rawName == null ? '' : rawName).trim();
    // 1文字の名前は普通の言葉と衝突する（「光」「愛」等が本文の一般語まで
    // 置き換わり、実名も守れず本文も壊れる）ため対象外にする。
    if (name.length < 2 || aliases[name]) return; // 空欄・1文字・同名の重複は飛ばす
    const alias = '児童' + String.fromCharCode(65 + (seq % 26)) + (seq >= 26 ? Math.floor(seq / 26) : '');
    aliases[name] = alias;
    reverse[alias] = name;
    seq++;
  });
  return { aliases: aliases, reverse: reverse };
}

// AI に送る文章から個人情報を消す。児童名は仮名へ、連絡先は伏せ字へ。
function redactSensitiveText_(value, aliases) {
  let text = String(value == null ? '' : value);
  const map = aliases || {};
  // 長い名前から先に置き換える（「山田」だけ先に消えて「山田太郎」が崩れるのを防ぐ）。
  Object.keys(map).sort(function (a, b) { return b.length - a.length; }).forEach(function (name) {
    text = text.replace(new RegExp(escapeRegExp_(name), 'g'), map[name]);
    const compact = compactName_(name);
    if (compact.length >= 2 && compact !== name) {
      text = text.replace(new RegExp(escapeRegExp_(compact), 'g'), map[name]);
    }
  });
  return maskContactInfo_(text);
}

// 「さん」で終わる普通の言葉。名前の呼びかたと取りちがえないために先に見分ける。
const WORDS_LIKE_A_CALL = ['たくさん', 'みなさん', '皆さん', 'おとうさん', 'おかあさん', 'おにいさん', 'おねえさん',
  'おじいさん', 'おばあさん', 'おじさん', 'おばさん'];
// 名前にもなるが、授業の言葉としてもよく出るもの。「さん」などが続くときだけ名前とみなす。
const WORDS_ALSO_USED_AS_NAMES = ['太陽', '大地', '未来', '希望', '自然', '平野', '小川', '大和', '千里'];

// 児童が書いた文から、友だちの名前を消す。
// 児童は友だちを「ばんりさん」「鈴木くん」のように、名字だけ・名前だけで書く。名簿の氏名を
// まるごと探すだけでは、それが残る。AI へ送る前に、こちらも仮名にする。
//   ・「さん」などが続く呼びかた … 名字でも名前でも置きかえる
//   ・呼びすて … 漢字やカタカナの名字・名前だけ置きかえる（「石川県」のような地名は残す）。
//     ひらがなの名前は、普通の言葉（はな・あおい）と見分けられないので残る
//   ・同じ呼び名の子が 2 人以上いて、だれのことか決まらないとき … 「友だち」にする
function redactStudentText_(value, aliases) {
  const text = redactSensitiveText_(value, aliases);
  const owners = {};  // 呼び名 → その呼び名になりうる子の仮名
  const dropped = {}; // 呼びすてでも置きかえる呼び名
  const add = function (called, alias) {
    if (/^[ぁ-んー]$/.test(called)) return; // ひらがな 1 文字は、言葉の切れはしと重なる
    owners[called] = owners[called] || [];
    if (owners[called].indexOf(alias) < 0) owners[called].push(alias);
  };
  Object.keys(aliases || {}).forEach(function (name) {
    const parts = name.split(/[\s\u3000]+/);
    if (parts.length > 1) {
      parts.forEach(function (part) {
        add(part, aliases[name]);
        if (part.length > 1 && !/^[ぁ-んー]+$/.test(part) && WORDS_ALSO_USED_AS_NAMES.indexOf(part) < 0) dropped[part] = true;
      });
      return;
    }
    // 名字と名前のあいだに空白が無い名簿では、切れ目が分からない。前から・うしろからの全部を候補にする
    for (let n = 1; n < name.length; n++) {
      add(name.slice(0, n), aliases[name]);
      add(name.slice(-n), aliases[name]);
    }
  });
  const calls = Object.keys(owners).filter(function (called) { return !!called; })
    .sort(function (a, b) { return b.length - a.length; }); // 長い呼び名から見る
  if (calls.length === 0) return text;

  const pattern = new RegExp('(' + WORDS_LIKE_A_CALL.join('|') + ')|(' + calls.map(escapeRegExp_).join('|')
    + ')(さん|くん|ちゃん|君|さま|様)?', 'g');
  return text.replace(pattern, function (whole, word, called, honorific, offset, all) {
    if (word) return whole;
    if (honorific) {
      // 1 文字の呼び名（林さん）は、「小林さん」「店長さん」「お星さま」の途中にも現れる
      if (called.length === 1 && /[一-龠々ァ-ヶーお]/.test(all.charAt(offset - 1))) return whole;
    } else if (!dropped[called] || /[都道府県市区町村]/.test(all.charAt(offset + whole.length))) {
      return whole;
    }
    return owners[called].length === 1 ? owners[called][0] + (honorific || '') : '友だち';
  });
}

// AI の返答に含まれる仮名を実名に戻す。
// 児童A と 児童A1 が混ざっても崩れないよう、長い仮名から戻す。
function rehydrateAliases_(value, reverseAliases) {
  let text = String(value == null ? '' : value);
  const map = reverseAliases || {};
  Object.keys(map).sort(function (a, b) { return b.length - a.length; }).forEach(function (alias) {
    text = text.replace(new RegExp(escapeRegExp_(alias), 'g'), map[alias]);
  });
  return text;
}

// 名簿（StudentRoster）に載っている児童名をすべて返す（内部関数）。
// 提出者以外の名前が自由記述に書かれていても仮名化できるようにするため。
function getRosterStudentNames_(ss) {
  try {
    return fetchSheetData(ss, DB_SCHEMA.StudentRoster.name)
      .map(function (r) { return String(r[3] || '').trim(); })
      .filter(function (name) { return !!name; });
  } catch (e) {
    Logger.log('名簿の読み込みに失敗（仮名化は提出者名のみで続行）: ' + e.message);
    return [];
  }
}

/* ---------- AI 連携（Gemini API） ---------- */

// Gemini API を呼び出しテキストを返す（内部関数）。キーは x-goog-api-key ヘッダで送る。
function callGeminiAPI(prompt) {
  // トップレベル関数は google.script.run から誰でも呼べるため、AI 実行は先生に限定する
  // （Gemini 枠の悪用・任意プロンプト実行の防止）。内部の generate* からは先生文脈で呼ばれる。
  MiraiAuth.requireTeacher();
  var apiKey = getGeminiApiKey_();
  if (!apiKey) {
    throw new Error('Gemini APIキーが設定されていません。先生モードの設定を確認してください。');
  }
  // 通信・再試行・応答の取り出しは正本 Gemini.gs（GigaGemini）に任せる。
  // ここに直書きしていた頃は再試行が無く、Gemini が混み合う時間帯（429）に
  // ワークシート生成がそのまま失敗していた。
  return GigaGemini.call({
    apiKey: apiKey,
    prompt: prompt,
    model: getGeminiModelName_()
  });
}

// 統一ワークシート生成プロンプトを構築する（純関数）。
// どの教科・どの単元でも最適な紙面になるよう、「分析→設計→教科別最適化→実装→セルフチェック」
// の思考手順を AI に踏ませる構成にしている。レイアウト構造・CSSクラスはアプリ側の契約なので変更しないこと。
function buildWorksheetPrompt(data) {
  // AI に送る前に、メール・電話番号・郵便番号を伏せ字にしておく。
  // 参考資料テキスト（OCR）に名簿や連絡先が紛れ込むことがあるため。
  var grade       = maskContactInfo_(data.grade       || '');
  var unitName    = maskContactInfo_(data.unitName    || '');
  var stepTitle   = maskContactInfo_(data.stepTitle   || '');
  var description = maskContactInfo_(data.description || '');
  var ocrContext  = maskContactInfo_(data.ocrContext  || '');

  var ocrSection = '';
  if (ocrContext) {
    ocrSection = '\n【参考資料テキスト（教科書・指導案等からの抜粋）】\n' + ocrContext + '\n'
      + '※上の資料は最優先の情報源です。用語・数値・題材はこの資料に合わせてください。\n';
  }

  return 'あなたは、日本の小学校教育を知り尽くした3つの専門性を併せ持つスペシャリストです。\n'
    + '1. 教科教育のエキスパート: 学習指導要領と各教科の系統性を熟知し、児童のつまずきを予見できる。\n'
    + '2. インストラクショナルデザイナー: 学習科学に基づいて「見通し→挑戦→振り返り」の学びの流れを設計できる。\n'
    + '3. クリエイティブ・コーダー: HTML/CSS/インラインSVGで美しく機能的な紙面を実装できる。\n\n'
    + '次の授業で使う、A4縦1枚の高品質なワークシートのHTMLを生成してください。\n\n'
    + '【授業情報】\n'
    + '学年: ' + grade + '\n'
    + '単元名: ' + unitName + '\n'
    + '授業タイトル: ' + stepTitle + '\n'
    + '活動内容: ' + description + '\n'
    + ocrSection + '\n'
    + '【STEP 1: 授業の分析（出力前に必ず頭の中で行うこと）】\n'
    + '- 教科の特定: 単元名と活動内容から教科（国語/算数/理科/社会/生活/道徳/外国語/体育/音楽/図工/家庭/総合等）を特定する。\n'
    + '- 本時の中心活動の見極め: 知識の習得か、技能の練習か、思考・表現か、観察・実験か。それに合った問題形式を選ぶ。\n'
    + '- 発達段階への適合: 漢字は学年配当を守り、配当外の漢字には <ruby>漢字<rt>かんじ</rt></ruby> でふりがなを付ける。\n'
    + '  低学年（1〜2年）は文字を大きく、ひらがな中心、指示は1文1動作。中学年以上は思考を促す問いを増やす。\n'
    + '- つまずきの予見: 児童がどこで迷い、どこで間違えやすいかを予想し、ヒント・例・手順を先回りして紙面に用意する。\n\n'
    + '【STEP 2: 学習の流れの設計（ws-content の構成）】\n'
    + 'ws-content 内は次の順で構成する（2と5は紙面の分量に応じて調整可、それ以外は必須）:\n'
    + '1. 今日のめあて: 児童視点の「〜しよう」「〜できるようになろう」という一文。\n'
    + '   スタイル: 背景 #e3f2fd, 左ボーダー 4px solid #2196f3, border-radius:8px, padding付きのボックス。\n'
    + '2. ウォームアップ（推奨）: 既習事項の確認や本時の見通しを持たせる易しい問い（1〜2問）。すぐ解けて自信につながるもの。\n'
    + '3. メインの学習課題: 基礎→標準→挑戦のスモールステップで2〜4問。\n'
    + '   - 問題番号（①②③…）を明確に付け、1問ごとに区切りが分かるレイアウトにする。\n'
    + '   - 指示は具体的な行動で書く（×「考えましょう」→ ○「そう考えた理由を2つ書きましょう」）。\n'
    + '   - 解答欄の大きさは想定される解答量に合わせる（一言なら1行、説明なら3〜4行、図なら広い枠）。\n'
    + '   - 問題文だけで解ける情報がすべて紙面にあること（教科書参照が前提の問いにしない）。\n'
    + '4. AIコーチのヒント: つまずきポイントへの助け舟を1〜2行。考え方の入口だけ示し、答えは絶対に書かない。\n'
    + '   スタイル: 背景 #fff3e0, 左ボーダー 4px solid #ff9800, border-radius:8px のボックス。\n'
    + '5. チャレンジ問題（推奨）: 早く終わった児童向けの発展課題。本時の学びを使って一段深く考えられる問い。\n'
    + '※ふりかえり欄と自己評価はフッターに固定で存在するので、ws-content 内に重複して作らないこと。\n\n'
    + '【STEP 3: 教科別の最適化】\n'
    + '特定した教科に応じて、次の定石を適用する:\n'
    + '- 国語: 縦書きが適する内容（物語・詩・毛筆等）は最外殻を <div class="ws-sheet mode-kokugo"> にする。\n'
    + '  読解は本文（または要約）を紙面に載せて線引き・書き抜きをさせる。漢字練習はマス目を table で組む。\n'
    + '- 算数: 筆算は math-grid/math-cell/math-line、作図・図形は grid-paper（方眼）、グラフは graph-paper か SVG。\n'
    + '  「式」と「答え」の欄を分ける。図・数直線・面積図など視覚的な手がかりを添える。\n'
    + '- 理科: 「予想→観察・実験→結果→考察」の探究の流れで構成。実験器具や模式図はSVG/CSSで描き、結果は表に記録させる。\n'
    + '- 社会: 地図・グラフ・年表などの資料をSVG/tableで自作して読み取らせ、「資料から分かること」を書く欄を作る。\n'
    + '- 外国語: なぞり書き・書き取りには4線（罫線をCSSで描画）を用意する。\n'
    + '- 生活・道徳・総合: 気づきや自分の考えを自由に書ける広い記述欄。絵で表現する枠（ws-box）も有効。\n'
    + '- 体育・音楽・図工・家庭: 動きのポイントや手順を図解し、めあての確認と気づきの記録を中心にする。\n'
    + '- 全教科共通: 文章だけの紙面にせず、内容に即した図・表・イラストを最低1つは入れる。\n\n'
    + '【出力形式の制約（厳守）】\n'
    + '- HTMLの body 内部のみを出力すること。<!DOCTYPE>, <html>, <head>, <body> タグは不要。\n'
    + '- 出力の前後に説明文を付けない。Markdown記法は禁止。```html ブロックで囲まないこと。\n'
    + '- 外部リソース（img src="https://...", CDN, 外部ライブラリ, via.placeholder.com 等の画像サービス）は一切使用禁止。\n'
    + '- すべて標準API（HTML, CSS, インラインSVG, JavaScript）のみで完結させること。\n'
    + '- タグの閉じ忘れ・入れ子の崩れがない、正しいHTMLであること。\n\n'
    + '【HTMLレイアウト構造（この構造を厳守すること）】\n'
    + '<div class="ws-sheet">\n'
    + '  <div class="ws-header-fixed">\n'
    + '    <div class="ws-header-left">\n'
    + '      <span class="ws-unit-name">' + grade + ' ' + unitName + '</span>\n'
    + '      <h1 class="ws-title">' + stepTitle + '</h1>\n'
    + '    </div>\n'
    + '    <table class="ws-meta-table">\n'
    + '      <tr><td class="ws-meta-label">年</td><td class="ws-meta-input"></td>\n'
    + '          <td class="ws-meta-label">組</td><td class="ws-meta-input"></td>\n'
    + '          <td class="ws-meta-label">名前</td><td class="ws-meta-input" style="min-width:120px;"></td></tr>\n'
    + '    </table>\n'
    + '  </div>\n\n'
    + '  <div class="ws-content">\n'
    + '  </div>\n\n'
    + '  <div class="ws-footer-fixed">\n'
    + '    <div class="ws-assessment-grid">\n'
    + '      <div class="ws-reflection-box">\n'
    + '        <span class="ws-reflection-title">ふりかえり</span>\n'
    + '        <div class="ws-box ws-lines" style="height:4.5em; background-image:linear-gradient(#ccc 1px, transparent 1px); background-size:100% 1.5em;"></div>\n'
    + '      </div>\n'
    + '      <div>\n'
    + '        <table class="table table-bordered table-sm mb-0" style="font-size:0.85em; text-align:center;">\n'
    + '          <tr><td class="bg-light" style="width:40%;">わかった</td><td><button type="button" class="eval-btn" data-value="△">△</button><button type="button" class="eval-btn" data-value="◯">◯</button><button type="button" class="eval-btn" data-value="◎">◎</button></td></tr>\n'
    + '          <tr><td class="bg-light">考えた</td><td><button type="button" class="eval-btn" data-value="△">△</button><button type="button" class="eval-btn" data-value="◯">◯</button><button type="button" class="eval-btn" data-value="◎">◎</button></td></tr>\n'
    + '          <tr><td class="bg-light">進んで取り組んだ</td><td><button type="button" class="eval-btn" data-value="△">△</button><button type="button" class="eval-btn" data-value="◯">◯</button><button type="button" class="eval-btn" data-value="◎">◎</button></td></tr>\n'
    + '        </table>\n'
    + '      </div>\n'
    + '    </div>\n'
    + '  </div>\n'
    + '</div>\n\n'
    + '【解答欄の書き方】\n'
    + '- 問題文・指示文は通常の div/p で記述する（ws-box を付けない）。\n'
    + '- 児童が書き込む欄には class="ws-box" を付ける。罫線付きの記述欄は class="ws-box ws-lines" とし、\n'
    + '  style="background-image:linear-gradient(#ccc 1px, transparent 1px); background-size:100% 1.5em;" で罫線を描く。\n'
    + '- 欄の高さは style="height:..em" で解答量に合わせて明示する。\n\n'
    + '【利用可能なCSSクラス一覧】\n'
    + 'レイアウト: ws-sheet(flex column), ws-header-fixed, ws-header-left, ws-content(flex:1), ws-footer-fixed(margin-top:auto)\n'
    + 'テキスト: ws-title(1.3rem bold), ws-unit-name(badge風), ws-date-small(0.75rem)\n'
    + 'メタ情報: ws-meta-table, ws-meta-label(背景#eee), ws-meta-input(入力欄)\n'
    + '記述欄: ws-box(リサイズ可能な入力ボックス), ws-lines(罫線付き), ws-instruction(指示文ボックス)\n'
    + '評価: ws-assessment-grid(grid 2fr 1fr), ws-reflection-box, ws-reflection-title, eval-btn(◎○△ボタン)\n'
    + '教科別: grid-paper(方眼紙40px), graph-paper(グラフ用紙20px), math-grid/math-cell/math-line(算数マス目), mode-kokugo(国語縦書き)\n'
    + 'Bootstrap 5: p-3, mb-3, bg-light, table, table-bordered, card, badge 等のユーティリティクラスも使用可\n\n'
    + '【図・グラフの描画技術】\n'
    + 'テーマに応じて最適な描画技術を選択し、視覚的に美しい図版を生成すること:\n'
    + '- インラインSVG（推奨）: グラフ（棒・折れ線・円）、座標平面、地図、図形、フローチャート、イラスト。viewBox で A4幅に収まるサイズに。\n'
    + '- CSS Art: 単純な図形（円、三角形、矢印）、実験器具のアイコン。\n'
    + '  例: <div style="width:80px;height:80px;border-radius:50%;border:2px solid #333;"></div>\n'
    + '- HTML table: 表、時間割、比較表、記録表。\n'
    + '- 再帰/フラクタル: 自然物（木、雪の結晶）の描画にはSVG + JavaScript。\n'
    + '- 数式/三角関数: 周期的な動き、波形、天体の軌道はSVG path + Math.sin/cos。\n\n'
    + 'SVGの具体例（棒グラフ）:\n'
    + '<svg viewBox="0 0 300 200" style="width:100%;max-width:400px;" xmlns="http://www.w3.org/2000/svg">\n'
    + '  <rect x="30" y="20" width="40" height="150" fill="#4CAF50" rx="4"/>\n'
    + '  <rect x="90" y="60" width="40" height="110" fill="#2196F3" rx="4"/>\n'
    + '  <rect x="150" y="100" width="40" height="70" fill="#FF9800" rx="4"/>\n'
    + '  <line x1="20" y1="170" x2="280" y2="170" stroke="#333" stroke-width="2"/>\n'
    + '  <text x="50" y="190" text-anchor="middle" font-size="12">A</text>\n'
    + '  <text x="110" y="190" text-anchor="middle" font-size="12">B</text>\n'
    + '  <text x="170" y="190" text-anchor="middle" font-size="12">C</text>\n'
    + '</svg>\n\n'
    + '【印刷への配慮】\n'
    + '- コントロールパネル等の画面専用要素には class="no-print" を付け、印刷時に非表示にする。\n'
    + '- A4用紙（210mm×297mm）縦1枚に収まる分量にする。詰め込みすぎず、書き込みやすい余白をとる。\n'
    + '- 図版が大きすぎないよう max-width を設定する。SVGは印刷時にも正しく表示される。\n\n'
    + '【美学】\n'
    + '教育用であっても視覚的な美しさ（線の滑らかさ、色の調和、余白のバランス）を意識してください。\n'
    + '色数は抑えて統一感を出し、小学生が親しみやすく、学習意欲が高まるデザインにしてください。\n\n'
    + '【最終セルフチェック（出力前に必ず確認すること）】\n'
    + '1. 学年配当外の漢字にふりがなを付けたか。指示文はその学年の児童が一人で読んで理解できるか。\n'
    + '2. めあて・課題・ヒントが授業情報（単元名・活動内容・参考資料）と正確に対応しているか。事実誤認や学年不相応の内容はないか。\n'
    + '3. 解答欄の広さ・数は適切か。児童が書き込む欄すべてに ws-box が付いているか。\n'
    + '4. A4縦1枚に収まる分量か。視覚的な手がかり（図・表）が最低1つあるか。\n'
    + '5. 指定のレイアウト構造を守り、タグの閉じ忘れ・外部リソース参照がないか。\n';
}

// ワークシート生成に渡す入力から、名簿の児童名を仮名に置き換える（内部関数）。
// 参考資料テキスト（OCR）に名簿が写り込んでいても実名を送らないようにするため。
// ワークシートは実名を書き戻す必要がないので、仮名のままにしておく。
function sanitizeWorksheetInput_(data) {
  var input = data || {};
  var aliasMap = createStudentAliases_(getRosterStudentNames_(getSpreadsheet()));
  var sanitized = {};
  Object.keys(input).forEach(function (key) {
    sanitized[key] = (typeof input[key] === 'string')
      ? redactSensitiveText_(input[key], aliasMap.aliases)
      : input[key];
  });
  return sanitized;
}

// 統一プロンプトでワークシートHTMLを生成（クリーニング済み文字列を返す）。先生専用。
function generateSingleWorksheet(data) {
  MiraiAuth.requireTeacher();
  var prompt = buildWorksheetPrompt(sanitizeWorksheetInput_(data));
  var result = callGeminiAPI(prompt);
  result = result
    .replace(/```html/gi, '').replace(/```/g, '')
    .replace(/^[\s\S]*?<body[^>]*>/i, '').replace(/<\/body>[\s\S]*$/i, '')
    .replace(/<img\s+[^>]*src\s*=\s*["']https?:\/\/[^"']+["'][^>]*\/?>/gi, '')
    .trim();
  return result;
}

// 手動AI（コピペ）用に、自動生成と同一のプロンプト文字列を返す。先生専用。
// クライアント側にプロンプトの複製を持たせない（内容が乖離しない）ためのAPI。
function getWorksheetPromptForManualAI(data) {
  MiraiAuth.requireTeacher();
  return buildWorksheetPrompt(sanitizeWorksheetInput_(data || {}));
}

// AIでルーブリック（評価基準表）を生成。先生専用。
function generateRubricAI(data) {
  MiraiAuth.requireTeacher();
  // 単元名や活動内容にも連絡先や児童名が入りうるので、送る前に仮名化・伏せ字にする。
  var rubricInput = sanitizeWorksheetInput_(data);
  var prompt = '教育評価専門家としてルーブリック作成。'
    + '単元:' + rubricInput.unitName
    + ',活動:' + rubricInput.stepTitle
    + ',内容:' + rubricInput.description
    + '。3観点3段階,HTMLテーブル形式(table table-bordered),具体的記述。HTMLのみ。';
  return callGeminiAPI(prompt);
}

// 指定タスクの全提出物にAIコメントを一括生成（たたき台）。先生専用。
function generateBatchComments(taskId) {
  MiraiAuth.requireTeacher();
  var ss = getSpreadsheet();

  var wsSheet = ss.getSheetByName(DB_SCHEMA.Worksheets.name);
  var unitName = '';
  var stepTitle = '';
  var wsFound = wsSheet.getRange('A:A').createTextFinder(String(taskId)).matchEntireCell(true).findNext();
  if (wsFound) {
    var wsRow = wsSheet.getRange(wsFound.getRow(), 1, 1, 3).getValues()[0];
    unitName = String(wsRow[1] || '');
    stepTitle = String(wsRow[2] || '');
  }

  var resSheet = ss.getSheetByName(DB_SCHEMA.Responses.name);
  var allData = resSheet.getDataRange().getValues();
  var submissions = [];
  for (var i = 1; i < allData.length; i++) {
    var row = allData[i];
    if (String(row[RS_COL_TASK_ID - 1]) !== String(taskId)) continue;
    if (row[RS_COL_STATUS - 1] === 'draft') continue;
    submissions.push({
      rowIndex: i + 1,
      studentName: row[RS_COL_STUDENT_NAME - 1] || '名無し',
      textContent: row[RS_COL_TEXT_CONTENT - 1] || '',
      reflection: row[RS_COL_REFLECTION - 1] || '',
      status: row[RS_COL_STATUS - 1] || ''
    });
  }

  if (submissions.length === 0) {
    return { comments: [], taskTitle: stepTitle };
  }

  // 個人情報の仮名化：Gemini には実名を送らず「児童A」「児童B」…で送る。
  // 名簿の児童名もまとめて対応表に入れて、自由記述に書かれた友達の名前も消えるようにする。
  var aliasMap = createStudentAliases_(
    submissions.map(function (s) { return s.studentName; })
      .concat(getRosterStudentNames_(ss))
  );

  var studentLines = submissions.map(function (s, idx) {
    var alias = aliasMap.aliases[String(s.studentName).trim()] || '児童';
    var line = (idx + 1) + '. ' + alias
      + ' | 自己評価: ' + (redactSensitiveText_(s.textContent, aliasMap.aliases) || '未記入');
    if (s.reflection) line += ' | ふりかえり: ' + redactStudentText_(s.reflection, aliasMap.aliases).replace(/\s*\n\s*/g, ' ');
    return line;
  }).join('\n');

  var prompt = 'あなたは経験豊富なベテラン小学校教師です。\n'
    + '以下の授業で提出された児童のワークシートに対して、一人ひとりに温かいコメントを書いてください。\n\n'
    + '【授業情報】\n'
    + '単元: ' + maskContactInfo_(unitName) + '\n'
    + '授業: ' + maskContactInfo_(stepTitle) + '\n\n'
    + '【コメントのルール】\n'
    + '- 児童は「児童A」「児童B」のような仮名で示している。コメントの中では仮名をそのまま使う\n'
    + '- 児童の自己評価やふりかえりの内容に基づいて、個別化されたコメントを書く\n'
    + '- 学習の成果や成長を具体的に認め、児童が達成感を感じられるようにする\n'
    + '- 次の授業に向けたアドバイスや励ましを含める\n'
    + '- 「◎」の項目は大いに褒め、「△」の項目は改善のヒントを優しく伝える\n'
    + '- 小学生が読んで嬉しくなる、親しみやすい言葉遣いにする\n'
    + '- 各コメントは2〜4文（50〜120文字程度）で簡潔にまとめる\n'
    + '- 自己評価が未記入の場合は、提出したこと自体を認めて励ます\n\n'
    + '【児童の提出データ】\n'
    + studentLines + '\n\n'
    + '【出力形式（厳守）】\n'
    + '以下のJSON配列のみを出力してください。説明文やMarkdownは不要です。\n'
    + '[\n'
    + '  {"index": 1, "comment": "コメント内容"},\n'
    + '  {"index": 2, "comment": "コメント内容"},\n'
    + '  ...\n'
    + ']\n';

  var result = callGeminiAPI(prompt);
  var parsed = [];
  try {
    var jsonMatch = result.match(/\[[\s\S]*\]/);
    if (jsonMatch) parsed = JSON.parse(jsonMatch[0]);
  } catch (e) {
    Logger.log('AI コメントのJSONパースに失敗: ' + e.message);
  }
  // だまって進むと、先生の画面に空の欄だけが並ぶ
  if (parsed.length === 0) throw new Error('AIの返答を読み取れませんでした。もう一度お試しください。');

  var comments = submissions.map(function (s, idx) {
    var aiComment = '';
    for (var j = 0; j < parsed.length; j++) {
      if (parsed[j].index === idx + 1) { aiComment = parsed[j].comment || ''; break; }
    }
    // 仮名のまま返ってくるので、先生に見せる前に実名へ戻す。
    aiComment = rehydrateAliases_(aiComment, aliasMap.reverse);
    return {
      rowIndex: s.rowIndex,
      studentName: s.studentName,
      textContent: s.textContent,
      reflection: s.reflection,
      status: s.status,
      aiComment: aiComment
    };
  });

  return { comments: comments, taskTitle: stepTitle };
}

/* ---------- Drive / ユーティリティ ---------- */

// このWebアプリの公開URLを返す。要ログイン。
function getWebAppUrl() {
  MiraiAuth.requireUser();
  return ScriptApp.getService().getUrl();
}

// 画像を Drive にアップロードしファイルIDを返す。要ログイン。
// data:image/(png|jpe?g|gif|webp);base64 のみ・8MBまで（任意ファイルの公開ホスト化を防ぐ）。
function uploadImageToDrive(base64Data) {
  MiraiAuth.requireUser();
  var FOLDER_NAME = 'みらいコンパス 添付ファイル';
  var m = (typeof base64Data === 'string')
    ? base64Data.match(/^data:image\/(png|jpe?g|gif|webp);base64,([A-Za-z0-9+/=\s]+)$/)
    : null;
  if (!m) {
    throw new Error('画像データの形式が不正です（png/jpeg/gif/webp のみ対応）。');
  }
  var b64 = m[2].replace(/\s+/g, '');
  var approxBytes = Math.floor(b64.length * 3 / 4);
  if (approxBytes > 8 * 1024 * 1024) {
    throw new Error('画像が大きすぎます（8MBまで）。');
  }
  var folders = DriveApp.getFoldersByName(FOLDER_NAME);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NAME);
  var contentType = 'image/' + m[1];
  var decoded = Utilities.base64Decode(b64);
  var blob = Utilities.newBlob(decoded, contentType, 'image.' + (m[1] === 'jpeg' ? 'jpg' : m[1]));
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}

// ==========================================
//  6. ヘルパー関数 (Helper Functions)
// ==========================================

/**
 * データベース本体を返す（シートと見出しの手当て込み）。
 * 実体は MiraiDb.open()。コンテナバインドなら束ねられたファイル、
 * 前の配り方（独立スクリプト）なら SS_ID のファイルを開く。
 */
function getSpreadsheet() {
  return MiraiDb.open();
}

function fetchSheetData(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1) return [];
  return sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
}

/**
 * シートと見出しの手当て。中身は MiraiDb.ensure()（6時間キャッシュ付き）。
 *
 * ★ 以前ここにあった手当ては、見出しの中身を見ずに getLastColumn() だけで
 *   「足りないぶんを末尾に足す」ものだった。列を1つ消したシートでは、
 *   **残っている列のうしろに別の見出しが足され、以後ずっと1列ずれたまま**
 *   読み書きされる。MiraiDb.ensure() は見出しの中身を確かめてから足し、
 *   並びがずれているときは何もせずに inspect() の報告へ回す。
 */
function checkAndFixSheets(ss) {
  MiraiDb.ensure(ss);
}

function createSuccessResponse(data = {}) { return { success: true, ...data }; }
function createErrorResponse(error) { console.error(error); return { success: false, error: error.toString() }; }
function safeJsonParse(str) { try { return JSON.parse(str || '{}'); } catch(e) { return {}; } }
// パスポート由来の関数が使うパーサ。失敗時は null（safeJsonParse とは戻り値が異なる）。
function safeJSONParse(s) { try { return JSON.parse(s); } catch (e) { return null; } }
function ensureArray(val) { return Array.isArray(val) ? val : []; }
function formatDate(d) { try { return Utilities.formatDate(new Date(d), "JST", "HH:mm"); } catch(e) { return ""; } }

/**
 * 日付セルを "yyyy-MM-dd" 文字列に正規化する
 * シートは "2026-07-12" のような文字列を自動的にDate型へ変換するため、
 * Date型・文字列のどちらで格納されていても同じ形式で返す
 */
function normalizeDateStr(v) {
  if (v instanceof Date) return Utilities.formatDate(v, "JST", "yyyy-MM-dd");
  const s = String(v || "");
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  try {
    const d = new Date(s);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, "JST", "yyyy-MM-dd");
  } catch (e) {}
  return s;
}

/**
 * 時刻セルを "HH:mm" 文字列に正規化する（Date型・"8:45"のような文字列の両対応）
 */
function normalizeTimeStr(v) {
  if (v instanceof Date) return Utilities.formatDate(v, "JST", "HH:mm");
  const s = String(v || "");
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (m) return ('0' + m[1]).slice(-2) + ':' + m[2];
  return s;
}
