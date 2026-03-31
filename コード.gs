/**
 * 主体的・対話的で深い学びアンケートシステム
 * ============================================================
 * Step 1〜5 + サンプルデータ投入　完全統合版
 *
 * 【GASプロジェクトへの導入手順】
 *  1. Googleスプレッドシートを新規作成する
 *  2. メニュー「拡張機能」>「Apps Script」を開く
 *  3. 最初からある「コード.gs」の中身を全部消して
 *     このファイルの内容を丸ごと貼り付ける
 *  4. 「＋ ファイル」>「HTML」で以下の4ファイルを追加し
 *     それぞれに対応する内容を貼り付ける
 *       ・_styles.html
 *       ・student.html
 *       ・teacher.html
 *       ・admin.html
 *  5. 関数「setupSpreadsheet」を選択して実行する
 *     （シートが自動で作成されます）
 *  6. 関数「insertSampleData」を選択して実行する
 *     （サンプルデータが投入されます）
 *  7. 設定シートの gemini_api_key にAPIキーを入力する
 *  8. 「デプロイ」>「新しいデプロイ」>「ウェブアプリ」
 *     実行ユーザー：自分　アクセス：全員　でデプロイする
 * ============================================================
 */

'use strict';

// ===================================================================
// シート名定数
// ===================================================================
const SHEET = {
  CONFIG:    '設定',
  GRADES:    '学年マスタ',
  CLASSES:   '学級マスタ',
  STUDENTS:  '児童名簿',
  TEACHERS:  '教員一覧',
  ADMINS:    '管理者一覧',
  QUESTIONS: '質問マスタ',
  CHOICES:   '選択肢マスタ',
  RESPONSES: '回答データ',
  REPORTS:   'AIレポートキャッシュ',
  MESSAGES:  '主任メッセージ',
};

// ===================================================================
// スプレッドシートユーティリティ
// ===================================================================

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('シート「' + name + '」が見つかりません。setupSpreadsheet() を実行してください。');
  return sh;
}

function sheetToObjects_(sheetName) {
  const sh = sheet_(sheetName);
  if (sh.getLastRow() < 2) return [];
  const [headers, ...rows] = sh.getDataRange().getValues();
  return rows.map(row => Object.fromEntries(headers.map((h, i) => [h, row[i]])));
}

function appendObject_(sheetName, obj) {
  const sh      = sheet_(sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  sh.appendRow(headers.map(h => (obj[h] !== undefined ? obj[h] : '')));
}

function updateRow_(sheetName, idColKey, idValue, updates) {
  const sh      = sheet_(sheetName);
  const data    = sh.getDataRange().getValues();
  const headers = data[0];
  const idIdx   = headers.indexOf(idColKey);
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]).trim() !== String(idValue).trim()) continue;
    Object.entries(updates).forEach(([key, val]) => {
      const ci = headers.indexOf(key);
      if (ci >= 0) sh.getRange(i + 1, ci + 1).setValue(val);
    });
    return true;
  }
  return false;
}

// ===================================================================
// doGet ルーター
// ===================================================================

function doGet(e) {
  const page = ((e && e.parameter) ? e.parameter.page : null) || 'student';
  const MAP  = {
    student: { file:'student', title:'児童アンケート' },
    teacher: { file:'teacher', title:'教師用ページ'  },
    admin:   { file:'admin',   title:'管理者用ページ' },
  };
  const target   = MAP[page] || MAP.student;
  const tmpl     = HtmlService.createTemplateFromFile(target.file);
  tmpl.scriptUrl = ScriptApp.getService().getUrl(); // ★ ページ遷移用URL
  return tmpl.evaluate()
    .setTitle('主体的・対話的アンケート | ' + target.title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ===================================================================
// 設定管理
// ===================================================================

function getConfig(key) {
  const found = sheetToObjects_(SHEET.CONFIG).find(r => r['key'] === key);
  return found ? found['value'] : null;
}

function setConfig(key, value) {
  const sh   = sheet_(SHEET.CONFIG);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === key) { sh.getRange(i + 1, 2).setValue(value); return; }
  }
  sh.appendRow([key, value, '']);
}

function getCurrentRound() { return Number(getConfig('current_round')) || 1; }

function getSystemConfig() {
  return {
    currentRound: getCurrentRound(),
    schoolName:   getConfig('school_name')  || '○○小学校',
    surveyTitle:  getConfig('survey_title') || 'アンケート',
  };
}

// ===================================================================
// ユーティリティ
// ===================================================================

function genId_(prefix) {
  const ts   = new Date().getTime().toString(36).toUpperCase();
  const rand = Math.random().toString(36).substr(2, 5).toUpperCase();
  return prefix + '_' + ts + rand;
}

function hashPassword_(plain) {
  if (!plain) return '';
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, plain, Utilities.Charset.UTF_8
  );
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function verifyPassword_(plain, hash) { return hashPassword_(plain) === hash; }

function safeSerialize_(obj) {
  return JSON.parse(JSON.stringify(obj, (k, v) => (v instanceof Date ? v.toISOString() : v)));
}

function nowStr_() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ss");
}

// ===================================================================
// セットアップ
// ===================================================================

function setupSpreadsheet() {
  const ss = ss_();
  const DEFS = [
    {
      name: SHEET.CONFIG, color: '#4FC3F7',
      headers: ['key','value','description'],
      rows: [
        ['current_round','1','現在の調査回（1〜3）'],
        ['school_name','○○小学校','学校名'],
        ['survey_title','主体的・対話的で深い学びアンケート','アンケートタイトル'],
        ['gemini_api_key','','Gemini APIキー（要設定）'],
      ],
    },
    {
      name: SHEET.GRADES, color: '#4FC3F7',
      headers: ['grade_id','grade_number','grade_name','grade_band'],
      rows: [
        ['G1',1,'1年生','low'],['G2',2,'2年生','low'],
        ['G3',3,'3年生','mid'],['G4',4,'4年生','mid'],
        ['G5',5,'5年生','high'],['G6',6,'6年生','high'],
      ],
    },
    {
      name: SHEET.CLASSES, color: '#4FC3F7',
      headers: ['class_id','grade_id','class_name','teacher_id','is_active'],
      rows: [],
    },
    {
      name: SHEET.STUDENTS, color: '#81C784',
      headers: ['student_id','class_id','student_number','student_name','is_active','created_at'],
      rows: [],
    },
    {
      name: SHEET.TEACHERS, color: '#81C784',
      headers: ['teacher_id','name','class_id','password_hash','password_plain','role','is_active','created_at'],
      rows: [],
    },
    {
      name: SHEET.ADMINS, color: '#81C784',
      headers: ['admin_id','name','password_hash','password_plain','is_active','created_at'],
      rows: [['A001','研究主任','','',true, new Date().toISOString()]],
    },
    {
      name: SHEET.QUESTIONS, color: '#FFB347',
      headers: ['question_id','category','sort_order','grade_band','question_text','is_active'],
      rows: buildInitialQuestions_(),
    },
    {
      name: SHEET.CHOICES, color: '#FFB347',
      headers: ['choice_id','grade_band','choice_order','choice_text','numeric_value'],
      rows: buildInitialChoices_(),
    },
    {
      name: SHEET.RESPONSES, color: '#FFF44F',
      headers: ['response_id','student_id','student_name','class_id','grade_id','round','question_id','score','submitted_at'],
      rows: [],
    },
    {
      name: SHEET.REPORTS, color: '#FFF44F',
      headers: ['report_id','class_id','round','growth_text','challenge_text','generated_at'],
      rows: [],
    },
    {
      name: SHEET.MESSAGES, color: '#FFF44F',
      headers: ['class_id','round','message','updated_at'],
      rows: [],
    },
  ];

  DEFS.forEach(def => {
    let sh = ss.getSheetByName(def.name);
    if (!sh) sh = ss.insertSheet(def.name);
    if (sh.getLastRow() > 0) { console.log('[SKIP] ' + def.name); return; }
    sh.appendRow(def.headers);
    sh.getRange(1, 1, 1, def.headers.length)
      .setBackground(def.color)
      .setFontWeight('bold')
      .setFontColor(def.color === '#FFF44F' ? '#3d2e00' : '#FFFFFF');
    sh.autoResizeColumns(1, def.headers.length);
    def.rows.forEach(row => sh.appendRow(row));
  });

  ['Sheet1','シート1'].forEach(n => {
    const t = ss.getSheetByName(n);
    if (t && ss.getSheets().length > 1) ss.deleteSheet(t);
  });

  SpreadsheetApp.getUi().alert('セットアップ完了', '全シートを初期化しました。', SpreadsheetApp.getUi().ButtonSet.OK);
}

function buildInitialQuestions_() {
  const Q = [
    { id:'Q001', category:'主体的',   order:1, low:'じぶんからすすんで べんきょうしていますか', mid:'自分から進んで学習に取り組んでいますか', high:'自ら課題を見つけ、主体的に学習に取り組んでいますか' },
    { id:'Q002', category:'主体的',   order:2, low:'むずかしいことでも さいごまでがんばりますか', mid:'難しいことがあっても最後まであきらめずに取り組みますか', high:'困難な課題でも粘り強く取り組み続けることができますか' },
    { id:'Q003', category:'主体的',   order:3, low:'べんきょうのめあてを じぶんできめていますか', mid:'学習のめあてを自分で考えて決めることができますか', high:'自分で学習目標を設定し、計画的に取り組むことができますか' },
    { id:'Q004', category:'協働的',   order:1, low:'おともだちといっしょに べんきょうするのがすきですか', mid:'友達と協力して学習することができますか', high:'グループで協働し、互いの考えを活かした学習ができますか' },
    { id:'Q005', category:'協働的',   order:2, low:'おともだちのはなしを しっかりきいていますか', mid:'友達の意見をしっかり聞くことができますか', high:'他者の意見を尊重しながら、自分の考えを伝えることができますか' },
    { id:'Q006', category:'協働的',   order:3, low:'じぶんのかんがえを ともだちにはなせますか', mid:'自分の考えを友達にわかりやすく伝えることができますか', high:'議論を通じて考えを深め、よりよい解決策を生み出せますか' },
    { id:'Q007', category:'個別最適', order:1, low:'じぶんのとくいなことや にがてなことがわかりますか', mid:'自分の得意なことや苦手なことを理解していますか', high:'自分の学習の特性を理解し、効果的な学び方を選択できますか' },
    { id:'Q008', category:'個別最適', order:2, low:'おべんきょうのやりかたを じぶんでかんがえますか', mid:'自分に合った学習の方法を工夫して取り組んでいますか', high:'自分の学習状況を振り返り、改善策を考えることができますか' },
    { id:'Q009', category:'個別最適', order:3, low:'べんきょうしたことを せいかつのなかでつかえますか', mid:'学んだことを他の学習や生活に活用することができますか', high:'学習で得た知識・スキルを実生活や他の学習に応用できますか' },
  ];
  const rows = [];
  Q.forEach(q => ['low','mid','high'].forEach(b => rows.push([q.id, q.category, q.order, b, q[b], true])));
  return rows;
}

function buildInitialChoices_() {
  const LABELS = ['とてもあてはまる','あてはまる','あまりあてはまらない','あてはまらない'];
  const rows = [];
  ['low','mid','high'].forEach(band => {
    LABELS.forEach((label, i) => rows.push(['CH_' + band + '_' + (i+1), band, i+1, label, 4-i]));
  });
  return rows;
}

// ===================================================================
// Step 2: 児童用API
// ===================================================================

function getGrades() {
  try {
    return safeSerialize_(
      sheetToObjects_(SHEET.GRADES).sort((a,b) => Number(a.grade_number) - Number(b.grade_number))
    );
  } catch(e) { throw new Error('学年データの取得に失敗しました'); }
}

function getClassesByGrade(gradeId) {
  try {
    return safeSerialize_(
      sheetToObjects_(SHEET.CLASSES)
        .filter(r => r.grade_id === gradeId && r.is_active !== false)
        .sort((a,b) => a.class_name.localeCompare(b.class_name, 'ja'))
    );
  } catch(e) { throw new Error('学級データの取得に失敗しました'); }
}

function getStudentsByClass(classId) {
  try {
    return safeSerialize_(
      sheetToObjects_(SHEET.STUDENTS)
        .filter(r => r.class_id === classId && r.is_active !== false)
        .sort((a,b) => Number(a.student_number) - Number(b.student_number))
    );
  } catch(e) { throw new Error('名簿データの取得に失敗しました'); }
}

function getQuestionsForStudent(studentId, gradeBand) {
  try {
    const round = getCurrentRound();
    const alreadyAnswered = sheetToObjects_(SHEET.RESPONSES)
      .some(r => r.student_id === studentId && Number(r.round) === round);
    if (alreadyAnswered) return safeSerialize_({ alreadyAnswered:true, questions:[], choices:[] });
    const CAT_ORDER = ['主体的','協働的','個別最適'];
    const questions = sheetToObjects_(SHEET.QUESTIONS)
      .filter(r => String(r.grade_band).trim() === gradeBand && r.is_active !== false && r.is_active !== 'FALSE')
      .sort((a,b) => {
        const d = CAT_ORDER.indexOf(a.category) - CAT_ORDER.indexOf(b.category);
        return d !== 0 ? d : Number(a.sort_order) - Number(b.sort_order);
      });
    const choices = sheetToObjects_(SHEET.CHOICES)
      .filter(r => String(r.grade_band).trim() === gradeBand)
      .sort((a,b) => Number(a.choice_order) - Number(b.choice_order));
    return safeSerialize_({ alreadyAnswered:false, questions, choices });
  } catch(e) { throw new Error('質問データの取得に失敗しました: ' + e.message); }
}

function submitAnswers(payload) {
  try {
    if (!payload || !payload.studentId) return { success:false, message:'送信データが不正です。' };
    if (!payload.answers || !payload.answers.length) return { success:false, message:'回答データがありません。' };
    const round = getCurrentRound();
    const isDup = sheetToObjects_(SHEET.RESPONSES)
      .some(r => r.student_id === payload.studentId && Number(r.round) === round);
    if (isDup) return { success:false, message:'この回のアンケートはすでに回答済みです。' };
    const sh  = sheet_(SHEET.RESPONSES);
    const now = nowStr_();
    payload.answers.forEach(ans => {
      sh.appendRow([genId_('RES'), payload.studentId, payload.studentName,
        payload.classId, payload.gradeId, round, ans.questionId, ans.score, now]);
    });
    return { success:true };
  } catch(e) { return { success:false, message:'エラーが発生しました: ' + e.message }; }
}

// ===================================================================
// Step 3: セッション管理
// ===================================================================

const SESSION_TTL = 28800;

function createSession_(id, role, name, classId, className) {
  const token = genId_('TOK');
  CacheService.getScriptCache().put(
    'sess_' + token,
    JSON.stringify({ id, role, name, classId:classId||'', className:className||'' }),
    SESSION_TTL
  );
  return token;
}

function getSession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('sess_' + token);
  return raw ? JSON.parse(raw) : null;
}

function deleteSession_(token) {
  if (token) CacheService.getScriptCache().remove('sess_' + token);
}

function validateSession(token) {
  try {
    const sess = getSession_(token);
    if (!sess) return { valid:false };
    const gradeId = sess.classId ? getGradeIdForClass_(sess.classId) : '';
    return { valid:true, id:sess.id, role:sess.role, name:sess.name,
             classId:sess.classId, className:sess.className, gradeId };
  } catch(e) { return { valid:false }; }
}

function logoutUser(token) { deleteSession_(token); return { success:true }; }

function getClassName_(classId) {
  try {
    const cls = sheetToObjects_(SHEET.CLASSES).find(c => c.class_id === classId);
    return cls ? cls.class_name : classId;
  } catch(e) { return classId; }
}

function getGradeIdForClass_(classId) {
  if (!classId) return '';
  try {
    const cls = sheetToObjects_(SHEET.CLASSES).find(c => c.class_id === classId);
    return cls ? String(cls.grade_id || '') : '';
  } catch(e) { return ''; }
}

// ===================================================================
// ★ 新規: 氏名ドロップダウン用リスト取得（認証不要）
// ===================================================================

/**
 * 教員名一覧を返す（ログイン画面のドロップダウン用）
 * パスワード未設定かどうかも含める
 */
function getTeacherList() {
  try {
    const classes = sheetToObjects_(SHEET.CLASSES);
    return safeSerialize_(
      sheetToObjects_(SHEET.TEACHERS)
        .filter(r => r.is_active !== false)
        .map(r => {
          const cls = classes.find(c => c.class_id === r.class_id);
          return {
            name:        String(r.name       || ''),
            class_name:  cls ? String(cls.class_name) : '',
            hasPassword: !!(r.password_hash && String(r.password_hash).trim()),
          };
        })
        .sort((a,b) => a.name.localeCompare(b.name, 'ja'))
    );
  } catch(e) { throw new Error('教員一覧の取得に失敗しました'); }
}

/**
 * 管理者名一覧を返す（ログイン画面のドロップダウン用）
 */
function getAdminList() {
  try {
    return safeSerialize_(
      sheetToObjects_(SHEET.ADMINS)
        .filter(r => r.is_active !== false)
        .map(r => ({
          name:        String(r.name || ''),
          hasPassword: !!(r.password_hash && String(r.password_hash).trim()),
        }))
        .sort((a,b) => a.name.localeCompare(b.name, 'ja'))
    );
  } catch(e) { throw new Error('管理者一覧の取得に失敗しました'); }
}

// ===================================================================
// ★ 新規: 氏名でログイン・パスワード登録
// ===================================================================

/**
 * 氏名でログイン（教師・管理者共通）
 * @param {string} name   表示氏名
 * @param {string} role   'teacher' | 'admin'
 * @param {string} password 平文パスワード
 */
function loginByName(name, role, password) {
  try {
    const isAdmin = (role === 'admin');
    const shName  = isAdmin ? SHEET.ADMINS : SHEET.TEACHERS;
    const idKey   = isAdmin ? 'admin_id'   : 'teacher_id';
    const user    = sheetToObjects_(shName).find(r =>
      String(r.name).trim() === String(name).trim() && r.is_active !== false
    );
    if (!user) return { success:false, message:'氏名が見つかりません。' };
    if (!user.password_hash || !String(user.password_hash).trim())
      return { success:false, needsSetup:true };
    if (!verifyPassword_(password, String(user.password_hash)))
      return { success:false, message:'パスワードが正しくありません。' };
    const classId   = isAdmin ? '' : String(user.class_id || '');
    const className = classId ? getClassName_(classId) : '';
    const gradeId   = classId ? getGradeIdForClass_(classId) : '';
    const token     = createSession_(String(user[idKey]), role, user.name, classId, className);
    return { success:true, token, name:user.name, classId, className, gradeId };
  } catch(e) { return { success:false, message:'ログインに失敗しました: ' + e.message }; }
}

/**
 * 氏名で初回パスワードを登録してセッションを発行する
 * @param {string} name
 * @param {string} role   'teacher' | 'admin'
 * @param {string} password
 */
function registerPasswordByName(name, role, password) {
  try {
    if (!password || password.trim().length < 4)
      return { success:false, message:'パスワードは4文字以上で設定してください。' };
    const isAdmin  = (role === 'admin');
    const shName   = isAdmin ? SHEET.ADMINS   : SHEET.TEACHERS;
    const idKey    = isAdmin ? 'admin_id'     : 'teacher_id';
    const sh       = sheet_(shName);
    const data     = sh.getDataRange().getValues();
    const headers  = data[0];
    const nameIdx  = headers.indexOf('name');
    const idIdx    = headers.indexOf(idKey);
    const hashIdx  = headers.indexOf('password_hash');
    const planIdx  = headers.indexOf('password_plain');
    const clsIdx   = isAdmin ? -1 : headers.indexOf('class_id');
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][nameIdx]).trim() !== String(name).trim()) continue;
      sh.getRange(i+1, hashIdx+1).setValue(hashPassword_(password));
      if (planIdx >= 0) sh.getRange(i+1, planIdx+1).setValue(password);
      const id        = String(data[i][idIdx]);
      const classId   = clsIdx >= 0 ? String(data[i][clsIdx] || '') : '';
      const className = classId ? getClassName_(classId) : '';
      const gradeId   = classId ? getGradeIdForClass_(classId) : '';
      const token     = createSession_(id, role, name, classId, className);
      return { success:true, token, name, classId, className, gradeId };
    }
    return { success:false, message:'氏名が見つかりません。' };
  } catch(e) { return { success:false, message:'パスワード登録に失敗しました: ' + e.message }; }
}

// ===================================================================
// Step 4: 管理者CRUD
// ===================================================================

function requireAdmin_(token) {
  const sess = getSession_(token);
  if (!sess || sess.role !== 'admin') throw new Error('管理者権限が必要です。再ログインしてください。');
  return sess;
}

function getAdminDashboardData(token) {
  try {
    requireAdmin_(token);
    const responses = sheetToObjects_(SHEET.RESPONSES);
    const roundStats = [1,2,3].map(round => ({
      round,
      classCount: new Set(responses.filter(r => Number(r.round) === round).map(r => r.class_id)).size,
    }));
    return safeSerialize_({
      grades:   sheetToObjects_(SHEET.GRADES).sort((a,b) => Number(a.grade_number) - Number(b.grade_number)),
      classes:  sheetToObjects_(SHEET.CLASSES),
      students: sheetToObjects_(SHEET.STUDENTS),
      teachers: sheetToObjects_(SHEET.TEACHERS),
      roundStats,
    });
  } catch(e) { throw new Error('データの取得に失敗しました: ' + e.message); }
}

function upsertClass(token, data) {
  try {
    requireAdmin_(token);
    if (!data.grade_id || !data.class_name) return { success:false, message:'学年と学級名は必須です。' };
    if (data.class_id) {
      updateRow_(SHEET.CLASSES, 'class_id', data.class_id,
        { grade_id:data.grade_id, class_name:data.class_name, teacher_id:data.teacher_id||'', is_active:true });
    } else {
      appendObject_(SHEET.CLASSES, { class_id:genId_('CL'), grade_id:data.grade_id,
        class_name:data.class_name, teacher_id:data.teacher_id||'', is_active:true });
    }
    return { success:true };
  } catch(e) { return { success:false, message:'学級の保存に失敗しました: ' + e.message }; }
}

function upsertStudent(token, data) {
  try {
    requireAdmin_(token);
    if (!data.class_id || !data.student_number || !data.student_name)
      return { success:false, message:'学級・出席番号・氏名は必須です。' };
    if (data.student_id) {
      updateRow_(SHEET.STUDENTS, 'student_id', data.student_id,
        { class_id:data.class_id, student_number:data.student_number, student_name:data.student_name, is_active:true });
    } else {
      appendObject_(SHEET.STUDENTS, { student_id:genId_('STU'), class_id:data.class_id,
        student_number:data.student_number, student_name:data.student_name, is_active:true, created_at:nowStr_() });
    }
    return { success:true };
  } catch(e) { return { success:false, message:'児童の保存に失敗しました: ' + e.message }; }
}

function upsertTeacher(token, data) {
  try {
    requireAdmin_(token);
    if (!data.teacher_id || !data.name) return { success:false, message:'教師IDと氏名は必須です。' };
    const exists = sheetToObjects_(SHEET.TEACHERS).some(r => String(r.teacher_id).trim() === String(data.teacher_id).trim());
    if (exists) {
      updateRow_(SHEET.TEACHERS, 'teacher_id', data.teacher_id,
        { name:data.name, class_id:data.class_id||'', role:data.role||'teacher', is_active:true });
    } else {
      appendObject_(SHEET.TEACHERS, { teacher_id:data.teacher_id, name:data.name,
        class_id:data.class_id||'', password_hash:'', password_plain:'',
        role:data.role||'teacher', is_active:true, created_at:nowStr_() });
    }
    return { success:true };
  } catch(e) { return { success:false, message:'教員の保存に失敗しました: ' + e.message }; }
}

function deleteRecords(token, sheetName, ids) {
  try {
    requireAdmin_(token);
    const ALLOWED = { [SHEET.CLASSES]:'class_id', [SHEET.STUDENTS]:'student_id', [SHEET.TEACHERS]:'teacher_id' };
    if (!ALLOWED[sheetName]) return { success:false, message:'削除が許可されていないシートです。' };
    if (!ids || !ids.length)  return { success:false, message:'削除対象のIDが指定されていません。' };
    const sh    = sheet_(sheetName);
    const data  = sh.getDataRange().getValues();
    const idIdx = data[0].indexOf(ALLOWED[sheetName]);
    const toDelete = [];
    for (let i = 1; i < data.length; i++) {
      if (ids.includes(String(data[i][idIdx]).trim())) toDelete.push(i + 1);
    }
    toDelete.reverse().forEach(rowNum => sh.deleteRow(rowNum));
    return { success:true, deleted:toDelete.length };
  } catch(e) { return { success:false, message:'削除に失敗しました: ' + e.message }; }
}

function resetPasswords(token, teacherIds) {
  try {
    requireAdmin_(token);
    if (!teacherIds || !teacherIds.length) return { success:false, message:'対象IDが指定されていません。' };
    const sh = sheet_(SHEET.TEACHERS);
    const data = sh.getDataRange().getValues();
    const h = data[0];
    const tidIdx = h.indexOf('teacher_id');
    const hashIdx = h.indexOf('password_hash');
    const planIdx = h.indexOf('password_plain');
    let count = 0;
    for (let i = 1; i < data.length; i++) {
      if (!teacherIds.includes(String(data[i][tidIdx]).trim())) continue;
      if (hashIdx >= 0) sh.getRange(i+1, hashIdx+1).setValue('');
      if (planIdx >= 0) sh.getRange(i+1, planIdx+1).setValue('');
      count++;
    }
    return { success:true, reset:count };
  } catch(e) { return { success:false, message:'リセットに失敗しました: ' + e.message }; }
}

function setCurrentRound(token, round) {
  try {
    requireAdmin_(token);
    const r = Number(round);
    if (r < 1 || r > 3) return { success:false, message:'調査回は1〜3の範囲で指定してください。' };
    setConfig('current_round', String(r));
    return { success:true, round:r };
  } catch(e) { return { success:false, message:'設定に失敗しました: ' + e.message }; }
}

function getPasswordList(token) {
  try {
    requireAdmin_(token);
    const classes = sheetToObjects_(SHEET.CLASSES);
    const teachers = sheetToObjects_(SHEET.TEACHERS)
      .filter(r => r.is_active !== false)
      .map(r => {
        const cls = classes.find(c => c.class_id === r.class_id);
        return {
          teacher_id:     String(r.teacher_id    || ''),
          name:           String(r.name           || ''),
          class_name:     cls ? String(cls.class_name) : '',
          password_plain: String(r.password_plain || ''),
          hasPassword:    !!(r.password_hash && String(r.password_hash).trim()),
        };
      })
      .sort((a,b) => a.teacher_id.localeCompare(b.teacher_id, 'ja'));
    return safeSerialize_({ teachers });
  } catch(e) { throw new Error('パスワード一覧の取得に失敗しました: ' + e.message); }
}

function bulkUpsertStudents(token, classId, csvText) {
  try {
    requireAdmin_(token);
    if (!classId) return { success:false, message:'学級を選択してください。' };
    const lines = (csvText || '').trim().split('\n').filter(l => l.trim());
    if (!lines.length) return { success:false, message:'CSVデータが空です。' };
    const startIdx = isNaN(lines[0].split(',')[0].trim()) ? 1 : 0;
    const sh = sheet_(SHEET.STUDENTS);
    const now = nowStr_();
    let count = 0;
    for (let i = startIdx; i < lines.length; i++) {
      const parts = lines[i].split(',').map(s => s.trim().replace(/^["']|["']$/g, ''));
      if (parts.length < 2) continue;
      const num = String(parts[0]).trim(), name = String(parts[1]).trim();
      if (!num || !name) continue;
      const existing = sheetToObjects_(SHEET.STUDENTS)
        .find(r => r.class_id === classId && String(r.student_number) === num);
      if (existing) {
        updateRow_(SHEET.STUDENTS, 'student_id', existing.student_id, { student_name:name, is_active:true });
      } else {
        sh.appendRow([genId_('STU'), classId, num, name, true, now]);
      }
      count++;
    }
    return { success:true, count };
  } catch(e) { return { success:false, message:'取込に失敗しました: ' + e.message }; }
}

// ===================================================================
// Step 5: レポート集計・AI連携
// ===================================================================

function requireAuth_(token) {
  const sess = getSession_(token);
  if (!sess) throw new Error('セッションが無効です。再ログインしてください。');
  return sess;
}

function calcCatScores_(responses, qCatMap) {
  const CAT = ['主体的','協働的','個別最適'];
  const scores = {};
  CAT.forEach(cat => {
    const qIds = Object.entries(qCatMap).filter(([,c]) => c === cat).map(([id]) => id);
    const catResps = responses.filter(r => qIds.includes(r.question_id));
    if (!catResps.length) { scores[cat] = null; return; }
    const avg = catResps.reduce((s, r) => s + Number(r.score), 0) / catResps.length;
    scores[cat] = Math.round(((avg - 1) / 3 * 100) * 10) / 10; // 0-100%
  });
  return scores;
}

function getReportData(token, classId) {
  try {
    requireAuth_(token);
    const classes   = sheetToObjects_(SHEET.CLASSES);
    const grades    = sheetToObjects_(SHEET.GRADES);
    const questions = sheetToObjects_(SHEET.QUESTIONS);
    const responses = sheetToObjects_(SHEET.RESPONSES).filter(r => r.class_id === classId);
    const reports   = sheetToObjects_(SHEET.REPORTS);
    const messages  = sheetToObjects_(SHEET.MESSAGES);

    const cls   = classes.find(c => c.class_id === classId);
    const grade = cls ? grades.find(g => g.grade_id === cls.grade_id) : null;

    const qCatMap = {};
    questions.forEach(q => { if (!qCatMap[q.question_id]) qCatMap[q.question_id] = q.category; });

    const roundData = {};
    [1,2,3].forEach(r => {
      const rResps = responses.filter(rr => Number(rr.round) === r);
      roundData[r] = {
        answeredCount: new Set(rResps.map(rr => rr.student_id)).size,
        scores:        calcCatScores_(rResps, qCatMap),
      };
    });

    const aiCaches = {};
    [1,2,3].forEach(r => {
      const cache = reports.find(rr => rr.class_id === classId && Number(rr.round) === r);
      aiCaches[r] = cache
        ? { growth:cache.growth_text, challenge:cache.challenge_text, generatedAt:cache.generated_at }
        : null;
    });

    const msgs = {};
    [1,2,3].forEach(r => {
      const m = messages.find(mm =>
        (mm.class_id === classId || mm.class_id === 'ALL') && Number(mm.round) === r
      );
      msgs[r] = m ? String(m.message) : '';
    });

    return safeSerialize_({
      classId,
      className:    cls   ? cls.class_name  : classId,
      gradeName:    grade ? grade.grade_name : '',
      schoolName:   getConfig('school_name') || '○○小学校',
      surveyTitle:  getConfig('survey_title') || 'アンケート',
      currentRound: getCurrentRound(),
      roundData,
      aiCaches,
      messages: msgs,
    });
  } catch(e) { throw new Error('レポートデータの取得に失敗しました: ' + e.message); }
}

function generateAiAnalysis(token, classId, round) {
  try {
    requireAuth_(token);
    const apiKey = getConfig('gemini_api_key');
    if (!apiKey || !String(apiKey).trim())
      return { success:false, message:'APIキーが設定されていません。スプレッドシートの「設定」シートで gemini_api_key を入力してください。' };

    const rd   = getReportData(token, classId);
    const rn   = Number(round);
    const cur  = rd.roundData[rn];
    const prev = rn > 1 ? rd.roundData[rn-1] : null;

    const CAT = ['主体的','協働的','個別最適'];
    const scoreLines = CAT.map(cat => {
      const s    = cur.scores[cat];
      const p    = prev ? prev.scores[cat] : null;
      const sStr = s !== null ? s.toFixed(1) + '%' : 'データなし';
      let diff   = '';
      if (s !== null && p !== null) {
        const d = (s - p).toFixed(1);
        diff = Number(d) >= 0 ? '（前回比 +' + d + '% ↑）' : '（前回比 ' + d + '% ↓）';
      }
      return '- ' + cat + 'な学び: ' + sStr + diff;
    }).join('\n');

    const prompt =
      'あなたは小学校教育の専門アドバイザーです。\n' +
      '以下のアンケート集計データをもとに、この学級の「成長点」と「課題点」を\n' +
      'それぞれ100〜150字程度で分析してください。\n\n' +
      '【必須条件】以下の3つの観点のうち必ず1つ以上を含めてください：\n' +
      '① 心理学的観点（心理的安全性・自己効力感・フロー状態など）\n' +
      '② 行動経済学的観点（ナッジ・現状維持バイアス・社会的証明など）\n' +
      '③ 非認知能力の観点（レジリエンス・自己制御・メタ認知など）\n\n' +
      '【集計データ】\n' +
      '学校: ' + rd.schoolName + '\n' +
      '学級: ' + rd.gradeName + ' ' + rd.className + '\n' +
      '第' + rn + '回 回答者数: ' + cur.answeredCount + '名\n\n' +
      'カテゴリ別スコア（10段階）:\n' + scoreLines + '\n\n' +
      '【出力ルール】\n' +
      '・必ず以下のJSON形式のみで出力すること\n' +
      '・前置き・後書き・説明文・マークダウン記号（```など）は一切不要\n' +
      '・日本語で出力すること\n\n' +
      '{"growth":"ここに成長点100〜150字","challenge":"ここに課題点100〜150字"}';

    // ── Gemini API 呼び出し ───────────────────────────────
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key='
      + String(apiKey).trim();

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      headers: { 'Content-Type': 'application/json' },
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: {
          temperature:      0.7,
          maxOutputTokens:  4096,
          responseMimeType: 'application/json',
        },
      }),
      muteHttpExceptions: true,
    });

    const code    = res.getResponseCode();
    const resData = JSON.parse(res.getContentText());

    if (code !== 200) {
      const errMsg = resData.error ? resData.error.message : '不明なエラー';
      return { success:false, message:'Gemini APIエラー (' + code + '): ' + errMsg };
    }

    // レスポンスからテキストを取得
    const rawText = (
      resData.candidates &&
      resData.candidates[0] &&
      resData.candidates[0].content &&
      resData.candidates[0].content.parts &&
      resData.candidates[0].content.parts[0].text
    ) ? resData.candidates[0].content.parts[0].text : '';

    // JSON抽出：マークダウン・改行・余分なテキストを除去して
    // {"growth":"...","challenge":"..."} の部分だけ取り出す
    let parsed;
    try {
      // パターン1: マークダウン除去後にそのままパース
      let clean = rawText.trim()
        .replace(/^```json\s*/i, '')
        .replace(/\s*```\s*$/,   '')
        .trim();
      try {
        parsed = JSON.parse(clean);
      } catch(e1) {
        // パターン2: テキスト内から最初の { ～ 最後の } を抽出
        const start = rawText.indexOf('{');
        const end   = rawText.lastIndexOf('}');
        if (start !== -1 && end !== -1 && end > start) {
          try {
            parsed = JSON.parse(rawText.slice(start, end + 1));
          } catch(e2) {
            // パターン3: growthとchallengeを個別に抽出（最後の " まで取得）
            const gMatch = rawText.match(/"growth"\s*:\s*"((?:[^"\\]|\\.)*)"/);
            const cMatch = rawText.match(/"challenge"\s*:\s*"((?:[^"\\]|\\.)*)"/);
            if (gMatch && cMatch) {
              parsed = {
                growth:    gMatch[1].replace(/\\n/g,'\n').replace(/\\"/g,'"'),
                challenge: cMatch[1].replace(/\\n/g,'\n').replace(/\\"/g,'"'),
              };
            } else {
              return { success:false, message:'AIの応答を解析できませんでした。再度お試しください。\n\n応答の先頭:\n' + rawText.slice(0, 300) };
            }
          }
        } else {
          return { success:false, message:'AIの応答にJSONが含まれていませんでした。再度お試しください。' };
        }
      }
    } catch(je) {
      return { success:false, message:'AIの応答を解析できませんでした。再度お試しください。\n\nGeminiの応答:\n' + rawText.slice(0, 200) };
    }

    if (!parsed || !parsed.growth || !parsed.challenge) {
      return { success:false, message:'AIの応答にgrowth/challengeが含まれていませんでした。再度お試しください。' };
    }

    // ── キャッシュに保存 ─────────────────────────────────
    const sh  = sheet_(SHEET.REPORTS);
    const now = nowStr_();
    const existing = sheetToObjects_(SHEET.REPORTS)
      .find(r => r.class_id === classId && Number(r.round) === rn);
    if (existing) {
      updateRow_(SHEET.REPORTS, 'report_id', existing.report_id,
        { growth_text:parsed.growth, challenge_text:parsed.challenge, generated_at:now });
    } else {
      sh.appendRow([genId_('RPT'), classId, rn, parsed.growth, parsed.challenge, now]);
    }
    return { success:true, growth:parsed.growth, challenge:parsed.challenge, generatedAt:now };
  } catch(e) { return { success:false, message:'AI分析に失敗しました: ' + e.message }; }
}

function saveMessage(token, classId, round, message) {
  try {
    requireAuth_(token);
    const sh  = sheet_(SHEET.MESSAGES);
    const now = nowStr_();
    const r   = Number(round);
    const data = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0]];
    const h   = data[0];
    const clsIdx = h.indexOf('class_id');
    const rndIdx = h.indexOf('round');
    const msgIdx = h.indexOf('message');
    const updIdx = h.indexOf('updated_at');
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][clsIdx]) === classId && Number(data[i][rndIdx]) === r) {
        if (msgIdx >= 0) sh.getRange(i+1, msgIdx+1).setValue(message);
        if (updIdx >= 0) sh.getRange(i+1, updIdx+1).setValue(now);
        return { success:true };
      }
    }
    sh.appendRow([classId, r, message, now]);
    return { success:true };
  } catch(e) { return { success:false, message:'メッセージの保存に失敗しました: ' + e.message }; }
}

function getAllClassesReport(token, round) {
  try {
    requireAuth_(token);
    const classes   = sheetToObjects_(SHEET.CLASSES);
    const grades    = sheetToObjects_(SHEET.GRADES);
    const responses = sheetToObjects_(SHEET.RESPONSES);
    const questions = sheetToObjects_(SHEET.QUESTIONS);
    const rn        = Number(round);
    const qCatMap   = {};
    questions.forEach(q => { if (!qCatMap[q.question_id]) qCatMap[q.question_id] = q.category; });

    const result = classes.map(cls => {
      const grade   = grades.find(g => g.grade_id === cls.grade_id);
      const rResps  = responses.filter(r => r.class_id === cls.class_id && Number(r.round) === rn);
      return {
        class_id:      cls.class_id,
        class_name:    cls.class_name,
        grade_name:    grade ? grade.grade_name : '',
        grade_number:  grade ? Number(grade.grade_number) : 99,
        answeredCount: new Set(rResps.map(r => r.student_id)).size,
        scores:        calcCatScores_(rResps, qCatMap),
      };
    }).sort((a,b) =>
      a.grade_number !== b.grade_number
        ? a.grade_number - b.grade_number
        : a.class_name.localeCompare(b.class_name, 'ja')
    );

    const CAT = ['主体的','協働的','個別最適'];
    const schoolScores = {};
    CAT.forEach(cat => {
      const vals = result.map(r => r.scores[cat]).filter(v => v !== null);
      schoolScores[cat] = vals.length ? Math.round(vals.reduce((s,v) => s+v, 0) / vals.length * 10) / 10 : null;
    });

    return safeSerialize_({ classes:result, schoolScores });
  } catch(e) { throw new Error('全学級データの取得に失敗しました: ' + e.message); }
}

// ===================================================================
// 共通ヘルパー：Gemini API呼び出し・AIキャッシュ保存
// ===================================================================

function callGeminiApi_(prompt) {
  const apiKey = getConfig('gemini_api_key');
  if (!apiKey || !String(apiKey).trim())
    return { success:false, message:'APIキーが設定されていません。設定シートで gemini_api_key を入力してください。' };
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=' + String(apiKey).trim();
  const res = UrlFetchApp.fetch(url, {
    method: 'post', headers: { 'Content-Type': 'application/json' },
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: { temperature:0.7, maxOutputTokens:4096, responseMimeType:'application/json' },
    }),
    muteHttpExceptions: true,
  });
  const code = res.getResponseCode();
  const resData = JSON.parse(res.getContentText());
  if (code !== 200) return { success:false, message:'Gemini APIエラー (' + code + '): ' + (resData.error ? resData.error.message : '不明') };
  const rawText = (resData.candidates && resData.candidates[0] && resData.candidates[0].content && resData.candidates[0].content.parts && resData.candidates[0].content.parts[0].text) ? resData.candidates[0].content.parts[0].text : '';
  let parsed;
  try {
    let clean = rawText.trim().replace(/^```json\s*/i,'').replace(/\s*```\s*$/,'').trim();
    try { parsed = JSON.parse(clean); }
    catch(e1) {
      const s = rawText.indexOf('{'), nd = rawText.lastIndexOf('}');
      if (s !== -1 && nd > s) {
        try { parsed = JSON.parse(rawText.slice(s, nd+1)); }
        catch(e2) {
          const gm = rawText.match(/"growth"\s*:\s*"((?:[^"\\]|\\.)*)"/);
          const cm = rawText.match(/"challenge"\s*:\s*"((?:[^"\\]|\\.)*)"/);
          if (gm && cm) parsed = { growth:gm[1].replace(/\\n/g,'\n'), challenge:cm[1].replace(/\\n/g,'\n') };
          else return { success:false, message:'AIの応答を解析できませんでした。再度お試しください。' };
        }
      } else return { success:false, message:'AIの応答にJSONが含まれていません。' };
    }
  } catch(je) { return { success:false, message:'AIの応答を解析できませんでした。' }; }
  if (!parsed || !parsed.growth || !parsed.challenge) return { success:false, message:'AIの応答が不完全でした。再度お試しください。' };
  return { success:true, growth:parsed.growth, challenge:parsed.challenge };
}

function saveAiCache_(cacheKey, round, growth, challenge) {
  const sh  = sheet_(SHEET.REPORTS);
  const now = nowStr_();
  const rn  = Number(round);
  const existing = sheetToObjects_(SHEET.REPORTS).find(r => r.class_id === cacheKey && Number(r.round) === rn);
  if (existing) {
    updateRow_(SHEET.REPORTS, 'report_id', existing.report_id, { growth_text:growth, challenge_text:challenge, generated_at:now });
  } else {
    sh.appendRow([genId_('RPT'), cacheKey, rn, growth, challenge, now]);
  }
  return now;
}

function buildAiCaches_(cacheKey, reports) {
  const caches = {};
  [1,2,3].forEach(r => {
    const c = reports.find(rr => rr.class_id === cacheKey && Number(rr.round) === r);
    caches[r] = c ? { growth:c.growth_text, challenge:c.challenge_text, generatedAt:c.generated_at } : null;
  });
  return caches;
}

function buildMessages_(cacheKey, messages) {
  const msgs = {};
  [1,2,3].forEach(r => {
    const m = messages.find(mm => mm.class_id === cacheKey && Number(mm.round) === r);
    msgs[r] = m ? String(m.message) : '';
  });
  return msgs;
}

function buildRoundData_(responses, qCatMap) {
  const roundData = {};
  [1,2,3].forEach(r => {
    const rResps = responses.filter(rr => Number(rr.round) === r);
    roundData[r] = { answeredCount: new Set(rResps.map(rr => rr.student_id)).size, scores: calcCatScores_(rResps, qCatMap) };
  });
  return roundData;
}

// ===================================================================
// 学年・学級一覧取得（閲覧・選択用）
// ===================================================================

function getGradesAndClasses(token) {
  try {
    requireAuth_(token);
    const grades   = sheetToObjects_(SHEET.GRADES).sort((a,b) => Number(a.grade_number) - Number(b.grade_number));
    const classes  = sheetToObjects_(SHEET.CLASSES).filter(c => c.is_active !== false);
    const students = sheetToObjects_(SHEET.STUDENTS).filter(s => s.is_active !== false);
    const responses = sheetToObjects_(SHEET.RESPONSES);
    const rn = getCurrentRound();
    const gradesWithClasses = grades.map(g => ({
      grade_id:     g.grade_id,
      grade_name:   g.grade_name,
      grade_number: Number(g.grade_number),
      classes: classes
        .filter(c => c.grade_id === g.grade_id)
        .sort((a,b) => a.class_name.localeCompare(b.class_name,'ja'))
        .map(c => ({
          class_id:      c.class_id,
          class_name:    c.class_name,
          studentCount:  students.filter(s => s.class_id === c.class_id).length,
          answeredCount: new Set(responses.filter(r => r.class_id === c.class_id && Number(r.round) === rn).map(r => r.student_id)).size,
          students: students
            .filter(s => s.class_id === c.class_id)
            .sort((a,b) => Number(a.student_number) - Number(b.student_number))
            .map(s => ({ student_id:s.student_id, student_name:s.student_name, student_number:s.student_number })),
        })),
    }));
    return safeSerialize_({ grades:gradesWithClasses, currentRound:rn });
  } catch(e) { throw new Error('学年・学級一覧の取得に失敗しました: ' + e.message); }
}

/**
 * 学校全体の全回次スコア・AIキャッシュ・メッセージを返す
 */
function getSchoolReport(token) {
  try {
    requireAuth_(token);
    const responses = sheetToObjects_(SHEET.RESPONSES);
    const questions = sheetToObjects_(SHEET.QUESTIONS);
    const reports   = sheetToObjects_(SHEET.REPORTS);
    const messages  = sheetToObjects_(SHEET.MESSAGES);

    const qCatMap = {};
    questions.forEach(q => { if (!qCatMap[q.question_id]) qCatMap[q.question_id] = q.category; });

    const roundData = {};
    [1,2,3].forEach(r => {
      const rResps = responses.filter(rr => Number(rr.round) === r);
      roundData[r] = {
        answeredCount: new Set(rResps.map(rr => rr.class_id)).size, // 回答学級数
        scores: calcCatScores_(rResps, qCatMap),
      };
    });

    const aiCaches = {};
    [1,2,3].forEach(r => {
      const cache = reports.find(rr => rr.class_id === 'SCHOOL' && Number(rr.round) === r);
      aiCaches[r] = cache
        ? { growth:cache.growth_text, challenge:cache.challenge_text, generatedAt:cache.generated_at }
        : null;
    });

    const msgs = {};
    [1,2,3].forEach(r => {
      const m = messages.find(mm => mm.class_id === 'SCHOOL' && Number(mm.round) === r);
      msgs[r] = m ? String(m.message) : '';
    });

    return safeSerialize_({
      classId:      'SCHOOL',
      className:    '学校全体',
      gradeName:    '',
      schoolName:   getConfig('school_name')  || '○○小学校',
      surveyTitle:  getConfig('survey_title') || 'アンケート',
      currentRound: getCurrentRound(),
      roundData,
      aiCaches,
      messages: msgs,
    });
  } catch(e) { throw new Error('学校全体データの取得に失敗しました: ' + e.message); }
}

/**
 * 学校全体のAI考察を生成してキャッシュに保存する（class_id = 'SCHOOL'）
 */
function generateSchoolAiAnalysis(token, round) {
  try {
    requireAuth_(token);
    const apiKey = getConfig('gemini_api_key');
    if (!apiKey || !String(apiKey).trim())
      return { success:false, message:'APIキーが設定されていません。' };

    const rd   = getSchoolReport(token);
    const rn   = Number(round);
    const cur  = rd.roundData[rn];
    const prev = rn > 1 ? rd.roundData[rn-1] : null;

    const CAT = ['主体的','協働的','個別最適'];
    const scoreLines = CAT.map(cat => {
      const s    = cur.scores[cat];
      const p    = prev ? prev.scores[cat] : null;
      const sStr = s !== null ? s.toFixed(1) + '%' : 'データなし';
      let diff   = '';
      if (s !== null && p !== null) {
        const d = (s - p).toFixed(1);
        diff = Number(d) >= 0 ? '（前回比 +' + d + '% ↑）' : '（前回比 ' + d + '% ↓）';
      }
      return '- ' + cat + 'な学び: ' + sStr + diff;
    }).join('\n');

    const prompt =
      'あなたは小学校教育の専門アドバイザーです。\n' +
      '以下は学校全体のアンケート集計データです。学校全体の傾向として「成長点」と「課題点」を\n' +
      'それぞれ100〜150字程度で分析してください。\n\n' +
      '【必須条件】以下の3つの観点のうち必ず1つ以上を含めてください：\n' +
      '① 心理学的観点（心理的安全性・自己効力感・フロー状態など）\n' +
      '② 行動経済学的観点（ナッジ・現状維持バイアス・社会的証明など）\n' +
      '③ 非認知能力の観点（レジリエンス・自己制御・メタ認知など）\n\n' +
      '【集計データ】\n' +
      '学校: ' + rd.schoolName + '\n' +
      '第' + rn + '回 回答学級数: ' + cur.answeredCount + '学級\n\n' +
      'カテゴリ別スコア:\n' + scoreLines + '\n\n' +
      '【出力ルール】\n' +
      '・必ず以下のJSON形式のみで出力\n' +
      '・前置き・後書き・マークダウン記号は一切不要\n\n' +
      '{"growth":"成長点100〜150字","challenge":"課題点100〜150字"}';

    const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key='
      + String(apiKey).trim();

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      headers: { 'Content-Type': 'application/json' },
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { temperature:0.7, maxOutputTokens:4096, responseMimeType:'application/json' },
      }),
      muteHttpExceptions: true,
    });

    const code    = res.getResponseCode();
    const resData = JSON.parse(res.getContentText());
    if (code !== 200) {
      const errMsg = resData.error ? resData.error.message : '不明なエラー';
      return { success:false, message:'Gemini APIエラー (' + code + '): ' + errMsg };
    }

    const rawText = (
      resData.candidates &&
      resData.candidates[0] &&
      resData.candidates[0].content &&
      resData.candidates[0].content.parts &&
      resData.candidates[0].content.parts[0].text
    ) ? resData.candidates[0].content.parts[0].text : '';

    let parsed;
    try {
      let clean = rawText.trim().replace(/^```json\s*/i,'').replace(/\s*```\s*$/,'').trim();
      try { parsed = JSON.parse(clean); }
      catch(e1) {
        const start = rawText.indexOf('{'), end = rawText.lastIndexOf('}');
        if (start !== -1 && end > start) {
          try { parsed = JSON.parse(rawText.slice(start, end+1)); }
          catch(e2) {
            const gm = rawText.match(/"growth"\s*:\s*"((?:[^"\\]|\\.)*)"/);
            const cm = rawText.match(/"challenge"\s*:\s*"((?:[^"\\]|\\.)*)"/);
            if (gm && cm) parsed = { growth:gm[1].replace(/\\n/g,'\n'), challenge:cm[1].replace(/\\n/g,'\n') };
            else return { success:false, message:'AIの応答を解析できませんでした。再度お試しください。' };
          }
        } else { return { success:false, message:'AIの応答にJSONが含まれていませんでした。' }; }
      }
    } catch(je) { return { success:false, message:'AIの応答を解析できませんでした。' }; }

    if (!parsed || !parsed.growth || !parsed.challenge)
      return { success:false, message:'AIの応答が不完全でした。再度お試しください。' };

    // class_id='SCHOOL'でキャッシュに保存
    const sh  = sheet_(SHEET.REPORTS);
    const now = nowStr_();
    const existing = sheetToObjects_(SHEET.REPORTS)
      .find(r => r.class_id === 'SCHOOL' && Number(r.round) === rn);
    if (existing) {
      updateRow_(SHEET.REPORTS, 'report_id', existing.report_id,
        { growth_text:parsed.growth, challenge_text:parsed.challenge, generated_at:now });
    } else {
      sh.appendRow([genId_('RPT'), 'SCHOOL', rn, parsed.growth, parsed.challenge, now]);
    }
    return { success:true, growth:parsed.growth, challenge:parsed.challenge, generatedAt:now };
  } catch(e) { return { success:false, message:'AI分析に失敗しました: ' + e.message }; }
}

// ===================================================================
// 学年・児童個別レポート関数
// ===================================================================

/** 学級内の児童一覧を返す（ドロップダウン用、認証必要） */
function getStudentsForClass(token, classId) {
  try {
    requireAuth_(token);
    return safeSerialize_(
      sheetToObjects_(SHEET.STUDENTS)
        .filter(r => r.class_id === classId && r.is_active !== false)
        .map(r => ({
          student_id:     String(r.student_id     || ''),
          student_name:   String(r.student_name   || ''),
          student_number: String(r.student_number || ''),
        }))
        .sort((a,b) => Number(a.student_number) - Number(b.student_number))
    );
  } catch(e) { throw new Error('児童一覧の取得に失敗しました: ' + e.message); }
}

/** 学年全体レポートを返す */
function getGradeReport(token, gradeId) {
  try {
    requireAuth_(token);
    const grades    = sheetToObjects_(SHEET.GRADES);
    const classes   = sheetToObjects_(SHEET.CLASSES).filter(c => c.grade_id === gradeId && c.is_active !== false);
    const questions = sheetToObjects_(SHEET.QUESTIONS);
    const classIds  = classes.map(c => c.class_id);
    const responses = sheetToObjects_(SHEET.RESPONSES).filter(r => classIds.includes(r.class_id));
    const reports   = sheetToObjects_(SHEET.REPORTS);
    const messages  = sheetToObjects_(SHEET.MESSAGES);
    const grade     = grades.find(g => g.grade_id === gradeId);
    const cacheId   = 'GR_' + gradeId;
    const qCatMap   = {};
    questions.forEach(q => { if (!qCatMap[q.question_id]) qCatMap[q.question_id] = q.category; });
    const roundData = {};
    [1,2,3].forEach(r => {
      const rResps = responses.filter(rr => Number(rr.round) === r);
      roundData[r] = { answeredCount: new Set(rResps.map(rr => rr.student_id)).size, scores: calcCatScores_(rResps, qCatMap) };
    });
    const aiCaches = {};
    [1,2,3].forEach(r => {
      const cache = reports.find(rr => rr.class_id === cacheId && Number(rr.round) === r);
      aiCaches[r] = cache ? { growth:cache.growth_text, challenge:cache.challenge_text, generatedAt:cache.generated_at } : null;
    });
    const msgs = {};
    [1,2,3].forEach(r => { const m = messages.find(mm => mm.class_id === cacheId && Number(mm.round) === r); msgs[r] = m ? String(m.message) : ''; });
    return safeSerialize_({
      classId:cacheId, gradeId,
      className: grade ? grade.grade_name + '全体' : gradeId,
      gradeName: grade ? grade.grade_name : '',
      schoolName:getConfig('school_name')||'○○小学校', surveyTitle:getConfig('survey_title')||'アンケート',
      currentRound:getCurrentRound(), roundData, aiCaches, messages:msgs, isGrade:true,
    });
  } catch(e) { throw new Error('学年データの取得に失敗しました: ' + e.message); }
}

/** 児童個別レポートを返す */
function getStudentReport(token, studentId) {
  try {
    requireAuth_(token);
    const students  = sheetToObjects_(SHEET.STUDENTS);
    const classes   = sheetToObjects_(SHEET.CLASSES);
    const grades    = sheetToObjects_(SHEET.GRADES);
    const questions = sheetToObjects_(SHEET.QUESTIONS);
    const responses = sheetToObjects_(SHEET.RESPONSES).filter(r => r.student_id === studentId);
    const reports   = sheetToObjects_(SHEET.REPORTS);
    const messages  = sheetToObjects_(SHEET.MESSAGES);
    const student   = students.find(s => s.student_id === studentId);
    if (!student) throw new Error('児童が見つかりません');
    const cls     = classes.find(c => c.class_id === student.class_id);
    const grade   = cls ? grades.find(g => g.grade_id === cls.grade_id) : null;
    const cacheId = 'STU_' + studentId;
    const qCatMap = {};
    questions.forEach(q => { if (!qCatMap[q.question_id]) qCatMap[q.question_id] = q.category; });
    const roundData = {};
    [1,2,3].forEach(r => {
      const rResps = responses.filter(rr => Number(rr.round) === r);
      roundData[r] = { answeredCount: rResps.length > 0 ? 1 : 0, scores: calcCatScores_(rResps, qCatMap) };
    });
    const aiCaches = {};
    [1,2,3].forEach(r => {
      const cache = reports.find(rr => rr.class_id === cacheId && Number(rr.round) === r);
      aiCaches[r] = cache ? { growth:cache.growth_text, challenge:cache.challenge_text, generatedAt:cache.generated_at } : null;
    });
    const msgs = {};
    [1,2,3].forEach(r => { const m = messages.find(mm => mm.class_id === cacheId && Number(mm.round) === r); msgs[r] = m ? String(m.message) : ''; });
    return safeSerialize_({
      classId:cacheId, studentId,
      studentName:  String(student.student_name   || ''),
      studentNumber:String(student.student_number || ''),
      className:    cls   ? String(cls.class_name)  : '',
      gradeName:    grade ? String(grade.grade_name) : '',
      schoolName:getConfig('school_name')||'○○小学校', surveyTitle:getConfig('survey_title')||'アンケート',
      currentRound:getCurrentRound(), roundData, aiCaches, messages:msgs, isStudent:true,
    });
  } catch(e) { throw new Error('児童データの取得に失敗しました: ' + e.message); }
}

/** 学年全体のAI考察生成 */
function generateGradeAiAnalysis(token, gradeId, round) {
  return _generateAiForUnit_(token, 'GR_'+gradeId, round,
    function(rd, rn, cur, scoreLines){
      return 'あなたは小学校教育の専門アドバイザーです。以下は【学年全体】のアンケート集計データです。学年全体の傾向として「成長点」と「課題点」を100〜150字程度で分析してください。\n\n' +
        '【必須条件】① 心理学的観点 ② 行動経済学的観点 ③ 非認知能力の観点のうち1つ以上含める。\n\n' +
        '【集計データ】学校: '+rd.schoolName+' 学年: '+rd.gradeName+'\n第'+rn+'回 回答者数: '+cur.answeredCount+'名\nカテゴリ別スコア:\n'+scoreLines+'\n\n' +
        '【出力ルール】前置き・後書き不要。以下JSONのみ:\n{"growth":"成長点100〜150字","challenge":"課題点100〜150字"}';
    },
    function(){ return getGradeReport(token, gradeId); }
  );
}

/** 児童個別のAI考察生成 */
function generateStudentAiAnalysis(token, studentId, round) {
  return _generateAiForUnit_(token, 'STU_'+studentId, round,
    function(rd, rn, cur, scoreLines){
      return 'あなたは小学校教育の専門アドバイザーです。以下は【特定の児童1名】のデータです。担任教師が個別指導・個票配付に活用することを想定して「成長点」と「支援のポイント」を100〜150字程度で分析してください。\n\n' +
        '【必須条件】① 心理学的観点 ② 行動経済学的観点 ③ 非認知能力の観点のうち1つ以上含める。\n\n' +
        '【児童データ】学校: '+rd.schoolName+' '+rd.gradeName+' '+rd.className+' '+rd.studentNumber+'番 '+rd.studentName+'\n' +
        '第'+rn+'回 回答状況: '+(cur.answeredCount?'回答済み':'未回答')+'\nカテゴリ別スコア:\n'+scoreLines+'\n\n' +
        '【出力ルール】前置き・後書き不要。以下JSONのみ:\n{"growth":"成長点100〜150字","challenge":"支援のポイント100〜150字"}';
    },
    function(){ return getStudentReport(token, studentId); }
  );
}

/** AI考察生成の共通ロジック */
function _generateAiForUnit_(token, cacheId, round, promptFn, getDataFn) {
  try {
    requireAuth_(token);
    const apiKey = getConfig('gemini_api_key');
    if (!apiKey || !String(apiKey).trim()) return { success:false, message:'APIキーが設定されていません。' };
    const rd = getDataFn();
    const rn = Number(round);
    const cur = rd.roundData[rn], prev = rn > 1 ? rd.roundData[rn-1] : null;
    const CAT = ['主体的','協働的','個別最適'];
    const scoreLines = CAT.map(cat => {
      const s = cur.scores[cat], p = prev ? prev.scores[cat] : null;
      const sStr = (s!==null&&s!==undefined) ? s.toFixed(1)+'%' : 'データなし';
      let diff = '';
      if(s!==null&&s!==undefined&&p!==null&&p!==undefined){ const d=(s-p).toFixed(1); diff=Number(d)>=0?'（前回比 +'+d+'% ↑）':'（前回比 '+d+'% ↓）'; }
      return '- '+cat+'な学び: '+sStr+diff;
    }).join('\n');
    const prompt = promptFn(rd, rn, cur, scoreLines);
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key='+String(apiKey).trim();
    const res = UrlFetchApp.fetch(url, {
      method:'post', headers:{'Content-Type':'application/json'},
      payload:JSON.stringify({ contents:[{parts:[{text:prompt}]}], generationConfig:{temperature:0.7,maxOutputTokens:4096,responseMimeType:'application/json'} }),
      muteHttpExceptions:true,
    });
    const code = res.getResponseCode(), resData = JSON.parse(res.getContentText());
    if(code!==200) return { success:false, message:'Gemini APIエラー ('+code+'): '+(resData.error?resData.error.message:'不明') };
    const rawText = (resData.candidates&&resData.candidates[0]&&resData.candidates[0].content&&resData.candidates[0].content.parts&&resData.candidates[0].content.parts[0].text)?resData.candidates[0].content.parts[0].text:'';
    let parsed;
    try {
      let clean=rawText.trim().replace(/^```json\s*/i,'').replace(/\s*```\s*$/,'').trim();
      try { parsed=JSON.parse(clean); } catch(e1) {
        const s=rawText.indexOf('{'),ed=rawText.lastIndexOf('}');
        if(s!==-1&&ed>s){ try{parsed=JSON.parse(rawText.slice(s,ed+1));}catch(e2){ const gm=rawText.match(/"growth"\s*:\s*"((?:[^"\\]|\\.)*)"/),cm=rawText.match(/"challenge"\s*:\s*"((?:[^"\\]|\\.)*)"/); if(gm&&cm) parsed={growth:gm[1],challenge:cm[1]}; else return {success:false,message:'AIの応答を解析できませんでした。'}; } }
        else return {success:false,message:'AIの応答にJSONがありませんでした。'};
      }
    } catch(je){ return {success:false,message:'AIの応答を解析できませんでした。'}; }
    if(!parsed||!parsed.growth||!parsed.challenge) return {success:false,message:'AI応答が不完全です。再度お試しください。'};
    const sh=sheet_(SHEET.REPORTS), now=nowStr_();
    const existing=sheetToObjects_(SHEET.REPORTS).find(r=>r.class_id===cacheId&&Number(r.round)===rn);
    if(existing){ updateRow_(SHEET.REPORTS,'report_id',existing.report_id,{growth_text:parsed.growth,challenge_text:parsed.challenge,generated_at:now}); }
    else { sh.appendRow([genId_('RPT'),cacheId,rn,parsed.growth,parsed.challenge,now]); }
    return {success:true,growth:parsed.growth,challenge:parsed.challenge,generatedAt:now};
  } catch(e){ return {success:false,message:'AI分析に失敗しました: '+e.message}; }
}

/** 教師の担当学年情報を返す（teacher.html用） */
function getTeacherGradeInfo(token) {
  try {
    const sess = requireAuth_(token);
    if (!sess.classId) return safeSerialize_({ gradeId:'', gradeName:'', classes:[] });
    const classes = sheetToObjects_(SHEET.CLASSES);
    const grades  = sheetToObjects_(SHEET.GRADES);
    const myClass = classes.find(c => c.class_id === sess.classId);
    if (!myClass) return safeSerialize_({ gradeId:'', gradeName:'', classes:[] });
    const grade = grades.find(g => g.grade_id === myClass.grade_id);
    const gradeClasses = classes
      .filter(c => c.grade_id === myClass.grade_id && c.is_active !== false)
      .sort((a,b) => a.class_name.localeCompare(b.class_name,'ja'));
    return safeSerialize_({
      gradeId:   myClass.grade_id,
      gradeName: grade ? grade.grade_name : '',
      classes:   gradeClasses,
    });
  } catch(e) { return { gradeId:'', gradeName:'', classes:[] }; }
}

// ===================================================================
// 管理者ビュー用初期データ（ドロップダウン用）
// ===================================================================
function getAdminViewInit(token) {
  try {
    requireAdmin_(token);
    const grades   = sheetToObjects_(SHEET.GRADES).sort((a,b) => Number(a.grade_number)-Number(b.grade_number));
    const classes  = sheetToObjects_(SHEET.CLASSES).filter(c => c.is_active !== false);
    const students = sheetToObjects_(SHEET.STUDENTS).filter(s => s.is_active !== false)
      .map(s => {
        const cls = classes.find(c => c.class_id === s.class_id);
        return { student_id:String(s.student_id), student_name:String(s.student_name),
                 student_number:String(s.student_number), class_id:String(s.class_id),
                 class_name: cls ? String(cls.class_name) : '' };
      })
      .sort((a,b) => {
        if(a.class_id !== b.class_id) return a.class_id.localeCompare(b.class_id,'ja');
        return Number(a.student_number) - Number(b.student_number);
      });
    return safeSerialize_({ grades, classes, students });
  } catch(e) { throw new Error('管理者ビューデータの取得に失敗しました: ' + e.message); }
}

// ===================================================================
// サンプルデータ投入（初回セットアップ後に手動実行）
// ===================================================================
/**
 *  1. まず setupSpreadsheet() を実行してシートを作成する
 *  2. 次にこの insertSampleData() を実行する
 *
 * 【投入内容】
 *  ・学級マスタ : 1年1組〜6年1組（計6学級）
 *  ・児童名簿  : 各学年1名（計6名）※宮崎県の地名から命名
 *  ・教員一覧  : 担任6名（パスワード未設定）
 *  ・管理者    : 佐藤 研究主任（A001）に氏名更新
 *  ・回答データ: なし（未回答）
 */
function insertSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  // ── 事前チェック：シートが存在するか ─────────────────────
  const REQUIRED = ['学級マスタ','児童名簿','教員一覧','管理者一覧','学年マスタ'];
  const missing  = REQUIRED.filter(name => !ss.getSheetByName(name));
  if (missing.length > 0) {
    ui.alert(
      'エラー',
      '以下のシートが見つかりません。\n\n' + missing.join('\n') + '\n\n' +
      '先に setupSpreadsheet() を実行してからもう一度お試しください。',
      ui.ButtonSet.OK
    );
    return;
  }

  // ── 事前チェック：学年マスタにデータがあるか ─────────────
  const gradeSheet = ss.getSheetByName('学年マスタ');
  if (gradeSheet.getLastRow() < 2) {
    ui.alert('エラー', '学年マスタにデータがありません。\nsetupSpreadsheet() を先に実行してください。', ui.ButtonSet.OK);
    return;
  }

  // ── 重複チェック ─────────────────────────────────────────
  const clsSheet    = ss.getSheetByName('学級マスタ');
  const existingIds = clsSheet.getLastRow() >= 2
    ? clsSheet.getDataRange().getValues().slice(1).map(r => String(r[0]))
    : [];
  if (existingIds.includes('CL_1')) {
    const res = ui.alert('確認', 'サンプルデータがすでに存在します。\n重複して追加しますか？', ui.ButtonSet.YES_NO);
    if (res !== ui.Button.YES) return;
  }

  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ss");

  // ── 学級マスタ ────────────────────────────────────────────
  [
    ['CL_1','G1','1年1組','T001',true],
    ['CL_2','G2','2年1組','T002',true],
    ['CL_3','G3','3年1組','T003',true],
    ['CL_4','G4','4年1組','T004',true],
    ['CL_5','G5','5年1組','T005',true],
    ['CL_6','G6','6年1組','T006',true],
  ].forEach(r => clsSheet.appendRow(r));

  // ── 児童名簿（各学年1名） ─────────────────────────────────
  const stuSheet = ss.getSheetByName('児童名簿');
  [
    ['STU_1','CL_1',1,'日向 ひまり',true,now],  // 1年・低学年
    ['STU_2','CL_2',1,'宮崎 そら',  true,now],  // 2年・低学年
    ['STU_3','CL_3',1,'霧島 れん',  true,now],  // 3年・中学年
    ['STU_4','CL_4',1,'椎葉 なつき',true,now],  // 4年・中学年
    ['STU_5','CL_5',1,'都城 はるか',true,now],  // 5年・高学年
    ['STU_6','CL_6',1,'延岡 かいと',true,now],  // 6年・高学年
  ].forEach(r => stuSheet.appendRow(r));

  // ── 教員一覧（パスワード未設定） ─────────────────────────
  const tcrSheet = ss.getSheetByName('教員一覧');
  [
    ['T001','田中 さくら','CL_1','','','teacher',true,now],
    ['T002','山田 けんた','CL_2','','','teacher',true,now],
    ['T003','鈴木 あおい','CL_3','','','teacher',true,now],
    ['T004','中村 ゆうき','CL_4','','','teacher',true,now],
    ['T005','高橋 みなと','CL_5','','','teacher',true,now],
    ['T006','伊藤 はるな','CL_6','','','teacher',true,now],
  ].forEach(r => tcrSheet.appendRow(r));

  // ── 管理者氏名を更新（A001） ──────────────────────────────
  const admSheet = ss.getSheetByName('管理者一覧');
  const admData  = admSheet.getDataRange().getValues();
  const admH     = admData[0];
  const admIdIdx = admH.indexOf('admin_id');
  const admNmIdx = admH.indexOf('name');
  for (let i = 1; i < admData.length; i++) {
    if (String(admData[i][admIdIdx]).trim() === 'A001') {
      admSheet.getRange(i + 1, admNmIdx + 1).setValue('佐藤 研究主任');
      break;
    }
  }

  // ── 完了メッセージ ────────────────────────────────────────
  ui.alert(
    'サンプルデータ投入完了 ✅',
    '以下のデータを投入しました。\n\n' +
    '【学級】1年1組〜6年1組（計6学級）\n\n' +
    '【児童（各学年1名）】\n' +
    '  1年: 日向 ひまり\n' +
    '  2年: 宮崎 そら\n' +
    '  3年: 霧島 れん\n' +
    '  4年: 椎葉 なつき\n' +
    '  5年: 都城 はるか\n' +
    '  6年: 延岡 かいと\n\n' +
    '【教員】\n' +
    '  T001 田中さくら（1年1組）\n' +
    '  T002 山田けんた（2年1組）\n' +
    '  T003 鈴木あおい（3年1組）\n' +
    '  T004 中村ゆうき（4年1組）\n' +
    '  T005 高橋みなと（5年1組）\n' +
    '  T006 伊藤はるな（6年1組）\n\n' +
    '【管理者】A001 佐藤 研究主任\n\n' +
    '※ 全員パスワード未設定（初回ログイン時に設定）\n' +
    '※ 回答データなし（未回答）',
    ui.ButtonSet.OK
  );
}

// ===================================================================
// 権限付与 & Gemini API 接続テスト
// ===================================================================
/**
 * 【必ず一度だけ手動実行してください】
 *
 * この関数をGASエディタから実行することで
 * 外部通信（UrlFetchApp）の権限が付与されます。
 *
 * 手順：
 *  1. GASエディタ上部の関数選択で「authorizeAndTest」を選ぶ
 *  2. ▶ 実行ボタンを押す
 *  3. 「権限を確認」画面が出たら「許可」を押す
 *  4. 実行ログに「接続OK」と出れば完了
 *  5. その後「デプロイを管理」で新バージョンに更新する
 */
function authorizeAndTest() {
  const ui     = SpreadsheetApp.getUi();
  const apiKey = getConfig('gemini_api_key');

  if (!apiKey || !String(apiKey).trim()) {
    ui.alert('エラー', '設定シートの gemini_api_key が未入力です。\nAPIキーを入力してから再実行してください。', ui.ButtonSet.OK);
    return;
  }

  try {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key='
      + String(apiKey).trim();

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      headers: { 'Content-Type': 'application/json' },
      payload: JSON.stringify({
        contents: [{ parts: [{ text: 'テストです。「OK」とだけ答えてください。' }] }],
        generationConfig: { maxOutputTokens: 10 },
      }),
      muteHttpExceptions: true,
    });

    const code = res.getResponseCode();
    if (code === 200) {
      console.log('接続OK：Gemini APIに正常に接続できました。');
      ui.alert(
        '接続テスト成功 ✅',
        'Gemini APIへの接続が確認できました。\n\n' +
        '次のステップ:\n' +
        '「デプロイ」>「デプロイを管理」>\n' +
        '✏️編集 > バージョンを「新しいバージョン」に変更して\n' +
        '「デプロイ」ボタンを押してください。',
        ui.ButtonSet.OK
      );
    } else {
      const body = JSON.parse(res.getContentText());
      const msg  = body.error ? body.error.message : res.getContentText();
      ui.alert('APIエラー (' + code + ')', 'Gemini APIからエラーが返りました。\n\n' + msg + '\n\nAPIキーを確認してください。', ui.ButtonSet.OK);
    }
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
  }
}
