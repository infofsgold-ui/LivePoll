/**
 * LivePoll — lightweight live polling app (Slido-style) built on Apps Script + Sheets.
 * Data model lives in a self-provisioned Spreadsheet (id cached in Script Properties).
 */

var SS_PROP_KEY = 'DATA_SPREADSHEET_ID';
var SHEET_SESSIONS = 'Sessions';
var SHEET_QUESTIONS = 'Questions';
var SHEET_VOTES = 'Votes';
var SHEET_PLAYERS = 'Players';
var SHEET_USERS = 'Users';
var SHEET_TOKENS = 'AuthTokens';

var SESSIONS_HEADERS = ['SessionId', 'Code', 'Title', 'HostToken', 'CurrentQuestionId', 'Status', 'CreatedAt', 'OwnerUserId'];
var USERS_HEADERS = ['UserId', 'Email', 'Name', 'Role', 'PasswordHash', 'Salt', 'Status', 'CreatedAt', 'MustChangePassword'];
var TOKENS_HEADERS = ['Token', 'UserId', 'CreatedAt', 'ExpiresAt'];
var QUESTIONS_HEADERS = ['QuestionId', 'SessionId', 'Text', 'Type', 'OptionsJSON', 'Status', 'CreatedAt', 'OrderIndex', 'CorrectJSON', 'AllowOther'];
var VOTES_HEADERS = ['VoteId', 'QuestionId', 'OptionIndex', 'VoterHash', 'CreatedAt', 'VoterName', 'OtherText'];
var PLAYERS_HEADERS = ['PlayerId', 'SessionId', 'Name', 'VoterHash', 'JoinedAt'];

// Mốc mặc định để tính tỉ lệ phóng to quả cầu khi phòng chưa có ai đăng ký tên.
var DEFAULT_MAX_EXPECTED_PLAYERS = 50;

// ---------- Web app entry point ----------

function doGet(e) {
  var params = (e && e.parameter) || {};
  var page = params.page;
  var code = params.code;

  var template;
  if (page === 'host') {
    template = HtmlService.createTemplateFromFile('Host');
    template.baseUrl = getScriptUrl();
  } else if (page === 'report') {
    template = HtmlService.createTemplateFromFile('Report');
    template.sessionId = params.session || '';
    template.baseUrl = getScriptUrl();
  } else if (page === 'mobile') {
    template = HtmlService.createTemplateFromFile('Mobile');
    template.baseUrl = getScriptUrl();
  } else if (page === 'dashboard') {
    template = HtmlService.createTemplateFromFile('Dashboard');
    template.baseUrl = getScriptUrl();
  } else if (page === 'admin') {
    template = HtmlService.createTemplateFromFile('Admin');
    template.baseUrl = getScriptUrl();
  } else if (page === 'present') {
    template = HtmlService.createTemplateFromFile('Present');
    template.prefillCode = code || '';
    template.baseUrl = getScriptUrl();
  } else if (page === 'join' || code) {
    template = HtmlService.createTemplateFromFile('Join');
    template.prefillCode = code || '';
    template.baseUrl = getScriptUrl();
  } else {
    // Mở link web mà không kèm tham số nào: vào thẳng Dashboard.
    // Cổng đăng nhập trong Dashboard tự hiện form nếu chưa đăng nhập, nên luồng là
    // Đăng nhập -> Dashboard quản lý chung -> chọn danh mục ở thanh bên.
    // Học viên không đi đường này: họ vào bằng ?code=... từ mã QR, hoặc ?page=join.
    template = HtmlService.createTemplateFromFile('Dashboard');
    template.baseUrl = getScriptUrl();
  }

  return template.evaluate()
    .setTitle('LivePoll')
    .setFaviconUrl('https://infofsgold-ui.github.io/LivePoll/favicon.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Địa chỉ công khai dùng để dựng MỌI liên kết trong app: nút chuyển trang, mã QR,
 * link màn hình trình chiếu và bảng điểm.
 *
 * App đang được nhúng trong trang GitHub Pages, mà mọi trang đều có <base target="_top">
 * nên liên kết luôn phá ra khỏi khung nhúng. Nếu liên kết vẫn trỏ về script.google.com
 * thì người dùng bị văng khỏi địa chỉ công khai ngay khi bấm nút đầu tiên.
 *
 * Để trống chuỗi này nếu muốn quay về dùng thẳng URL /exec của Apps Script.
 */
var PUBLIC_BASE_URL = 'https://infofsgold-ui.github.io/LivePoll/';

function getScriptUrl() {
  if (PUBLIC_BASE_URL) return PUBLIC_BASE_URL;
  return ScriptApp.getService().getUrl();
}

// ---------- Spreadsheet bootstrap ----------

function getDataSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var ssId = props.getProperty(SS_PROP_KEY);
  var ss = null;

  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (err) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.create('LivePoll Data');
    props.setProperty(SS_PROP_KEY, ss.getId());
  }

  ensureSheet_(ss, SHEET_SESSIONS, SESSIONS_HEADERS);
  ensureSheet_(ss, SHEET_QUESTIONS, QUESTIONS_HEADERS);
  ensureSheet_(ss, SHEET_VOTES, VOTES_HEADERS);
  ensureSheet_(ss, SHEET_PLAYERS, PLAYERS_HEADERS);
  ensureSheet_(ss, SHEET_USERS, USERS_HEADERS);
  ensureSheet_(ss, SHEET_TOKENS, TOKENS_HEADERS);

  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  return ss;
}

function ensureSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  var firstRow = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  var needsHeader = headers.some(function (h, i) { return firstRow[i] !== h; });
  if (needsHeader) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ---------- Đo thời gian ----------
// Mỗi lượt gọi ghi lại thời gian của những đoạn nặng rồi trả kèm trong trường _perf.
// Nhờ vậy biết chính xác thời gian nằm ở đâu — đọc Sheet, tính toán, hay chỉ là
// chi phí cố định của nền tảng Apps Script — thay vì tối ưu theo phỏng đoán.

var PERF = null;

function perfStart_() { PERF = { t0: Date.now(), marks: {}, reads: 0 }; }

function perfMark_(label, startedAt) {
  if (!PERF) return;
  PERF.marks[label] = (PERF.marks[label] || 0) + (Date.now() - startedAt);
}

function timeIt_(label, fn) {
  if (!PERF) return fn();
  var t = Date.now();
  try { return fn(); } finally { perfMark_(label, t); }
}

function perfResult_(cacheHit) {
  if (!PERF) return null;
  var out = { tong: Date.now() - PERF.t0, doc: PERF.reads, chiTiet: PERF.marks };
  if (cacheHit) out.tuDem = true;
  PERF = null;
  return out;
}

// ---------- Bộ đệm trong MỘT lượt gọi ----------
// Mỗi lần google.script.run chạy là một môi trường mới, nên bộ đệm này chỉ sống
// trong đúng lượt gọi đó. Nó gộp những lần đọc lặp cùng một bảng: ví dụ
// getSessionAdmin trước đây đọc lại toàn bộ bảng Votes một lần cho MỖI câu hỏi.
// Chỉ bật quanh các hàm thuần đọc — không bật ở hàm có ghi, để không đọc phải dữ liệu cũ.

var SHEET_MEMO = null;
var MEMO_DEPTH = 0;

// ---------- Bộ đệm dùng chung giữa các máy (CacheService) ----------
// Toàn bộ học sinh trong một phòng hỏi cùng một dữ liệu giống hệt nhau, nên chỉ cần
// tính một lần rồi chia cho tất cả. Đệm bị xoá ngay khi có thay đổi (mở/đóng câu hỏi,
// có người vào phòng, có phiếu mới), nên học sinh vẫn thấy cập nhật gần như tức thì.
var PUBLIC_CACHE_TTL = 5;   // giây — chỉ là trần an toàn, bình thường bị xoá sớm hơn

function publicCacheKey_(code) { return 'lp_pub_' + String(code).toUpperCase(); }

function scriptCache_() {
  try { return CacheService.getScriptCache(); } catch (e) { return null; }
}

/** Gọi sau mỗi thay đổi làm đổi thứ học sinh nhìn thấy. */
function invalidatePublicCache_(code) {
  if (!code) return;
  var cache = scriptCache_();
  if (!cache) return;
  try { cache.remove(publicCacheKey_(code)); } catch (e) {}
}

/** Tra mã phòng từ sessionId, dùng cho những chỗ chỉ có sessionId trong tay. */
function sessionCodeById_(ss, sessionId) {
  var cache = scriptCache_();
  var key = 'lp_sid_' + sessionId;
  if (cache) {
    var hit = null;
    try { hit = cache.get(key); } catch (e) {}
    if (hit) return hit;
  }

  var row = findRowById_(ss.getSheetByName(SHEET_SESSIONS), 'SessionId', sessionId);
  var code = row ? String(row.Code) : '';
  // Mã phòng gắn chặt với phiên và không bao giờ đổi, nên nhớ lâu được.
  if (cache && code) { try { cache.put(key, code, 21600); } catch (e) {} }
  return code;
}

function beginReadBatch_() {
  MEMO_DEPTH++;
  if (MEMO_DEPTH === 1) SHEET_MEMO = {};
}

function endReadBatch_() {
  MEMO_DEPTH--;
  if (MEMO_DEPTH <= 0) { MEMO_DEPTH = 0; SHEET_MEMO = null; }
}

function sheetToObjects_(sheet) {
  var memoKey = SHEET_MEMO ? sheet.getName() : null;
  if (memoKey && SHEET_MEMO[memoKey]) return SHEET_MEMO[memoKey];

  var tRead = Date.now();
  var values = sheet.getDataRange().getValues();
  if (PERF) { PERF.reads++; perfMark_('docSheet', tRead); }

  if (values.length < 2) {
    if (memoKey) SHEET_MEMO[memoKey] = [];
    return [];
  }
  var headers = values[0];
  var rows = [];
  for (var r = 1; r < values.length; r++) {
    var obj = {};
    for (var c = 0; c < headers.length; c++) {
      obj[headers[c]] = values[r][c];
    }
    obj._row = r + 1;
    rows.push(obj);
  }

  if (memoKey) SHEET_MEMO[memoKey] = rows;
  return rows;
}

function findRowById_(sheet, idColName, idValue) {
  var data = sheetToObjects_(sheet);
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][idColName]) === String(idValue)) return data[i];
  }
  return null;
}

// ---------- Utilities ----------

function newId_() {
  return Utilities.getUuid();
}

function makeRoomCode_(ss) {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; // no ambiguous chars
  var sheet = ss.getSheetByName(SHEET_SESSIONS);
  var existing = sheetToObjects_(sheet).map(function (s) { return s.Code; });
  var code;
  do {
    code = '';
    for (var i = 0; i < 6; i++) {
      code += chars.charAt(Math.floor(Math.random() * chars.length));
    }
  } while (existing.indexOf(code) !== -1);
  return code;
}

/**
 * Chuẩn hoá danh sách chỉ số đáp án đúng do giảng viên tích chọn.
 * Trả về mảng rỗng nếu câu hỏi chỉ là khảo sát (không có đáp án đúng).
 */
function sanitizeCorrect_(correctIndexes, optionCount, type) {
  var list = (correctIndexes || [])
    .map(function (i) { return Number(i); })
    .filter(function (i) { return !isNaN(i) && i >= 0 && i < optionCount; });

  // Bỏ trùng lặp
  var seen = {}, out = [];
  list.forEach(function (i) { if (!seen[i]) { seen[i] = true; out.push(i); } });
  out.sort(function (a, b) { return a - b; });

  if (type !== 'multiple' && out.length > 1) {
    throw new Error('Câu hỏi chọn 1 đáp án chỉ được đánh dấu 1 đáp án đúng.');
  }
  return out;
}

var OTHER_LABEL = 'Khác';
var OTHER_TEXT_MAX = 200;

function isTruthyCell_(v) {
  var t = String(v === null || v === undefined ? '' : v).trim().toLowerCase();
  return t === 'true' || t === '1' || t === 'yes' || t === 'co' || t === 'có';
}

function sanitizeOtherText_(text) {
  return (text || '').toString().replace(/\s+/g, ' ').trim().slice(0, OTHER_TEXT_MAX);
}

function parseCorrect_(raw) {
  if (!raw) return [];
  try {
    var parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    return [];
  }
}

/**
 * Mọi thao tác phía giảng viên đi qua đây. Tham số thứ hai nay là token đăng nhập
 * (trước kia là hostToken của riêng từng phiên).
 * Quản trị viên vào được mọi phiên; giáo viên chỉ vào được phiên do mình tạo.
 */
function assertHost_(session, authToken) {
  var user = requireUser_(authToken);
  if (!session) throw new Error('Không tìm thấy phiên bình chọn.');
  if (String(user.Role) === ROLE_ADMIN) return user;
  if (String(session.OwnerUserId || '') !== String(user.UserId)) {
    throw new Error('Bạn không có quyền với phiên bình chọn này. Mỗi giáo viên chỉ xem được phiên của mình.');
  }
  return user;
}

// ---------- Host API ----------

function listSessions(authToken) {
  beginReadBatch_();
  try { return listSessionsInner_(authToken); }
  finally { endReadBatch_(); }
}

function listSessionsInner_(authToken) {
  var user = requireUser_(authToken);
  var isAdmin = String(user.Role) === ROLE_ADMIN;

  var ss = getDataSpreadsheet_();
  var questions = sheetToObjects_(ss.getSheetByName(SHEET_QUESTIONS));

  var ownerNames = {};
  sheetToObjects_(ss.getSheetByName(SHEET_USERS)).forEach(function (u) {
    ownerNames[String(u.UserId)] = String(u.Name || u.Email);
  });

  var sessions = sheetToObjects_(ss.getSheetByName(SHEET_SESSIONS)).filter(function (s) {
    return isAdmin || String(s.OwnerUserId || '') === String(user.UserId);
  });
  sessions.sort(function (a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });

  return sessions.map(function (s) {
    return {
      sessionId: s.SessionId,
      code: s.Code,
      title: s.Title,
      status: s.Status,
      createdAt: toIso_(s.CreatedAt),
      questionCount: questions.filter(function (q) { return q.SessionId === s.SessionId; }).length,
      ownerName: ownerNames[String(s.OwnerUserId || '')] || '',
      isMine: String(s.OwnerUserId || '') === String(user.UserId)
    };
  });
}

function createSession(title, authToken) {
  var user = requireUser_(authToken);
  title = (title || '').toString().trim().slice(0, 200) || 'Buổi bình chọn';
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  var sessionId, code, hostToken;
  try {
    var ss = getDataSpreadsheet_();
    var sheet = ss.getSheetByName(SHEET_SESSIONS);

    sessionId = newId_();
    code = makeRoomCode_(ss);
    hostToken = newId_();

    sheet.appendRow([sessionId, code, title, hostToken, '', 'active', new Date(), user.UserId]);
  } finally {
    lock.releaseLock();
  }

  return {
    sessionId: sessionId,
    code: code,
    title: title,
    joinUrl: getScriptUrl() + '?page=join&code=' + code
  };
}

function addQuestion(sessionId, authToken, text, type, options, correctIndexes, allowOther) {
  var ss = getDataSpreadsheet_();
  var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  var session = findRowById_(sessionsSheet, 'SessionId', sessionId);
  assertHost_(session, authToken);

  text = (text || '').toString().trim().slice(0, 500);
  if (!text) throw new Error('Câu hỏi không được để trống.');

  type = (type === 'multiple') ? 'multiple' : 'single';

  var cleanOptions = (options || [])
    .map(function (o) { return (o || '').toString().trim().slice(0, 200); })
    .filter(function (o) { return o.length > 0; });

  if (cleanOptions.length < 2) throw new Error('Cần ít nhất 2 lựa chọn.');
  if (cleanOptions.length > 10) cleanOptions = cleanOptions.slice(0, 10);

  var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
  var existingCount = sheetToObjects_(questionsSheet).filter(function (q) {
    return q.SessionId === sessionId;
  }).length;

  var correct = sanitizeCorrect_(correctIndexes, cleanOptions.length, type);

  var questionId = newId_();
  questionsSheet.appendRow([
    questionId, sessionId, text, type, JSON.stringify(cleanOptions),
    'draft', new Date(), existingCount, JSON.stringify(correct), allowOther ? 'TRUE' : ''
  ]);

  return { questionId: questionId };
}

function editQuestion(sessionId, authToken, questionId, text, type, options, correctIndexes, allowOther) {
  var ss = getDataSpreadsheet_();
  var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  var session = findRowById_(sessionsSheet, 'SessionId', sessionId);
  assertHost_(session, authToken);

  var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
  var question = findRowById_(questionsSheet, 'QuestionId', questionId);
  if (!question || question.SessionId !== sessionId) throw new Error('Không tìm thấy câu hỏi.');
  if (question.Status !== 'draft') throw new Error('Chỉ có thể sửa câu hỏi chưa mở bình chọn.');

  text = (text || '').toString().trim().slice(0, 500);
  if (!text) throw new Error('Câu hỏi không được để trống.');

  type = (type === 'multiple') ? 'multiple' : 'single';

  var cleanOptions = (options || [])
    .map(function (o) { return (o || '').toString().trim().slice(0, 200); })
    .filter(function (o) { return o.length > 0; });

  if (cleanOptions.length < 2) throw new Error('Cần ít nhất 2 lựa chọn.');
  if (cleanOptions.length > 10) cleanOptions = cleanOptions.slice(0, 10);

  questionsSheet.getRange(question._row, QUESTIONS_HEADERS.indexOf('Text') + 1).setValue(text);
  questionsSheet.getRange(question._row, QUESTIONS_HEADERS.indexOf('Type') + 1).setValue(type);
  questionsSheet.getRange(question._row, QUESTIONS_HEADERS.indexOf('OptionsJSON') + 1).setValue(JSON.stringify(cleanOptions));

  var correct = sanitizeCorrect_(correctIndexes, cleanOptions.length, type);
  questionsSheet.getRange(question._row, QUESTIONS_HEADERS.indexOf('CorrectJSON') + 1).setValue(JSON.stringify(correct));
  questionsSheet.getRange(question._row, QUESTIONS_HEADERS.indexOf('AllowOther') + 1).setValue(allowOther ? 'TRUE' : '');

  return { questionId: questionId };
}

/**
 * Đặt / bỏ đáp án đúng cho một câu hỏi ở bất kỳ trạng thái nào.
 * Tách riêng khỏi editQuestion (vốn chỉ cho sửa bản nháp) vì việc này không
 * làm sai lệch phiếu đã bỏ — giảng viên vẫn chấm được câu hỏi đã mở hoặc đã chốt.
 */
function setCorrectAnswers(sessionId, authToken, questionId, correctIndexes) {
  var ss = getDataSpreadsheet_();
  var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  var session = findRowById_(sessionsSheet, 'SessionId', sessionId);
  assertHost_(session, authToken);

  var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
  var question = findRowById_(questionsSheet, 'QuestionId', questionId);
  if (!question || question.SessionId !== sessionId) throw new Error('Không tìm thấy câu hỏi.');

  var options = JSON.parse(question.OptionsJSON);
  var correct = sanitizeCorrect_(correctIndexes, options.length, question.Type);

  questionsSheet.getRange(question._row, QUESTIONS_HEADERS.indexOf('CorrectJSON') + 1)
    .setValue(JSON.stringify(correct));

  invalidatePublicCache_(session.Code);
  return getSessionAdmin(sessionId, authToken);
}

function openQuestion(sessionId, authToken, questionId) {
  var ss = getDataSpreadsheet_();
  var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  var session = findRowById_(sessionsSheet, 'SessionId', sessionId);
  assertHost_(session, authToken);

  var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
  var question = findRowById_(questionsSheet, 'QuestionId', questionId);
  if (!question || question.SessionId !== sessionId) throw new Error('Không tìm thấy câu hỏi.');

  questionsSheet.getRange(question._row, QUESTIONS_HEADERS.indexOf('Status') + 1).setValue('open');
  sessionsSheet.getRange(session._row, SESSIONS_HEADERS.indexOf('CurrentQuestionId') + 1).setValue(questionId);

  invalidatePublicCache_(session.Code);
  return getSessionAdmin(sessionId, authToken);
}

function closeQuestion(sessionId, authToken, questionId) {
  var ss = getDataSpreadsheet_();
  var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  var session = findRowById_(sessionsSheet, 'SessionId', sessionId);
  assertHost_(session, authToken);

  var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
  var question = findRowById_(questionsSheet, 'QuestionId', questionId);
  if (!question || question.SessionId !== sessionId) throw new Error('Không tìm thấy câu hỏi.');

  questionsSheet.getRange(question._row, QUESTIONS_HEADERS.indexOf('Status') + 1).setValue('closed');

  invalidatePublicCache_(session.Code);
  return getSessionAdmin(sessionId, authToken);
}

function closeSession(sessionId, authToken) {
  var ss = getDataSpreadsheet_();
  var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  var session = findRowById_(sessionsSheet, 'SessionId', sessionId);
  assertHost_(session, authToken);

  sessionsSheet.getRange(session._row, SESSIONS_HEADERS.indexOf('Status') + 1).setValue('closed');

  invalidatePublicCache_(session.Code);
  return getSessionAdmin(sessionId, authToken);
}

function getSessionAdmin(sessionId, authToken) {
  perfStart_();
  beginReadBatch_();
  try {
    var r = getSessionAdminInner_(sessionId, authToken);
    r._perf = perfResult_(false);
    return r;
  } finally { endReadBatch_(); }
}

function getSessionAdminInner_(sessionId, authToken) {
  var ss = getDataSpreadsheet_();
  var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  var session = findRowById_(sessionsSheet, 'SessionId', sessionId);
  var viewer = assertHost_(session, authToken);

  var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
  var questions = sheetToObjects_(questionsSheet)
    .filter(function (q) { return q.SessionId === sessionId; })
    .sort(function (a, b) { return a.OrderIndex - b.OrderIndex; })
    .map(function (q) { return decorateQuestionWithResults_(q, true); });

  var players = listPlayers_(ss, sessionId);

  return {
    sessionId: session.SessionId,
    code: session.Code,
    title: session.Title,
    status: session.Status,
    currentQuestionId: session.CurrentQuestionId,
    joinUrl: getScriptUrl() + '?page=join&code=' + session.Code,
    playerCount: players.length,
    players: players,
    questions: questions,
    viewer: publicUser_(viewer)
  };
}

/**
 * @param {boolean} revealCorrect Chỉ trả danh sách đáp án đúng khi được phép —
 *   giảng viên thì luôn thấy, người chơi chỉ thấy sau khi câu hỏi đã chốt.
 */
function decorateQuestionWithResults_(q, revealCorrect) {
  var options = JSON.parse(q.OptionsJSON);
  var allowOther = isTruthyCell_(q.AllowOther);
  var otherIndex = allowOther ? options.length : -1;

  // "Khác" được gắn vào cuối danh sách lựa chọn khi trả về, nhưng KHÔNG lưu trong
  // OptionsJSON — nhờ vậy mọi chỗ vẽ biểu đồ dùng q.options là tự có thêm cột "Khác".
  var shownOptions = allowOther ? options.concat([OTHER_LABEL]) : options;
  var results = computeResults_(q.QuestionId, shownOptions.length, otherIndex);
  var correct = parseCorrect_(q.CorrectJSON);

  // Số NGƯỜI trả lời đúng, không phải số phiếu: với câu nhiều đáp án,
  // cộng counts của các ô đúng sẽ ra sai. Chấm đúng tuyệt đối như bảng điểm.
  var rightCount = 0;
  if (correct.length) {
    Object.keys(results.picksByVoter).forEach(function (h) {
      var picks = results.picksByVoter[h].slice().sort(function (a, b) { return a - b; });
      var seen = {}, uniq = [];
      picks.forEach(function (i) { if (!seen[i]) { seen[i] = true; uniq.push(i); } });
      if (sameAnswerSet_(uniq, correct)) rightCount++;
    });
  }

  return {
    questionId: q.QuestionId,
    text: q.Text,
    type: q.Type,
    status: q.Status,
    options: shownOptions,
    counts: results.counts,
    total: results.total,
    rightCount: revealCorrect ? rightCount : null,
    recentVoters: results.recentVoters,
    hasCorrect: correct.length > 0,
    correct: revealCorrect ? correct : null,
    allowOther: allowOther,
    otherIndex: otherIndex,
    // Nội dung học viên tự nhập — chỉ công bố cùng lúc với kết quả.
    otherAnswers: revealCorrect ? results.otherAnswers : null
  };
}

/**
 * @param {number} slotCount Số ô đếm — đã bao gồm ô "Khác" nếu câu hỏi cho phép.
 * @param {number} otherIndex Chỉ số ô "Khác", hoặc -1 nếu câu hỏi không có.
 */
function computeResults_(questionId, slotCount, otherIndex) {
  var ss = getDataSpreadsheet_();
  var votesSheet = ss.getSheetByName(SHEET_VOTES);
  var votes = sheetToObjects_(votesSheet).filter(function (v) {
    return v.QuestionId === questionId;
  });

  var counts = new Array(slotCount).fill(0);
  var voters = {};
  var otherAnswers = [];
  var picksByVoter = {};
  votes.forEach(function (v) {
    var idx = Number(v.OptionIndex);
    if (idx >= 0 && idx < slotCount) {
      counts[idx]++;
      if (!picksByVoter[v.VoterHash]) picksByVoter[v.VoterHash] = [];
      picksByVoter[v.VoterHash].push(idx);
    }

    if (otherIndex >= 0 && idx === otherIndex) {
      var typed = sanitizeOtherText_(v.OtherText);
      if (typed) {
        otherAnswers.push({
          name: (v.VoterName || '').toString().trim() || 'Ẩn danh',
          text: typed
        });
      }
    }

    var at = v.CreatedAt instanceof Date ? v.CreatedAt.getTime() : new Date(v.CreatedAt).getTime();
    if (isNaN(at)) at = 0;
    var seen = voters[v.VoterHash];
    if (!seen || at > seen.at) {
      voters[v.VoterHash] = { name: (v.VoterName || '').toString().trim(), at: at };
    }
  });

  var voterList = Object.keys(voters).map(function (h) { return voters[h]; });
  voterList.sort(function (a, b) { return b.at - a.at; });

  return {
    counts: counts,
    total: voterList.length,
    picksByVoter: picksByVoter,
    // Tên của những người trả lời gần nhất — dùng cho hiệu ứng quả cầu ở màn hình trình chiếu.
    recentVoters: voterList.slice(0, 12).map(function (v) { return v.name || 'Ẩn danh'; }),
    otherAnswers: otherAnswers
  };
}

// ---------- Player registry ----------

function sanitizePlayerName_(name) {
  return (name || '').toString().trim().replace(/\s+/g, ' ').slice(0, 40);
}

function listPlayers_(ss, sessionId) {
  var sheet = ss.getSheetByName(SHEET_PLAYERS);
  return sheetToObjects_(sheet)
    .filter(function (p) { return p.SessionId === sessionId; })
    .sort(function (a, b) { return new Date(a.JoinedAt) - new Date(b.JoinedAt); })
    .map(function (p) {
      return {
        name: String(p.Name || 'Ẩn danh'),
        joinedAt: p.JoinedAt instanceof Date ? p.JoinedAt.toISOString() : String(p.JoinedAt)
      };
    });
}

function countPlayers_(ss, sessionId) {
  return sheetToObjects_(ss.getSheetByName(SHEET_PLAYERS)).filter(function (p) {
    return p.SessionId === sessionId;
  }).length;
}

function findPlayerName_(ss, sessionId, voterHash) {
  var mine = sheetToObjects_(ss.getSheetByName(SHEET_PLAYERS)).filter(function (p) {
    return p.SessionId === sessionId && p.VoterHash === voterHash;
  })[0];
  return mine ? String(mine.Name || '') : '';
}

/**
 * Ghi danh người chơi vào phòng bằng tên hiển thị. Gọi ngay sau khi quét QR / nhập mã,
 * trước khi người chơi nhìn thấy câu hỏi.
 */
function joinAsPlayer(code, name, voterHash) {
  code = (code || '').toString().trim().toUpperCase();
  name = sanitizePlayerName_(name);
  if (!name) throw new Error('Vui lòng nhập tên của bạn.');
  if (!voterHash) throw new Error('Thiếu định danh thiết bị.');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var ss = getDataSpreadsheet_();
    var session = sheetToObjects_(ss.getSheetByName(SHEET_SESSIONS)).filter(function (s) {
      return s.Code === code;
    })[0];

    if (!session) throw new Error('Không tìm thấy mã phòng "' + code + '". Vui lòng kiểm tra lại.');
    if (session.Status !== 'active') throw new Error('Phiên bình chọn này đã kết thúc.');

    var playersSheet = ss.getSheetByName(SHEET_PLAYERS);
    var mine = sheetToObjects_(playersSheet).filter(function (p) {
      return p.SessionId === session.SessionId && p.VoterHash === voterHash;
    })[0];

    if (mine) {
      if (String(mine.Name) !== name) {
        playersSheet.getRange(mine._row, PLAYERS_HEADERS.indexOf('Name') + 1).setValue(name);
      }
    } else {
      playersSheet.appendRow([newId_(), session.SessionId, name, voterHash, new Date()]);
    }
  } finally {
    lock.releaseLock();
  }

  invalidatePublicCache_(code);
  var result = getSessionPublic(code);
  result.playerName = name;
  return result;
}

// ---------- Participant API ----------

/**
 * Hàm học sinh và màn hình trình chiếu gọi liên tục — đây là đường nóng nhất của app.
 * Kết quả giống hệt nhau cho mọi người trong cùng phòng nên được đệm và dùng chung.
 */
function getSessionPublic(code) {
  perfStart_();
  code = (code || '').toString().trim().toUpperCase();

  var cache = scriptCache_();
  if (cache) {
    var hit = null;
    try { hit = timeIt_('docDem', function () { return cache.get(publicCacheKey_(code)); }); } catch (e) {}
    if (hit) {
      try {
        var cached = JSON.parse(hit);
        cached._perf = perfResult_(true);
        return cached;
      } catch (e) {}
    }
  }

  var result = buildSessionPublic_(code);

  if (cache) {
    try { cache.put(publicCacheKey_(code), JSON.stringify(result), PUBLIC_CACHE_TTL); } catch (e) {}
  }
  result._perf = perfResult_(false);
  return result;
}

function buildSessionPublic_(code) {
  beginReadBatch_();
  try {
    return buildSessionPublicInner_(code);
  } finally {
    endReadBatch_();
  }
}

function buildSessionPublicInner_(code) {
  var ss = getDataSpreadsheet_();
  var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  var session = sheetToObjects_(sessionsSheet).filter(function (s) {
    return s.Code === code;
  })[0];

  if (!session) throw new Error('Không tìm thấy mã phòng "' + code + '". Vui lòng kiểm tra lại.');

  var result = {
    sessionId: session.SessionId,
    title: session.Title,
    status: session.Status,
    code: session.Code,
    playerCount: countPlayers_(ss, session.SessionId),
    currentQuestion: null
  };

  if (session.CurrentQuestionId) {
    var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
    var question = findRowById_(questionsSheet, 'QuestionId', session.CurrentQuestionId);
    if (question) {
      result.currentQuestion = decorateQuestionWithResults_(question, question.Status === 'closed');
    }
  }

  return result;
}

function submitVote(sessionId, questionId, optionIndexes, voterHash, voterName, otherText) {
  if (!voterHash) throw new Error('Thiếu định danh thiết bị.');

  var ss = getDataSpreadsheet_();
  var question;

  // Chỉ giữ khoá quanh đúng hai việc buộc phải tuần tự: kiểm tra đã bỏ phiếu chưa, và ghi phiếu.
  // Việc tính lại kết quả (đọc cả bảng Votes) làm sau khi đã nhả khoá — nếu để trong này,
  // 80 em bỏ phiếu cùng lúc sẽ phải xếp hàng chờ nhau tính toán.
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var name = sanitizePlayerName_(voterName) || findPlayerName_(ss, sessionId, voterHash);
    if (!name) throw new Error('Vui lòng nhập tên trước khi trả lời.');

    var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
    question = findRowById_(questionsSheet, 'QuestionId', questionId);
    if (!question || question.SessionId !== sessionId) throw new Error('Không tìm thấy câu hỏi.');
    if (question.Status !== 'open') throw new Error('Câu hỏi này hiện không nhận bình chọn.');

    var votesSheet = ss.getSheetByName(SHEET_VOTES);
    if (hasVotedAlready_(votesSheet, questionId, voterHash)) {
      throw new Error('Bạn đã bình chọn cho câu hỏi này rồi.');
    }

    var options = JSON.parse(question.OptionsJSON);
    var allowOther = isTruthyCell_(question.AllowOther);
    var otherIndex = allowOther ? options.length : -1;
    var slotCount = allowOther ? options.length + 1 : options.length;

    var indexes = (question.Type === 'multiple') ? optionIndexes : [optionIndexes[0]];
    indexes = indexes.filter(function (i) {
      return typeof i === 'number' && i >= 0 && i < slotCount;
    });
    if (indexes.length === 0) throw new Error('Vui lòng chọn ít nhất 1 đáp án.');

    // Chọn "Khác" thì buộc phải có nội dung, nếu không phiếu đó vô nghĩa.
    var typed = '';
    if (otherIndex >= 0 && indexes.indexOf(otherIndex) !== -1) {
      typed = sanitizeOtherText_(otherText);
      if (!typed) throw new Error('Bạn đã chọn "' + OTHER_LABEL + '" — vui lòng nhập nội dung câu trả lời.');
    }

    var now = new Date();
    indexes.forEach(function (idx) {
      votesSheet.appendRow([
        newId_(), questionId, idx, voterHash, now, name,
        idx === otherIndex ? typed : ''
      ]);
    });

  } finally {
    lock.releaseLock();
  }

  invalidatePublicCache_(sessionCodeById_(ss, sessionId));
  return decorateQuestionWithResults_(question, question.Status === 'closed');
}

/**
 * Kiểm tra thiết bị này đã bỏ phiếu cho câu hỏi này chưa.
 * Chỉ đọc đúng dải cột chứa QuestionId và VoterHash thay vì cả bảng 7 cột —
 * đoạn này nằm trong vùng khoá nên càng ngắn thì 80 em bỏ phiếu cùng lúc càng ít phải xếp hàng.
 */
function hasVotedAlready_(votesSheet, questionId, voterHash) {
  var last = votesSheet.getLastRow();
  if (last < 2) return false;

  var qCol = VOTES_HEADERS.indexOf('QuestionId') + 1;
  var hCol = VOTES_HEADERS.indexOf('VoterHash') + 1;
  var from = Math.min(qCol, hCol);
  var width = Math.abs(hCol - qCol) + 1;
  var vals = votesSheet.getRange(2, from, last - 1, width).getValues();

  var qi = qCol - from, hi = hCol - from;
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][qi]) === String(questionId) && String(vals[i][hi]) === String(voterHash)) {
      return true;
    }
  }
  return false;
}

function getResults(questionId) {
  var ss = getDataSpreadsheet_();
  var questionsSheet = ss.getSheetByName(SHEET_QUESTIONS);
  var question = findRowById_(questionsSheet, 'QuestionId', questionId);
  if (!question) throw new Error('Không tìm thấy câu hỏi.');
  return decorateQuestionWithResults_(question, question.Status === 'closed');
}

// ===================== BÁO CÁO TỪNG HỌC VIÊN =====================

/** Khóa gộp học viên: bỏ dấu cách thừa, không phân biệt hoa/thường. Giữ nguyên dấu tiếng Việt. */
function normalizeNameKey_(name) {
  return (name || '').toString().trim().replace(/\s+/g, ' ').toLowerCase();
}

function sameAnswerSet_(picked, correct) {
  if (picked.length !== correct.length) return false;
  for (var i = 0; i < correct.length; i++) {
    if (picked.indexOf(correct[i]) === -1) return false;
  }
  return true;
}

function toIso_(value) {
  if (value instanceof Date) return value.toISOString();
  var d = new Date(value);
  return isNaN(d.getTime()) ? '' : d.toISOString();
}

/**
 * Bảng điểm cả buổi: mỗi học viên một dòng, trải từ câu hỏi đầu tiên đến câu cuối.
 *
 * Gộp theo TÊN (đã chuẩn hóa), không theo thiết bị — học viên đổi máy giữa buổi vẫn
 * về một dòng. Nếu cùng một tên trả lời cùng một câu từ hai thiết bị, lấy lần trả lời
 * sớm nhất và đánh dấu để giảng viên biết.
 *
 * Chấm đúng tuyệt đối: phải chọn đủ đáp án đúng và không chọn đáp án sai nào.
 * Câu không tích đáp án đúng là câu khảo sát — không tính vào điểm.
 */
function getSessionReport(sessionId, authToken) {
  perfStart_();
  beginReadBatch_();
  try {
    var r = getSessionReportInner_(sessionId, authToken);
    r._perf = perfResult_(false);
    return r;
  } finally { endReadBatch_(); }
}

function getSessionReportInner_(sessionId, authToken) {
  var ss = getDataSpreadsheet_();
  var session = findRowById_(ss.getSheetByName(SHEET_SESSIONS), 'SessionId', sessionId);
  assertHost_(session, authToken);

  // ---- Câu hỏi, theo đúng thứ tự trình bày ----
  var qIndex = {};
  var questions = sheetToObjects_(ss.getSheetByName(SHEET_QUESTIONS))
    .filter(function (q) { return q.SessionId === sessionId; })
    .sort(function (a, b) { return Number(a.OrderIndex) - Number(b.OrderIndex); })
    .map(function (q, i) {
      var rawOptions = JSON.parse(q.OptionsJSON);
      var allowOther = isTruthyCell_(q.AllowOther);
      var options = allowOther ? rawOptions.concat([OTHER_LABEL]) : rawOptions;
      var correct = parseCorrect_(q.CorrectJSON);
      var item = {
        questionId: q.QuestionId,
        order: i + 1,
        text: String(q.Text),
        type: q.Type,
        status: q.Status,
        options: options,
        allowOther: allowOther,
        otherIndex: allowOther ? rawOptions.length : -1,
        correct: correct,
        hasCorrect: correct.length > 0,
        counts: options.map(function () { return 0; }),
        total: 0
      };
      qIndex[q.QuestionId] = item;
      return item;
    });

  // ---- Người chơi đã ghi danh: thiết bị -> tên hiện tại ----
  var playerByHash = {};
  sheetToObjects_(ss.getSheetByName(SHEET_PLAYERS))
    .filter(function (p) { return p.SessionId === sessionId; })
    .forEach(function (p) { playerByHash[p.VoterHash] = p; });

  // ---- Dựng dòng học viên ----
  var rows = {};

  function rowFor(rawName, voterHash, joinedAt) {
    var key = normalizeNameKey_(rawName);
    var display = (rawName || '').toString().trim();
    if (!key) {
      // Phiếu từ các phiên cũ (trước khi có bước nhập tên) — không gộp được, để riêng từng thiết bị.
      key = '#' + voterHash;
      display = 'Ẩn danh (' + String(voterHash).slice(-4) + ')';
    }
    if (!rows[key]) {
      rows[key] = { name: display, joinedAt: joinedAt || '', hashes: {}, picksByQ: {} };
    }
    var row = rows[key];
    if (display && display.length > row.name.length) row.name = display;
    if (joinedAt && (!row.joinedAt || joinedAt < row.joinedAt)) row.joinedAt = joinedAt;
    row.hashes[voterHash] = true;
    return row;
  }

  // Học viên đã vào phòng nhưng chưa trả lời câu nào vẫn phải có dòng.
  Object.keys(playerByHash).forEach(function (hash) {
    var p = playerByHash[hash];
    rowFor(p.Name, hash, toIso_(p.JoinedAt));
  });

  // ---- Phiếu bình chọn ----
  sheetToObjects_(ss.getSheetByName(SHEET_VOTES)).forEach(function (v) {
    var q = qIndex[v.QuestionId];
    if (!q) return;

    var idx = Number(v.OptionIndex);
    if (!(idx >= 0 && idx < q.options.length)) return;
    q.counts[idx]++;

    var player = playerByHash[v.VoterHash];
    var rawName = player ? player.Name : v.VoterName;
    var row = rowFor(rawName, v.VoterHash, player ? toIso_(player.JoinedAt) : '');

    var at = toIso_(v.CreatedAt);
    var bucket = row.picksByQ[v.QuestionId] || (row.picksByQ[v.QuestionId] = {});
    var entry = bucket[v.VoterHash] || (bucket[v.VoterHash] = { picks: [], at: at, otherText: '' });
    entry.picks.push(idx);
    if (idx === q.otherIndex) {
      var typed = sanitizeOtherText_(v.OtherText);
      if (typed) entry.otherText = typed;
    }
    if (at && (!entry.at || at < entry.at)) entry.at = at;
  });

  // Tổng số người đã bình chọn mỗi câu (đếm theo thiết bị, khớp với màn hình trình chiếu).
  questions.forEach(function (q) {
    var seen = {};
    Object.keys(rows).forEach(function (key) {
      var bucket = rows[key].picksByQ[q.questionId];
      if (bucket) Object.keys(bucket).forEach(function (h) { seen[h] = true; });
    });
    q.total = Object.keys(seen).length;
  });

  var gradedCount = questions.filter(function (q) { return q.hasCorrect; }).length;

  // ---- Chấm điểm ----
  var players = Object.keys(rows).map(function (key) {
    var row = rows[key];
    var answers = {};
    var right = 0, wrong = 0, blank = 0, answeredCount = 0;

    questions.forEach(function (q) {
      var bucket = row.picksByQ[q.questionId];
      if (!bucket) {
        if (q.hasCorrect) blank++;
        return;
      }

      // Cùng một tên trả lời từ nhiều thiết bị: lấy lần sớm nhất.
      var hashes = Object.keys(bucket).sort(function (a, b) {
        return String(bucket[a].at).localeCompare(String(bucket[b].at));
      });
      var chosen = bucket[hashes[0]];
      var picks = chosen.picks.slice().sort(function (a, b) { return a - b; });

      var isRight = null;
      if (q.hasCorrect) {
        isRight = sameAnswerSet_(picks, q.correct);
        if (isRight) right++; else wrong++;
      }

      answeredCount++;
      answers[q.questionId] = {
        picks: picks,
        at: chosen.at,
        correct: isRight,
        duplicated: hashes.length > 1,
        otherText: chosen.otherText || ''
      };
    });

    return {
      name: row.name || 'Ẩn danh',
      joinedAt: row.joinedAt,
      deviceCount: Object.keys(row.hashes).length,
      answers: answers,
      right: right,
      wrong: wrong,
      blank: blank,
      gradedTotal: gradedCount,
      percent: gradedCount ? Math.round((right / gradedCount) * 100) : null,
      answeredCount: answeredCount
    };
  });

  // Có câu chấm điểm thì xếp theo điểm; buổi thuần khảo sát thì xếp theo thứ tự vào phòng.
  if (gradedCount) {
    players.sort(function (a, b) {
      if (b.right !== a.right) return b.right - a.right;
      return a.name.localeCompare(b.name, 'vi');
    });
  } else {
    players.sort(function (a, b) {
      if (b.answeredCount !== a.answeredCount) return b.answeredCount - a.answeredCount;
      return String(a.joinedAt).localeCompare(String(b.joinedAt));
    });
  }

  return {
    sessionId: sessionId,
    code: String(session.Code),
    title: String(session.Title),
    status: String(session.Status),
    createdAt: toIso_(session.CreatedAt),
    gradedCount: gradedCount,
    questions: questions,
    players: players
  };
}

// ===================== TÀI KHOẢN & PHÂN QUYỀN =====================
//
// App chạy ở chế độ ANYONE_ANONYMOUS để học sinh quét QR vào thẳng, nên
// Session.getActiveUser() luôn rỗng — không dùng được tài khoản Google.
// Vì vậy phần này tự quản lý tài khoản: mật khẩu băm SHA-256 kèm salt riêng
// cho từng người và lặp nhiều vòng, phiên đăng nhập là token ngẫu nhiên có hạn.

var PASSWORD_ITERATIONS = 600;
var PASSWORD_MIN_LENGTH = 8;
var TOKEN_TTL_DAYS = 7;
var ROLE_ADMIN = 'admin';
var ROLE_TEACHER = 'teacher';

function toHex_(bytes) {
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function sha256Hex_(text) {
  return toHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}

function newSalt_() {
  return sha256Hex_(Utilities.getUuid() + ':' + Date.now() + ':' + Math.random()).slice(0, 32);
}

function hashPassword_(password, salt) {
  var h = sha256Hex_(salt + '|' + password);
  for (var i = 0; i < PASSWORD_ITERATIONS; i++) h = sha256Hex_(h + salt);
  return h;
}

/** So sánh không phụ thuộc thời gian, tránh rò rỉ qua thời gian phản hồi. */
function safeEquals_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= (a.charCodeAt(i) ^ b.charCodeAt(i));
  return diff === 0;
}

function normalizeEmail_(email) {
  return (email || '').toString().trim().toLowerCase();
}

function assertPasswordStrength_(password) {
  var p = (password || '').toString();
  if (p.length < PASSWORD_MIN_LENGTH) {
    throw new Error('Mật khẩu phải có ít nhất ' + PASSWORD_MIN_LENGTH + ' ký tự.');
  }
  return p;
}

/** Mật khẩu tạm dễ đọc để admin bàn giao cho giáo viên. Bỏ các ký tự dễ nhầm (O/0, l/1). */
function generateTempPassword_() {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  var out = '';
  for (var i = 0; i < 10; i++) {
    out += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return out;
}

function publicUser_(u) {
  return {
    userId: String(u.UserId),
    email: String(u.Email),
    name: String(u.Name),
    role: String(u.Role),
    status: String(u.Status || 'active'),
    mustChangePassword: isTruthyCell_(u.MustChangePassword),
    createdAt: toIso_(u.CreatedAt)
  };
}

// ---------- token phiên đăng nhập ----------

function createAuthToken_(ss, userId) {
  var token = sha256Hex_(Utilities.getUuid() + ':' + Date.now() + ':' + Math.random());
  var now = new Date();
  var expires = new Date(now.getTime() + TOKEN_TTL_DAYS * 24 * 60 * 60 * 1000);
  ss.getSheetByName(SHEET_TOKENS).appendRow([token, userId, now, expires]);
  return token;
}

function resolveAuthToken_(authToken) {
  if (!authToken) return null;
  var ss = getDataSpreadsheet_();

  var row = sheetToObjects_(ss.getSheetByName(SHEET_TOKENS)).filter(function (t) {
    return safeEquals_(t.Token, authToken);
  })[0];
  if (!row) return null;

  var expires = row.ExpiresAt instanceof Date ? row.ExpiresAt : new Date(row.ExpiresAt);
  if (isNaN(expires.getTime()) || expires.getTime() < Date.now()) return null;

  var user = sheetToObjects_(ss.getSheetByName(SHEET_USERS)).filter(function (u) {
    return String(u.UserId) === String(row.UserId);
  })[0];
  if (!user || String(user.Status || 'active') !== 'active') return null;

  return user;
}

function requireUser_(authToken) {
  var user = resolveAuthToken_(authToken);
  if (!user) throw new Error('Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');
  return user;
}

function requireAdmin_(authToken) {
  var user = requireUser_(authToken);
  if (String(user.Role) !== ROLE_ADMIN) {
    throw new Error('Chỉ tài khoản quản trị mới dùng được chức năng này.');
  }
  return user;
}

// ---------- đăng nhập / đăng xuất ----------

/** Chưa có tài khoản nào thì trang đăng nhập chuyển sang bước tạo quản trị đầu tiên. */
function getAuthStatus(authToken) {
  var ss = getDataSpreadsheet_();
  var userCount = sheetToObjects_(ss.getSheetByName(SHEET_USERS)).length;
  var user = userCount ? resolveAuthToken_(authToken) : null;
  return {
    needsBootstrap: userCount === 0,
    user: user ? publicUser_(user) : null
  };
}

function bootstrapAdmin(name, email, password) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = getDataSpreadsheet_();
    var usersSheet = ss.getSheetByName(SHEET_USERS);
    if (sheetToObjects_(usersSheet).length > 0) {
      throw new Error('Hệ thống đã có tài khoản. Vui lòng đăng nhập.');
    }

    name = (name || '').toString().trim().slice(0, 80);
    email = normalizeEmail_(email);
    if (!name) throw new Error('Vui lòng nhập họ tên.');
    if (!email) throw new Error('Vui lòng nhập email.');
    assertPasswordStrength_(password);

    var salt = newSalt_();
    var userId = newId_();
    usersSheet.appendRow([
      userId, email, name, ROLE_ADMIN, hashPassword_(password, salt), salt,
      'active', new Date(), ''
    ]);

    // Các phiên tạo từ trước khi có tài khoản chưa có chủ — giao hết cho quản trị đầu tiên.
    var sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
    var ownerCol = SESSIONS_HEADERS.indexOf('OwnerUserId') + 1;
    sheetToObjects_(sessionsSheet).forEach(function (row) {
      if (!String(row.OwnerUserId || '')) {
        sessionsSheet.getRange(row._row, ownerCol).setValue(userId);
      }
    });

    return { token: createAuthToken_(ss, userId), user: publicUser_(findRowById_(usersSheet, 'UserId', userId)) };
  } finally {
    lock.releaseLock();
  }
}

function login(email, password) {
  email = normalizeEmail_(email);
  var ss = getDataSpreadsheet_();
  var user = sheetToObjects_(ss.getSheetByName(SHEET_USERS)).filter(function (u) {
    return normalizeEmail_(u.Email) === email;
  })[0];

  // Thông báo giống nhau cho cả hai trường hợp, tránh dò xem email nào có thật.
  var failed = 'Email hoặc mật khẩu không đúng.';
  if (!user) {
    hashPassword_(password || '', 'dummy-salt-to-equalize-timing');
    throw new Error(failed);
  }
  if (String(user.Status || 'active') !== 'active') {
    throw new Error('Tài khoản này đã bị khóa. Vui lòng liên hệ quản trị viên.');
  }
  if (!safeEquals_(hashPassword_(password || '', String(user.Salt)), String(user.PasswordHash))) {
    throw new Error(failed);
  }

  return { token: createAuthToken_(ss, user.UserId), user: publicUser_(user) };
}

function logout(authToken) {
  if (!authToken) return { ok: true };
  var ss = getDataSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_TOKENS);
  var row = sheetToObjects_(sheet).filter(function (t) { return safeEquals_(t.Token, authToken); })[0];
  if (row) sheet.deleteRow(row._row);
  return { ok: true };
}

function changeMyPassword(authToken, oldPassword, newPassword) {
  var user = requireUser_(authToken);
  if (!safeEquals_(hashPassword_(oldPassword || '', String(user.Salt)), String(user.PasswordHash))) {
    throw new Error('Mật khẩu hiện tại không đúng.');
  }
  assertPasswordStrength_(newPassword);
  if (String(oldPassword) === String(newPassword)) {
    throw new Error('Mật khẩu mới phải khác mật khẩu hiện tại.');
  }

  var ss = getDataSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_USERS);
  var salt = newSalt_();
  sheet.getRange(user._row, USERS_HEADERS.indexOf('Salt') + 1).setValue(salt);
  sheet.getRange(user._row, USERS_HEADERS.indexOf('PasswordHash') + 1).setValue(hashPassword_(newPassword, salt));
  sheet.getRange(user._row, USERS_HEADERS.indexOf('MustChangePassword') + 1).setValue('');

  return { ok: true };
}

// ---------- quản trị tài khoản ----------

function listUsers(authToken) {
  beginReadBatch_();
  try { return listUsersInner_(authToken); }
  finally { endReadBatch_(); }
}

function listUsersInner_(authToken) {
  requireAdmin_(authToken);
  var ss = getDataSpreadsheet_();
  var sessions = sheetToObjects_(ss.getSheetByName(SHEET_SESSIONS));

  return sheetToObjects_(ss.getSheetByName(SHEET_USERS))
    .sort(function (a, b) { return new Date(a.CreatedAt) - new Date(b.CreatedAt); })
    .map(function (u) {
      var info = publicUser_(u);
      info.sessionCount = sessions.filter(function (s) {
        return String(s.OwnerUserId || '') === String(u.UserId);
      }).length;
      return info;
    });
}

/**
 * Admin thêm tài khoản giáo viên. Mật khẩu tạm do hệ thống sinh và chỉ hiện
 * đúng một lần cho admin bàn giao — không lưu dạng đọc được ở bất kỳ đâu.
 */
function createUser(authToken, name, email, role) {
  requireAdmin_(authToken);

  name = (name || '').toString().trim().slice(0, 80);
  email = normalizeEmail_(email);
  role = String(role) === ROLE_ADMIN ? ROLE_ADMIN : ROLE_TEACHER;
  if (!name) throw new Error('Vui lòng nhập họ tên.');
  if (!email) throw new Error('Vui lòng nhập email.');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = getDataSpreadsheet_();
    var sheet = ss.getSheetByName(SHEET_USERS);
    var taken = sheetToObjects_(sheet).some(function (u) {
      return normalizeEmail_(u.Email) === email;
    });
    if (taken) throw new Error('Email này đã được dùng cho một tài khoản khác.');

    var tempPassword = generateTempPassword_();
    var salt = newSalt_();
    sheet.appendRow([
      newId_(), email, name, role, hashPassword_(tempPassword, salt), salt,
      'active', new Date(), 'TRUE'
    ]);

    return { email: email, name: name, role: role, tempPassword: tempPassword };
  } finally {
    lock.releaseLock();
  }
}

function resetUserPassword(authToken, userId) {
  var admin = requireAdmin_(authToken);
  var ss = getDataSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_USERS);
  var user = findRowById_(sheet, 'UserId', userId);
  if (!user) throw new Error('Không tìm thấy tài khoản.');

  var tempPassword = generateTempPassword_();
  var salt = newSalt_();
  sheet.getRange(user._row, USERS_HEADERS.indexOf('Salt') + 1).setValue(salt);
  sheet.getRange(user._row, USERS_HEADERS.indexOf('PasswordHash') + 1).setValue(hashPassword_(tempPassword, salt));
  sheet.getRange(user._row, USERS_HEADERS.indexOf('MustChangePassword') + 1).setValue('TRUE');

  revokeTokensFor_(ss, userId);
  return { email: String(user.Email), name: String(user.Name), tempPassword: tempPassword };
}

function setUserStatus(authToken, userId, status) {
  var admin = requireAdmin_(authToken);
  if (String(admin.UserId) === String(userId)) {
    throw new Error('Bạn không thể tự khóa tài khoản của chính mình.');
  }
  status = status === 'disabled' ? 'disabled' : 'active';

  var ss = getDataSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_USERS);
  var user = findRowById_(sheet, 'UserId', userId);
  if (!user) throw new Error('Không tìm thấy tài khoản.');

  sheet.getRange(user._row, USERS_HEADERS.indexOf('Status') + 1).setValue(status);
  if (status === 'disabled') revokeTokensFor_(ss, userId);

  return listUsers(authToken);
}

function setUserRole(authToken, userId, role) {
  var admin = requireAdmin_(authToken);
  role = String(role) === ROLE_ADMIN ? ROLE_ADMIN : ROLE_TEACHER;

  // Tự hạ cấp mình sẽ đổi xong rồi mới mất quyền đọc lại danh sách — chặn từ đầu cho rõ ràng.
  if (String(admin.UserId) === String(userId) && role !== ROLE_ADMIN) {
    throw new Error('Bạn không thể tự hạ cấp tài khoản của chính mình. Hãy nhờ một quản trị viên khác.');
  }

  var ss = getDataSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_USERS);
  var user = findRowById_(sheet, 'UserId', userId);
  if (!user) throw new Error('Không tìm thấy tài khoản.');

  // Phải luôn còn ít nhất một quản trị viên hoạt động, nếu không sẽ không ai vào được trang quản trị.
  if (String(user.Role) === ROLE_ADMIN && role !== ROLE_ADMIN) {
    var otherAdmins = sheetToObjects_(sheet).filter(function (u) {
      return String(u.Role) === ROLE_ADMIN &&
        String(u.Status || 'active') === 'active' &&
        String(u.UserId) !== String(userId);
    }).length;
    if (!otherAdmins) throw new Error('Phải còn ít nhất một tài khoản quản trị.');
  }

  sheet.getRange(user._row, USERS_HEADERS.indexOf('Role') + 1).setValue(role);
  return listUsers(authToken);
}

function revokeTokensFor_(ss, userId) {
  var sheet = ss.getSheetByName(SHEET_TOKENS);
  var rows = sheetToObjects_(sheet).filter(function (t) {
    return String(t.UserId) === String(userId);
  });
  // Xoá từ dưới lên để chỉ số dòng phía trên không bị dịch.
  rows.sort(function (a, b) { return b._row - a._row; })
      .forEach(function (t) { sheet.deleteRow(t._row); });
}

// ===================== DASHBOARD GIÁO VIÊN =====================

function dayKey_(d) {
  var x = (d instanceof Date) ? d : new Date(d);
  if (isNaN(x.getTime())) return '';
  var p = function (n) { return n < 10 ? '0' + n : '' + n; };
  return x.getFullYear() + '-' + p(x.getMonth() + 1) + '-' + p(x.getDate());
}

/**
 * Tổng hợp toàn bộ hoạt động giảng dạy của một tài khoản.
 * Chỉ dùng dữ liệu đã có sẵn: phiên, câu hỏi, phiếu bầu, người chơi —
 * không thêm khái niệm mới như lịch dạy hay lớp học.
 */
var DASH_CACHE_TTL = 30;   // giây

/**
 * Dashboard quét toàn bộ 5 bảng và gộp số liệu chéo nhiều phiên — đây là lượt
 * đọc nặng nhất trong app. Số liệu tổng kết không cần tươi từng giây, nên đệm lại
 * 30 giây cho mỗi người. Nút làm mới trên trang bỏ qua đệm khi cần số mới nhất.
 */
function getTeacherDashboard(authToken, skipCache) {
  perfStart_();
  // Mở bộ đệm đọc TRƯỚC cả bước xác thực: buildTeacherDashboard_ cũng gọi requireUser_,
  // nếu không gộp thì bảng Users và AuthTokens bị đọc hai lần trong cùng một lượt.
  beginReadBatch_();
  try {
    var user = requireUser_(authToken);
    var cache = scriptCache_();
    var key = 'lp_dash_' + user.UserId;

    if (cache && !skipCache) {
      var hit = null;
      try { hit = timeIt_('docDem', function () { return cache.get(key); }); } catch (e) {}
      if (hit) {
        try {
          var cached = JSON.parse(hit);
          cached._perf = perfResult_(true);
          return cached;
        } catch (e) {}
      }
    }

    var result = buildTeacherDashboard_(authToken);
    if (cache) {
      try { cache.put(key, JSON.stringify(result), DASH_CACHE_TTL); } catch (e) {}
    }
    result._perf = perfResult_(false);
    return result;
  } finally {
    endReadBatch_();
  }
}

function buildTeacherDashboard_(authToken) {
  var user = requireUser_(authToken);
  var isAdmin = String(user.Role) === ROLE_ADMIN;
  var ss = getDataSpreadsheet_();

  var mySessions = sheetToObjects_(ss.getSheetByName(SHEET_SESSIONS)).filter(function (s) {
    return isAdmin || String(s.OwnerUserId || '') === String(user.UserId);
  });
  var mine = {};
  mySessions.forEach(function (s) { mine[s.SessionId] = s; });

  // ---- câu hỏi của tôi ----
  var myQuestions = sheetToObjects_(ss.getSheetByName(SHEET_QUESTIONS))
    .filter(function (q) { return mine[q.SessionId]; });
  var qById = {};
  myQuestions.forEach(function (q) {
    var correct = parseCorrect_(q.CorrectJSON);
    qById[q.QuestionId] = {
      sessionId: q.SessionId,
      status: String(q.Status),
      correct: correct,
      hasCorrect: correct.length > 0,
      type: String(q.Type)
    };
  });

  // ---- người chơi, gộp theo tên như bảng điểm ----
  var players = sheetToObjects_(ss.getSheetByName(SHEET_PLAYERS))
    .filter(function (p) { return mine[p.SessionId]; });
  var hashToName = {};
  var studentSessions = {};
  players.forEach(function (p) {
    var key = normalizeNameKey_(p.Name);
    if (!key) return;
    hashToName[p.VoterHash] = String(p.Name).trim();
    if (!studentSessions[key]) studentSessions[key] = {};
    studentSessions[key][p.SessionId] = true;
  });

  // ---- phiếu bầu ----
  var byDay = {};
  var students = {};
  var answeredPairs = {};        // (người, câu) đã trả lời — đếm lượt, không đếm từng ô tích
  var votedSessions = {};

  sheetToObjects_(ss.getSheetByName(SHEET_VOTES)).forEach(function (v) {
    var q = qById[v.QuestionId];
    if (!q) return;

    var day = dayKey_(v.CreatedAt);
    if (day) byDay[day] = (byDay[day] || 0) + 1;
    votedSessions[q.sessionId] = true;

    var rawName = hashToName[v.VoterHash] || String(v.VoterName || '').trim();
    var key = normalizeNameKey_(rawName);
    if (!key) return;

    if (!students[key]) {
      students[key] = { name: rawName, right: 0, graded: 0, answered: 0, picks: {} };
    }
    var st = students[key];
    if (rawName.length > st.name.length) st.name = rawName;

    var pairKey = key + '|' + v.QuestionId;
    if (!answeredPairs[pairKey]) { answeredPairs[pairKey] = true; st.answered++; }

    if (!st.picks[v.QuestionId]) st.picks[v.QuestionId] = [];
    st.picks[v.QuestionId].push(Number(v.OptionIndex));
  });

  // ---- chấm điểm từng học viên: đúng tuyệt đối, giống bảng điểm ----
  Object.keys(students).forEach(function (key) {
    var st = students[key];
    Object.keys(st.picks).forEach(function (qid) {
      var q = qById[qid];
      if (!q || !q.hasCorrect) return;
      st.graded++;
      var picks = st.picks[qid].slice().sort(function (a, b) { return a - b; });
      if (sameAnswerSet_(picks, q.correct)) st.right++;
    });
    st.percent = st.graded ? Math.round((st.right / st.graded) * 100) : null;
    st.sessions = Object.keys(studentSessions[key] || {}).length;
    delete st.picks;
  });

  var studentList = Object.keys(students).map(function (k) { return students[k]; });

  // ---- tỉ lệ tham gia: đã trả lời / số lượt đáng lẽ phải trả lời ----
  var openedBySession = {};
  myQuestions.forEach(function (q) {
    if (q.Status === 'open' || q.Status === 'closed') {
      openedBySession[q.SessionId] = (openedBySession[q.SessionId] || 0) + 1;
    }
  });
  var playersBySession = {};
  players.forEach(function (p) {
    playersBySession[p.SessionId] = (playersBySession[p.SessionId] || 0) + 1;
  });
  var expected = 0;
  Object.keys(openedBySession).forEach(function (sid) {
    expected += openedBySession[sid] * (playersBySession[sid] || 0);
  });
  var answeredTotal = Object.keys(answeredPairs).length;

  var totalRight = 0, totalGraded = 0;
  studentList.forEach(function (s) { totalRight += s.right; totalGraded += s.graded; });

  // ---- hoạt động 7 ngày gần nhất ----
  var DOW = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
  var activity = [];
  var today = new Date();
  for (var i = 6; i >= 0; i--) {
    var d = new Date(today.getFullYear(), today.getMonth(), today.getDate() - i);
    var k = dayKey_(d);
    activity.push({ day: k, label: DOW[d.getDay()], count: byDay[k] || 0, isToday: i === 0 });
  }

  // ---- danh sách phiên ----
  mySessions.sort(function (a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });
  var ownerNames = {};
  sheetToObjects_(ss.getSheetByName(SHEET_USERS)).forEach(function (u) {
    ownerNames[String(u.UserId)] = String(u.Name || u.Email);
  });

  var sessionList = mySessions.map(function (s) {
    return {
      sessionId: s.SessionId,
      code: String(s.Code),
      title: String(s.Title),
      status: String(s.Status),
      createdAt: toIso_(s.CreatedAt),
      questionCount: myQuestions.filter(function (q) { return q.SessionId === s.SessionId; }).length,
      playerCount: playersBySession[s.SessionId] || 0,
      ownerName: ownerNames[String(s.OwnerUserId || '')] || '',
      isMine: String(s.OwnerUserId || '') === String(user.UserId)
    };
  });

  studentList.sort(function (a, b) {
    if (b.answered !== a.answered) return b.answered - a.answered;
    return a.name.localeCompare(b.name, 'vi');
  });

  return {
    viewer: publicUser_(user),
    isAdmin: isAdmin,
    totals: {
      sessions: mySessions.length,
      activeSessions: mySessions.filter(function (s) { return s.Status === 'active'; }).length,
      questions: myQuestions.length,
      openedQuestions: Object.keys(openedBySession).reduce(function (a, k) { return a + openedBySession[k]; }, 0),
      students: studentList.length,
      answers: answeredTotal
    },
    participation: {
      answered: answeredTotal,
      expected: expected,
      percent: expected ? Math.round((answeredTotal / expected) * 100) : null
    },
    accuracy: {
      right: totalRight,
      graded: totalGraded,
      percent: totalGraded ? Math.round((totalRight / totalGraded) * 100) : null
    },
    activity: activity,
    byDay: byDay,
    students: studentList.slice(0, 40),
    sessions: sessionList
  };
}
