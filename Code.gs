// Phòng thi thử IELTS Speaking - máy chủ lưu bài (chạy trong tài khoản Google của cô)
// Link giáo viên riêng được tự tạo trong trang tính (tab LINK CUA CO)
var FOLDER_NAME = 'Mock test IELTS - Bài làm học sinh';

function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    var fn = {assignment: getAssignment, start: startSub, answer: saveAnswer, finish: finishSub, result: getResult,
              t_list: tList, t_assign: tAssign, t_sub: tSub, t_audio: tAudio, t_grade: tGrade, t_roster: tRoster}[q.action];
    if (!fn) throw new Error('Yêu cầu không hợp lệ');
    ensureTeacherLink();
    if (q.action.indexOf('t_') === 0) checkTeacher(q.password);
    out = {ok: true, data: fn(q)};
  } catch (err) {
    out = {ok: false, error: String(err.message || err)};
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function ensureTeacherLink() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('TEACHER_KEY')) return;
  locked(function () {
    if (p.getProperty('TEACHER_KEY')) return;
    var key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    book().insertSheet('LINK CUA CO').appendRow(['Link chấm bài của cô Nga (không gửi cho ai):', 'https://ngavu2808.github.io/mocktest/giaovien.html#k=' + key]);
    p.setProperty('TEACHER_KEY', key);
  });
}
function checkTeacher(k) {
  var real = PropertiesService.getScriptProperties().getProperty('TEACHER_KEY');
  if (!real || k !== real) throw new Error('Link giáo viên không đúng');
}

function folder() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('FOLDER_ID');
  if (id) return DriveApp.getFolderById(id);
  var f = DriveApp.createFolder(FOLDER_NAME);
  p.setProperty('FOLDER_ID', f.getId());
  return f;
}
function book() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.create('Mock test IELTS - Danh sách bài nộp');
  ss.getSheets()[0].setName('BaiTap').appendRow(['id', 'ngayGiao', 'json']);
  ss.insertSheet('BaiNop').appendRow(['id', 'khoa', 'hocSinh', 'lop', 'baiTap', 'ngay', 'trangThai', 'traLoi', 'cham', 'nopLuc', 'linkNghe', 'maThuMuc']);
  DriveApp.getFileById(ss.getId()).moveTo(folder());
  p.setProperty('SHEET_ID', ss.getId());
  return ss;
}
function rows(name) { return book().getSheetByName(name).getDataRange().getValues(); }
function find(name, id) {
  var r = rows(name);
  for (var i = 1; i < r.length; i++) if (r[i][0] === id) return {row: i + 1, v: r[i]};
  throw new Error('Không tìm thấy');
}
function newId(n) { return Utilities.getUuid().replace(/-/g, '').slice(0, n); }
function clean(s, max) { s = String(s || '').trim().slice(0, max); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function locked(fn) {
  var l = LockService.getScriptLock(); l.waitLock(30000);
  try { var r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
}

function getAssignment(q) {
  var m = /^u([1-9]|[12][0-9]|30)$/.exec(q.id);  // bài tự chọn theo Unit, không cần giao trước
  if (m) return {id: q.id, title: 'Unit ' + m[1], unit: Number(m[1]), p1: [0, 1, 2, 3], p3: [0, 1, 2, 3], due: '', note: ''};
  return JSON.parse(find('BaiTap', q.id).v[2]);
}

function startSub(q) {
  getAssignment({id: q.assignment});
  var name = clean(q.name, 60);
  if (!name) throw new Error('Chưa nhập họ tên');
  return locked(function () {
    var sid = 's' + newId(12), key = 'k' + newId(24);
    var day = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd-MM-yyyy HH.mm');
    var dir = folder().createFolder(name.replace(/^'/, '') + ' - ' + String(q.cls || '').trim().slice(0, 30) + ' - ' + q.assignment + ' - ' + day);
    book().getSheetByName('BaiNop').appendRow([sid, key, name, clean(q.cls, 30), q.assignment, day, 'dang-nop', '{}', '', '', dir.getUrl(), dir.getId()]);
    return {sid: sid, key: key};
  });
}
function own(q) {
  var s = find('BaiNop', q.sid);
  if (s.v[1] !== q.key) throw new Error('Không có quyền');
  return s;
}
function saveAnswer(q) {
  var i = Number(q.index);
  if (!(i >= 0 && i < 20 && Math.floor(i) === i)) throw new Error('Số câu không hợp lệ');
  if (!q.audio || q.audio.length > 11000000) throw new Error('File ghi âm trống hoặc quá lớn');
  if (!/^audio\/(webm|mp4|ogg)/.test(q.mime)) throw new Error('Định dạng không hỗ trợ');
  var cur = own(q);
  if (cur.v[6] !== 'dang-nop') throw new Error('Bài này đã nộp xong');
  var ext = q.mime.indexOf('mp4') > 0 ? 'm4a' : q.mime.indexOf('ogg') > 0 ? 'ogg' : 'webm';
  var blob = Utilities.newBlob(Utilities.base64Decode(q.audio), q.mime.split(';')[0], 'Cau ' + (i + 1) + '.' + ext);
  var file = DriveApp.getFolderById(cur.v[11]).createFile(blob);
  return locked(function () {
    var s = own(q), a = JSON.parse(s.v[7]);
    a[i] = {fileId: file.getId(), mime: q.mime.split(';')[0]};
    book().getSheetByName('BaiNop').getRange(s.row, 8).setValue(JSON.stringify(a));
    return true;
  });
}
function finishSub(q) {
  return locked(function () {
    var s = own(q);
    if (s.v[6] === 'dang-nop') {
      var sh = book().getSheetByName('BaiNop');
      sh.getRange(s.row, 7).setValue('cho-cham');
      sh.getRange(s.row, 10).setValue(new Date().toISOString());
    }
    return true;
  });
}
function getResult(q) {
  var s = own(q);
  return {name: s.v[2], status: s.v[6], assignment: getAssignment({id: s.v[4]}), grade: s.v[8] ? JSON.parse(s.v[8]) : null};
}

function tList() {
  var as = rows('BaiTap').slice(1).map(function (r) { return JSON.parse(r[2]); });
  var subs = rows('BaiNop').slice(1).map(function (r) {
    return {sid: r[0], name: r[2], cls: r[3], assignment: r[4], date: String(r[5] instanceof Date ? r[5].toISOString() : r[5]),
            status: r[6], late: isLate(as, r), overall: r[8] ? JSON.parse(r[8]).overall : null};
  });
  return {assignments: as.reverse(), subs: subs.reverse(), roster: roster()};
}
// Hạn nộp: 12:00 trưa (giờ Việt Nam) của ngày được chọn
function isLate(as, r) {
  var a = as.filter(function (x) { return x.id === r[4]; })[0];
  return !!(a && a.due && r[9] && new Date(r[9]).getTime() > new Date(a.due + 'T12:00:00+07:00').getTime());
}
function roster() { return JSON.parse(PropertiesService.getScriptProperties().getProperty('ROSTER') || '[]'); }
function tRoster(q) {
  var names = (q.names || []).map(function (n) { return String(n).trim().slice(0, 60); }).filter(String).slice(0, 150);
  PropertiesService.getScriptProperties().setProperty('ROSTER', JSON.stringify(names));
  return names;
}
function tAssign(q) {
  var a = q.assignment || {};
  var data = {id: 'b' + newId(8), title: clean(a.title, 100), unit: Number(a.unit), p1: (a.p1 || []).map(Number).slice(0, 8),
              p3: (a.p3 || []).map(Number).slice(0, 8), due: clean(a.due, 20), note: clean(a.note, 300)};
  return locked(function () {
    book().getSheetByName('BaiTap').appendRow([data.id, new Date().toISOString(), JSON.stringify(data)]);
    return data;
  });
}
function tSub(q) {
  var v = find('BaiNop', q.sid).v;
  return {sid: v[0], key: v[1], name: v[2], cls: v[3], status: v[6], assignment: getAssignment({id: v[4]}),
          answers: JSON.parse(v[7]), grade: v[8] ? JSON.parse(v[8]) : null};
}
function tAudio(q) {
  var a = JSON.parse(find('BaiNop', q.sid).v[7])[q.index];
  if (!a) throw new Error('Câu này không có bản ghi');
  return {mime: a.mime, audio: Utilities.base64Encode(DriveApp.getFileById(a.fileId).getBlob().getBytes())};
}
function tGrade(q) {
  return locked(function () {
    var s = find('BaiNop', q.sid), g = q.grade || {};
    var sh = book().getSheetByName('BaiNop');
    sh.getRange(s.row, 9).setValue(JSON.stringify(g));
    sh.getRange(s.row, 7).setValue('da-cham');
    return true;
  });
}
