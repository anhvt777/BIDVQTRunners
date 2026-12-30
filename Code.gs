/**
 * BIDV Run Quảng Trị - Google Apps Script Backend (Full Sync: KM + Quỹ + Nộp phạt + PIN thống nhất)
 * Hướng dẫn cập nhật:
 * 1. Điền 2 dòng ADMIN_PIN và TREASURER_PIN ngay bên dưới đúng với mã PIN bạn dùng.
 * 2. Nhấn Lưu (Ctrl+S).
 * 3. Chọn hàm setupSheets ở thanh công cụ trên rồi bấm Run (để tự tạo đủ 6 tab mới).
 * 4. Nhấn Deploy -> Manage deployments -> Edit (cây bút) -> Version: New version -> Deploy.
 */
const ADMIN_PIN = 'DIEN_MA_PIN_ADMIN_TAI_DAY';
const TREASURER_PIN = 'DIEN_MA_PIN_THU_QUY_TAI_DAY';

// Bản dữ liệu dùng chung cho mọi người xem được giữ sẵn tối đa CACHE_GIAY giây,
// để nhiều máy mở web cùng lúc không phải đọc lại cả Sheet. Mọi thay đổi từ web làm mới ngay.
const CACHE_GIAY = 60;
const CACHE_KHUC = 30000; // mỗi khúc < 100KB kể cả chữ có dấu

function getVersion_() {
  const c = CacheService.getScriptCache();
  let v = c.get('ver');
  if (!v) { v = String(Date.now()); c.put('ver', v, 21600); }
  return v;
}

function bumpVersion_() {
  CacheService.getScriptCache().put('ver', Date.now() + '-' + Math.floor(Math.random() * 1e6), 21600);
}

// Sửa tay trong Google Sheet cũng làm mới dữ liệu cho người xem
function onEdit() { bumpVersion_(); }

function cacheDoc_(ver) {
  const c = CacheService.getScriptCache();
  const n = Number(c.get('n_' + ver)) || 0;
  if (!n) return null;
  const keys = [];
  for (let i = 0; i < n; i++) keys.push('d_' + ver + '_' + i);
  const got = c.getAll(keys);
  if (keys.some(k => got[k] === undefined || got[k] === null)) return null;
  return keys.map(k => got[k]).join('');
}

function cacheGhi_(ver, text, hash) {
  const c = CacheService.getScriptCache();
  const parts = {};
  let n = 0;
  for (let i = 0; i < text.length; i += CACHE_KHUC) parts['d_' + ver + '_' + (n++)] = text.slice(i, i + CACHE_KHUC);
  c.putAll(parts, CACHE_GIAY);
  c.put('h_' + ver, hash, CACHE_GIAY);
  c.put('n_' + ver, String(n), CACHE_GIAY);
}

// Chữ người dùng nhập: chặn công thức (=, +, -, @) khi ghi vào ô
function txt_(v, max) {
  const t = String(v === undefined || v === null ? '' : v).slice(0, max || 300);
  return /^[=+\-@']/.test(t) ? "'" + t : t;
}

// Mỗi 10 phút chỉ cho nhập sai PIN 20 lần, chống dò mã
function pinSai_() {
  const c = CacheService.getScriptCache();
  c.put('pin_sai', String((Number(c.get('pin_sai')) || 0) + 1), 600);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) sh.appendRow(headers);
  }
  return sh;
}

// Dùng getDisplayValues() để tránh Google Sheets tự đổi "2026-12" thành Date lệch múi giờ!
function sheetToObjects(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  if (!sh) return [];
  const values = sh.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h || '').trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every(c => String(c || '').trim() === '')) continue;
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = row[idx]; });
    rows.push(obj);
  }
  return rows;
}

function setupSheets() {
  getOrCreateSheet('ThanhVien', ['Month', 'RunnerId', 'Name', 'Participating', 'Target', 'Done', 'Paid', 'PaidAt']);
  getOrCreateSheet('HoatDong', ['Id', 'Month', 'RunnerId', 'RunnerName', 'Date', 'Km', 'Pace', 'Proof', 'OutdoorMap', 'Status', 'CreatedAt', 'ReviewedAt', 'ReviewNote']);
  getOrCreateSheet('ThuThach', ['Id', 'Month', 'RunnerId', 'RunnerName', 'Title', 'TargetKm', 'TrackMode', 'DoneKm', 'Deadline', 'Note', 'CreatedAt']);
  getOrCreateSheet('XacNhanNopTien', ['Id', 'Month', 'MonthLabel', 'RunnerId', 'RunnerName', 'Amount', 'Date', 'Status', 'CreatedAt', 'ReviewedAt']);
  getOrCreateSheet('QuyNhom', ['Id', 'Date', 'Type', 'Amount', 'Desc', 'Month', 'RunnerId', 'RunnerName', 'LinkedToRunner', 'CreatedAt']);
  getOrCreateSheet('CauHinh', ['Key', 'Value', 'UpdatedAt']);
}

function checkPin(role, inputPin) {
  const pin = String(inputPin || '').trim();
  const dung = String(role === 'treasurer' ? TREASURER_PIN : ADMIN_PIN).trim();
  if (pin === '') return false;
  if (dung.indexOf('DIEN_MA_PIN') === 0) throw new Error('Chưa điền mã PIN ở đầu file Code.gs');
  if ((Number(CacheService.getScriptCache().get('pin_sai')) || 0) >= 20) throw new Error('Nhập sai PIN quá nhiều lần, hãy thử lại sau 10 phút');
  if (pin === dung) return true;
  pinSai_();
  return false;
}

// Ngày hôm nay theo giờ Việt Nam
function todayVN() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
}

function updateRunnerPaidInSheet(monthKey, runnerId, addAmount, paidDate) {
  const shMem = getOrCreateSheet('ThanhVien', ['Month', 'RunnerId', 'Name', 'Participating', 'Target', 'Done', 'Paid', 'PaidAt']);
  const mVals = shMem.getDataRange().getDisplayValues();
  const headers = mVals[0].map(h => String(h || '').trim().toLowerCase());
  const monthCol = headers.indexOf('month') >= 0 ? headers.indexOf('month') : 0;
  const idCol = headers.indexOf('runnerid') >= 0 ? headers.indexOf('runnerid') : (headers.indexOf('id') >= 0 ? headers.indexOf('id') : 1);
  let paidCol = headers.indexOf('paid') >= 0 ? headers.indexOf('paid') + 1 : 7;
  let paidAtCol = headers.indexOf('paidat') >= 0 ? headers.indexOf('paidat') + 1 : 8;
  if (headers.indexOf('paidat') === -1) {
    shMem.getRange(1, paidAtCol).setValue('PaidAt');
  }

  for (let j = 1; j < mVals.length; j++) {
    if (String(mVals[j][monthCol]).trim() === String(monthKey).trim() && String(mVals[j][idCol]).trim() === String(runnerId).trim()) {
      const oldPaid = Number(String(mVals[j][paidCol - 1] || '0').replace(/,/g, '')) || 0;
      const newPaid = Math.max(0, Math.round(oldPaid + (Number(addAmount) || 0)));
      shMem.getRange(j + 1, paidCol).setValue(newPaid);
      if (newPaid === 0) shMem.getRange(j + 1, paidAtCol).setValue('');
      else if (paidDate) shMem.getRange(j + 1, paidAtCol).setValue("'" + String(paidDate));
      return true;
    }
  }
  return false;
}

// Cấu hình dùng chung (tab CauHinh): mỗi tháng 1 dòng "month:2027-01", ngân hàng 1 dòng "bank"
function getConfig_(key) {
  const f = sheetToObjects('CauHinh').find(r => String(r.Key || '').trim() === key);
  return f ? f.Value : null;
}

function setConfig_(key, value) {
  const sh = getOrCreateSheet('CauHinh', ['Key', 'Value', 'UpdatedAt']);
  const vals = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === key) {
      sh.getRange(i + 1, 2).setValue(value);
      sh.getRange(i + 1, 3).setValue(new Date().toISOString());
      return;
    }
  }
  sh.appendRow([key, value, new Date().toISOString()]);
}

function cleanMonthConfig_(c) {
  const so = v => Math.max(0, Number(v) || 0);
  const chu = v => String(v || '').slice(0, 200);
  return {
    label: chu(c.label), title: chu(c.title), subtitle: chu(c.subtitle), period: chu(c.period), paceRange: chu(c.paceRange),
    fineRules: { under50: so((c.fineRules || {}).under50), between50And100: so((c.fineRules || {}).between50And100), notParticipating: so((c.fineRules || {}).notParticipating) }
  };
}

function readAll_() {
  const members = sheetToObjects('ThanhVien');
  const cfg = sheetToObjects('CauHinh');
  const months = {};
  let bank = null, opening = 0;
  cfg.forEach(r => {
    const k = String(r.Key || '').trim();
    try {
      if (k.indexOf('month:') === 0) months[k.slice(6)] = JSON.parse(r.Value);
      else if (k === 'bank') bank = JSON.parse(r.Value);
      else if (k === 'fundOpeningBalance') opening = Number(String(r.Value || '0').replace(/,/g, '')) || 0;
    } catch (err) {}
  });
  return {
    ok: true,
    members: members,
    runs: sheetToObjects('HoatDong'),
    challenges: sheetToObjects('ThuThach'),
    paymentRequests: sheetToObjects('XacNhanNopTien'),
    fundTransactions: sheetToObjects('QuyNhom'),
    fundOpeningBalance: opening,
    monthsConfig: months,
    bank: bank
  };
}

function textOut_(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const known = e && e.parameter ? String(e.parameter.v || '') : '';
    let ver = getVersion_();
    let text = cacheDoc_(ver);
    let hash = text ? CacheService.getScriptCache().get('h_' + ver) : '';

    if (!text) {
      // Chỉ một lượt đọc Sheet, các máy khác chờ rồi dùng chung kết quả
      const lock = LockService.getScriptLock();
      const giu = lock.tryLock(8000);
      try {
        ver = getVersion_();
        text = cacheDoc_(ver);
        if (text) hash = CacheService.getScriptCache().get('h_' + ver);
        else {
          const data = readAll_();
          hash = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(data), Utilities.Charset.UTF_8));
          data.version = hash;
          text = JSON.stringify(data);
          cacheGhi_(ver, text, hash);
        }
      } finally {
        if (giu) lock.releaseLock();
      }
    }
    // Máy đã có đúng bản này thì chỉ trả lời "không đổi", khỏi tải lại toàn bộ
    if (known && known === hash) return jsonOut({ ok: true, unchanged: true, version: hash });
    return textOut_(text);
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse((e.postData && e.postData.contents) || '{}');
    if (body.action === 'verify_pin') {
      const role = body.role === 'treasurer' ? 'treasurer' : 'admin';
      if (checkPin(role, body.pin)) return jsonOut({ ok: true, role: role });
      return jsonOut({ ok: false, error: 'Mã PIN không đúng!' });
    }
  } catch (err) {
    return jsonOut({ ok: false, error: String((err && err.message) || err) });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return jsonOut({ ok: false, busy: true, error: 'Đang có nhiều người gửi cùng lúc, hãy thử lại' });
  try {
    const out = xuLyPost_(body);
    SpreadsheetApp.flush();
    return out;
  } catch (err) {
    return jsonOut({ ok: false, error: String((err && err.message) || err) });
  } finally {
    bumpVersion_();
    lock.releaseLock();
  }
}

function daCoId_(sheetName, id) {
  return sheetToObjects(sheetName).some(r => String(r.Id).trim() === id);
}

function xuLyPost_(body) {
  const action = String(body.action || '').trim();

  if (action === 'submit_run') {
    const sh = getOrCreateSheet('HoatDong', ['Id', 'Month', 'RunnerId', 'RunnerName', 'Date', 'Km', 'Pace', 'Proof', 'OutdoorMap', 'Status', 'CreatedAt', 'ReviewedAt', 'ReviewNote']);
    const id = txt_(body.id || ('sub_' + Date.now()), 60);
    const km = Number(body.km) || 0;
    if (!/^\d{4}-\d{2}$/.test(String(body.month)) || !/^\d{4}-\d{2}-\d{2}$/.test(String(body.date)) || km <= 0 || km > 300) {
      return jsonOut({ ok: false, error: 'Ngày hoặc số km không hợp lệ.' });
    }
    if (daCoId_('HoatDong', id)) return jsonOut({ ok: true, id: id }); // gửi lại do mạng chập chờn
    sh.appendRow([
      id, "'" + String(body.month || ''), txt_(body.runnerId), txt_(body.runnerName),
      "'" + String(body.date), km, "'" + String(body.pace || '').slice(0, 10), txt_(body.proof, 500),
      body.outdoorMap ? true : false, 'pending', new Date().toISOString(), '', ''
    ]);
    return jsonOut({ ok: true, id: id });
  }

  if (action === 'review_run') {
    if (!checkPin('admin', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Admin không đúng!' });
    const id = String(body.id || '');
    const decision = body.decision === 'approve' ? 'approved' : 'rejected';
    const note = txt_(body.note);
    const shRuns = getOrCreateSheet('HoatDong', ['Id', 'Month', 'RunnerId', 'RunnerName', 'Date', 'Km', 'Pace', 'Proof', 'OutdoorMap', 'Status', 'CreatedAt', 'ReviewedAt', 'ReviewNote']);
    const vals = shRuns.getDataRange().getDisplayValues();
    let foundRow = -1, runMonth = '', runRunnerId = '', runKm = 0, prevStatus = '';
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]).trim() === id) {
        foundRow = i + 1;
        runMonth = String(vals[i][1] || '').trim();
        runRunnerId = String(vals[i][2] || '').trim();
        runKm = Number(String(vals[i][5] || '0').replace(',', '.')) || 0;
        prevStatus = String(vals[i][9] || '').trim().toLowerCase();
        break;
      }
    }
    if (foundRow === -1) return jsonOut({ ok: false, error: 'Không tìm thấy bài chạy!' });
    if (prevStatus === decision) return jsonOut({ ok: true, message: 'Đã xử lý trước đó.' });
    if (prevStatus !== 'pending') return jsonOut({ ok: false, error: 'Bài này đã được xử lý trước đó.' });

    // Cộng KM trước; không thấy thành viên thì báo lỗi, không đánh dấu đã duyệt
    if (decision === 'approved') {
      let daCong = false;
      const shMem = getOrCreateSheet('ThanhVien', ['Month', 'RunnerId', 'Name', 'Participating', 'Target', 'Done', 'Paid', 'PaidAt']);
      const mVals = shMem.getDataRange().getDisplayValues();
      const headers = mVals[0].map(h => String(h || '').trim().toLowerCase());
      const doneCol = headers.indexOf('done') >= 0 ? headers.indexOf('done') + 1 : 6;
      const monthCol = headers.indexOf('month') >= 0 ? headers.indexOf('month') : 0;
      const idCol = headers.indexOf('runnerid') >= 0 ? headers.indexOf('runnerid') : (headers.indexOf('id') >= 0 ? headers.indexOf('id') : 1);
      for (let j = 1; j < mVals.length; j++) {
        if (String(mVals[j][monthCol]).trim() === runMonth && String(mVals[j][idCol]).trim() === runRunnerId) {
          const oldDone = Number(String(mVals[j][doneCol - 1] || '0').replace(',', '.')) || 0;
          shMem.getRange(j + 1, doneCol).setValue(Math.round((oldDone + runKm) * 100) / 100);
          daCong = true;
          break;
        }
      }
      if (!daCong) return jsonOut({ ok: false, error: 'Không tìm thấy thành viên này trong tháng ' + runMonth + ' của tab ThanhVien.' });
    }
    shRuns.getRange(foundRow, 10).setValue(decision);
    shRuns.getRange(foundRow, 12).setValue(new Date().toISOString());
    shRuns.getRange(foundRow, 13).setValue(note);
    return jsonOut({ ok: true, id: id, status: decision });
  }

  // Sửa / thêm thành viên từ web: chỉ ghi các ô có trong body.changes
  if (action === 'save_member') {
    const ch = body.changes || {};
    const keys = Object.keys(ch);
    const isMoney = k => k === 'paid' || k === 'paidAt';
    if (keys.some(isMoney) && !checkPin('treasurer', body.treasurerPin)) return jsonOut({ ok: false, error: 'Mã PIN Thủ quỹ không đúng!' });
    if ((body.isNew || !keys.every(isMoney)) && !checkPin('admin', body.adminPin)) return jsonOut({ ok: false, error: 'Mã PIN Admin không đúng!' });

    const sh = getOrCreateSheet('ThanhVien', ['Month', 'RunnerId', 'Name', 'Participating', 'Target', 'Done', 'Paid', 'PaidAt']);
    const vals = sh.getDataRange().getDisplayValues();
    const headers = vals[0].map(h => String(h || '').trim().toLowerCase());
    if (headers.indexOf('paidat') === -1) {
      sh.getRange(1, headers.length + 1).setValue('PaidAt');
      headers.push('paidat');
    }
    const month = String(body.month || '').trim();
    const runnerId = txt_(body.runnerId).trim();
    const monthCol = headers.indexOf('month');
    const idCol = headers.indexOf('runnerid');
    const monthRows = vals.filter((v, i) => i > 0 && String(v[monthCol]).trim() === month);
    if (monthRows.length === 0) return jsonOut({ ok: false, error: 'Tháng ' + month + ' chưa có trong tab ThanhVien.' });

    const toCell = (k, v) => k === 'participating' ? Boolean(v)
      : (k === 'name') ? txt_(v, 60)
      : (k === 'paidat') ? (v ? "'" + String(v) : '')
      : (Number(v) || 0);
    const lower = {};
    keys.forEach(k => { lower[k.toLowerCase()] = ch[k]; });

    if (body.isNew) {
      if (vals.some((v, i) => i > 0 && String(v[monthCol]).trim() === month && String(v[idCol]).trim() === runnerId)) return jsonOut({ ok: true, id: runnerId });
      sh.appendRow(headers.map(h => h === 'month' ? "'" + month : h === 'runnerid' ? runnerId
        : ['name', 'participating', 'target', 'done', 'paid', 'paidat'].indexOf(h) >= 0 ? toCell(h, lower[h]) : ''));
      return jsonOut({ ok: true, id: runnerId });
    }
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][monthCol]).trim() === month && String(vals[i][idCol]).trim() === runnerId) {
        ['name', 'participating', 'target', 'done', 'paid', 'paidat'].forEach(h => {
          if (h in lower && headers.indexOf(h) >= 0) sh.getRange(i + 1, headers.indexOf(h) + 1).setValue(toCell(h, lower[h]));
        });
        return jsonOut({ ok: true, id: runnerId });
      }
    }
    return jsonOut({ ok: false, error: 'Không tìm thấy thành viên trong tab ThanhVien.' });
  }

  // Xóa thành viên khỏi 1 tháng. Đã nộp tiền thì không xóa, để số dư quỹ không bị hụt.
  if (action === 'delete_member') {
    if (!checkPin('admin', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Admin không đúng!' });
    const sh = getOrCreateSheet('ThanhVien', ['Month', 'RunnerId', 'Name', 'Participating', 'Target', 'Done', 'Paid', 'PaidAt']);
    const rows = sheetToObjects('ThanhVien').filter(r => String(r.Month).trim() === String(body.month));
    const me = rows.find(r => String(r.RunnerId).trim() === String(body.runnerId));
    if (!me) return jsonOut({ ok: true });
    if (Number(String(me.Paid || '0').replace(/,/g, '')) > 0) {
      return jsonOut({ ok: false, error: me.Name + ' đã nộp tiền trong tháng này nên không xóa được. Hãy chuyển sang "Không tham gia".' });
    }
    if (rows.length === 1) return jsonOut({ ok: false, error: 'Không thể xóa thành viên cuối cùng của tháng.' });
    const vals = sh.getDataRange().getDisplayValues();
    const h = vals[0].map(x => String(x || '').trim().toLowerCase());
    for (let i = vals.length - 1; i > 0; i--) {
      if (String(vals[i][h.indexOf('month')]).trim() === String(body.month) && String(vals[i][h.indexOf('runnerid')]).trim() === String(body.runnerId)) sh.deleteRow(i + 1);
    }
    return jsonOut({ ok: true });
  }

  // Tháng mới: chép danh sách và mục tiêu của tháng nguồn, KM và tiền đã nộp về 0
  if (action === 'add_month') {
    if (!checkPin('admin', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Admin không đúng!' });
    const month = String(body.month || '').trim();
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) return jsonOut({ ok: false, error: 'Mã tháng phải có dạng 2027-02.' });
    const all = sheetToObjects('ThanhVien');
    if (all.some(r => String(r.Month).trim() === month)) return jsonOut({ ok: false, error: 'Tháng này đã có trong Sheet.' });
    const src = all.filter(r => String(r.Month).trim() === String(body.fromMonth || '').trim());
    if (src.length === 0) return jsonOut({ ok: false, error: 'Không tìm thấy tháng nguồn để chép danh sách.' });
    const sh = getOrCreateSheet('ThanhVien', ['Month', 'RunnerId', 'Name', 'Participating', 'Target', 'Done', 'Paid', 'PaidAt']);
    const vals = sh.getDataRange().getDisplayValues();
    const h = vals[0].map(x => String(x || '').trim().toLowerCase());
    const out = src.map(r => {
      const o = { month: "'" + month, runnerid: r.RunnerId, name: txt_(r.Name, 60), participating: String(r.Participating).trim().toUpperCase() !== 'FALSE', target: Number(r.Target) || 0, done: 0, paid: 0 };
      return h.map(k => o[k] === undefined ? '' : o[k]);
    });
    out.forEach(r => sh.appendRow(r));
    setConfig_('month:' + month, JSON.stringify(cleanMonthConfig_(body.config || {})));
    return jsonOut({ ok: true, month: month });
  }

  // Quy định, mức phạt từng tháng (PIN Admin) và tài khoản nhận tiền (PIN Thủ quỹ)
  if (action === 'save_config') {
    const months = body.months || {};
    const keys = Object.keys(months);
    if (keys.length && !checkPin('admin', body.adminPin)) return jsonOut({ ok: false, error: 'Mã PIN Admin không đúng!' });
    if (body.bank && !checkPin('treasurer', body.treasurerPin)) return jsonOut({ ok: false, error: 'Mã PIN Thủ quỹ không đúng!' });
    if (keys.some(k => !/^\d{4}-\d{2}$/.test(k))) return jsonOut({ ok: false, error: 'Mã tháng không hợp lệ.' });
    keys.forEach(k => setConfig_('month:' + k, JSON.stringify(cleanMonthConfig_(months[k]))));
    if (body.bank) {
      const b = body.bank;
      setConfig_('bank', JSON.stringify({ bankId: String(b.bankId || '970418'), bankName: String(b.bankName || 'BIDV').slice(0, 60), accountNumber: String(b.accountNumber || '').slice(0, 30), accountName: String(b.accountName || '').slice(0, 80) }));
    }
    return jsonOut({ ok: true });
  }

  // Thử thách cá nhân: sửa/xóa cần PIN Admin, cộng KM theo dõi riêng thì ai cũng làm được
  if (action === 'update_challenge' || action === 'delete_challenge' || action === 'add_challenge_km') {
    if (action !== 'add_challenge_km' && !checkPin('admin', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Admin không đúng!' });
    const sh = getOrCreateSheet('ThuThach', ['Id', 'Month', 'RunnerId', 'RunnerName', 'Title', 'TargetKm', 'TrackMode', 'DoneKm', 'Deadline', 'Note', 'CreatedAt']);
    const vals = sh.getDataRange().getDisplayValues();
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]).trim() !== String(body.id || '')) continue;
      if (action === 'delete_challenge') sh.deleteRow(i + 1);
      else if (action === 'add_challenge_km') {
        const delta = Math.min(50, Math.max(0, Number(body.delta) || 0));
        sh.getRange(i + 1, 8).setValue(Math.round(((Number(vals[i][7]) || 0) + delta) * 100) / 100);
      } else {
        sh.getRange(i + 1, 3, 1, 8).setValues([[txt_(body.runnerId), txt_(body.runnerName), txt_(body.title), Number(body.targetKm) || 50,
          (body.trackMode === 'manual' ? 'manual' : 'sync'), Number(body.doneKm) || 0, body.deadline ? "'" + String(body.deadline) : '', txt_(body.note)]]);
      }
      return jsonOut({ ok: true });
    }
    return action === 'delete_challenge' ? jsonOut({ ok: true }) : jsonOut({ ok: false, error: 'Không tìm thấy thử thách.' });
  }

  if (action === 'add_challenge') {
    const sh = getOrCreateSheet('ThuThach', ['Id', 'Month', 'RunnerId', 'RunnerName', 'Title', 'TargetKm', 'TrackMode', 'DoneKm', 'Deadline', 'Note', 'CreatedAt']);
    const id = txt_(body.id || ('ch_' + Date.now()), 60);
    if (daCoId_('ThuThach', id)) return jsonOut({ ok: true, id: id });
    sh.appendRow([
      id, "'" + String(body.month || ''), txt_(body.runnerId), txt_(body.runnerName),
      txt_(body.title), Number(body.targetKm) || 50, (body.trackMode === 'manual' ? 'manual' : 'sync'),
      Number(body.doneKm) || 0, body.deadline ? "'" + String(body.deadline).slice(0, 10) : '', txt_(body.note), new Date().toISOString()
    ]);
    return jsonOut({ ok: true, id: id });
  }

  if (action === 'submit_payment') {
    const sh = getOrCreateSheet('XacNhanNopTien', ['Id', 'Month', 'MonthLabel', 'RunnerId', 'RunnerName', 'Amount', 'Date', 'Status', 'CreatedAt', 'ReviewedAt']);
    const id = txt_(body.id || ('pay_' + Date.now()), 60);
    if (daCoId_('XacNhanNopTien', id)) return jsonOut({ ok: true, id: id });
    const waiting = sheetToObjects('XacNhanNopTien').some(r =>
      String(r.Month).trim() === String(body.month || '').trim() &&
      String(r.RunnerId).trim() === txt_(body.runnerId).trim() &&
      String(r.Status).trim().toLowerCase() === 'pending');
    if (waiting) return jsonOut({ ok: false, error: 'Đã có xác nhận của thành viên này đang chờ Thủ quỹ duyệt.' });
    sh.appendRow([
      id, "'" + String(body.month || ''), txt_(body.monthLabel), txt_(body.runnerId),
      txt_(body.runnerName), Number(body.amount) || 0, "'" + String(body.date || ''),
      'pending', new Date().toISOString(), ''
    ]);
    return jsonOut({ ok: true, id: id });
  }

  if (action === 'review_payment') {
    if (!checkPin('treasurer', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Thủ quỹ không đúng!' });
    const id = String(body.id || '');
    const decision = body.decision === 'approve' ? 'approved' : 'rejected';
    const shPay = getOrCreateSheet('XacNhanNopTien', ['Id', 'Month', 'MonthLabel', 'RunnerId', 'RunnerName', 'Amount', 'Date', 'Status', 'CreatedAt', 'ReviewedAt']);
    const vals = shPay.getDataRange().getDisplayValues();
    let foundRow = -1, pMonth = '', pMonthLabel = '', pRunnerId = '', pRunnerName = '', pAmount = 0, pDate = '', prevStatus = '';
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]).trim() === id) {
        foundRow = i + 1;
        pMonth = String(vals[i][1] || '').trim();
        pMonthLabel = String(vals[i][2] || '').trim();
        pRunnerId = String(vals[i][3] || '').trim();
        pRunnerName = String(vals[i][4] || '').trim();
        pAmount = Number(String(vals[i][5] || '0').replace(/,/g, '')) || 0;
        pDate = String(vals[i][6] || '').trim() || todayVN();
        prevStatus = String(vals[i][7] || '').trim().toLowerCase();
        break;
      }
    }
    if (foundRow === -1) return jsonOut({ ok: false, error: 'Không tìm thấy yêu cầu nộp tiền!' });
    if (prevStatus === decision) return jsonOut({ ok: true, message: 'Đã xử lý trước đó.' });

    if (prevStatus !== 'pending') return jsonOut({ ok: false, error: 'Yêu cầu này đã được xử lý trước đó.' });

    // Cộng tiền trước; nếu không thấy thành viên thì báo lỗi, không đánh dấu đã duyệt
    if (decision === 'approved' && !updateRunnerPaidInSheet(pMonth, pRunnerId, pAmount, pDate)) {
      return jsonOut({ ok: false, error: 'Không tìm thấy ' + pRunnerName + ' (' + pMonth + ') trong tab ThanhVien.' });
    }
    shPay.getRange(foundRow, 8).setValue(decision);
    shPay.getRange(foundRow, 10).setValue(new Date().toISOString());

    if (decision === 'approved') {
      const shFund = getOrCreateSheet('QuyNhom', ['Id', 'Date', 'Type', 'Amount', 'Desc', 'Month', 'RunnerId', 'RunnerName', 'LinkedToRunner', 'CreatedAt']);
      shFund.appendRow([
        'ft_' + Date.now(), "'" + pDate, 'fine_income', pAmount,
        'Nộp phạt thử thách ' + (pMonthLabel || pMonth) + ' - ' + pRunnerName,
        "'" + pMonth, pRunnerId, pRunnerName, true, new Date().toISOString()
      ]);
    }
    return jsonOut({ ok: true, id: id, status: decision });
  }

  if (action === 'add_fund_tx') {
    if (!checkPin('treasurer', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Thủ quỹ không đúng!' });
    const shFund = getOrCreateSheet('QuyNhom', ['Id', 'Date', 'Type', 'Amount', 'Desc', 'Month', 'RunnerId', 'RunnerName', 'LinkedToRunner', 'CreatedAt']);
    const id = txt_(body.id || ('ft_' + Date.now()), 60);
    if (daCoId_('QuyNhom', id)) return jsonOut({ ok: true, id: id });
    const type = String(body.type || 'income');
    const amount = Number(body.amount) || 0;
    const date = String(body.date || todayVN());
    const month = String(body.month || '');
    const runnerId = txt_(body.runnerId);
    const runnerName = txt_(body.runnerName);
    const linked = Boolean(body.linkedToRunner);
    if (type === 'fine_income' && linked && !updateRunnerPaidInSheet(month, runnerId, amount, date)) {
      return jsonOut({ ok: false, error: 'Không tìm thấy ' + runnerName + ' (' + month + ') trong tab ThanhVien.' });
    }

    shFund.appendRow([
      id, "'" + date, type, amount, txt_(body.desc),
      "'" + month, runnerId, runnerName, linked, new Date().toISOString()
    ]);
    return jsonOut({ ok: true, id: id });
  }

  if (action === 'delete_fund_tx') {
    if (!checkPin('treasurer', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Thủ quỹ không đúng!' });
    const id = String(body.id || '');
    const shFund = getOrCreateSheet('QuyNhom', ['Id', 'Date', 'Type', 'Amount', 'Desc', 'Month', 'RunnerId', 'RunnerName', 'LinkedToRunner', 'CreatedAt']);
    const vals = shFund.getDataRange().getDisplayValues();
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]).trim() === id) {
        // Xóa khoản nộp phạt thì trừ lại cột Paid của thành viên
        if (String(vals[i][2]).trim() === 'fine_income' && String(vals[i][8]).trim().toUpperCase() === 'TRUE') {
          const amt = Number(String(vals[i][3] || '0').replace(/,/g, '')) || 0;
          updateRunnerPaidInSheet(String(vals[i][5]).trim(), String(vals[i][6]).trim(), -amt, '');
        }
        shFund.deleteRow(i + 1);
        return jsonOut({ ok: true, deleted: id });
      }
    }
    return jsonOut({ ok: true, deleted: id }); // đã xóa trước đó
  }

  if (action === 'set_opening_balance') {
    if (!checkPin('treasurer', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Thủ quỹ không đúng!' });
    const amount = Number(body.amount) || 0;
    setConfig_('fundOpeningBalance', amount);
    return jsonOut({ ok: true, fundOpeningBalance: amount });
  }

  return jsonOut({ ok: false, error: 'Action không hợp lệ: ' + action });
}
