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

function getOpeningBalance() {
  const rows = sheetToObjects('CauHinh');
  const found = rows.find(r => String(r.Key || '').trim() === 'fundOpeningBalance');
  return found ? (Number(String(found.Value || '0').replace(/,/g, '')) || 0) : 0;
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
  if (role === 'treasurer') {
    return pin !== '' && pin === String(TREASURER_PIN).trim();
  }
  return pin !== '' && pin === String(ADMIN_PIN).trim();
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

function doGet(e) {
  try {
    const members = sheetToObjects('ThanhVien');
    return jsonOut({
      ok: true,
      updatedAt: new Date().toISOString(),
      members: members,
      runners: members,
      runs: sheetToObjects('HoatDong'),
      challenges: sheetToObjects('ThuThach'),
      paymentRequests: sheetToObjects('XacNhanNopTien'),
      fundTransactions: sheetToObjects('QuyNhom'),
      fundOpeningBalance: getOpeningBalance()
    });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    // Nhận buổi chạy tự động từ điện thoại (file AutoSync.gs, chỉ chạy khi link có ?auto=...)
    if (e.parameter && e.parameter.auto) return autoNhanBuoiChay_(e);
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const action = String(body.action || '').trim();

    if (action === 'verify_pin') {
      const role = body.role === 'treasurer' ? 'treasurer' : 'admin';
      if (checkPin(role, body.pin)) return jsonOut({ ok: true, role: role });
      return jsonOut({ ok: false, error: 'Mã PIN không đúng!' });
    }

    if (action === 'submit_run') {
      const sh = getOrCreateSheet('HoatDong', ['Id', 'Month', 'RunnerId', 'RunnerName', 'Date', 'Km', 'Pace', 'Proof', 'OutdoorMap', 'Status', 'CreatedAt', 'ReviewedAt', 'ReviewNote']);
      const id = String(body.id || ('sub_' + Date.now()));
      sh.appendRow([
        id, "'" + String(body.month || ''), String(body.runnerId || ''), String(body.runnerName || ''),
        String(body.date || ''), Number(body.km) || 0, String(body.pace || ''), String(body.proof || ''),
        body.outdoorMap ? true : false, 'pending', String(body.createdAt || new Date().toISOString()), '', ''
      ]);
      return jsonOut({ ok: true, id: id });
    }

    if (action === 'review_run') {
      if (!checkPin('admin', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Admin không đúng!' });
      const id = String(body.id || '');
      const decision = body.decision === 'approve' ? 'approved' : 'rejected';
      const note = String(body.note || '');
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

      shRuns.getRange(foundRow, 10).setValue(decision);
      shRuns.getRange(foundRow, 12).setValue(new Date().toISOString());
      shRuns.getRange(foundRow, 13).setValue(note);

      if (decision === 'approved' && prevStatus !== 'approved') {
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
            break;
          }
        }
      }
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
      const runnerId = String(body.runnerId || '').trim();
      const monthCol = headers.indexOf('month');
      const idCol = headers.indexOf('runnerid');
      const monthRows = vals.filter((v, i) => i > 0 && String(v[monthCol]).trim() === month);
      if (monthRows.length === 0) return jsonOut({ ok: false, error: 'Tháng ' + month + ' chưa có trong tab ThanhVien.' });

      const toCell = (k, v) => k === 'participating' ? Boolean(v)
        : (k === 'name') ? String(v || '')
        : (k === 'paidat') ? (v ? "'" + String(v) : '')
        : (Number(v) || 0);
      const lower = {};
      keys.forEach(k => { lower[k.toLowerCase()] = ch[k]; });

      if (body.isNew) {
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

    if (action === 'add_challenge') {
      const sh = getOrCreateSheet('ThuThach', ['Id', 'Month', 'RunnerId', 'RunnerName', 'Title', 'TargetKm', 'TrackMode', 'DoneKm', 'Deadline', 'Note', 'CreatedAt']);
      const id = String(body.id || ('ch_' + Date.now()));
      sh.appendRow([
        id, "'" + String(body.month || ''), String(body.runnerId || ''), String(body.runnerName || ''),
        String(body.title || ''), Number(body.targetKm) || 50, String(body.trackMode || 'sync'),
        Number(body.doneKm) || 0, String(body.deadline || ''), String(body.note || ''), String(body.createdAt || new Date().toISOString())
      ]);
      return jsonOut({ ok: true, id: id });
    }

    if (action === 'submit_payment') {
      const sh = getOrCreateSheet('XacNhanNopTien', ['Id', 'Month', 'MonthLabel', 'RunnerId', 'RunnerName', 'Amount', 'Date', 'Status', 'CreatedAt', 'ReviewedAt']);
      const id = String(body.id || ('pay_' + Date.now()));
      const waiting = sheetToObjects('XacNhanNopTien').some(r =>
        String(r.Month).trim() === String(body.month || '').trim() &&
        String(r.RunnerId).trim() === String(body.runnerId || '').trim() &&
        String(r.Status).trim().toLowerCase() === 'pending');
      if (waiting) return jsonOut({ ok: false, error: 'Đã có xác nhận của thành viên này đang chờ Thủ quỹ duyệt.' });
      sh.appendRow([
        id, "'" + String(body.month || ''), String(body.monthLabel || ''), String(body.runnerId || ''),
        String(body.runnerName || ''), Number(body.amount) || 0, "'" + String(body.date || ''),
        'pending', String(body.createdAt || new Date().toISOString()), ''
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
      const id = String(body.id || ('ft_' + Date.now()));
      const type = String(body.type || 'income');
      const amount = Number(body.amount) || 0;
      const date = String(body.date || todayVN());
      const month = String(body.month || '');
      const runnerId = String(body.runnerId || '');
      const runnerName = String(body.runnerName || '');
      const linked = Boolean(body.linkedToRunner);
      if (type === 'fine_income' && linked && !updateRunnerPaidInSheet(month, runnerId, amount, date)) {
        return jsonOut({ ok: false, error: 'Không tìm thấy ' + runnerName + ' (' + month + ') trong tab ThanhVien.' });
      }

      shFund.appendRow([
        id, "'" + date, type, amount, String(body.desc || ''),
        "'" + month, runnerId, runnerName, linked, String(body.createdAt || new Date().toISOString())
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
      return jsonOut({ ok: false, error: 'Không tìm thấy khoản thu/chi!' });
    }

    if (action === 'set_opening_balance') {
      if (!checkPin('treasurer', body.pin)) return jsonOut({ ok: false, error: 'Mã PIN Thủ quỹ không đúng!' });
      const amount = Number(body.amount) || 0;
      const shCfg = getOrCreateSheet('CauHinh', ['Key', 'Value', 'UpdatedAt']);
      const vals = shCfg.getDataRange().getDisplayValues();
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][0]).trim() === 'fundOpeningBalance') {
          shCfg.getRange(i + 1, 2).setValue(amount);
          shCfg.getRange(i + 1, 3).setValue(new Date().toISOString());
          return jsonOut({ ok: true, fundOpeningBalance: amount });
        }
      }
      shCfg.appendRow(['fundOpeningBalance', amount, new Date().toISOString()]);
      return jsonOut({ ok: true, fundOpeningBalance: amount });
    }

    return jsonOut({ ok: false, error: 'Action không hợp lệ: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
