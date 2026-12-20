/**
 * 基隆一日遊：報名回覆統計與桌次工具（Google Apps Script）
 *
 * 用法：開啟報名回覆的 Google 試算表 → 擴充功能 → Apps Script → 貼上本程式 → 儲存
 *       → 先執行 buildAnalysis（第一次要授權），再執行 installTriggers（讓新報名一進來就自動更新）。
 *       之後每次打開試算表也會自動重新整理；上方的「基隆行」選單可手動更新。
 *
 * 會新增這些分頁（每次執行都會重建，除「手動新增人員」「統計」的設定外不會動你的原始資料）：
 *   統計       總人數、年齡分組、門票數、保險人數、報名費、桌數、資料檢查
 *   全部人員   一人一列：家庭、姓名、身分證、生日、年齡、年齡層、桌次、檢查
 *   保險名單   姓名／身分證／生日（可直接整欄複製）
 *   門票名單   需買門票的人（未滿 6 歲免票）
 *   桌次       依家庭安排桌次，同一家人盡量同桌
 *   手動新增人員  傳教士或表單以外的人，自己填，執行後會併入
 *   收費確認  每個家庭一列：應繳人數、應收金額；「已收金額、收款日、備註」自己填，重算不會被蓋掉
 *   支出預估  午餐、門票、保險的預估支出，扣掉報名費後＝教會需補貼；黃底單價可改，重算會保留
 *   家庭對照  姓名＋自訂家庭編號＋指定桌次，覆蓋自動分組與排桌
 *
 * 資料只在你自己的 Google 帳號內處理，本程式不會傳送到任何地方。
 */

/**
 * 建議：從試算表的「擴充功能 → Apps Script」開啟本程式（綁定試算表），下面這行留空即可。
 * 如果是在 script.google.com 另外建立的獨立專案，會出現「Cannot read properties of null」，
 * 這時請把試算表網址中 /d/ 與 /edit 之間那一串貼在下面的引號裡。
 */
var SPREADSHEET_ID = '';

var DEFAULT_EVENT_DATE = new Date(2026, 11, 25); // 活動日，用來算年齡
var DEFAULT_TABLE_SIZE = 10;                     // 每桌人數
var DEFAULT_FEE = 200;                           // 報名費
var MAX_AGE = 110;                               // 超過視為生日填錯
var FREE_UNDER_AGE = 6;                          // 未滿幾歲免票、免報名費
var SHEET_STATS = '統計';
var SHEET_ALL = '全部人員';
var SHEET_INS = '保險名單';
var SHEET_TICKET = '門票名單';
var SHEET_TABLES = '桌次';
var SHEET_MANUAL = '手動新增人員';
var SHEET_FAMILY = '家庭對照';
var SHEET_PAY = '收費確認';
var SHEET_COST = '支出預估';
var SHEET_TRAIN = '火車票';
var SHEET_CONTACT = '聯絡名單';
var ID_PATTERN = /^[A-Za-z][A-Da-d1289][0-9]{8}$/;

/** 每次打開試算表：加選單並自動更新所有統計分頁。 */
function getSS_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss && SPREADSHEET_ID) ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!ss) throw new Error('找不到試算表：請從試算表的「擴充功能 → Apps Script」開啟本程式，或在程式最上方填入 SPREADSHEET_ID。');
  return ss;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('基隆行')
    .addItem('重新整理統計與桌次', 'buildAnalysis')
    .addToUi();
  try { run_(false); } catch (e) { Logger.log('自動更新失敗：' + e); }
}

/** 有人送出報名表時自動更新（需先執行一次 installTriggers）。 */
function onFormSubmit(e) {
  run_(false);
}

/** 每 10 分鐘自動更新一次（installTriggers 在無法建立「送出即更新」時的備案）。 */
function autoRefresh() {
  run_(false);
}

/** 編輯「家庭對照」「手動新增人員」或報名回覆時立刻重算；勾選「統計」的立即更新框也會重算。 */
function onEditAuto(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet(), name = sheet.getName();
  var generated = [SHEET_STATS, SHEET_ALL, SHEET_INS, SHEET_TICKET, SHEET_TRAIN, SHEET_TABLES, SHEET_CONTACT, SHEET_COST, SHEET_PAY];
  var isButton = name === SHEET_STATS && e.range.getRow() === 2 && e.range.getColumn() === 5;
  if (isButton && e.range.getValue() !== true) return;
  if (!isButton && (!name || generated.indexOf(name) >= 0)) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try { run_(false); } finally { lock.releaseLock(); }
}

/** 刪除或插入列（例如刪掉取消報名的人）時重算。 */
function onChangeAuto(e) {
  var t = e && e.changeType;
  if (t !== 'REMOVE_ROW' && t !== 'INSERT_ROW' && t !== 'REMOVE_COLUMN') return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try { run_(false); } finally { lock.releaseLock(); }
}

function installTriggers() {
  var ss = getSS_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var h = t.getHandlerFunction();
    if (h === 'onFormSubmit' || h === 'autoRefresh' || h === 'onEditAuto' || h === 'onChangeAuto') ScriptApp.deleteTrigger(t);
  });
  try {
    ScriptApp.newTrigger('onEditAuto').forSpreadsheet(ss.getId()).onEdit().create();
    Logger.log('已建立：改「家庭對照」等分頁後自動更新');
  } catch (e2) {
    Logger.log('無法建立編輯即更新（' + e2 + '），改完請手動執行 buildAnalysis 或等自動更新。');
  }
  try {
    ScriptApp.newTrigger('onChangeAuto').forSpreadsheet(ss.getId()).onChange().create();
    Logger.log('已建立：刪除或插入列後自動更新');
  } catch (e3) {
    Logger.log('無法建立刪列即更新（' + e3 + '），刪列後請勾選統計的立即更新，或執行 buildAnalysis。');
  }
  try {
    ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss.getId()).onFormSubmit().create();
    Logger.log('已建立：有人送出報名就自動更新');
  } catch (e) {
    Logger.log('無法建立送出即更新（' + e + '），改為每 10 分鐘自動更新。');
    ScriptApp.newTrigger('autoRefresh').timeBased().everyMinutes(10).create();
    Logger.log('已建立：每 10 分鐘自動更新');
  }
}

function buildAnalysis() {
  run_(true);
}

function run_(focus) {
  var ss = getSS_();
  var src = findResponseSheet_(ss);
  if (!src) throw new Error('找不到報名回覆分頁（需要有「代表人姓名」欄位）。請在報名回覆的試算表裡執行。');

  // 設定：沿用統計分頁上已有的值
  var oldStats = ss.getSheetByName(SHEET_STATS);
  var eventDate = readSetting_(oldStats, 'B1', DEFAULT_EVENT_DATE);
  var tableSize = Number(readSetting_(oldStats, 'B2', DEFAULT_TABLE_SIZE)) || DEFAULT_TABLE_SIZE;
  var fee = Number(readSetting_(oldStats, 'B3', DEFAULT_FEE)) || DEFAULT_FEE;
  if (!(eventDate instanceof Date)) eventDate = DEFAULT_EVENT_DATE;

  var people = readPeople_(src, ss, eventDate);
  applyFamilyOverrides_(ss, people);
  checkPeople_(people);
  assignTables_(people, tableSize);

  writeAll_(ss, people);
  writeInsurance_(ss, people);
  writeTickets_(ss, people);
  writeTrain_(ss, people);
  writeTables_(ss, people, tableSize);
  writeContacts_(ss, people);
  writePayments_(ss, people, fee);
  writeCosts_(ss);
  writeStats_(ss, eventDate, tableSize, fee, people);
  orderSheets_(ss, src);
  if (focus) ss.setActiveSheet(ss.getSheetByName(SHEET_STATS));
}

// ---------- 讀取 ----------

function findResponseSheet_(ss) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var lastCol = sheets[i].getLastColumn();
    if (lastCol < 1 || sheets[i].getLastRow() < 1) continue;
    var headers = sheets[i].getRange(1, 1, 1, lastCol).getValues()[0];
    for (var j = 0; j < headers.length; j++) {
      if (String(headers[j]).indexOf('代表人姓名') === 0) return sheets[i];
    }
  }
  return null;
}

function readSetting_(sheet, cell, dflt) {
  if (!sheet) return dflt;
  var v = sheet.getRange(cell).getValue();
  return (v === '' || v === null) ? dflt : v;
}

function readPeople_(src, ss, eventDate) {
  var values = src.getDataRange().getValues();
  var headers = values[0];
  // 表單改過版時，舊欄位會留在右邊，形成好幾組相同標題的欄位；每一組都要讀。
  var starts = [];
  for (var j = 0; j < headers.length; j++) {
    if (String(headers[j]).indexOf('代表人姓名') === 0) starts.push(j);
  }
  var groups = starts.map(function (st, gi) {
    var stop = gi + 1 < starts.length ? starts[gi + 1] : headers.length;
    function col(prefix) {
      for (var k = st; k < stop; k++) {
        if (String(headers[k]).indexOf(prefix) === 0) return k;
      }
      return -1;
    }
    return {
      col: col,
      name: st, id: col('代表人身分證字號'), birth: col('代表人出生日期'),
      phone: col('聯絡電話'), identity: col('身分'), go: col('怎麼去基隆'), back: col('怎麼回家'),
      diet: col('飲食需求'), mobility: col('行動需求'), note: col('備註'),
      extra: col('第 6 位以後'), oldCompanions: col('同行者保險資料')
    };
  });
  var people = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    for (var gi = 0; gi < groups.length; gi++) {
      var c = groups[gi];
      var repName = clean_(row[c.name]);
      if (!repName) continue;
      var fam = 'F' + (i + 1); // 以回覆表的列號當家庭編號，方便對照
      var shared = {
        fam: fam,
        identity: c.identity >= 0 ? clean_(row[c.identity]) : '',
        go: c.go >= 0 ? clean_(row[c.go]) : '',
        back: c.back >= 0 ? clean_(row[c.back]) : '',
        diet: c.diet >= 0 ? clean_(row[c.diet]) : '',
        mobility: c.mobility >= 0 ? clean_(row[c.mobility]) : '',
        note: c.note >= 0 ? clean_(row[c.note]) : '',
        phone: c.phone >= 0 ? clean_(row[c.phone]) : ''
      };
      people.push(makePerson_(shared, '代表人', repName, c.id >= 0 ? row[c.id] : '', c.birth >= 0 ? row[c.birth] : '', eventDate));
      for (var k = 1; k <= 5; k++) {
        var cn = c.col('同行者' + k + ' 姓名'), ci = c.col('同行者' + k + ' 身分證字號'), cb = c.col('同行者' + k + ' 出生日期');
        if (cn < 0) continue;
        var nm = clean_(row[cn]);
        if (!nm) continue;
        people.push(makePerson_(shared, '同行者', nm, ci >= 0 ? row[ci] : '', cb >= 0 ? row[cb] : '', eventDate));
      }
      // 第 6 位以後，以及舊版表單的單一「同行者保險資料」欄：每行一人，姓名／身分證／生日
      [c.extra, c.oldCompanions].forEach(function (ce) {
        if (ce < 0 || !clean_(row[ce])) return;
        String(row[ce]).split(/\r?\n/).forEach(function (raw) {
          var line = clean_(raw);
          if (!line) return;
          var parts = line.split(/[\/／,，]/);
          var p2 = makePerson_(shared, '同行者', clean_(parts[0]), parts[1], parts[2], eventDate);
          if (ce === c.oldCompanions) p2.note = (p2.note ? p2.note + '；' : '') + '舊版表單資料，請核對';
          people.push(p2);
        });
      });
    }
  }

  // 手動新增人員（傳教士等）
  var man = ss.getSheetByName(SHEET_MANUAL);
  if (!man) {
    man = ss.insertSheet(SHEET_MANUAL);
    man.getRange(1, 1, 1, 7).setValues([['家庭編號（可空白）', '角色', '姓名', '身分證字號（外籍填居留證或護照）', '出生日期', '身分', '備註']]);
    man.getRange(2, 1, 1, 7).setValues([['', '傳教士', '（範例，請改成真實資料或刪除）', '', '', '傳教士', '']]);
    man.setFrozenRows(1);
  } else if (man.getLastRow() >= 2) {
    var mv = man.getRange(2, 1, man.getLastRow() - 1, 7).getValues();
    for (var r = 0; r < mv.length; r++) {
      var nm2 = clean_(mv[r][2]);
      if (!nm2 || nm2.indexOf('（範例') === 0) continue;
      var sh = { fam: clean_(mv[r][0]) || ('M' + (r + 2)), identity: clean_(mv[r][5]), go: '', back: '', diet: '', mobility: '', note: clean_(mv[r][6]) };
      var p = makePerson_(sh, clean_(mv[r][1]) || '手動', nm2, mv[r][3], mv[r][4], eventDate);
      p.manual = true;
      people.push(p);
    }
  }
  return people;
}

/** 家庭對照分頁：A 姓名、B 家庭編號（同編號視為同一家）、C 指定桌次（可空白）。
 *  家庭中只要有一人填了桌次，整個家庭都坐那一桌。 */
function applyFamilyOverrides_(ss, people) {
  var sh = ss.getSheetByName(SHEET_FAMILY);
  if (!sh) {
    sh = ss.insertSheet(SHEET_FAMILY);
    sh.getRange(1, 1, 1, 4).setValues([['姓名', '家庭編號（自訂，同編號視為同一家）', '指定桌次（可空白）', '說明']]).setFontWeight('bold').setBackground('#ece8dc');
    sh.getRange(2, 1, 1, 4).setValues([['（範例）王小明', 'A1', 3, '分開報名的家人填同一個編號；要固定坐哪一桌就填桌次；沒填的由程式自動安排']]);
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, 3);
    return;
  }
  // 舊版只有三欄（第 3 欄是「說明」）：插入「指定桌次」欄
  if (clean_(sh.getRange(1, 3).getValue()) === '說明') {
    sh.insertColumnBefore(3);
    sh.getRange(1, 3).setValue('指定桌次（可空白）').setFontWeight('bold').setBackground('#ece8dc');
  }
  if (sh.getLastRow() < 2) return;
  var fam = {}, tab = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
    var n = clean_(r[0]), f = clean_(r[1]), t = Number(r[2]);
    if (!n || n.indexOf('（範例') === 0) return;
    if (f) fam[n] = 'C-' + f;
    if (t > 0) tab[n] = t;
  });
  people.forEach(function (p) {
    if (fam[p.name]) p.fam = fam[p.name];
    if (tab[p.name]) p.fixTable = tab[p.name];
  });
}

function clean_(v) {
  return v === null || v === undefined ? '' : String(v).replace(/^\s+|\s+$/g, '');
}

function makePerson_(shared, role, name, id, birth, eventDate) {
  var b = parseDate_(birth);
  var age = b ? ageOn_(b, eventDate) : '';
  return {
    fam: shared.fam, role: role, name: name,
    id: clean_(id).toUpperCase(), birth: b, age: age, tier: tier_(age),
    identity: shared.identity, go: shared.go, back: shared.back,
    diet: shared.diet, mobility: shared.mobility, note: shared.note, phone: shared.phone || '',
    check: '', table: ''
  };
}

function parseDate_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  var s = clean_(v);
  if (!s) return null;
  var m = s.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function ageOn_(birth, ref) {
  var age = ref.getFullYear() - birth.getFullYear();
  var md = (ref.getMonth() - birth.getMonth()) || (ref.getDate() - birth.getDate());
  if (md < 0) age--;
  return age;
}

function tier_(age) {
  if (age === '' || age < 0 || age > MAX_AGE) return '待確認';
  if (age < FREE_UNDER_AGE) return '未滿6歲';
  if (age < 12) return '6–11歲';
  if (age < 65) return '12–64歲';
  return '65歲以上';
}

// ---------- 檢查與排桌 ----------

/** 台灣身分證檢查碼（第二碼為 1 或 2 的本國人）。居留證、護照不檢查。 */
function validTwId_(id) {
  if (!/^[A-Z][12][0-9]{8}$/.test(id)) return true;
  var map = { A: 10, B: 11, C: 12, D: 13, E: 14, F: 15, G: 16, H: 17, I: 34, J: 18, K: 19, L: 20, M: 21, N: 22, O: 35, P: 23, Q: 24, R: 25, S: 26, T: 27, U: 28, V: 29, W: 32, X: 30, Y: 31, Z: 33 };
  var n = map[id.charAt(0)];
  var sum = Math.floor(n / 10) + (n % 10) * 9;
  var w = [8, 7, 6, 5, 4, 3, 2, 1, 1];
  for (var i = 0; i < 9; i++) sum += Number(id.charAt(i + 1)) * w[i];
  return sum % 10 === 0;
}

function checkPeople_(people) {
  var seen = {};
  people.forEach(function (p) {
    if (p.id) seen[p.id] = (seen[p.id] || 0) + 1;
  });
  people.forEach(function (p) {
    var issues = [];
    if (!p.id) issues.push('缺身分證');
    else if (!ID_PATTERN.test(p.id) && !p.manual) issues.push('身分證格式');
    else if (seen[p.id] > 1) issues.push('身分證重複');
    if (!p.birth) issues.push('缺生日');
    else if (p.age === '' || p.age < 0) issues.push('生日在活動日之後，請確認年份');
    else if (p.age > MAX_AGE) issues.push('年齡超過 ' + MAX_AGE + ' 歲，請確認年份');
    if (p.id && !p.manual && !validTwId_(p.id)) issues.push('身分證檢查碼不符，請確認是否打錯');
    p.check = issues.length ? issues.join('、') : 'OK';
  });
}

/** 同一家庭盡量同桌：家庭由大到小，放進「剩餘座位剛好夠」的桌；放不下才開新桌。 */
function assignTables_(people, size) {
  var fams = {}, order = [];
  people.forEach(function (p) {
    if (!fams[p.fam]) { fams[p.fam] = []; order.push(p.fam); }
    fams[p.fam].push(p);
  });
  order.sort(function (a, b) { return fams[b].length - fams[a].length; });
  var tables = []; // {left: n}
  // 先處理「指定桌次」：家庭中任一人有指定，整個家庭坐那一桌（可超過桌位，由桌次分頁標示）
  var rest = [];
  order.forEach(function (f) {
    var fixed = 0;
    fams[f].forEach(function (p) { if (!fixed && p.fixTable) fixed = p.fixTable; });
    if (!fixed) { rest.push(f); return; }
    while (tables.length < fixed) tables.push({ left: size });
    tables[fixed - 1].left -= fams[f].length;
    fams[f].forEach(function (p) { p.table = fixed; });
  });
  order = rest;
  order.forEach(function (f) {
    var members = fams[f];
    var best = -1;
    for (var t = 0; t < tables.length; t++) {
      if (tables[t].left >= members.length && (best < 0 || tables[t].left < tables[best].left)) best = t;
    }
    if (best >= 0) {
      tables[best].left -= members.length;
      members.forEach(function (p) { p.table = best + 1; });
    } else if (members.length <= size) {
      tables.push({ left: size - members.length });
      members.forEach(function (p) { p.table = tables.length; });
    } else {
      // 家庭超過一桌：依序拆開，並在桌次備註
      members.forEach(function (p) {
        var t = -1;
        for (var x = 0; x < tables.length; x++) if (tables[x].left > 0) { t = x; break; }
        if (t < 0) { tables.push({ left: size }); t = tables.length - 1; }
        tables[t].left--;
        p.table = t + 1;
      });
    }
  });
}

// ---------- 寫出分頁 ----------

function resetSheet_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (sh) { sh.clear(); sh.clearFormats(); } else { sh = ss.insertSheet(name); }
  return sh;
}

function writeAll_(ss, people) {
  var sh = resetSheet_(ss, SHEET_ALL);
  var header = ['家庭編號', '角色', '姓名', '身分證字號', '出生日期', '年齡', '年齡層', '身分', '怎麼去', '怎麼回', '飲食需求', '行動需求', '備註', '檢查', '桌次'];
  var rows = people.map(function (p) {
    return [p.fam, p.role, p.name, p.id, p.birth || '', p.age, p.tier, p.identity, p.go, p.back, p.diet, p.mobility, p.note, p.check, p.table];
  });
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#ece8dc');
  if (rows.length) {
    sh.getRange(2, 1, rows.length, header.length).setValues(rows);
    sh.getRange(2, 4, rows.length, 1).setNumberFormat('@');
    sh.getRange(2, 5, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  }
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, header.length);
  if (rows.length) {
    var rule = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($N2<>"OK",$N2<>"")').setBackground('#f8d7da')
      .setRanges([sh.getRange(2, 1, rows.length, header.length)]).build();
    sh.setConditionalFormatRules([rule]);
  }
}

/** 分頁順序：表單回覆、統計、收費、支出、保險、門票、桌次、全部人員，最後是兩個手動填寫的分頁。 */
function orderSheets_(ss, src) {
  var order = [src.getName(), SHEET_STATS, SHEET_PAY, SHEET_COST, SHEET_INS, SHEET_TICKET, SHEET_TRAIN, SHEET_TABLES, SHEET_CONTACT, SHEET_ALL, SHEET_FAMILY, SHEET_MANUAL];
  var pos = 1, active = ss.getActiveSheet();
  order.forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) return;
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(pos++);
  });
  if (active) ss.setActiveSheet(active);
}

/** 讀取舊分頁的「確認」勾選：回傳 {key: true}。key 取自 keyCol（1 起算），勾選在 chkCol。 */
function readChecks_(ss, name, keyCol, chkCol) {
  var out = {}, sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return out;
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(keyCol, chkCol)).getValues();
  v.forEach(function (r) { if (r[chkCol - 1] === true) out[clean_(r[keyCol - 1])] = true; });
  return out;
}

function writeInsurance_(ss, people) {
  var keep = readChecks_(ss, SHEET_INS, 2, 4); // 以身分證字號為鍵
  var sh = resetSheet_(ss, SHEET_INS);
  sh.getRange(1, 1, 1, 4).setValues([['姓名', '身分證字號', '出生日期', '已確認投保']]).setFontWeight('bold').setBackground('#ece8dc');
  var rows = people.filter(function (p) { return p.name; }).map(function (p) {
    return [p.name, p.id, p.birth || '', keep[p.id] === true];
  });
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 4).setValues(rows);
    sh.getRange(2, 2, rows.length, 1).setNumberFormat('@');
    sh.getRange(2, 3, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(2, 4, rows.length, 1).insertCheckboxes();
  }
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 160); sh.setColumnWidth(3, 120); sh.setColumnWidth(4, 110);
}

function writeTickets_(ss, people) {
  var keep = {};
  var sh0 = ss.getSheetByName(SHEET_TICKET);
  if (sh0 && sh0.getLastRow() >= 6) {
    sh0.getRange(6, 1, sh0.getLastRow() - 5, 5).getValues().forEach(function (r) { if (r[3] === true || r[4] === true) keep[clean_(r[0])] = true; });
  }
  var sh = resetSheet_(ss, SHEET_TICKET);
  var A = "'" + SHEET_ALL + "'!";
  sh.getRange(1, 1, 1, 4).setValues([['未滿 6 歲（免票）', '65 歲以上（免票）', '需買票（其他）', '總人數']]).setFontWeight('bold').setBackground('#ece8dc');
  sh.getRange('A2').setFormula('=COUNTIF(' + A + 'G2:G,"未滿6歲")');
  sh.getRange('B2').setFormula('=COUNTIF(' + A + 'G2:G,"65歲以上")');
  sh.getRange('D2').setFormula('=COUNTA(' + A + 'C2:C)');
  sh.getRange('C2').setFormula('=D2-A2-B2');
  sh.getRange(2, 1, 1, 4).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(3, 1, 1, 5).merge().setValue('入場提醒：未滿 6 歲免票，請帶健保卡；65 歲以上免票（陽明海洋文化藝術館），入場時需出示身分證件。').setFontColor('#c0392b').setFontWeight('bold').setWrap(true);
  sh.getRange(5, 1, 1, 5).setValues([['姓名', '年齡', '年齡層', '票別／入場須帶', '已確認（購票／證件）']]).setFontWeight('bold').setBackground('#ece8dc');
  function kind(p) {
    if (p.tier === '未滿6歲') return 0;
    if (p.tier === '65歲以上') return 1;
    return 2;
  }
  var label = ['免票（帶健保卡）', '免票（帶身分證件）', '需購票'];
  var sorted = people.filter(function (p) { return p.name; }).sort(function (a, b) { return kind(b) - kind(a); });
  var rows = sorted.map(function (p) { return [p.name, p.age, p.tier, label[kind(p)], keep[p.name] === true]; });
  if (rows.length) {
    sh.getRange(6, 1, rows.length, 5).setValues(rows);
    sh.getRange(6, 5, rows.length, 1).insertCheckboxes();
    sorted.forEach(function (p, i) { if (kind(p) < 2) sh.getRange(6 + i, 1, 1, 4).setBackground('#e8f0fe'); });
  }
  sh.setFrozenRows(5);
  sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 120); sh.setColumnWidth(3, 130); sh.setColumnWidth(4, 170); sh.setColumnWidth(5, 170);
}

/** 收費確認：以家庭為單位（可用「家庭對照」合併）。未滿 6 歲、傳教士免繳。已收欄位以付款代表人姓名為鍵，重算時保留。 */
function writePayments_(ss, people, fee) {
  var HR = 4, FIRST = HR + 1; // 第 4 列標題，第 5 列起資料
  // 欄位：A 家庭編號 B 付款代表人 C 成員 D 需繳人數 E 免繳人數 F 應收金額 G 已收金額(自填) H 收款日(自填) I 備註(自填)
  var keep = {};
  var old = ss.getSheetByName(SHEET_PAY);
  if (old && old.getLastRow() >= FIRST) {
    old.getRange(FIRST, 1, old.getLastRow() - FIRST + 1, 9).getValues().forEach(function (r) {
      var k = clean_(r[1]);
      if (k && (r[6] !== '' || r[7] !== '' || r[8] !== '')) keep[k] = { paid: r[6], date: r[7], note: r[8] };
    });
  }
  var fams = {}, order = [];
  people.forEach(function (p) {
    if (!fams[p.fam]) { fams[p.fam] = []; order.push(p.fam); }
    fams[p.fam].push(p);
  });
  var rows = order.map(function (f) {
    var m = fams[f];
    var payer = m[0].name;
    for (var i = 0; i < m.length; i++) if (m[i].role === '代表人') { payer = m[i].name; break; }
    var need = 0, free = 0;
    m.forEach(function (p) {
      if (p.tier === '未滿6歲' || p.role === '傳教士' || p.identity === '傳教士') free++; else need++;
    });
    var names = m.map(function (p) { return p.name; }).join('、');
    var k = keep[payer] || { paid: '', date: '', note: '' };
    return [f, payer, names, need, free, '', k.paid, k.date, k.note];
  });
  var sh = resetSheet_(ss, SHEET_PAY);
  var n = rows.length, last = FIRST + n - 1;
  sh.getRange(1, 1, 1, 4).setValues([['應收合計', '已收合計', '尚未收', '已收齊家庭數']]).setFontWeight('bold').setBackground('#ece8dc');
  var header = ['家庭編號', '付款代表人', '成員', '需繳人數', '免繳人數', '應收金額', '已收金額（自填）', '收款日（自填）', '備註（自填）'];
  sh.getRange(HR, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#ece8dc');
  if (n) {
    sh.getRange('A2').setFormula('=SUM(F' + FIRST + ':F' + last + ')');
    sh.getRange('B2').setFormula('=SUM(G' + FIRST + ':G' + last + ')');
    sh.getRange('C2').setFormula('=A2-B2');
    sh.getRange('D2').setFormula('=SUMPRODUCT((F' + FIRST + ':F' + last + '>0)*(G' + FIRST + ':G' + last + '<>"")*(G' + FIRST + ':G' + last + '>=F' + FIRST + ':F' + last + '))');
    sh.getRange(FIRST, 1, n, 9).setValues(rows);
    for (var i = 0; i < n; i++) {
      var r = FIRST + i;
      sh.getRange(r, 6).setFormula('=D' + r + '*\'' + SHEET_STATS + '\'!$B$3');
    }
    sh.getRange(FIRST, 7, n, 3).setBackground('#fff8dc');
    sh.getRange(FIRST, 8, n, 1).setNumberFormat('yyyy-mm-dd');
    var five = sh.getRange(FIRST, 1, n, 6), R = String(FIRST);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F' + R + '>0,$G' + R + '<>"",$G' + R + '>=$F' + R + ')').setBackground('#d9ead3').setRanges([five]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F' + R + '>0,$G' + R + '<>"",$G' + R + '<$F' + R + ')').setBackground('#fce5cd').setRanges([five]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F' + R + '>0,$G' + R + '="")').setBackground('#f4cccc').setRanges([five]).build()
    ]);
  }
  sh.setFrozenRows(HR);
  sh.autoResizeColumns(1, 9);
  sh.setColumnWidth(3, 260);
}

/** 支出預估：單價（黃底）可自行修改，重算時保留。數量全部連動「全部人員」。 */
function writeCosts_(ss) {
  var DEF = [3000, 300, 100, 60, 0]; // 每桌菜費、每桌加點(白飯/主食/飲料)、門票單價、保險每人、其他
  var old = ss.getSheetByName(SHEET_COST), price = DEF.slice();
  if (old && old.getLastRow() >= 6) {
    var ov = old.getRange(2, 2, 5, 1).getValues();
    for (var i = 0; i < 5; i++) if (ov[i][0] !== '' && !isNaN(Number(ov[i][0]))) price[i] = Number(ov[i][0]);
  }
  var A = "'" + SHEET_ALL + "'!";
  var sh = resetSheet_(ss, SHEET_COST);
  sh.getRange(1, 1, 1, 5).setValues([['項目', '單價（自填）', '數量', '小計', '說明']]).setFontWeight('bold').setBackground('#ece8dc');
  sh.getRange(2, 1, 5, 5).setValues([
    ['午餐：菜費（每桌）', price[0], '', '', '桌數＝全部人員的最大桌次；8 人份約 2,500、10 人份約 3,000，請依餐廳報價改單價'],
    ['午餐：加點（每桌）', price[1], '', '', '白飯、主食、飲料等，先抓估計值'],
    ['陽明館門票（每人）', price[2], '', '', '未滿 6 歲、65 歲以上免票；團體票價以承辦人員確認為準'],
    ['活動保險（每人）', price[3], '', '', '全部人員都保；單價為估計值，請依保險公司報價改'],
    ['其他（雜支，總額）', price[4], '', '', '交通補助、小禮物等']
  ]);
  sh.getRange('C2').setFormula('=MAX(' + A + 'O2:O)');
  sh.getRange('C3').setFormula('=C2');
  sh.getRange('C4').setFormula('=COUNTA(' + A + 'C2:C)-COUNTIF(' + A + 'G2:G,"未滿6歲")-COUNTIF(' + A + 'G2:G,"65歲以上")');
  sh.getRange('C5').setFormula('=COUNTA(' + A + 'C2:C)');
  sh.getRange('C6').setValue(1);
  for (var r = 2; r <= 6; r++) sh.getRange(r, 4).setFormula('=B' + r + '*C' + r);
  sh.getRange('A7:E7').setValues([['總支出', '', '', '', '']]).setFontWeight('bold');
  sh.getRange('D7').setFormula('=SUM(D2:D6)');
  sh.getRange('A9:E9').setValues([['收入：報名費（應收）', '', '', '', '來自「收費確認」；未滿 6 歲、傳教士免繳']]);
  sh.getRange('D9').setFormula("='" + SHEET_PAY + "'!A2");
  sh.getRange('A10:E10').setValues([['收入：報名費（已收）', '', '', '', '']]);
  sh.getRange('D10').setFormula("='" + SHEET_PAY + "'!B2");
  sh.getRange('A12:E12').setValues([['教會需補貼（總支出 − 應收報名費）', '', '', '', '收齊後的預估補貼金額']]).setFontWeight('bold').setBackground('#fff2cc');
  sh.getRange('D12').setFormula('=D7-D9').setFontWeight('bold').setBackground('#fff2cc');
  sh.getRange('A13:E13').setValues([['目前實際缺口（總支出 − 已收）', '', '', '', '']]);
  sh.getRange('D13').setFormula('=D7-D10');
  sh.getRange('B2:B6').setBackground('#fff8dc');
  sh.getRange('B2:D13').setNumberFormat('#,##0');
  sh.setColumnWidth(1, 260); sh.setColumnWidth(5, 420);
  sh.setFrozenRows(1);
}

/** 臺鐵票種：未滿 6 歲免票（出示身分證件）、6–11 歲孩童票（半價）、65 歲以上敬老票、其餘全票。 */
function trainFare_(p) {
  if (p.tier === '未滿6歲') return '免票';
  if (p.tier === '6–11歲') return '孩童票';
  if (p.tier === '65歲以上') return '敬老票';
  if (p.tier === '12–64歲') return '全票';
  return '待確認';
}

function writeTrain_(ss, people) {
  var keep = {};
  var old = ss.getSheetByName(SHEET_TRAIN);
  var price = '', seniorRate = 0.5, childRate = 0.5;
  if (old && old.getLastRow() >= 4) {
    var pv = old.getRange(2, 1, 3, 2).getValues();
    price = pv[0][1]; childRate = pv[1][1] === '' ? 0.5 : pv[1][1]; seniorRate = pv[2][1] === '' ? 0.5 : pv[2][1];
  }
  if (old && old.getLastRow() >= 15) {
    old.getRange(15, 1, old.getLastRow() - 14, 6).getValues().forEach(function (r) { if (r[5] === true) keep[clean_(r[0])] = true; });
  }
  var sh = resetSheet_(ss, SHEET_TRAIN);
  var types = ['全票', '孩童票', '敬老票', '免票', '待確認'];
  var go = people.filter(function (p) { return p.name && p.go.indexOf('搭火車') === 0; });
  var back = people.filter(function (p) { return p.name && p.back.indexOf('火車') >= 0; });
  function cnt(list, t) { return list.filter(function (p) { return trainFare_(p) === t; }).length; }
  sh.getRange(1, 1, 4, 3).setValues([
    ['設定（黃底可改）', '', '說明'],
    ['全票單程票價（元）', price, '請填松山→基隆實際票價（依車種）'],
    ['孩童票折數', childRate, '孩童（未滿 12 歲）半價，依臺鐵規定'],
    ['敬老票折數', seniorRate, '請以購票時為準，我未能在官方頁面確認']
  ]);
  sh.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#ece8dc');
  sh.getRange(2, 2, 3, 1).setBackground('#fff3b0');
  sh.getRange(6, 1, 1, 6).setValues([['票種', '去程人數', '回程人數', '去程小計（元）', '回程小計（元）', '說明']]).setFontWeight('bold').setBackground('#ece8dc');
  var note = {
    '全票': '12–64 歲。大專生優惠只適用 50 公里以上，松山到基隆用不到',
    '孩童票': '6–11 歲，半價',
    '敬老票': '65 歲以上，入站請帶身分證件',
    '免票': '未滿 6 歲，出示身分證件；每位持票旅客最多帶 2 位免票兒童，超過要買孩童票',
    '待確認': '生日有問題，請先更正'
  };
  var rate = { '全票': '1', '孩童票': '$B$3', '敬老票': '$B$4', '免票': '0', '待確認': '1' };
  types.forEach(function (t, i) {
    var r = 7 + i;
    sh.getRange(r, 1, 1, 6).setValues([[t, cnt(go, t), cnt(back, t), '', '', note[t]]]);
    sh.getRange(r, 4).setFormula('=IF($B$2="","",B' + r + '*$B$2*' + rate[t] + ')');
    sh.getRange(r, 5).setFormula('=IF($B$2="","",C' + r + '*$B$2*' + rate[t] + ')');
  });
  sh.getRange(12, 1, 1, 5).setValues([['合計', '', '', '', '']]).setFontWeight('bold');
  sh.getRange('B12').setFormula('=SUM(B7:B11)');
  sh.getRange('C12').setFormula('=SUM(C7:C11)');
  sh.getRange('D12').setFormula('=IF($B$2="","",SUM(D7:D11))');
  sh.getRange('E12').setFormula('=IF($B$2="","",SUM(E7:E11))');
  sh.getRange(14, 1, 1, 6).setValues([['姓名', '年齡層', '去程', '回程', '建議票種', '已購票確認']]).setFontWeight('bold').setBackground('#ece8dc');
  var list = people.filter(function (p) { return p.name && (p.go.indexOf('搭火車') === 0 || p.back.indexOf('火車') >= 0); });
  var rows = list.map(function (p) {
    return [p.name, p.tier, p.go.indexOf('搭火車') === 0 ? '搭火車' : '', p.back.indexOf('火車') >= 0 ? '搭火車' : '', trainFare_(p), keep[p.name] === true];
  });
  if (rows.length) {
    sh.getRange(15, 1, rows.length, 6).setValues(rows);
    sh.getRange(15, 6, rows.length, 1).insertCheckboxes();
  }
  sh.getRange(13, 1, 1, 6).merge().setValue('開車或自行前往的人不在此名單。回程只算選「團體一起回」的人，自行回家的請自行購票。').setFontColor('#777777');
  sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 110); sh.setColumnWidth(3, 110); sh.setColumnWidth(4, 130); sh.setColumnWidth(5, 130); sh.setColumnWidth(6, 420);
}

function fixPhone_(v) {
  var t = clean_(v);
  return /^9[0-9]{8}$/.test(t) ? '0' + t : t;
}

/** 聯絡名單：每個家庭一列，緊急聯絡與點名用。 */
function writeContacts_(ss, people) {
  var fams = {}, order = [];
  people.forEach(function (p) {
    if (!fams[p.fam]) { fams[p.fam] = []; order.push(p.fam); }
    fams[p.fam].push(p);
  });
  var sh = resetSheet_(ss, SHEET_CONTACT);
  var header = ['聯絡人', '電話', '同行人數', '成員', '去程', '回程', '桌次'];
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#ece8dc');
  var rows = order.map(function (f) {
    var m = fams[f], rep = m[0];
    for (var i = 0; i < m.length; i++) if (m[i].role === '代表人') { rep = m[i]; break; }
    var phones = [];
    m.forEach(function (p) { var ph = fixPhone_(p.phone); if (ph && phones.indexOf(ph) < 0) phones.push(ph); });
    var tbl = [];
    m.forEach(function (p) { if (tbl.indexOf(p.table) < 0) tbl.push(p.table); });
    return [rep.name, phones.join('、'), m.length, m.map(function (p) { return p.name; }).join('、'), rep.go, rep.back, tbl.join('、')];
  });
  if (rows.length) {
    sh.getRange(2, 2, rows.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  }
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, header.length);
  sh.setColumnWidth(4, 260);
}

function tallyDiet_(list) {
  var c = {}, order = [];
  list.forEach(function (p) {
    String(p.diet || '').split(/[、,，;；\/\n]+/).forEach(function (t) {
      t = clean_(t);
      if (!t || t === '無' || t === '沒有' || t === '無特殊需求') return;
      if (!c[t]) { c[t] = 0; order.push(t); }
      c[t]++;
    });
  });
  return order.map(function (t) { return t + ' ×' + c[t]; }).join('、');
}

/** 桌次：每桌一個區塊，標題列顯示人數、飲食統計、行動需求；整份可直接給餐廳與帶隊人員看。 */
function writeTables_(ss, people, size) {
  var sh = resetSheet_(ss, SHEET_TABLES);
  var tables = {};
  people.forEach(function (p) { (tables[p.table] = tables[p.table] || []).push(p); });
  var keys = Object.keys(tables).map(Number).sort(function (a, b) { return a - b; });
  var cols = 7, r = 1;
  // 全體飲食統計（點餐用）
  var allDiet = tallyDiet_(people) || '無';
  sh.getRange(r, 1, 1, cols).merge().setValue('全體飲食需求（點餐用）：' + allDiet).setFontWeight('bold').setBackground('#fff2cc').setWrap(true);
  r += 2;
  keys.forEach(function (k) {
    var m = tables[k].slice().sort(function (a, b) { return a.fam < b.fam ? -1 : a.fam > b.fam ? 1 : 0; });
    var mob = m.filter(function (p) { return p.mobility; }).length;
    var kids = m.filter(function (p) { return p.tier === '未滿6歲' || p.tier === '6–11歲'; }).length;
    var elders = m.filter(function (p) { return p.tier === '65歲以上'; }).length;
    var diet = tallyDiet_(m);
    var title = '第 ' + k + ' 桌　' + m.length + ' 人（小孩 ' + kids + '、65 歲以上 ' + elders + '）　飲食：' + (diet || '無') + '　行動需求：' + (mob ? mob + ' 位' : '無') + (m.length > size ? '　⚠ 超過每桌 ' + size + ' 人' : '');
    sh.getRange(r, 1, 1, cols).merge().setValue(title).setFontWeight('bold').setFontColor('#ffffff').setBackground('#5b3f8c').setWrap(true);
    r++;
    sh.getRange(r, 1, 1, cols).setValues([['姓名', '飲食需求', '備註', '行動需求', '家庭', '年齡', '年齡層']]).setFontWeight('bold').setBackground('#ece8dc');
    r++;
    var rows = m.map(function (p) { return [p.name, p.diet, p.role === '代表人' ? p.note : '', p.mobility, p.fam, p.age, p.tier]; });
    sh.getRange(r, 1, rows.length, cols).setValues(rows);
    m.forEach(function (p, i) {
      if (p.diet || p.mobility || (p.role === '代表人' && p.note)) sh.getRange(r + i, 1, 1, cols).setBackground('#fce5cd');
    });
    r += rows.length + 1;
  });
  sh.setColumnWidth(1, 110); sh.setColumnWidth(2, 140); sh.setColumnWidth(3, 240); sh.setColumnWidth(4, 300);
  sh.setColumnWidth(5, 80); sh.setColumnWidth(6, 60); sh.setColumnWidth(7, 100);
  sh.getRange(1, 3, r, 2).setWrap(true);
}

function writeStats_(ss, eventDate, tableSize, fee, people) {
  var sh = resetSheet_(ss, SHEET_STATS);
  var A = "'" + SHEET_ALL + "'!";
  // 第 1–3 列固定為設定（B1 活動日、B2 每桌人數、B3 報名費），其他程式會讀取，不要搬動。
  // 以 {key} 代表該列的列號，下面公式可互相引用。
  var spec = [
    ['S', '活動日期（算年齡用）', eventDate, '黃底可改，改完按「基隆行」更新'],
    ['S', '每桌人數', tableSize, ''],
    ['S', '報名費（元／人）', fee, ''],
    ['H', '一、人數'],
    ['B', '總人數', '=COUNTA(' + A + 'C2:C)', '含傳教士、手動新增', 'total'],
    ['R', '未滿 6 歲', '=COUNTIF(' + A + 'G2:G,"未滿6歲")', '免票、免報名費；入場帶健保卡', 'u6'],
    ['R', '6–11 歲', '=COUNTIF(' + A + 'G2:G,"6–11歲")', ''],
    ['R', '12–64 歲', '=COUNTIF(' + A + 'G2:G,"12–64歲")', ''],
    ['R', '65 歲以上', '=COUNTIF(' + A + 'G2:G,"65歲以上")', '陽明館免票，入場出示身分證件', 'o65'],
    ['R', '年齡待確認', '=COUNTIF(' + A + 'G2:G,"待確認")', '缺生日或格式錯誤'],
    ['H', '二、門票、保險、報名費'],
    ['R', '需買門票人數', '={total}-{u6}-{o65}', '總人數扣掉未滿 6 歲與 65 歲以上（兩者免票）', 'ticket'],
    ['R', '保險人數', '={total}', '全部都要投保'],
    ['R', '傳教士人數', '=COUNTIF(' + A + 'B2:B,"傳教士")', '角色欄為「傳教士」，免報名費', 'mis'],
    ['R', '需繳報名費人數', '={total}-{u6}-{mis}', '扣掉未滿 6 歲與傳教士', 'payers'],
    ['B', '報名費應收（元）', '={payers}*B3', '詳見「收費確認」'],
    ['H', '三、身分與交通'],
    ['R', '教會成員', '=COUNTIF(' + A + 'H2:H,"教會成員")', ''],
    ['R', '非成員', '=COUNTIF(' + A + 'H2:H,"非成員*")', ''],
    ['R', '搭火車團體', '=COUNTIF(' + A + 'I2:I,"搭火車*")', '依「怎麼去基隆」'],
    ['R', '開車', '=COUNTIF(' + A + 'I2:I,"開車")', ''],
    ['R', '自行前往', '=COUNTIF(' + A + 'I2:I,"自行前往*")', ''],
    ['H', '四、桌次與家庭'],
    ['R', '桌數', '=MAX(' + A + 'O2:O)', '家庭同桌排法，詳見「桌次」'],
    ['R', '家庭數', '=SUMPRODUCT((' + A + 'A2:A<>"")/COUNTIF(' + A + 'A2:A,' + A + 'A2:A&""))', '可用「家庭對照」合併'],
    ['H', '五、資料檢查'],
    ['B', '資料有問題的人數', '=COUNTIFS(' + A + 'C2:C,"<>",' + A + 'N2:N,"<>OK")', '0 代表全部正常；不為 0 請看「全部人員」紅色列', 'bad']
  ];
  var keys = {};
  spec.forEach(function (r, i) { if (r[4]) keys[r[4]] = i + 1; });
  var vals = spec.map(function (r) {
    if (r[0] === 'H') return [r[1], '', ''];
    var v = r[2];
    if (typeof v === 'string' && v.charAt(0) === '=') v = v.replace(/\{(\w+)\}/g, function (m, k) { return 'B' + keys[k]; });
    return [r[1], v, r[3]];
  });
  sh.getRange(1, 1, vals.length, 3).setValues(vals);
  spec.forEach(function (r, i) {
    var row = i + 1, rg = sh.getRange(row, 1, 1, 3);
    if (r[0] === 'H') rg.setBackground('#5b3f8c').setFontColor('#ffffff').setFontWeight('bold');
    if (r[0] === 'B') sh.getRange(row, 1, 1, 2).setFontWeight('bold');
    if (r[0] === 'R') sh.getRange(row, 1).setHorizontalAlignment('right');
    if (r[0] !== 'H') sh.getRange(row, 3).setFontColor('#777777');
  });
  sh.getRange('B1').setNumberFormat('yyyy-mm-dd');
  sh.getRange(1, 1, 3, 2).setBackground('#fff3b0');
  sh.getRange(1, 2, vals.length, 1).setHorizontalAlignment('right');
  sh.getRange(keys.bad, 2).setFontColor('#cc0000');
  sh.getRange('E1').setValue('立即更新').setFontWeight('bold').setBackground('#fff3b0');
  sh.getRange('E2').insertCheckboxes().setBackground('#fff3b0').setHorizontalAlignment('center');
  sh.getRange('E3').setValue('勾選後約 10 秒重算，完成會自動取消勾選').setFontColor('#777777').setWrap(true);
  sh.setColumnWidth(1, 210); sh.setColumnWidth(2, 110); sh.setColumnWidth(3, 330); sh.setColumnWidth(4, 30); sh.setColumnWidth(5, 150);
}
