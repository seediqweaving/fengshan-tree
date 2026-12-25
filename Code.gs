// 豐山村磐石鼓天賦樹：資料存在這份試算表的「data」分頁
// 管理密碼：專案設定 → 指令碼屬性，新增 ADMIN_KEY

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('豐山村 磐石鼓天賦樹')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('data') || ss.insertSheet('data');
}

function readAll_() {
  var sh = sheet_(), out = {};
  if (sh.getLastRow() === 0) return out;
  sh.getRange(1, 1, sh.getLastRow(), 2).getValues().forEach(function (r, i) {
    if (r[0]) out[r[0]] = { row: i + 1, v: JSON.parse(r[1]) };
  });
  return out;
}

function isAdmin_(key) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  return !!real && key === real;
}

function login(key) {
  if (isAdmin_(key)) return true;
  Utilities.sleep(1500);
  return false;
}

// 居民只拿得到：公開內容、自己的選擇；開啟統計時，其他人的選擇以匿名呈現
function list(uid, key) {
  var all = readAll_(), admin = isAdmin_(key);
  var cfg = all['config/main'] ? all['config/main'].v : {};
  var out = { picks: {}, nodes: {}, notes: {}, config: {}, opinions: {} }, n = 0;
  Object.keys(all).forEach(function (path) {
    var col = path.split('/')[0], id = path.slice(col.length + 1), v = all[path].v;
    if (!out[col]) return;
    if (!admin) {
      if (col === 'opinions') return;
      if (col === 'picks' && id !== uid) {
        if (!cfg.showStats) return;
        id = 'anon' + (++n);
      }
      if (col === 'nodes' && v.by !== uid) v.by = '';
    }
    out[col][id] = v;
  });
  return out;
}

// op: 'set' 或 'delete'
function write(op, path, value, uid, key) {
  var m = /^(picks|nodes|notes|config|opinions)\/([A-Za-z0-9_.\-]{1,60})$/.exec(path);
  if (!m || (value && JSON.stringify(value).length > 5000)) throw new Error('格式錯誤');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var all = readAll_(), old = all[path], col = m[1], id = m[2];
    if (!isAdmin_(key)) {
      var cfg = all['config/main'] ? all['config/main'].v : {};
      var open = cfg.open !== false;
      var ok = false;
      if (col === 'picks') ok = open && op === 'set' && id === uid;
      if (col === 'opinions') ok = open && op === 'set' && !old;
      if (col === 'nodes') ok = open && (op === 'set'
        ? !old && cfg.allowAdd !== false && value.by === uid
        : !!old && old.v.by === uid);
      if (!ok) throw new Error('沒有權限');
    }
    var sh = sheet_();
    if (op === 'delete') {
      if (old) sh.deleteRow(old.row);
    } else {
      var row = old ? old.row : sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 3).setValues([[path, JSON.stringify(value), new Date()]]);
    }
    return true;
  } finally {
    lock.releaseLock();
  }
}
