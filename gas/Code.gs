/**
 * 注文くん（注文書作成・印刷ツール）GAS API
 * 構成: GitHub Pages(画面) + GAS(API) + スプレッドシート(マスタ・履歴)
 * デプロイ: 実行ユーザー=自分 / アクセス=全員
 *
 * GET  ?action=masters&token=...
 * GET  ?action=history&token=...&from=&to=&supplierId=&item=&code=
 * GET  ?action=order&token=...&id=...
 * GET  ?action=products&token=...        … 商品マスタ（品名自動入力用）
 * POST payload={"action":"auth","passcode":"..."}
 * POST payload={"action":"save","token":"...","order":{...}}
 */

// スプレッドシートにバインドしない場合はIDを設定する
const SS_ID = '';

const SH = {
  settings: '設定',
  suppliers: '仕入先マスタ',
  staff: '発注担当マスタ',
  dests: '納品先マスタ',
  headers: '注文ヘッダ',
  lines: '注文明細',
  products: '商品マスタ',
};

const COLS = {
  settings: ['項目', '値'],
  suppliers: ['仕入先ID', '表示名', '会社名', '宛先担当者1', '宛先担当者2', '宛先担当者3', '有効', '並び順'],
  staff: ['担当ID', '部署', '氏名', 'TEL', 'FAX', '有効', '並び順'],
  dests: ['納品先ID', '表示名', '郵便番号', '住所', '会社名', '部署', '担当者', 'TEL', 'FAX', '有効', '並び順'],
  headers: ['内部ID', '発行日', '仕入先ID', '仕入先名', '宛先担当者', '発注担当ID', '発注担当', '特記事項', 'コピー元ID', '保存日時', '印刷スナップショット'],
  lines: ['内部ID', '行No', '商品コード', '品名', '数量', '備考', '納品希望日', '時間帯', '納品先ID', '納品先記号'],
  products: ['商品コード', '商品名', '単位', '生産区分'],
};

const MAX_LINES = 5;
const TOKEN_DAYS = 30;
const TZ = 'Asia/Tokyo';

/* ===================== 初期設定（手動で1回実行） ===================== */

function setup() {
  const ss = getSS_();
  const sample = {
    settings: [
      ['パスコード', 'changeme'],
      ['自社郵便番号', '344-0014'],
      ['自社住所', '埼玉県春日部市豊野町２丁目８－３'],
      ['自社名', '三州製菓株式会社'],
      ['挨拶文1', 'いつも大変お世話になっております。'],
      ['挨拶文2', '下記の通り注文いたしますので、宜しくお願い申し上げます。'],
      ['挨拶文3', '※　着信確認のため、ご返送お願い致します。'],
      ['時間帯選択肢', '指定なし,午前中,午後'],
    ],
    suppliers: [['S001', '秀栄堂', '株式会社秀栄堂', '野本', '高橋', '', true, 1]],
    staff: [['T001', '包装本部', '崎山', '048-735-1991', '048-733-5535', true, 1]],
    dests: [['D001', '第２工場', '344-0013', '埼玉県春日部市銚子口979番地', '三州製菓株式会社　第２工場', '製造二課', '小坂', '', '', true, 1]],
  };

  Object.keys(SH).forEach(function (key) {
    let sh = ss.getSheetByName(SH[key]);
    if (!sh) sh = ss.insertSheet(SH[key]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, COLS[key].length).setValues([COLS[key]]).setFontWeight('bold').setBackground('#f0efec');
      sh.setFrozenRows(1);
      if (sample[key]) sh.getRange(2, 1, sample[key].length, COLS[key].length).setValues(sample[key]);
    }
  });

  // 文字列として保持する列（日付の自動変換・先頭ゼロ落ちを防ぐ）
  textCols_(ss.getSheetByName(SH.settings), ['値'], COLS.settings);
  textCols_(ss.getSheetByName(SH.headers), ['内部ID', '発行日', '保存日時', '印刷スナップショット'], COLS.headers);
  textCols_(ss.getSheetByName(SH.lines), ['内部ID', '商品コード', '納品希望日'], COLS.lines);
  textCols_(ss.getSheetByName(SH.dests), ['郵便番号', 'TEL', 'FAX'], COLS.dests);
  textCols_(ss.getSheetByName(SH.staff), ['TEL', 'FAX'], COLS.staff);
  textCols_(ss.getSheetByName(SH.products), ['商品コード'], COLS.products);

  // 有効列をチェックボックスに
  [['suppliers', '有効'], ['staff', '有効'], ['dests', '有効']].forEach(function (p) {
    const sh = ss.getSheetByName(SH[p[0]]);
    const c = COLS[p[0]].indexOf(p[1]) + 1;
    sh.getRange(2, c, 999, 1).insertCheckboxes();
  });

  const sheet1 = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1 && sheet1.getLastRow() === 0) ss.deleteSheet(sheet1);

  secret_(); // 署名鍵を生成
}

function textCols_(sh, names, cols) {
  names.forEach(function (n) {
    sh.getRange(1, cols.indexOf(n) + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  });
}

/* ===================== エントリポイント ===================== */

function doGet(e) {
  return handle_(function () {
    const p = (e && e.parameter) || {};
    verify_(p.token);
    switch (p.action) {
      case 'masters': return getMasters_();
      case 'history': return searchHistory_(p);
      case 'order': return getOrder_(p.id);
      case 'products': return getProducts_();
      default: throw err_('不明なactionです: ' + p.action);
    }
  });
}

function doPost(e) {
  return handle_(function () {
    const raw = e && e.parameter && e.parameter.payload;
    if (!raw) throw err_('payloadがありません');
    const p = JSON.parse(raw);
    if (p.action === 'auth') return auth_(p.passcode);
    verify_(p.token);
    switch (p.action) {
      case 'save': return saveOrder_(p.order || {});
      default: throw err_('不明なactionです: ' + p.action);
    }
  });
}

function handle_(fn) {
  let out;
  try {
    out = Object.assign({ ok: true }, fn());
  } catch (ex) {
    out = { ok: false, error: ex.message || String(ex), code: ex.code || 'ERROR' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function err_(msg, code) {
  const e = new Error(msg);
  e.code = code || 'ERROR';
  return e;
}

/* ===================== 認証 ===================== */

function auth_(passcode) {
  const pass = String(settings_()['パスコード'] || '');
  if (!pass) throw err_('設定シートにパスコードが登録されていません');
  if (String(passcode || '').trim() !== pass) {
    Utilities.sleep(800);
    throw err_('パスコードが違います', 'AUTH');
  }
  const exp = Date.now() + TOKEN_DAYS * 864e5;
  return { token: exp + '.' + sign_(String(exp), pass), exp: exp };
}

function verify_(token) {
  const t = String(token || '').split('.');
  const exp = Number(t[0]);
  if (t.length !== 2 || !exp || exp < Date.now()) throw err_('認証の有効期限が切れています', 'AUTH');
  const pass = String(settings_()['パスコード'] || '');
  if (sign_(String(exp), pass) !== t[1]) throw err_('認証が無効です', 'AUTH');
}

function sign_(msg, pass) {
  const sig = Utilities.computeHmacSha256Signature(msg, secret_() + '|' + pass);
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '');
}

function secret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('TOKEN_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('TOKEN_SECRET', s);
  }
  return s;
}

/* ===================== マスタ ===================== */

function getMasters_() {
  const s = settings_();
  return {
    settings: {
      companyZip: str_(s['自社郵便番号']),
      companyAddress: str_(s['自社住所']),
      companyName: str_(s['自社名']),
      greetings: [s['挨拶文1'], s['挨拶文2'], s['挨拶文3']].map(str_).filter(Boolean),
      timeSlots: str_(s['時間帯選択肢']).split(/[,、]/).map(function (x) { return x.trim(); }).filter(Boolean),
    },
    suppliers: active_(rows_('suppliers')).map(supplierObj_),
    staff: active_(rows_('staff')).map(staffObj_),
    dests: active_(rows_('dests')).map(destObj_),
    productsVersion: productsVersion_(),
  };
}

function supplierObj_(r) {
  return {
    id: str_(r['仕入先ID']),
    label: str_(r['表示名']) || str_(r['会社名']),
    name: str_(r['会社名']),
    persons: [r['宛先担当者1'], r['宛先担当者2'], r['宛先担当者3']].map(str_).filter(Boolean),
  };
}
function staffObj_(r) {
  return { id: str_(r['担当ID']), dept: str_(r['部署']), name: str_(r['氏名']), tel: str_(r['TEL']), fax: str_(r['FAX']) };
}
function destObj_(r) {
  return {
    id: str_(r['納品先ID']), label: str_(r['表示名']) || str_(r['会社名']),
    zip: str_(r['郵便番号']), address: str_(r['住所']), company: str_(r['会社名']),
    dept: str_(r['部署']), person: str_(r['担当者']), tel: str_(r['TEL']), fax: str_(r['FAX']),
  };
}

function settings_() {
  const o = {};
  getSheet_('settings').getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0] !== '') o[String(r[0]).trim()] = r[1];
  });
  return o;
}

function rows_(key) {
  const v = getSheet_(key).getDataRange().getValues();
  const head = v[0].map(function (h) { return String(h).trim(); });
  return v.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    const o = {};
    head.forEach(function (h, i) { o[h] = r[i]; });
    return o;
  });
}

function active_(list) {
  return list
    .filter(function (r) { return r['有効'] === true || String(r['有効']).toUpperCase() === 'TRUE'; })
    .sort(function (a, b) { return (Number(a['並び順']) || 9999) - (Number(b['並び順']) || 9999); });
}

/* ===================== 保存 ===================== */

function saveOrder_(o) {
  const m = getMasters_();
  const sup = find_(m.suppliers, o.supplierId);
  const stf = find_(m.staff, o.staffId);
  if (!sup) throw err_('仕入先が見つかりません（無効化された可能性があります）');
  if (!stf) throw err_('発注担当が見つかりません（無効化された可能性があります）');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.issueDate || '')) throw err_('発行日が不正です');

  const lines = (o.lines || []).slice(0, MAX_LINES).filter(lineFilled_);
  if (!lines.length) throw err_('明細を1行以上入力してください');

  // 納品先記号を出現順に採番
  const letters = {};
  const dests = [];
  lines.forEach(function (l, i) {
    if (!str_(l.item) || !str_(l.qty) || !l.destId) throw err_((i + 1) + '行目：品名・数量・納品先は必須です');
    if (l.date && !/^\d{4}-\d{2}-\d{2}$/.test(l.date)) throw err_((i + 1) + '行目：納品希望日が不正です');
    const d = find_(m.dests, l.destId);
    if (!d) throw err_((i + 1) + '行目：納品先が見つかりません');
    if (!letters[d.id]) {
      letters[d.id] = String.fromCharCode(65 + dests.length);
      dests.push(Object.assign({ letter: letters[d.id] }, d));
    }
  });
  if (dests.length > 26) throw err_('納品先が多すぎます');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date();
    const id = nextId_(Utilities.formatDate(now, TZ, 'yyyyMMdd'));
    const snap = {
      id: id,
      issueDate: o.issueDate,
      supplier: { id: sup.id, name: sup.name, persons: sup.persons },
      staff: stf,
      company: { zip: m.settings.companyZip, address: m.settings.companyAddress, name: m.settings.companyName },
      greetings: m.settings.greetings,
      note: str_(o.note),
      copyFrom: str_(o.copyFrom),
      lines: lines.map(function (l, i) {
        return {
          no: i + 1, code: str_(l.code), item: str_(l.item), qty: str_(l.qty), remark: str_(l.remark),
          date: str_(l.date), slot: str_(l.slot), destId: l.destId, letter: letters[l.destId],
        };
      }),
      dests: dests,
      savedAt: Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm:ss'),
    };

    getSheet_('headers').appendRow([
      id, snap.issueDate, sup.id, sup.name, sup.persons.map(function (p) { return p + ' 様'; }).join('／'),
      stf.id, [stf.dept, stf.name].filter(Boolean).join(' '), snap.note, snap.copyFrom, snap.savedAt, JSON.stringify(snap),
    ]);
    const lr = snap.lines.map(function (l) {
      return [id, l.no, l.code, l.item, l.qty, l.remark, l.date, l.slot, l.destId, l.letter];
    });
    const shL = getSheet_('lines');
    shL.getRange(shL.getLastRow() + 1, 1, lr.length, lr[0].length).setValues(lr);
    SpreadsheetApp.flush();
    return { id: id, snapshot: snap };
  } finally {
    lock.releaseLock();
  }
}

function lineFilled_(l) {
  return ['code', 'item', 'qty', 'remark', 'date', 'slot', 'destId'].some(function (k) { return str_(l[k]) !== ''; });
}

function nextId_(ymd) {
  const sh = getSheet_('headers');
  const n = sh.getLastRow();
  let max = 0;
  if (n > 1) {
    sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) {
      const s = String(r[0]);
      if (s.indexOf(ymd + '-') === 0) max = Math.max(max, Number(s.slice(9)) || 0);
    });
  }
  return ymd + '-' + ('00' + (max + 1)).slice(-3);
}

/* ===================== 履歴 ===================== */

function searchHistory_(p) {
  const from = str_(p.from), to = str_(p.to), sid = str_(p.supplierId);
  const item = str_(p.item), code = str_(p.code);
  const byId = {};
  rows_('lines').forEach(function (l) {
    const id = str_(l['内部ID']);
    (byId[id] = byId[id] || []).push(l);
  });
  const list = rows_('headers').filter(function (h) {
    const d = dateStr_(h['発行日']);
    if (from && d < from) return false;
    if (to && d > to) return false;
    if (sid && str_(h['仕入先ID']) !== sid) return false;
    const ls = byId[str_(h['内部ID'])] || [];
    if (item && !ls.some(function (l) { return str_(l['品名']).indexOf(item) >= 0; })) return false;
    if (code && !ls.some(function (l) { return str_(l['商品コード']).indexOf(code) >= 0; })) return false;
    return true;
  }).map(function (h) {
    const ls = byId[str_(h['内部ID'])] || [];
    return {
      id: str_(h['内部ID']), issueDate: dateStr_(h['発行日']), supplierName: str_(h['仕入先名']),
      staff: str_(h['発注担当']), firstItem: ls.length ? str_(ls[0]['品名']).split('\n')[0] : '',
      lineCount: ls.length, savedAt: str_(h['保存日時']), copyFrom: str_(h['コピー元ID']),
    };
  });
  list.sort(function (a, b) { return a.id < b.id ? 1 : -1; });
  return { rows: list.slice(0, 300), total: list.length };
}

function getOrder_(id) {
  if (!id) throw err_('IDがありません');
  const h = rows_('headers').filter(function (r) { return str_(r['内部ID']) === String(id); })[0];
  if (!h) throw err_('履歴が見つかりません: ' + id);
  return { snapshot: JSON.parse(h['印刷スナップショット']) };
}

/* ===================== ユーティリティ ===================== */

function getSS_() { return SS_ID ? SpreadsheetApp.openById(SS_ID) : SpreadsheetApp.getActiveSpreadsheet(); }

function getSheet_(key) {
  const sh = getSS_().getSheetByName(SH[key]);
  if (!sh) throw err_('シートがありません: ' + SH[key] + '（setupを実行してください）');
  return sh;
}

function find_(list, id) { return list.filter(function (x) { return x.id === id; })[0]; }

function str_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v).trim();
}

function dateStr_(v) { return str_(v).slice(0, 10); }

/* ===================== 商品マスタ ===================== */

// スプレッドシートを開いたときにメニューを追加
function onOpen() {
  SpreadsheetApp.getUi().createMenu('注文くん')
    .addItem('商品マスタ取込', 'showImportDialog')
    .addItem('商品マスタの手修正を画面に反映', 'bumpProductsVersion')
    .addToUi();
}

function productsVersion_() {
  return PropertiesService.getScriptProperties().getProperty('PRODUCTS_VERSION') || '';
}

function bumpProductsVersion() {
  PropertiesService.getScriptProperties().setProperty('PRODUCTS_VERSION', String(Date.now()));
  SpreadsheetApp.getUi().alert('反映しました。各PCで画面を開き直すと新しい商品マスタが読み込まれます。');
}

function getProducts_() {
  const sh = getSS_().getSheetByName(SH.products);
  const items = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r) {
      const code = str_(r[0]);
      if (code) items.push([code, str_(r[1]), str_(r[2]), str_(r[3])]);
    });
  }
  return { version: productsVersion_(), items: items };
}

// 取込ダイアログ（フォルダ内のxlsxから選択）
function showImportDialog() {
  const html = HtmlService.createHtmlOutput(IMPORT_HTML_).setWidth(520).setHeight(420);
  SpreadsheetApp.getUi().showModalDialog(html, '商品マスタ取込');
}

function importFolder_() {
  const parents = DriveApp.getFileById(getSS_().getId()).getParents();
  if (!parents.hasNext()) throw new Error('注文くんDBの保存フォルダが見つかりません');
  return parents.next();
}

// ダイアログから呼ぶ：フォルダ内のxlsx一覧（新しい順）
function listImportFiles() {
  const folder = importFolder_();
  const out = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (/\.xlsx$/i.test(f.getName())) {
      out.push({ id: f.getId(), name: f.getName(), updated: Utilities.formatDate(f.getLastUpdated(), TZ, 'yyyy-MM-dd HH:mm') });
    }
  }
  out.sort(function (a, b) { return a.updated < b.updated ? 1 : -1; });
  return { folder: folder.getName(), files: out };
}

// ダイアログから呼ぶ：指定したxlsxを商品マスタに取り込む
function importProducts(fileId) {
  const src = DriveApp.getFileById(fileId);
  const folder = importFolder_();
  // xlsx → 一時スプレッドシートに変換して読む
  const tmp = Drive.Files.create(
    { name: '_tmp_商品マスタ取込', mimeType: MimeType.GOOGLE_SHEETS, parents: [folder.getId()] },
    src.getBlob()
  );
  let values;
  try {
    values = SpreadsheetApp.openById(tmp.id).getSheets()[0].getDataRange().getValues();
  } finally {
    DriveApp.getFileById(tmp.id).setTrashed(true);
  }

  // 見出し行を探す（先頭10行以内）
  let hr = -1;
  for (let i = 0; i < Math.min(10, values.length); i++) {
    if (values[i].some(function (v) { return String(v).trim() === '商品コード'; })) { hr = i; break; }
  }
  if (hr < 0) throw new Error('「商品コード」の見出しが見つかりません（1枚目のシートを確認してください）');
  const head = values[hr].map(function (v) { return String(v).trim(); });
  const col = function (re) { for (let i = 0; i < head.length; i++) if (re.test(head[i])) return i; return -1; };
  const cCode = col(/^商品コード$/), cName = col(/^商品名/), cUnit = col(/^単位名?/), cKubun = col(/^生産区分略称$/);
  if (cName < 0) throw new Error('「商品名」の見出しが見つかりません');

  const seen = {};
  const rows = [];
  values.slice(hr + 1).forEach(function (r) {
    const code = String(r[cCode] === undefined ? '' : r[cCode]).trim();
    if (!code || seen[code]) return;
    seen[code] = true;
    rows.push([code, kanaToZen_(String(r[cName]).trim()),
      cUnit >= 0 ? kanaToZen_(String(r[cUnit]).trim()) : '',
      cKubun >= 0 ? String(r[cKubun]).trim() : '']);
  });
  if (!rows.length) throw new Error('取り込めるデータがありません');

  let sh = getSS_().getSheetByName(SH.products);
  if (!sh) sh = getSS_().insertSheet(SH.products);
  sh.clearContents();
  if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
  sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
  sh.getRange(1, 1, 1, 4).setValues([COLS.products]).setFontWeight('bold').setBackground('#f0efec');
  sh.setFrozenRows(1);
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
  PropertiesService.getScriptProperties().setProperty('PRODUCTS_VERSION', String(Date.now()));
  return { count: rows.length, name: src.getName() };
}

// 半角カナだけを全角に（濁点・半濁点は結合）。英数字はそのまま
function kanaToZen_(s) {
  return s.replace(/[\uFF61-\uFF9F]+/g, function (m) { return m.normalize('NFKC'); });
}

const IMPORT_HTML_ = `
<style>
body{font-family:sans-serif;font-size:13px;margin:0;padding:4px 8px}
ul{padding:0;margin:8px 0;max-height:250px;overflow:auto}
li{list-style:none;padding:6px 4px;border-bottom:1px solid #eee}
button{padding:6px 16px;border-radius:16px;border:0;background:#0071e3;color:#fff;cursor:pointer}
button:disabled{opacity:.5}
.muted{color:#666;font-size:12px}
#msg{margin-top:10px;white-space:pre-wrap}
</style>
<div id="info" class="muted">読み込み中…</div>
<ul id="list"></ul>
<button id="go" disabled>選択したファイルを取り込む</button>
<div id="msg"></div>
<script>
var sel = '';
var info = document.getElementById('info');
var ul = document.getElementById('list');
var go = document.getElementById('go');
var msg = document.getElementById('msg');
google.script.run
  .withSuccessHandler(function (r) {
    info.textContent = 'フォルダ「' + r.folder + '」内のxlsx（新しい順）';
    if (!r.files.length) { ul.textContent = 'xlsxがありません。フォルダにファイルを置いてください。'; return; }
    r.files.forEach(function (f) {
      var li = document.createElement('li');
      var lb = document.createElement('label');
      var rb = document.createElement('input');
      rb.type = 'radio'; rb.name = 'f'; rb.value = f.id;
      rb.onchange = function () { sel = f.id; go.disabled = false; };
      var sp = document.createElement('span');
      sp.className = 'muted';
      sp.textContent = '（' + f.updated + '）';
      lb.appendChild(rb);
      lb.appendChild(document.createTextNode(' ' + f.name + ' '));
      lb.appendChild(sp);
      li.appendChild(lb);
      ul.appendChild(li);
    });
  })
  .withFailureHandler(function (e) { info.textContent = 'エラー：' + e.message; })
  .listImportFiles();
go.onclick = function () {
  go.disabled = true;
  msg.textContent = '取り込み中…（数十秒かかります）';
  google.script.run
    .withSuccessHandler(function (r) {
      msg.textContent = '完了：' + r.name + ' から ' + r.count + ' 件を取り込みました。\\n各PCで画面を開き直すと反映されます。';
    })
    .withFailureHandler(function (e) { go.disabled = false; msg.textContent = 'エラー：' + e.message; })
    .importProducts(sel);
};
</script>
`;
