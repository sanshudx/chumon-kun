/**
 * 注文くん（注文書作成・印刷ツール）GAS API
 * 構成: GitHub Pages(画面) + GAS(API) + スプレッドシート(マスタ・履歴)
 * デプロイ: 実行ユーザー=自分 / アクセス=全員
 *
 * GET  ?action=masters&token=...
 * GET  ?action=history&token=...&from=&to=&supplierId=&item=&code=
 * GET  ?action=order&token=...&id=...
 * GET  ?action=products&token=...        … 商品マスタ（品名自動入力用）
 * POST payload={"action":"importProducts","token":"...","fileName":"...","items":[[code,name,unit,kubun],...]}
 * POST payload={"action":"restoreProducts","token":"..."}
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
      case 'importProducts': return importProductsApi_(p);
      case 'restoreProducts': return restoreProductsApi_();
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
    productsInfo: productsInfo_(),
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
// 画面（注文くん）からxlsxを読み込んで送る方式。直前の状態は「商品マスタ_前回」に残す。

const PRODUCTS_BACKUP = '商品マスタ_前回';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('注文くん')
    .addItem('商品マスタの手修正を画面に反映', 'bumpProductsVersion')
    .addToUi();
}

function productsVersion_() {
  return PropertiesService.getScriptProperties().getProperty('PRODUCTS_VERSION') || '';
}

function setProductsInfo_(info) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('PRODUCTS_VERSION', String(Date.now()));
  props.setProperty('PRODUCTS_INFO', JSON.stringify(info));
}

function productsInfo_() {
  const ss = getSS_();
  const sh = ss.getSheetByName(SH.products);
  let info = {};
  try { info = JSON.parse(PropertiesService.getScriptProperties().getProperty('PRODUCTS_INFO') || '{}'); } catch (e) {}
  const bk = ss.getSheetByName(PRODUCTS_BACKUP);
  return {
    count: sh ? Math.max(0, sh.getLastRow() - 1) : 0,
    file: info.file || '', at: info.at || '',
    backup: bk ? { count: Math.max(0, bk.getLastRow() - 1), file: info.backupFile || '', at: info.backupAt || '' } : null,
  };
}

function bumpProductsVersion() {
  const info = productsInfo_();
  setProductsInfo_({ file: '（手修正）', at: nowStr_(), backupFile: info.backup ? info.backup.file : '', backupAt: info.backup ? info.backup.at : '' });
  SpreadsheetApp.getUi().alert('反映しました。各PCで画面を開き直すと新しい商品マスタが読み込まれます。');
}

function nowStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function getProducts_() {
  const sh = getSS_().getSheetByName(SH.products);
  const items = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r) {
      const code = str_(r[0]);
      if (code) items.push([code, str_(r[1]), str_(r[2]), str_(r[3])]);
    });
  }
  return { version: productsVersion_(), info: productsInfo_(), items: items };
}

// POST action=importProducts  { fileName, items:[[code,name,unit,kubun],...] }
function importProductsApi_(p) {
  const items = Array.isArray(p.items) ? p.items : [];
  const seen = {};
  const rows = [];
  items.forEach(function (r) {
    if (!Array.isArray(r)) return;
    const code = String(r[0] === undefined ? '' : r[0]).trim();
    if (!code || seen[code]) return;
    seen[code] = true;
    rows.push([code, String(r[1] || '').trim(), String(r[2] || '').trim(), String(r[3] || '').trim()]);
  });
  if (rows.length < 100) throw err_('取り込める行が少なすぎます（' + rows.length + '件）。ファイルを確認してください');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSS_();
    const before = productsInfo_();
    let sh = ss.getSheetByName(SH.products);
    // 直前の商品マスタを退避
    if (sh && sh.getLastRow() > 1) {
      const old = ss.getSheetByName(PRODUCTS_BACKUP);
      if (old) ss.deleteSheet(old);
      sh.copyTo(ss).setName(PRODUCTS_BACKUP);
    }
    if (!sh) sh = ss.insertSheet(SH.products);
    sh.clearContents();
    if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
    sh.getRange(1, 1, 1, 4).setValues([COLS.products]).setFontWeight('bold').setBackground('#f0efec');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, rows.length, 4).setValues(rows);
    setProductsInfo_({ file: String(p.fileName || ''), at: nowStr_(), backupFile: before.file, backupAt: before.at });
    return { count: rows.length, info: productsInfo_(), version: productsVersion_() };
  } finally {
    lock.releaseLock();
  }
}

// POST action=restoreProducts  前回の商品マスタと入れ替える（もう一度実行すると元に戻る）
function restoreProductsApi_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSS_();
    const bk = ss.getSheetByName(PRODUCTS_BACKUP);
    if (!bk) throw err_('前回の商品マスタがありません');
    const cur = ss.getSheetByName(SH.products);
    const before = productsInfo_();
    if (cur) cur.setName('_tmp_商品マスタ');
    bk.setName(SH.products);
    if (cur) cur.setName(PRODUCTS_BACKUP);
    setProductsInfo_({
      file: before.backup ? before.backup.file : '', at: before.backup ? before.backup.at : '',
      backupFile: before.file, backupAt: before.at,
    });
    return { info: productsInfo_(), version: productsVersion_() };
  } finally {
    lock.releaseLock();
  }
}
