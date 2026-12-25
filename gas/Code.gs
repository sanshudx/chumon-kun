/**
 * 注文くん（注文書作成・印刷ツール）GAS API
 * 構成: GitHub Pages(画面) + GAS(API) + スプレッドシート(マスタ・履歴)
 * デプロイ: 実行ユーザー=自分 / アクセス=全員
 *
 * GET  ?action=masters&token=...
 * GET  ?action=history&token=...&from=&to=&supplierId=&item=&code=&staffIds=T001,T002
 * GET  ?action=order&token=...&id=...
 * GET  ?action=products&token=...        … 商品マスタ（品名自動入力用）
 * POST payload={"action":"importProducts","token":"...","fileName":"...","items":[[code,name],...]}
 * POST payload={"action":"setBasic","token":"...","code":"...","qty":"..."}   … 基本発注量（qty空で削除）
 * GET  ?action=adminMasters&token=...    … マスタ管理用（無効を含む全件・設定）
 * POST payload={"action":"saveMaster","kind":"suppliers|staff|dests","row":{...}}   … 追加（id空）／更新
 * POST payload={"action":"setActive","kind":"...","id":"...","active":true|false}
 * POST payload={"action":"reorder","kind":"...","ids":[...]}
 * POST payload={"action":"saveSettings","settings":{...}}
 * POST payload={"action":"changePasscode","current":"...","next":"..."}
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
  basics: '基本発注量',
};

const COLS = {
  settings: ['項目', '値'],
  suppliers: ['仕入先ID', '表示名', '会社名', '宛先担当者1', '宛先担当者2', '宛先担当者3', '有効', '並び順', '仕入先コード'],
  staff: ['担当ID', '部署', '氏名', 'TEL', 'FAX', '有効', '並び順'],
  dests: ['納品先ID', '表示名', '郵便番号', '住所', '会社名', '部署', '担当者', 'TEL', 'FAX', '有効', '並び順'],
  headers: ['内部ID', '発行日', '仕入先ID', '仕入先名', '宛先担当者', '発注担当ID', '発注担当', '特記事項', 'コピー元ID', '保存日時', '印刷スナップショット', '種別'],
  lines: ['内部ID', '行No', '商品コード', '品名', '数量', '備考', '納品希望日', '時間帯', '納品先ID', '納品先記号', '区分', '大至急'],
  products: ['商品コード', '商品名'],
  basics: ['商品コード', '基本発注量', '更新日時'],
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
      ['時間帯選択肢', '指定なし,午前,午後'],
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
      case 'adminMasters': return adminMasters_();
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
      case 'setBasic': return withLock_(function () { return setBasic_(p.code, p.qty); });
      case 'saveMaster': return withLock_(function () { saveMaster_(p.kind, p.row || {}); return adminMasters_(); });
      case 'setActive': return withLock_(function () { setActive_(p.kind, p.id, !!p.active); return adminMasters_(); });
      case 'reorder': return withLock_(function () { reorder_(p.kind, p.ids || []); return adminMasters_(); });
      case 'saveSettings': return withLock_(function () { saveSettings_(p.settings || {}); return adminMasters_(); });
      case 'changePasscode': return withLock_(function () { return changePasscode_(p.current, p.next); });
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
  migrateTimeSlots_();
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
    basics: basics_(),
  };
}

// 時間帯の初期値「午前中」を「午前」に変更（初期値のまま使っている場合だけ、1回限り）
function migrateTimeSlots_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MIGRATED_TIMESLOT')) return;
  const sh = getSheet_('settings');
  const v = sh.getDataRange().getValues();
  const i = v.findIndex(function (r) { return String(r[0]).trim() === '時間帯選択肢'; });
  if (i >= 0 && String(v[i][1]).replace(/\s/g, '') === '指定なし,午前中,午後') sh.getRange(i + 1, 2).setValue('指定なし,午前,午後');
  props.setProperty('MIGRATED_TIMESLOT', '1');
}

function supplierObj_(r) {
  return {
    id: str_(r['仕入先ID']),
    label: str_(r['表示名']) || str_(r['会社名']),
    name: str_(r['会社名']),
    persons: [r['宛先担当者1'], r['宛先担当者2'], r['宛先担当者3']].map(str_).filter(Boolean),
    code: str_(r['仕入先コード']),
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

// mode: 'make'（仕掛依頼）／'order'（納品依頼）
function saveOrder_(o) {
  const m = getMasters_();
  const sup = find_(m.suppliers, o.supplierId);
  const stf = find_(m.staff, o.staffId);
  if (!sup) throw err_('仕入先が見つかりません（無効化された可能性があります）');
  if (!stf) throw err_('発注担当が見つかりません（無効化された可能性があります）');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.issueDate || '')) throw err_('発行日が不正です');
  const mode = o.mode === 'make' ? 'make' : 'order';

  // 納品先記号を出現順に採番
  const letters = {}, dests = [];
  const letterOf = function (destId, where) {
    if (!destId) throw err_(where + '：納品先を選択してください');
    const d = find_(m.dests, destId);
    if (!d) throw err_(where + '：納品先が見つかりません（無効化された可能性があります）');
    if (!letters[d.id]) { letters[d.id] = String.fromCharCode(65 + dests.length); dests.push(Object.assign({ letter: letters[d.id] }, d)); }
    return letters[d.id];
  };
  const dateOk = function (d, where) { if (d && !/^\d{4}-\d{2}-\d{2}$/.test(d)) throw err_(where + '：希望日が不正です'); };
  const filled = function (x, keys) { return !!x && (!!x.urgent || keys.some(function (k) { return str_(x[k]) !== ''; })); };

  const snapBase = {
    mode: mode,
    supplier: { id: sup.id, name: sup.name, persons: sup.persons, code: sup.code },
    staff: stf,
    company: { zip: m.settings.companyZip, address: m.settings.companyAddress, name: m.settings.companyName },
    greetings: m.settings.greetings,
    note: str_(o.note), copyFrom: str_(o.copyFrom), issueDate: o.issueDate,
  };
  const sheetRows = [];   // 注文明細シート用（idは後で付与）

  if (mode === 'order') {
    const lines = (o.lines || []).slice(0, MAX_LINES).filter(function (l) { return filled(l, ['code', 'item', 'qty', 'remark', 'date', 'slot', 'destId']); });
    if (!lines.length) throw err_('明細を1行以上入力してください');
    snapBase.lines = lines.map(function (l, i) {
      const where = (i + 1) + '行目';
      if (!str_(l.item) || !str_(l.qty)) throw err_(where + '：品名・数量は必須です');
      const urgent = !!l.urgent;
      dateOk(l.date, where);
      const letter = letterOf(l.destId, where);
      const r = { no: i + 1, code: str_(l.code), item: str_(l.item), qty: str_(l.qty), remark: str_(l.remark),
        date: urgent ? '' : str_(l.date), slot: urgent ? '' : str_(l.slot), destId: l.destId, letter: letter, type: 'delivery', urgent: urgent };
      sheetRows.push([r.no, r.code, r.item, r.qty, r.remark, r.date, r.slot, r.destId, r.letter, '納品', urgent ? '大至急' : '']);
      return r;
    });
    snapBase.title = '注文書';
  } else {
    const subKeys = ['qty', 'date', 'slot', 'destId'];
    const products = (o.products || []).slice(0, MAX_LINES).filter(function (p) {
      return filled(p, ['code', 'item', 'qty', 'remark']) || filled(p.stock, subKeys) || (p.deliveries || []).some(function (d) { return filled(d, subKeys); });
    });
    if (!products.length) throw err_('仕掛依頼商品を1件以上入力してください');
    let anyDelivery = false;
    snapBase.products = products.map(function (p, i) {
      const where = (i + 1) + '件目';
      if (!str_(p.item) || !str_(p.qty)) throw err_(where + '：品名・製造数は必須です');
      const r = { no: i + 1, code: str_(p.code), item: str_(p.item), qty: str_(p.qty), remark: str_(p.remark), stock: null, deliveries: [] };
      sheetRows.push([r.no, r.code, r.item, r.qty, r.remark, '', '', '', '', '製造', '']);
      if (filled(p.stock, subKeys)) {
        const s = p.stock, urgent = !!s.urgent;
        if (!str_(s.qty)) throw err_(where + '（在庫分）：数量を入力してください');
        dateOk(s.date, where + '（在庫分）');
        r.stock = { qty: str_(s.qty), date: urgent ? '' : str_(s.date), urgent: urgent };
        sheetRows.push([r.no, r.code, r.item, r.stock.qty, '', r.stock.date, '', '', '', '在庫', urgent ? '大至急' : '']);
      }
      (p.deliveries || []).slice(0, 3).forEach(function (d, k) {
        if (!filled(d, subKeys)) return;
        const w = where + '（納品分' + (k + 1) + '）', urgent = !!d.urgent;
        if (!str_(d.qty)) throw err_(w + '：数量を入力してください');
        dateOk(d.date, w);
        const x = { qty: str_(d.qty), date: urgent ? '' : str_(d.date), slot: urgent ? '' : str_(d.slot), destId: d.destId, letter: letterOf(d.destId, w), urgent: urgent };
        r.deliveries.push(x);
        anyDelivery = true;
        sheetRows.push([r.no, r.code, r.item, x.qty, '', x.date, x.slot, x.destId, x.letter, '納品', urgent ? '大至急' : '']);
      });
      if (!r.stock && !r.deliveries.length) throw err_(where + '：在庫分か納品分を入力してください');
      return r;
    });
    snapBase.title = anyDelivery ? '仕掛依頼書　兼　注文書' : '仕掛依頼書';
  }
  if (dests.length > 26) throw err_('納品先が多すぎます');
  snapBase.dests = dests;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date();
    const id = nextId_(Utilities.formatDate(now, TZ, 'yyyyMMdd'));
    const snap = Object.assign({ id: id, savedAt: Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm:ss') }, snapBase);
    const shH = getSheet_('headers');
    ensureHeader_(shH, COLS.headers);
    shH.appendRow([
      id, snap.issueDate, sup.id, sup.name, sup.persons.map(function (x) { return x + ' 様'; }).join('／'),
      stf.id, [stf.dept, stf.name].filter(Boolean).join(' '), snap.note, snap.copyFrom, snap.savedAt, JSON.stringify(snap),
      mode === 'make' ? '仕掛依頼' : '納品依頼',
    ]);
    const lr = sheetRows.map(function (r) { return [id].concat(r); });
    const shL = getSheet_('lines');
    ensureHeader_(shL, COLS.lines);
    shL.getRange(shL.getLastRow() + 1, 1, lr.length, lr[0].length).setValues(lr);
    SpreadsheetApp.flush();
    return { id: id, snapshot: snap };
  } finally {
    lock.releaseLock();
  }
}

// 見出しが足りない列（後から追加した列）を補う
function ensureHeader_(sh, cols) {
  const cur = sh.getRange(1, 1, 1, cols.length).getValues()[0];
  cols.forEach(function (c, i) { if (String(cur[i]).trim() === '') sh.getRange(1, i + 1).setValue(c).setFontWeight('bold').setBackground('#f0efec'); });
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
  const staffIds = str_(p.staffIds) ? str_(p.staffIds).split(',') : null;   // 指定なし＝全員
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
    if (staffIds && staffIds.indexOf(str_(h['発注担当ID'])) < 0) return false;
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
      kind: (str_(h['種別']) || '納品依頼').replace('製造依頼', '仕掛依頼'),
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
// 画面（注文くん）からxlsxを読み込み、商品コード・商品名だけを送る方式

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
  const sh = getSS_().getSheetByName(SH.products);
  let info = {};
  try { info = JSON.parse(PropertiesService.getScriptProperties().getProperty('PRODUCTS_INFO') || '{}'); } catch (e) {}
  return { count: sh ? Math.max(0, sh.getLastRow() - 1) : 0, file: info.file || '', at: info.at || '' };
}

function bumpProductsVersion() {
  setProductsInfo_({ file: '（シートを手修正）', at: nowStr_() });
  SpreadsheetApp.getUi().alert('反映しました。各PCで画面を開き直すと新しい商品マスタが読み込まれます。');
}

function nowStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function getProducts_() {
  const sh = getSS_().getSheetByName(SH.products);
  const items = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      const code = str_(r[0]);
      if (code) items.push([code, str_(r[1])]);
    });
  }
  return { version: productsVersion_(), items: items };
}

// POST action=importProducts  { fileName, items:[[code,name],...] }
function importProductsApi_(p) {
  const items = Array.isArray(p.items) ? p.items : [];
  const seen = {};
  const rows = [];
  items.forEach(function (r) {
    if (!Array.isArray(r)) return;
    const code = String(r[0] === undefined ? '' : r[0]).trim();
    if (!code || seen[code]) return;
    seen[code] = true;
    rows.push([code, String(r[1] || '').trim()]);
  });
  if (rows.length < 100) throw err_('取り込める行が少なすぎます（' + rows.length + '件）。ファイルを確認してください');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSS_();
    let sh = ss.getSheetByName(SH.products);
    if (!sh) sh = ss.insertSheet(SH.products);
    sh.clear();
    if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
    sh.getRange(1, 1, 1, 2).setValues([COLS.products]).setFontWeight('bold').setBackground('#f0efec');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, rows.length, 2).setValues(rows);
    setProductsInfo_({ file: String(p.fileName || ''), at: nowStr_() });
    return { count: rows.length, info: productsInfo_(), version: productsVersion_() };
  } finally {
    lock.releaseLock();
  }
}

/* ===================== マスタ管理（画面から編集） ===================== */

const MASTER_DEF = {
  suppliers: { prefix: 'S', fields: { id: '仕入先ID', code: '仕入先コード', label: '表示名', name: '会社名', p1: '宛先担当者1', p2: '宛先担当者2', p3: '宛先担当者3' },
    required: function (r) {
      if (!r.name) return '会社名を入力してください';
      if (r.code && !/^\d+$/.test(r.code)) return '仕入先コードは数字のみで入力してください';
      return '';
    }, text: ['仕入先コード'] },
  staff: { prefix: 'T', fields: { id: '担当ID', dept: '部署', name: '氏名', tel: 'TEL', fax: 'FAX' },
    required: function (r) { return r.name ? '' : '氏名を入力してください'; }, text: ['TEL', 'FAX'] },
  dests: { prefix: 'D', fields: { id: '納品先ID', label: '表示名', zip: '郵便番号', address: '住所', company: '会社名', dept: '部署', person: '担当者', tel: 'TEL', fax: 'FAX' },
    required: function (r) { return (r.label || r.company) ? '' : '表示名か会社名を入力してください'; }, text: ['郵便番号', 'TEL', 'FAX'] },
};
const SETTING_KEYS = {
  companyZip: '自社郵便番号', companyAddress: '自社住所', companyName: '自社名',
  greeting1: '挨拶文1', greeting2: '挨拶文2', greeting3: '挨拶文3', timeSlots: '時間帯選択肢',
};

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function def_(kind) {
  const d = MASTER_DEF[kind];
  if (!d) throw err_('不明なマスタです: ' + kind);
  return d;
}

// シートを読み、見出し→列番号の対応と行データを返す
function sheetTable_(kind) {
  const sh = getSheet_(kind);
  ensureHeader_(sh, COLS[kind]);
  const v = sh.getDataRange().getValues();
  const head = v[0].map(function (x) { return String(x).trim(); });
  const idx = {};
  head.forEach(function (h, i) { idx[h] = i; });
  return { sh: sh, head: head, idx: idx, rows: v.slice(1) };
}

function isActive_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }

function adminMasters_() {
  const out = {};
  Object.keys(MASTER_DEF).forEach(function (kind) {
    const d = MASTER_DEF[kind], t = sheetTable_(kind);
    out[kind] = t.rows.filter(function (r) { return r.join('') !== ''; }).map(function (r) {
      const o = {};
      Object.keys(d.fields).forEach(function (k) { const c = t.idx[d.fields[k]]; o[k] = c === undefined ? '' : str_(r[c]); });
      o.active = isActive_(r[t.idx['有効']]);
      o.order = Number(r[t.idx['並び順']]) || 9999;
      return o;
    }).sort(function (a, b) { return a.order - b.order; });
  });
  const st = settings_();
  out.settings = {};
  Object.keys(SETTING_KEYS).forEach(function (k) { out.settings[k] = str_(st[SETTING_KEYS[k]]); });
  return out;
}

function saveMaster_(kind, row) {
  const d = def_(kind), t = sheetTable_(kind);
  const r = {};
  Object.keys(d.fields).forEach(function (k) { r[k] = String(row[k] === undefined ? '' : row[k]).replace(/\s+$/g, '').trim(); });
  if (r.code !== undefined) r.code = r.code.normalize('NFKC').replace(/\s/g, '');
  const msg = d.required(r);
  if (msg) throw err_(msg);
  const idCol = t.idx[d.fields.id];
  if (!r.id) {
    // 新規：IDを採番し、末尾に追加
    let max = 0, maxOrder = 0;
    const re = new RegExp('^' + d.prefix + '(\\d+)$');
    t.rows.forEach(function (x) {
      const m = String(x[idCol]).trim().match(re);
      if (m) max = Math.max(max, Number(m[1]));
      maxOrder = Math.max(maxOrder, Number(x[t.idx['並び順']]) || 0);
    });
    r.id = d.prefix + ('00' + (max + 1)).slice(-3);
    const vals = t.head.map(function (h) {
      if (h === '有効') return true;
      if (h === '並び順') return maxOrder + 1;
      const k = keyOf_(d, h);
      return k ? r[k] : '';
    });
    const rowNo = lastDataRow_(t) + 2;
    if (rowNo > t.sh.getMaxRows()) t.sh.insertRowsAfter(t.sh.getMaxRows(), 10);
    d.text.concat([d.fields.id]).forEach(function (h) { if (t.idx[h] !== undefined) t.sh.getRange(rowNo, t.idx[h] + 1).setNumberFormat('@'); });
    t.sh.getRange(rowNo, 1, 1, vals.length).setValues([vals]);
    t.sh.getRange(rowNo, t.idx['有効'] + 1).insertCheckboxes().setValue(true);
    return r.id;
  }
  // 更新：ID以外の項目を書き換える（有効・並び順はそのまま）
  const i = t.rows.findIndex(function (x) { return String(x[idCol]).trim() === r.id; });
  if (i < 0) throw err_('対象が見つかりません: ' + r.id);
  Object.keys(d.fields).forEach(function (k) {
    if (k === 'id') return;
    const c = t.idx[d.fields[k]];
    if (c === undefined) return;
    const cell = t.sh.getRange(i + 2, c + 1);
    if (d.text.indexOf(d.fields[k]) >= 0) cell.setNumberFormat('@');
    cell.setValue(r[k]);
  });
  return r.id;
}

function keyOf_(d, header) {
  const ks = Object.keys(d.fields);
  for (let i = 0; i < ks.length; i++) if (d.fields[ks[i]] === header) return ks[i];
  return '';
}

function lastDataRow_(t) {
  let n = t.rows.length;
  while (n > 0 && t.rows[n - 1].join('') === '') n--;
  return n;
}

function setActive_(kind, id, active) {
  const d = def_(kind), t = sheetTable_(kind);
  const i = t.rows.findIndex(function (x) { return String(x[t.idx[d.fields.id]]).trim() === String(id); });
  if (i < 0) throw err_('対象が見つかりません: ' + id);
  t.sh.getRange(i + 2, t.idx['有効'] + 1).setValue(active);
}

function reorder_(kind, ids) {
  const d = def_(kind), t = sheetTable_(kind);
  const pos = {};
  ids.forEach(function (id, n) { pos[String(id)] = n + 1; });
  const idCol = t.idx[d.fields.id], oCol = t.idx['並び順'];
  let next = ids.length;
  const vals = t.rows.map(function (x) {
    const id = String(x[idCol]).trim();
    if (!id) return [x[oCol]];
    return [pos[id] || ++next];
  });
  if (vals.length) t.sh.getRange(2, oCol + 1, vals.length, 1).setValues(vals);
}

function saveSettings_(st) {
  const sh = getSheet_('settings');
  const v = sh.getDataRange().getValues();
  Object.keys(SETTING_KEYS).forEach(function (k) {
    if (st[k] === undefined) return;
    const name = SETTING_KEYS[k];
    let val = String(st[k]).trim();
    if (k === 'timeSlots') val = val.split(/[,、\n]/).map(function (x) { return x.trim(); }).filter(Boolean).join(',');
    const i = v.findIndex(function (r) { return String(r[0]).trim() === name; });
    if (i >= 0) { sh.getRange(i + 1, 2).setNumberFormat('@').setValue(val); }
    else { sh.appendRow([name, val]); v.push([name, val]); }
  });
}

function changePasscode_(current, next) {
  const pass = String(settings_()['パスコード'] || '');
  if (String(current || '').trim() !== pass) { Utilities.sleep(800); throw err_('現在のパスコードが違います'); }
  next = String(next || '').trim();
  if (next.length < 4) throw err_('新しいパスコードは4文字以上にしてください');
  const sh = getSheet_('settings');
  const v = sh.getDataRange().getValues();
  const i = v.findIndex(function (r) { return String(r[0]).trim() === 'パスコード'; });
  if (i < 0) throw err_('設定シートにパスコードの行がありません');
  sh.getRange(i + 1, 2).setNumberFormat('@').setValue(next);
  SpreadsheetApp.flush();
  return auth_(next);   // この画面用の新しいトークン（他のPCは再ログインが必要）
}

/* ===================== 基本発注量（商品マスタとは別シートなので、商品マスタを取り込み直しても残る） ===================== */

function basicsSheet_() {
  const ss = getSS_();
  let sh = ss.getSheetByName(SH.basics);
  if (!sh) {
    sh = ss.insertSheet(SH.basics);
    sh.getRange(1, 1, 1, COLS.basics.length).setValues([COLS.basics]).setFontWeight('bold').setBackground('#f0efec');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 2).setNumberFormat('@');
  }
  return sh;
}

function basics_() {
  const sh = getSS_().getSheetByName(SH.basics);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    const c = str_(r[0]), q = str_(r[1]);
    if (c && q) out[c] = q;
  });
  return out;
}

function setBasic_(code, qty) {
  code = String(code || '').normalize('NFKC').replace(/\s/g, '');
  qty = String(qty || '').trim();
  if (!code) throw err_('商品コードがありません');
  const sh = basicsSheet_();
  const n = sh.getLastRow();
  let row = -1;
  if (n > 1) {
    const v = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < v.length; i++) if (str_(v[i][0]) === code) { row = i + 2; break; }
  }
  if (!qty) { if (row > 0) sh.deleteRow(row); }
  else {
    if (row < 0) row = n + 1;
    sh.getRange(row, 1, 1, 2).setNumberFormat('@');
    sh.getRange(row, 1, 1, 3).setValues([[code, qty, nowStr_()]]);
  }
  return { code: code, qty: qty, basics: basics_() };
}
