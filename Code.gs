/**
 * 入出荷管理 共有用 GAS（ver2026-12-04d）
 * 使い方：出荷用アカウントのスプレッドシート → 拡張機能 → Apps Script に貼る
 * → デプロイ → ウェブアプリ（実行：自分／アクセス：全員）→ URLを各端末の設定に入れる
 * ※貼り直したときは「デプロイを管理」→ 編集 →「新しいバージョン」で更新（URLは変わりません）
 * 2026-12-04：担当者（staff）・箱数（box）の列を追加（手入力に対応）
 * 2026-12-04b：同じ入荷日の報告書を読み込んだら差し替え（入出荷データは新しい報告書へ付け替えて残す）
 * 2026-12-04c：スプレッドシートから作っていない（単独の）Apps Script でも動くようにした
 * 2026-12-04d：権限の許可と保存先の作成を行う setup 関数を追加（初回に1回実行）
 */
const TOKEN = '変更してください';   // ← 合言葉。端末の設定と同じにする
const VER = 3;
// 保存先スプレッドシートのID（URLの /d/ と /edit の間の文字）。
// 空欄のままなら：スプレッドシートから作ったApps Scriptはそのシート、単独のApps Scriptは
// 最初の1回だけ「高木SS入出荷管理データ」を自動で作ってそこに保存します。
const SHEET_ID = '';
const COLS = ['id','batch','ts','mode','type','se','pn','qty','device','ng','void','updated','raw','staff','box'];

// 保存先のスプレッドシートを開く
function ss_() {
  if (SHEET_ID) return SpreadsheetApp.openById(SHEET_ID);
  const act = SpreadsheetApp.getActiveSpreadsheet();
  if (act) return act;
  const pr = PropertiesService.getScriptProperties();
  const id = pr.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('高木SS入出荷管理データ');   // 初回だけ自動で作る（マイドライブ）
  pr.setProperty('SHEET_ID', ss.getId());
  return ss;
}
// 初回だけ：エディタ上部の関数で「setup」を選んで ▷実行 → 権限を許可。保存先のURLが実行ログに出ます
function setup() {
  const ss = ss_();
  sh_('発注', ['batch','json','loaded']); sh_('読取', COLS); sh_('差替', ['old','new','at']);
  Logger.log('保存先：' + ss.getUrl());
}
function sh_(name, head) {
  const ss = ss_();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  else if (s.getLastColumn() < head.length) s.getRange(1, 1, 1, head.length).setValues([head]); // 列が増えたら見出しを足す
  return s;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const b = JSON.parse(e.postData.contents);
    if (b.token !== TOKEN) return out_({ error: '合言葉が違います' });
    if (b.action === 'setOrders') return out_(setOrders_(b));
    if (b.action === 'upsert')    return out_(upsert_(b.scans || []));
    if (b.action === 'state')     return out_(state_(b.batch));
    return out_({ error: 'unknown action' });
  } catch (err) { return out_({ error: String(err) }); }
  finally { try { lock.releaseLock(); } catch (e2) {} }
}

// 差し替えの対応表（古い報告書ID → 新しい報告書ID）
function moves_() {
  const m = {};
  sh_('差替', ['old','new','at']).getDataRange().getValues().slice(1).forEach(r => { if (r[0]) m[r[0]] = r[1]; });
  return m;
}
const mapBatch_ = (m, id) => { let n = 0; while (m[id] && n++ < 20) id = m[id]; return id; };

// 報告書（発注）を保存。同じ報告書IDは上書き。replaces の報告書は消して、その読取を新しい報告書へ付け替える（読取は消さない）
function setOrders_(b) {
  const s = sh_('発注', ['batch','json','loaded']);
  const old = (b.replaces || []).filter(x => x && x !== b.batch);
  const v = s.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === b.batch || old.indexOf(v[i][0]) >= 0) s.deleteRow(i + 1);
  s.appendRow([b.batch, JSON.stringify(b.order), b.order.loaded]);
  if (old.length) {
    const d = sh_('差替', ['old','new','at']), dv = d.getDataRange().getValues();
    for (let i = 1; i < dv.length; i++) if (old.indexOf(dv[i][1]) >= 0) d.getRange(i + 1, 2).setValue(b.batch); // 前の差し替えも新しい報告書へ
    old.forEach(o => d.appendRow([o, b.batch, Date.now()]));
    const r = sh_('読取', COLS), rv = r.getDataRange().getValues();
    for (let i = 1; i < rv.length; i++) if (old.indexOf(rv[i][1]) >= 0) r.getRange(i + 1, 2).setValue(b.batch);
  }
  return { ok: true };
}

// 読取の追加・更新（idで一意。updatedが新しい方を採用）
function upsert_(list) {
  const s = sh_('読取', COLS), m = moves_();
  list.forEach(r => { r.batch = mapBatch_(m, r.batch); });   // 差し替え前の報告書で読んだ分も、新しい報告書へ
  const v = s.getDataRange().getValues();
  const idx = {}; for (let i = 1; i < v.length; i++) idx[v[i][0]] = i + 1;
  const add = [];
  list.forEach(r => {
    const row = COLS.map(c => r[c] === undefined ? '' : r[c]);
    if (idx[r.id]) {
      if (Number(r.updated) > Number(v[idx[r.id] - 1][11])) s.getRange(idx[r.id], 1, 1, COLS.length).setValues([row]);
    } else add.push(row);
  });
  if (add.length) s.getRange(s.getLastRow() + 1, 1, add.length, COLS.length).setValues(add);
  return { ok: true };
}

// 現在の状態を返す（発注すべて＋指定報告書の読取）
function state_(batch) {
  const o = sh_('発注', ['batch','json','loaded']).getDataRange().getValues().slice(1);
  const orders = o.map(r => JSON.parse(r[1]));
  const latest = orders.length ? orders.slice().sort((a, b) => b.loaded - a.loaded)[0].id : '';
  const b = mapBatch_(moves_(), batch || latest);
  const scans = sh_('読取', COLS).getDataRange().getValues().slice(1)
    .filter(r => r[1] === b)
    .map(r => { const x = {}; COLS.forEach((c, i) => x[c] = r[i] === undefined ? '' : r[i]);
      x.void = (x.void === true || x.void === 'TRUE'); x.qty = Number(x.qty); x.ts = Number(x.ts); x.updated = Number(x.updated);
      x.box = x.box === '' ? 1 : Number(x.box); x.staff = String(x.staff || ''); return x; });
  return { ver: VER, orders, latest, scans, sheet: ss_().getUrl() };
}
