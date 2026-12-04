/**
 * 入出荷管理 共有用 GAS（ver2026-12-04）
 * 使い方：出荷用アカウントのスプレッドシート → 拡張機能 → Apps Script に貼る
 * → デプロイ → ウェブアプリ（実行：自分／アクセス：全員）→ URLを各端末の設定に入れる
 * ※貼り直したときは「デプロイを管理」→ 編集 →「新しいバージョン」で更新（URLは変わりません）
 * 2026-12-04：担当者（staff）・箱数（box）の列を追加（手入力に対応）
 */
const TOKEN = '変更してください';   // ← 合言葉。端末の設定と同じにする
const VER = 2;
const COLS = ['id','batch','ts','mode','type','se','pn','qty','device','ng','void','updated','raw','staff','box'];

function sh_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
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

// 報告書（発注）を保存。同じ報告書IDは上書き
function setOrders_(b) {
  const s = sh_('発注', ['batch','json','loaded']);
  const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === b.batch) { s.deleteRow(i + 1); break; }
  s.appendRow([b.batch, JSON.stringify(b.order), b.order.loaded]);
  return { ok: true };
}

// 読取の追加・更新（idで一意。updatedが新しい方を採用）
function upsert_(list) {
  const s = sh_('読取', COLS);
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
  const b = batch || latest;
  const scans = sh_('読取', COLS).getDataRange().getValues().slice(1)
    .filter(r => r[1] === b)
    .map(r => { const x = {}; COLS.forEach((c, i) => x[c] = r[i] === undefined ? '' : r[i]);
      x.void = (x.void === true || x.void === 'TRUE'); x.qty = Number(x.qty); x.ts = Number(x.ts); x.updated = Number(x.updated);
      x.box = x.box === '' ? 1 : Number(x.box); x.staff = String(x.staff || ''); return x; });
  return { ver: VER, orders, latest, scans };
}
