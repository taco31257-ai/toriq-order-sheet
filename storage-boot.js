/* 鳥久 × 隼｜大型資料改存 IndexedDB（storage-boot v1）
 *
 * 為什麼：Safari 的 localStorage 上限約 5MB（Chrome 約 10MB）。酒款主檔、共用酒庫、
 * 叫貨紀錄與自動備份放在 localStorage 會塞滿，之後雲端下載的新品項寫不進去，
 * 手機就停在舊資料。
 *
 * 做法：
 *  1. 網頁一開啟，先把 IndexedDB 裡的大型資料讀進記憶體。
 *  2. 原本程式仍用 localStorage.getItem / setItem；大型資料會自動改讀寫記憶體，
 *     並立即寫入 IndexedDB（上限數百 MB）。小設定照舊留在 localStorage。
 *  3. 第一次執行時，把 localStorage 裡的大型資料搬到 IndexedDB，
 *     確認寫入並讀回一致後，才從 localStorage 刪除。
 *  4. 準備完成後，才依序執行頁面上 type="text/toriq-deferred" 的程式。
 *
 * 維護注意：之後新增會讀寫資料的 <script>，請同樣加上 type="text/toriq-deferred"，
 * 否則它會在資料載入前就執行。
 */
(function () {
  'use strict';
  var DB_NAME = 'toriq-storage-v1', STORE = 'kv';
  var BIG_KEY = /^(wineLabelV1$|toriqSharedWineLocalV1$|winePricingBackupV1$|ordersV2:|wineOrdersV3:|cloud:(others|wothers|vendors|pendingAddWines)|food:local-before-cloud:|food:snapshot-before-repair:|wine:local-before-cloud:)/;
  var BIG_SIZE = 100000; // 超過 10 萬字元的值，不論鍵名都改存 IndexedDB

  var LS = null;
  try { LS = window.localStorage; } catch (e) { }
  var proto = window.Storage && Storage.prototype;
  var orig = proto ? { get: proto.getItem, set: proto.setItem, remove: proto.removeItem } : null;
  var MEM = new Map();
  var idb = null;
  var status = { mode: 'localStorage', migrated: 0, migratedChars: 0, errors: [], pendingWrites: 0 };
  window.toriqStorage = status;

  function isBig(k, v) { return BIG_KEY.test(String(k)) || (v != null && String(v).length > BIG_SIZE); }
  function report(msg) { status.errors.push(String(msg)); if (status.errors.length > 20) status.errors.shift(); try { console.warn('[toriq-storage]', msg); } catch (e) { } }

  function openDB() {
    return new Promise(function (resolve, reject) {
      if (!window.indexedDB) return reject(Error('IndexedDB 不可用'));
      var req;
      try { req = indexedDB.open(DB_NAME, 1); } catch (e) { return reject(e); }
      req.onupgradeneeded = function () { if (!req.result.objectStoreNames.contains(STORE)) req.result.createObjectStore(STORE); };
      req.onsuccess = function () { resolve(req.result); };
      req.onerror = function () { reject(req.error || Error('IndexedDB 開啟失敗')); };
      req.onblocked = function () { reject(Error('IndexedDB 被其他分頁占用')); };
    });
  }
  function tx(mode, fn) {
    return new Promise(function (resolve, reject) {
      var t = idb.transaction(STORE, mode), out;
      t.oncomplete = function () { resolve(out); };
      t.onerror = t.onabort = function () { reject(t.error || Error('IndexedDB 寫入失敗')); };
      out = fn(t.objectStore(STORE));
    });
  }
  function loadAll() {
    return new Promise(function (resolve, reject) {
      var t = idb.transaction(STORE, 'readonly'), s = t.objectStore(STORE), req = s.openCursor();
      req.onsuccess = function () { var c = req.result; if (c) { MEM.set(String(c.key), String(c.value)); c.continue(); } };
      t.oncomplete = function () { resolve(); };
      t.onerror = t.onabort = function () { reject(t.error || Error('IndexedDB 讀取失敗')); };
    });
  }
  function persist(k, v) {
    status.pendingWrites++;
    tx('readwrite', function (s) { if (v === null) s.delete(k); else s.put(v, k); })
      .catch(function (e) { report('寫入 ' + k + ' 失敗：' + (e && e.message)); })
      .then(function () { status.pendingWrites--; });
  }

  /* 第一次：把 localStorage 的大型資料搬過去（讀回一致才刪原資料） */
  async function migrate() {
    var keys = [];
    for (var i = 0; i < LS.length; i++) { var k = LS.key(i); if (k != null) keys.push(k); }
    for (var j = 0; j < keys.length; j++) {
      var key = keys[j], val = orig.get.call(LS, key);
      if (val == null || !isBig(key, val)) continue;
      if (MEM.has(key) && MEM.get(key) !== val) {
        // IndexedDB 已有較新的版本（例如上次搬移後 localStorage 殘留），保留 IndexedDB 版本
        orig.remove.call(LS, key); continue;
      }
      await tx('readwrite', function (s) { s.put(val, key); });
      var check = await new Promise(function (resolve, reject) {
        var t = idb.transaction(STORE, 'readonly'), r = t.objectStore(STORE).get(key);
        r.onsuccess = function () { resolve(r.result); }; r.onerror = function () { reject(r.error); };
      });
      if (check !== val) throw Error('搬移驗證不符：' + key);
      MEM.set(key, val);
      orig.remove.call(LS, key);
      status.migrated++; status.migratedChars += val.length;
    }
  }

  function installShim() {
    proto.getItem = function (k) {
      if (this === LS && MEM.has(String(k))) return MEM.get(String(k));
      return orig.get.call(this, k);
    };
    proto.setItem = function (k, v) {
      k = String(k); v = String(v);
      if (this !== LS) return orig.set.call(this, k, v);
      if (isBig(k, v)) {
        MEM.set(k, v); persist(k, v);
        try { orig.remove.call(LS, k); } catch (e) { }
        return;
      }
      if (MEM.has(k)) { MEM.delete(k); persist(k, null); }
      return orig.set.call(this, k, v); // 小資料仍可能拋出 QuotaExceededError，維持原行為
    };
    proto.removeItem = function (k) {
      k = String(k);
      if (this === LS && MEM.has(k)) { MEM.delete(k); persist(k, null); }
      return orig.remove.call(this, k);
    };
    status.mode = 'indexedDB';
    status.keys = function () { return Array.from(MEM.keys()); };
    status.sizeChars = function () { var n = 0; MEM.forEach(function (v, k) { n += k.length + v.length; }); return n; };
  }

  /* 依序執行延後的程式（保持原本順序） */
  function runDeferred() {
    var list = Array.prototype.slice.call(document.querySelectorAll('script[type="text/toriq-deferred"]'));
    var i = 0;
    (function next() {
      if (i >= list.length) { document.dispatchEvent(new Event('toriq:ready')); return; }
      var old = list[i++], s = document.createElement('script');
      for (var a = 0; a < old.attributes.length; a++) { var at = old.attributes[a]; if (at.name !== 'type') s.setAttribute(at.name, at.value); }
      if (old.src) {
        s.async = false;
        s.onload = next;
        s.onerror = function () { report('載入失敗：' + old.src); next(); };
        old.parentNode.replaceChild(s, old);
      } else {
        s.text = old.text;
        old.parentNode.replaceChild(s, old);
        next();
      }
    })();
  }

  var domReady = new Promise(function (r) { if (document.readyState !== 'loading') r(); else document.addEventListener('DOMContentLoaded', r, { once: true }); });
  var storageReady = (async function () {
    if (!LS || !orig) return;
    try {
      idb = await openDB();
      await loadAll();
      installShim();
      try { await migrate(); } catch (e) { report('搬移未完成（原資料保留在 localStorage）：' + e.message); }
    } catch (e) {
      report('改用 localStorage：' + (e && e.message));
    }
  })();
  Promise.all([domReady, storageReady]).then(runDeferred, runDeferred);
})();
