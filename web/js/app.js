/* 科展工具包（網頁版）介面。核心計算在 core.js（KZ）。 */
(function () {
  "use strict";
  const $ = (s, r) => (r || document).querySelector(s);
  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const natCmp = KZ.naturalCompare;

  // ================= 狀態與儲存 =================
  const LS = {
    get(k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch (e) { return false; } },
  };
  const S = {
    files: [], // {id, info, date, manualDate}
    range: LS.get("kz_range", {}),
    items: LS.get("kz_items", {}), // {代表名稱: [工作表名...]}，順序＝顯示順序（同 setting.json）
    tab: "files",
    chart: { layout: "date_item", ctype: "scatter", connect: true, source: "rx", param: "", useMap: true, dates: null, items: null, last: [] },
    trend: { item: "全部項目", base: "" },
    cal: { y: new Date().getFullYear(), m: new Date().getMonth() + 1, day: "" },
    org: { step: 1, mode: "RESISTOR", fmt: "xlsx" },
    busy: false,
  };
  const saveRange = () => LS.set("kz_range", S.range);
  const saveItems = () => LS.set("kz_items", S.items);

  function toast(msg, ms) {
    const d = document.createElement("div");
    d.textContent = msg;
    $("#toast").appendChild(d);
    setTimeout(() => d.remove(), ms || 3500);
  }
  // 進度條：progress(已完成, 總數, 文字)；總數 0＝不確定長度；progress(null) 收起
  function progress(done, total, label) {
    const el = $("#prog"); if (!el) return;
    if (done == null) { el.hidden = true; document.body.classList.remove("busy"); return; }
    el.hidden = false; document.body.classList.add("busy");
    el.classList.toggle("indet", !total);
    el.querySelector("i").style.width = total ? Math.round((done / total) * 100) + "%" : "";
    el.querySelector("span").textContent = (total ? `${done}/${total}　` : "") + (label || "");
  }
  // 瀏覽器快取（IndexedDB）：存「Python 解析好的檔案資訊」，用檔案指紋判斷有沒有過期
  const IDB = {
    db: null,
    open() {
      if (this.db) return Promise.resolve(this.db);
      return new Promise((res) => { try { const r = indexedDB.open("kz_cache", 1); r.onupgradeneeded = () => r.result.createObjectStore("files", { keyPath: "rel" }); r.onsuccess = () => { this.db = r.result; res(this.db); }; r.onerror = () => res(null); } catch (e) { res(null); } });
    },
    async run(mode, fn) { const db = await this.open(); if (!db) return null; return new Promise((res) => { try { const tx = db.transaction("files", mode); const rq = fn(tx.objectStore("files")); tx.oncomplete = () => res(rq ? rq.result : true); tx.onerror = tx.onabort = () => res(null); } catch (e) { res(null); } }); },
    async all() { return (await this.run("readonly", (st) => st.getAll())) || []; },
    async put(rec) { return this.run("readwrite", (st) => st.put(rec)); },
    async clear() { return this.run("readwrite", (st) => st.clear()); },
  };
  function setStatus(t) { $("#status").textContent = t || ""; }

  function download(name, data, type) {
    const blob = data instanceof Blob ? data : new Blob([data], { type: type || "application/octet-stream" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }
  function csvText(rows) {
    const cell = (v) => { v = v == null ? "" : String(v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
    return "\ufeff" + rows.map((r) => r.map(cell).join(",")).join("\r\n");
  }
  function downloadXlsx(name, sheets) { // sheets: [[名稱, 二維陣列]]
    const wb = XLSX.utils.book_new();
    for (const [n, aoa] of sheets) {
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      const w = []; aoa.forEach((r) => r.forEach((v, i) => { const l = String(v == null ? "" : v).length * 1.6; w[i] = Math.max(w[i] || 8, Math.min(l + 2, 45)); }));
      ws["!cols"] = w.map((x) => ({ wch: x }));
      XLSX.utils.book_append_sheet(wb, ws, n.slice(0, 31));
    }
    XLSX.writeFile(wb, name);
  }

  // ================= 衍生資料 =================
  const fileDate = (f) => (f.info.error ? "" : f.manualDate || f.autoDate || "");
  function dateMap() {
    const m = {}, undated = [];
    for (const f of S.files) { const d = fileDate(f); if (d) (m[d] = m[d] || []).push(f); else undated.push(f); }
    for (const k in m) m[k].sort((a, b) => a.info.filename.localeCompare(b.info.filename));
    return { map: m, undated };
  }
  const nameOf = () => { const r = {}; if (S.chart.useMap) for (const [fin, raws] of Object.entries(S.items)) for (const x of raws) if (!(x in r)) r[x] = fin; return (n) => (n in r ? r[n] : n); };
  function itemNames() {
    const nf = nameOf(), seen = new Set(), names = [];
    for (const f of S.files) { if (f.info.error) continue; for (const sh of f.info.sheets) if (sh.kind === "data") { const n = nf(sh.name); if (!seen.has(n)) { seen.add(n); names.push(n); } } }
    const idx = {}; if (S.chart.useMap) Object.keys(S.items).forEach((k, i) => (idx[k] = i));
    names.sort((a, b) => ((idx[a] ?? 1e6) - (idx[b] ?? 1e6)) || natCmp(a, b));
    return names;
  }
  const entriesFor = (dates) => { const { map } = dateMap(); return dates.flatMap((d) => (map[d] || []).map((f) => ({ info: f.info, date: d }))); };
  const fmt = (x, nd) => (x == null ? "" : Number(x).toFixed(nd == null ? 3 : nd));

  // ================= 讀檔 =================
  async function addFiles(fileList) {
    const arr = Array.from(fileList);
    let added = 0, skipped = 0;
    for (let i = 0; i < arr.length; i++) {
      const file = arr[i];
      const rel = file.webkitRelativePath || file.name;
      const lower = file.name.toLowerCase();
      if (!/\.(xlsx|xlsm|xls)$/.test(lower)) continue;
      if (file.webkitRelativePath && (file.name.startsWith("~$") || file.name.startsWith("X"))) { skipped++; continue; }
      if (S.files.some((f) => f.info.path === rel && f.size === file.size)) continue;
      setStatus(`讀取中 ${i + 1}/${arr.length}：${file.name}`); progress(i, arr.length, file.name);
      await new Promise((r) => setTimeout(r, 0));
      let path = rel; let n = 2;
      while (S.files.some((f) => f.info.path === path)) path = `${rel}#${n++}`;
      const info = KZ.parseWorkbook(XLSX, await file.arrayBuffer(), file.name, path);
      const folder = rel.includes("/") ? rel.split("/").slice(-2, -1)[0] : "";
      const autoDate = KZ.parseDateFromString(file.name) || KZ.parseDateFromString(folder) || "";
      S.files.push({ id: path, info, autoDate, manualDate: "", size: file.size });
      added++;
    }
    S.files.sort((a, b) => a.info.filename.toLowerCase().localeCompare(b.info.filename.toLowerCase()));
    progress(null);
    ensureSelections(true);
    refreshStatus();
    toast(`已加入 ${added} 個 Excel` + (skipped ? `（略過 ${skipped} 個暫存檔或 X 開頭檔案）` : ""));
    render();
  }
  async function loadServer() {
    const msg = $("#srvMsg"), btn = $("#btnSrv"); btn.disabled = true; msg.textContent = "讀取清單中…"; progress(0, 0, "向 Python 要檔案清單…");
    try {
      const r = await fetch("/api/kz?op=list", { cache: "no-store" });
      if (!r.ok) throw new Error("伺服器回應 " + r.status);
      const { files } = await r.json();
      if (!files.length) { msg.textContent = "電阻/ 裡沒有 Excel 檔案。"; btn.disabled = false; progress(null); return; }
      const cache = new Map((await IDB.all()).map((x) => [x.rel, x]));
      let added = 0, fromCache = 0;
      for (const fl of files) {
        const rel = fl.path, id = "srv:" + rel;
        if (S.files.some((f) => f.id === id)) continue;
        const name = rel.split("/").pop(), folder = rel.includes("/") ? rel.split("/").slice(-2, -1)[0] : "";
        // 只放「空殼」：檔名和日期先有，內容等需要時才請 Python 讀（info.lazy）
        const hit = cache.get(rel); // 指紋一樣＝檔案沒變，直接用快取，不用再問 Python
        const ok = hit && hit.hash && hit.hash === fl.hash && hit.info;
        const info = ok ? Object.assign({}, hit.info, { path: id, rel, lazy: false, error: null }) : { path: id, rel, filename: name, error: null, sheets: [], lazy: true };
        S.files.push({ id, info, hash: fl.hash, autoDate: KZ.parseDateFromString(name) || KZ.parseDateFromString(folder) || "", manualDate: "", size: fl.size });
        added++; if (ok) fromCache++;
      }
      S.files.sort((a, b) => a.info.filename.toLowerCase().localeCompare(b.info.filename.toLowerCase()));
      ensureSelections(true); refreshStatus(); progress(null); toast(`已列出 ${added} 個雲端 Excel：${fromCache} 個來自瀏覽器快取，${added - fromCache} 個用到時才讀取`); render();
    } catch (e) {
      msg.textContent = "載入失敗：" + e.message + "（本機直接開 index.html 沒有後端，請執行 python app/app.py 再開 http://localhost:8000）"; btn.disabled = false; progress(null);
    }
  }
  async function updCacheInfo() {
    const el = $("#cacheMsg"); if (!el) return;
    const all = await IDB.all(); const kb = Math.round(all.reduce((s, x) => s + JSON.stringify(x).length, 0) / 1024);
    el.textContent = all.length ? `瀏覽器快取：${all.length} 個檔案（約 ${kb} KB）。檔案內容有變時會自動作廢；懷疑資料不對時，可按「重新整理」清除。` : "瀏覽器快取：目前是空的（讀過的雲端檔案會自動存進來，下次開網頁就不用再讀）。";
  }
  async function refreshServer() {
    if (!confirm("要清除瀏覽器快取，並重新向雲端要檔案清單嗎？（取值範圍與項目設定不會被清掉）")) return;
    progress(0, 0, "清除快取…"); await IDB.clear();
    S.files = S.files.filter((f) => !f.id.startsWith("srv:")); ensureSelections(true); refreshStatus();
    await loadServer(); updCacheInfo();
  }
  // 需要某些檔案的內容時才向 Python 要；已讀過的不會重讀
  async function ensureLoaded(files) {
    const todo = files.filter((f) => f.info.lazy); if (!todo.length) return 0;
    let n = 0, fail = 0;
    for (const f of todo) {
      n++; setStatus(`讀取中 ${n}/${todo.length}：${f.info.filename}`); progress(n - 1, todo.length, `向 Python 讀取：${f.info.filename}`);
      f._p = f._p || (async () => {
        try {
          const res = await fetch("/api/kz?op=file&path=" + encodeURIComponent(f.info.rel), { cache: "no-store" });
          const d = await res.json(); if (!res.ok) throw new Error(d.error || res.status);
          Object.assign(f.info, d, { path: f.id, lazy: false, error: null });
          IDB.put({ rel: f.info.rel, hash: f.hash || "", info: d, saved: Date.now() });
        } catch (e) { f.info.error = String(e.message || e); f.info.lazy = false; fail++; }
      })();
      await f._p;
    }
    progress(null); ensureSelections(false); refreshStatus(); updCacheInfo();
    if (fail) toast(`${fail} 個檔案讀取失敗（見「檔案」分頁）`);
    return todo.length;
  }
  const loadAllLazy = () => ensureLoaded(S.files);
  function refreshStatus() {
    const { undated } = dateMap();
    const err = S.files.filter((f) => f.info.error).length;
    const lazyN = S.files.filter((f) => f.info.lazy).length;
    setStatus(S.files.length ? `共 ${S.files.length} 個 Excel（無日期 ${undated.length - err}、讀取失敗 ${err}${lazyN ? `、尚未讀取內容 ${lazyN}` : ""}）` : "尚未加入任何 Excel。請到「檔案」分頁加入。");
  }
  function ensureSelections(reset) {
    const { map } = dateMap();
    const dates = Object.keys(map).sort(), items = itemNames();
    if (reset || !S.chart.dates) S.chart.dates = new Set(dates); else S.chart.dates = new Set([...S.chart.dates].filter((d) => dates.includes(d)));
    if (reset || !S.chart.items) { S.chart.items = new Set(); S.chart.known = new Set(); }
    S.chart.known = S.chart.known || new Set();
    for (const n of items) if (!S.chart.known.has(n)) { S.chart.known.add(n); S.chart.items.add(n); } // 新讀進來的項目預設勾選
    S.chart.items = new Set([...S.chart.items].filter((d) => items.includes(d)));
    if (!dates.includes(S.trend.base)) S.trend.base = dates[0] || "";
    const months = [...new Set(dates.map((d) => d.slice(0, 7)))].sort().reverse();
    const cur = `${S.cal.y}-${String(S.cal.m).padStart(2, "0")}`;
    if (months.length && !months.includes(cur)) { S.cal.y = +months[0].slice(0, 4); S.cal.m = +months[0].slice(5); }
  }

  // ================= 版面 =================
  const TABS = [["files", "📁 檔案"], ["cal", "📅 日曆"], ["chart", "📈 圖表"], ["trend", "📊 趨勢比較"], ["over", "📋 概況"], ["org", "🧮 數據整理"], ["set", "⚙ 設定"]];
  function renderTabs() {
    $("#tabs").innerHTML = TABS.map(([k, t]) => `<button data-t="${k}" class="${S.tab === k ? "on" : ""}">${t}</button>`).join("");
  }
  const VIEWS = { files: vFiles, cal: vCal, chart: vChart, trend: vTrend, over: vOver, org: vOrg, set: vSet };
  function render() {
    renderTabs(); const m = $("#main");
    // 趨勢、概況、數據整理（步驟二起）一定要看全部檔案：這時才一次讀完
    const needAll = S.tab === "trend" || S.tab === "over" || (S.tab === "org" && S.org.step > 1);
    if (needAll && S.files.some((f) => f.info.lazy)) {
      m.innerHTML = `<div class="card">這個分頁需要全部檔案的內容，讀取中…</div>`; const tab = S.tab;
      loadAllLazy().then(() => { if (S.tab === tab) render(); }); return;
    }
    m.innerHTML = ""; VIEWS[S.tab](m);
  }
  function go(t) { S.tab = t; render(); window.scrollTo(0, 0); }
  const needFiles = (m) => { if (S.files.length) return false; m.innerHTML = `<div class="card">尚無資料。請先到「檔案」分頁加入 Excel。<br><br><button class="primary" id="goFiles">前往檔案分頁</button></div>`; $("#goFiles").onclick = () => go("files"); return true; };

  // ================= 檔案 =================
  function vFiles(m) {
    const { undated } = dateMap();
    m.innerHTML = `
    <div class="card"><h2>加入 Excel</h2>
      <div class="drop" id="drop">把 Excel 或資料夾拖到這裡，或使用下面的按鈕</div>
      <div class="row">
        <label class="btn primary">選擇 Excel 檔案<input type="file" id="inFiles" multiple accept=".xlsx,.xlsm,.xls" hidden></label>
        <label class="btn">選擇資料夾（含子資料夾）<input type="file" id="inDir" webkitdirectory multiple hidden></label>
        <button id="btnRange">⚙ 取值範圍設定</button>
        <button id="btnClear">全部清除</button>
      </div>
      <div class="hint">日期從檔名或資料夾名的「YYYY_M_D」解析（例：2026_10_15）。選資料夾時會略過 ~$ 暫存檔與 X 開頭的檔案。iPad／手機不一定支援選資料夾，可改用「選擇 Excel 檔案」。</div>
    </div>
    <div class="card"><h3>雲端資料夾（Python 讀取）</h3>
      <div class="hint">讀取放在 GitHub repo 的 <code>電阻/</code> 資料夾裡的 Excel（由 Vercel 上的 Python 解析）。只支援 .xlsx／.xlsm。</div>
      <div class="row"><button class="primary" id="btnSrv">從雲端資料夾載入</button><button id="btnRefresh">🔄 重新整理（清除快取）</button><span class="hint" id="srvMsg"></span></div>
      <div class="hint" id="cacheMsg"></div></div>
    ${undated.length ? `<div class="card"><h3>沒有日期或讀取失敗的檔案（${undated.length}）</h3><div class="hint">讀取失敗的無法補日期。沒日期的請手動選日期，才會出現在日曆、圖表裡。</div>
      <div class="tablewrap"><table><tr><th>檔案</th><th>狀態</th><th>手動日期</th></tr>${undated.map((f) => `<tr><td>${esc(f.info.path)}</td><td class="${f.info.error ? "warn" : ""}">${esc(f.info.error || "找不到日期")}</td><td>${f.info.error ? "" : `<input type="date" data-id="${esc(f.id)}" class="manual">`}</td></tr>`).join("")}</table></div></div>` : ""}
    <div class="card"><h3>已加入的檔案（${S.files.length}）</h3>
      <div class="tablewrap"><table><tr><th>日期</th><th>檔案</th><th>數據工作表</th><th>有數值</th><th></th></tr>
      ${S.files.map((f) => { const ds = f.info.error ? [] : f.info.sheets.filter((s) => s.kind === "data"); const ok = ds.filter((s) => KZ.sheetHasValues(s)).length;
        return `<tr><td>${esc(fileDate(f))}</td><td>${esc(f.info.path)}</td><td>${f.info.error ? `<span class="warn">${esc(f.info.error)}</span>` : f.info.lazy ? `<span class="hint">未讀取</span>` : ds.length}</td><td>${f.info.error || f.info.lazy ? "" : ok}</td><td><button data-rm="${esc(f.id)}">移除</button></td></tr>`; }).join("") || `<tr><td colspan=5 class="hint">還沒有檔案</td></tr>`}
      </table></div></div>`;
    const drop = $("#drop");
    $("#inFiles").onchange = (e) => addFiles(e.target.files).then(() => (e.target.value = ""));
    $("#inDir").onchange = (e) => addFiles(e.target.files).then(() => (e.target.value = ""));
    $("#btnRange").onclick = openRange;
    $("#btnSrv").onclick = loadServer;
    $("#btnRefresh").onclick = refreshServer;
    updCacheInfo();
    $("#btnClear").onclick = () => { if (S.files.length && confirm("要清除所有已加入的檔案嗎？（取值範圍與項目設定會保留）")) { S.files = []; ensureSelections(true); refreshStatus(); render(); } };
    ["dragover", "dragenter"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
    ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
    drop.addEventListener("drop", async (e) => {
      const items = e.dataTransfer.items; const files = [];
      const walk = async (entry, prefix) => {
        if (entry.isFile) await new Promise((res) => entry.file((f) => { Object.defineProperty(f, "webkitRelativePath", { value: prefix + f.name }); files.push(f); res(); }));
        else if (entry.isDirectory) { const rd = entry.createReader(); let all = []; for (;;) { const b = await new Promise((r) => rd.readEntries(r)); if (!b.length) break; all = all.concat(b); } for (const c of all) await walk(c, prefix + entry.name + "/"); }
      };
      if (items && items.length && items[0].webkitGetAsEntry) { for (const it of items) { const en = it.webkitGetAsEntry(); if (en) await walk(en, ""); } addFiles(files.map((f) => f)); } else addFiles(e.dataTransfer.files);
    });
    m.querySelectorAll("input.manual").forEach((i) => (i.onchange = () => { const f = S.files.find((x) => x.id === i.dataset.id); if (f && i.value) { f.manualDate = i.value; ensureSelections(true); refreshStatus(); render(); } }));
    m.querySelectorAll("[data-rm]").forEach((b) => (b.onclick = () => { S.files = S.files.filter((f) => f.id !== b.dataset.rm); ensureSelections(false); refreshStatus(); render(); }));
  }

  // ================= 取值範圍視窗 =================
  async function openRange() { if (S.files.some((f) => f.info.lazy)) toast("取值範圍要看全部檔案，讀取中…"); await loadAllLazy(); openRangeNow(); }
  function openRangeNow() {
    const rows = [];
    for (const f of S.files) { if (f.info.error) continue; for (const sh of f.info.sheets) if (sh.kind === "data") rows.push({ f, sh, key: KZ.rangeKey(f.info.path, sh.name) }); }
    if (!rows.length) { toast("沒有可設定的數據工作表"); return; }
    rows.sort((a, b) => (fileDate(a.f) || "9999").localeCompare(fileDate(b.f) || "9999") || a.f.info.filename.localeCompare(b.f.info.filename));
    const work = JSON.parse(JSON.stringify(S.range));
    const selected = new Set(); let filter = "";
    const root = $("#modalRoot");
    root.innerHTML = `<div class="modal"><div class="box">
      <h2>取值範圍設定（每個工作表可各自設定）</h2>
      <div class="hint">「沿用公式」＝照 Excel 裡 =AVERAGE(...) 的範圍；「自訂」＝改用第 N~M 筆有效數據（空白列不算）。可勾選多列一起套用。紅字＝範圍有問題，該列數值會留空。「前後半差」＝範圍內後半段平均減前半段平均（A0 單位），越小越穩定。</div>
      <div class="row"><input type="text" id="rf" placeholder="篩選（檔名或工作表）">
        <label><input type="radio" name="rm" value="formula" checked> 沿用公式</label>
        <label><input type="radio" name="rm" value="custom"> 自訂 第 <input type="number" id="rs" min="1" style="width:70px"> ~ <input type="number" id="re" min="1" style="width:70px"> 筆</label>
        <button class="primary" id="rapply">套用到勾選列</button><button id="rclear">清除勾選列設定</button><button id="rall">全選（目前篩選）</button></div>
      <div class="tablewrap" style="max-height:50vh"><table id="rt"></table></div>
      <div class="row" style="justify-content:flex-end"><button id="rcancel">取消</button><button class="primary" id="rsave">儲存並關閉</button></div></div></div>`;
    const visible = () => rows.map((r, i) => [r, i]).filter(([r]) => !filter || (r.f.info.filename + " " + r.sh.name).toLowerCase().includes(filter));
    function fill() {
      $("#rt").innerHTML = `<tr><th></th><th>日期</th><th>檔案</th><th>工作表</th><th>目前範圍</th><th>有效筆數</th><th>平均A0</th><th>標準差</th><th>前後半差</th><th>Rx</th><th>狀態</th></tr>` +
        visible().map(([r, i]) => { const st = work[r.key]; const v = KZ.getValues(r.sh, st); const custom = st && st.mode === "custom"; let rg = v.method; if (!custom && v.win) rg += `＝第${v.win[0]}~${v.win[1]}筆`;
          const none = v.rx == null && v.a0 == null; const status = v.warn.join("；") || v.note || (none ? "沒有數值" : "");
          return `<tr class="${v.warn.length ? "bad" : none ? "none" : ""}"><td><input type="checkbox" data-i="${i}" ${selected.has(i) ? "checked" : ""}></td><td>${esc(fileDate(r.f))}</td><td>${esc(r.f.info.filename)}</td><td>${esc(r.sh.name)}</td><td>${esc(rg)}</td><td>${v.n}</td><td>${fmt(v.mean, 2)}</td><td>${fmt(v.std, 2)}</td><td>${fmt(v.drift, 2)}</td><td>${fmt(v.rx, 3)}</td><td>${esc(status)}</td></tr>`; }).join("");
      $("#rt").querySelectorAll("input[data-i]").forEach((c) => (c.onchange = () => { c.checked ? selected.add(+c.dataset.i) : selected.delete(+c.dataset.i); if (selected.size === 1) { const r = rows[[...selected][0]]; const st = work[r.key]; const cu = st && st.mode === "custom"; document.querySelector(`input[name=rm][value=${cu ? "custom" : "formula"}]`).checked = true; const w = cu ? [st.start, st.end] : KZ.getValues(r.sh, null).win; if (w) { $("#rs").value = w[0]; $("#re").value = w[1]; } } }));
    }
    fill();
    $("#rf").oninput = (e) => { filter = e.target.value.trim().toLowerCase(); fill(); };
    $("#rall").onclick = () => { visible().forEach(([, i]) => selected.add(i)); fill(); };
    $("#rclear").onclick = () => { if (!selected.size) return toast("請先勾選要清除的列"); selected.forEach((i) => delete work[rows[i].key]); fill(); };
    $("#rapply").onclick = () => {
      if (!selected.size) return toast("請先勾選要編輯的列");
      const mode = document.querySelector("input[name=rm]:checked").value; let a, b;
      if (mode === "custom") { a = parseInt($("#rs").value, 10); b = parseInt($("#re").value, 10); if (!(a >= 1) || !(b >= a)) return alert("起點要 ≥ 1，而且終點不能小於起點！"); }
      const warns = [];
      selected.forEach((i) => { const r = rows[i]; if (mode === "custom") work[r.key] = { mode: "custom", start: a, end: b }; else delete work[r.key]; KZ.getValues(r.sh, work[r.key]).warn.forEach((w) => warns.push(`${r.f.info.filename}／${r.sh.name}：${w}`)); });
      fill(); if (warns.length) alert("以下工作表的範圍有問題，數值會留空：\n\n" + warns.slice(0, 12).join("\n") + (warns.length > 12 ? `\n...以及其他 ${warns.length - 12} 筆` : ""));
    };
    $("#rcancel").onclick = () => (root.innerHTML = "");
    $("#rsave").onclick = () => { S.range = work; if (!saveRange()) toast("瀏覽器不讓儲存，設定只在這次有效"); root.innerHTML = ""; render(); };
  }

  // ================= 日曆 =================
  function vCal(m) {
    if (needFiles(m)) return;
    const { map } = dateMap(); const { y, m: mo } = S.cal;
    const months = [...new Set(Object.keys(map).map((d) => d.slice(0, 7)))].sort().reverse();
    const first = new Date(y, mo - 1, 1), nd = new Date(y, mo, 0).getDate(), lead = first.getDay();
    let cells = ""; for (let i = 0; i < lead; i++) cells += `<div></div>`;
    for (let d = 1; d <= nd; d++) {
      const ds = `${y}-${String(mo).padStart(2, "0")}-${String(d).padStart(2, "0")}`; const fs = map[ds] || [];
      cells += `<div class="day ${fs.length ? "has" : ""} ${S.cal.day === ds ? "on" : ""}" data-d="${ds}"><b>${d}</b>${fs.slice(0, 2).map((f) => `<span>${esc(f.info.filename)}</span>`).join("")}${fs.length > 2 ? `<span>+${fs.length - 2}</span>` : ""}</div>`;
    }
    m.innerHTML = `<div class="card"><div class="row"><button id="pm">◀</button><h2 style="margin:0">${y} 年 ${mo} 月</h2><button id="nm">▶</button><button id="today">今天</button>
      <select id="jump"><option value="">跳到有資料的月份…</option>${months.map((x) => `<option value="${x}">${x.slice(0, 4)}年${+x.slice(5)}月（${Object.keys(map).filter((d) => d.startsWith(x)).length} 天）</option>`).join("")}</select></div>
      <div class="cal">${"日一二三四五六".split("").map((w) => `<div class="wd">${w}</div>`).join("")}${cells}</div></div>
      <div class="card" id="dayInfo"><span class="hint">點有資料（藍色）的日期，可看當天的檔案與項目。</span></div>`;
    const shift = (d) => { let mm = S.cal.m + d, yy = S.cal.y; if (mm < 1) { mm = 12; yy--; } if (mm > 12) { mm = 1; yy++; } S.cal.m = mm; S.cal.y = yy; render(); };
    $("#pm").onclick = () => shift(-1); $("#nm").onclick = () => shift(1);
    $("#today").onclick = () => { const t = new Date(); S.cal.y = t.getFullYear(); S.cal.m = t.getMonth() + 1; render(); };
    $("#jump").onchange = (e) => { if (e.target.value) { S.cal.y = +e.target.value.slice(0, 4); S.cal.m = +e.target.value.slice(5); render(); } };
    const show = async (ds) => {
      const fs = map[ds] || []; S.cal.day = ds; await ensureLoaded(fs);
      m.querySelectorAll(".day").forEach((c) => c.classList.toggle("on", c.dataset.d === ds));
      $("#dayInfo").innerHTML = `<h3>${ds}（${fs.length} 個 Excel）</h3>` + fs.map((f) => { const items = f.info.sheets.filter((s) => s.kind === "data").map((s) => s.name); const [t, h] = KZ.medianReading(f.info);
        return `<div style="margin-bottom:8px"><b>${esc(f.info.filename)}</b>　<span class="hint">共 ${items.length} 個項目${t ? `　🌡 ${t}°C　💧 ${h}%` : ""}</span><div class="hint">${esc(items.slice(0, 30).join("、"))}${items.length > 30 ? `…另有 ${items.length - 30} 項` : ""}</div></div>`; }).join("");
    };
    m.querySelectorAll(".day.has").forEach((c) => (c.onclick = () => show(c.dataset.d)));
    if (S.cal.day && map[S.cal.day]) show(S.cal.day);
  }

  // ================= 圖表 =================
  const SRC = [["rx", "Rx 電阻（自動判斷公式）"], ["a0", "A0 平均（自動判斷公式）"], ["regex", "自訂正則（比對公式文字）"], ["cell", "指定儲存格"]];
  const SRC_DEF = { rx: "", a0: "", regex: "^=\\d+\\*", cell: "I3" };
  const SRC_HINT = { rx: "依公式意思找 Rx，範圍沿用「取值範圍設定」。", a0: "依公式意思找 A0 平均，範圍沿用「取值範圍設定」。", regex: "比對公式文字，取第一個符合的格子（A~P 欄、1~30 列）。", cell: "每張工作表都讀這一格的值（例：I3、J2）。" };
  const Y_LABELS = { rx: "Rx 電阻 (Ω)", a0: "A0 平均 (ADC)", regex: "數值（正則取值）", cell: "數值（指定儲存格）" };
  const LAYOUTS = [["date_item", "x：日期　y：數值　數列：項目"], ["item_date", "x：項目　y：數值　數列：日期"], ["num_series", "x：項目中的數字（如30、40…）　數列：文字部分＋日期"]];
  const COLORS = ["#4C78A8", "#F58518", "#54A24B", "#E45756", "#72B7B2", "#B79A20", "#B279A2", "#FF9DA6", "#9D755D", "#7F7F7F", "#A0CBE8", "#FFBE7D", "#8CD17D", "#FF9D9A", "#86BCB6", "#F1CE63", "#D4A6C8", "#FABFD2", "#D7B5A6", "#BAB0AC"];
  const SYMS = ["circle", "square", "diamond", "triangle-up", "triangle-down", "cross", "x", "star"];

  function checks(id, list, sel, labelOf) {
    return `<div class="row"><button data-all="${id}">全選</button><button data-none="${id}">全不選</button></div><div class="checks" id="${id}">${list.map((x) => `<label><input type="checkbox" value="${esc(x)}" ${sel.has(x) ? "checked" : ""}> ${esc(labelOf ? labelOf(x) : x)}</label>`).join("")}</div>`;
  }
  function bindChecks(m, id, set) {
    const box = m.querySelector("#" + id);
    box.addEventListener("change", (e) => { e.target.checked ? set.add(e.target.value) : set.delete(e.target.value); });
    m.querySelector(`[data-all=${id}]`).onclick = () => box.querySelectorAll("input").forEach((i) => { i.checked = true; set.add(i.value); });
    m.querySelector(`[data-none=${id}]`).onclick = () => box.querySelectorAll("input").forEach((i) => { i.checked = false; set.delete(i.value); });
  }
  function computePoints() {
    const c = S.chart; const dates = [...c.dates].sort(), items = c.items;
    if (!dates.length || !items.size) { alert("請至少選一個日期和一個項目！"); return null; }
    if (c.source === "regex") { try { new RegExp(c.param); } catch (e) { alert("正則表達式錯誤：\n" + e.message); return null; } }
    if (c.source === "cell" && !KZ.coordToIndex(c.param)) { alert("請輸入像 I3、J2 這樣的儲存格位置！"); return null; }
    return KZ.buildPoints(entriesFor(dates), S.range, nameOf(), items, c.source, c.param);
  }
  function showWarns(warns) { const u = [...new Set(warns)]; if (u.length) alert("以下工作表的範圍有問題，數值已留空：\n\n" + u.slice(0, 12).join("\n") + (u.length > 12 ? `\n...以及其他 ${u.length - 12} 筆` : "")); }

  function vChart(m) {
    if (needFiles(m)) return;
    const c = S.chart; if (c.param === "" && (c.source === "regex" || c.source === "cell")) c.param = SRC_DEF[c.source];
    const { map } = dateMap(); const dates = Object.keys(map).sort(), items = itemNames();
    m.innerHTML = `<div class="grid2"><div class="card" id="side">
      <div class="row"><button class="primary" id="draw">📈 畫圖</button><button id="expPts">匯出圖上數據</button><button id="expRep">📤 輸出整理報表</button></div>
      <div class="row"><button id="loadSel">📥 讀取勾選日期的檔案</button></div><div class="hint" id="lazyHint"></div>
      <h3>軸組合</h3><select id="layout">${LAYOUTS.map(([k, t]) => `<option value="${k}" ${c.layout === k ? "selected" : ""}>${t}</option>`).join("")}</select>
      <h3 style="margin-top:10px">圖型</h3><div class="row">${[["scatter", "散佈圖"], ["line", "折線圖"], ["bar", "長條圖"]].map(([k, t]) => `<label><input type="radio" name="ct" value="${k}" ${c.ctype === k ? "checked" : ""}> ${t}</label>`).join("")}</div>
      <label><input type="checkbox" id="conn" ${c.connect ? "checked" : ""}> 折線圖把各點連起來</label>
      <h3 style="margin-top:10px">y 軸取值方式</h3><select id="src">${SRC.map(([k, t]) => `<option value="${k}" ${c.source === k ? "selected" : ""}>${t}</option>`).join("")}</select>
      <input type="text" id="param" value="${esc(c.param)}" ${c.source === "regex" || c.source === "cell" ? "" : "disabled"} style="width:100%;margin-top:4px"><div class="hint" id="srcHint">${SRC_HINT[c.source]}</div>
      <label style="display:block;margin:8px 0"><input type="checkbox" id="usemap" ${c.useMap ? "checked" : ""}> 套用項目合併／順序（設定分頁）</label>
      <h3>日期</h3>${checks("cdates", dates, c.dates, (d) => `${d}（${map[d].length} 個檔案）`)}
      <h3 style="margin-top:8px">項目</h3>${checks("citems", items, c.items)}</div>
      <div class="card"><div id="plot"><div class="hint" style="padding:30px">設定好之後按「畫圖」。</div></div><div class="hint" id="chartMsg"></div></div></div>`;
    $("#layout").onchange = (e) => (c.layout = e.target.value);
    m.querySelectorAll("input[name=ct]").forEach((r) => (r.onchange = () => (c.ctype = r.value)));
    $("#conn").onchange = (e) => (c.connect = e.target.checked);
    $("#src").onchange = (e) => { c.source = e.target.value; c.param = SRC_DEF[c.source]; $("#param").value = c.param; $("#param").disabled = !(c.source === "regex" || c.source === "cell"); $("#srcHint").textContent = SRC_HINT[c.source]; };
    $("#param").oninput = (e) => (c.param = e.target.value.trim());
    $("#usemap").onchange = (e) => { c.useMap = e.target.checked; ensureSelections(true); render(); };
    bindChecks(m, "cdates", c.dates); bindChecks(m, "citems", c.items);
    m.querySelector("#cdates").addEventListener("change", updLazyHint); m.querySelectorAll("[data-all=cdates],[data-none=cdates]").forEach((b) => b.addEventListener("click", updLazyHint));
    $("#draw").onclick = draw;
    $("#loadSel").onclick = async () => { await loadSelected(); };
    updLazyHint();
    $("#expPts").onclick = () => { if (!c.last.length) return toast("請先畫一張圖，再匯出圖上的數據。"); download("圖上數據.csv", csvText([["日期", "檔案", "項目", "工作表", "數值"], ...c.last.map((p) => [p.date, p.file, p.item, p.sheet, p.value])]), "text/csv"); };
    $("#expRep").onclick = exportReport;
  }
  function selectedFiles() { const { map } = dateMap(); return [...S.chart.dates].flatMap((d) => map[d] || []); }
  function updLazyHint() {
    const h = $("#lazyHint"); if (!h) return; const n = selectedFiles().filter((f) => f.info.lazy).length;
    h.textContent = n ? `勾選的日期中有 ${n} 個檔案還沒讀取；按「畫圖」會自動讀取，項目清單讀取後才完整。` : "";
  }
  async function loadSelected() {
    const todo = selectedFiles().filter((f) => f.info.lazy); if (!todo.length) return;
    await ensureLoaded(todo);
    const box = $("#citems");
    if (box) box.innerHTML = itemNames().map((x) => `<label><input type="checkbox" value="${esc(x)}" ${S.chart.items.has(x) ? "checked" : ""}> ${esc(x)}</label>`).join("");
    updLazyHint();
  }
  async function draw() {
    const c = S.chart; await loadSelected(); const r = computePoints(); if (!r) return; c.last = r.points;
    const { series, cats, skipped } = KZ.prepareSeries(r.points, c.layout, itemNames());
    const total = [...series.values()].reduce((s, v) => s + v.length, 0);
    const missing = [...series.values()].reduce((s, v) => s + v.filter(([, y]) => y == null).length, 0);
    let msg = `共 ${total} 個點`; if (missing) msg += `，其中 ${missing} 個沒有數值（圖上留空）`; if (skipped) msg += `；${skipped} 個項目名稱沒有數字（已略過）`; if (r.conflicts.length) msg += `；${r.conflicts.length} 個項目有重複數據（採用第一個）`;
    $("#chartMsg").textContent = msg;
    if (total - missing <= 0) { $("#plot").innerHTML = `<div class="hint" style="padding:30px">沒有可以畫的數據。</div>`; showWarns(r.warns); return; }
    const years = new Set(cats.map((x) => String(x).slice(0, 4)));
    const catText = cats.map((x) => (c.layout === "date_item" ? (years.size === 1 ? x.slice(5) : x) : c.layout === "num_series" ? String(+x) : String(x)));
    const textOf = new Map(cats.map((x, i) => [x, catText[i]]));
    const traces = []; let si = 0; const yl = Y_LABELS[c.source];
    const hov = `<b>%{fullData.name}</b><br>%{x}<br>${yl}：%{y:.4f}<extra></extra>`;
    for (const [label, pts0] of series) {
      const col = COLORS[si % COLORS.length];
      if (c.ctype === "bar") { const good = pts0.filter(([, y]) => y != null); traces.push({ type: "bar", name: label, x: good.map(([x]) => textOf.get(x)), y: good.map(([, y]) => y), marker: { color: col }, hovertemplate: hov }); }
      else {
        let pts = pts0; if (c.layout === "num_series") pts = [...pts0].sort((a, b) => a[0] - b[0]);
        traces.push({ type: "scatter", name: label, mode: c.ctype === "line" && c.connect ? "lines+markers" : "markers", connectgaps: false,
          x: pts.map(([x]) => (c.layout === "item_date" ? textOf.get(x) : x)), y: pts.map(([, y]) => y), line: { color: col, width: 2.5 },
          marker: { color: col, size: 9, symbol: SYMS[si % SYMS.length] }, hovertemplate: hov });
      }
      si++;
    }
    const cs = getComputedStyle(document.documentElement); const fg = cs.getPropertyValue("--fg").trim(), grid = cs.getPropertyValue("--grid").trim(), bg = cs.getPropertyValue("--plot").trim();
    const xt = { date_item: "日期", item_date: "項目", num_series: "項目中的數字" }[c.layout];
    const layout = { paper_bgcolor: bg, plot_bgcolor: bg, font: { color: fg, size: 14 }, hovermode: "closest", barmode: "group", margin: { l: 70, r: 20, t: 30, b: 60 },
      xaxis: { title: xt, gridcolor: grid, linecolor: grid, zeroline: false }, yaxis: { title: yl, gridcolor: grid, linecolor: grid, zeroline: false },
      legend: { title: { text: "點圖例開關（雙擊只看單一項）" } } };
    if (c.ctype === "bar" || c.layout === "item_date") { layout.xaxis.type = "category"; layout.xaxis.categoryorder = "array"; layout.xaxis.categoryarray = catText; }
    else if (c.layout === "date_item") { layout.xaxis.type = "date"; if (cats.length <= 14) { layout.xaxis.tickmode = "array"; layout.xaxis.tickvals = cats; layout.xaxis.ticktext = catText; } }
    $("#plot").innerHTML = "";
    Plotly.newPlot("plot", traces, layout, { responsive: true, displaylogo: false, toImageButtonOptions: { format: "png", scale: 2 } });
    showWarns(r.warns);
  }
  async function exportReport() {
    const c = S.chart; await loadSelected(); const r = computePoints(); if (!r) return;
    const order = new Map(itemNames().map((n, i) => [n, i])); const points = [...r.points].sort((a, b) => ((order.get(a.item) ?? 1e6) - (order.get(b.item) ?? 1e6)) || a.date.localeCompare(b.date) || a.file.localeCompare(b.file));
    const dates = [...c.dates].sort(), mat = {};
    for (const p of points) { const row = (mat[p.item] = mat[p.item] || {}); if (p.value != null && row[p.date] == null) row[p.date] = p.value; else if (!(p.date in row)) row[p.date] = null; }
    const itemsOrdered = itemNames().filter((i) => c.items.has(i) && mat[i]);
    downloadXlsx("整理報表.xlsx", [["矩陣（項目×日期）", [["項目", ...dates], ...itemsOrdered.map((i) => [i, ...dates.map((d) => mat[i][d] ?? "")])]],
      ["長表", [["日期", "檔案", "項目", "工作表", Y_LABELS[c.source]], ...points.map((p) => [p.date, p.file, p.item, p.sheet, p.value ?? ""])]]]);
    toast(`已輸出 ${points.length} 筆資料` + (r.conflicts.length ? `（${r.conflicts.length} 個項目重複數據，矩陣採用第一個）` : "")); showWarns(r.warns);
  }

  // ================= 趨勢比較 =================
  let trendRows = [];
  function vTrend(m) {
    if (needFiles(m)) return;
    const { map } = dateMap(); const dates = Object.keys(map).sort(), items = itemNames();
    m.innerHTML = `<div class="card"><div class="row"><label>項目 <select id="tItem"><option>全部項目</option>${items.map((i) => `<option ${S.trend.item === i ? "selected" : ""}>${esc(i)}</option>`).join("")}</select></label>
      <label>基準日期 <select id="tBase">${dates.map((d) => `<option ${S.trend.base === d ? "selected" : ""}>${d}</option>`).join("")}</select></label><button id="tExp">匯出這張表</button></div>
      <div class="hint">用目前的取值範圍算出各日期的 Rx，並和「基準日期」比較。變化% ＝（Rx − 基準 Rx）÷ 基準 Rx × 100。</div><div class="tablewrap" style="margin-top:8px"><table id="tt"></table></div><div class="hint" id="tMsg"></div></div>`;
    const upd = () => {
      S.trend.item = $("#tItem").value; S.trend.base = $("#tBase").value;
      const wanted = S.trend.item === "全部項目" ? new Set(items) : new Set([S.trend.item]);
      const { points } = KZ.buildPoints(entriesFor(dates), S.range, nameOf(), wanted, "rx", "");
      const basev = {}; for (const p of points) if (p.date === S.trend.base && p.value != null && !(p.item in basev)) basev[p.item] = p.value;
      const order = new Map(items.map((n, i) => [n, i])); points.sort((a, b) => ((order.get(a.item) ?? 1e6) - (order.get(b.item) ?? 1e6)) || a.date.localeCompare(b.date) || a.file.localeCompare(b.file));
      trendRows = []; const nobase = new Set(); let html = `<tr><th>項目</th><th>日期</th><th>檔案</th><th>Rx</th><th>與基準差</th><th>變化 %</th></tr>`;
      for (const p of points) { const v = p.value, b = basev[p.item]; let diff = "", pct = "", cls = "";
        if (v == null) cls = "none"; else if (b == null) nobase.add(p.item); else { diff = (v - b >= 0 ? "+" : "") + (v - b).toFixed(3); pct = b !== 0 ? ((v - b) / b * 100 >= 0 ? "+" : "") + ((v - b) / b * 100).toFixed(2) : ""; if (p.date === S.trend.base) cls = "base"; }
        const row = [p.item, p.date, p.file, v == null ? "" : v.toFixed(3), diff, pct]; trendRows.push(row);
        html += `<tr class="${cls}">${row.map((x) => `<td>${esc(x)}</td>`).join("")}</tr>`; }
      $("#tt").innerHTML = html; $("#tMsg").textContent = `共 ${points.length} 筆。藍色＝基準日期；灰色＝沒有數值。` + (nobase.size ? `　${nobase.size} 個項目在基準日期沒有數值，無法比較。` : "");
    };
    $("#tItem").onchange = upd; $("#tBase").onchange = upd;
    $("#tExp").onclick = () => { if (!trendRows.length) return toast("目前沒有可匯出的資料。"); download("趨勢比較表.csv", csvText([["項目", "日期", "檔案", "Rx", "與基準差", "變化%"], ...trendRows]), "text/csv"); };
    upd();
  }

  // ================= 概況 =================
  function vOver(m) {
    if (needFiles(m)) return;
    const { map, undated } = dateMap(); const dates = Object.keys(map).sort(); let nSheets = 0; const fileRows = [];
    for (const d of dates) for (const f of map[d]) { const ds = f.info.sheets.filter((s) => s.kind === "data"); nSheets += ds.length;
      const bad = ds.filter((s) => { const v = KZ.getValues(s, S.range[KZ.rangeKey(f.info.path, s.name)]); return v.rx == null && v.a0 == null; }).map((s) => s.name + (KZ.getValues(s, S.range[KZ.rangeKey(f.info.path, s.name)]).warn.length ? "(範圍有問題)" : ""));
      const [t, h] = KZ.medianReading(f.info); fileRows.push([d, f.info.filename, ds.length, ds.length - bad.length, bad.join("、"), t, h]); }
    const names = new Set(itemNames()); const nf = nameOf();
    const { points } = KZ.buildPoints(dates.flatMap((d) => map[d].map((f) => ({ info: f.info, date: d }))), S.range, nf, names, "rx", "");
    const per = {}; for (const p of points) (per[p.item] = per[p.item] || []).push([p.date, p.value]);
    const itemRows = Object.keys(per).sort(natCmp).map((it) => { const all = per[it], vals = all.map((x) => x[1]).filter((v) => v != null); let odd = "", warn = false;
      if (!vals.length) return [[it, all.length, "", "", "", "", all.length, ""], false];
      const mean = KZ.mean(vals), sd = KZ.stdev(vals);
      if (vals.length >= 4 && sd > 0) { const bad = all.filter(([, v]) => v != null && Math.abs(v - mean) > 3 * sd).map(([d, v]) => `${d.slice(5)}（${v.toFixed(3)}）`); if (bad.length) { odd = `${bad.length} 筆：` + bad.join("、"); warn = true; } }
      else if (vals.length < 4) odd = "數據少於 4 筆，不判斷";
      return [[it, all.length, mean.toFixed(3), sd.toFixed(3), Math.min(...vals).toFixed(3), Math.max(...vals).toFixed(3), all.length - vals.length, odd], warn]; });
    let lines = `共 ${S.files.length} 個 Excel、${nSheets} 個數據工作表、${Object.keys(per).length} 個項目。`;
    if (dates.length) { const d0 = new Date(dates[0]), d1 = new Date(dates[dates.length - 1]); const total = Math.round((d1 - d0) / 864e5) + 1; lines += `<br>日期範圍：${dates[0]} ～ ${dates[dates.length - 1]}，其中 ${dates.length} 天有資料、${total - dates.length} 天沒有。`; }
    if (undated.length) lines += `<br>另有 ${undated.length} 個檔案沒有日期或讀取失敗（見「檔案」分頁）。`;
    const tbl = (h, rows) => `<div class="tablewrap"><table><tr>${h.map((x) => `<th>${x}</th>`).join("")}</tr>${rows.map(([r, w]) => `<tr class="${w ? "bad" : ""}">${r.map((x) => `<td>${esc(x)}</td>`).join("")}</tr>`).join("")}</table></div>`;
    m.innerHTML = `<div class="card">${lines}</div><div class="card"><h3>每個 Excel</h3>${tbl(["日期", "檔案", "數據項目", "有數值", "沒有數值的工作表", "溫度中位數(°C)", "濕度中位數(%)"], fileRows.map((r) => [r, false]))}</div>
      <div class="card"><h3>每個項目的 Rx 統計（依目前取值範圍設定）</h3>${tbl(["項目", "出現次數", "平均 Rx", "標準差", "最小", "最大", "沒有數值次數", "疑似異常（偏離平均 >3 倍標準差）"], itemRows)}</div>`;
  }

  // ================= 數據整理（步驟一～三）=================
  function vOrg(m) {
    if (needFiles(m)) return;
    const o = S.org; const steps = `<div class="steps">${["1 選擇模式", "2 管理項目", "3 計算並匯出"].map((t, i) => `<span class="${o.step === i + 1 ? "on" : ""}">${t}</span>`).join("")}</div>`;
    if (o.step === 1) {
      const usable = S.files.filter((f) => !f.info.error && fileDate(f));
      m.innerHTML = `<div class="card"><h2>【數據整理】步驟一：選擇模式與確認檔案</h2>${steps}
        <div class="row" style="display:block"><label style="display:block"><input type="radio" name="om" value="RESISTOR" ${o.mode === "RESISTOR" ? "checked" : ""}> 1. 電阻模式（取 Rx）</label>
        <label style="display:block"><input type="radio" name="om" value="AVERAGE" ${o.mode === "AVERAGE" ? "checked" : ""}> 2. 平均值模式（取 A0 平均）</label></div>
        <p class="hint">會使用「檔案」分頁已加入、且有日期的 ${usable.length} 個檔案（沒日期或讀取失敗的不會列入）。需要增減檔案或調整範圍，請回「檔案」分頁。</p>
        <div class="row"><button id="g1">前往檔案分頁</button><button id="gr">⚙ 取值範圍設定</button><button class="primary" id="n1">下一步（管理與排序項目）</button></div></div>`;
      m.querySelectorAll("input[name=om]").forEach((r) => (r.onchange = () => (o.mode = r.value)));
      $("#g1").onclick = () => go("files"); $("#gr").onclick = openRange;
      $("#n1").onclick = async () => { if (!usable.length) return alert("請至少加入一個有日期的 Excel 檔案才能進行下一步！"); await loadAllLazy(); initItems(); o.step = 2; render(); };
    } else if (o.step === 2) {
      const keys = Object.keys(S.items);
      m.innerHTML = `<div class="card"><h2>【數據整理】步驟二：管理項目順序、合併與刪除工作表</h2>${steps}
        <div class="hint">勾選項目後，可上下移動、合併或刪除。設定會自動儲存在這個瀏覽器（也可在「設定」分頁備份）。</div>
        <div class="row"><button id="up">⬆ 往上移動</button><button id="dn">⬇ 往下移動</button><button id="mg">🔗 合併選取項目</button><button id="dl">❌ 刪除選取項目</button><button id="rs">重設為全部工作表</button></div>
        <div class="list" id="ilist">${keys.map((k, i) => `<label><input type="checkbox" data-k="${esc(k)}"> <b>${esc(k)}</b>${S.items[k].length > 1 || S.items[k][0] !== k ? `<span class="hint">　← ${esc(S.items[k].join("、"))}</span>` : ""}</label>`).join("") || `<div class="hint" style="padding:10px">目前沒有項目</div>`}</div>
        <div class="row" style="justify-content:space-between"><button id="b2">上一步</button><button class="primary" id="n2">下一步（開始計算並輸出）</button></div></div>`;
      const picked = () => [...m.querySelectorAll("#ilist input:checked")].map((i) => i.dataset.k);
      const reorder = (keysArr) => { const n = {}; keysArr.forEach((k) => (n[k] = S.items[k])); S.items = n; saveItems(); };
      $("#up").onclick = () => { const p = picked(); if (!p.length) return toast("請先選取要移動的項目！"); const a = Object.keys(S.items); for (const k of p) { const i = a.indexOf(k); if (i > 0 && !p.includes(a[i - 1])) [a[i - 1], a[i]] = [a[i], a[i - 1]]; } reorder(a); render(); keepPicked(p); };
      $("#dn").onclick = () => { const p = picked(); if (!p.length) return toast("請先選取要移動的項目！"); const a = Object.keys(S.items); for (const k of [...p].reverse()) { const i = a.indexOf(k); if (i < a.length - 1 && !p.includes(a[i + 1])) [a[i + 1], a[i]] = [a[i], a[i + 1]]; } reorder(a); render(); keepPicked(p); };
      $("#dl").onclick = () => { const p = picked(); if (!p.length) return toast("請先選取要刪除的項目！"); if (p.length === keys.length && !confirm("你正準備刪除所有的項目！確定要清空嗎？")) return; p.forEach((k) => delete S.items[k]); saveItems(); render(); toast("已刪除選取的項目"); };
      $("#mg").onclick = () => { const p = picked(); if (p.length < 2) return toast("請至少選取兩個以上的項目進行合併！"); const name = prompt(`要合併：${p.join("、")}\n\n請輸入其中一個作為最終的代表名稱：`, p[0]); if (name == null) return; if (!p.includes(name)) return alert("代表名稱必須是被選取項目其中之一！"); const n = {}; const combined = p.flatMap((k) => S.items[k]);
        for (const k of Object.keys(S.items)) { if (!p.includes(k)) n[k] = S.items[k]; else if (k === p[0]) n[name] = combined; } S.items = n; saveItems(); render(); toast("已合併，代表名稱：" + name); };
      $("#rs").onclick = () => { if (confirm("要重設為所有工作表（各自一項）嗎？目前的合併與排序會被覆蓋。")) { S.items = {}; initItems(); render(); } };
      $("#b2").onclick = () => { o.step = 1; render(); };
      $("#n2").onclick = () => { if (!Object.keys(S.items).length) return alert("目前沒有任何有效的項目可供輸出！"); o.step = 3; render(); };
      function keepPicked(p) { m.querySelectorAll("#ilist input").forEach((i) => (i.checked = p.includes(i.dataset.k))); }
    } else {
      m.innerHTML = `<div class="card"><h2>【數據整理】步驟三：計算與矩陣匯出</h2>${steps}
        <p>目前模式：【${o.mode === "RESISTOR" ? "電阻模式（Rx）" : "平均值模式（A0）"}】。請選匯出格式，再按「開始計算並儲存」。</p>
        <div class="row" style="display:block">${[["xlsx", "Excel 試算表 (*.xlsx)"], ["csv", "CSV 純文字表格 (*.csv)"], ["md", "Markdown 表格 (*.md)"]].map(([k, t]) => `<label style="display:block"><input type="radio" name="of" value="${k}" ${o.fmt === k ? "checked" : ""}> ${t}</label>`).join("")}</div>
        <div class="row"><button id="b3">上一步</button><button class="primary" id="run">開始計算並儲存</button></div></div>`;
      m.querySelectorAll("input[name=of]").forEach((r) => (r.onchange = () => (o.fmt = r.value)));
      $("#b3").onclick = () => { o.step = 2; render(); }; $("#run").onclick = runOrganize;
    }
  }
  function initItems() {
    if (Object.keys(S.items).length) return;
    const all = new Set(); for (const f of S.files) if (!f.info.error) f.info.sheets.forEach((s) => all.add(s.name));
    [...all].sort().forEach((n) => (S.items[n] = [n])); saveItems();
  }
  function runOrganize() {
    const o = S.org; const source = o.mode === "RESISTOR" ? "rx" : "a0"; const matrix = {}, conflicts = [], warns = [];
    for (const f of S.files) {
      const date = fileDate(f); if (!date) continue;
      if (f.info.error) return alert(`處理檔案 ${f.info.filename} 時發生錯誤：\n${f.info.error}`);
      const col = date.replace(/-/g, "/"); matrix[col] = matrix[col] || {};
      const by = new Map(f.info.sheets.map((s) => [s.name, s]));
      for (const [fin, raws] of Object.entries(S.items)) {
        const got = [];
        for (const sn of raws) { const sh = by.get(sn); if (!sh) continue; const v = KZ.getValues(sh, S.range[KZ.rangeKey(f.info.path, sn)]); v.warn.forEach((w) => warns.push(`${f.info.filename}／${sn}：${w}`)); if (v[source] != null) got.push([sn, v[source]]); }
        if (got.length) { if (got.length > 1) conflicts.push(`日期: ${col} | 檔案: ${f.info.filename} | 項目 '${fin}' 偵測到多筆重複數據 (${got.map((x) => x[0]).join(", ")})，已依規則採用代表項目數據。`); matrix[col][fin] = got[0][1]; }
        else matrix[col][fin] = "";
      }
    }
    const cols = Object.keys(matrix).sort(); const head = ["項目", ...cols]; const rows = Object.keys(S.items).map((k) => [k, ...cols.map((c) => (matrix[c][k] == null ? "" : matrix[c][k]))]);
    if (o.fmt === "xlsx") downloadXlsx("數據整理.xlsx", [["Sheet1", [head, ...rows]]]);
    else if (o.fmt === "csv") download("數據整理.csv", csvText([head, ...rows]), "text/csv");
    else download("數據整理.md", [`| ${head.join(" | ")} |`, `| ${head.map(() => "---").join(" | ")} |`, ...rows.map((r) => `| ${r.join(" | ")} |`)].join("\n"), "text/markdown");
    saveItems();
    const u = [...new Set(warns)];
    if (u.length) alert("以下工作表的範圍有問題，數值已留空：\n\n" + u.slice(0, 12).join("\n") + (u.length > 12 ? `\n...以及其他 ${u.length - 12} 筆` : ""));
    if (conflicts.length) alert("資料已成功計算與匯出。\n但發現以下項目有重複數據碰撞：\n\n" + conflicts.slice(0, 10).join("\n") + (conflicts.length > 10 ? `\n...以及其他 ${conflicts.length - 10} 筆重複記錄。` : ""));
    else toast("資料已成功排序、合併、輸出（日期格式 YYYY/MM/DD）");
  }

  // ================= 設定（備份／還原）=================
  function vSet(m) {
    m.innerHTML = `<div class="card"><h2>設定備份與還原</h2>
      <p class="hint">取值範圍與項目合併／順序存在這個瀏覽器裡（localStorage）。換電腦、換瀏覽器或清除瀏覽資料就會消失，所以請定期備份。</p>
      <div class="row"><button class="primary" id="bk">匯出全部設定（備份）</button><label class="btn">匯入備份<input type="file" id="rb" accept=".json" hidden></label></div>
      <h3 style="margin-top:14px">只匯入 / 匯出原本電腦版的 setting.json（項目合併／順序）</h3>
      <div class="row"><button id="ex">匯出 setting.json</button><label class="btn">匯入 setting.json<input type="file" id="imp" accept=".json" hidden></label></div>
      <p class="hint">注意：取值範圍的鍵值在電腦版是檔案的絕對路徑，網頁版是資料夾相對路徑，兩邊不能直接互通；只有項目設定（setting.json）可以互通。</p>
      <p class="hint">目前已存：${Object.keys(S.range).length} 組取值範圍、${Object.keys(S.items).length} 個項目。</p>
      <div class="row"><button id="clr">清除全部設定</button></div></div>`;
    $("#bk").onclick = () => download("科展工具包設定備份.json", JSON.stringify({ v: 1, range: S.range, items: S.items }, null, 2), "application/json");
    const readJson = (file, cb) => { const r = new FileReader(); r.onload = () => { try { cb(JSON.parse(r.result)); } catch (e) { alert("這不是有效的 JSON 檔案：" + e.message); } }; r.readAsText(file, "utf-8"); };
    const okItems = (d) => d && typeof d === "object" && !Array.isArray(d) && Object.values(d).every((v) => Array.isArray(v));
    $("#rb").onchange = (e) => e.target.files[0] && readJson(e.target.files[0], (d) => { if (!d || typeof d.range !== "object" || !okItems(d.items)) return alert("備份檔格式不對。"); S.range = d.range; S.items = d.items; saveRange(); saveItems(); ensureSelections(true); toast("已還原設定"); render(); });
    $("#ex").onclick = () => download("setting.json", JSON.stringify(S.items, null, 4), "application/json");
    $("#imp").onchange = (e) => e.target.files[0] && readJson(e.target.files[0], (d) => { if (!okItems(d) || !Object.keys(d).length) return alert("setting.json 格式不對或是空的。"); if (Object.keys(S.items).length && !confirm("目前的項目設定會被覆蓋，確定嗎？")) return; S.items = d; saveItems(); ensureSelections(true); toast("已匯入項目設定"); render(); });
    $("#clr").onclick = () => { if (confirm("確定清除全部取值範圍與項目設定嗎？（無法復原，建議先備份）")) { S.range = {}; S.items = {}; saveRange(); saveItems(); ensureSelections(true); render(); } };
  }

  // ================= 啟動 =================
  $("#tabs").addEventListener("click", (e) => { const b = e.target.closest("button[data-t]"); if (b) go(b.dataset.t); });
  const applyTheme = (t) => { document.documentElement.dataset.theme = t; LS.set("kz_theme", t); };
  applyTheme(LS.get("kz_theme", matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light"));
  $("#btnTheme").onclick = () => { applyTheme(document.documentElement.dataset.theme === "dark" ? "light" : "dark"); render(); };
  refreshStatus(); render();
  window.__KZ_STATE = S; // 方便除錯
})();
