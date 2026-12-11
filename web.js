// Web 版の土台：ブラウザの中で Python（Pyodide）を動かし，PC 版と同じ処理を呼ぶ．
// 端末内の保存（IndexedDB），Google ログイン，Drive との同期もここで受け持つ．
(function () {
  "use strict";
  const CFG = Object.assign({ clientId: "", folderName: "スケジュール演算（Web版）" }, window.APP_CONFIG || {});
  const PY_FILES = ["schedule_app.py", "data_store.py", "schedule_gui.py", "web_bridge.py"];
  const MUTATING = new Set(["/api/sheet/apply", "/api/row/save", "/api/row/delete", "/api/task/done", "/api/toggl/commit", "/api/pc/import"]);
  const FRESH = new Set(["/api/row/save", "/api/toggl/commit"]);   // 新しい ID を作りうる操作
  const SCOPE = "https://www.googleapis.com/auth/drive.file";
  const DRIVE = "https://www.googleapis.com/drive/v3";
  const UPLOAD = "https://www.googleapis.com/upload/drive/v3";
  const APP_PROP = "scheduleWebApp";
  const S = window.SyncCore;

  // ---------------------------------------------------------------- 端末内の保存
  const idb = {
    db: null,
    open() {
      if (this.db) return Promise.resolve(this.db);
      return new Promise((res, rej) => {
        const q = indexedDB.open("schedule-web", 1);
        q.onupgradeneeded = () => q.result.createObjectStore("kv");
        q.onsuccess = () => { this.db = q.result; res(this.db); };
        q.onerror = () => rej(q.error);
      });
    },
    async get(k) {
      const db = await this.open();
      return new Promise((res, rej) => {
        const q = db.transaction("kv").objectStore("kv").get(k);
        q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error);
      });
    },
    async set(k, v) {
      const db = await this.open();
      return new Promise((res, rej) => {
        const tx = db.transaction("kv", "readwrite");
        tx.objectStore("kv").put(v, k);
        tx.oncomplete = () => res(); tx.onerror = () => rej(tx.error);
      });
    },
  };

  let STATE = null;
  let REV = 0;
  async function saveState() { await idb.set("state", STATE); }

  // ---------------------------------------------------------------- Python
  let py = null, W = null;
  async function startPython() {
    const load = window.__loadPyodideForTest ||
      (async () => (await import("./pyodide/pyodide.mjs")).loadPyodide({ indexURL: new URL("./pyodide/", location.href).href }));
    py = await load();
    py.FS.mkdirTree("/app");
    for (const f of PY_FILES) {
      const r = await fetch("py/" + f);
      if (!r.ok) throw new Error("py/" + f + " を読めません");
      py.FS.writeFile("/app/" + f, await r.text());
    }
    py.runPython("import sys\nsys.path.insert(0, '/app')\nimport web_bridge");
    W = py.pyimport("web_bridge");
    W.init(JSON.stringify(STATE.settings.v || {}));
    W.load(JSON.stringify(S.toDump(STATE)));
  }

  function pushToPython() {
    W.set_settings(JSON.stringify(STATE.settings.v || {}));
    W.load(JSON.stringify(S.toDump(STATE)));
  }

  const paint = () => new Promise(r => setTimeout(r, 20));

  // 画面（PC 版と同じ画面）からの呼び出し．PC 版の fetch("/api/...") の代わり．
  async function api(path, body, raw, headers) {
    await READY;
    await paint();
    let out;
    if (path === "/api/sheet/preview") {
      let name = (headers && headers["X-Filename"]) || "planner.xlsx";
      try { name = decodeURIComponent(escape(name)); } catch (e) { /* そのまま */ }
      const bytes = py.toPy(new Uint8Array(body));
      try { out = W.call(path, "null", bytes, name); } finally { bytes.destroy(); }
    } else {
      out = W.call(path, JSON.stringify(body === undefined ? null : body));
    }
    const j = JSON.parse(out);
    if (j.error) throw new Error(j.error);
    const p = path.split("?")[0];
    if (p === "/api/pc/import" && j.settings) {
      STATE.settings = { v: j.settings, t: Date.now() };
      STATE.dirty = true;
      W.set_settings(JSON.stringify(j.settings));
    }
    if (MUTATING.has(p)) await afterChange(FRESH.has(p));
    return j;
  }

  async function afterChange(fresh) {
    const changed = S.absorb(STATE, JSON.parse(W.dump()), Date.now(), { fresh: fresh });
    if (changed || STATE.dirty) {
      REV++;
      await saveState();
      updateBadge();
      scheduleSync(1500);
    }
  }

  async function calendarHtml() { await READY; await paint(); return W.calendar(); }
  async function mobileData() { await READY; await paint(); return JSON.parse(W.mobile()); }

  // ---------------------------------------------------------------- Google ログイン（リダイレクト方式）
  function redirectUri() { return location.origin + location.pathname.replace(/index\.html$/, ""); }

  const auth = {
    token() {
      try {
        const t = JSON.parse(localStorage.getItem("gtoken") || "null");
        return t && t.exp > Date.now() + 60000 ? t.at : null;
      } catch (e) { return null; }
    },
    clear() { localStorage.removeItem("gtoken"); },
    login(silent) {
      if (!CFG.clientId) { setSync("error", "config.js に OAuth クライアント ID が入っていません．"); return; }
      const st = Math.random().toString(36).slice(2) + Date.now().toString(36);
      localStorage.setItem("oauthState", st);
      localStorage.setItem("lastLoginTry", String(Date.now()));
      const p = new URLSearchParams({
        client_id: CFG.clientId, redirect_uri: redirectUri(), response_type: "token",
        scope: SCOPE, include_granted_scopes: "true", state: st,
      });
      if (silent) p.set("prompt", "none");
      const hint = STATE && STATE.account && STATE.account.email;
      if (hint) p.set("login_hint", hint);
      location.href = "https://accounts.google.com/o/oauth2/v2/auth?" + p.toString();
    },
    // Google から戻ってきたとき（URL の # 以降）を読む．戻り値: "ok" / エラー名 / null
    handleRedirect() {
      const h = location.hash.replace(/^#/, "");
      if (!/(^|&)(access_token|error)=/.test(h)) return null;
      const q = new URLSearchParams(h);
      history.replaceState(null, "", redirectUri());
      const want = localStorage.getItem("oauthState");
      localStorage.removeItem("oauthState");
      if (!want || q.get("state") !== want) return "state_mismatch";
      if (q.get("error")) return q.get("error");
      const at = q.get("access_token"), exp = parseInt(q.get("expires_in") || "3600", 10);
      if (!at) return "no_token";
      localStorage.setItem("gtoken", JSON.stringify({ at: at, exp: Date.now() + exp * 1000 }));
      localStorage.setItem("everLoggedIn", "1");
      return "ok";
    },
  };

  class AuthError extends Error {}

  async function gfetch(url, opt) {
    const tok = auth.token();
    if (!tok) throw new AuthError("ログインが必要です");
    opt = Object.assign({}, opt || {});
    opt.headers = Object.assign({ Authorization: "Bearer " + tok }, opt.headers || {});
    const r = await fetch(url, opt);
    if (r.status === 401) { auth.clear(); throw new AuthError("ログインの期限が切れました"); }
    if (!r.ok) {
      let msg = r.status + " " + r.statusText;
      try { const j = await r.json(); if (j.error && j.error.message) msg = j.error.message; } catch (e) { /* 本文なし */ }
      throw new Error("Google Drive：" + msg);
    }
    return r;
  }

  // ---------------------------------------------------------------- Drive
  async function findOne(q) {
    const u = DRIVE + "/files?" + new URLSearchParams({
      q: q, fields: "files(id,name,createdTime,version)", orderBy: "createdTime", spaces: "drive", pageSize: "10",
    });
    const j = await (await gfetch(u)).json();
    return (j.files || [])[0] || null;
  }

  async function ensureDrive() {
    const d = STATE.drive || {};
    if (!d.folder) {
      let f = await findOne(`appProperties has { key='${APP_PROP}' and value='folder' } and trashed=false`);
      if (!f) {
        const r = await gfetch(DRIVE + "/files?fields=id", {
          method: "POST", headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ name: CFG.folderName, mimeType: "application/vnd.google-apps.folder",
            appProperties: { [APP_PROP]: "folder" } }),
        });
        f = await r.json();
      }
      d.folder = f.id;
    }
    if (!d.file) {
      let f = await findOne(`appProperties has { key='${APP_PROP}' and value='data' } and '${d.folder}' in parents and trashed=false`);
      if (!f) {
        const boundary = "b" + Math.random().toString(36).slice(2);
        const meta = { name: "schedule-data.json", mimeType: "application/json", parents: [d.folder],
          appProperties: { [APP_PROP]: "data" } };
        const body = `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(meta)}\r\n` +
          `--${boundary}\r\nContent-Type: application/json\r\n\r\n{}\r\n--${boundary}--`;
        const r = await gfetch(UPLOAD + "/files?uploadType=multipart&fields=id", {
          method: "POST", headers: { "Content-Type": "multipart/related; boundary=" + boundary }, body: body,
        });
        f = await r.json();
      }
      d.file = f.id;
    }
    if (!STATE.account) {
      try {
        const j = await (await gfetch(DRIVE + "/about?fields=user(emailAddress,displayName)")).json();
        STATE.account = { email: j.user.emailAddress, name: j.user.displayName };
      } catch (e) { if (e instanceof AuthError) throw e; }
    }
    STATE.drive = d;
    return d;
  }

  async function remoteVersion(id) {
    const j = await (await gfetch(DRIVE + "/files/" + id + "?fields=version,trashed")).json();
    if (j.trashed) throw new Error("Drive のデータファイルがゴミ箱に入っています．");
    return j.version;
  }

  async function download(id) {
    const r = await gfetch(DRIVE + "/files/" + id + "?alt=media");
    const t = await r.text();
    if (!t.trim()) return null;
    const j = JSON.parse(t);
    return j && j.tables ? j : null;
  }

  async function upload(id, doc) {
    await gfetch(UPLOAD + "/files/" + id + "?uploadType=media&fields=id", {
      method: "PATCH", headers: { "Content-Type": "application/json" }, body: JSON.stringify(doc),
    });
  }

  // ---------------------------------------------------------------- 同期
  let syncing = false, again = false, timer = null;

  function scheduleSync(ms) {
    clearTimeout(timer);
    timer = setTimeout(() => sync(false), ms);
  }

  async function sync(interactive) {
    if (syncing) { again = true; return; }
    if (!CFG.clientId) { setSync("error", "config.js に OAuth クライアント ID が入っていません．"); return; }
    if (!navigator.onLine) { setSync("offline"); return; }
    if (!auth.token()) {
      if (interactive) auth.login(false);
      else setSync("login");
      return;
    }
    syncing = true;
    setSync("busy");
    try {
      const ids = await ensureDrive();
      let done = false;
      for (let i = 0; i < 5 && !done; i++) {
        const rev0 = REV;
        const v1 = await remoteVersion(ids.file);
        const remote = await download(ids.file);
        const m = S.merge(STATE, remote, Date.now());
        if (m.remoteChanged) {
          const v2 = await remoteVersion(ids.file);
          if (v2 !== v1) continue;                 // その間にほかの端末が書いた：やり直す
          if (REV !== rev0) continue;              // その間に手元で入力した：やり直す
          await upload(ids.file, S.docOf(m.state));
        }
        if (REV !== rev0) continue;
        const keep = { drive: STATE.drive, account: STATE.account, v: STATE.v };
        STATE = Object.assign(m.state, keep, { lastSync: Date.now(), dirty: false });
        await saveState();
        if (m.localChanged) {
          pushToPython();
          await refreshPage();
        }
        if (m.renamed.length) {
          note("ほかの端末と ID が重なったため付け直しました：" + m.renamed.map(x => x.from + " → " + x.to).join("，"));
        }
        done = true;
      }
      setSync(done ? "ok" : "error", done ? "" : "ほかの端末の書き込みと重なりました．少し待って「今すぐ同期」を押してください．");
    } catch (e) {
      if (e instanceof AuthError) {
        setSync("login");
        if (interactive) auth.login(false);
      } else if (!navigator.onLine || e instanceof TypeError) {
        setSync("offline");
      } else {
        setSync("error", e.message);
      }
    } finally {
      syncing = false;
      if (again) { again = false; scheduleSync(300); }
    }
  }

  async function refreshPage() {
    try {
      if (typeof SPECS !== "undefined") SPECS = null;   // eslint-disable-line no-undef
      if (typeof loadState === "function") await loadState();
      const pane = document.getElementById("pane-data");
      if (pane && pane.classList.contains("on") && typeof loadRows === "function") await loadRows();
      if (pageST() && pageST().source && typeof runPlan === "function") await runPlan();
    } catch (e) { console.error(e); }
  }

  // ---------------------------------------------------------------- 表示
  function pageST() { try { return typeof ST !== "undefined" ? ST : null; } catch (e) { return null; } }   // eslint-disable-line no-undef
  let SYNC = { kind: "init", msg: "" };
  function setSync(kind, msg) { SYNC = { kind: kind, msg: msg || "" }; updateBadge(); }

  function fmtTime(ms) {
    if (!ms) return "まだ";
    const d = new Date(ms), p = n => String(n).padStart(2, "0");
    return `${d.getMonth() + 1}/${d.getDate()} ${p(d.getHours())}:${p(d.getMinutes())}`;
  }

  function esc(s) { return String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])); }

  function updateBadge() {
    const b = document.getElementById("syncBtn"), box = document.getElementById("syncInfo");
    if (!b || !STATE) return;
    const n = S.countPending(STATE);
    const label = {
      init: "準備中", busy: "同期中…", ok: n ? "未同期 " + n : "同期済み", offline: n ? "オフライン・未同期 " + n : "オフライン",
      login: "ログイン", error: "同期エラー",
    }[SYNC.kind] || "同期";
    const warn = SYNC.kind === "error" || SYNC.kind === "login" || (n > 0 && SYNC.kind !== "busy");
    b.textContent = label;
    b.classList.toggle("warn", warn);
    const mb = document.getElementById("mSync");   // iPhone 用の画面
    if (mb) { mb.textContent = label; mb.classList.toggle("warn", warn); }
    const mbox = document.getElementById("mSyncInfo");
    let H = "";
    if (STATE.account) H += "<div>" + esc(STATE.account.email) + "</div>";
    H += "<div>最後に同期：" + esc(fmtTime(STATE.lastSync)) + "</div>";
    if (n) H += "<div>まだ Drive に送っていない変更：" + n + " 件</div>";
    if (SYNC.kind === "offline") H += '<div class="msg warn">オフラインです．入力は端末に保存し，つながったら同期します．</div>';
    if (SYNC.kind === "login") H += '<div class="msg warn">同期するには Google にログインしてください．</div>';
    if (SYNC.kind === "error") H += '<div class="msg err">' + esc(SYNC.msg) + "</div>";
    if (box) box.innerHTML = H;
    if (mbox) mbox.innerHTML = H;
    for (const id of ["loginBtn", "mLogin"]) {
      const lb = document.getElementById(id);
      if (lb) lb.style.display = auth.token() ? "none" : "";
    }
  }

  function note(t) {
    const box = document.getElementById("syncNote");
    if (box) box.innerHTML = '<div class="msg warn">' + esc(t) + "</div>";
  }

  // PC 版のデータフォルダの CSV を読み込む
  async function pcImport(fileList) {
    const out = document.getElementById("pcOut");
    const files = [];
    for (const f of fileList) files.push({ name: f.name, content: await f.text() });
    if (!files.length) return;
    const has = pageST() && pageST().source;
    if (has && !confirm("選んだ CSV の表を，今のデータ（同期済みの内容も含む）と置き換えます．よろしいですか？")) return;
    out.innerHTML = '<div class="small">読み込み中…</div>';
    try {
      const j = await api("/api/pc/import", { files: files });
      const lab = { projects: "プロジェクト", tasks: "タスク", events: "イベント", daily_reviews: "日次レビュー", work_log: "作業ログ" };
      let H = "読み込みました：" + Object.entries(j.applied).map(([t, n]) => esc(lab[t] || t) + " " + n + " 行").join("，");
      if (j.settings) H += (Object.keys(j.applied).length ? "，" : "") + "設定（settings.json）";
      if (j.skipped.length) H += "（使わなかったファイル：" + esc(j.skipped.join("，")) + "）";
      out.innerHTML = '<div class="msg ok">' + H + "</div>";
      await refreshPage();
      if (typeof show === "function" && pageST() && pageST().source) show("cal");
    } catch (e) { out.innerHTML = '<div class="msg err">' + esc(e.message) + "</div>"; }
  }

  // ---------------------------------------------------------------- 起動
  let resolveReady, rejectReady;
  const READY = new Promise((res, rej) => { resolveReady = res; rejectReady = rej; });
  READY.catch(() => {});

  async function boot() {
    const back = auth.handleRedirect();
    STATE = (await idb.get("state")) || S.emptyState();
    if (!STATE.settings) STATE.settings = { v: {}, t: 0 };
    if (back && back !== "ok" && back !== "interaction_required" && back !== "login_required" && back !== "consent_required") {
      setSync("error", "Google のログインに失敗しました（" + back + "）．");
    }
    // ログイン済みだった端末で期限が切れていれば，画面を出す前に黙ってログインし直す（10分に1回まで）
    const last = parseInt(localStorage.getItem("lastLoginTry") || "0", 10);
    if (!back && CFG.clientId && navigator.onLine && !auth.token() && localStorage.getItem("everLoggedIn") &&
        Date.now() - last > 10 * 60000) {
      auth.login(true);
      return;
    }
    updateBadge();
    const st = document.getElementById("status");
    if (st) st.textContent = "読み込み中…（初回は少し時間がかかります）";
    try {
      await startPython();
    } catch (e) {
      if (st) st.textContent = "";
      document.body.insertAdjacentHTML("afterbegin", '<div class="msg err" style="margin:8px">アプリを読み込めませんでした：' +
        esc(e.message || e) + "．ネットにつないで開き直してください．</div>");
      rejectReady(e);
      return;
    }
    if (st) st.textContent = "";
    resolveReady();
    if (auth.token()) sync(false); else setSync(navigator.onLine ? "login" : "offline");
    window.addEventListener("online", () => sync(false));
    window.addEventListener("offline", () => setSync("offline"));
    document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") scheduleSync(500); });
    setInterval(() => { if (document.visibilityState === "visible") sync(false); }, 3 * 60000);
  }

  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => navigator.serviceWorker.register("sw.js").catch(() => {}));
  }

  window.WEB = { api: api, calendarHtml: calendarHtml, mobileData: mobileData, ready: READY, sync: sync, login: () => auth.login(false),
    pcImport: pcImport, updateBadge: updateBadge };
  boot();
})();
