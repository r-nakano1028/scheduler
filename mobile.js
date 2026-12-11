// iPhone など小さい画面用の閲覧画面．中身は PC 用の画面と同じデータ（WEB.mobileData）から作る．
// 入力・読み込みは PC 用の画面で行う（「その他」から切り替えられる）．
(function () {
  "use strict";
  const html = document.documentElement;
  if (!html.classList.contains("mobile")) {
    // PC 用の画面を小さい端末で開いているときは，スマホ表示に戻るボタンを出す
    if (Math.min(screen.width, screen.height) < 600) {
      const b = document.createElement("button");
      b.id = "mBack"; b.textContent = "スマホ表示";
      b.onclick = () => { localStorage.removeItem("viewMode"); location.reload(); };
      document.body.appendChild(b);
    }
    return;
  }

  const WD = ["日", "月", "火", "水", "木", "金", "土"];
  const HOUR = 48;
  const $ = id => document.getElementById(id);
  let D = null, byDate = {}, planHtml = "", state = "loading", err = "";
  let view = localStorage.getItem("mView") || "day";
  let dayMode = localStorage.getItem("mDayMode") || "list";
  let cur = null;

  function parseD(s) { const [y, m, d] = s.split("-").map(Number); return new Date(y, m - 1, d); }
  function iso(d) { return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }
  function add(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
  function sun(d) { return add(d, -d.getDay()); }
  function wd(d) { return WD[d.getDay()]; }
  function h(x) { return (Math.round(x * 100) / 100) + "h"; }
  function hm(x) { const H = Math.floor(x), M = Math.round((x - H) * 60); return H + ":" + String(M).padStart(2, "0"); }
  function esc(s) { return String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])); }
  function cls(e) {
    const t = (e.type || "").toLowerCase();
    const known = ["lecture", "meeting", "holiday", "capacity_override", "trip", "travel", "other"];
    return "t-" + (known.includes(t) ? t : "default") + (e.affects === false ? " noaff" : "");
  }
  function todayIso() { return iso(new Date()); }
  function info(d) { return byDate[iso(d)] || null; }
  function md(d) { return (d.getMonth() + 1) + "/" + d.getDate(); }
  function sortEv(evs) { return evs.slice().sort((a, b) => (a.t0 ?? -1) - (b.t0 ?? -1)); }

  // ---------------------------------------------------------------- データ
  async function load() {
    try {
      const j = await WEB.mobileData();
      if (j.empty) { state = "empty"; D = null; }
      else if (j.error) { state = "error"; err = j.error; }
      else {
        state = "ok"; D = j.cal; planHtml = j.plan || ""; byDate = {};
        D.days.forEach(d => { byDate[d.date] = d; });
        if (!cur || !byDate[iso(cur)]) cur = parseD(D.today);
      }
    } catch (e) { state = "error"; err = e.message || String(e); }
    render();
  }

  // ---------------------------------------------------------------- 表示
  function render() {
    document.querySelectorAll("#mNav button").forEach(b => b.classList.toggle("on", b.dataset.m === view));
    const nav = view === "day" || view === "week" || view === "month";
    $("mPrev").style.visibility = $("mNext").style.visibility = nav && D ? "visible" : "hidden";
    const body = $("mBody");
    let title = { plan: "計画", more: "その他" }[view] || "予定";
    let H;
    if (view === "more") H = moreView();
    else if (!D) H = emptyView();
    else if (view === "day") { H = dayView(); title = (cur.getMonth() + 1) + "月" + cur.getDate() + "日（" + wd(cur) + "）"; }
    else if (view === "week") { const s = sun(cur); H = weekView(s); title = md(s) + " 〜 " + md(add(s, 6)); }
    else if (view === "month") { H = monthView(); title = cur.getFullYear() + "年" + (cur.getMonth() + 1) + "月"; }
    else H = '<div class="mPlan">' + (planHtml || '<p class="mMuted">計画はまだありません．</p>') + "</div>";
    $("mTitle").textContent = title;
    $("mTitle").classList.toggle("off", !(nav && D && iso(cur) !== D.today));
    body.innerHTML = H;
    body.scrollTop = 0;
    if (view === "day" && dayMode === "grid") {
      const sc = $("mGrid");
      if (sc) sc.scrollTop = Math.max(0, (D.dayStart || 7) - 0.5) * HOUR;
    }
    if (view === "more" && window.WEB) WEB.updateBadge();
  }

  function emptyView() {
    if (state === "loading") return '<p class="mMuted mCenter">読み込み中…（初回は少し時間がかかります）</p>';
    if (state === "error") return '<div class="msg err">' + esc(err) + "</div>";
    return '<div class="mEmpty"><p>データがまだありません．</p><p class="mMuted">ほかの端末で読み込んで同期していれば，「その他」から Google にログインすると表示されます．' +
      "はじめての読み込みは PC で行ってください．</p></div>";
  }

  function outOfRange() { return '<p class="mMuted mCenter">この日は予定表の範囲外です．</p>'; }

  function capLine(di) {
    let s = "稼働 " + (di.cap == null ? "—" : h(di.cap));
    if (di.actual) s += " ・ 実績 " + h(di.actual);
    return s;
  }

  function allocTable(plan) {
    if (!plan.length) return '<p class="mMuted">配分はありません．</p>';
    const tot = plan.reduce((a, p) => a + p.hours, 0);
    const ok = typeof markDone === "function";   // eslint-disable-line no-undef
    return '<div class="mAlloc">' + plan.map(p =>
      '<div class="mRow"><div class="mGrow"><div class="mPj">' + esc(p.project || p.pid || "") + "</div>" + esc(p.label) + "</div>" +
      '<div class="mHours">' + h(p.hours) + "</div>" + (ok && p.id ? '<button class="mDone" data-mdone="' + esc(p.id) + '">完了</button>' : "") + "</div>").join("") +
      '<div class="mRow mTotal"><div class="mGrow">合計</div><div class="mHours">' + h(tot) + "</div></div></div>";
  }

  function dayView() {
    const di = info(cur);
    if (!di) return outOfRange();
    let H = '<div class="mHead"><span>' + capLine(di) + '</span><span class="mSeg">' +
      '<button data-mode="list"' + (dayMode === "list" ? ' class="on"' : "") + ">一覧</button>" +
      '<button data-mode="grid"' + (dayMode === "grid" ? ' class="on"' : "") + ">時間割</button></span></div>";
    const all = di.events.filter(e => e.t0 == null), timed = sortEv(di.events.filter(e => e.t0 != null));
    H += "<h3>予定</h3>";
    if (all.length) H += '<div class="mChips">' + all.map(e => '<span class="mChip ' + cls(e) + '" data-e="' + esc(e.id) + '">' + esc(e.name) +
      (e.override != null ? "（稼働 " + h(e.override) + "）" : "") + "</span>").join("") + "</div>";
    if (dayMode === "grid") H += gridView(di, timed);
    else if (timed.length) {
      H += '<div class="mList">' + timed.map(e => '<div class="mEv ' + cls(e) + '" data-e="' + esc(e.id) + '"><div class="mTime">' + hm(e.t0) +
        "<small>" + hm(e.t1) + "</small></div><div class=\"mGrow\">" + esc(e.name) + (e.estimated ? '<small class="mMuted">終了は見込み</small>' : "") +
        "</div></div>").join("") + "</div>";
    } else if (!all.length) H += '<p class="mMuted">予定はありません．</p>';
    H += "<h3>配分</h3>" + allocTable(di.plan);
    return H;
  }

  function layout(evs) {   // 重なる予定を横に並べる
    const cols = [], out = []; let group = [], end = -1;
    function flush() { const n = Math.max(1, ...group.map(g => g.col + 1)); group.forEach(g => { g.n = n; out.push(g); }); group = []; cols.length = 0; }
    for (const e of evs) {
      if (e.t0 >= end && group.length) flush();
      let c = cols.findIndex(t => t <= e.t0); if (c < 0) { c = cols.length; cols.push(0); }
      cols[c] = e.t1; group.push({ e: e, col: c }); end = Math.max(end, e.t1);
    }
    if (group.length) flush();
    return out;
  }

  function gridView(di, timed) {
    let H = '<div class="mGridBox" id="mGrid"><div class="mGridIn">';
    for (let i = 0; i < 24; i++) H += '<div class="mHl"><span>' + (i ? i + ":00" : "") + "</span></div>";
    layout(timed).forEach(({ e, col, n }) => {
      const w = 100 / n;
      H += '<div class="mGev ' + cls(e) + '" data-e="' + esc(e.id) + '" style="top:' + (e.t0 * HOUR) + "px;height:" + Math.max(20, (e.t1 - e.t0) * HOUR - 2) +
        "px;left:calc(46px + (100% - 50px) * " + (col * w / 100) + ");width:calc((100% - 50px) * " + (w / 100) + ' - 3px)">' + esc(e.name) +
        "<small>" + hm(e.t0) + "–" + hm(e.t1) + "</small></div>";
    });
    if (iso(cur) === todayIso()) { const t = new Date(); H += '<div class="mNow" style="top:' + ((t.getHours() + t.getMinutes() / 60) * HOUR) + 'px"></div>'; }
    return H + "</div></div>";
  }

  function projSum(plan) {   // プロジェクトごとの配分時間
    const m = new Map();
    plan.forEach(p => { const k = p.project || p.pid || ""; m.set(k, (m.get(k) || 0) + p.hours); });
    return [...m.entries()];
  }

  function weekView(start) {
    let H = "";
    for (let i = 0; i < 7; i++) {
      const d = add(start, i), di = info(d), t = iso(d) === todayIso();
      H += '<div class="mCard' + (t ? " today" : "") + '" data-day="' + iso(d) + '"><div class="mCardH"><b>' + md(d) + "（" + wd(d) + "）</b><span>" +
        (di ? capLine(di) : "範囲外") + "</span></div>";
      if (di) {
        const evs = sortEv(di.events);
        H += evs.length ? evs.map(e => '<div class="mLine"><span class="mDot ' + cls(e) + '"></span>' + (e.t0 != null ? '<span class="mT">' + hm(e.t0) + "</span>" : '<span class="mT">終日</span>') +
          esc(e.name) + "</div>").join("") : '<div class="mLine mMuted">予定なし</div>';
        const ps = projSum(di.plan);
        if (ps.length) H += '<div class="mTags">' + ps.map(([k, v]) => '<span class="mTag">' + esc(k) + " " + h(v) + "</span>").join("") + "</div>";
      }
      H += "</div>";
    }
    return H;
  }

  function monthView() {
    const f = new Date(cur.getFullYear(), cur.getMonth(), 1), start = sun(f);
    let H = '<div class="mMonth">' + WD.map(w => '<div class="mMh">' + w + "</div>").join("");
    for (let i = 0; i < 42; i++) {
      const d = add(start, i);
      if (i >= 35 && d.getMonth() !== cur.getMonth()) break;
      const di = info(d), c = (d.getMonth() !== cur.getMonth() ? " other" : "") + (iso(d) === todayIso() ? " today" : "") + (iso(d) === iso(cur) ? " sel" : "");
      H += '<div class="mMc' + c + '" data-pick="' + iso(d) + '"><div class="mDn">' + d.getDate() + "</div>";
      if (di) {
        H += '<div class="mDots">' + sortEv(di.events).slice(0, 4).map(e => '<span class="mDot ' + cls(e) + '"></span>').join("") + "</div>";
        if (di.cap != null) H += '<div class="mCap">' + h(di.cap) + "</div>";
      }
      H += "</div>";
    }
    H += "</div>";
    const di = info(cur);
    H += '<div class="mCard" data-day="' + iso(cur) + '"><div class="mCardH"><b>' + md(cur) + "（" + wd(cur) + "）</b><span>" + (di ? capLine(di) : "範囲外") + "</span></div>";
    if (di) {
      const evs = sortEv(di.events);
      H += evs.length ? evs.map(e => '<div class="mLine"><span class="mDot ' + cls(e) + '"></span><span class="mT">' + (e.t0 != null ? hm(e.t0) : "終日") + "</span>" + esc(e.name) + "</div>").join("")
        : '<div class="mLine mMuted">予定なし</div>';
      H += '<div class="mLine mLink">この日を開く ›</div>';
    }
    return H + "</div>";
  }

  function moreView() {
    let H = '<div class="mMore"><h3>Google Drive との同期</h3><div id="mSyncInfo" class="mMuted"></div>' +
      '<button class="mBtn primary" id="mLogin">Google にログイン</button> <button class="mBtn" id="mSyncNow">今すぐ同期</button>';
    if (D) H += "<h3>計算</h3><p class=\"mMuted\">計画日 " + esc(D.today) + "，計算 " + esc(D.generated) + "</p><button class=\"mBtn\" id=\"mRecalc\">計算し直す</button>";
    H += '<h3>表示</h3><p class="mMuted">データの読み込みや入力は PC 用の画面で行います．</p><button class="mBtn" id="mToPc">PC 用の画面に切り替える</button></div>';
    return H;
  }

  // ---------------------------------------------------------------- 詳細（下から出る欄）
  function showEvent(id) {
    const di = info(cur), e = di && di.events.find(x => x.id === id);
    if (!e) return;
    let H = "<h3>" + esc(e.name) + '</h3><div class="mMuted">' + esc(e.id) + (e.type ? " ・ " + esc(e.type) : "") + "</div><div>" +
      (e.t0 == null ? "終日" : hm(e.t0) + "–" + hm(e.t1) + (e.estimated ? "（終了は過去の同じ種類の予定から見込んだ時刻）" : "")) + "</div>";
    if (e.override != null) H += "<div>稼働時間の指定：" + h(e.override) + "</div>";
    H += "<div>稼働時間への影響：" + (e.affects === false ? "なし" : "あり") + "</div>";
    if (e.recurrence) H += "<div>繰り返し：" + esc(e.recurrence) + "</div>";
    if (e.notes) H += '<p class="mNotes">' + esc(e.notes) + "</p>";
    $("mSheetIn").innerHTML = H;
    $("mSheet").hidden = false;
  }

  // ---------------------------------------------------------------- 操作
  function setView(v) { view = v; localStorage.setItem("mView", v); render(); }
  function step(s) {
    if (!D) return;
    if (view === "day") cur = add(cur, s);
    else if (view === "week") cur = add(cur, 7 * s);
    else if (view === "month") cur = new Date(cur.getFullYear(), cur.getMonth() + s, 1);
    else return;
    render();
  }

  $("mNav").onclick = ev => { const b = ev.target.closest("button[data-m]"); if (b) setView(b.dataset.m); };
  $("mPrev").onclick = () => step(-1);
  $("mNext").onclick = () => step(1);
  $("mTitle").onclick = () => { if (D) { cur = parseD(D.today); render(); } };
  $("mSync").onclick = () => WEB.sync(true);
  $("mSheet").onclick = ev => { if (ev.target.id === "mSheet" || ev.target.closest(".mClose")) $("mSheet").hidden = true; };
  $("mBody").addEventListener("click", ev => {
    const t = ev.target;
    const mode = t.closest("[data-mode]");
    if (mode) { dayMode = mode.dataset.mode; localStorage.setItem("mDayMode", dayMode); render(); return; }
    const dn = t.closest("[data-mdone]");
    if (dn) { markDone(dn.dataset.mdone, dn); return; }   // eslint-disable-line no-undef
    const e = t.closest("[data-e]");
    if (e) { showEvent(e.dataset.e); return; }
    const pick = t.closest("[data-pick]");
    if (pick) { cur = parseD(pick.dataset.pick); render(); return; }
    const day = t.closest("[data-day]");
    if (day && (view === "week" || t.closest(".mLink"))) { cur = parseD(day.dataset.day); setView("day"); return; }
    if (t.id === "mLogin") WEB.login();
    else if (t.id === "mSyncNow") WEB.sync(true);
    else if (t.id === "mRecalc" && typeof runPlan === "function") runPlan();   // eslint-disable-line no-undef
    else if (t.id === "mToPc") { localStorage.setItem("viewMode", "pc"); location.reload(); }
  });

  // 左右にスワイプで前後へ
  let sx = null, sy = null;
  $("mBody").addEventListener("touchstart", e => { if (e.touches.length === 1) { sx = e.touches[0].clientX; sy = e.touches[0].clientY; } }, { passive: true });
  $("mBody").addEventListener("touchend", e => {
    if (sx == null) return;
    const dx = e.changedTouches[0].clientX - sx, dy = e.changedTouches[0].clientY - sy;
    sx = null;
    if (Math.abs(dx) > 70 && Math.abs(dx) > 2 * Math.abs(dy)) step(dx < 0 ? 1 : -1);
  }, { passive: true });

  // 計算し直されたら（同期・保存・再計算の後）表示も更新する
  window.addEventListener("schedule-plan", load);
  // 日付が変わってから開いたら，今日の日付で計算し直す
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState !== "visible" || !D || D.today === todayIso()) return;
    const inp = $("date");
    if (inp && (!inp.value || inp.value === D.today) && typeof runPlan === "function") {   // eslint-disable-line no-undef
      inp.value = todayIso(); cur = parseD(todayIso()); runPlan();   // eslint-disable-line no-undef
    }
  });

  render();
  WEB.ready.then(load, e => { state = "error"; err = "アプリを読み込めませんでした：" + (e.message || e); render(); });
})();
