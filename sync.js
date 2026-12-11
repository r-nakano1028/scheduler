// 同期の中心部分（画面にも Drive にも依存しない純粋な処理）．
// データ: state = {tables:{表:{header:[], rows:{キー:{r:行, t:入力時刻(ms), d:削除なら1, o:並び順}}}},
//                 settings:{v:{}, t:0}, synced:{表:[キー…]}, …}
// 競合の決め方: 行（キー）ごとに入力時刻 t が新しいほうを残す．削除も「削除した時刻」で比べる．
(function (root) {
  "use strict";
  const KEYS = { projects: "project_id", tasks: "task_id", events: "event_id", daily_reviews: "date", work_log: "log_id" };
  const ORDER = ["projects", "tasks", "events", "daily_reviews", "work_log"];
  const TOMBSTONE_DAYS = 180;

  function str(v) { return v === undefined || v === null ? "" : String(v); }

  function canon(row) {
    const o = {};
    Object.keys(row).filter(k => k && str(row[k]) !== "").sort().forEach(k => { o[k] = str(row[k]); });
    return JSON.stringify(o);
  }

  function keyOf(tab, row) {
    const v = str(row[KEYS[tab]]).trim();
    return v || "~" + canon(row);
  }

  function emptyState() {
    return { v: 1, tables: {}, settings: { v: {}, t: 0 }, synced: {}, dirty: false, lastSync: 0 };
  }

  function table(state, tab) {
    if (!state.tables[tab]) state.tables[tab] = { header: [], rows: {} };
    return state.tables[tab];
  }

  function nextO(tb) {
    let m = 0;
    for (const k in tb.rows) m = Math.max(m, tb.rows[k].o || 0);
    return m + 1;
  }

  function unionHeader(a, b) {
    const out = (a || []).slice();
    (b || []).forEach(h => { if (h && !out.includes(h)) out.push(h); });
    return out;
  }

  // Python から受け取った全データ（dump）を state に取り込み，変わった行に入力時刻を付ける．
  function absorb(state, dump, now, opts) {
    const fresh = !!(opts && opts.fresh);
    let changed = false;
    for (const tab of ORDER) {
      const d = dump[tab];
      if (!d) continue;
      const tb = table(state, tab);
      tb.header = unionHeader(d.header, tb.header);
      const seen = new Set();
      let o = nextO(tb);
      for (const row of d.rows) {
        const k = keyOf(tab, row);
        if (seen.has(k)) continue;
        seen.add(k);
        const cur = tb.rows[k];
        if (!cur || cur.d || canon(cur.r) !== canon(row)) {
          const e = { r: Object.assign({}, row), t: now, d: 0, o: cur ? cur.o : o++ };
          if (cur && cur.n) e.n = 1;
          else if (!cur && fresh) e.n = 1;   // この端末で新しく作った行（ID が重なったら付け直す対象）
          tb.rows[k] = e;
          changed = true;
        }
      }
      for (const k in tb.rows) {
        const cur = tb.rows[k];
        if (!cur.d && !seen.has(k)) {
          tb.rows[k] = { r: cur.r, t: now, d: 1, o: cur.o };
          changed = true;
        }
      }
    }
    if (changed) state.dirty = true;
    return changed;
  }

  // state を Python に渡す形（削除した行を除き，並び順どおり）にする．
  function toDump(state) {
    const out = {};
    for (const tab of ORDER) {
      const tb = state.tables[tab];
      if (!tb) continue;
      const items = Object.entries(tb.rows).filter(([, e]) => !e.d);
      items.sort((a, b) => (a[1].o || 0) - (b[1].o || 0) || (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
      out[tab] = { header: tb.header.slice(), rows: items.map(([, e]) => Object.assign({}, e.r)) };
    }
    return out;
  }

  // ---- ID の付け直し（オフライン中に2台で同じ ID を新しく作ったとき）
  function nextFreeId(tab, oldId, row, taken) {
    let m;
    const pick = (prefix, re) => {
      let n = 0;
      taken.forEach(x => { const mm = re.exec(x); if (mm) n = Math.max(n, +mm[1]); });
      return prefix + (n + 1);
    };
    if (tab === "projects" && /^P\d+$/.test(oldId)) return pick("P", /^P(\d+)$/);
    if (tab === "events" && /^E\d+$/.test(oldId)) return pick("E", /^E(\d+)$/);
    if (tab === "work_log" && /^L\d+$/.test(oldId)) return pick("L", /^L(\d+)$/);
    if (tab === "tasks" && (m = /^(.*)-T\d+$/.exec(oldId))) {
      const pid = str(row.project_id) || m[1];
      const esc = pid.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      return pick(pid + "-T", new RegExp("^" + esc + "-T(\\d+)$"));
    }
    let i = 2;
    while (taken.has(oldId + "-" + i)) i++;
    return oldId + "-" + i;
  }

  function renameRow(state, tab, oldId, newId, now) {
    const tb = state.tables[tab];
    const e = tb.rows[oldId];
    delete tb.rows[oldId];
    e.r = Object.assign({}, e.r, { [KEYS[tab]]: newId });
    e.t = now;
    tb.rows[newId] = e;
  }

  function replaceRefs(state, col, oldId, newId, now) {
    for (const tab of ["tasks", "work_log"]) {
      const tb = state.tables[tab];
      if (!tb) continue;
      for (const k in tb.rows) {
        const e = tb.rows[k];
        if (e.d) continue;
        let r = e.r, hit = false;
        if (str(r[col]) === oldId) { r = Object.assign({}, r, { [col]: newId }); hit = true; }
        if (col === "task_id" && tab === "tasks" && str(r.depends_on)) {
          const parts = str(r.depends_on).split(",").map(s => s.trim());
          if (parts.includes(oldId)) {
            r = Object.assign({}, r, { depends_on: parts.map(p => (p === oldId ? newId : p)).join(",") });
            hit = true;
          }
        }
        if (hit) { e.r = r; e.t = now; }
      }
    }
  }

  // 前回の同期のあとに手元で新しく作った行が，相手側でも同じ ID で新しく作られていたら，手元の行の ID を付け直す．
  function resolveIdClashes(local, remote, now) {
    const renamed = [];
    for (const tab of ["projects", "tasks", "events", "work_log"]) {
      const lt = local.tables[tab], rt = remote.tables && remote.tables[tab];
      if (!lt || !rt) continue;
      const synced = new Set((local.synced || {})[tab] || []);
      const clashes = Object.keys(lt.rows).filter(k => lt.rows[k].n && !lt.rows[k].d && !synced.has(k) && !k.startsWith("~") &&
        rt.rows[k] && !rt.rows[k].d && canon(rt.rows[k].r) !== canon(lt.rows[k].r));
      for (const k of clashes) {
        const taken = new Set([...Object.keys(lt.rows), ...Object.keys(rt.rows)]);
        const newId = nextFreeId(tab, k, lt.rows[k].r, taken);
        renameRow(local, tab, k, newId, now);
        renamed.push({ tab: tab, from: k, to: newId });
        if (tab === "projects") {
          replaceRefs(local, "project_id", k, newId, now);
          // その project の下で新しく作った Task の ID（P15-T1 など）も付け直す
          const tt = local.tables.tasks, tsynced = new Set((local.synced || {}).tasks || []);
          if (tt) {
            for (const tk of Object.keys(tt.rows)) {
              if (tt.rows[tk].d || tsynced.has(tk) || !tk.startsWith(k + "-T")) continue;
              const nid = newId + tk.slice(k.length);
              if (tt.rows[nid]) continue;
              renameRow(local, "tasks", tk, nid, now);
              replaceRefs(local, "task_id", tk, nid, now);
              renamed.push({ tab: "tasks", from: tk, to: nid });
            }
          }
        }
        if (tab === "tasks") replaceRefs(local, "task_id", k, newId, now);
      }
    }
    return renamed;
  }

  function clone(x) { return JSON.parse(JSON.stringify(x)); }

  function docOf(state) {
    return { v: 1, tables: state.tables, settings: state.settings };
  }

  function sameDoc(a, b) {
    return JSON.stringify(canonDoc(a)) === JSON.stringify(canonDoc(b));
  }

  function canonDoc(doc) {
    const out = { s: doc && doc.settings ? [doc.settings.t || 0, JSON.stringify(doc.settings.v || {})] : [0, "{}"], t: {} };
    for (const tab of ORDER) {
      const tb = doc && doc.tables && doc.tables[tab];
      if (!tb) continue;
      out.t[tab] = [tb.header.join("\u0001"),
        Object.keys(tb.rows).sort().map(k => [k, tb.rows[k].t, tb.rows[k].d ? 1 : 0, canon(tb.rows[k].r)])];
    }
    return out;
  }

  // 手元（local）と Drive（remote）を合わせる．戻り値 {state, renamed, localChanged, remoteChanged}
  function merge(localIn, remoteDoc, now) {
    const local = clone(localIn);
    const remote = remoteDoc ? clone(remoteDoc) : null;
    let renamed = [];
    if (remote && remote.tables) renamed = resolveIdClashes(local, remote, now);
    const out = clone(local);
    out.tables = {};
    for (const tab of ORDER) {
      const lt = local.tables[tab], rt = remote && remote.tables ? remote.tables[tab] : null;
      if (!lt && !rt) continue;
      const tb = { header: unionHeader(rt ? rt.header : [], lt ? lt.header : []), rows: {} };
      const keys = new Set([...(lt ? Object.keys(lt.rows) : []), ...(rt ? Object.keys(rt.rows) : [])]);
      keys.forEach(k => {
        const a = lt && lt.rows[k], b = rt && rt.rows[k];
        let win;
        if (!a) win = b;
        else if (!b) win = a;
        else if (a.t > b.t) win = a;
        else if (b.t > a.t) win = b;
        else {   // 同時刻なら，どちらの端末で合わせても同じ結果になる決まった順で
          const ka = (a.d ? "1" : "0") + canon(a.r), kb = (b.d ? "1" : "0") + canon(b.r);
          win = ka >= kb ? a : b;
        }
        if (win.d && now - win.t > TOMBSTONE_DAYS * 864e5) return;   // 古い削除の記録は捨てる
        if (win.n) { win = Object.assign({}, win); delete win.n; }
        tb.rows[k] = win;
      });
      out.tables[tab] = tb;
    }
    const ls = local.settings || { v: {}, t: 0 }, rs = (remote && remote.settings) || { v: {}, t: 0 };
    out.settings = (rs.t || 0) > (ls.t || 0) ? rs : ls;
    out.synced = {};
    for (const tab in out.tables) out.synced[tab] = Object.keys(out.tables[tab].rows);
    out.dirty = false;
    const localChanged = !sameDoc(docOf(out), docOf(localIn));
    const remoteChanged = !remote || !sameDoc(docOf(out), remote);
    return { state: out, renamed: renamed, localChanged: localChanged, remoteChanged: remoteChanged };
  }

  function countPending(state) {
    if (!state.dirty) return 0;
    let n = 0;
    for (const tab of ORDER) {
      const tb = state.tables[tab];
      if (!tb) continue;
      const synced = new Set((state.synced || {})[tab] || []);
      for (const k in tb.rows) if (tb.rows[k].t > (state.lastSync || 0) || (!synced.has(k) && !tb.rows[k].d)) n++;
    }
    return n;
  }

  const api = { KEYS, ORDER, keyOf, canon, emptyState, absorb, toDump, merge, docOf, sameDoc, nextFreeId, countPending };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.SyncCore = api;
})(typeof self !== "undefined" ? self : this);
