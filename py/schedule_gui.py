#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""スケジュール演算アプリのウィンドウ版（Python 3 標準ライブラリのみ）．

PC の中だけで動く小さなサーバー（127.0.0.1）を立て，Edge（なければ Chrome，既定のブラウザ）を
アプリ用のウィンドウとして開く．ウィンドウを閉じるか「終了」を押すとサーバーも止まる．
Edge の設定はアプリのフォルダの外（%LOCALAPPDATA% の ScheduleApp）に置く．

    python schedule_gui.py              # ウィンドウを開く
    python schedule_gui.py --no-window  # サーバーだけ起動し，URL を表示する
"""
import sys
sys.dont_write_bytecode = True   # アプリのフォルダに __pycache__ を作らない

import argparse
import datetime as dt
import html
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import schedule_app as A  # noqa: E402
import data_store as DS  # noqa: E402

IDLE_SECONDS = 180   # 画面から通信がないとサーバーを止めるまで（最小化中の通信間隔より長く）
BYE_SECONDS = 4      # ウィンドウを閉じた合図のあと，再読み込みでなければ止めるまで


# ---------------------------------------------------------------- markdown -> html
def _inline(s):
    s = html.escape(s)
    s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
    s = re.sub(r"`(.+?)`", r"<code>\1</code>", s)
    return s


def md_to_html(text):
    out, in_table, list_depth = [], False, -1

    def close_lists(to=-1):
        nonlocal list_depth
        while list_depth > to:
            out.append("</ul>")
            list_depth -= 1

    for line in text.split("\n"):
        if line.startswith("|"):
            close_lists()
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if all(re.fullmatch(r":?-{3,}:?", c) for c in cells):
                continue
            if not in_table:
                out.append('<table class="md"><tr>' + "".join(f"<th>{_inline(c)}</th>" for c in cells) + "</tr>")
                in_table = True
            else:
                out.append("<tr>" + "".join(f"<td>{_inline(c)}</td>" for c in cells) + "</tr>")
            continue
        if in_table:
            out.append("</table>")
            in_table = False
        m = re.match(r"^( *)- (.*)$", line)
        if m:
            depth = len(m.group(1)) // 2
            while list_depth < depth:
                out.append("<ul>")
                list_depth += 1
            close_lists(depth)
            out.append(f"<li>{_inline(m.group(2))}</li>")
            continue
        close_lists()
        if line.startswith("# "):
            out.append(f"<h1>{_inline(line[2:])}</h1>")
        elif line.startswith("## "):
            out.append(f"<h2>{_inline(line[3:])}</h2>")
        elif line.startswith("> "):
            out.append(f'<p class="note">{_inline(line[2:])}</p>')
        elif line.strip():
            out.append(f"<p>{_inline(line)}</p>")
    close_lists()
    if in_table:
        out.append("</table>")
    return "\n".join(out)


# ---------------------------------------------------------------- app state
class App:
    def __init__(self, settings_path, input_path=None):
        self.settings_path = settings_path
        self.settings = A.load_settings(settings_path)
        self.input_path = input_path
        self.lock = threading.Lock()
        self.last_calendar = None
        self.last_plan = None
        self.last_seen = time.time()
        self.bye_at = None
        self.pending_sheet = None
        self.notice = None
        self.out_dir = os.path.join(A.APP_DIR, self.settings["output_dir"])
        os.makedirs(self.out_dir, exist_ok=True)

    # ---- input
    def auto_import(self):
        """アプリのデータがまだなく，データフォルダに管理シートの xlsx があれば，一度だけ取り込む．
        以後はアプリのデータ（CSV）を使うので，起動のたびに xlsx を読み込む必要はない．"""
        if self.input_path or A.store_ready(self.settings):
            return None
        x = A.find_input(self.settings)
        if not x or not os.path.exists(x):
            return None
        sheet = DS.load_sheet(x)
        n = DS.apply_sheet(self.settings, sheet)
        _, _, _, nlog = A.open_work_log(self.settings, sheet.get("work_log", []), [])
        self.last_calendar = None
        self.notice = (f"{os.path.basename(x)} をアプリのデータに取り込みました（"
                       + "，".join(f"{DS.LABELS[t]} {n.get(t, 0)}件" for t in DS.STORE_TABS)
                       + f"，作業ログ {nlog}件）．以後は入力欄で編集します．")
        return self.notice

    def current_input(self):
        p = A.resolve_input(self.settings, self.input_path)
        return p if p and os.path.exists(p) else None

    def load(self):
        p = self.current_input()
        if not p:
            raise ValueError("プロジェクト・タスク・イベントのデータがありません．「プロジェクト・タスク・イベント」タブで管理シートの xlsx を読み込むか，"
                             "入力欄から追加してください．")
        tables = A.load_tables(p)
        warnings = []
        logp, header, rows, synced = A.open_work_log(self.settings, tables["work_log"], warnings)
        tables["work_log"] = rows
        return p, tables, (logp, header, rows, synced), warnings

    def source_desc(self, p):
        if os.path.isdir(p):
            return "アプリのデータ"
        mtime = dt.datetime.fromtimestamp(os.path.getmtime(p))
        return f"{os.path.basename(p)}（保存 {mtime:%Y-%m-%d %H:%M}）"

    def state(self):
        try:
            self.auto_import()
        except (ValueError, SystemExit, OSError, zipfile.BadZipFile) as ex:
            self.notice = f"データフォルダの xlsx を取り込めませんでした：{ex}"
        p = self.current_input()
        st = {"today": dt.date.today().isoformat(), "data_dir": A.data_dir(self.settings),
              "source": None, "source_kind": None, "projects": [], "tasks": [], "counts": {},
              "log_file": A.log_path(self.settings), "log_rows": 0, "log_last_date": None,
              "notice": self.notice}
        self.notice = None
        if p:
            st["source"] = self.source_desc(p)
            st["source_kind"] = "store" if os.path.isdir(p) else "xlsx"
            try:
                _, tables, (logp, _, rows, _), _ = self.load()
                st["projects"] = [{"id": r.get("project_id"), "name": r.get("project_name"), "status": r.get("status")}
                                  for r in tables["projects"] if r.get("project_id")]
                st["tasks"] = [{"id": r.get("task_id"), "pid": r.get("project_id"), "name": r.get("task_name")}
                               for r in tables["tasks"] if r.get("task_id") and (r.get("status") or "") != "done"]
                st["counts"] = {t: len(tables.get(t, [])) for t in ("projects", "tasks", "events")}
                st["log_rows"] = len(rows)
                ds = [A.parse_date(r.get("date")) for r in rows]
                ds = [d for d in ds if d]
                st["log_last_date"] = max(ds).isoformat() if ds else None
            except (ValueError, SystemExit, OSError) as ex:
                st["error"] = str(ex)
        return st

    # ---- data folder
    def set_folder(self, path):
        folder, copied = A.save_data_dir(self.settings_path, path, self.settings)
        self.input_path = None
        self.last_calendar = None
        self.pending_sheet = None
        return {"data_dir": folder, "copied": copied}

    def pick_folder(self):
        """フォルダを選ぶ画面（tkinter）を別プロセスで開き，選んだパスを返す（取り消しなら空）．"""
        script = ("import sys,tkinter as tk\nfrom tkinter import filedialog as fd\n"
                  "r=tk.Tk();r.withdraw();r.attributes('-topmost',True)\n"
                  "p=fd.askdirectory(parent=r,initialdir=sys.argv[2] or None,title='データフォルダを選ぶ',mustexist=False)\n"
                  "open(sys.argv[1],'w',encoding='utf-8').write(p or '')\n")
        fd_, out = tempfile.mkstemp(suffix=".txt")
        os.close(fd_)
        try:
            kw = {"creationflags": 0x08000000} if os.name == "nt" else {}   # CREATE_NO_WINDOW
            r = subprocess.run([sys.executable, "-c", script, out, A.data_dir(self.settings)],
                               timeout=900, capture_output=True, **kw)
            if r.returncode != 0:
                raise ValueError("フォルダを選ぶ画面を開けませんでした．パスを入力して「保存」を押してください．")
            with open(out, encoding="utf-8") as f:
                return os.path.normpath(f.read().strip()) if os.path.getsize(out) else ""
        except subprocess.TimeoutExpired:
            return ""
        finally:
            try:
                os.remove(out)
            except OSError:
                pass

    # ---- reading a sheet (xlsx)
    def sheet_preview(self, name, data):
        tmp = tempfile.mkdtemp(prefix="sheet_")
        try:
            safe = re.sub(r"[^\w.\- ]", "_", os.path.basename(name)) or "planner.xlsx"
            path = os.path.join(tmp, safe)
            with open(path, "wb") as f:
                f.write(data)
            try:
                sheet = DS.load_sheet(path)
            except zipfile.BadZipFile:
                raise ValueError("xlsx として読めません．管理シートを Excel 形式（.xlsx）で保存したファイルを選んでください．")
            except SystemExit as ex:
                raise ValueError(f"{name}：{ex}")
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
        self.pending_sheet = {"name": name, "tables": sheet}
        d = DS.diff_sheet(self.settings, sheet)
        logp = A.log_path(self.settings)
        have = set()
        if os.path.exists(logp):
            _, rows = A._read_log(logp)
            have = {(r.get("log_id") or "").strip() for r in rows}
        new_logs = [r.get("log_id") for r in sheet.get("work_log", [])
                    if (r.get("log_id") or "").strip() and r.get("log_id").strip() not in have]
        return {"name": name, "diff": d, "new_logs": len(new_logs), "labels": DS.LABELS,
                "first": not A.store_ready(self.settings)}

    def sheet_apply(self, accept, logs):
        if not self.pending_sheet:
            raise ValueError("先に xlsx を選んで内容を確かめてください．")
        sheet = self.pending_sheet["tables"]
        n = DS.apply_sheet(self.settings, sheet, accept)
        nlog = 0
        if logs:
            _, _, _, nlog = A.open_work_log(self.settings, sheet.get("work_log", []), [])
        self.pending_sheet = None
        self.input_path = None
        self.last_calendar = None
        return {"applied": n, "logs": nlog}

    # ---- editing
    def rows(self, tab):
        if tab not in DS.FIELDS:
            raise ValueError("その表は編集できません．")
        return {"rows": DS.list_rows(self.settings, tab)}

    def save_row(self, tab, row, original_id):
        self.auto_import()
        r = DS.save_row(self.settings, tab, row, original_id)
        self.last_calendar = None
        return {"row": r}

    def task_done(self, ids, done=True, restore=None):
        """タスクを完了（done）にする．done=False なら restore に書いた前の状態（既定 active）に戻す．"""
        self.auto_import()
        _, rows = DS.read_tab(self.settings, "tasks")
        by = {r.get("task_id"): r for r in rows}
        out = []
        for tid in ids or []:
            r = by.get(tid)
            if r is None:
                raise ValueError(f"タスク {tid} が見つかりません．")
            prev = r.get("status", "") or "active"
            new = "done" if done else ((restore or {}).get(tid) or "active")
            if new == "done" and prev == "done" and done:
                pass
            elif prev != new:
                DS.save_row(self.settings, "tasks", {"status": new}, tid)
            out.append({"id": tid, "name": r.get("task_name", "") or tid, "prev": prev, "status": new})
        self.last_calendar = None
        return {"tasks": out}

    def open_tasks(self, pids, logged=()):
        """プロジェクトの終わっていないタスク（Toggl 取り込みの後に終わったものを選ぶため）．"""
        _, rows = DS.read_tab(self.settings, "tasks")
        _, projects = DS.read_tab(self.settings, "projects")
        names = {r.get("project_id"): r.get("project_name") or r.get("project_id") for r in projects}
        logged = set(logged)
        out = []
        for r in rows:
            pid = r.get("project_id", "")
            if pid in pids and (r.get("status") or "active") not in ("done",):
                out.append({"id": r.get("task_id"), "name": r.get("task_name") or r.get("task_id"), "pid": pid,
                            "project": names.get(pid, pid), "deadline": r.get("deadline", ""),
                            "logged": r.get("task_id") in logged})
        order = {p: i for i, p in enumerate(pids)}
        out.sort(key=lambda t: (order.get(t["pid"], 99), not t["logged"], t["deadline"] or "9999", t["id"]))
        return out

    def delete_row(self, tab, rid):
        logp = A.log_path(self.settings)
        logs = A._read_log(logp)[1] if os.path.exists(logp) else []
        DS.delete_row(self.settings, tab, rid, logs)
        self.last_calendar = None
        return {"ok": True}

    # ---- toggl
    def _with_files(self, files, fn):
        tmp = tempfile.mkdtemp(prefix="toggl_")
        try:
            paths = []
            for f in files:
                safe = re.sub(r"[\\/:*?\"<>|]", "_", os.path.basename(f["name"])) or "toggl.csv"
                p = os.path.join(tmp, safe)
                with open(p, "w", encoding="utf-8", newline="") as fh:
                    fh.write(f["content"])
                paths.append(p)
            return fn(paths)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def toggl(self, files, log_date, answers, commit):
        if not files:
            raise ValueError("Toggl の CSV を選んでください．")
        _, tables, (logp, header, rows, _), _ = self.load()
        today = dt.date.today()
        ld = A.parse_date(log_date) if log_date else None
        asked = []

        def asker(label):
            if label in answers and answers[label]:
                return answers[label]
            asked.append(label)
            return ""

        def run(paths):
            return A.import_toggl(paths, tables, self.settings, today, log_date=ld, asker=asker)

        try:
            res = self._with_files(files, run)
        except A.NeedDate as ex:
            return {"need_date": str(ex)}
        if commit and res["rows"]:
            A.save_imported(logp, header, res["rows"])
            self.last_calendar = None
        pids = list(dict.fromkeys(r["project_id"] for r in res["rows"] if r.get("project_id")))
        opens = self.open_tasks(pids, [r["task_id"] for r in res["rows"] if r.get("task_id")]) if commit else []
        return {
            "open_tasks": opens,
            "committed": bool(commit),
            "rows": [{"log_id": r["log_id"], "date": r["date"], "project_id": r["project_id"],
                      "task_id": r["task_id"], "hours": float(r["actual_hours"]),
                      "toggl": f"{r['toggl_project']} / {r['toggl_description'] or '説明なし'}",
                      "hms": A.fmt_hms(int(r["duration_seconds"]))} for r in res["rows"]],
            "ask": asked,
            "unmapped": [x for x in res["unmapped"] if x not in asked],
            "skipped": [f"{x}：{why}" for x, why in res["skipped"]],
            "conflicts": [x for x, _ in res["conflicts"]],
            "warnings": list(dict.fromkeys(res["warnings"])),
            "log_file": logp,
        }

    # ---- plan
    def plan(self, date, capacity, mood, days):
        p, tables, (logp, _, _, synced), warns = self.load()
        today = A.parse_date(date) if date else dt.date.today()
        if today is None:
            raise ValueError("日付は YYYY-MM-DD で指定してください．")
        cap = float(capacity) if str(capacity or "").strip() else None
        pl = A.Planner(tables, self.settings, today, cap_today=cap, mood=mood or None,
                       days=int(days) if days else None).run()
        text = A.render(pl, self.source_desc(p))
        for w in warns:
            text += f"\n- 注意：{w}"
        md = os.path.join(self.out_dir, f"plan_{today.isoformat()}.md")
        with open(md, "w", encoding="utf-8") as f:
            f.write(text)
        A.write_csv(pl, os.path.join(self.out_dir, f"allocations_{today.isoformat()}.csv"))
        cal = A.calendar_html(pl, self.settings)
        with open(os.path.join(self.out_dir, "calendar.html"), "w", encoding="utf-8") as f:
            f.write(cal)
        self.last_calendar = cal
        self.last_plan = text
        items = []
        for it in (pl.plan.get(today) or {}).get("items", []):
            pj = pl.projects.get(it["task"].pid)
            items.append({"id": it["task"].id, "label": it["task"].name or it["task"].id,
                          "project": (pj.name if pj and pj.name else it["task"].pid), "hours": it["hours"]})
        return {"html": md_to_html(text), "saved": md, "synced": synced, "date": today.isoformat(), "items": items}

    def log_tail(self, n):
        _, tables, (logp, header, rows, _), _ = self.load()
        keep = ["log_id", "date", "project_id", "task_id", "actual_hours", "notes"]
        out = []
        for r in rows[-n:][::-1]:
            out.append({k: r.get(k, "") for k in keep})
        return {"rows": out, "log_file": logp, "total": len(rows)}


# ---------------------------------------------------------------- http
def make_handler(app, token):
    class H(BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def _send(self, code, body, ctype="application/json; charset=utf-8"):
            data = body if isinstance(body, bytes) else body.encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)

        def _json(self, obj, code=200):
            self._send(code, json.dumps(obj, ensure_ascii=False))

        def _ok_token(self, q):
            return secrets.compare_digest(self.headers.get("X-Token", "") or (q.get("t", [""])[0]), token)

        def do_GET(self):
            u = urlparse(self.path)
            q = parse_qs(u.query)
            if not self._ok_token(q):
                return self._send(403, "forbidden", "text/plain")
            app.last_seen = time.time()
            try:
                if u.path == "/":
                    return self._send(200, PAGE.replace("__TOKEN__", token), "text/html; charset=utf-8")
                if u.path == "/calendar":
                    with app.lock:
                        if app.last_calendar is None:
                            app.plan(None, None, None, None)
                        return self._send(200, app.last_calendar, "text/html; charset=utf-8")
                if u.path == "/api/state":
                    with app.lock:
                        return self._json(app.state())
                if u.path == "/api/log":
                    with app.lock:
                        return self._json(app.log_tail(int(q.get("n", ["60"])[0])))
                return self._send(404, "not found", "text/plain")
            except Exception as ex:  # noqa: BLE001
                return self._json({"error": str(ex) or ex.__class__.__name__}, 400)

        def do_POST(self):
            u = urlparse(self.path)
            q = parse_qs(u.query)
            if not self._ok_token(q):
                return self._send(403, "forbidden", "text/plain")
            n = int(self.headers.get("Content-Length") or 0)
            raw = self.rfile.read(n) if n else b""
            if u.path == "/api/bye":            # ウィンドウを閉じた（または再読み込み）合図
                app.bye_at = time.time()
                return self._json({"ok": True})
            app.last_seen = time.time()
            try:
                if u.path == "/api/ping":
                    return self._json({"ok": True})
                if u.path == "/api/quit":
                    self._json({"ok": True})
                    threading.Thread(target=self.server.shutdown, daemon=True).start()
                    return None
                if u.path == "/api/folder/pick":   # 選ぶ画面の間はほかの操作を止めない
                    return self._json({"path": app.pick_folder()})
                with app.lock:
                    if u.path == "/api/sheet/preview":
                        name = self.headers.get("X-Filename", "planner.xlsx")
                        name = bytes(name, "latin-1").decode("utf-8", "replace")
                        return self._json(app.sheet_preview(name, raw))
                    body = json.loads(raw.decode("utf-8") or "{}")
                    if u.path == "/api/sheet/apply":
                        return self._json(app.sheet_apply(body.get("accept"), body.get("logs", True)))
                    if u.path == "/api/folder/set":
                        return self._json(app.set_folder(body.get("path", "")))
                    if u.path == "/api/rows":
                        return self._json(app.rows(body.get("tab")))
                    if u.path == "/api/specs":
                        return self._json(DS.field_specs(app.settings))
                    if u.path == "/api/row/save":
                        return self._json(app.save_row(body.get("tab"), body.get("row", {}), body.get("original_id")))
                    if u.path == "/api/row/delete":
                        return self._json(app.delete_row(body.get("tab"), body.get("id")))
                    if u.path == "/api/task/done":
                        return self._json(app.task_done(body.get("ids", []), body.get("done", True), body.get("restore")))
                    if u.path in ("/api/toggl/preview", "/api/toggl/commit"):
                        return self._json(app.toggl(body.get("files", []), body.get("log_date"),
                                                    body.get("answers", {}), u.path.endswith("commit")))
                    if u.path == "/api/plan":
                        return self._json(app.plan(body.get("date"), body.get("capacity"), body.get("mood"),
                                                   body.get("days")))
                return self._send(404, "not found", "text/plain")
            except Exception as ex:  # noqa: BLE001  画面に理由を返す
                return self._json({"error": str(ex) or ex.__class__.__name__}, 400)
    return H


def find_app_browser():
    cands = []
    for env in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
        base = os.environ.get(env)
        if base:
            cands += [os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"),
                      os.path.join(base, "Google", "Chrome", "Application", "chrome.exe")]
    for name in ("msedge", "microsoft-edge", "google-chrome", "chromium", "chromium-browser"):
        p = shutil.which(name)
        if p:
            cands.append(p)
    for c in cands:
        if c and os.path.exists(c):
            return c
    return None


def profile_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "ScheduleApp", "browser")


def open_window(url):
    """アプリ用ウィンドウを開く．専用の設定フォルダで開いたときは，そのプロセスを返す（閉じたら終わる）．"""
    b = find_app_browser()
    if b:
        try:
            return subprocess.Popen([b, f"--app={url}", "--window-size=1400,900",
                                     f"--user-data-dir={profile_dir()}", "--no-first-run",
                                     "--no-default-browser-check"])
        except OSError:
            pass
    webbrowser.open(url)
    return None


def main(argv=None):
    ap = argparse.ArgumentParser(description="スケジュール演算アプリのウィンドウ版")
    ap.add_argument("--settings", default=os.path.join(A.APP_DIR, "settings.json"))
    ap.add_argument("--input", help="管理シートの xlsx（省略時はアプリのデータ）")
    ap.add_argument("--port", type=int, default=0)
    ap.add_argument("--no-window", action="store_true", help="ウィンドウを開かず URL を表示する")
    a = ap.parse_args(argv)
    settings_path = os.path.abspath(a.settings)
    input_path = os.path.abspath(a.input) if a.input else None
    # アプリのフォルダを使用中にしない（動いている間もフォルダを消したり移したりできるように）
    try:
        os.chdir(os.path.expanduser("~"))
    except OSError:
        os.chdir(tempfile.gettempdir())
    app = App(settings_path, input_path)
    token = secrets.token_urlsafe(16)
    srv = ThreadingHTTPServer(("127.0.0.1", a.port), make_handler(app, token))
    url = f"http://127.0.0.1:{srv.server_address[1]}/?t={token}"

    def watchdog():
        while True:
            time.sleep(1)
            now = time.time()
            if app.bye_at and now - app.bye_at > BYE_SECONDS and app.last_seen < app.bye_at:
                srv.shutdown()
                return
            if now - app.last_seen > IDLE_SECONDS:
                srv.shutdown()
                return

    def wait_browser(proc):
        t0 = time.time()
        proc.wait()
        if time.time() - t0 > 5:      # すぐ終わったときは既存のウィンドウに渡しただけなので待たない
            srv.shutdown()

    if not a.no_window:
        threading.Thread(target=watchdog, daemon=True).start()
        proc = open_window(url)
        if proc is not None:
            threading.Thread(target=wait_browser, args=(proc,), daemon=True).start()
    print(url, flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    srv.server_close()


# ---------------------------------------------------------------- page
PAGE = r"""<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8"><title>スケジュール演算</title><link rel="icon" type="image/png" href="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAABb0lEQVR42mNgIADMHQMFgNgBig2IUG+ApF6AgVIANeg/FO8nQv1+JPUOQ88BqsmvFYC4H4j3g7B25J7zMAONPQrew8RxYZAamHqQXiQ5kJkKhCxPAOL/yFgr6gjMN/+NvCr+o8ujY5AamHqQXixqEnBZ7oDNQBo4AIQdsDlgPTbF6vE3/usFzQNjnbCNBB0AUgNTD9KLQ916bA74T0886oDB54Api3f8pxcA2TXqAIIOePrqw//TVx+i4BsPXuCUA4mBAEgNLrlRB5DkgE9ffoA1IuM377/glAOJgQBIDS45khzw49dvsEZk/PX7T7Dcv3eP/v+7cxQVA8VAAKQGXR/ILKpGwZ+dXf9/FouhYJAY3dLAyHDAgKeBAc8FA1IO/Pj5m+YOANmBywH3r995QnMHgOwA2YXNAQkL1x1ECQVqA5DZIDtAdmFtmgMl5oMUgFxJTYeAzAKZCbV8Pt7OCch1oCACxROV8X2cPh/RAAD1WaUq5dlVuQAAAABJRU5ErkJggg==">
<style>
:root{--line:#d9dde3;--muted:#6b7280;--accent:#2563eb;--bg2:#f6f7f9}
*{box-sizing:border-box}html,body{height:100%;margin:0}
body{font-family:"Yu Gothic UI","Meiryo",system-ui,sans-serif;color:#1f2937;display:flex;flex-direction:column}
header{display:flex;align-items:center;gap:6px;padding:8px 12px;border-bottom:1px solid var(--line)}
header h1{font-size:16px;margin:0 14px 0 0}
.tab{border:none;background:none;padding:8px 14px;font:inherit;cursor:pointer;border-bottom:3px solid transparent}
.tab.on{border-bottom-color:var(--accent);color:var(--accent);font-weight:600}
#status{margin-left:auto;font-size:12px;color:var(--muted)}
.wrap{flex:1;display:flex;min-height:0}
aside{width:290px;border-right:1px solid var(--line);padding:12px;overflow:auto;background:var(--bg2);font-size:13px}
aside h2{font-size:14px;margin:14px 0 6px}aside h2:first-child{margin-top:0}
label{display:block;margin:8px 0 2px;color:var(--muted);font-size:12px}
input[type=text],input[type=date],input[type=number],select{width:100%;padding:5px 6px;border:1px solid var(--line);border-radius:5px;font:inherit;background:#fff}
button.btn{font:inherit;padding:6px 12px;border:1px solid var(--line);border-radius:6px;background:#fff;cursor:pointer;margin-top:8px}
button.primary{background:var(--accent);color:#fff;border-color:var(--accent)}
button:disabled{opacity:.5;cursor:default}
.small{font-size:12px;color:var(--muted);word-break:break-all}
main{flex:1;min-width:0;position:relative}
.pane{position:absolute;inset:0;overflow:auto;padding:14px 18px;display:none}
.pane.on{display:block}
#toast{position:fixed;left:50%;transform:translateX(-50%);bottom:calc(70px + env(safe-area-inset-bottom));z-index:60;background:#1f2937;color:#fff;padding:9px 14px;border-radius:10px;font-size:14px;box-shadow:0 4px 14px rgba(0,0,0,.3);display:flex;gap:12px;align-items:center;max-width:92vw}
#toast[hidden]{display:none}#toast button{font:inherit;background:none;border:1px solid #9ca3af;color:#fff;border-radius:6px;padding:3px 9px;cursor:pointer}
button.done{font:inherit;font-size:12px;padding:2px 9px;border:1px solid #16a34a;color:#15803d;background:#fff;border-radius:6px;cursor:pointer;white-space:nowrap}
button.done:hover{background:#dcfce7}
#todayBox{border:1px solid var(--line);border-radius:8px;padding:8px 12px;margin-bottom:12px;background:#f9fafb}
#todayBox h2{margin:2px 0 6px!important;border:none!important}#todayBox table{width:100%}
.ot label{display:flex;gap:8px;align-items:flex-start;margin:4px 0;color:inherit;font-size:13px}.ot .pj{font-weight:600;margin-top:10px}
#pane-cal{padding:0}#pane-cal iframe{border:0;width:100%;height:100%}
table.md,table.grid{border-collapse:collapse;font-size:13px;margin:6px 0}
table.md td,table.md th,table.grid td,table.grid th{border:1px solid var(--line);padding:4px 7px;text-align:left;vertical-align:top}
table.md th,table.grid th{background:var(--bg2)}
#plan h1{font-size:18px}#plan h2{font-size:15px;margin-top:18px;border-bottom:1px solid var(--line);padding-bottom:3px}
#plan ul{margin:4px 0;padding-left:20px}#plan li{margin:2px 0}.note{background:#fff7ed;padding:6px;border-radius:5px}
.drop{border:2px dashed var(--line);border-radius:8px;padding:18px;text-align:center;color:var(--muted);background:#fff;cursor:pointer}
.drop.over{border-color:var(--accent);background:#eff6ff}
.msg{padding:8px 10px;border-radius:6px;margin:8px 0;font-size:13px}
.err{background:#fee2e2}.ok{background:#dcfce7}.warn{background:#fef3c7}
ul.plain{padding-left:18px;margin:4px 0}
header .quit{margin:0 0 0 10px;padding:4px 12px}
header .hbtn{margin:0 0 0 6px;padding:4px 12px}header .hbtn.on{background:var(--accent);color:#fff;border-color:var(--accent)}
body.noaside aside{display:none}
.split{display:flex;gap:16px;align-items:flex-start}
.split .list{flex:1;min-width:0}
.split .form{width:390px;flex:none;position:sticky;top:0;background:var(--bg2);border:1px solid var(--line);border-radius:8px;padding:10px 12px;display:none}
.split .form.on{display:block}
.form textarea{width:100%;min-height:60px;padding:5px 6px;border:1px solid var(--line);border-radius:5px;font:inherit}
.form input[type=time]{padding:5px 6px;border:1px solid var(--line);border-radius:5px;font:inherit}
.sub{border:1px solid var(--line);background:#fff;padding:5px 12px;border-radius:6px;font:inherit;cursor:pointer}
.sub.on{background:var(--accent);color:#fff;border-color:var(--accent)}
table.grid tr.row{cursor:pointer}table.grid tr.row:hover td{background:#eff6ff}table.grid tr.sel td{background:#dbeafe}
tr.dim td{color:var(--muted)}
.days label{display:inline-block;margin:4px 8px 0 0;color:inherit}
details{margin:4px 0}summary{cursor:pointer}
.req{color:#dc2626}
</style></head><body class="noaside">
<header><h1>スケジュール演算</h1>
<button class="tab on" data-p="cal">予定表</button><button class="tab" data-p="plan">計画</button>
<button class="tab" data-p="data">プロジェクト・タスク・イベント</button>
<button class="tab" data-p="import">Toggl 取り込み</button><button class="tab" data-p="log">作業ログ</button>
<span id="status"></span><button class="btn hbtn" id="recalcBtn" onclick="runPlan()" title="今の条件で計算し直す">再計算</button><button class="btn hbtn" id="asideBtn" onclick="toggleAside()" title="データフォルダと計算の条件の欄を開閉する">設定</button><button class="btn quit" onclick="quitApp()">終了</button></header>
<div class="wrap">
<aside>
  <h2>データフォルダ</h2>
  <div id="inputInfo" class="small">読み込み中…</div>
  <button class="btn" onclick="pickFolder()">フォルダを選ぶ</button>
  <details><summary class="small">パスを入力する</summary>
    <input type="text" id="folderPath" placeholder="例 C:\Users\you\Documents\schedule-data">
    <button class="btn" onclick="setFolder(folderPath.value)">保存</button></details>
  <div id="folderMsg"></div>
  <h2>計算の条件</h2>
  <label>計画日</label><input type="date" id="date">
  <label>今日の稼働時間（空欄＝予定から自動）</label><input type="number" id="cap" step="0.25" min="0">
  <label>気分・体調</label><select id="mood"><option value="">普通</option><option value="low">低調（x0.75）</option></select>
  <label>計算期間（日）</label><input type="number" id="days" value="28" min="1" max="120">
  <button class="btn primary" id="runBtn" onclick="runPlan()">計算する</button>
  <div id="planMsg"></div>
  <h2>作業ログ</h2>
  <div id="logInfo" class="small"></div>
</aside>
<main>
  <div class="pane on" id="pane-cal"><iframe id="calFrame"></iframe></div>
  <div class="pane" id="pane-plan"><div id="plan"><p class="small">計算すると結果がここに出ます（右上の「再計算」）．</p></div></div>
  <div class="pane" id="pane-data">
    <details id="sheetBox"><summary><b>管理シート（xlsx）を読み込む</b></summary>
      <div class="small" style="margin:6px 0">今の管理シートと同じ形式の xlsx を選ぶと，ID で突き合わせて増えた行・変わった行を示します．確かめてから反映します．xlsx 自体は変更しません．</div>
      <div class="drop" id="sheetDrop">ここに xlsx をドラッグ＆ドロップ，またはクリックして選ぶ</div>
      <input type="file" id="sheetFile" accept=".xlsx" style="display:none">
      <div id="sheetOut"></div>
    </details>
    <div style="margin:10px 0 8px">
      <button class="sub on" data-t="events">イベント</button> <button class="sub" data-t="tasks">タスク</button> <button class="sub" data-t="projects">プロジェクト</button>
      <button class="btn primary" style="margin:0 0 0 14px" onclick="editRow(null)">新しく追加</button>
      <input type="text" id="q" placeholder="絞り込み（名前・ID・メモ）" style="width:220px;margin-left:10px">
      <label style="display:inline;margin-left:8px"><input type="checkbox" id="showAll"> 終わったものも表示</label>
    </div>
    <div class="split"><div class="list" id="rowList"></div><div class="form" id="rowForm"></div></div>
  </div>
  <div class="pane" id="pane-import">
    <h2 style="margin-top:0">Toggl の CSV を取り込む</h2>
    <div class="drop" id="drop">ここに CSV をドラッグ＆ドロップ，またはクリックして選ぶ（複数可）</div>
    <input type="file" id="csvFile" accept=".csv" multiple style="display:none">
    <div id="fileList" class="small" style="margin-top:6px"></div>
    <label>作業日（CSV に日付がないときに使う）</label><input type="date" id="logDate" style="width:200px">
    <div><button class="btn" id="prevBtn" onclick="toggl(false)" disabled>内容を確認</button>
    <button class="btn primary" id="commitBtn" onclick="toggl(true)" disabled>作業ログに追記</button></div>
    <div id="importOut"></div>
  </div>
  <div class="pane" id="pane-log"><div id="logOut"></div></div>
</main></div>
<div id="toast" hidden></div>
<script>
const T="__TOKEN__";let ST=null,FILES=[],NOTICE="";
async function api(path,body,raw,headers){
  const opt={method:body===undefined?"GET":"POST",headers:Object.assign({"X-Token":T},headers||{})};
  if(body!==undefined){opt.body=raw?body:JSON.stringify(body);if(!raw)opt.headers["Content-Type"]="application/json";}
  const r=await fetch(path,opt);const j=await r.json();if(!r.ok||j.error)throw new Error(j.error||r.statusText);return j;}
function esc(s){return String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));}
function show(p){document.querySelectorAll(".tab").forEach(b=>b.classList.toggle("on",b.dataset.p===p));
  document.querySelectorAll(".pane").forEach(x=>x.classList.toggle("on",x.id==="pane-"+p));if(p==="log")loadLog();if(p==="data")loadRows();}
document.querySelectorAll(".tab").forEach(b=>b.onclick=()=>show(b.dataset.p));
function status(t){document.getElementById("status").textContent=t;}
async function loadState(){
  try{ST=await api("/api/state");}catch(e){inputInfo.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';return;}
  let H='<div>'+esc(ST.data_dir)+'</div>';
  if(ST.source_kind==="store")H+='<div>プロジェクト '+(ST.counts.projects||0)+'・タスク '+(ST.counts.tasks||0)+'・イベント '+(ST.counts.events||0)+' 件</div>';
  else if(ST.source_kind==="xlsx")H+='<div class="msg warn">'+esc(ST.source)+' を直接読んでいます．「プロジェクト・タスク・イベント」タブで読み込むと，入力欄で編集できます．</div>';
  else H+='<div class="msg warn">データがまだありません．「プロジェクト・タスク・イベント」タブで管理シートの xlsx を読み込んでください．</div>';
  if(ST.notice)NOTICE=ST.notice;if(NOTICE)H+='<div class="msg ok">'+esc(NOTICE)+'</div>';
  inputInfo.innerHTML=H;
  if(ST.error)inputInfo.innerHTML+='<div class="msg err">'+esc(ST.error)+'</div>';
  logInfo.innerHTML=esc(ST.log_file)+'<br>'+ST.log_rows+' 行'+(ST.log_last_date?'，最新 '+ST.log_last_date:'');
  if(!date.value)date.value=ST.today;}
async function pickFolder(){status("フォルダを選んでいます…");
  try{const j=await api("/api/folder/pick",{});if(j.path)await setFolder(j.path);}catch(e){folderMsg.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';}
  status("");}
async function setFolder(p){folderMsg.innerHTML="";
  try{const j=await api("/api/folder/set",{path:p});
    folderMsg.innerHTML='<div class="msg ok">データフォルダを変えました'+(j.copied.length?'（前のフォルダから '+esc(j.copied.join("，"))+' をコピー）':'')+'</div>';
    await loadState();if(ST.source)await runPlan();if(document.getElementById("pane-data").classList.contains("on"))loadRows();}
  catch(e){folderMsg.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';}}
function quitApp(){api("/api/quit",{}).catch(()=>{});document.body.innerHTML='<p style="padding:30px">終了しました．このウィンドウを閉じてください．</p>';setTimeout(()=>window.close(),300);}
window.addEventListener("pagehide",()=>{try{navigator.sendBeacon("/api/bye?t="+T,"");}catch(e){}});
function toggleAside(open){if(open===undefined)open=document.body.classList.contains("noaside");
  document.body.classList.toggle("noaside",!open);asideBtn.classList.toggle("on",open);}
async function runPlan(){runBtn.disabled=recalcBtn.disabled=true;status("計算中…");planMsg.innerHTML="";
  try{const j=await api("/api/plan",{date:date.value,capacity:cap.value,mood:mood.value,days:days.value});
    plan.innerHTML=todayHtml(j)+j.html;calFrame.src="/calendar?t="+T+"&v="+Date.now();
    planMsg.innerHTML='<div class="msg ok">計算しました'+(j.synced?'（シートから '+j.synced+' 行を作業ログに追記）':'')+'</div>';
    await loadState();}
  catch(e){planMsg.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';toggleAside(true);}
  runBtn.disabled=recalcBtn.disabled=false;status("");}
// ---- タスクを完了にする（配分の横のボタン・取り込み後のチェック）
function todayHtml(j){if(!j.items||!j.items.length)return"";
  return'<div id="todayBox"><h2>'+esc(j.date)+' の配分</h2><table class="md">'+j.items.map(it=>'<tr><td><span class="small">'+esc(it.project)+'</span><br>'+esc(it.label)+' <span class="small">'+esc(it.id)+'</span></td><td style="white-space:nowrap">'+(Math.round(it.hours*100)/100)+'h</td><td><button class="done" onclick="markDone(\''+esc(it.id)+'\',this)">完了</button></td></tr>').join("")+'</table></div>';}
let toastTimer=null;
function toast(html,undo){const el=document.getElementById("toast");el.innerHTML='<span>'+html+'</span>'+(undo?'<button id="undoBtn">元に戻す</button>':'');el.hidden=false;
  if(undo)document.getElementById("undoBtn").onclick=undo;clearTimeout(toastTimer);toastTimer=setTimeout(()=>{el.hidden=true;},undo?9000:4000);}
async function markDone(ids,btn){if(typeof ids==="string")ids=[ids];if(!ids.length)return false;if(btn)btn.disabled=true;
  try{const j=await api("/api/task/done",{ids:ids,done:true});
    const what=j.tasks.length===1?"「"+esc(j.tasks[0].name)+"」":j.tasks.length+" 件のタスク";
    const restore={};j.tasks.forEach(t=>restore[t.id]=t.prev);
    toast(what+"を完了にしました",async()=>{document.getElementById("toast").hidden=true;
      try{await api("/api/task/done",{ids:j.tasks.map(t=>t.id),done:false,restore:restore});toast("元に戻しました");await afterDone();}catch(e){alert(e.message);}});
    await afterDone();return true;}
  catch(e){alert(e.message);if(btn)btn.disabled=false;return false;}}
async function afterDone(){SPECS=null;await loadState();if(document.getElementById("pane-data").classList.contains("on"))await loadRows();await runPlan();}
async function doneChecked(btn){const ids=[...document.querySelectorAll("#openTasks input:checked")].map(x=>x.value);
  if(!ids.length){alert("終わったタスクにチェックを入れてください．");return;}
  if(await markDone(ids,btn)){document.querySelectorAll("#openTasks input:checked").forEach(x=>{x.disabled=true;x.closest("label").style.opacity=.5;});btn.disabled=false;}}
// ---- toggl
drop.onclick=()=>csvFile.click();
drop.ondragover=e=>{e.preventDefault();drop.classList.add("over");};
drop.ondragleave=()=>drop.classList.remove("over");
drop.ondrop=e=>{e.preventDefault();drop.classList.remove("over");addFiles(e.dataTransfer.files);};
csvFile.onchange=()=>addFiles(csvFile.files);
async function addFiles(list){FILES=[];for(const f of list){FILES.push({name:f.name,content:await f.text()});}
  fileList.textContent=FILES.map(f=>f.name).join("，");prevBtn.disabled=commitBtn.disabled=!FILES.length;importOut.innerHTML="";
  if(FILES.length)toggl(false);}
function answers(){const a={};document.querySelectorAll("select[data-label]").forEach(s=>{if(s.value)a[s.dataset.label]=s.value;});return a;}
function options(){let o='<option value="">記録しない</option>';
  (ST?ST.projects:[]).filter(p=>p.status!=="done").forEach(p=>{o+='<option value="'+esc(p.id)+'">'+esc(p.id+" "+p.name)+'</option>';
    (ST.tasks||[]).filter(t=>t.pid===p.id).forEach(t=>o+='<option value="'+esc(t.id)+'">　'+esc(t.id+" "+t.name)+'</option>');});
  return o;}
async function toggl(commit){prevBtn.disabled=commitBtn.disabled=true;status(commit?"追記中…":"確認中…");
  const keep=answers();
  try{const j=await api(commit?"/api/toggl/commit":"/api/toggl/preview",{files:FILES,log_date:logDate.value,answers:keep});
    if(j.need_date){importOut.innerHTML='<div class="msg warn">'+esc(j.need_date)+' には日付がありません．作業日を入れて「内容を確認」を押してください．</div>';logDate.focus();}
    else renderImport(j,commit,keep);
    if(commit&&!j.need_date){FILES=[];fileList.textContent="";await loadState();await runPlan();}
  }catch(e){importOut.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';}
  prevBtn.disabled=commitBtn.disabled=!FILES.length;status("");}
function renderImport(j,commit,keep){let H="";
  if(commit)H+='<div class="msg ok">作業ログに '+j.rows.length+' 行を追記し，予定表と計画に反映しました．</div>';
  H+='<h3>'+(commit?'追記した行':'追記する行')+'（'+j.rows.length+'件）</h3>';
  if(j.rows.length){H+='<table class="grid"><tr><th>log_id</th><th>日付</th><th>project</th><th>Task</th><th>時間</th><th>Toggl</th></tr>';
    j.rows.forEach(r=>H+='<tr><td>'+esc(r.log_id)+'</td><td>'+esc(r.date)+'</td><td>'+esc(r.project_id)+'</td><td>'+esc(r.task_id)+'</td><td>'+esc(r.hms)+'</td><td>'+esc(r.toggl)+'</td></tr>');H+='</table>';}
  if(j.ask.length&&!commit){H+='<h3>記録先を選んでください</h3><table class="grid">';
    j.ask.forEach(l=>H+='<tr><td>'+esc(l)+'</td><td><select data-label="'+esc(l)+'">'+options()+'</select></td></tr>');
    H+='</table><div class="small">選んだら「内容を確認」で反映を確かめ，「作業ログに追記」を押します．選んだ記録先は作業ログに残り，次回から自動で使われます．</div>';}
  if(j.unmapped.length)H+='<h3>記録しない行</h3><ul class="plain">'+j.unmapped.map(x=>'<li>'+esc(x)+'</li>').join("")+'</ul>';
  if(j.conflicts.length)H+='<h3>確認が必要な行（記録しない）</h3><ul class="plain">'+j.conflicts.map(x=>'<li>'+esc(x)+'：同じファイルの同じ作業が時間違いで記録済み</li>').join("")+'</ul>';
  if(j.skipped.length)H+='<h3>取り込まない行</h3><ul class="plain">'+j.skipped.map(x=>'<li>'+esc(x)+'</li>').join("")+'</ul>';
  j.warnings.forEach(w=>H+='<div class="msg warn">'+esc(w)+'</div>');
  if(commit&&j.open_tasks&&j.open_tasks.length){let last=null;H+='<h3>終わったタスクにチェック</h3><div class="small">今回記録したプロジェクトの，まだ終わっていないタスクです．</div><div class="ot" id="openTasks">';
    j.open_tasks.forEach(t=>{if(t.pid!==last){H+='<div class="pj">'+esc(t.project)+'</div>';last=t.pid;}
      H+='<label><input type="checkbox" value="'+esc(t.id)+'"><span>'+esc(t.name)+' <span class="small">'+esc(t.id)+(t.deadline?' ・ 期限 '+esc(t.deadline):'')+(t.logged?' ・ 今回の記録あり':'')+'</span></span></label>';});
    H+='</div><button class="btn primary" onclick="doneChecked(this)">チェックしたタスクを完了にする</button>';}
  importOut.innerHTML=H;
  document.querySelectorAll("select[data-label]").forEach(s=>{if(keep[s.dataset.label])s.value=keep[s.dataset.label];});}
// ---- プロジェクト・タスク・イベント
let SPECS=null,TAB="events",ROWS=[],EDIT=null,PENDING=null;
document.querySelectorAll(".sub").forEach(b=>b.onclick=()=>{TAB=b.dataset.t;document.querySelectorAll(".sub").forEach(x=>x.classList.toggle("on",x===b));closeForm();loadRows();});
q.oninput=renderRows;showAll.onchange=renderRows;
const COLS={events:[["event_id","ID"],["event_name","名前"],["event_type","種類"],["start_date","開始日"],["end_date","終了日"],["time","時刻"],["recurrence","繰り返し"],["status","状態"]],
  tasks:[["task_id","ID"],["project_id","プロジェクト"],["task_name","名前"],["status","状態"],["task_type","種類"],["deadline","期限"],["remaining_hours","残り(h)"]],
  projects:[["project_id","ID"],["project_name","名前"],["status","状態"],["importance","重要度"],["next_milestone","次の区切り"]]};
const WD=[["MO","月"],["TU","火"],["WE","水"],["TH","木"],["FR","金"],["SA","土"],["SU","日"]];
function recText(v){if(!v)return"";const m=/BYDAY=([A-Z,]+)/.exec(v.toUpperCase());const iv=/INTERVAL=(\d+)/.exec(v.toUpperCase());
  const d=m?m[1].split(",").map(x=>(WD.find(w=>w[0]===x)||[x,x])[1]).join(""):"";return(iv&&iv[1]!=="1"?iv[1]+"週ごと":"毎週")+(d?" "+d:"");}
function idNum(x){const m=String(x||"").match(/\d+/g);return m?m.map(Number):[0];}
function cmpId(a,b){const x=idNum(a),y=idNum(b);for(let i=0;i<Math.max(x.length,y.length);i++){const d=(x[i]||0)-(y[i]||0);if(d)return d;}return 0;}
async function loadRows(){try{if(!SPECS)SPECS=await api("/api/specs",{});const j=await api("/api/rows",{tab:TAB});ROWS=j.rows;renderRows();}
  catch(e){rowList.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';}}
function pjName(id){const p=(ST&&ST.projects||[]).find(x=>x.id===id);return p&&p.name&&p.name!==id?id+" "+p.name:(id||"");}
function finished(r){const t=ST?ST.today:"";if(TAB==="events")return r.status==="cancelled"||((r.end_date||r.start_date||"")<t);return r.status==="done";}
function renderRows(){const key=SPECS[TAB].key,qq=q.value.trim().toLowerCase();
  let rs=ROWS.filter(r=>(showAll.checked||!finished(r))&&(!qq||(Object.values(r).join(" ")+(TAB==="tasks"?" "+pjName(r.project_id):"")).toLowerCase().includes(qq)));
  if(TAB==="events")rs.sort((a,b)=>(a.start_date||"").localeCompare(b.start_date||"")||cmpId(a.event_id,b.event_id));else rs.sort((a,b)=>cmpId(a[key],b[key]));
  let H='<div class="small">'+rs.length+' 件（全 '+ROWS.length+' 件）．行を押すと編集できます．</div><table class="grid"><tr>'+COLS[TAB].map(c=>'<th>'+c[1]+'</th>').join("")+'</tr>';
  rs.forEach(r=>{H+='<tr class="row'+(finished(r)?' dim':'')+(EDIT&&EDIT===r[key]?' sel':'')+'" data-id="'+esc(r[key])+'">'+COLS[TAB].map(c=>{let v=r[c[0]];
      if(c[0]==="time")v=(r.start_time||r.end_time)?(r.start_time||"")+"–"+(r.end_time||""):"終日";
      if(c[0]==="project_id"&&TAB==="tasks")v=pjName(v);if(c[0]==="recurrence")v=recText(v);return'<td>'+esc(v)+'</td>';}).join("")+'</tr>';});
  rowList.innerHTML=H+'</table>';
  rowList.querySelectorAll("tr.row").forEach(tr=>tr.onclick=()=>editRow(tr.dataset.id));}
function closeForm(){EDIT=null;rowForm.classList.remove("on");rowForm.innerHTML="";}
function projOptions(cur){let o='';(ST?ST.projects:[]).slice().sort((a,b)=>(a.status==="done")-(b.status==="done")||cmpId(a.id,b.id)).forEach(p=>o+='<option value="'+esc(p.id)+'"'+(p.id===cur?' selected':'')+'>'+esc(p.id+" "+p.name)+(p.status==="done"?"（done）":"")+'</option>');return o;}
function editRow(id){const sp=SPECS[TAB],key=sp.key;const r=id?ROWS.find(x=>x[key]===id):Object.assign({},sp.defaults);if(!r)return;EDIT=id;
  let H='<h3 style="margin:0 0 6px">'+(id?esc(id)+' を編集':'新しい'+sp.label)+'</h3>';
  sp.fields.forEach(f=>{const v=r[f.name]||"",n='f_'+f.name,lab='<label>'+esc(f.label)+(f.required?' <span class="req">*</span>':'')+'</label>';
    if(f.type==="id"){H+='<label>'+esc(f.label)+'</label><div class="small">'+(id?esc(v):'保存すると自動で付きます')+'</div>';return;}
    if(f.type==="textarea")H+=lab+'<textarea id="'+n+'">'+esc(v)+'</textarea>';
    else if(f.type==="select")H+=lab+'<select id="'+n+'">'+f.options.map(o=>'<option'+(o===v?' selected':'')+'>'+esc(o)+'</option>').join("")+(f.options.includes(v)?'':'<option selected>'+esc(v)+'</option>')+'</select>';
    else if(f.type==="choice"){const opts=f.options.slice();if(v&&!opts.includes(v))opts.push(v);
      H+=lab+'<select id="'+n+'" onchange="choiceChange(this)">'+opts.map(o=>'<option'+(o===v?' selected':'')+'>'+esc(o)+'</option>').join("")+
        '<option value="__new__">＋ 新しい種類を追加…</option></select><input type="text" id="'+n+'_new" placeholder="新しい種類の名前" style="display:none;margin-top:4px">';}
    else if(f.type==="project")H+=lab+'<select id="'+n+'">'+(v?'':'<option value="">選んでください</option>')+projOptions(v)+'</select>';
    else if(f.type==="bool")H+=lab+'<select id="'+n+'"><option value="true"'+(v!=="false"?' selected':'')+'>する</option><option value="false"'+(v==="false"?' selected':'')+'>しない</option></select>';
    else if(f.type==="recurrence"){const U=v.toUpperCase(),iv=(/INTERVAL=(\d+)/.exec(U)||[0,"1"])[1],days=((/BYDAY=([A-Z,]+)/.exec(U)||[0,""])[1]).split(",");
      H+=lab+'<select id="rec_kind"><option value="">なし</option><option value="1"'+(v&&iv==="1"?' selected':'')+'>毎週</option><option value="2"'+(v&&iv==="2"?' selected':'')+'>2週ごと</option></select><div class="days">'+WD.map(w=>'<label><input type="checkbox" class="rec_day" value="'+w[0]+'"'+(days.includes(w[0])?' checked':'')+'>'+w[1]+'</label>').join("")+'</div><div class="small">曜日を選ばなければ開始日の曜日．終了日まで繰り返します．</div>';}
    else H+=lab+'<input type="'+(f.type==="number"?"number":f.type==="date"?"date":f.type==="time"?"time":"text")+'"'+(f.type==="number"?' step="0.25" min="0"':'')+' id="'+n+'" value="'+esc(v)+'">';});
  H+='<div id="formMsg"></div><button class="btn primary" onclick="saveRow()">保存</button> <button class="btn" onclick="closeForm();renderRows()">閉じる</button>'+(id?' <button class="btn" style="float:right;color:#b91c1c" onclick="deleteRow()">削除</button>':'');
  rowForm.innerHTML=H;rowForm.classList.add("on");renderRows();}
function formValues(){const row={};SPECS[TAB].fields.forEach(f=>{if(f.type==="id")return;
    if(f.type==="recurrence"){const k=document.getElementById("rec_kind").value;const d=[...document.querySelectorAll(".rec_day:checked")].map(x=>x.value);
      row[f.name]=k?"FREQ=WEEKLY"+(k!=="1"?";INTERVAL="+k:"")+(d.length?";BYDAY="+d.join(","):""):"";return;}
    const el=document.getElementById("f_"+f.name);if(!el)return;
    if(f.type==="choice"&&el.value==="__new__"){row[f.name]=document.getElementById("f_"+f.name+"_new").value.trim();return;}
    row[f.name]=el.value;});return row;}
function choiceChange(sel){const t=document.getElementById(sel.id+"_new");t.style.display=sel.value==="__new__"?"block":"none";if(sel.value==="__new__")t.focus();}
async function saveRow(){formMsg.innerHTML="";
  try{const j=await api("/api/row/save",{tab:TAB,row:formValues(),original_id:EDIT});const key=SPECS[TAB].key;
    SPECS=null;await loadState();await loadRows();editRow(j.row[key]);await runPlan();formMsg.innerHTML='<div class="msg ok">保存し，予定表と計画に反映しました．</div>';}
  catch(e){formMsg.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';}}
async function deleteRow(){if(!confirm(EDIT+" を削除します．よろしいですか？（data フォルダの backup に前の状態が残ります）"))return;
  try{await api("/api/row/delete",{tab:TAB,id:EDIT});closeForm();await loadState();await loadRows();await runPlan();}
  catch(e){formMsg.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';}}
// ---- 管理シートの読み込み
sheetDrop.onclick=()=>sheetFile.click();
sheetDrop.ondragover=e=>{e.preventDefault();sheetDrop.classList.add("over");};
sheetDrop.ondragleave=()=>sheetDrop.classList.remove("over");
sheetDrop.ondrop=e=>{e.preventDefault();sheetDrop.classList.remove("over");if(e.dataTransfer.files[0])previewSheet(e.dataTransfer.files[0]);};
sheetFile.onchange=()=>{if(sheetFile.files[0])previewSheet(sheetFile.files[0]);sheetFile.value="";};
async function previewSheet(f){sheetOut.innerHTML='<div class="small">読み込み中…</div>';
  try{const buf=await f.arrayBuffer();const j=await api("/api/sheet/preview",buf,true,{"X-Filename":unescape(encodeURIComponent(f.name))});PENDING=j;renderSheet(j);}
  catch(e){sheetOut.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';}}
function renderSheet(j){let H='<h3>'+esc(j.name)+'</h3>',total=0;
  Object.keys(j.diff).forEach(t=>{const d=j.diff[t],lab=j.labels[t];total+=d.added.length+d.changed.length;
    if(!d.added.length&&!d.changed.length&&!d.only_local.length)return;
    H+='<details'+(j.first?'':' open')+'><summary>'+esc(lab)+'：増えた行 '+d.added.length+'，変わった行 '+d.changed.length+(d.only_local.length?'，シートにない行 '+d.only_local.length+'（そのまま残す）':'')+'</summary>';
    if(!j.first){d.added.forEach(id=>H+='<div><label style="display:inline;color:inherit"><input type="checkbox" class="acc" data-t="'+t+'" value="'+esc(id)+'" checked> 追加：'+esc(id)+' '+esc(d.names[id]||"")+'</label></div>');
      d.changed.forEach(c=>{H+='<div><label style="display:inline;color:inherit"><input type="checkbox" class="acc" data-t="'+t+'" value="'+esc(c.id)+'" checked> 変更：'+esc(c.id)+' '+esc(d.names[c.id]||"")+'</label><ul class="plain small">'+
        Object.entries(c.fields).map(([k,v])=>'<li>'+esc(k)+'：'+esc(String(v[0]).slice(0,60)||"（空）")+' → '+esc(String(v[1]).slice(0,60)||"（空）")+'</li>').join("")+'</ul></div>';});}
    H+='</details>';});
  if(j.new_logs)H+='<div><label style="display:inline;color:inherit"><input type="checkbox" id="accLogs" checked> 作業ログに '+j.new_logs+' 行を足す（log_id が未登録のもの）</label></div>';
  if(!total&&!j.new_logs){sheetOut.innerHTML=H+'<div class="msg ok">今のデータと同じです．反映するものはありません．</div>';return;}
  H+='<button class="btn primary" onclick="applySheet()">反映する</button>';sheetOut.innerHTML=H;}
async function applySheet(){let accept=null;if(!PENDING.first){accept={};document.querySelectorAll(".acc:checked").forEach(c=>(accept[c.dataset.t]=accept[c.dataset.t]||[]).push(c.value));}
  const logs=document.getElementById("accLogs")?document.getElementById("accLogs").checked:false;
  try{const j=await api("/api/sheet/apply",{accept:accept,logs:logs});PENDING=null;
    sheetOut.innerHTML='<div class="msg ok">反映しました：'+Object.entries(j.applied).map(([t,n])=>esc(SPECS_LABEL[t]||t)+' '+n+' 行').join("，")+(j.logs?'，作業ログ '+j.logs+' 行':'')+'</div>';
    SPECS=null;await loadState();await loadRows();await runPlan();}
  catch(e){sheetOut.innerHTML+='<div class="msg err">'+esc(e.message)+'</div>';}}
const SPECS_LABEL={projects:"プロジェクト",tasks:"タスク",events:"イベント",daily_reviews:"日次レビュー"};
async function loadLog(){try{const j=await api("/api/log?n=80");
  let H='<div class="small">'+esc(j.log_file)+'（全 '+j.total+' 行，新しい順に80行）</div><table class="grid"><tr><th>log_id</th><th>日付</th><th>project</th><th>Task</th><th>時間</th><th>notes</th></tr>';
  j.rows.forEach(r=>H+='<tr><td>'+esc(r.log_id)+'</td><td>'+esc(r.date)+'</td><td>'+esc(r.project_id)+'</td><td>'+esc(r.task_id)+'</td><td>'+(parseFloat(r.actual_hours)||0).toFixed(2)+'h</td><td>'+esc(r.notes)+'</td></tr>');
  logOut.innerHTML=H+'</table>';}catch(e){logOut.innerHTML='<div class="msg err">'+esc(e.message)+'</div>';}}
setInterval(()=>api("/api/ping",{}).catch(()=>status("アプリが止まりました．ウィンドウを閉じて開き直してください．")),10000);
(async()=>{await loadState();if(ST&&ST.source)await runPlan();else{show("data");sheetBox.open=true;toggleAside(true);}
  if(ST&&(ST.error||ST.notice))toggleAside(true);})();
</script></body></html>
"""


if __name__ == "__main__":
    main()
