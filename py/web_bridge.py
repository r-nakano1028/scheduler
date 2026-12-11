# -*- coding: utf-8 -*-
"""Web 版（ブラウザの中の Python）と画面をつなぐ．

PC 版の schedule_gui.App をそのまま使い，HTTP の代わりに call() で呼ぶ．
データは仮想フォルダ /data の CSV に置く．保存と同期は画面側（JavaScript）が受け持ち，
dump() で全データを受け取り，load() で全データを書き戻す．
"""
import csv
import json
import os
import shutil
import sys

APP = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, APP)
import schedule_app as A  # noqa: E402
import data_store as DS  # noqa: E402
import schedule_gui as G  # noqa: E402

DATA = "/data"
OUT = "/tmp/schedule-out"
TABLES = ["projects", "tasks", "events", "daily_reviews", "work_log"]
PC_FILES = {t + ".csv": t for t in TABLES}


class WebApp(G.App):
    def __init__(self, user_settings=None):
        self.user_settings = {}
        self.settings_path = None
        self.input_path = None
        self.last_calendar = None
        self.last_plan = None
        self.pending_sheet = None
        self.notice = None
        self.out_dir = OUT
        os.makedirs(OUT, exist_ok=True)
        os.makedirs(DATA, exist_ok=True)
        self.set_settings(user_settings or {})

    def set_settings(self, user_settings):
        self.user_settings = {k: v for k, v in (user_settings or {}).items()
                              if k not in ("data_dir", "log_file", "output_dir", "input_patterns")}
        s = A.merge_settings(A.DEFAULT_SETTINGS, self.user_settings)
        s["data_dir"] = DATA
        s["log_file"] = "work_log.csv"
        self.settings = s
        self.last_calendar = None

    def auto_import(self):   # Web 版は xlsx を自動では探さない
        return None


app = None

# 予定表のデータ（calendar_data の結果）を iPhone 用の画面でも使えるように残しておく
LAST = {"cal": None}
_calendar_data = A.calendar_data


def _keep_calendar_data(pl, settings):
    d = _calendar_data(pl, settings)
    LAST["cal"] = d
    return d


A.calendar_data = _keep_calendar_data


def init(user_settings_json="{}"):
    global app
    app = WebApp(json.loads(user_settings_json or "{}"))
    return "ok"


def _log_path():
    return A.log_path(app.settings)


def dump():
    """全データを {表: {header, rows}} で返す（JSON 文字列）．"""
    out = {}
    for t in TABLES:
        p = _log_path() if t == "work_log" else DS.tab_path(app.settings, t)
        if not os.path.exists(p):
            continue
        if t == "work_log":
            header, rows = A._read_log(p)
            header = header or []
        else:
            header, rows = DS.read_tab(app.settings, t)
        out[t] = {"header": [h for h in header if h], "rows": rows}
    return json.dumps(out, ensure_ascii=False)


def load(data_json):
    """全データを書き戻す．data にない表のファイルは消す．"""
    data = json.loads(data_json or "{}")
    for name in os.listdir(DATA):
        p = os.path.join(DATA, name)
        if os.path.isdir(p):
            shutil.rmtree(p, ignore_errors=True)
        else:
            os.remove(p)
    for t, tab in data.items():
        if t not in TABLES:
            continue
        header = list(tab.get("header") or [])
        rows = tab.get("rows") or []
        for r in rows:
            for c in r:
                if c and c not in header:
                    header.append(c)
        p = _log_path() if t == "work_log" else DS.tab_path(app.settings, t)
        with open(p, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(header)
            for r in rows:
                w.writerow([r.get(h, "") for h in header])
    app.last_calendar = None
    app.pending_sheet = None
    return "ok"


def set_settings(user_settings_json):
    app.set_settings(json.loads(user_settings_json or "{}"))
    return "ok"


def pc_import(files):
    """PC 版のデータフォルダの CSV（と settings.json）を読み込む．読んだ表は置き換える．"""
    done, settings, skipped = {}, None, []
    for f in files:
        name = os.path.basename(f["name"]).lower()
        text = f["content"].lstrip("﻿")
        if name == "settings.json":
            try:
                settings = {k: v for k, v in json.loads(text).items() if not k.startswith("_")}
            except ValueError:
                raise ValueError("settings.json を読めません．")
            continue
        t = PC_FILES.get(name)
        if not t:
            skipped.append(f["name"])
            continue
        p = _log_path() if t == "work_log" else DS.tab_path(app.settings, t)
        with open(p, "w", encoding="utf-8-sig", newline="") as fh:
            fh.write(text)
        if t == "work_log":
            _, rows = A._read_log(p)
        else:
            _, rows = DS.read_tab(app.settings, t)
        done[t] = len(rows)
    if not done and settings is None:
        raise ValueError("projects.csv・tasks.csv・events.csv・daily_reviews.csv・work_log.csv・settings.json のどれかを選んでください．")
    DS.ensure_store(app.settings)
    app.last_calendar = None
    return {"applied": done, "settings": settings, "skipped": skipped}


def call(path, body_json="null", raw=None, filename=None):
    """PC 版の /api/... と同じ形で呼ぶ．戻り値は JSON 文字列（失敗は {"error": ...}）．"""
    try:
        body = json.loads(body_json or "null") or {}
        r = _dispatch(path, body, raw, filename)
    except Exception as ex:  # noqa: BLE001  画面に理由を返す
        r = {"error": str(ex) or ex.__class__.__name__}
    return json.dumps(r, ensure_ascii=False)


def _dispatch(path, body, raw, filename):
    q = {}
    if "?" in path:
        path, qs = path.split("?", 1)
        q = dict(x.split("=", 1) for x in qs.split("&") if "=" in x)
    if path == "/api/state":
        st = app.state()
        st.pop("data_dir", None)
        st.pop("log_file", None)
        return st
    if path == "/api/log":
        return app.log_tail(int(q.get("n", "60")))
    if path == "/api/sheet/preview":
        if hasattr(raw, "to_py"):
            raw = raw.to_py()
        return app.sheet_preview(filename or "planner.xlsx", bytes(raw or b""))
    if path == "/api/sheet/apply":
        return app.sheet_apply(body.get("accept"), body.get("logs", True))
    if path == "/api/rows":
        return app.rows(body.get("tab"))
    if path == "/api/specs":
        return DS.field_specs(app.settings)
    if path == "/api/row/save":
        return app.save_row(body.get("tab"), body.get("row", {}), body.get("original_id"))
    if path == "/api/row/delete":
        return app.delete_row(body.get("tab"), body.get("id"))
    if path == "/api/task/done":
        return app.task_done(body.get("ids", []), body.get("done", True), body.get("restore"))
    if path in ("/api/toggl/preview", "/api/toggl/commit"):
        return app.toggl(body.get("files", []), body.get("log_date"), body.get("answers", {}),
                         path.endswith("commit"))
    if path == "/api/plan":
        return app.plan(body.get("date"), body.get("capacity"), body.get("mood"), body.get("days"))
    if path == "/api/pc/import":
        return pc_import(body.get("files", []))
    if path == "/api/ping":
        return {"ok": True}
    raise ValueError(f"{path} は Web 版では使えません．")


def mobile():
    """iPhone 用の画面に出す内容（予定表のデータと計画の文章）を JSON 文字列で返す．"""
    try:
        if not app.state().get("source"):
            return json.dumps({"empty": True})
        if app.last_calendar is None or LAST["cal"] is None:
            app.plan(None, None, None, None)
        return json.dumps({"cal": LAST["cal"], "plan": G.md_to_html(app.last_plan or "")}, ensure_ascii=False)
    except Exception as ex:  # noqa: BLE001
        return json.dumps({"error": str(ex) or ex.__class__.__name__}, ensure_ascii=False)


def calendar():
    if app.last_calendar is None:
        app.plan(None, None, None, None)
    return app.last_calendar


MUTATING = {"/api/sheet/apply", "/api/row/save", "/api/row/delete", "/api/task/done", "/api/toggl/commit", "/api/pc/import"}
