#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Schedule Management - Planner Data から日次・週次の配分を計算する（Python 3 標準ライブラリのみ）．

使い方の例:
    python schedule_app.py                         # アプリのデータを読み，今日の計画を出す
    python schedule_app.py --input planner.xlsx --date 2026-12-14
    python schedule_app.py --capacity 4            # 今日の稼働時間を 4h に指定
    python schedule_app.py --mood low              # 低調（稼働時間 x0.75）
    python schedule_app.py --ask                   # 日付・稼働時間・気分・Toggl 取り込みを対話で入力
    python schedule_app.py --toggl report.csv      # Toggl の CSV を取り込んでから計算
    python schedule_app.py --open                  # 予定表（output/calendar.html）をブラウザで開く
    python schedule_app.py --data-dir "D:\\schedule" # データフォルダを変える（次回以降も使う）
    python schedule_app.py --import-sheet planner.xlsx  # 管理シートの xlsx をアプリのデータに読み込む

1回の実行で「Toggl の取り込み → 配分の計算 → 予定表の作成」を行う．
pjt・タスク・イベントと作業ログはデータフォルダ（既定は ドキュメント/schedule-data）に CSV で持つ．
管理シートには書き込まない．結果は画面と output/ フォルダに出す．
"""
import argparse
import csv
import datetime as dt
import glob
import json
import math
import os
import re
import shutil
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

APP_DIR = os.path.dirname(os.path.abspath(__file__))
TABS = ["projects", "tasks", "events", "work_log", "daily_reviews"]
STEP = 0.25
EPS = 1e-9
WEEKDAY_JA = "月火水木金土日"
BYDAY = {"MO": 0, "TU": 1, "WE": 2, "TH": 3, "FR": 4, "SA": 5, "SU": 6}

DEFAULT_SETTINGS = {
    "weekday_hours": 6,
    "weekend_hours": 0,
    "work_weekdays": ["MO", "TU", "WE", "TH", "FR"],
    "horizon_days": 28,
    "low_mood_factor": 0.75,
    "estimation": {"history_limit": 30, "min_samples": 5, "prior_weight": 5, "bounds": [0.5, 3]},
    "deadline_buffer": {"min_workdays": 1, "size_fraction": 0.2, "uncertain_extra_workdays": 1,
                        "confidence_threshold": 0.6},
    "score_weights": {"importance": 4, "deadline_pressure": 5, "staleness": 2, "research": 0.5},
    "staleness_cap_days": 14,
    "deep_work": {"max_high_load_contexts": 2, "research_min_block_hours": 1.5,
                  "main_fraction_max": 0.6, "light_batch_fraction_max": 0.2,
                  "extend_when_nothing_else": True},
    "unknown_effort": {"light_slot_hours": 0.5, "light_min_slot_hours": 0.5,
                       "light_repeat_days": 7},
    "starvation_guard": {"min_importance": 4, "idle_days": 14, "weekly_hours": 0.5},
    "rotation": {"enabled": True, "idle_days": 7},
    "follow_up": {"pending_days": 14, "blocked_days": 14, "paused_days": 30, "exclude_projects": ["P6"]},
    "goal_deadline_kinds": ["goal"],
    "data_dir": "",
    "input_patterns": ["Schedule Management*.xlsx", "*Planner Data*.xlsx", "*planner*.xlsx", "*.xlsx"],
    "output_dir": "output",
    "subtract_logged_today": True,
    "log_file": "work_log.csv",
    "sync_log_from_sheet": True,
    "learning": {"enabled": True, "min_similarity": 0.34, "neighbors": 5, "min_samples": 2,
                 "event_min_samples_same_name": 1, "event_min_samples_same_type": 2},
    "toggl": {"project_map": {},
              "min_minutes": 1,
              "next_log_number": 0,
              "utc_offset": "+09:00"},
    "calendar": {"months_before": 1, "months_after": 3, "day_start_hour": 7},
}


# ---------------------------------------------------------------- utilities
def merge_settings(base, extra):
    out = dict(base)
    for k, v in extra.items():
        if k.startswith("_"):
            continue
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = merge_settings(out[k], v)
        else:
            out[k] = v
    return out


def load_settings(path):
    s = DEFAULT_SETTINGS
    if path and os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            s = merge_settings(s, json.load(f))
    return s


def floor_step(x):
    if x <= 0:
        return 0.0
    return math.floor(x / STEP + EPS) * STEP


def fmt_h(x):
    return f"{x:.2f}".rstrip("0").rstrip(".") + "h" if abs(x - round(x, 1)) > EPS else f"{x:.1f}h"


def ja_date(d):
    return f"{d.month}/{d.day}（{WEEKDAY_JA[d.weekday()]}）"


EXCEL_EPOCH = dt.date(1899, 12, 30)


def parse_date(v):
    v = (v or "").strip()
    if not v or v.lower() in ("none", "null"):
        return None
    m = re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})", v)
    if m:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.match(r"(\d{4})/(\d{1,2})/(\d{1,2})", v)
    if m:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    try:
        f = float(v)
        if 20000 < f < 80000:
            return EXCEL_EPOCH + dt.timedelta(days=int(f))
    except ValueError:
        pass
    return None


def parse_dt(v):
    """ISO の日時（タイムゾーン付き可）を naive な現地時刻で返す．日付だけなら 0 時．"""
    v = (v or "").strip()
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2}))?", v)
    if m:
        return dt.datetime(*[int(x) for x in m.groups(default="0")])
    d = parse_date(v)
    return dt.datetime.combine(d, dt.time()) if d else None


STOPWORDS = set("""a an the and or of for to in on at by with from into as is are be this that these those
its it per via vs etc draft finish complete completed review update upload check confirm""".split())


def name_tokens(text):
    toks = re.findall(r"[a-z][a-z0-9]+", (text or "").lower())
    return {t for t in toks if len(t) > 2 and t not in STOPWORDS}


def jaccard(a, b):
    return len(a & b) / len(a | b) if a and b else 0.0


def parse_time(v):
    """Return hours from midnight as float, or None."""
    v = (v or "").strip()
    if not v:
        return None
    m = re.match(r"^(\d{1,2}):(\d{2})", v)
    if m:
        return int(m.group(1)) + int(m.group(2)) / 60
    try:
        f = float(v)
        if 0 <= f < 1:
            return round(f * 24 * 60) / 60
    except ValueError:
        pass
    return None


def parse_float(v):
    v = (v or "").strip()
    if not v:
        return None
    try:
        return float(v)
    except ValueError:
        return None


def parse_bool(v):
    v = (v or "").strip().lower()
    if v in ("true", "1", "yes", "y"):
        return True
    if v in ("false", "0", "no", "n"):
        return False
    return None


# ---------------------------------------------------------------- input
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _col_index(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_xlsx(path):
    z = zipfile.ZipFile(path)
    names = set(z.namelist())
    ss = []
    if "xl/sharedStrings.xml" in names:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall("m:si", NS):
            ss.append("".join(t.text or "" for t in si.iter("{%s}t" % NS["m"])))
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels}
    tables = {}
    for sh in wb.find("m:sheets", NS):
        name = sh.get("name")
        target = rmap[sh.get("{%s}id" % RNS)]
        p = target.lstrip("/") if target.startswith("/") else "xl/" + target
        root = ET.fromstring(z.read(p))
        rows = []
        for row in root.find("m:sheetData", NS):
            r = []
            for c in row:
                i = _col_index(c.get("r"))
                t = c.get("t")
                v = c.find("m:v", NS)
                val = v.text if v is not None and v.text is not None else ""
                if t == "s" and val != "":
                    val = ss[int(val)]
                elif t == "inlineStr":
                    val = "".join(x.text or "" for x in c.iter("{%s}t" % NS["m"]))
                elif t == "b":
                    val = "true" if val == "1" else "false"
                while len(r) < i:
                    r.append("")
                r.append(val)
            rows.append(r)
        tables[name] = rows_to_dicts(rows)
    return tables


def rows_to_dicts(rows):
    if not rows:
        return []
    header = [h.strip() for h in rows[0]]
    out = []
    for r in rows[1:]:
        if not any((x or "").strip() for x in r):
            continue
        d = {}
        for i, h in enumerate(header):
            if h:
                d[h] = (r[i] if i < len(r) else "").strip()
        out.append(d)
    return out


def read_csv_folder(path):
    tables = {}
    for tab in TABS:
        p = os.path.join(path, tab + ".csv")
        if os.path.exists(p):
            with open(p, encoding="utf-8-sig", newline="") as f:
                tables[tab] = rows_to_dicts(list(csv.reader(f)))
    return tables


def norm_path(v):
    """入力されたパスの前後の空白・引用符を取り，~ と環境変数を展開する．"""
    v = (v or "").strip().strip('"').strip("'").strip()
    return os.path.expandvars(os.path.expanduser(v)) if v else ""


DEFAULT_DATA_DIR = "~/Documents/schedule-data"


def user_config_path():
    """利用者ごとの設定（データフォルダの場所）．アプリのフォルダの外に置くので，新しい版に入れ替えても残る．"""
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "ScheduleApp", "config.json")


def read_user_config():
    try:
        with open(user_config_path(), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def data_dir(settings):
    """xlsx・アプリのデータ・作業ログを置くフォルダ．
    settings.json の data_dir → 利用者ごとの設定 → 「ドキュメント/schedule-data」の順に決める．
    相対パスはアプリのフォルダから見る．"""
    p = norm_path(settings.get("data_dir")) or norm_path(read_user_config().get("data_dir")) \
        or norm_path(DEFAULT_DATA_DIR)
    return os.path.abspath(p if os.path.isabs(p) else os.path.join(APP_DIR, p))


def find_input(settings):
    """データフォルダから管理シートの xlsx を探す．名前のパターン順に，同じパターン内では最新のもの．"""
    d = data_dir(settings)
    if not os.path.isdir(d):
        return None
    for pat in settings["input_patterns"]:
        cands = [c for c in glob.glob(os.path.join(d, pat))
                 if os.path.isfile(c) and not os.path.basename(c).startswith("~$")]
        if cands:
            return max(cands, key=os.path.getmtime)
    return None


STORE_REQUIRED = ("projects", "tasks", "events")


def store_ready(settings):
    """データフォルダにアプリのデータ（projects.csv・tasks.csv・events.csv）があるか．"""
    d = data_dir(settings)
    return all(os.path.exists(os.path.join(d, t + ".csv")) for t in STORE_REQUIRED)


def resolve_input(settings, explicit=None):
    """読む元を決める：指定があればそれ，なければアプリのデータ，それもなければデータフォルダの xlsx．"""
    if explicit:
        return explicit
    if store_ready(settings):
        return data_dir(settings)
    return find_input(settings)


def save_data_dir(settings_path, folder, settings=None):
    """データフォルダを変える（利用者ごとの設定に保存）．
    新しいフォルダに作業ログ・アプリのデータがなく，前のフォルダにあればコピーする．
    戻り値は (新フォルダ, コピーしたファイル名のリスト)．"""
    folder = norm_path(folder)
    if not folder:
        raise ValueError("フォルダを指定してください．")
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        raise ValueError(f"フォルダが見つかりません：{folder}")
    old_log = log_path(settings) if settings else None
    old_dir = data_dir(settings) if settings else None
    # 利用者ごとの設定に保存する（settings.json に data_dir が書いてあるときはそちらも書き換える）
    cfg = read_user_config()
    cfg["data_dir"] = folder
    up = user_config_path()
    os.makedirs(os.path.dirname(up), exist_ok=True)
    with open(up + ".tmp", "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    os.replace(up + ".tmp", up)
    if settings_path and os.path.exists(settings_path):
        with open(settings_path, encoding="utf-8") as f:
            txt = f.read().strip()
        raw = json.loads(txt) if txt else {}
        if norm_path(raw.get("data_dir")):
            raw["data_dir"] = folder
            with open(settings_path + ".tmp", "w", encoding="utf-8") as f:
                json.dump(raw, f, ensure_ascii=False, indent=2)
                f.write("\n")
            os.replace(settings_path + ".tmp", settings_path)
    copied = []
    if settings is not None:
        settings["data_dir"] = folder
        pairs = [(old_log, log_path(settings))] + \
                [(os.path.join(old_dir, t + ".csv"), os.path.join(folder, t + ".csv"))
                 for t in ("projects", "tasks", "events", "daily_reviews")]
        for src, dst in pairs:
            if src and os.path.exists(src) and not os.path.exists(dst) \
                    and os.path.abspath(src) != os.path.abspath(dst):
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                shutil.copy2(src, dst)
                copied.append(os.path.basename(dst))
    return folder, copied


def load_tables(path):
    if os.path.isdir(path):
        tables = read_csv_folder(path)
    else:
        tables = read_xlsx(path)
    missing = [t for t in TABS[:3] if t not in tables]
    if missing:
        raise SystemExit("必要なタブが見つかりません: " + ", ".join(missing))
    for t in TABS:
        tables.setdefault(t, [])
    return tables


# ---------------------------------------------------------------- model
KV_RE = re.compile(r"\b([a-z_]+)=([^\s;,]+)")
OPTIONAL_TASK_KEYS = ["not_before", "deadline_kind", "within_event", "execution_date", "class_date",
                      "preparation_week_end", "load", "context", "allocate"]


def parse_kv(notes):
    kv = {}
    for k, v in KV_RE.findall(notes or ""):
        kv.setdefault(k, v.rstrip(".").strip())
    return kv


class Project:
    def __init__(self, r):
        self.id = r.get("project_id", "")
        self.name = r.get("project_name", "")
        self.importance = parse_float(r.get("importance")) or 3.0
        self.status = (r.get("status") or "").strip()
        self.last_worked = parse_date(r.get("last_worked"))
        self.created = parse_date(r.get("created_at"))
        self.status_changed = parse_date(r.get("status_changed_at")) or self.created
        self.review_date = parse_date(r.get("review_date"))


class Task:
    def __init__(self, r):
        g = r.get
        self.id = g("task_id", "")
        self.pid = g("project_id", "")
        self.name = g("task_name", "")
        self.type = (g("task_type") or "other").strip()
        self.status = (g("status") or "").strip()
        self.deadline = parse_date(g("deadline"))
        self.est = parse_float(g("estimated_hours"))
        self.remaining = parse_float(g("remaining_hours"))
        self.basis = (g("remaining_hours_basis") or "").strip()
        self.last_worked = parse_date(g("last_worked"))
        self.created = parse_date(g("created_at"))
        self.updated_dt = parse_dt(g("updated_at")) or parse_dt(g("created_at"))
        self.status_changed = parse_date(g("status_changed_at")) or self.created
        self.confidence = parse_float(g("confidence"))
        self.depends = [x.strip() for x in (g("depends_on") or "").split(";") if x.strip()]
        self.exec_state = (g("execution_state") or "normal").strip() or "normal"
        self.revisit = parse_date(g("revisit_date"))
        self.time_log_complete = parse_bool(g("time_log_complete"))
        self.notes = g("notes", "")
        kv = parse_kv(self.notes)
        for k in OPTIONAL_TASK_KEYS:  # dedicated columns win over notes
            if (g(k) or "").strip():
                kv[k] = g(k).strip()
        self.kv = kv
        self.not_before = parse_date(kv.get("not_before"))
        self.deadline_kind = kv.get("deadline_kind", "")
        self.within_event = parse_bool(kv.get("within_event")) is True
        self.execution_date = parse_date(kv.get("execution_date"))
        self.class_date = parse_date(kv.get("class_date"))
        load = kv.get("load", "").lower()
        self.high = (load == "high") if load in ("high", "light") else (self.type == "research")
        # context = 作業の文脈．同じProjectでも高負荷とlight/adminは別contextとして扱う
        self.context = (kv.get("context") or self.pid) + (":high" if self.high else ":light")
        self.allocate = parse_bool(kv.get("allocate")) is not False


class Event:
    def __init__(self, r):
        g = r.get
        self.id = g("event_id", "")
        self.name = g("event_name", "") or g("event_type", "")
        self.type = g("event_type", "")
        self.start = parse_date(g("start_date"))
        self.end = parse_date(g("end_date")) or self.start
        self.t0 = parse_time(g("start_time"))
        self.t1 = parse_time(g("end_time"))
        self.recurrence = (g("recurrence") or "").strip()
        self.override = parse_float(g("capacity_override_hours"))
        self.estimated_end = False
        self.status = (g("status") or "active").strip()
        ac = parse_bool(g("affects_capacity"))
        self.affects = True if ac is None else ac


# ---------------------------------------------------------------- calendar
class Calendar:
    def __init__(self, events, settings, warnings):
        self.events = [e for e in events if e.status == "active" and e.start]
        self.s = settings
        self.warn = warnings
        self.workdays = {BYDAY[x] for x in settings["work_weekdays"]}
        self.cache = {}
        self.user_override = {}
        self._warned = set()

    def _occurs(self, e, d):
        if not (e.start <= d <= e.end):
            return False
        if not e.recurrence:
            return True
        parts = dict(p.split("=", 1) for p in e.recurrence.upper().split(";") if "=" in p)
        if parts.get("FREQ") != "WEEKLY" or set(parts) - {"FREQ", "BYDAY", "INTERVAL"}:
            if e.id not in self._warned:
                self.warn.append(f"{e.id} の繰り返し形式（{e.recurrence}）には対応していないため無視しました．")
                self._warned.add(e.id)
            return False
        days = {BYDAY[x] for x in parts.get("BYDAY", "").split(",") if x in BYDAY} or {e.start.weekday()}
        interval = int(parts.get("INTERVAL", "1") or 1)
        if d.weekday() not in days:
            return False
        w0 = e.start - dt.timedelta(days=e.start.weekday())
        w = d - dt.timedelta(days=d.weekday())
        return ((w - w0).days // 7) % interval == 0

    def events_on(self, d):
        return [e for e in self.events if self._occurs(e, d)]

    def interval_on(self, e, d):
        """Return (start, end) hours of e on day d, or None if all-day."""
        if e.t0 is None and e.t1 is None:
            return None
        t0 = e.t0 if e.t0 is not None else 0.0
        t1 = e.t1 if e.t1 is not None else 24.0
        if e.recurrence or e.start == e.end:
            return (t0, t1)
        if d == e.start:
            return (t0, 24.0)
        if d == e.end:
            return (0.0, t1)
        return (0.0, 24.0)

    def capacity(self, d):
        if d in self.user_override:
            return self.user_override[d]
        if d in self.cache:
            return self.cache[d][0]
        base = self.s["weekday_hours"] if d.weekday() in self.workdays else self.s["weekend_hours"]
        evs = [e for e in self.events_on(d) if e.affects]
        overrides = sorted({e.override for e in evs if e.override is not None})
        note = ""
        if len(overrides) > 1:
            self.warn.append(f"{d} に異なる稼働時間の指定（{', '.join(fmt_h(x) for x in overrides)}）が重なっています．"
                             f"小さい方の {fmt_h(overrides[0])} を使いました．")
        if overrides:
            cap = overrides[0]
            note = "override"
        elif any(self.interval_on(e, d) is None for e in evs):
            cap = 0.0
            note = "all-day"
        else:
            ivs = sorted(self.interval_on(e, d) for e in evs)
            merged = []
            for a, b in ivs:
                if merged and a <= merged[-1][1]:
                    merged[-1][1] = max(merged[-1][1], b)
                else:
                    merged.append([a, b])
            used = sum(b - a for a, b in merged)
            cap = max(0.0, base - used)
        self.cache[d] = (cap, note)
        return cap


# ---------------------------------------------------------------- planner
class Planner:
    def __init__(self, tables, settings, today, cap_today=None, mood=None, days=None):
        self.s = settings
        self.today = today
        self.horizon = days or settings["horizon_days"]
        self.days = [today + dt.timedelta(days=i) for i in range(self.horizon)]
        self.end = self.days[-1]
        self.warnings = []
        self.projects = {p.id: p for p in (Project(r) for r in tables["projects"]) if p.id}
        self.tasks = {t.id: t for t in (Task(r) for r in tables["tasks"]) if t.id}
        self.events = [Event(r) for r in tables["events"]]
        self.event_rows = tables["events"]
        self.event_estimates = self._learn_event_durations() if settings["learning"]["enabled"] else []
        self.logs = tables["work_log"]
        self.cal = Calendar(self.events, settings, self.warnings)
        base_today = self.cal.capacity(today)
        self.today_note = ""
        if cap_today is not None:
            self.cal.user_override[today] = cap_today
            self.today_note = f"指定値 {fmt_h(cap_today)}"
        elif mood == "low":
            v = base_today * settings["low_mood_factor"]
            self.cal.user_override[today] = v
            self.today_note = f"低調のため {fmt_h(base_today)} x {settings['low_mood_factor']} = {fmt_h(v)}"
        self.logged_today = sum(parse_float(r.get("actual_hours")) or 0 for r in self.logs
                                if parse_date(r.get("date")) == today)
        if cap_today is None and self.logged_today > EPS and settings.get("subtract_logged_today", True):
            before = self.cal.capacity(today)
            v = max(0.0, before - self.logged_today)
            self.cal.user_override[today] = v
            self.today_note = (self.today_note + "，" if self.today_note else "") + \
                f"記録済みの実績 {fmt_h(self.logged_today)} を差し引いて残り {fmt_h(v)}"
        self.cap = {d: self.cal.capacity(d) for d in self.days}
        self._prepare()

    # ---------- static preparation
    def _prepare(self):
        s = self.s
        # last worked from logs
        self.log_last_task, self.log_last_proj = {}, {}
        self.log_hours_task = defaultdict(float)
        for r in self.logs:
            d = parse_date(r.get("date"))
            h = parse_float(r.get("actual_hours")) or 0
            tid, pid = (r.get("task_id") or "").strip(), (r.get("project_id") or "").strip()
            if d:
                if tid:
                    self.log_last_task[tid] = max(d, self.log_last_task.get(tid, d))
                if pid:
                    self.log_last_proj[pid] = max(d, self.log_last_proj.get(pid, d))
            if tid:
                self.log_hours_task[tid] += h
        # 実績ログで残り時間を更新し，見込みのない Task は過去ログから推定する
        self.remaining_notes, self.learned = [], []
        after = defaultdict(float)
        for r in self.logs:
            tid = (r.get("task_id") or "").strip()
            t = self.tasks.get(tid)
            if not t or t.remaining is None:
                continue
            when = parse_dt(r.get("created_at")) or parse_dt(r.get("date"))
            if when and t.updated_dt and when > t.updated_dt:
                after[tid] += parse_float(r.get("actual_hours")) or 0
        for t in self.tasks.values():
            t.learned = None
            if t.remaining is not None and after.get(t.id, 0) > EPS:
                old = t.remaining
                t.remaining = max(0.0, old - after[t.id])
                self.remaining_notes.append(f"{self.label(t)}：残り {fmt_h(old)} から，シート更新後の実績 "
                                            f"{fmt_h(after[t.id])} を引いて {fmt_h(t.remaining)}")
            elif t.remaining is None and t.est is not None:
                t.remaining = max(0.0, t.est - self.log_hours_task.get(t.id, 0))
            elif t.remaining is None and t.status == "active" and s["learning"]["enabled"]:
                self._learn_task(t)

        self.last_task = {}
        for t in self.tasks.values():
            c = [x for x in (t.last_worked, self.log_last_task.get(t.id)) if x]
            self.last_task[t.id] = max(c) if c else t.created
        self.last_proj = {}
        for p in self.projects.values():
            c = [x for x in (p.last_worked, self.log_last_proj.get(p.id)) if x]
            self.last_proj[p.id] = max(c) if c else p.created

        self.factors = self._estimation_factors()
        self.review_items = []   # 要確認
        self.risks = []
        self.excluded = {}
        for t in self.tasks.values():
            t.eff = None
            if t.remaining is not None:
                t.eff = t.remaining * (self.factors.get(t.type, 1.0) if t.basis not in ("current", "learned") else 1.0)
            t.deadline_active = False
            t.target = None
            t.uncertain = t.confidence is None or t.confidence < s["deadline_buffer"]["confidence_threshold"] \
                or t.eff is None
            self._classify(t)

    def _learn_task(self, t):
        """似た名前の完了 Task（同じ task_type）の実績合計の中央値を見込みにする．"""
        L = self.s["learning"]
        me = name_tokens(t.name)
        cands = []
        for o in self.tasks.values():
            if o.id == t.id or o.status != "done" or o.type != t.type:
                continue
            h = self.log_hours_task.get(o.id, 0)
            if h <= EPS:
                continue
            sim = jaccard(me, name_tokens(o.name))
            if sim >= L["min_similarity"]:
                cands.append((sim, h, o))
        cands.sort(key=lambda x: -x[0])
        cands = cands[:L["neighbors"]]
        if len(cands) < L["min_samples"]:
            return
        est = statistics.median(h for _, h, _ in cands)
        done = self.log_hours_task.get(t.id, 0)
        t.remaining = max(STEP, est - done)
        t.basis = "learned"
        t.confidence = min(t.confidence if t.confidence is not None else 0.5, 0.5)
        t.learned = (est, [o.id for _, _, o in cands], done)
        self.learned.append(t)

    def _learn_event_durations(self):
        """開始時刻だけの Event に，同じ名前（なければ同じ種類）の過去 Event の長さの中央値で終了時刻を補う．"""
        L = self.s["learning"]
        full = [e for e in self.events if e.t0 is not None and e.t1 is not None and e.t1 > e.t0]
        out = []
        for e in self.events:
            if e.t0 is None or e.t1 is not None or e.status != "active":
                continue
            same = [x.t1 - x.t0 for x in full if x.name.strip().lower() == e.name.strip().lower()]
            basis = "同じ名前"
            if len(same) < L["event_min_samples_same_name"]:
                same = [x.t1 - x.t0 for x in full if x.type and x.type == e.type]
                basis = "同じ種類"
                if len(same) < L["event_min_samples_same_type"]:
                    continue
            dur = statistics.median(same)
            e.t1 = min(24.0, e.t0 + dur)
            e.estimated_end = True
            out.append((e, dur, basis, len(same)))
        return out

    def _estimation_factors(self):
        e = self.s["estimation"]
        by_type = defaultdict(list)
        for t in self.tasks.values():
            if t.status == "done" and (t.est or 0) > 0 and t.time_log_complete and self.log_hours_task[t.id] > 0:
                by_type[t.type].append((t.status_changed or dt.date.min, self.log_hours_task[t.id] / t.est))
        out = {}
        self.factor_info = {}
        for typ, xs in by_type.items():
            xs = [r for _, r in sorted(xs)[-e["history_limit"]:]]
            n = len(xs)
            if n < e["min_samples"]:
                out[typ] = 1.0
            else:
                w = e["prior_weight"]
                lo, hi = e["bounds"]
                out[typ] = min(hi, max(lo, (w * 1 + n * statistics.median(xs)) / (w + n)))
            self.factor_info[typ] = (n, out[typ])
        return out

    def proj(self, t):
        return self.projects.get(t.pid)

    def label(self, t):
        p = self.proj(t)
        pn = p.name if p else t.pid
        return f"{t.id} {t.name}（{pn}）"

    def _classify(self, t):
        s = self.s
        p = self.proj(t)
        t.static_ok = False
        if t.status != "active" or not p or p.status != "active":
            return
        if t.within_event:
            if (t.execution_date or t.deadline) and (t.execution_date or t.deadline) < self.today:
                self.review_items.append(f"{self.label(t)}：Event内の実施日 {t.execution_date or t.deadline} を過ぎて active のまま．")
            return
        if not t.allocate:
            self.review_items.append(f"{self.label(t)}：allocate=false のため配分から除外．")
            return
        if t.deadline_kind == "preparation_window" and t.class_date and t.class_date < self.today:
            self.review_items.append(f"{self.label(t)}：対象の授業日 {t.class_date} を過ぎて active のまま．配分から除外．")
            return
        t.static_ok = True
        if t.deadline is None:
            return
        if t.deadline < self.today and t.deadline_kind in s["goal_deadline_kinds"]:
            self.review_items.append(f"{self.label(t)}：目標日 {t.deadline} を過ぎて active のまま．締切圧力なしで扱った．")
            return
        if t.deadline_kind == "fixed_event":
            t.target = t.execution_date or t.deadline
            t.deadline_active = True
            return
        b = s["deadline_buffer"]
        base = 1 if t.eff is None else max(b["min_workdays"], math.ceil(t.eff / s["weekday_hours"] * b["size_fraction"]))
        days = base + (b["uncertain_extra_workdays"] if t.uncertain else 0)
        d = t.deadline
        k = 0
        while k < days:
            d -= dt.timedelta(days=1)
            if d.weekday() < 5:
                k += 1
        guard = 0
        while self.cal.capacity(d) <= EPS and guard < 60:
            d -= dt.timedelta(days=1)
            guard += 1
        t.target = d
        t.deadline_active = True
        if t.deadline < self.today:
            self.risks.append(f"{self.label(t)}：締切 {t.deadline} を過ぎています（{t.deadline_kind or '種別不明'}）．")
        elif d < self.today:
            self.risks.append(f"{self.label(t)}：完了目標日 {d} を過ぎています（締切 {t.deadline}）．")

    # ---------- helpers for dynamic state
    def deps_ok(self, t, d):
        cond = []
        for dep in t.depends:
            u = self.tasks.get(dep)
            if u is None or u.status in ("done", "cancelled"):
                continue
            if u.eff is not None and self.alloc_total[u.id] + EPS >= u.eff and self.finish_day.get(u.id) and self.finish_day[u.id] < d:
                cond.append(dep)
                continue
            return False, cond
        return True, cond

    def eligible(self, t, d):
        if not t.static_ok:
            return False, []
        if t.exec_state != "normal" and not (t.revisit and t.revisit <= d):
            return False, []
        if t.not_before and t.not_before > d:
            return False, []
        if t.eff is not None and self.alloc_total[t.id] + EPS >= t.eff:
            return False, []
        return self.deps_ok(t, d)

    def eff_target(self, t, d):
        return max(t.target, d) if t.target else None

    def score(self, t, d):
        w = self.s["score_weights"]
        p = self.proj(t)
        I = (p.importance - 1) / 4 if p else 0.5
        D = 0.0
        if t.deadline_active:
            if t.eff is None:
                D = 1.0
            else:
                rem = max(0.0, t.eff - self.alloc_total[t.id])
                tgt = self.eff_target(t, d)
                C = 0.0
                for x in self.days:
                    if d <= x <= tgt:
                        other = sum(h for tid, h in self.res_by_day[x].items() if tid != t.id)
                        C += max(0.0, self.cap[x] - other - self.used[x])
                D = 2.0 if C <= EPS and rem > 0 else (min(2.0, rem / C) if C > EPS else 0.0)
        cap_days = self.s["staleness_cap_days"]
        td = (d - self.sim_last_task[t.id]).days if self.sim_last_task.get(t.id) else cap_days
        pd = (d - self.sim_last_proj[t.pid]).days if self.sim_last_proj.get(t.pid) else cap_days
        S = I * min(max(td, pd, 0) / cap_days, 1.0)
        R = 1.0 if t.type == "research" else 0.0
        return w["importance"] * I + w["deadline_pressure"] * D + w["staleness"] * S + w["research"] * R

    def sort_key(self, t, d):
        p = self.proj(t)
        tgt = self.eff_target(t, d) or dt.date.max
        lw = self.sim_last_task.get(t.id) or dt.date.min
        num = [int(x) for x in re.findall(r"\d+", t.id)]
        return (-round(self.score(t, d), 6), tgt, -(p.importance if p else 0), 0 if t.type == "research" else 1, lw, num)

    # ---------- reservations
    def reserve(self):
        self.res = defaultdict(dict)          # tid -> {day: h}
        self.res_by_day = defaultdict(dict)   # day -> {tid: h}
        used = defaultdict(float)
        cands = [t for t in self.tasks.values() if t.static_ok and t.deadline_active and t.eff is not None
                 and t.deadline_kind != "fixed_event" and self.eff_target(t, self.today) <= self.end]
        cands.sort(key=lambda t: (self.eff_target(t, self.today), t.id), reverse=True)
        for t in cands:
            if not self.deps_ok_static(t):
                continue
            need = t.eff
            start = max(self.today, t.not_before or self.today)
            tgt = self.eff_target(t, self.today)
            need = self._place(t, start, tgt, need, used)
            if need > EPS:
                extra_end = min(t.deadline, self.end) if t.deadline >= self.today else self.today
                need2 = self._place(t, tgt + dt.timedelta(days=1), extra_end, need, used)
                if need2 < need - EPS:
                    self.risks.append(f"{self.label(t)}：完了目標日 {tgt} までに収まらず，{fmt_h(need - need2)} を締切直前に回した．")
                if need2 > EPS:
                    self.risks.append(f"{self.label(t)}：締切 {t.deadline} までに {fmt_h(need2)} 不足．")

    def deps_ok_static(self, t):
        return all((self.tasks.get(x) is None) or self.tasks[x].status in ("done", "cancelled") for x in t.depends)

    def _place(self, t, start, end, need, used):
        d = end
        while d >= start and need > EPS:
            if d in self.cap:
                free = floor_step(self.cap[d] - used[d])
                take = floor_step(min(need, free)) if need >= STEP else min(need, free)
                if take > EPS:
                    used[d] += take
                    self.res[t.id][d] = self.res[t.id].get(d, 0) + take
                    self.res_by_day[d][t.id] = self.res_by_day[d].get(t.id, 0) + take
                    need -= take
            d -= dt.timedelta(days=1)
        return need

    def release(self, t, amount, after):
        for d in sorted(self.res[t.id], reverse=True):
            if amount <= EPS:
                break
            if d <= after:
                continue
            take = min(amount, self.res[t.id][d])
            self.res[t.id][d] -= take
            self.res_by_day[d][t.id] -= take
            if self.res[t.id][d] <= EPS:
                del self.res[t.id][d]
                del self.res_by_day[d][t.id]
            amount -= take

    # ---------- main loop
    def run(self):
        s = self.s
        dw = s["deep_work"]
        self.alloc_total = defaultdict(float)
        self.finish_day = {}
        self.sim_last_task = dict(self.last_task)
        self.sim_last_proj = dict(self.last_proj)
        self.used = defaultdict(float)
        self.light_slot_day = {}
        self.plan = {}
        self.res_by_day = defaultdict(dict)
        self.reserve()
        guard_cfg = s["starvation_guard"]
        week_proj_hours = defaultdict(float)
        for d in self.days:
            if d.weekday() == 0:
                week_proj_hours = defaultdict(float)
            cap = self.cap[d]
            day = {"items": [], "notes": [], "cap": cap}
            self.plan[d] = day
            ctx_hours = defaultdict(float)
            high_ctx = []
            state = {"free": cap, "light_fill": 0.0}

            def add(t, h, kind, note=""):
                same = next((i for i in day["items"] if i["task"] is t), None)
                if same:
                    same["hours"] += h
                    ns = [x for x in (same["note"] + "，" + note).split("，") if x]
                    same["note"] = "，".join(dict.fromkeys(ns))
                else:
                    day["items"].append({"task": t, "hours": h, "kind": kind, "note": note})
                state["free"] -= h
                self.used[d] += h
                ctx_hours[t.context] += h
                if t.high and t.context not in high_ctx:
                    high_ctx.append(t.context)
                self.alloc_total[t.id] += h
                week_proj_hours[t.pid] += h
                if t.eff is not None and self.alloc_total[t.id] + EPS >= t.eff and t.id not in self.finish_day:
                    self.finish_day[t.id] = d

            # 1) deadline reservations for today
            for tid, h in list(self.res_by_day[d].items()):
                t = self.tasks[tid]
                h = min(h, max(0.0, state["free"]))
                if h > EPS:
                    note = "締切のため確保"
                    if t.high and t.context not in high_ctx and len(high_ctx) >= dw["max_high_load_contexts"]:
                        note += "（高負荷contextの上限を超える例外）"
                    add(t, h, "deadline", note)
                del self.res_by_day[d][tid]
                self.res[tid].pop(d, None)
            if cap <= EPS:
                continue

            # 2) candidates
            cands = []
            for t in self.tasks.values():
                ok, cond = self.eligible(t, d)
                if ok:
                    cands.append((t, cond))
            cands.sort(key=lambda tc: self.sort_key(tc[0], d))
            guard_pids = set()
            for t, _ in cands:
                p = self.proj(t)
                if (p and t.type == "research" and p.importance >= guard_cfg["min_importance"]
                        and week_proj_hours[t.pid] + EPS < guard_cfg["weekly_hours"]):
                    last = self.sim_last_proj.get(t.pid)
                    if last is None or (d - last).days >= guard_cfg["idle_days"]:
                        guard_pids.add(t.pid)
            if guard_pids:
                first = [tc for tc in cands if tc[0].pid in guard_pids]
                seen = set()
                front = []
                for tc in first:
                    if tc[0].pid not in seen:
                        front.append(tc)
                        seen.add(tc[0].pid)
                cands = front + [tc for tc in cands if tc not in front]
            rot = s.get("rotation", {})
            rot_pids = []
            if rot.get("enabled"):
                best = {}
                for tc in cands:
                    t = tc[0]
                    if t.type != "research" or not t.high or t.pid in guard_pids or t.pid in best:
                        continue
                    last = self.sim_last_proj.get(t.pid)
                    idle = 10 ** 6 if last is None else (d - last).days
                    if idle >= rot["idle_days"]:
                        best[t.pid] = (idle, tc)
                rot_list = [tc for _, tc in sorted(best.values(), key=lambda x: -x[0])]
                if rot_list:
                    first_high = next((i for i, tc in enumerate(cands) if tc[0].high), None)
                    rest = [tc for tc in cands if tc not in rot_list]
                    pos = 0 if first_high is None else rest.index(cands[first_high]) + 1 if cands[first_high] in rest else 0
                    cands = rest[:pos] + rot_list + rest[pos:]
                    rot_pids = [tc[0].pid for tc in rot_list]

            def try_assign(t, cond, strict):
                free = floor_step(state["free"])
                if free < STEP:
                    return
                if t.high and t.context not in high_ctx and len(high_ctx) >= dw["max_high_load_contexts"]:
                    return
                new_block = ctx_hours.get(t.context, 0.0) <= EPS
                if t.eff is None and not t.high and strict:
                    last_slot = self.light_slot_day.get(t.id)
                    near = t.deadline_active and t.target and t.target <= d + dt.timedelta(days=2) and t.deadline >= d
                    if last_slot and (d - last_slot).days < s["unknown_effort"]["light_repeat_days"] and not near:
                        return
                today_t = sum(i["hours"] for i in day["items"] if i["task"] is t)
                if t.eff is not None:
                    avail = t.eff - self.alloc_total[t.id]
                elif t.high:
                    avail = max(dw["research_min_block_hours"], floor_step(dw["main_fraction_max"] * cap)) - today_t
                    if not strict:
                        avail = cap
                else:
                    avail = s["unknown_effort"]["light_slot_hours"] - today_t
                limit = free
                if strict:
                    if t.high:
                        ctx_cap = max(dw["research_min_block_hours"], floor_step(dw["main_fraction_max"] * cap))
                        limit = min(limit, ctx_cap - ctx_hours.get(t.context, 0.0))
                    else:
                        lcap = max(0.5, floor_step(dw["light_batch_fraction_max"] * cap))
                        limit = min(limit, lcap - state["light_fill"])
                amt = floor_step(min(avail, limit)) if avail >= STEP else max(0.0, min(avail, limit))
                if amt <= EPS:
                    return
                notes = []
                is_guard = t.pid in guard_pids and strict
                if t.high and new_block and amt + EPS < dw["research_min_block_hours"]:
                    if t.eff is not None and avail <= amt + EPS:
                        notes.append("残りが短いため90分未満")
                    elif is_guard:
                        amt = min(amt, max(guard_cfg["weekly_hours"], amt))
                        notes.append("放置防止の短時間枠")
                    elif t.deadline_active and t.target and t.target <= d + dt.timedelta(days=7):
                        notes.append("締切が近いため90分未満")
                    else:
                        return
                if not t.high and amt + EPS < s["unknown_effort"]["light_min_slot_hours"] and avail >= amt + STEP:
                    return
                if t.eff is None:
                    notes.append("工数不明のため暫定枠")
                if strict and new_block and t.pid in rot_pids and not is_guard:
                    notes.append("研究Projectのrotation")
                if cond:
                    notes.append("前提 " + ",".join(cond) + " の完了が前提")
                if is_guard:
                    notes.append("14日以上未作業のため優先")
                if not strict:
                    notes.append("他に配分できる作業がないため延長")
                add(t, amt, "fill" if strict else "extend", "，".join(dict.fromkeys(notes)))
                if not t.high:
                    state["light_fill"] += amt
                    if t.eff is None:
                        self.light_slot_day[t.id] = d
                if t.id in self.res:
                    self.release(t, amt, d)

            for t, cond in cands:
                try_assign(t, cond, True)
            if dw.get("extend_when_nothing_else") and floor_step(state["free"]) >= STEP:
                for t, cond in cands:
                    if ctx_hours.get(t.context, 0.0) > EPS and t.high:
                        try_assign(t, cond, False)
            # update simulated last worked
            for it in day["items"]:
                self.sim_last_task[it["task"].id] = d
                self.sim_last_proj[it["task"].pid] = d
            day["high_ctx"] = list(high_ctx)
        self._post_checks()
        return self

    def _post_checks(self):
        for t in self.tasks.values():
            if not t.static_ok or not t.deadline_active or t.deadline_kind == "fixed_event":
                continue
            if t.deadline > self.end:
                continue
            if t.deadline < self.today:
                continue
            if t.eff is None:
                self.risks.append(f"{self.label(t)}：締切 {t.deadline}．工数不明のため実現可能性を判断できない．")
                continue
            got = self.alloc_total[t.id]
            if got + EPS < t.eff and not any(t.id in r for r in self.risks):
                self.risks.append(f"{self.label(t)}：締切 {t.deadline} までの配分 {fmt_h(got)} が残り {fmt_h(t.eff)} に届かない"
                                  f"（依存や着手条件のため）．")

    # ---------- follow up
    def follow_ups(self):
        f = self.s["follow_up"]
        lim = {"pending": f["pending_days"], "blocked": f["blocked_days"], "paused": f["paused_days"]}
        out = []
        for p in self.projects.values():
            if p.id in f["exclude_projects"]:
                continue
            if p.review_date:
                if p.review_date <= self.today and p.status in lim:
                    out.append(f"{p.id} {p.name}：{p.status}，再確認日 {p.review_date} を過ぎた．")
                continue
            if p.status in lim and p.status_changed and (self.today - p.status_changed).days >= lim[p.status]:
                out.append(f"{p.id} {p.name}：{p.status} のまま {(self.today - p.status_changed).days} 日．")
        for t in self.tasks.values():
            p = self.proj(t)
            if t.pid in f["exclude_projects"] or not p or p.status not in ("active",):
                continue
            if t.status in lim and t.status_changed and (self.today - t.status_changed).days >= lim[t.status]:
                out.append(f"{self.label(t)}：{t.status} のまま {(self.today - t.status_changed).days} 日．")
        return out


# ---------------------------------------------------------------- output
def day_blocks(day):
    """Group a day's items into Main / Secondary / Light."""
    by_ctx = defaultdict(list)
    for it in day["items"]:
        by_ctx[(it["task"].context, it["task"].high)].append(it)
    highs = sorted([k for k in by_ctx if k[1]], key=lambda k: -sum(i["hours"] for i in by_ctx[k]))
    lights = [k for k in by_ctx if not k[1]]
    main = by_ctx[highs[0]] if highs else []
    sec = [i for k in highs[1:] for i in by_ctx[k]]
    light = [i for k in lights for i in by_ctx[k]]
    return main, sec, light


def item_line(pl, it):
    s = f"{pl.label(it['task'])} {fmt_h(it['hours'])}"
    if it["note"]:
        s += f"（{it['note']}）"
    return s


def event_line(pl, e, d):
    iv = pl.cal.interval_on(e, d)
    if e.override is not None:
        when = f"稼働 {fmt_h(e.override)} 指定"
    elif iv is None:
        when = "終日"
    else:
        a, b = iv
        when = f"{int(a):02d}:{int(round(a % 1 * 60)):02d}–{int(b):02d}:{int(round(b % 1 * 60)):02d}"
    tag = "" if e.affects else "，稼働に影響なし"
    return f"{e.id} {e.name}（{when}{tag}）"


def render(pl, input_desc):
    L = []
    today = pl.today
    d0 = pl.plan[today]
    L.append(f"# スケジュール計算結果（{today.isoformat()}，{WEEKDAY_JA[today.weekday()]}）")
    L.append("")
    L.append(f"- 入力：{input_desc}")
    L.append(f"- 計算期間：{today} 〜 {pl.end}（{pl.horizon}日）")
    if pl.factor_info:
        L.append("- 見積補正：" + "，".join(f"{k} x{v:.2f}（n={n}）" for k, (n, v) in pl.factor_info.items()))
    else:
        L.append("- 見積補正：学習できる完了Taskがないため係数1")
    L.append("")
    L.append(f"## 今日 {ja_date(today)}")
    L.append("")
    cap_s = fmt_h(d0["cap"]) + (f"（{pl.today_note}）" if pl.today_note else "")
    L.append(f"- 稼働可能時間：{cap_s}")
    evs = pl.cal.events_on(today)
    L.append("- 固定予定：" + ("なし" if not evs else ""))
    for e in evs:
        L.append(f"  - {event_line(pl, e, today)}")
    main, sec, light = day_blocks(d0)
    for title, items in (("Main deep-work block", main), ("Secondary block", sec), ("Light/admin batch", light)):
        L.append(f"- {title}：" + ("なし" if not items else ""))
        for it in items:
            L.append(f"  - {item_line(pl, it)}")
    chk = [t for t in pl.tasks.values() if t.status == "active" and t.within_event
           and (t.execution_date or t.deadline) == today]
    L.append("- Event内チェックリスト：" + ("なし" if not chk else ""))
    for t in chk:
        L.append(f"  - {pl.label(t)}")
    tot = sum(i["hours"] for i in d0["items"])
    L.append(f"- 合計：{fmt_h(tot)}")
    L.append(f"- 未配分：{fmt_h(max(0.0, d0['cap'] - tot))}")
    if len(d0.get("high_ctx", [])) > pl.s["deep_work"]["max_high_load_contexts"]:
        L.append("- 例外：締切の確保により高負荷contextが上限を超えた．")
    L.append("")

    # week
    ws = today - dt.timedelta(days=today.weekday())
    wdays = [d for d in pl.days if ws <= d <= ws + dt.timedelta(days=6)]
    L.append(f"## 今週 {ja_date(ws)}〜{ja_date(ws + dt.timedelta(days=6))}（今日以降）")
    L.append("")
    wcap = sum(pl.plan[d]["cap"] for d in wdays)
    L.append(f"- 稼働可能時間：{fmt_h(wcap)}")
    ph = defaultdict(float)
    th = defaultdict(float)
    for d in wdays:
        for it in pl.plan[d]["items"]:
            ph[it["task"].pid] += it["hours"]
            th[it["task"].id] += it["hours"]
    L.append("- Project別配分：" + ("なし" if not ph else ""))
    for pid, h in sorted(ph.items(), key=lambda x: -x[1]):
        p = pl.projects.get(pid)
        L.append(f"  - {pid} {p.name if p else ''} {fmt_h(h)}")
    fin = [pl.tasks[tid] for tid, dd in pl.finish_day.items() if dd in wdays]
    L.append("- 完了を目指すTask：" + ("なし" if not fin else ""))
    for t in sorted(fin, key=lambda t: pl.finish_day[t.id]):
        L.append(f"  - {pl.label(t)}（{ja_date(pl.finish_day[t.id])}）")
    wev = [(d, e) for d in wdays for e in pl.cal.events_on(d)]
    L.append("- 固定予定：" + ("なし" if not wev else ""))
    for d, e in wev:
        L.append(f"  - {ja_date(d)} {event_line(pl, e, d)}")
    wun = sum(max(0.0, pl.plan[d]["cap"] - sum(i["hours"] for i in pl.plan[d]["items"])) for d in wdays)
    L.append(f"- 未配分の合計：{fmt_h(wun)}")
    idle = []
    for p in pl.projects.values():
        if p.status != "active" or p.importance < 4:
            continue
        last = pl.last_proj.get(p.id)
        days = (today - last).days if last else None
        if days is None or days >= pl.s["starvation_guard"]["idle_days"]:
            idle.append(f"{p.id} {p.name}：{'記録なし' if days is None else str(days) + '日間未作業'}，今週 {fmt_h(ph.get(p.id, 0))} 配分")
    L.append("- 放置期間が長い重要Project：" + ("なし" if not idle else ""))
    for x in idle:
        L.append(f"  - {x}")
    L.append("")

    L.append("## 締切リスク（計算期間内）")
    L.append("")
    if pl.risks:
        for r in dict.fromkeys(pl.risks):
            L.append(f"- {r}")
    else:
        L.append("- なし")
    L.append("")

    L.append("## 28日間の見通し")
    L.append("")
    L.append("| 日付 | 稼働 | 配分 | 未配分 | 主な作業 |")
    L.append("| --- | --- | --- | --- | --- |")
    for d in pl.days:
        day = pl.plan[d]
        tot = sum(i["hours"] for i in day["items"])
        ph2 = defaultdict(float)
        for it in day["items"]:
            ph2[it["task"].pid] += it["hours"]
        top = "，".join(f"{(pl.projects[pid].name if pid in pl.projects and pl.projects[pid].name else pid)} {fmt_h(h)}"
                       for pid, h in sorted(ph2.items(), key=lambda x: -x[1]))
        L.append(f"| {ja_date(d)} | {fmt_h(day['cap'])} | {fmt_h(tot)} | {fmt_h(max(0.0, day['cap'] - tot))} | {top} |")
    L.append("")

    L.append("## 要確認（シートの更新候補）")
    L.append("")
    items = pl.review_items + pl.follow_ups()
    if items:
        for x in items:
            L.append(f"- {x}")
    else:
        L.append("- なし")
    if pl.learned or pl.event_estimates or pl.remaining_notes:
        L.append("")
        L.append("## 実績ログから補った見込み")
        L.append("")
        for t in pl.learned:
            est, ids, done = t.learned
            tail = f"，この Task の実績 {fmt_h(done)} を引いて残り {fmt_h(t.remaining)}" if done > EPS else ""
            L.append(f"- {pl.label(t)}：見込み {fmt_h(est)}（似た完了 Task {len(ids)}件の実績の中央値：{'，'.join(ids)}{tail}）")
        for e, dur, basis, n in pl.event_estimates:
            L.append(f"- {e.id} {e.name}：終了時刻なし → {fmt_h(dur)} とみなした（{basis}の Event {n}件の長さの中央値）")
        for x in pl.remaining_notes:
            L.append(f"- {x}")
    if pl.warnings:
        L.append("")
        L.append("## 入力の警告")
        L.append("")
        for w in dict.fromkeys(pl.warnings):
            L.append(f"- {w}")
    L.append("")

    L.append("## daily_reviews への貼り付け用")
    L.append("")
    L.append(f"- date：{today}")
    L.append(f"- planned_capacity_hours：{d0['cap']:g}")
    L.append(f"- planned_total_hours：{sum(i['hours'] for i in d0['items']):g}")
    summ = "，".join(f"{i['task'].id} {fmt_h(i['hours'])}" for i in d0["items"])
    L.append(f"- 配分：{summ or 'なし'}")
    L.append("")
    return "\n".join(L)


def write_csv(pl, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["date", "capacity_hours", "task_id", "project_id", "task_name", "hours", "kind", "note"])
        for d in pl.days:
            day = pl.plan[d]
            if not day["items"]:
                w.writerow([d.isoformat(), day["cap"], "", "", "", 0, "", ""])
            for it in day["items"]:
                t = it["task"]
                w.writerow([d.isoformat(), day["cap"], t.id, t.pid, t.name, it["hours"], it["kind"], it["note"]])


# ---------------------------------------------------------------- Toggl import
WORK_LOG_COLUMNS = ["log_id", "date", "project_id", "task_id", "actual_hours", "notes", "created_at",
                    "updated_at", "block_id", "planned_hours", "progress_vs_expected", "block_length_fit",
                    "focus_quality", "interrupted", "incubation_triggered", "after_incubation", "time_of_day",
                    "cognitive_load", "within_event"]
TOGGL_RANGE_RE = re.compile(r"from_(\d{1,2})_(\d{1,2})_(\d{4})_to_(\d{1,2})_(\d{1,2})_(\d{4})")
TASK_ID_RE = re.compile(r"\b(P\d+-T\d+)\b")
LOG_ID_RE = re.compile(r"^L(\d+)$")


def parse_duration(v):
    """Toggl の Duration（H:MM:SS / MM:SS / 小数の時間）を秒にする．"""
    v = (v or "").strip()
    if not v:
        return None
    m = re.fullmatch(r"(\d+):(\d{1,2}):(\d{1,2})", v)
    if m:
        return int(m.group(1)) * 3600 + int(m.group(2)) * 60 + int(m.group(3))
    m = re.fullmatch(r"(\d+):(\d{1,2})", v)
    if m:
        return int(m.group(1)) * 3600 + int(m.group(2)) * 60
    try:
        return int(round(float(v.replace(",", ".")) * 3600))
    except ValueError:
        return None


def fmt_hms(sec):
    return f"{sec // 3600}:{sec % 3600 // 60:02d}:{sec % 60:02d}"


def toggl_range_from_name(name):
    m = TOGGL_RANGE_RE.search(name)
    if not m:
        return None, None
    a = dt.date(int(m.group(3)), int(m.group(1)), int(m.group(2)))
    b = dt.date(int(m.group(6)), int(m.group(4)), int(m.group(5)))
    return a, b


def _find_col(header, names):
    low = [h.strip().lower() for h in header]
    for n in names:
        if n in low:
            return low.index(n)
    return None


class NeedDate(Exception):
    pass


def read_toggl_csv(path, warnings, log_date=None):
    """Toggl の Summary / Detailed CSV を読み，(日付, プロジェクト, 説明) ごとに秒数をまとめて返す．"""
    name = os.path.basename(path)
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = [r for r in csv.reader(f)]
    hi = None
    for i, r in enumerate(rows[:10]):
        if _find_col(r, ["duration", "time", "tracked time", "duration (h)", "hours"]) is not None \
                and _find_col(r, ["project"]) is not None:
            hi = i
            break
    if hi is None:
        warnings.append(f"Toggl：{name} に Project と Duration の列が見つからないため読み飛ばした")
        return []
    header = rows[hi]
    c_proj = _find_col(header, ["project"])
    c_client = _find_col(header, ["client"])
    c_desc = _find_col(header, ["description", "title", "time entry", "entry"])
    c_task = _find_col(header, ["task"])
    c_dur = _find_col(header, ["duration", "time", "tracked time", "duration (h)", "hours"])
    c_date = _find_col(header, ["start date", "date", "start_date", "day"])
    d_from, d_to = toggl_range_from_name(name)
    file_date = log_date or (d_from if d_from and d_from == d_to else None)
    if c_date is None and file_date is None:
        if d_from and d_from != d_to:
            warnings.append(f"Toggl：{name} は複数日の集計で日付の列がないため，日ごとに分けられず読み飛ばした"
                            "（1日ずつ書き出すか，日付を指定してください）")
            return []
        raise NeedDate(name)

    def cell(r, c):
        return (r[c] if c is not None and c < len(r) else "").strip()

    raw, last_proj = [], ""
    for r in rows[hi + 1:]:
        if not any(x.strip() for x in r):
            continue
        proj = cell(r, c_proj)
        if proj.lower().startswith("total") or cell(r, 0).lower().startswith("total"):
            continue
        desc = cell(r, c_desc) or cell(r, c_task)
        sec = parse_duration(cell(r, c_dur))
        if sec is None:
            continue
        if not proj and desc and last_proj:
            proj = last_proj      # 階層表示でプロジェクト名が省略された行
        last_proj = proj or last_proj
        d = parse_date(cell(r, c_date)) if c_date is not None else file_date
        if d is None:
            m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", cell(r, c_date))
            d = dt.date(int(m.group(3)), int(m.group(1)), int(m.group(2))) if m else None
        if d is None:
            warnings.append(f"Toggl：{name} に日付を読めない行があり読み飛ばした")
            continue
        raw.append({"date": d, "project": proj or "(no project)", "client": cell(r, c_client),
                    "desc": desc, "seconds": sec, "source": name})
    # 小計行（説明なし）が同じプロジェクトの明細の合計と一致するなら除く
    groups = defaultdict(list)
    for e in raw:
        groups[(e["date"], e["project"])].append(e)
    out = []
    for key, es in groups.items():
        with_d = [e for e in es if e["desc"]]
        no_d = [e for e in es if not e["desc"]]
        if with_d and no_d:
            total = sum(e["seconds"] for e in with_d)
            no_d = [e for e in no_d if abs(e["seconds"] - total) > 60]
        merged = {}
        for e in with_d + no_d:
            k = e["desc"]
            if k in merged:
                merged[k]["seconds"] += e["seconds"]
            else:
                merged[k] = dict(e)
        out += merged.values()
    return out


def toggl_history(logs):
    """ログに残った Toggl の project・説明 → (project_id, task_id) の対応（新しい記録を優先）．"""
    hist = {}
    for r in sorted(logs, key=lambda r: ((r.get("date") or ""), (r.get("created_at") or ""))):
        tp = (r.get("toggl_project") or "").strip().lower()
        pid = (r.get("project_id") or "").strip()
        if not tp or not pid:
            continue
        val = (pid, (r.get("task_id") or "").strip() or None)
        hist[(tp, (r.get("toggl_description") or "").strip().lower())] = val
        hist[(tp, None)] = val
    return hist


def map_toggl_project(entry, projects, settings, hist=None):
    """戻り値 (project_id, task_id, 根拠)．見つからなければ (None, None, None)．
    順に settings の対応表，ログの記録（完了した project は除く），projects の名前で決める．"""
    tmap = {k.strip().lower(): v.strip() for k, v in settings["toggl"]["project_map"].items()}
    keys = [entry["project"].lower()]
    if entry["desc"]:
        keys.insert(0, f"{entry['project'].lower()}|{entry['desc'].lower()}")
    for k in keys:
        if k in tmap:
            v = tmap[k]
            if TASK_ID_RE.fullmatch(v):
                return v.split("-")[0], v, "map"
            return v, None, "map"
    if hist:
        for k in ((entry["project"].lower(), (entry["desc"] or "").lower()), (entry["project"].lower(), None)):
            v = hist.get(k)
            if v and v[0] in projects and projects[v[0]].status != "done":
                return v[0], v[1], "log"
    name = entry["project"].lower()
    if name in ("", "(no project)"):
        return None, None, None
    hits = []
    for p in projects.values():
        pn = re.sub(r"\bpjt\b", "", p.name.lower()).strip()
        if not pn:
            continue
        if name == p.id.lower() or name in pn or pn in name:
            hits.append(p)
    active = [p for p in hits if p.status != "done"]   # 完了した project には名前だけでは寄せない
    if len(active) == 1:
        return active[0].id, None, "name"
    return None, None, None


def _ascii(s):
    return s.isascii()


def import_toggl(paths, tables, settings, today, log_date=None, now=None, asker=None):
    """Toggl CSV から work_log の新しい行を作る．tables は書き換えない．
    日付の列もファイル名の日付もなく log_date も未指定なら NeedDate を投げる．"""
    res = {"rows": [], "skipped": [], "unmapped": [], "conflicts": [], "warnings": [], "files": []}
    projects = {p.id: p for p in (Project(r) for r in tables["projects"]) if p.id}
    tasks = {r.get("task_id", "").strip(): r for r in tables["tasks"] if r.get("task_id")}
    logs = tables["work_log"]
    entries = []
    for p in paths:
        try:
            es = read_toggl_csv(p, res["warnings"], log_date)
        except (OSError, UnicodeDecodeError, csv.Error) as ex:
            res["warnings"].append(f"Toggl：{os.path.basename(p)} を読めなかった（{ex}）")
            continue
        res["files"].append(os.path.basename(p))
        entries += es
    # ファイル間の重複（同じ日・プロジェクト・説明・秒数）を除く
    seen, uniq = set(), []
    for e in entries:
        k = (e["date"], e["project"], e["desc"], e["seconds"])
        if k in seen:
            continue
        seen.add(k)
        uniq.append(e)

    nums = [int(m.group(1)) for m in (LOG_ID_RE.match((r.get("log_id") or "").strip()) for r in logs) if m]
    nxt = max(max(nums) + 1 if nums else 1, int(settings["toggl"].get("next_log_number") or 0))
    tz = settings["toggl"]["utc_offset"]
    if now is None:
        m = re.fullmatch(r"([+-])(\d{2}):(\d{2})", tz)
        off = dt.timedelta(hours=int(m.group(2)), minutes=int(m.group(3))) * (1 if m.group(1) == "+" else -1) \
            if m else dt.timedelta(hours=9)
        now = dt.datetime.now(dt.timezone(off))
    stamp = now.strftime("%Y-%m-%dT%H:%M:%S") + tz
    min_h = settings["toggl"]["min_minutes"] / 60
    tol = 1 / 60
    hist = toggl_history(logs)
    answers = {}

    def existing_on(d, pid):
        return [r for r in logs if parse_date(r.get("date")) == d and (r.get("project_id") or "").strip() == pid]

    for e in sorted(uniq, key=lambda x: (x["date"], x["project"].lower(), x["desc"].lower())):
        h = e["seconds"] / 3600
        label = f"{e['date']} {e['project']}" + (f" / {e['desc']}" if e["desc"] else "") + f" {fmt_hms(e['seconds'])}"
        if h < min_h:
            res["skipped"].append((label, f"{settings['toggl']['min_minutes']}分未満"))
            continue
        pid, tid, how = map_toggl_project(e, projects, settings, hist)
        m = TASK_ID_RE.search(e["desc"] or "")
        if m and m.group(1) in tasks:
            tid = m.group(1)
            pid = pid or tid.split("-")[0]
        akey = (e["project"].lower(), (e["desc"] or "").lower())
        if not pid and asker:
            if akey not in answers:
                answers[akey] = (None, None)
                for _try in range(3):
                    v = (asker(label) or "").strip().upper()
                    if not v:
                        break
                    if TASK_ID_RE.fullmatch(v) and v in tasks:
                        answers[akey] = (v.split("-")[0], v)
                        break
                    if v in projects:
                        answers[akey] = (v, None)
                        break
                    print(f"{v} は projects・tasks にありません．")
            pid, tid = answers[akey]
        if not pid:
            res["unmapped"].append(label)
            continue
        if pid not in projects:
            res["warnings"].append(f"Toggl：対応表の {pid} が projects にない（{label}）")
            res["unmapped"].append(label)
            continue
        if tid and tid not in tasks:
            res["warnings"].append(f"Toggl：対応表の {tid} が tasks にないため Task なしで記録（{label}）")
            tid = None
        ex = existing_on(e["date"], pid)
        if any(abs((parse_float(r.get("actual_hours")) or 0) - h) <= tol for r in ex):
            res["skipped"].append((label, "同じ日・同じ project に同じ時間の行が既にある"))
            continue
        same_src = [r for r in ex if (r.get("source_file") == e["source"] or e["source"] in (r.get("notes") or ""))
                    and (r.get("toggl_description", e["desc"]) or "") == (e["desc"] or "")]
        if same_src:
            res["conflicts"].append((label, "同じファイル名の既存行が時間違いである（書き出し直しなら既存行を直す）"))
            continue
        proj_s = e["project"] if _ascii(e["project"]) else pid
        parts = [proj_s]
        if e["desc"]:
            if _ascii(e["desc"]):
                parts.append(e["desc"])
            else:
                res["warnings"].append(f"Toggl：説明が英数字以外を含むため notes から省いた（{label}）")
        parts.append(fmt_hms(e["seconds"]))
        src = e["source"] if _ascii(e["source"]) else "Toggl CSV"
        tail = f"Task attribution: {tid}." if tid else "Project-level actual."
        notes = f"{src}: {', '.join(parts)}. {tail}"
        row = {c: "" for c in WORK_LOG_COLUMNS + LOG_EXTRA_COLUMNS}
        row.update({"log_id": f"L{nxt}", "date": e["date"].isoformat(), "project_id": pid, "task_id": tid or "",
                    "actual_hours": repr(h), "notes": notes, "created_at": stamp, "updated_at": stamp,
                    "within_event": "false", "source_file": e["source"], "toggl_project": e["project"],
                    "toggl_description": e["desc"], "duration_seconds": str(e["seconds"])})
        nxt += 1
        res["rows"].append(row)

    return res


LOG_EXTRA_COLUMNS = ["source_file", "toggl_project", "toggl_description", "duration_seconds"]


def log_path(settings):
    """作業ログの場所（相対パスはデータフォルダから見る）．"""
    p = norm_path(settings["log_file"]) or "work_log.csv"
    return p if os.path.isabs(p) else os.path.join(data_dir(settings), p)


def _read_log(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if not rows:
        return None, []
    return [h.strip() for h in rows[0]], rows_to_dicts(rows)


def _append_log(path, header, rows):
    try:
        with open(path, "a", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            for r in rows:
                w.writerow([r.get(h, "") for h in header])
    except PermissionError:
        raise SystemExit(f"ログファイルに書き込めません（Excel などで開いていれば閉じてください）：{path}")


def open_work_log(settings, sheet_rows, warnings):
    """アプリのログファイル（1つ）を読む．なければ管理シートの work_log で作る．
    シートにだけある行（log_id が未登録）は追記する．戻り値 (path, header, rows, 追記した件数)．"""
    path = log_path(settings)
    if not os.path.exists(path):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        header = WORK_LOG_COLUMNS + LOG_EXTRA_COLUMNS
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerow(header)
        except PermissionError:
            raise SystemExit(f"ログファイルを作れません：{path}")
        rows = []
    else:
        header, rows = _read_log(path)
        if header is None:
            header = WORK_LOG_COLUMNS + LOG_EXTRA_COLUMNS
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerow(header)
    added = []
    if settings.get("sync_log_from_sheet", True):
        have = {(r.get("log_id") or "").strip(): r for r in rows}
        for r in sheet_rows:
            lid = (r.get("log_id") or "").strip()
            if not lid:
                continue
            if lid in have:
                o = have[lid]
                same = (o.get("date") == r.get("date") and o.get("project_id") == r.get("project_id")
                        and abs((parse_float(o.get("actual_hours")) or 0) - (parse_float(r.get("actual_hours")) or 0)) < 1e-6)
                if not same:
                    warnings.append(f"ログ：{lid} がシートとログファイルで内容が違う（ログファイルの方を使った）")
                continue
            added.append(r)
            have[lid] = r
        if added:
            _append_log(path, header, added)
            rows = rows + added
    return path, header, rows, len(added)


def save_imported(path, header, rows):
    _append_log(path, header, rows)


def render_toggl(res, log_file):
    L = ["## Toggl 取り込み", ""]
    L.append("- 読み込んだ CSV：" + ("，".join(res["files"]) or "なし"))
    L.append(f"- ログファイルに追記した行：{len(res['rows'])}件" + ("" if res["rows"] else "（新しい実績なし）"))
    for r in res["rows"]:
        tid = f" {r['task_id']}" if r["task_id"] else ""
        L.append(f"  - {r['log_id']} {r['date']} {r['project_id']}{tid} {fmt_h(float(r['actual_hours']))}："
                 f"{r['toggl_project']} / {r['toggl_description'] or '説明なし'}")
    if res["unmapped"]:
        L.append("- project を決められず記録しなかった行（取り込み直すときに project を入力するか，settings.json の toggl.project_map に対応を足す）：")
        L += [f"  - {x}" for x in res["unmapped"]]
    if res["conflicts"]:
        L.append("- 記録しなかった行（同じファイルの同じ作業が時間違いで記録済み．書き出し直しならログファイルの既存行を直す）：")
        L += [f"  - {x}" for x, why in res["conflicts"]]
    if res["skipped"]:
        L.append("- 記録済みなどで取り込まなかった行：")
        L += [f"  - {x}：{why}" for x, why in res["skipped"]]
    L.append(f"- ログファイル：{log_file}")
    for w in dict.fromkeys(res["warnings"]):
        L.append(f"- 注意：{w}")
    L.append("")
    return "\n".join(L)


# ---------------------------------------------------------------- calendar view (HTML)
def _month_add(d, n):
    y, m = d.year + (d.month - 1 + n) // 12, (d.month - 1 + n) % 12 + 1
    return dt.date(y, m, 1)


def calendar_data(pl, settings):
    cs = settings["calendar"]
    first = _month_add(pl.today.replace(day=1), -cs["months_before"])
    last = _month_add(pl.today.replace(day=1), cs["months_after"] + 1) - dt.timedelta(days=1)
    days = []
    d = first
    while d <= last:
        evs = []
        for e in pl.cal.events_on(d):
            iv = pl.cal.interval_on(e, d)
            evs.append({"id": e.id, "name": e.name or e.type or e.id, "type": e.type,
                        "t0": None if iv is None else iv[0], "t1": None if iv is None else iv[1],
                        "override": e.override, "affects": e.affects, "recurrence": e.recurrence,
                        "estimated": e.estimated_end,
                        "notes": next((r.get("notes", "") for r in pl.event_rows if r.get("event_id") == e.id), "")})
        plan = []
        if d in pl.plan:
            for it in pl.plan[d]["items"]:
                pj = pl.projects.get(it["task"].pid)
                plan.append({"label": it["task"].name or it["task"].id, "id": it["task"].id,
                             "project": (pj.name if pj and pj.name else it["task"].pid), "pid": it["task"].pid,
                             "hours": it["hours"], "kind": it["kind"]})
        actual = sum(parse_float(r.get("actual_hours")) or 0 for r in pl.logs if parse_date(r.get("date")) == d)
        days.append({"date": d.isoformat(), "cap": pl.cal.capacity(d), "events": evs, "plan": plan,
                     "actual": round(actual, 2)})
        d += dt.timedelta(days=1)
    return {"today": pl.today.isoformat(), "dayStart": cs["day_start_hour"], "days": days,
            "generated": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}


CALENDAR_HTML = r"""<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8">
<title>予定表</title>
<style>
:root{--hour:44px;--line:#d9dde3;--muted:#6b7280;--bg:#fff;--fg:#1f2937;--accent:#2563eb}
*{box-sizing:border-box}body{margin:0;font-family:"Yu Gothic UI","Meiryo",system-ui,sans-serif;color:var(--fg);background:var(--bg)}
header{display:flex;flex-wrap:wrap;gap:8px;align-items:center;padding:10px 14px;border-bottom:1px solid var(--line);position:sticky;top:0;background:#fff;z-index:5}
button{font:inherit;padding:5px 12px;border:1px solid var(--line);background:#fff;border-radius:6px;cursor:pointer}
button.on{background:var(--accent);color:#fff;border-color:var(--accent)}
#title{font-size:18px;font-weight:600;margin:0 10px}
#legend{margin-left:auto;font-size:12px;color:var(--muted)}
main{display:flex;gap:0}
#view{flex:1;min-width:0}
#detail{width:300px;border-left:1px solid var(--line);padding:12px;font-size:13px;height:calc(100vh - 56px);overflow:auto}
#detail h3{margin:0 0 6px;font-size:15px}
.cols{display:grid;border-bottom:1px solid var(--line);box-sizing:border-box}
.colhead{padding:6px 4px;text-align:center;border-left:1px solid var(--line);font-size:13px;cursor:pointer}
.colhead .cap{font-size:11px;color:var(--muted)}
.colhead.today{background:#eff6ff}
.allday{border-left:1px solid var(--line);padding:2px;min-height:24px}
.chip{font-size:11px;padding:1px 4px;border-radius:4px;margin:1px 0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;cursor:pointer}
.scroll{height:calc(100vh - 175px);overflow-y:auto;position:relative}
.grid{display:grid;position:relative}
.hours{position:relative}
.hlabel{height:var(--hour);font-size:11px;color:var(--muted);text-align:right;padding-right:6px;transform:translateY(-7px)}
.daycol{position:relative;border-left:1px solid var(--line)}
.hline{height:var(--hour);border-top:1px solid var(--line)}
.hline:nth-child(even){border-top-color:#eceef1}
.ev{position:absolute;border-radius:5px;padding:2px 5px;font-size:12px;overflow:hidden;cursor:pointer;border-left:4px solid rgba(0,0,0,.25)}
.ev small{display:block;opacity:.8}
.now{position:absolute;left:0;right:0;border-top:2px solid #dc2626;z-index:3}
.month{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));border-top:1px solid var(--line)}
.mh{padding:6px;text-align:center;font-size:12px;color:var(--muted);border-bottom:1px solid var(--line)}
.mc{min-height:110px;border-right:1px solid var(--line);border-bottom:1px solid var(--line);padding:3px;font-size:12px;cursor:pointer;overflow:hidden}
.mc.other{background:#f8f9fb;color:#9ca3af}
.mc.today{background:#eff6ff}
.mc .dn{font-weight:600}
.mc .cap{float:right;font-size:11px;color:var(--muted)}
.t-lecture{background:#dbeafe}.t-meeting{background:#fde68a}.t-holiday{background:#fecaca}
.t-capacity_override{background:#e5e7eb}.t-trip,.t-travel{background:#d1fae5}.t-other{background:#ede9fe}
.t-default{background:#fce7f3}.noaff{opacity:.55;border-left-style:dashed}
table.pl{border-collapse:collapse;width:100%}button.done{font-size:11px;padding:1px 7px;border-color:#16a34a;color:#15803d}.pj{font-size:11px;color:var(--accent);font-weight:600}.tid{font-size:11px;color:var(--muted)}
body.nodetail #detail{display:none}#detailBtn{margin-left:8px}table.pl td{border-top:1px solid var(--line);padding:3px 2px;vertical-align:top}
</style></head><body>
<header>
  <button id="prev">◀</button><button id="todayBtn">今日</button><button id="next">▶</button>
  <span id="title"></span>
  <button data-v="day">日</button><button data-v="week">週</button><button data-v="month">月</button>
  <span id="legend"></span><button id="detailBtn" title="右側の予定・配分の欄を開閉する">詳細欄を閉じる</button>
</header>
<main><div id="view"></div><aside id="detail"></aside></main>
<script>
const DATA = __DATA__;
const byDate = {}; DATA.days.forEach(d => byDate[d.date] = d);
const WD = ["月","火","水","木","金","土","日"];
let view = "week", cur = parseD(DATA.today);
try{const k=JSON.parse(sessionStorage.getItem("calPos")||"null");if(k&&k.today===DATA.today){view=k.view;cur=parseD(k.cur);}}catch(e){}
function parseD(s){const [y,m,d]=s.split("-").map(Number);return new Date(y,m-1,d);}
function iso(d){return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");}
function add(d,n){const x=new Date(d);x.setDate(x.getDate()+n);return x;}
function mon(d){return add(d,-((d.getDay()+6)%7));}
function sun(d){return add(d,-d.getDay());}
function wd(d){return WD[(d.getDay()+6)%7];}
function h(x){return (Math.round(x*100)/100)+"h";}
function hm(x){const H=Math.floor(x),M=Math.round((x-H)*60);return H+":"+String(M).padStart(2,"0");}
function esc(s){return String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));}
function cls(e){const t=(e.type||"").toLowerCase();const known=["lecture","meeting","holiday","capacity_override","trip","travel","other"];
  return "t-"+(known.includes(t)?t:"default")+(e.affects===false?" noaff":"");}
function info(date){return byDate[iso(date)]||{date:iso(date),cap:null,events:[],plan:[],actual:0};}
function capTxt(d){return d.cap==null?"範囲外":"稼働 "+h(d.cap);}

function layout(evs){ // overlapping timed events side by side
  const s=evs.slice().sort((a,b)=>a.t0-b.t0||b.t1-a.t1), cols=[];let group=[],end=-1;const out=[];
  function flush(){const n=Math.max(1,...group.map(g=>g.col+1));group.forEach(g=>{g.n=n;out.push(g)});group=[];cols.length=0;}
  for(const e of s){if(e.t0>=end&&group.length)flush();
    let c=cols.findIndex(t=>t<=e.t0);if(c<0){c=cols.length;cols.push(0);}cols[c]=e.t1;
    group.push({e,col:c});end=Math.max(end,e.t1);}
  if(group.length)flush();return out;}

function timeView(dates){
  const n=dates.length, tmpl="56px repeat("+n+",minmax(0,1fr))";
  let H='<div class="cols" style="grid-template-columns:'+tmpl+'"><div></div>';
  dates.forEach(d=>{const di=info(d),t=iso(d)===DATA.today?" today":"";
    H+='<div class="colhead'+t+'" data-d="'+iso(d)+'">'+(d.getMonth()+1)+"/"+d.getDate()+"（"+wd(d)+'）<div class="cap">'+capTxt(di)+(di.actual?" / 実績 "+h(di.actual):"")+'</div></div>';});
  H+='<div style="font-size:11px;color:var(--muted);padding:4px">終日</div>';
  dates.forEach(d=>{H+='<div class="allday">'+info(d).events.filter(e=>e.t0==null).map(e=>
    '<div class="chip '+cls(e)+'" data-e="'+esc(e.id)+'" data-d="'+iso(d)+'">'+esc(e.name)+(e.override!=null?"（稼働 "+h(e.override)+"）":"")+'</div>').join("")+'</div>';});
  H+='</div><div class="scroll" id="sc"><div class="grid" style="grid-template-columns:'+tmpl+'"><div class="hours">';
  for(let i=0;i<24;i++)H+='<div class="hlabel">'+(i?i+":00":"")+'</div>';
  H+='</div>';
  dates.forEach(d=>{H+='<div class="daycol">';for(let i=0;i<24;i++)H+='<div class="hline"></div>';
    layout(info(d).events.filter(e=>e.t0!=null)).forEach(({e,col,n})=>{
      const top=e.t0*44,ht=Math.max(18,(e.t1-e.t0)*44-2),w=100/n;
      H+='<div class="ev '+cls(e)+'" data-e="'+esc(e.id)+'" data-d="'+iso(d)+'" style="top:'+top+'px;height:'+ht+'px;left:calc('+(col*w)+'% + 2px);width:calc('+w+'% - 4px)">'+
        esc(e.name)+'<small>'+hm(e.t0)+"–"+hm(e.t1)+(e.estimated?"（終了は見込み）":"")+'</small></div>';});
    if(iso(d)===DATA.today){const now=new Date();H+='<div class="now" style="top:'+((now.getHours()+now.getMinutes()/60)*44)+'px"></div>';}
    H+='</div>';});
  H+='</div></div>';return H;}

function monthView(){
  const f=new Date(cur.getFullYear(),cur.getMonth(),1),start=add(f,-f.getDay());let H='<div class="month">'; // Sunday first
  ["日","月","火","水","木","金","土"].forEach(w=>H+='<div class="mh">'+w+'</div>');
  for(let i=0;i<42;i++){const d=add(start,i);if(i>=35&&d.getMonth()!==cur.getMonth())break;
    const di=info(d),c=(d.getMonth()!==cur.getMonth()?" other":"")+(iso(d)===DATA.today?" today":"");
    H+='<div class="mc'+c+'" data-day="'+iso(d)+'"><span class="dn">'+d.getDate()+'</span><span class="cap">'+(di.cap==null?"":h(di.cap))+'</span>';
    di.events.slice().sort((a,b)=>(a.t0??-1)-(b.t0??-1)).forEach(e=>{
      H+='<div class="chip '+cls(e)+'" data-e="'+esc(e.id)+'" data-d="'+iso(d)+'">'+(e.t0!=null?hm(e.t0)+" ":"")+esc(e.name)+'</div>';});
    H+='</div>';}
  return H+'</div>';}

function render(){
  document.querySelectorAll("button[data-v]").forEach(b=>b.classList.toggle("on",b.dataset.v===view));
  const v=document.getElementById("view");let title;
  if(view==="day"){v.innerHTML=timeView([cur]);title=cur.getFullYear()+"年"+(cur.getMonth()+1)+"月"+cur.getDate()+"日（"+wd(cur)+"）";}
  else if(view==="week"){const m=sun(cur),ds=[...Array(7)].map((_,i)=>add(m,i));v.innerHTML=timeView(ds);
    const e=ds[6];title=(m.getMonth()+1)+"/"+m.getDate()+" 〜 "+(e.getMonth()+1)+"/"+e.getDate();}
  else{v.innerHTML=monthView();title=cur.getFullYear()+"年"+(cur.getMonth()+1)+"月";}
  document.getElementById("title").textContent=title;
  try{sessionStorage.setItem("calPos",JSON.stringify({today:DATA.today,view:view,cur:iso(cur)}));}catch(e){}
  const sc=document.getElementById("sc");if(sc)sc.scrollTop=DATA.dayStart*44;
  alignHead();
  showDay(iso(cur));}

function alignHead(){ // keep header columns in line with the scrolled grid (scrollbar width)
  const sc=document.getElementById("sc"),hd=document.querySelector("#view .cols");
  if(sc&&hd)hd.style.paddingRight=(sc.offsetWidth-sc.clientWidth)+"px";}
window.addEventListener("resize",alignHead);

function showDay(ds,eid){
  const d=byDate[ds]||{date:ds,cap:null,events:[],plan:[],actual:0},el=document.getElementById("detail");
  let H='<h3>'+ds+'（'+wd(parseD(ds))+'）</h3><div>'+capTxt(d)+(d.actual?"，実績 "+h(d.actual):"")+'</div>';
  const e=eid&&d.events.find(x=>x.id===eid);
  if(e){H+='<h3 style="margin-top:12px">'+esc(e.name)+'</h3><div>'+esc(e.id)+" / "+esc(e.type)+'</div><div>'+
    (e.t0==null?"終日":hm(e.t0)+"–"+hm(e.t1)+(e.estimated?"（終了時刻は過去の同種の予定から見込んだ値）":""))+'</div>'+(e.override!=null?'<div>稼働時間の指定：'+h(e.override)+'</div>':"")+
    '<div>稼働時間への影響：'+(e.affects===false?"なし":"あり")+'</div>'+(e.recurrence?'<div>繰り返し：'+esc(e.recurrence)+'</div>':"")+
    (e.notes?'<p style="white-space:pre-wrap;color:var(--muted)">'+esc(e.notes)+'</p>':"");}
  H+='<h3 style="margin-top:12px">予定（'+d.events.length+'件）</h3>';
  H+=d.events.length?d.events.map(x=>'<div class="chip '+cls(x)+'" data-e="'+esc(x.id)+'" data-d="'+ds+'">'+(x.t0==null?"終日 ":hm(x.t0)+"–"+hm(x.t1)+" ")+esc(x.name)+'</div>').join(""):'<div style="color:var(--muted)">なし</div>';
  if(d.plan.length){const ok=canDone();H+='<h3 style="margin-top:12px">配分</h3><table class="pl">'+d.plan.map(p=>'<tr><td><div class="pj">'+esc(p.project||p.pid||"")+'</div>'+esc(p.label)+(p.id?' <span class="tid">'+esc(p.id)+'</span>':'')+'</td><td style="white-space:nowrap">'+h(p.hours)+'</td>'+(ok&&p.id?'<td><button class="done" data-done="'+esc(p.id)+'">完了</button></td>':'')+'</tr>').join("")+'</table>';}
  el.innerHTML=H;}

function canDone(){try{return window.parent!==window&&typeof window.parent.markDone==="function";}catch(e){return false;}}
function setDetail(open){document.body.classList.toggle("nodetail",!open);
  document.getElementById("detailBtn").textContent=open?"詳細欄を閉じる":"詳細欄を開く";
  try{localStorage.setItem("calDetail",open?"1":"0");}catch(e){}alignHead();}
document.getElementById("detailBtn").onclick=()=>setDetail(document.body.classList.contains("nodetail"));
try{if(localStorage.getItem("calDetail")==="0")setDetail(false);}catch(e){}

document.addEventListener("click",ev=>{
  const dn=ev.target.closest("[data-done]");if(dn){dn.disabled=true;window.parent.markDone(dn.dataset.done).then(ok=>{if(!ok)dn.disabled=false;});return;}
  const t=ev.target.closest("[data-e]");if(t){showDay(t.dataset.d,t.dataset.e);if(document.body.classList.contains("nodetail"))setDetail(true);ev.stopPropagation();return;}
  const c=ev.target.closest("[data-day]");if(c){cur=parseD(c.dataset.day);view="day";render();return;}
  const hd=ev.target.closest(".colhead");if(hd){cur=parseD(hd.dataset.d);view="day";render();}});
document.querySelectorAll("button[data-v]").forEach(b=>b.onclick=()=>{view=b.dataset.v;render();});
function step(s){if(view==="day")cur=add(cur,s);else if(view==="week")cur=add(cur,7*s);else cur=new Date(cur.getFullYear(),cur.getMonth()+s,1);render();}
document.getElementById("prev").onclick=()=>step(-1);document.getElementById("next").onclick=()=>step(1);
document.getElementById("todayBtn").onclick=()=>{cur=parseD(DATA.today);render();};
document.addEventListener("keydown",e=>{if(e.key==="ArrowLeft")step(-1);if(e.key==="ArrowRight")step(1);
  if(e.key==="d")view="day",render();if(e.key==="w")view="week",render();if(e.key==="m")view="month",render();});
document.getElementById("legend").textContent="範囲 "+DATA.days[0].date+" 〜 "+DATA.days[DATA.days.length-1].date+"，作成 "+DATA.generated+"（← → で移動，d/w/m で切替）";
render();
</script></body></html>
"""


def calendar_html(pl, settings):
    data = json.dumps(calendar_data(pl, settings), ensure_ascii=False).replace("</", "<\\/")
    return CALENDAR_HTML.replace("__DATA__", data)


def write_calendar_html(pl, settings, path):
    with open(path, "w", encoding="utf-8") as f:
        f.write(calendar_html(pl, settings))
    return path


# ---------------------------------------------------------------- main
def split_paths(v):
    """ドラッグ＆ドロップで入る「"C:\\a b.csv" C:\\c.csv」のような文字列をパスに分ける．"""
    return [a or b for a, b in re.findall(r'"([^"]+)"|(\S+)', v)]


def ask(prompt):
    try:
        return input(prompt).strip()
    except EOFError:
        return ""


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="Schedule Management の配分計算（管理シートには書き込まない）")
    ap.add_argument("--input", help="管理シートの xlsx，またはタブ別 CSV のフォルダ（省略時はデータフォルダの最新 xlsx）")
    ap.add_argument("--import-sheet", metavar="XLSX", help="管理シートの xlsx を読み込み，アプリのデータに反映する")
    ap.add_argument("--data-dir", help="アプリのデータと作業ログを置くフォルダ（次回以降も使う）")
    ap.add_argument("--date", help="計画日 YYYY-MM-DD（既定：今日）")
    ap.add_argument("--capacity", type=float, help="今日の稼働時間（最終値）")
    ap.add_argument("--mood", choices=["normal", "low"], help="low なら稼働時間 x0.75")
    ap.add_argument("--days", type=int, help="計算期間（日数，既定 28）")
    ap.add_argument("--settings", default=os.path.join(APP_DIR, "settings.json"))
    ap.add_argument("--out", help="出力フォルダ")
    ap.add_argument("--ask", action="store_true", help="日付・稼働時間・気分を対話で入力")
    ap.add_argument("--quiet", action="store_true", help="画面には今日の計画だけ出す")
    ap.add_argument("--toggl", nargs="+", metavar="CSV", help="取り込む Toggl の CSV（指定したものだけ取り込む）")
    ap.add_argument("--log-date", help="Toggl CSV の作業日 YYYY-MM-DD（CSV に日付がないとき）")
    ap.add_argument("--no-calendar", action="store_true", help="予定表（HTML）を作らない")
    ap.add_argument("--open", action="store_true", help="作った予定表をブラウザで開く")
    a = ap.parse_args(argv)
    settings = load_settings(a.settings)
    if a.data_dir:
        try:
            folder, copied = save_data_dir(a.settings, a.data_dir, settings)
        except ValueError as ex:
            raise SystemExit(str(ex))
        print(f"データフォルダを {folder} にしました（次回以降も使う）．"
              + (f"前のフォルダから {'，'.join(copied)} をコピーしました．" if copied else ""))

    if a.ask:
        v = ask("計画日（空欄＝今日，例 2026-12-14）：")
        if v:
            a.date = v
        v = ask("今日の稼働時間（空欄＝予定から自動計算）：")
        if v:
            a.capacity = float(v)
        v = ask("気分・体調が低調なら low と入力（空欄＝普通）：")
        if v.lower() in ("low", "l"):
            a.mood = "low"
        if not a.toggl:
            v = ask("取り込む Toggl の CSV（ファイルをここにドラッグ＆ドロップ，空欄＝取り込まない）：")
            if v:
                a.toggl = split_paths(v)

    today = parse_date(a.date) if a.date else dt.date.today()
    if today is None:
        raise SystemExit("日付は YYYY-MM-DD で指定してください．")
    if a.import_sheet:
        import data_store as DS
        sheet = load_tables(a.import_sheet)
        n = DS.apply_sheet(settings, sheet)
        _, _, _, nlog = open_work_log(settings, sheet["work_log"], [])
        print("管理シートを読み込みました：" + "，".join(f"{DS.LABELS[t]} {n[t]} 行" for t in DS.STORE_TABS)
              + f"，作業ログ {nlog} 行（保存先 {data_dir(settings)}）")
    path = resolve_input(settings, a.input)
    if not path or not os.path.exists(path):
        raise SystemExit(f"データが見つかりません．--import-sheet で管理シートの xlsx を読み込むか，"
                         f"データフォルダ {data_dir(settings)} に xlsx を置いてください．")
    tables = load_tables(path)
    if os.path.isdir(path):
        input_desc = f"アプリのデータ（{path}）"
    else:
        mtime = dt.datetime.fromtimestamp(os.path.getmtime(path))
        input_desc = f"{os.path.basename(path)}（保存 {mtime:%Y-%m-%d %H:%M}）"
    out_dir = a.out or os.path.join(APP_DIR, settings["output_dir"])
    os.makedirs(out_dir, exist_ok=True)

    logp, log_header, log_rows, synced = open_work_log(settings, tables["work_log"], [])
    tables["work_log"] = log_rows
    tres = None
    if a.toggl:
        files = []
        for f in a.toggl:
            if os.path.exists(f):
                files.append(f)
            else:
                print(f"Toggl の CSV が見つかりません：{f}")
        log_date = parse_date(a.log_date) if a.log_date else None
        while True:
            try:
                asker = None
                if sys.stdin and sys.stdin.isatty():
                    asker = lambda lab: ask(f"{lab} を記録する project か Task（例 P13 / P13-T1，空欄＝記録しない）：")
                tres = import_toggl(files, tables, settings, today, log_date=log_date, asker=asker)
                break
            except NeedDate as ex:
                if not sys.stdin or not sys.stdin.isatty():
                    raise SystemExit(f"{ex} には日付がありません．--log-date YYYY-MM-DD で作業日を指定してください．")
                v = ask(f"{ex} の作業日（空欄＝{today}，例 2026-12-09）：")
                log_date = parse_date(v) if v else today
                if log_date is None:
                    print("日付は YYYY-MM-DD で入力してください．")
        if tres["rows"]:
            save_imported(logp, log_header, tres["rows"])
            tables["work_log"] = log_rows + tres["rows"]

    pl = Planner(tables, settings, today, cap_today=a.capacity, mood=a.mood, days=a.days).run()
    text = render(pl, input_desc)
    if tres is not None:
        text = text.rstrip("\n") + "\n\n" + render_toggl(tres, logp)

    md = os.path.join(out_dir, f"plan_{today.isoformat()}.md")
    cs = os.path.join(out_dir, f"allocations_{today.isoformat()}.csv")
    with open(md, "w", encoding="utf-8") as f:
        f.write(text)
    write_csv(pl, cs)
    cal = None
    if not a.no_calendar:
        cal = write_calendar_html(pl, settings, os.path.join(out_dir, "calendar.html"))
    if a.quiet:
        print(text.split("\n## 今週")[0])
        if tres is not None:
            print(render_toggl(tres, logp))
    else:
        print(text)
    print(f"\n保存先：{md}\n        {cs}")
    print(f"        {logp}（作業ログ{'，シートから ' + str(synced) + ' 行を追記' if synced else ''}）")
    if cal:
        print(f"        {cal}（予定表）")
        if a.open:
            import webbrowser
            webbrowser.open("file:///" + os.path.abspath(cal).replace(os.sep, "/").lstrip("/"))


if __name__ == "__main__":
    main()
