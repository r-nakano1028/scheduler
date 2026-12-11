#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""アプリのデータ（projects / tasks / events / daily_reviews の CSV）を読み書きする．

データフォルダ（settings の data_dir）に，管理シートと同じ列の CSV を置く．
- 入力欄からの追加・編集・削除はここに保存する．
- 管理シート（xlsx など）を読むときは ID で突き合わせ，増えた行・変わった行を確かめてから反映する．
- 書き換える前のファイルは data_dir/backup/ に残す（新しいものから 30 個）．
管理シート（Google Drive）には書き込まない．
"""
import csv
import datetime as dt
import glob
import os
import re

import schedule_app as A

STORE_TABS = ["projects", "tasks", "events", "daily_reviews"]
KEYS = {"projects": "project_id", "tasks": "task_id", "events": "event_id", "daily_reviews": "date"}
LABELS = {"projects": "プロジェクト", "tasks": "タスク", "events": "イベント", "daily_reviews": "日次レビュー"}
DEFAULT_COLUMNS = {
    "projects": ["project_id", "project_name", "description", "importance", "status", "current_phase",
                 "next_milestone", "last_worked", "created_at", "updated_at", "notes", "status_changed_at",
                 "review_date"],
    "tasks": ["task_id", "project_id", "task_name", "description", "task_type", "status", "deadline",
              "estimated_hours", "remaining_hours", "last_worked", "created_at", "updated_at", "source",
              "confidence", "notes", "remaining_hours_basis", "status_changed_at", "depends_on",
              "time_log_complete", "execution_state", "revisit_date"],
    "events": ["event_id", "start_date", "end_date", "start_time", "end_time", "event_type", "recurrence",
               "capacity_override_hours", "status", "notes", "event_name", "affects_capacity", "created_at",
               "updated_at"],
    "daily_reviews": ["date", "planned_capacity_hours", "planned_total_hours", "actual_total_hours",
                      "start_condition", "end_condition", "overall_load", "switching_cost", "schedule_fit",
                      "logs_complete", "high_load_context_count", "task_switch_count", "notes", "created_at",
                      "updated_at"],
}
AUTO_COLUMNS = {"created_at", "updated_at", "status_changed_at"}
BACKUP_KEEP = 30

# 入力欄の作り（type: text / textarea / date / time / number / select / choice（選択＋新規追加） / project / recurrence / bool）
FIELDS = {
    "projects": [
        ("project_id", "ID", "id"), ("project_name", "名前", "text"), ("status", "状態", "select"),
        ("importance", "重要度（1〜5）", "select"), ("description", "説明", "textarea"),
        ("current_phase", "今の段階", "text"), ("next_milestone", "次の区切り", "text"),
        ("review_date", "見直す日", "date"), ("last_worked", "最終作業日", "date"), ("notes", "メモ", "textarea"),
    ],
    "tasks": [
        ("task_id", "ID", "id"), ("project_id", "プロジェクト", "project"), ("task_name", "名前", "text"),
        ("status", "状態", "select"), ("task_type", "種類", "choice"), ("deadline", "期限", "date"),
        ("estimated_hours", "見込み時間（h）", "number"), ("remaining_hours", "残り時間（h）", "number"),
        ("remaining_hours_basis", "残り時間の根拠", "select"), ("depends_on", "先に終える Task（ID，カンマ区切り）", "text"),
        ("revisit_date", "再開する日", "date"), ("execution_state", "実行状態", "select"),
        ("source", "出どころ", "select"), ("description", "説明", "textarea"),
        ("last_worked", "最終作業日", "date"), ("notes", "メモ（例 deadline_kind=external）", "textarea"),
    ],
    "events": [
        ("event_id", "ID", "id"), ("event_name", "名前", "text"), ("event_type", "種類", "choice"),
        ("status", "状態", "select"), ("start_date", "開始日", "date"), ("end_date", "終了日（毎週なら繰り返しの最終日）", "date"),
        ("start_time", "開始時刻", "time"), ("end_time", "終了時刻（空欄なら実績から見込む）", "time"),
        ("recurrence", "繰り返し", "recurrence"),
        ("capacity_override_hours", "その日の稼働時間（上書き，h）", "number"),
        ("affects_capacity", "稼働時間に影響する", "bool"), ("notes", "メモ", "textarea"),
    ],
}
REQUIRED = {"projects": ["project_name"], "tasks": ["project_id", "task_name"],
            "events": ["event_name", "start_date"], "daily_reviews": ["date"]}
DEFAULT_OPTIONS = {
    ("projects", "status"): ["active", "pending", "paused", "done"],
    ("projects", "importance"): ["1", "2", "3", "4", "5"],
    ("tasks", "status"): ["active", "pending", "paused", "done"],
    ("tasks", "task_type"): ["research", "teaching", "admin"],
    ("tasks", "remaining_hours_basis"): ["", "current", "baseline"],
    ("tasks", "execution_state"): ["normal"],
    ("tasks", "source"): ["user", "inferred"],
    ("events", "status"): ["active", "cancelled"],
    ("events", "event_type"): ["lecture", "meeting", "holiday", "capacity_override", "travel", "other"],
}
NEW_DEFAULTS = {
    "projects": {"status": "active", "importance": "3"},
    "tasks": {"status": "active", "task_type": "research", "source": "user", "execution_state": "normal"},
    "events": {"status": "active", "event_type": "other", "affects_capacity": "true"},
}


# ---------------------------------------------------------------- files
def tab_path(settings, tab):
    return os.path.join(A.data_dir(settings), tab + ".csv")


def store_exists(settings):
    return all(os.path.exists(tab_path(settings, t)) for t in ("projects", "tasks", "events"))


def read_tab(settings, tab):
    """(header, rows) を返す．ファイルがなければ既定の列で空．"""
    p = tab_path(settings, tab)
    if not os.path.exists(p):
        return list(DEFAULT_COLUMNS[tab]), []
    with open(p, encoding="utf-8-sig", newline="") as f:
        raw = list(csv.reader(f))
    if not raw:
        return list(DEFAULT_COLUMNS[tab]), []
    header = [h.strip() for h in raw[0]]
    rows = []
    for r in raw[1:]:
        if not any(x.strip() for x in r):
            continue
        rows.append({h: (r[i] if i < len(r) else "") for i, h in enumerate(header) if h})
    return header, rows


def _backup(settings, path):
    if not os.path.exists(path):
        return None
    bdir = os.path.join(A.data_dir(settings), "backup")
    os.makedirs(bdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(path))[0]
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    dst = os.path.join(bdir, f"{stem}_{stamp}.csv")
    with open(path, "rb") as src, open(dst, "wb") as out:
        out.write(src.read())
    old = sorted(glob.glob(os.path.join(bdir, stem + "_*.csv")))
    for x in old[:-BACKUP_KEEP]:
        try:
            os.remove(x)
        except OSError:
            pass
    return dst


def write_tab(settings, tab, header, rows):
    p = tab_path(settings, tab)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    _backup(settings, p)
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(header)
        for r in rows:
            w.writerow([r.get(h, "") for h in header])
    try:
        os.replace(tmp, p)
    except PermissionError:
        os.remove(tmp)
        raise ValueError(f"{os.path.basename(p)} に書き込めません．Excel などで開いていたら閉じてください．")


def now_iso(settings):
    tz = settings["toggl"].get("utc_offset", "+09:00")
    m = re.fullmatch(r"([+-])(\d{2}):(\d{2})", tz or "")
    off = dt.timedelta(hours=int(m.group(2)), minutes=int(m.group(3))) * (1 if m.group(1) == "+" else -1) \
        if m else dt.timedelta(hours=9)
    return dt.datetime.now(dt.timezone(off)).isoformat(timespec="seconds")


def ensure_store(settings):
    """projects・tasks・events の CSV がなければ，列だけのファイルを作る．"""
    for tab in ("projects", "tasks", "events"):
        p = tab_path(settings, tab)
        if not os.path.exists(p):
            os.makedirs(os.path.dirname(p), exist_ok=True)
            with open(p, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerow(DEFAULT_COLUMNS[tab])


# ---------------------------------------------------------------- reading a sheet
def load_sheet(path):
    """管理シート（xlsx またはタブ別 CSV のフォルダ）を読み，tables を返す．"""
    return A.load_tables(path)


def _norm(v):
    v = "" if v is None else str(v).strip()
    if re.fullmatch(r"-?\d+\.0+", v):   # 3.0 と 3 は同じとみなす
        v = v.split(".")[0]
    return v


def diff_sheet(settings, sheet):
    """シートと保存済みデータを ID で突き合わせる．"""
    out = {}
    for tab in STORE_TABS:
        key = KEYS[tab]
        srows = [r for r in sheet.get(tab, []) if _norm(r.get(key))]
        header, rows = read_tab(settings, tab)
        local = {_norm(r.get(key)): r for r in rows}
        added, changed = [], []
        seen = set()
        for r in srows:
            k = _norm(r.get(key))
            if k in seen:
                continue
            seen.add(k)
            if k not in local:
                added.append(k)
                continue
            fields = {}
            for c, v in r.items():
                if c and _norm(v) != _norm(local[k].get(c, "")):
                    fields[c] = [local[k].get(c, ""), v]
            if fields:
                changed.append({"id": k, "fields": fields})
        only_local = [k for k in local if k not in seen]
        out[tab] = {"added": added, "changed": changed, "only_local": only_local,
                    "names": {_norm(r.get(key)): row_title(tab, r) for r in srows}}
    return out


def apply_sheet(settings, sheet, accept=None):
    """シートの行を反映する．accept は {tab: [id, ...]}（None なら増えた行・変わった行をすべて）．
    戻り値は {tab: 反映した行数}．"""
    d = diff_sheet(settings, sheet)
    done = {}
    for tab in STORE_TABS:
        key = KEYS[tab]
        want = set(d[tab]["added"]) | {c["id"] for c in d[tab]["changed"]}
        if accept is not None:
            want &= set(accept.get(tab, []))
        if not want and os.path.exists(tab_path(settings, tab)):
            done[tab] = 0
            continue
        header, rows = read_tab(settings, tab)
        srows = sheet.get(tab, [])
        scols = list(srows[0].keys()) if srows else []
        if not os.path.exists(tab_path(settings, tab)) and scols:
            header = [c for c in scols if c]
        for c in scols:
            if c and c not in header:
                header.append(c)
        idx = {_norm(r.get(key)): i for i, r in enumerate(rows)}
        n = 0
        for r in srows:
            k = _norm(r.get(key))
            if k not in want:
                continue
            want.discard(k)
            new = {c: ("" if v is None else str(v)) for c, v in r.items() if c}
            if k in idx:
                merged = dict(rows[idx[k]])
                merged.update(new)
                rows[idx[k]] = merged
            else:
                rows.append(new)
                idx[k] = len(rows) - 1
            n += 1
        write_tab(settings, tab, header, rows)
        done[tab] = n
    ensure_store(settings)
    return done


def row_title(tab, r):
    if tab == "projects":
        return r.get("project_name", "")
    if tab == "tasks":
        return r.get("task_name", "")
    if tab == "events":
        return f"{r.get('event_name', '')}（{r.get('start_date', '')}）"
    return r.get("notes", "")[:40]


# ---------------------------------------------------------------- editing
def next_id(tab, rows, row):
    key = KEYS[tab]
    ids = [r.get(key, "") for r in rows]
    if tab == "projects":
        nums = [int(m.group(1)) for x in ids for m in [re.fullmatch(r"P(\d+)", x)] if m]
        return f"P{max(nums, default=0) + 1}"
    if tab == "tasks":
        pid = row.get("project_id", "")
        nums = [int(m.group(1)) for x in ids for m in [re.fullmatch(re.escape(pid) + r"-T(\d+)", x)] if m]
        return f"{pid}-T{max(nums, default=0) + 1}"
    if tab == "events":
        nums = [int(m.group(1)) for x in ids for m in [re.fullmatch(r"E(\d+)", x)] if m]
        return f"E{max(nums, default=0) + 1}"
    raise ValueError("この表には ID を自動で付けられません．")


def _check(tab, row, settings):
    errs = []
    for c in REQUIRED.get(tab, []):
        if not (row.get(c) or "").strip():
            label = next((f[1] for f in FIELDS.get(tab, []) if f[0] == c), c)
            errs.append(f"{label}を入れてください．")
    for c, label, typ in FIELDS.get(tab, []):
        v = (row.get(c) or "").strip()
        if not v:
            continue
        if typ == "date" and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
            errs.append(f"{label}は YYYY-MM-DD で入れてください．")
        elif typ == "date" and A.parse_date(v) is None:
            errs.append(f"{label}の日付が正しくありません．")
        elif typ == "time" and not re.fullmatch(r"([01]?\d|2[0-3]):[0-5]\d", v):
            errs.append(f"{label}は HH:MM で入れてください．")
        elif typ == "number":
            try:
                if float(v) < 0:
                    errs.append(f"{label}は 0 以上にしてください．")
            except ValueError:
                errs.append(f"{label}は数字で入れてください．")
    if tab == "events":
        s, e = A.parse_date(row.get("start_date")), A.parse_date(row.get("end_date"))
        if s and e and e < s:
            errs.append("終了日が開始日より前です．")
        rec = (row.get("recurrence") or "").strip().upper()
        if rec and not e:
            errs.append("繰り返すときは終了日（繰り返しの最終日）を入れてください．")
        if rec and not re.fullmatch(r"FREQ=WEEKLY(;INTERVAL=\d+)?(;BYDAY=(MO|TU|WE|TH|FR|SA|SU)(,(MO|TU|WE|TH|FR|SA|SU))*)?", rec):
            errs.append("繰り返しは「毎週」と曜日で指定してください．")
    if errs:
        raise ValueError(" ".join(errs))


def save_row(settings, tab, row, original_id=None):
    """入力欄の内容を保存する．original_id があればその行を書き換え，なければ新しく足す．戻り値は保存した行．"""
    if tab not in FIELDS:
        raise ValueError("この表は入力欄から編集できません．")
    key = KEYS[tab]
    header, rows = read_tab(settings, tab)
    row = {k: ("" if v is None else str(v).strip()) for k, v in row.items() if k in header or k in DEFAULT_COLUMNS[tab]}
    now = now_iso(settings)
    for c in DEFAULT_COLUMNS[tab]:
        if c not in header:
            header.append(c)
    if original_id:
        i = next((i for i, r in enumerate(rows) if r.get(key) == original_id), None)
        if i is None:
            raise ValueError(f"{original_id} が見つかりません．もう一度読み込んでください．")
        old = rows[i]
        new = dict(old)
        new.update({k: v for k, v in row.items() if k not in AUTO_COLUMNS and k != key})
    else:
        old = None
        new = dict(NEW_DEFAULTS.get(tab, {}))
        new.update({k: v for k, v in row.items() if v != "" and k not in AUTO_COLUMNS and k != key})
    if tab == "events" and new.get("start_date") and not new.get("end_date") and not new.get("recurrence"):
        new["end_date"] = new["start_date"]
    if tab == "tasks":
        _, projects = read_tab(settings, "projects")
        if new.get("project_id") and new["project_id"] not in {p.get("project_id") for p in projects}:
            raise ValueError(f"プロジェクト {new['project_id']} が見つかりません．")
    _check(tab, new, settings)
    if old is not None:
        if all(_norm(new.get(c)) == _norm(old.get(c)) for c in header):
            return old
        new["updated_at"] = now
        if _norm(new.get("status")) != _norm(old.get("status")):
            new["status_changed_at"] = now
        rows[i] = new
    else:
        new[key] = next_id(tab, rows, new)
        new["created_at"] = new["updated_at"] = now
        if "status_changed_at" in header:
            new["status_changed_at"] = now
        rows.append(new)
    write_tab(settings, tab, header, rows)
    ensure_store(settings)
    return new


def delete_row(settings, tab, rid, log_rows=()):
    if tab not in FIELDS:
        raise ValueError("この表は入力欄から編集できません．")
    key = KEYS[tab]
    if tab == "projects":
        _, tasks = read_tab(settings, "tasks")
        n = sum(1 for t in tasks if t.get("project_id") == rid)
        if n:
            raise ValueError(f"{rid} には Task が {n} 件あるため削除できません．状態を done にしてください．")
    if tab in ("projects", "tasks"):
        col = "project_id" if tab == "projects" else "task_id"
        n = sum(1 for r in log_rows if r.get(col) == rid)
        if n:
            raise ValueError(f"{rid} には作業ログが {n} 件あるため削除できません．状態を done にしてください．")
    header, rows = read_tab(settings, tab)
    keep = [r for r in rows if r.get(key) != rid]
    if len(keep) == len(rows):
        raise ValueError(f"{rid} が見つかりません．")
    write_tab(settings, tab, header, keep)


def field_specs(settings):
    """入力欄の作りと選択肢を返す．選択肢は既定値と今のデータにある値を合わせたもの．"""
    out = {}
    for tab, fields in FIELDS.items():
        _, rows = read_tab(settings, tab)
        specs = []
        for c, label, typ in fields:
            sp = {"name": c, "label": label, "type": typ, "required": c in REQUIRED.get(tab, [])}
            if typ in ("select", "choice"):
                opts = list(DEFAULT_OPTIONS.get((tab, c), []))
                for r in rows:
                    v = _norm(r.get(c))
                    if typ == "choice" and not v:
                        continue
                    if v not in opts:
                        opts.append(v)
                sp["options"] = opts
            specs.append(sp)
        out[tab] = {"fields": specs, "key": KEYS[tab], "label": LABELS[tab], "defaults": NEW_DEFAULTS.get(tab, {})}
    return out


def list_rows(settings, tab):
    _, rows = read_tab(settings, tab)
    return rows
