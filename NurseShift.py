"""
NurseShift.py 병원 간호사 근무 시간표 (License) Lv5  Ver 1.6_261115
라이센스 버젼 : 라이센스부여프로그램 nurse_keygen.py
라이센스 키 license_private.pem
간호사 명단 : 실행할 때는 database/nurse_real.db 를 우선 사용
              (DB가 비었거나 이상이 있을 때만 nurse_data.xlsx 에서 복구,
               평소에는 '간호사 관리 > 엑셀에서 불러오기' 로 필요할 때 불러옴)
              명단을 바꿀 때마다 nurse_data.xlsx 에도 자동 저장(백업)
등급별 최소 인원 : 설정 > '근무별 등급별 최소 인원' (주간/저녁/야간 × NA/RN/CN/Charge, 0이면 없어도 가능)

[Ver 1.6 추가·개선]
 · 근무 선호 확대 : 혼합 / 주간 선호 / 저녁 선호 / 야간 선호 + 주간 선호(All) / 저녁 선호(All) / 야간 선호(All)
                    (All = 해당 근무만 100% 배정. 야간 선호(All)는 '월 최대 야간 횟수' 제한을 받지 않음)
                    · 선호(일반) : 해당 근무를 우선 배정하되 인원이 모자라면 다른 근무도 배정
                    · 엑셀 명단의 '근무 선호' 열에도 위 7가지 이름을 그대로 사용

[Ver 1.5 추가·개선]
 · 칸 잠금 : 칸을 클릭 > '이 칸 잠금' 하면 '근무표 생성'을 다시 눌러도 그 근무가 그대로 유지됩니다.
             (희망 휴무·고정 근무 보장, 직접 입력 창에서 입력한 칸을 바로 잠글 수도 있음, 근무표와 함께 저장)
 · 📈 통계   : 간호사별 근무 횟수·야간·휴일 근무·최대 연속 근무·피로도와 날짜별 인원 요약
 · 🖨 인쇄용 HTML : 브라우저로 열어 Ctrl+P 로 A4 가로 인쇄 / PDF 저장 (Ctrl+P)
 · 휴일 표시 : 신정·삼일절·어린이날·현충일·광복절·개천절·한글날·성탄절 자동 표시,
               설날·추석·대체공휴일 등은 설정 > '추가 휴일' 에 입력 → '휴일' 근무 횟수에 반영
 · DB 자동 백업 : 하루 한 번 database/backup 에 저장(최근 14개 보관), 설정 화면에서 수동 백업·폴더 열기
 · 엑셀 저장 : A4 가로 한 페이지 너비 인쇄 설정, 제목 줄 반복, 휴일 색 표시
 · 안정성 : 손상된 저장 근무표가 있어도 새 근무표 생성이 멈추지 않도록 보완
"""
import os
import re
import sys
import html
import json
import math
import uuid
import base64
import hashlib
import platform
import random
import sqlite3
import struct
import calendar
import tempfile
import subprocess
import webbrowser
import tkinter as tk
from pathlib import Path
from tkinter import ttk, messagebox, filedialog
from tkinter import font as tkfont
from datetime import datetime, date, timedelta

# ─────────────────────────────────────────────
#  병원 설정 / 상수
# ─────────────────────────────────────────────
# ✅ 데이터베이스 디렉토리 생성
def app_dir():
    """실행파일(exe)로 묶였으면 exe가 있는 폴더, 아니면 이 .py 파일이 있는 폴더"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))

BASE_DIR = app_dir()
db_dir = os.path.join(BASE_DIR, "database")
try:
    os.makedirs(db_dir, exist_ok=True)          # database 폴더가 없으면 자동 생성
except OSError:                                 # 쓰기 권한이 없는 위치(예: Program Files)일 때만 사용자 폴더로 대체
    BASE_DIR = os.path.join(os.path.expanduser("~"), "NurseShift")
    db_dir = os.path.join(BASE_DIR, "database")
    os.makedirs(db_dir, exist_ok=True)
DB_FILE = os.path.join(db_dir, "nurse_real.db")      # 파일이 없으면 sqlite3가 처음 연결할 때 자동 생성
BACKUP_DIR = os.path.join(db_dir, "backup")          # DB 자동/수동 백업 폴더
NURSE_XLSX = os.path.join(BASE_DIR, "nurse_data.xlsx")     # 간호사 명단 엑셀 (백업 / 복구 / 수동 불러오기용)

WORK = ("D", "E", "N")          # 근무
OFF = ("O", "V")                # 휴무 / 연차
SENIOR = ("CN", "Charge")       # 책임·주임간호사
FORBIDDEN = {("N", "D"), ("N", "E"), ("E", "D")}   # 연속 불가 전환

SHIFT_LABEL = {"D": "주간",
               "E": "저녁",
               "N": "야간",
               "O": "휴무",
               "V": "연차"}
LEVELS = ["NA", "RN", "CN", "Charge"]
LEVEL_LABEL = {"NA":"간호보조사(NA)",
               "RN": "일반간호사(RN)",
               "CN": "주임간호사(CN)",
               "Charge": "책임간호사(Charge)"}
LEVEL_SHORT = {"NA":"NA", "RN": "RN", "CN": "CN", "Charge": "책임"}
# 근무 선호: 선호(일반)는 우선 배정, All 은 해당 근무만 100% 배정
PREFS = ["Mixed", "Day", "Evening", "Night", "DayAll", "EveningAll", "NightAll"]
PREF_LABEL = {"Mixed": "혼합",
              "Day": "주간 선호",
              "Evening": "저녁 선호",
              "Night": "야간 선호",
              "DayAll": "주간 선호(All)",
              "EveningAll": "저녁 선호(All)",
              "NightAll": "야간 선호(All)"}
WEEKDAYS = "월화수목금토일"

def pref_allows(pref, s):
    """근무 선호가 s 근무 배정을 허용하는지 (All = 해당 근무 100% 고정)"""
    if pref == "DayAll":
        return s == "D"
    if pref == "EveningAll":
        return s == "E"
    if pref == "NightAll":
        return s == "N"
    return True

DEFAULTS = {
    "need_D": 4, "need_E": 2, "need_N": 2,     # 병원 병동 최소 인원
    "max_consec": 5,        # 최대 연속 근무일
    "max_night_streak": 3,  # 최대 연속 야간
    "min_work": 18, "max_work": 22,   # 월 근무일 범위
    "max_night": 7,         # 월 최대 야간
    "senior": 1,            # 2명 이상 근무조에 책임/주임간호사 1명 이상
    "attempts": 20,         # 근무표 생성 시도 횟수 (가장 좋은 결과 선택)
}
# 근무별 등급별 최소 인원 (0이면 해당 등급이 없어도 됨)  키: lv_근무_등급  예) lv_D_Charge
for _s in ("D", "E", "N"):
    for _lv in LEVELS:
        DEFAULTS[f"lv_{_s}_{_lv}"] = 0

# ─────────────────────────────────────────────
#  근무 기간 계산 (시작일 ~ 다음 달 같은 날의 전날)
# ─────────────────────────────────────────────
def add_month(d):
    """다음 달 같은 날짜 (그 날이 없으면 다음 달 말일)"""
    y, m = d.year + (d.month == 12), d.month % 12 + 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))

def sub_month(d):
    """이전 달 같은 날짜 (그 날이 없으면 이전 달 말일)"""
    y, m = d.year - (d.month == 1), (d.month - 2) % 12 + 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))

def period_of(start):
    """시작일 → (종료일, 일수). 예) 10/10 → 11/9, 31일"""
    end = add_month(start) - timedelta(days=1)
    return end, (end - start).days + 1

def fmt_day(start, d):
    dt = start + timedelta(days=d)
    return f"{dt.month}월 {dt.day}일"

# ─────────────────────────────────────────────
#  휴일 (양력 고정 공휴일 자동 + 설정에서 추가한 휴일)
# ─────────────────────────────────────────────
FIXED_HOLIDAYS = {(1, 1): "신정", (3, 1): "삼일절", (5, 5): "어린이날", (6, 6): "현충일",
                  (8, 15): "광복절", (10, 3): "개천절", (10, 9): "한글날", (12, 25): "성탄절"}
EXTRA_HOLIDAYS = set()      # 설날·추석·부처님오신날·대체공휴일 등 (설정 > 추가 휴일)

def is_holiday(d):
    return (d.month, d.day) in FIXED_HOLIDAYS or d in EXTRA_HOLIDAYS

def is_rest_day(d):
    """토·일 또는 휴일이면 True"""
    return d.weekday() >= 5 or is_holiday(d)

def parse_holidays(text):
    """'2026-09-24, 2026-09-25' → (날짜 집합, 잘못된 항목 목록)"""
    found, bad = set(), []
    for tok in re.split(r"[,\s;]+", (text or "").strip()):
        if not tok:
            continue
        try:
            found.add(parse_date(tok))
        except ValueError:
            bad.append(tok)
    return found, bad

def open_folder(path):
    """탐색기(파인더)로 폴더 열기 → 성공 여부"""
    try:
        os.makedirs(path, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.run(["open", path], check=False)
        else:
            subprocess.run(["xdg-open", path], check=False)
        return True
    except Exception:
        return False

# ─────────────────────────────────────────────
#  팔레트 & 폰트 (공통 라이트 테마)
# ─────────────────────────────────────────────
C = dict(
    bg="#f4f6fb", card="#ffffff", border="#e3e6f0",
    accent="#6c7bf0", hover="#5867d8", soft="#eef0fd",
    text="#2b2f3a", muted="#8a90a6",
    danger="#e5484d", danger_bg="#fdecec",
    success="#2f9e6e", success_bg="#e6f6ee",
    warning="#d98a1c", warning_bg="#fff4e0",
)
SHIFT_STYLE = {          # 배경, 글자
    "D": ("#fff1c9", "#a86b00"),
    "E": ("#ffe0cc", "#c2410c"),
    "N": ("#e2e1ff", "#4338ca"),
    "O": ("#f1f3f9", "#9aa0b4"),
    "V": ("#d9f4e6", "#1f8a5b"),
}

FF = "Malgun Gothic"
FONT_TITLE = (FF, 20, "bold")
FONT_HEAD = (FF, 13, "bold")
FONT_BODY = (FF, 10)
FONT_BOLD = (FF, 10, "bold")
FONT_SMALL = (FF, 9)
FONT_CELL = (FF, 10, "bold")

# ─────────────────────────────────────────────
#  저장 근무표 데이터 검증
# ─────────────────────────────────────────────
def validate_schedule_data(data, expected_days=None):
    """DB에서 읽은 근무표의 구조와 근무 코드를 검증한다."""
    if not isinstance(data, dict):
        raise ValueError("근무표 데이터 형식이 올바르지 않습니다.")
    nurses = data.get("nurses")
    rows = data.get("rows")
    if not isinstance(nurses, list) or not isinstance(rows, dict):
        raise ValueError("근무표에 간호사 명단 또는 근무 데이터가 없습니다.")
    names = []
    for nurse in nurses:
        if not isinstance(nurse, dict) or not str(nurse.get("name", "")).strip():
            raise ValueError("간호사 정보가 손상되었습니다.")
        name = nurse["name"]
        if name in names:
            raise ValueError(f"중복된 간호사 이름이 있습니다: {name}")
        names.append(name)
        if nurse.get("level") not in LEVELS or nurse.get("pref") not in PREFS:
            raise ValueError(f"{name} 간호사의 등급 또는 근무 선호가 올바르지 않습니다.")
    if set(rows) != set(names):
        raise ValueError("간호사 명단과 근무표의 대상자가 일치하지 않습니다.")
    lengths = set()
    for name, row in rows.items():
        if not isinstance(row, list) or any(code not in (*WORK, *OFF) for code in row):
            raise ValueError(f"{name} 간호사의 근무 코드가 올바르지 않습니다.")
        lengths.add(len(row))
    if len(lengths) > 1:
        raise ValueError("간호사별 근무표의 날짜 수가 서로 다릅니다.")
    days = next(iter(lengths), 0)
    if expected_days is not None and days != expected_days:
        raise ValueError(f"저장된 근무표 일수({days})가 DB 정보({expected_days})와 다릅니다.")
    history = data.get("history", {})
    if not isinstance(history, dict):
        raise ValueError("직전 기간 근무 이력 형식이 올바르지 않습니다.")
    return days

def schedule_payload(view):
    """화면의 근무표 → DB 저장용 데이터 (잠금 칸 포함)"""
    return {"nurses": view["nurses"], "rows": view["rows"], "history": view.get("history", {}),
            "locks": sorted([nm, d] for nm, d in view.get("locks", set()))}

def parse_locks(data, days):
    """저장 데이터의 잠금 목록을 안전하게 {(이름, 일 인덱스)} 로 복원"""
    raw = data.get("locks", [])
    locks = set()
    if isinstance(raw, list):
        for item in raw:
            if (isinstance(item, (list, tuple)) and len(item) == 2 and item[0] in data["rows"]
                    and isinstance(item[1], int) and 0 <= item[1] < days):
                locks.add((item[0], item[1]))
    return locks


# ─────────────────────────────────────────────
#  DB
# ─────────────────────────────────────────────
class DB:
    def __init__(self, path=DB_FILE):
        os.makedirs(os.path.dirname(path), exist_ok=True)   # 실행 도중 폴더가 지워졌어도 다시 생성
        self.path = path
        self.conn = sqlite3.connect(path, timeout=10)
        self.conn.execute("PRAGMA busy_timeout=10000")
        try:
            self.create()
        except sqlite3.Error:                               # 파일이 손상된 경우: 연결을 닫고 호출한 쪽에서 처리
            self.conn.close()
            raise

    def create(self):
        c = self.conn.cursor()
        c.execute("""CREATE TABLE IF NOT EXISTS nurses(
            name TEXT PRIMARY KEY, level TEXT, ward TEXT, pref TEXT)""")
        c.execute("""CREATE TABLE IF NOT EXISTS leaves(
            name TEXT, date TEXT, PRIMARY KEY(name, date))""")
        c.execute("""CREATE TABLE IF NOT EXISTS schedule_periods(
            start TEXT PRIMARY KEY, days INTEGER, data TEXT, saved_at TEXT)""")
        c.execute("CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT)")
        self.conn.commit()
        self._migrate_old_schedules()

    def check(self):
        """DB 상태 점검 → (종류, 사유). 정상이면 ("", "")
        종류: "file"(파일/구조 손상) / "data"(간호사 명단에 잘못된 값)"""
        try:
            r = self.conn.execute("PRAGMA integrity_check").fetchone()
            if not r or r[0] != "ok":
                return "file", "DB 무결성 검사에 실패했습니다"
            nurses = self.load()
        except sqlite3.Error as e:
            return "file", f"DB를 읽을 수 없습니다 ({e})"
        for n in nurses:
            if (not str(n["name"] or "").strip() or n["level"] not in LEVELS
                    or n["pref"] not in PREFS):
                return "data", "DB의 간호사 명단에 잘못된 값이 있습니다"
        return "", ""

    # 백업
    def backup(self, keep=14):
        """DB를 database/backup 폴더에 복사 저장하고 오래된 백업은 정리한다 → 백업 파일 경로"""
        os.makedirs(BACKUP_DIR, exist_ok=True)
        path = os.path.join(BACKUP_DIR, f"nurse_real_{datetime.now():%Y%m%d_%H%M%S}.db")
        dst = sqlite3.connect(path)
        try:
            self.conn.backup(dst)
        finally:
            dst.close()
        files = sorted(f for f in os.listdir(BACKUP_DIR)
                       if f.startswith("nurse_real_") and f.endswith(".db"))
        for old in files[:-keep]:
            try:
                os.remove(os.path.join(BACKUP_DIR, old))
            except OSError:
                pass
        return path

    def auto_backup(self):
        """오늘 백업이 아직 없고 저장된 데이터가 있을 때만 백업 (하루 한 번). 실패해도 프로그램은 계속 실행"""
        try:
            n = self.conn.execute("SELECT (SELECT COUNT(*) FROM nurses)+"
                                  "(SELECT COUNT(*) FROM schedule_periods)").fetchone()[0]
            if not n:
                return None
            prefix = f"nurse_real_{date.today():%Y%m%d}"
            if os.path.isdir(BACKUP_DIR) and any(f.startswith(prefix) for f in os.listdir(BACKUP_DIR)):
                return None
            return self.backup()
        except (sqlite3.Error, OSError):
            return None

    # 간호사
    def load(self):
        c = self.conn.cursor()
        c.execute("SELECT name, level, ward, pref FROM nurses ORDER BY rowid")
        return [{"name": a, "level": b, "ward": w, "pref": d} for a, b, w, d in c.fetchall()]

    def save(self, n):
        self.conn.execute("INSERT OR REPLACE INTO nurses VALUES(?,?,?,?)",
                          (n["name"], n["level"], n["ward"], n["pref"]))
        self.conn.commit()

    def delete(self, name):
        self.conn.execute("DELETE FROM nurses WHERE name=?", (name,))
        self.conn.execute("DELETE FROM leaves WHERE name=?", (name,))
        self.conn.commit()

    def replace_nurses(self, nurses):
        """명단을 주어진 목록으로 통째로 교체 (목록에 없는 간호사와 그 연차는 삭제)"""
        keep = {n["name"] for n in nurses}
        with self.conn:
            for old in [n["name"] for n in self.load()]:
                if old not in keep:
                    self.conn.execute("DELETE FROM nurses WHERE name=?", (old,))
                    self.conn.execute("DELETE FROM leaves WHERE name=?", (old,))
            for n in nurses:
                self.conn.execute("INSERT OR REPLACE INTO nurses VALUES(?,?,?,?)",
                                  (n["name"], n["level"], n["ward"], n["pref"]))

    # 연차
    def load_leaves(self):
        c = self.conn.cursor()
        c.execute("SELECT name, date FROM leaves ORDER BY date, name")
        return c.fetchall()

    def add_leaves(self, items):
        with self.conn:
            self.conn.executemany("INSERT OR IGNORE INTO leaves VALUES(?,?)", items)

    def delete_leaves(self, items):
        with self.conn:
            self.conn.executemany("DELETE FROM leaves WHERE name=? AND date=?", items)

    # 근무표 (시작일 기준 기간별 저장)
    def _migrate_old_schedules(self):
        """이전 버전(연·월 기준)으로 저장된 근무표를 해당 월 1일 시작 기간으로 옮긴다."""
        try:
            old = self.conn.execute("SELECT year, month, data, saved_at FROM schedules").fetchall()
        except sqlite3.Error:
            return
        for y, m, data, saved_at in old:
            try:
                rows = json.loads(data)["rows"]
                days = len(next(iter(rows.values())))
                self.conn.execute("INSERT OR IGNORE INTO schedule_periods VALUES(?,?,?,?)",
                                  (date(y, m, 1).isoformat(), days, data, saved_at))
            except Exception:
                continue
        self.conn.commit()

    def save_schedule(self, start, days, data):
        actual_days = validate_schedule_data(data, expected_days=days)
        if actual_days <= 0:
            raise ValueError("저장할 근무표가 비어 있습니다.")
        payload = json.dumps(data, ensure_ascii=False)
        with self.conn:
            self.conn.execute("INSERT OR REPLACE INTO schedule_periods VALUES(?,?,?,?)",
                              (start.isoformat(), days, payload,
                               datetime.now().strftime("%Y-%m-%d %H:%M")))

    def load_schedule(self, start):
        r = self.conn.execute("SELECT data, days, saved_at FROM schedule_periods WHERE start=?",
                              (start.isoformat(),)).fetchone()
        if not r:
            return None, None
        try:
            data = json.loads(r[0])
            validate_schedule_data(data, expected_days=int(r[1]))
        except (ValueError, TypeError, json.JSONDecodeError) as exc:
            raise ValueError(f"저장된 근무표({start:%Y-%m-%d})가 손상되었습니다: {exc}") from exc
        return data, r[2]

    def list_schedules(self):
        """[(시작일, 일수, 저장 일시)] 최신 시작일 순"""
        c = self.conn.execute("SELECT start, days, saved_at FROM schedule_periods ORDER BY start DESC")
        out = []
        for s_, d, t in c.fetchall():
            try:
                out.append((date.fromisoformat(s_), d, t))
            except ValueError:
                continue          # 날짜가 깨진 항목은 목록에서 제외
        return out

    def delete_schedule(self, start):
        self.conn.execute("DELETE FROM schedule_periods WHERE start=?", (start.isoformat(),))
        self.conn.commit()

    def previous_schedule(self, start):
        """start 바로 전날에 끝나는 저장된 근무표 → (시작일, 일수, 데이터) 또는 None
        (그 근무표가 손상되어 있으면 건너뜀 — 새 근무표 생성이 멈추지 않도록)"""
        for s_, days, _ in self.list_schedules():
            if s_ + timedelta(days=days) == start:
                try:
                    return s_, days, self.load_schedule(s_)[0]
                except (ValueError, sqlite3.Error):
                    return None
        return None

    # 설정
    def load_settings(self):
        cfg = dict(DEFAULTS)
        c = self.conn.cursor()
        c.execute("SELECT key, value FROM settings")
        for k, v in c.fetchall():
            if k in cfg:
                try:
                    cfg[k] = int(v)
                except ValueError:
                    pass
        return cfg

    def get_text(self, key, default=""):
        r = self.conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return r[0] if r else default

    def set_text(self, key, value):
        self.conn.execute("INSERT OR REPLACE INTO settings VALUES(?,?)", (key, value))
        self.conn.commit()

    def save_settings(self, cfg):
        self.conn.executemany("INSERT OR REPLACE INTO settings VALUES(?,?)",
                              [(k, str(v)) for k, v in cfg.items()])
        self.conn.commit()

# ─────────────────────────────────────────────
#  근무 규칙 / 점검 / 생성 엔진
# ─────────────────────────────────────────────
def row_issues(row, cfg):
    """한 사람의 근무 규칙 위반 [(일 인덱스, 설명)]"""
    issues = []
    n = len(row)
    run = nrun = 0
    for i, s in enumerate(row):
        if i > 0 and (row[i - 1], s) in FORBIDDEN:
            issues.append((i, f"{row[i - 1]}→{s} 연속 근무 불가"))
        if s in WORK:
            run += 1
            if run > cfg["max_consec"]:
                issues.append((i, f"연속 {run}일 근무 (최대 {cfg['max_consec']}일)"))
        else:
            run = 0
        if s == "N":
            nrun += 1
            if nrun > cfg["max_night_streak"]:
                issues.append((i, f"야간 {nrun}일 연속 (최대 {cfg['max_night_streak']}일)"))
        else:
            if nrun >= 2:       # 야간 2일 이상 연속 후에는 2일 휴무
                for k in (i, i + 1):
                    if k < n and row[k] not in OFF and not (k == i and row[k] in ("D", "E")):
                        issues.append((k, "야간 2일 이상 연속 후 2일 휴무 필요"))
            nrun = 0
    return issues

def can_place(row, d, s, cfg, strict=True):
    """d일에 s 근무를 넣어도 d일까지의 규칙을 어기지 않는지 확인"""
    prev = row[d - 1] if d > 0 else "O"
    if (prev, s) in FORBIDDEN:
        return False
    if not strict:
        return True
    run, i = 0, d - 1
    while i >= 0 and row[i] in WORK:
        run += 1
        i -= 1
    if run + 1 > cfg["max_consec"]:
        return False
    if s == "N":
        nr, i = 0, d - 1
        while i >= 0 and row[i] == "N":
            nr += 1
            i -= 1
        if nr + 1 > cfg["max_night_streak"]:
            return False
    if d >= 2 and row[d - 2] == "N" and row[d - 1] in OFF:
        nr, i = 0, d - 2
        while i >= 0 and row[i] == "N":
            nr += 1
            i -= 1
        if nr >= 2:
            return False
    return True

def fatigue(row):
    score, cont = 0, 0
    for x in row:
        if x == "D":
            score += 1
        elif x == "E":
            score += 1.3
        elif x == "N":
            score += 2.2
        if x in WORK:
            cont += 1
            if cont >= 4:
                score += 1
        else:
            cont = 0
    return round(score, 1)

def max_streak(row):
    """가장 길게 연속된 근무일 수"""
    best = cur = 0
    for x in row:
        cur = cur + 1 if x in WORK else 0
        best = max(best, cur)
    return best

def validate(rows, nurses, cfg, start=None, history=None):
    """근무표 전체 점검 → [{kind, name, day, text}]
    kind: staff(인원 부족) / level(등급별 인원 부족) / senior(책임간호사) / rule(근무 규칙) / nurse(근무량)
    start: 기간 시작일(날짜 표기용), history: 직전 기간 마지막 근무(경계 규칙 점검용)"""
    issues = []
    if not rows:
        return issues
    history = history or {}
    days = len(next(iter(rows.values())))
    lvl = {n["name"]: n["level"] for n in nurses}
    pref = {n["name"]: n["pref"] for n in nurses}

    def lab(d):
        return fmt_day(start, d) if start else f"{d + 1}일"

    for d in range(days):
        for s in ("D", "E", "N"):
            need = cfg["need_" + s]
            who = [nm for nm, row in rows.items() if row[d] == s]
            if len(who) < need:
                issues.append({"kind": "staff", "name": "-", "day": d,
                               "text": f"{lab(d)} {SHIFT_LABEL[s]}({s}) 인원 부족 ({len(who)}/{need}명)"})
            if cfg["senior"] and need >= 2 and who and \
                    not any(lvl.get(nm) in SENIOR for nm in who):
                issues.append({"kind": "senior", "name": "-", "day": d,
                               "text": f"{lab(d)} {SHIFT_LABEL[s]}({s}) 근무조에 책임·주임간호사가 없습니다"})
            for lv in LEVELS:                       # 근무별 등급별 최소 인원 (0이면 점검 안 함)
                ln = cfg.get(f"lv_{s}_{lv}", 0)
                if ln:
                    c = sum(1 for nm in who if lvl.get(nm) == lv)
                    if c < ln:
                        issues.append({"kind": "level", "name": "-", "day": d,
                                       "text": f"{lab(d)} {SHIFT_LABEL[s]}({s}) {LEVEL_LABEL[lv]} 부족 ({c}/{ln}명)"})

    for nm, row in rows.items():
        hist = list(history.get(nm, []))
        h = len(hist)
        for d, t in row_issues(hist + row, cfg):      # 직전 기간 끝과 이어서 점검
            if d >= h:
                issues.append({"kind": "rule", "name": nm, "day": d - h, "text": f"{lab(d - h)} {t}"})
        work = sum(1 for x in row if x in WORK)
        leave = row.count("V")
        if work > cfg["max_work"]:
            issues.append({"kind": "nurse", "name": nm, "day": None,
                           "text": f"근무일 {work}일 (최대 {cfg['max_work']}일 초과)"})
        elif work + leave < cfg["min_work"]:
            issues.append({"kind": "nurse", "name": nm, "day": None,
                           "text": f"근무일 {work}일 (최소 {cfg['min_work']}일 미달)"})
        if row.count("N") > cfg["max_night"] and pref.get(nm) != "NightAll":   # 야간 선호(All)는 야간 횟수 제한 제외
            issues.append({"kind": "nurse", "name": nm, "day": None,
                           "text": f"야간 {row.count('N')}회 (최대 {cfg['max_night']}회 초과)"})

    nights = [rows[nm].count("N") for nm in rows if pref.get(nm, "Mixed") == "Mixed"]
    if len(nights) >= 2 and max(nights) - min(nights) >= 3:
        issues.append({"kind": "nurse", "name": "-", "day": None,
                       "text": f"야간 근무 편차가 큽니다 (최대 {max(nights)}회 / 최소 {min(nights)}회)"})
    return issues

class HospitalEngine:
    """규칙을 지키며 날짜별로 근무자를 채우는 생성 엔진.
    여러 번 시도해서 점검 결과가 가장 좋은 근무표를 고른다.
    start/days: 근무 기간, history: 직전 기간 마지막 근무(기간 경계 규칙 이어가기)
    fixed: {(이름, 기간 내 일 인덱스): 근무 코드} — 잠금 칸. 어떤 경우에도 바꾸지 않고 그 위에 나머지를 채운다."""

    PENALTY = {"staff": 1000, "level": 500, "rule": 300, "senior": 80, "nurse": 60}

    def __init__(self, nurses, start, days, cfg, leave_days=(), history=None, fixed=None):
        self.nurses = nurses
        self.start, self.days, self.cfg = start, days, cfg
        self.leaves = set(leave_days)          # {(이름, 기간 내 일 인덱스)}
        history = history or {}
        self.H = min(7, max((len(h) for h in history.values()), default=0))
        self.history = {}
        for n in nurses:
            h = list(history.get(n["name"], []))[-self.H:] if self.H else []
            self.history[n["name"]] = ["O"] * (self.H - len(h)) + h
        names = {n["name"] for n in nurses}
        self.fixed = {(nm, d): c for (nm, d), c in (fixed or {}).items()
                      if nm in names and 0 <= d < days and c in (*WORK, *OFF)}
        # 행 앞에 직전 기간 H일이 붙으므로 실제 칸 위치는 H + d
        self.locked = {(nm, self.H + d) for nm, d in self.fixed} | \
                      {(nm, self.H + d) for nm, d in self.leaves if nm in names and 0 <= d < days}

    def generate(self, rng=None):
        rng = rng or random.Random()
        best = None
        for _ in range(max(1, self.cfg["attempts"])):
            rows = self._attempt(rng)
            self._fill_min_work(rows, rng)
            period = {nm: r[self.H:] for nm, r in rows.items()}
            pen = self._penalty(period)
            if best is None or pen < best[0]:
                best = (pen, period)
        issues = validate(best[1], self.nurses, self.cfg, self.start, self.history)
        return best[1], {"penalty": best[0], "issues": issues}

    # 한 번의 생성 시도 (행 앞에 직전 기간 H일이 붙어 있음)
    def _attempt(self, rng):
        cfg, days, H = self.cfg, self.days, self.H
        rows = {n["name"]: self.history[n["name"]] + ["O"] * days for n in self.nurses}
        for (nm, d), code in self.fixed.items():       # 잠금 칸을 먼저 깔고
            rows[nm][H + d] = code
        for nm, d in self.leaves:                      # 연차는 잠금보다 우선
            if nm in rows and 0 <= d < days:
                rows[nm][H + d] = "V"
        cnt = {n["name"]: {"D": 0, "E": 0, "N": 0} for n in self.nurses}
        for nm, row in rows.items():                   # 이미 깔린 근무도 횟수에 포함해 균형을 맞춤
            for x in row[H:]:
                if x in WORK:
                    cnt[nm][x] += 1
        by_name = {n["name"]: n for n in self.nurses}

        def work(nm):
            c = cnt[nm]
            return c["D"] + c["E"] + c["N"]

        def score(n, d, s):
            nm, row, pref = n["name"], rows[n["name"]], n["pref"]
            sc = work(nm) * (0.5 if s == "N" else 1.0)
            run, i = 0, d - 1
            while i >= 0 and row[i] in WORK:
                run += 1
                i -= 1
            sc += run * 0.7
            if s == "N":
                if pref == "NightAll":
                    sc -= 10                      # 야간 전담은 야간에 우선 배정
                else:
                    sc += cnt[nm]["N"] * 5.0
                    if pref == "Night":
                        sc -= 4
                    elif pref == "Evening":
                        sc += 2
            elif s == "E":
                if pref == "EveningAll":
                    sc -= 10                      # 저녁 전담은 저녁에 우선 배정
                elif pref == "Evening":
                    sc -= 4
                else:
                    sc += cnt[nm]["E"] * 1.2
                    if pref == "Night":
                        sc += 1
            else:                                 # D
                if pref == "DayAll":
                    sc -= 3
                elif pref == "Day":
                    sc -= 1
                elif pref == "Evening":
                    sc += 1
            if d > 0 and row[d - 1] == s:
                sc -= 1.2            # 같은 근무 이어가기 선호
            return sc + rng.random() * 0.8

        def eligible(n, d, s, stage):
            nm, row = n["name"], rows[n["name"]]
            if row[d] != "O" or (nm, d) in self.locked:
                return False
            if not pref_allows(n["pref"], s):                  # All 선호는 모든 단계에서 해당 근무만
                return False
            nxt = row[d + 1] if d + 1 < len(row) else "O"      # 다음 날이 이미 고정이면 금지 전환 확인
            if (s, nxt) in FORBIDDEN:
                return False
            if stage == 0:
                if n["pref"] == "Day" and s != "D":
                    return False
                if work(nm) >= cfg["max_work"]:
                    return False
                if s == "N" and cnt[nm]["N"] >= cfg["max_night"] and n["pref"] != "NightAll":
                    return False
            return can_place(row, d, s, cfg, strict=(stage < 2))

        for d in range(H, H + days):
            for s in ("N", "E", "D"):            # 채우기 어려운 근무부터
                need = cfg["need_" + s]
                present = [nm for nm in rows if rows[nm][d] == s]      # 잠금으로 이미 정해진 사람
                have = {lv: sum(1 for nm in present if by_name[nm]["level"] == lv) for lv in LEVELS}
                # 등급 지정 자리(희소한 등급부터) + 등급 상관없는 자리
                lv_slots = [lv for lv in reversed(LEVELS)
                            for _ in range(max(0, cfg.get(f"lv_{s}_{lv}", 0) - have[lv]))]
                slots = lv_slots + [None] * max(0, need - len(present) - len(lv_slots))
                today = list(present)
                for want in slots:
                    chosen = None
                    for stage in (0, 1, 2):      # 단계별로 조건 완화
                        cands = [n for n in self.nurses
                                 if (want is None or n["level"] == want)
                                 and eligible(n, d, s, stage)]
                        if not cands:
                            continue
                        if (want is None and stage == 0 and cfg["senior"] and need >= 2 and
                                not any(by_name[x]["level"] in SENIOR for x in today)):
                            sen = [n for n in cands if n["level"] in SENIOR]
                            if sen:
                                cands = sen
                        chosen = min(cands, key=lambda n: score(n, d, s))
                        break
                    if chosen is None:
                        continue                 # 인력 부족 → 점검에서 표시
                    nm = chosen["name"]
                    rows[nm][d] = s
                    cnt[nm][s] += 1
                    today.append(nm)
        return rows

    # 최소 근무일에 못 미치는 사람에게 인원이 적은 날 위주로 근무 추가
    def _fill_min_work(self, rows, rng):
        cfg, days, H = self.cfg, self.days, self.H
        for n in self.nurses:
            row = rows[n["name"]]
            work = sum(1 for x in row[H:] if x in WORK)
            if work >= cfg["min_work"]:
                continue
            options = {"Day": ["D"], "DayAll": ["D"],
                       "Evening": ["E", "D"], "EveningAll": ["E"],
                       "NightAll": ["N"], "Night": ["N", "D", "E"]}.get(n["pref"], ["D", "E"])
            total = [sum(1 for r in rows.values() if r[d] in WORK) for d in range(H + days)]
            for d in sorted(range(H, H + days), key=lambda x: (total[x], rng.random())):
                if work >= min(cfg["min_work"], cfg["max_work"]):
                    break
                if row[d] != "O" or (n["name"], d) in self.locked:
                    continue
                for s in options:
                    if s == "N" and row[H:].count("N") >= cfg["max_night"] and n["pref"] != "NightAll":
                        continue
                    before = len(row_issues(row, cfg))
                    row[d] = s
                    if len(row_issues(row, cfg)) <= before:
                        work += 1
                        break
                    row[d] = "O"

    def _penalty(self, period):
        issues = validate(period, self.nurses, self.cfg, history=self.history)
        pen = sum(self.PENALTY[i["kind"]] for i in issues)
        pref = {n["name"]: n["pref"] for n in self.nurses}
        nights = [period[nm].count("N") for nm in period if pref.get(nm, "Mixed") == "Mixed"]
        if nights:
            pen += 40 * (max(nights) - min(nights))
        fat = [fatigue(r) for r in period.values()]
        if fat:
            mean = sum(fat) / len(fat)
            pen += 5 * math.sqrt(sum((f - mean) ** 2 for f in fat) / len(fat))
        return pen

# ─────────────────────────────────────────────
#  재사용 위젯
# ─────────────────────────────────────────────
def make_card(parent, **kw):
    return tk.Frame(parent, bg=C["card"], highlightthickness=1,
                    highlightbackground=C["border"], bd=0, **kw)

def make_btn(parent, text, cmd, kind="primary", width=None):
    styles = {
        "primary": (C["accent"], "#ffffff", C["hover"], "#ffffff"),
        "success": (C["success"], "#ffffff", "#25805a", "#ffffff"),
        "ghost": (C["card"], C["text"], C["soft"], C["accent"]),
        "danger": (C["card"], C["danger"], C["danger_bg"], C["danger"]),
    }
    bg, fg, hbg, hfg = styles[kind]
    kw = dict(text=text, command=cmd, bg=bg, fg=fg, font=FONT_BOLD,
              activebackground=hbg, activeforeground=hfg, relief="flat",
              bd=0, cursor="hand2", padx=14, pady=7)
    if kind in ("ghost", "danger"):
        kw.update(highlightthickness=1, highlightbackground=C["border"])
    if width:
        kw["width"] = width
    b = tk.Button(parent, **kw)
    b.bind("<Enter>", lambda e: b.config(bg=hbg, fg=hfg))
    b.bind("<Leave>", lambda e: b.config(bg=bg, fg=fg))
    return b

def make_entry(parent, textvariable=None, width=30):
    return tk.Entry(parent, textvariable=textvariable, width=width,
                    bg="#ffffff", fg=C["text"], insertbackground=C["accent"],
                    relief="flat", bd=0, font=FONT_BODY, highlightthickness=1,
                    highlightbackground=C["border"], highlightcolor=C["accent"])

def make_label(parent, text, kind="body", bg=None):
    fonts = {"body": (FONT_BODY, C["text"]), "muted": (FONT_SMALL, C["muted"]),
             "field": (FONT_SMALL, C["muted"]), "head": (FONT_HEAD, C["text"])}
    f, fg = fonts[kind]
    return tk.Label(parent, text=text, font=f, fg=fg, bg=bg or C["card"])

def page_header(parent, title, subtitle=""):
    hdr = tk.Frame(parent, bg=C["bg"])
    hdr.pack(fill="x", padx=28, pady=(24, 12))
    left = tk.Frame(hdr, bg=C["bg"])
    left.pack(side="left")
    tk.Label(left, text=title, fg=C["text"], bg=C["bg"], font=FONT_TITLE).pack(anchor="w")
    if subtitle:
        tk.Label(left, text=subtitle, fg=C["muted"], bg=C["bg"], font=FONT_SMALL).pack(anchor="w")
    right = tk.Frame(hdr, bg=C["bg"])
    right.pack(side="right")
    return right

_style_ready = False
def init_styles():
    global _style_ready
    if _style_ready:
        return
    s = ttk.Style()
    s.theme_use("clam")
    s.configure("App.Treeview", background="#ffffff", foreground=C["text"],
                fieldbackground="#ffffff", font=FONT_BODY, rowheight=32, borderwidth=0)
    s.configure("App.Treeview.Heading", background=C["soft"], foreground=C["text"],
                font=FONT_BOLD, borderwidth=0, relief="flat", padding=(8, 8))
    s.map("App.Treeview", background=[("selected", C["accent"])],
          foreground=[("selected", "#ffffff")])
    s.map("App.Treeview.Heading", background=[("active", C["soft"])])
    s.configure("TCombobox", fieldbackground="#ffffff", background="#ffffff",
                foreground=C["text"], bordercolor=C["border"], arrowcolor=C["accent"],
                padding=4)
    s.map("TCombobox", fieldbackground=[("readonly", "#ffffff")],
          background=[("readonly", "#ffffff")], foreground=[("readonly", C["text"])])
    s.configure("TSpinbox", fieldbackground="#ffffff", background="#ffffff",
                foreground=C["text"], bordercolor=C["border"], arrowcolor=C["accent"],
                padding=4)
    s.configure("Vertical.TScrollbar", background=C["border"], troughcolor=C["bg"],
                bordercolor=C["bg"], arrowcolor=C["muted"])
    s.configure("Horizontal.TScrollbar", background=C["border"], troughcolor=C["bg"],
                bordercolor=C["bg"], arrowcolor=C["muted"])
    s.configure("App.TCheckbutton", background=C["card"], foreground=C["text"], font=FONT_BODY)
    _style_ready = True

def make_table(parent, columns, widths, anchors=None, selectmode="browse", height=None):
    init_styles()
    frame = make_card(parent)
    kw = {"height": height} if height else {}
    tree = ttk.Treeview(frame, columns=columns, show="headings", style="App.Treeview",
                        selectmode=selectmode, **kw)
    vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right", fill="y", padx=(0, 1), pady=1)
    tree.pack(side="left", fill="both", expand=True, padx=1, pady=1)
    for i, (col, w) in enumerate(zip(columns, widths)):
        tree.heading(col, text=col)
        tree.column(col, width=w, anchor=anchors[i] if anchors else "w", minwidth=40)
    tree.tag_configure("odd", background="#f8f9fd")
    return frame, tree

def clear_tree(tree):
    for r in tree.get_children():
        tree.delete(r)

def parse_date(text):
    t = str(text).strip().replace(".", "-").replace("/", "-")
    return datetime.strptime(t, "%Y-%m-%d").date()

def safe_grab(win):
    """창이 화면에 나타난 뒤 모달로 만든다 (아직 보이지 않을 때 생기는 grab 오류 방지)"""
    try:
        win.wait_visibility()
        win.grab_set()
    except tk.TclError:
        pass

# ─────────────────────────────────────────────
#  간호사 명단 엑셀 (nurse_data.xlsx) 저장 / 불러오기
# ─────────────────────────────────────────────
NURSE_HEADERS = ["이름", "등급", "근무 선호"]

def _ensure_openpyxl():
    try:
        __import__("openpyxl")
        return True
    except ImportError:
        try:
            subprocess.run([sys.executable, "-m", "pip", "install", "openpyxl"],
                           check=True, capture_output=True, text=True)
            __import__("openpyxl")
            return True
        except Exception:
            return False

def export_nurses_xlsx(nurses, path=NURSE_XLSX):
    """간호사 명단을 엑셀로 저장 → (True, "") 또는 (False, 오류 메시지)"""
    if not _ensure_openpyxl():
        return False, "openpyxl 모듈이 필요합니다. (pip install openpyxl)"
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook()
    ws = wb.active
    ws.title = "간호사 명단"
    ws.append(NURSE_HEADERS)
    for c in ws[1]:
        c.font = Font(name=FF, bold=True)
        c.fill = PatternFill("solid", start_color="EEF0FD", end_color="EEF0FD")
        c.alignment = Alignment(horizontal="center")
    for n in nurses:
        ws.append([n["name"], LEVEL_LABEL.get(n["level"], n["level"]),
                   PREF_LABEL.get(n["pref"], n["pref"])])
    for col, w in zip("ABC", (18, 24, 18)):
        ws.column_dimensions[col].width = w
    tmp = path + ".tmp"
    try:
        wb.save(tmp)
        os.replace(tmp, path)          # 저장이 끝난 뒤 교체 → 저장 중 오류가 나도 기존 파일 보존
    except OSError as e:
        try:
            os.remove(tmp)
        except OSError:
            pass
        return False, str(e)
    return True, ""

def _norm_level(v):
    t = str(v or "").strip()
    for k, lab in LEVEL_LABEL.items():
        if t == lab or t.lower() == k.lower() or t == LEVEL_SHORT[k]:
            return k
    if "책임" in t:
        return "Charge"
    if "주임" in t:
        return "CN"
    return "RN"

def _norm_pref(v):
    """엑셀의 '근무 선호' 칸 → 내부 값 (예: '야간 선호(All)' → NightAll)"""
    t = str(v or "").strip()
    for k, lab in PREF_LABEL.items():
        if t == lab or t.lower() == k.lower():
            return k
    low = t.lower()
    is_all = "all" in low or "100" in low or "전담" in t
    if "야간" in t:
        return "NightAll" if is_all else "Night"
    if "저녁" in t or "저녘" in t:
        return "EveningAll" if is_all else "Evening"
    if "주간" in t:
        return "DayAll" if is_all else "Day"
    return "Mixed"

def import_nurses_xlsx(path=NURSE_XLSX):
    """엑셀에서 간호사 명단 읽기 → (명단 리스트, 오류 메시지 또는 "")"""
    if not _ensure_openpyxl():
        return [], "openpyxl 모듈이 필요합니다. (pip install openpyxl)"
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        rows = list(wb.active.iter_rows(values_only=True))
        wb.close()
    except Exception as e:
        return [], f"엑셀 파일을 읽을 수 없습니다.\n{e}"
    if not rows:
        return [], ""
    head = [str(x or "").strip() for x in rows[0]]
    idx = {"name": 0, "level": 1, "pref": 2}
    if "이름" in head:                       # 머리글이 있으면 열 이름으로 찾기
        idx["name"] = head.index("이름")
        idx["level"] = head.index("등급") if "등급" in head else -1
        idx["pref"] = head.index("근무 선호") if "근무 선호" in head else -1
        rows = rows[1:]

    def cell(r, key):
        i = idx[key]
        return r[i] if 0 <= i < len(r) else None

    nurses, seen = [], set()
    for r in rows:
        name = str(cell(r, "name") or "").strip()[:20].replace("|", "")
        if not name or name in seen:
            continue
        seen.add(name)
        nurses.append({"name": name, "level": _norm_level(cell(r, "level")),
                       "ward": "Ward", "pref": _norm_pref(cell(r, "pref"))})
    return nurses, ""

# ─────────────────────────────────────────────
#  라이선스 시스템
#   · 3일 무료 체험 / 1개월 / 1년 / 평생 라이선스, 컴퓨터(머신 ID)별 인증
#   · 키는 판매자의 비밀 키로 '서명'되어 있고, 프로그램에는 검증용 공개 키만 들어 있어
#     소스를 열어 봐도 키를 만들어 낼 수 없습니다. (키 발급: nurse_keygen.py)
# ─────────────────────────────────────────────
LICENSE_PUBLIC_KEY = "5/Nf56w4LBLvm+zrCrArVPxsE8wsAiIAY7cX45pBdEA="       # nurse_keygen.py --new-keypair 로 만든 공개 키를 붙여 넣는 곳
LICENSE_CONTACT = "010-7211-6824"    # 구매 문의 연락처
PRODUCT_TAG = b"NURSE1"
KEY_EPOCH = date(2024, 1, 1)
TRIAL_DAYS = 3
LICENSE_TYPES = {1: ("MONTH", "1개월 라이선스", 30),
                 2: ("YEAR", "1년 라이선스", 365),
                 3: ("LIFETIME", "평생 라이선스", None)}

def _ensure_cryptography():
    try:
        __import__("cryptography")
        return True
    except ImportError:
        try:
            print("📦 cryptography 설치 중...")
            subprocess.run([sys.executable, "-m", "pip", "install", "cryptography"],
                           check=True, capture_output=True, text=True)
            __import__("cryptography")
            return True
        except Exception:
            return False

CRYPTO_OK = _ensure_cryptography()
if CRYPTO_OK:
    from cryptography.fernet import Fernet
    from cryptography.exceptions import InvalidSignature
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey

class LicenseSystem:
    """라이선스/체험 상태 관리.
    상태 기록은 세 곳(프로그램 폴더 파일, 사용자 폴더 파일, DB)에 나눠 저장하고 읽을 때 합칩니다.
    한 곳을 지워도 체험 시작일·라이선스 키가 복구되고, 시스템 날짜를 과거로 돌리면 감지합니다."""

    def __init__(self, db=None, base_dir=None, now_func=None):
        self.db = db
        self.base_dir = base_dir or BASE_DIR
        self.now = now_func or datetime.now
        self.files = [os.path.join(self.base_dir, "app_license.dat"),
                      os.path.join(os.path.expanduser("~"), ".nurseshift", "state.dat")]
        self._fernet = None
        if CRYPTO_OK:
            self._fernet = Fernet(base64.urlsafe_b64encode(hashlib.sha256(b"NurseShiftLicenseStore2026").digest()))

    # ── 컴퓨터 ID ──
    def machine_id(self):
        try:
            combined = f"{hex(uuid.getnode())}_{platform.node()}_{platform.system()}"
            return hashlib.md5(combined.encode()).hexdigest()[:12].upper()
        except Exception:
            return hashlib.md5(str(uuid.getnode()).encode()).hexdigest()[:12].upper()

    # ── 저장 ──
    def _decode(self, raw):
        try:
            data = json.loads(self._fernet.decrypt(raw).decode())
            return data if data.get("machine_id") == self.machine_id() else None   # 다른 PC에서 복사한 기록은 무시
        except Exception:
            return None

    def _load(self):
        found = []
        for path in self.files:
            try:
                with open(path, "rb") as f:
                    found.append(self._decode(f.read()))
            except OSError:
                pass
        if self.db:
            txt = self.db.get_text("license_state", "")
            if txt:
                found.append(self._decode(txt.encode()))
        merged = {"machine_id": self.machine_id(), "trial_start": None, "keys": [], "last_seen": None}
        for st in filter(None, found):
            ts = st.get("trial_start")
            if ts and (merged["trial_start"] is None or ts < merged["trial_start"]):
                merged["trial_start"] = ts                      # 체험 시작은 가장 이른 날짜
            for k in st.get("keys", []):
                if k not in merged["keys"]:
                    merged["keys"].append(k)
            ls = st.get("last_seen")
            if ls and (merged["last_seen"] is None or ls > merged["last_seen"]):
                merged["last_seen"] = ls                        # 마지막 사용 시각은 가장 늦은 값
        return merged

    def _save(self, state):
        raw = self._fernet.encrypt(json.dumps(state).encode())
        for path in self.files:
            try:
                os.makedirs(os.path.dirname(path), exist_ok=True)
                with open(path, "wb") as f:
                    f.write(raw)
            except OSError:
                pass
        if self.db:
            self.db.set_text("license_state", raw.decode())

    # ── 키 검증 ──
    @staticmethod
    def normalize_key(text):
        return "".join(ch for ch in text.upper() if ch.isalnum()).replace("0", "O")

    def verify_key(self, text):
        """(True, 정보) 또는 (False, 오류 메시지)"""
        if not CRYPTO_OK:
            return False, "cryptography 모듈이 필요합니다. (pip install cryptography)"
        key = self.normalize_key(text)
        if len(key) < 20:
            return False, "라이선스 키를 정확히 입력해 주세요."
        try:
            blob = base64.b32decode(key + "=" * (-len(key) % 8))
        except Exception:
            return False, "라이선스 키 형식이 올바르지 않습니다."
        if len(blob) != 73:
            return False, "라이선스 키 형식이 올바르지 않습니다."
        payload, sig = blob[:9], blob[9:]
        try:
            Ed25519PublicKey.from_public_bytes(base64.b64decode(LICENSE_PUBLIC_KEY)).verify(
                sig, PRODUCT_TAG + payload)
        except (InvalidSignature, ValueError):
            return False, "잘못된 라이선스 키입니다."
        mid, code, days = struct.unpack(">6sBH", payload)
        if mid != bytes.fromhex(self.machine_id()):
            return False, "이 라이선스는 다른 컴퓨터용입니다."
        if code not in LICENSE_TYPES:
            return False, "알 수 없는 라이선스 종류입니다."
        typ, name, n = LICENSE_TYPES[code]
        start = KEY_EPOCH + timedelta(days=days)
        return True, {"type": typ, "name": name, "start": start, "key": key,
                      "end": None if n is None else start + timedelta(days=n)}

    def activate(self, text):
        ok, info = self.verify_key(text)
        if not ok:
            return False, info
        st = self._load()
        if info["key"] not in st["keys"]:
            st["keys"].append(info["key"])
        self._save(st)
        return True, info

    # ── 체험 ──
    def start_trial(self):
        if not CRYPTO_OK:
            return False
        st = self._load()
        if st["trial_start"]:
            return False                                        # 체험은 한 번만
        st["trial_start"] = self.now().isoformat(timespec="seconds")
        self._save(st)
        return True

    # ── 현재 상태 ──
    def status(self):
        """state: licensed / trial / expired / trial_expired / none / clock_error"""
        if not CRYPTO_OK:
            return {"state": "none"}
        now = self.now()
        today = now.date()
        st = self._load()
        last = datetime.fromisoformat(st["last_seen"]) if st["last_seen"] else None
        if last and now < last - timedelta(days=1):
            return {"state": "clock_error"}
        if last is None or now - last > timedelta(minutes=30):
            st["last_seen"] = now.isoformat(timespec="seconds")
            self._save(st)

        infos = []
        for k in st["keys"]:
            ok, info = self.verify_key(k)
            if ok:
                infos.append(info)

        def end_of(i):
            return date.max if i["end"] is None else i["end"]

        active = [i for i in infos if i["start"] <= today < end_of(i)]
        if active:
            best = max(active, key=end_of)
            end = end_of(best)
            while end != date.max:                              # 이어서 시작하는 갱신 키가 있으면 만료일 연장
                nxt = [i for i in infos if i["start"] <= end < end_of(i)]
                if not nxt:
                    break
                end = max(end_of(i) for i in nxt)
            if end == date.max:
                return {"state": "licensed", "name": "평생 라이선스" if best["end"] is None else best["name"],
                        "lifetime": True, "days_left": None, "end": None}
            return {"state": "licensed", "name": best["name"], "lifetime": False,
                    "days_left": (end - today).days, "end": end}
        past = [i for i in infos if i["end"] is not None and i["end"] <= today]
        if past:
            last_i = max(past, key=end_of)
            return {"state": "expired", "name": last_i["name"], "end": last_i["end"]}
        if st["trial_start"]:
            end = datetime.fromisoformat(st["trial_start"]) + timedelta(days=TRIAL_DAYS)
            if now >= end:
                return {"state": "trial_expired", "end": end}
            return {"state": "trial", "days_left": max(1, math.ceil((end - now).total_seconds() / 86400)),
                    "end": end}
        return {"state": "none"}

def describe_license(st):
    """상태 → (제목, 상세, 색, 사이드바 한 줄)"""
    s = st["state"]
    if s == "licensed":
        if st.get("lifetime"):
            return "✅ 평생 라이선스", "사용 기간: 제한 없음", C["success"], "🔐 평생 라이선스"
        last_day = st["end"] - timedelta(days=1)
        return (f"✅ {st['name']}", f"만료일: {last_day:%Y-%m-%d}  (남은 기간 {st['days_left']}일)",
                C["success"], f"🔐 {st['name']} · {st['days_left']}일 남음")
    if s == "trial":
        return ("📅 3일 무료 체험 중", f"체험 종료: {st['end']:%Y-%m-%d %H:%M}  (남은 기간 {st['days_left']}일)",
                C["warning"], f"📅 체험 {st['days_left']}일 남음")
    if s == "expired":
        return ("❌ 라이선스 만료", f"{st['name']}이(가) {st['end'] - timedelta(days=1):%Y-%m-%d}에 만료되었습니다.",
                C["danger"], "⚠ 라이선스 만료")
    if s == "trial_expired":
        return "❌ 무료 체험 종료", "정식 라이선스가 필요합니다.", C["danger"], "⚠ 체험 종료"
    if s == "clock_error":
        return "⚠ 시스템 날짜 확인 필요", "컴퓨터 날짜가 이전 사용 기록보다 과거입니다.", C["danger"], "⚠ 날짜 확인 필요"
    return "🔐 라이선스 없음", "라이선스 키를 입력하거나 무료 체험을 시작하세요.", C["muted"], "🔐 라이선스 없음"


def _center_on_screen(win):
    win.update_idletasks()
    x = (win.winfo_screenwidth() - win.winfo_reqwidth()) // 2
    y = (win.winfo_screenheight() - win.winfo_reqheight()) // 2
    win.geometry(f"+{max(x, 0)}+{max(y - 40, 0)}")

class LicenseDialog(tk.Toplevel):
    """라이선스 키 입력 대화상자 (force=True: 만료 후 필수 입력, 취소 불가)"""

    def __init__(self, parent, ls, force=False):
        super().__init__(parent)
        self.ls, self.force, self.result = ls, force, None
        self.title("🔐 라이선스 인증")
        self.configure(bg=C["bg"])
        self.resizable(False, False)
        if parent.winfo_viewable():
            self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", self._exit if force else self._cancel)

        card = make_card(self)
        card.pack(padx=18, pady=18)
        f = tk.Frame(card, bg=C["card"])
        f.pack(padx=28, pady=22)
        tk.Label(f, text="🔐 라이선스 입력 필수" if force else "🔐 라이선스 인증", font=(FF, 16, "bold"),
                 fg=C["danger"] if force else C["text"], bg=C["card"]).pack(anchor="w")
        if force:
            tk.Label(f, text="⚠ 사용 기간이 끝났습니다. 정식 라이선스를 입력해야 계속 사용할 수 있습니다.",
                     font=FONT_SMALL, fg=C["danger"], bg=C["danger_bg"], padx=10, pady=8,
                     justify="left").pack(fill="x", pady=(10, 0))

        make_label(f, "이 컴퓨터의 ID (구매 시 판매자에게 알려 주세요)", "field").pack(anchor="w", pady=(14, 2))
        row = tk.Frame(f, bg=C["card"])
        row.pack(fill="x")
        mid = ls.machine_id()
        e = make_entry(row, width=30)
        e.insert(0, mid)
        e.config(state="readonly", readonlybackground="#ffffff", font=("Consolas", 12))
        e.pack(side="left", ipady=5)
        make_btn(row, "복사", lambda: self._copy(mid), "ghost").pack(side="left", padx=(8, 0))

        make_label(f, "라이선스 키", "field").pack(anchor="w", pady=(14, 2))
        self.key_var = tk.StringVar()
        self.key_entry = make_entry(f, self.key_var, 62)
        self.key_entry.pack(fill="x", ipady=7)
        self.key_entry.bind("<Return>", lambda e: self.submit())
        make_label(f, "전달받은 키를 그대로 붙여넣으세요 (Ctrl+V). 하이픈·공백·대소문자는 상관없습니다.",
                   "muted").pack(anchor="w", pady=(4, 0))

        tk.Label(f, text="📦 종류: 1개월(30일) · 1년(365일) · 평생\n"
                         f"💡 구매·갱신 문의:  📞 {LICENSE_CONTACT}", font=FONT_SMALL, fg=C["muted"],
                 bg=C["card"], justify="left").pack(anchor="w", pady=(14, 14))

        bf = tk.Frame(f, bg=C["card"])
        bf.pack(fill="x")
        make_btn(bf, "인증", self.submit).pack(side="left")
        if force:
            make_btn(bf, "프로그램 종료", self._exit, "danger").pack(side="right")
        else:
            make_btn(bf, "닫기", self._cancel, "ghost").pack(side="right")

        _center_on_screen(self)
        self.lift()
        safe_grab(self)
        self.key_entry.focus_set()

    def _copy(self, text):
        self.clipboard_clear()
        self.clipboard_append(text)
        messagebox.showinfo("복사 완료", "컴퓨터 ID가 복사되었습니다.", parent=self)

    def submit(self):
        ok, info = self.ls.activate(self.key_var.get())
        if not ok:
            messagebox.showerror("인증 실패", info, parent=self)
            return False
        self.result = ("ok", info)
        period = ("사용 기간: 제한 없음" if info["end"] is None else
                  f"사용 기간: {info['start']:%Y-%m-%d} ~ {info['end'] - timedelta(days=1):%Y-%m-%d}")
        messagebox.showinfo("인증 성공", f"✅ {info['name']}이(가) 적용되었습니다.\n{period}", parent=self)
        self.destroy()
        return True

    def _cancel(self):
        self.result = ("cancel", None)
        self.destroy()

    def _exit(self):
        self.result = ("exit", None)
        self.destroy()

class WelcomeDialog(tk.Toplevel):
    """처음 실행할 때: 무료 체험 / 라이선스 키 입력 / 종료 선택"""

    def __init__(self, parent):
        super().__init__(parent)
        self.choice = None
        self.title("시작 옵션 선택")
        self.configure(bg=C["bg"])
        self.resizable(False, False)
        if parent.winfo_viewable():
            self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", lambda: self.choose("exit"))
        card = make_card(self)
        card.pack(padx=18, pady=18)
        f = tk.Frame(card, bg=C["card"])
        f.pack(padx=34, pady=26)
        tk.Label(f, text="🏥 간호사 근무표 시스템", font=(FF, 16, "bold"), fg=C["text"], bg=C["card"]).pack()
        tk.Label(f, text="처음 오셨네요! 시작 방법을 선택해 주세요.", font=FONT_BODY, fg=C["muted"],
                 bg=C["card"]).pack(pady=(4, 18))
        make_btn(f, f"🎁  {TRIAL_DAYS}일 무료 체험 시작", lambda: self.choose("trial"), width=30).pack(fill="x", pady=4)
        make_btn(f, "🔐  라이선스 키 입력 (구매하신 경우)", lambda: self.choose("license"), "ghost", width=30).pack(fill="x", pady=4)
        make_btn(f, "종료", lambda: self.choose("exit"), "ghost").pack(fill="x", pady=(14, 0))
        tk.Label(f, text=f"체험 기간에도 모든 기능을 사용할 수 있습니다.\n구매 문의: 📞 {LICENSE_CONTACT}",
                 font=FONT_SMALL, fg=C["muted"], bg=C["card"]).pack(pady=(16, 0))
        _center_on_screen(self)
        self.lift()
        safe_grab(self)

    def choose(self, choice):
        self.choice = choice
        self.destroy()

def check_license_and_continue(parent, ls):
    """시작할 때(그리고 주기적으로) 라이선스를 확인한다. 계속 사용할 수 있으면 True"""
    if not CRYPTO_OK:
        messagebox.showerror("모듈 필요", "라이선스 확인에 cryptography 모듈이 필요합니다.\n\npip install cryptography")
        return False
    st = ls.status()
    state = st["state"]

    def force_dialog():
        dlg = LicenseDialog(parent, ls, force=True)
        parent.wait_window(dlg)
        return bool(dlg.result and dlg.result[0] == "ok")

    if state == "clock_error":
        messagebox.showerror("시스템 날짜 오류", "컴퓨터의 날짜가 이전 사용 기록보다 과거로 되어 있습니다.\n"
                             "날짜를 바로잡은 뒤 다시 실행해 주세요.")
        return False
    if state == "licensed":
        if not st["lifetime"] and st["days_left"] <= 3:
            messagebox.showwarning("라이선스 만료 임박",
                                   f"⚠ 라이선스 만료까지 {st['days_left']}일 남았습니다.\n\n"
                                   f"연장을 원하시면 📞 {LICENSE_CONTACT} 로 연락해 주세요.")
        return True
    if state == "expired":
        messagebox.showerror("라이선스 만료", f"❌ {st['name']}이(가) 만료되었습니다.\n\n"
                             f"계속 사용하려면 새 라이선스가 필요합니다.\n구매 문의: 📞 {LICENSE_CONTACT}")
        return force_dialog()
    if state == "trial_expired":
        messagebox.showerror("체험 기간 종료", f"❌ {TRIAL_DAYS}일 무료 체험이 끝났습니다.\n\n"
                             f"계속 사용하려면 정식 라이선스가 필요합니다.\n구매 문의: 📞 {LICENSE_CONTACT}")
        return force_dialog()
    if state == "trial":
        if st["days_left"] <= 1:
            messagebox.showinfo("무료 체험", f"📅 무료 체험이 곧 끝납니다. (남은 기간 {st['days_left']}일)\n\n"
                                f"정식 라이선스 구매: 📞 {LICENSE_CONTACT}")
        return True
    # 처음 사용
    dlg = WelcomeDialog(parent)
    parent.wait_window(dlg)
    if dlg.choice == "trial":
        if ls.start_trial():
            messagebox.showinfo("체험 시작", f"🎉 {TRIAL_DAYS}일 무료 체험이 시작되었습니다!\n"
                                f"모든 기능을 자유롭게 사용해 보세요.\n\n정식 라이선스 구매: 📞 {LICENSE_CONTACT}")
            return True
        messagebox.showerror("오류", "체험 기간을 시작할 수 없습니다.")
        return False
    if dlg.choice == "license":
        d = LicenseDialog(parent, ls)
        parent.wait_window(d)
        return bool(d.result and d.result[0] == "ok")
    return False

class Sidebar(tk.Frame):
    ITEMS = [("📅", "근무표"), ("👥", "간호사 관리"), ("🌴", "연차 신청"), ("⚙", "설정"), ("🔐", "라이선스")]

    def __init__(self, master, on_select):
        super().__init__(master, bg=C["card"], width=210)
        self.pack_propagate(False)
        self.on_select = on_select
        self.btns, self._active = {}, None

        logo = tk.Frame(self, bg=C["card"])
        logo.pack(fill="x", pady=(26, 18), padx=18)
        tk.Label(logo, text="✚", fg="#ffffff", bg=C["accent"],
                 font=(FF, 16, "bold"), width=2).pack(side="left")
        txt = tk.Frame(logo, bg=C["card"])
        txt.pack(side="left", padx=10)
        tk.Label(txt, text="NurseShift", fg=C["text"], bg=C["card"],
                 font=(FF, 14, "bold")).pack(anchor="w")
        self.sub_lbl = tk.Label(txt, text="간호사 근무표", fg=C["muted"], bg=C["card"],
                                font=FONT_SMALL, wraplength=130, justify="left")
        self.sub_lbl.pack(anchor="w")
        tk.Frame(self, bg=C["border"], height=1).pack(fill="x", padx=18, pady=(0, 12))

        for i, (icon, name) in enumerate(self.ITEMS, start=1):
            b = tk.Button(self, text=f"  {icon}   {name}", font=FONT_BOLD, fg=C["muted"],
                          bg=C["card"], anchor="w", activebackground=C["soft"],
                          activeforeground=C["accent"], relief="flat", bd=0,
                          padx=14, pady=11, cursor="hand2",
                          command=lambda n=name: self.select(n))
            b.pack(fill="x", padx=12, pady=2)
            b.bind("<Enter>", lambda e, bb=b, n=name: self._hover(bb, n, True))
            b.bind("<Leave>", lambda e, bb=b, n=name: self._hover(bb, n, False))
            self.btns[name] = b

        tk.Label(self, text="Ctrl+1~5 로 이동", fg=C["muted"], bg=C["card"],
                 font=FONT_SMALL).pack(side="bottom", pady=14)
        self.lic_lbl = tk.Label(self, text="", fg=C["muted"], bg=C["card"], font=FONT_SMALL,
                                wraplength=170, justify="center")
        self.lic_lbl.pack(side="bottom", pady=(0, 2))

    def _hover(self, b, name, inside):
        if name != self._active:
            b.config(bg=C["soft"] if inside else C["card"],
                     fg=C["accent"] if inside else C["muted"])

    def select(self, name):
        if self._active:
            self.btns[self._active].config(fg=C["muted"], bg=C["card"])
        self._active = name
        self.btns[name].config(fg="#ffffff", bg=C["accent"])
        self.on_select(name)

class BasePage(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=C["bg"])
        self.app = app

    def refresh(self):
        pass

# ─────────────────────────────────────────────
#  근무표 페이지
# ─────────────────────────────────────────────
CELL_W, ROW_H, HEAD_H, NAME_W = 34, 30, 52, 160
FOOT_H = 3 * 30 + 8      # 하단 인원 현황(고정) 높이
SUM_W = [40, 40, 40, 44, 44, 60]   # D, E, N, 휴무, 휴일 근무, 피로도
KIND_LABEL = {"staff": "인원 부족", "level": "등급 부족", "senior": "책임간호사", "rule": "근무 규칙", "nurse": "근무량"}
KIND_COLOR = {"staff": C["danger"], "level": C["danger"], "senior": C["warning"], "rule": C["warning"], "nurse": C["muted"]}

class PeriodDialog(tk.Toplevel):
    """저장된 근무표(기간) 목록에서 불러올 기간을 고르는 대화상자"""

    def __init__(self, master, db):
        super().__init__(master)
        self.title("저장된 근무표 불러오기")
        self.configure(bg=C["bg"])
        self.transient(master.winfo_toplevel())
        self.db, self.result = db, None
        tk.Label(self, text="불러올 근무표를 선택하세요", font=FONT_HEAD, fg=C["text"],
                 bg=C["bg"]).pack(anchor="w", padx=20, pady=(18, 8))
        frame, self.tree = make_table(self, ("근무 기간", "일수", "저장 일시"), (280, 70, 160),
                                      ["center", "center", "center"], height=8)
        frame.pack(fill="both", expand=True, padx=20)
        bf = tk.Frame(self, bg=C["bg"])
        bf.pack(fill="x", padx=20, pady=14)
        make_btn(bf, "불러오기", self._ok).pack(side="left")
        make_btn(bf, "삭제", self._delete, "danger").pack(side="left", padx=8)
        make_btn(bf, "닫기", self.destroy, "ghost").pack(side="right")
        self.tree.bind("<Double-1>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self.destroy())
        self.refresh()
        self.update_idletasks()
        top = master.winfo_toplevel()
        w, h = 560, self.winfo_reqheight()
        self.geometry(f"{w}x{h}+{top.winfo_rootx() + (top.winfo_width() - w) // 2}"
                      f"+{top.winfo_rooty() + 120}")
        safe_grab(self)

    def refresh(self):
        clear_tree(self.tree)
        for i, (st, days, saved_at) in enumerate(self.db.list_schedules()):
            end = st + timedelta(days=days - 1)
            self.tree.insert("", "end", iid=st.isoformat(), tags=("odd",) if i % 2 else (),
                             values=(f"{st:%Y-%m-%d} ~ {end:%Y-%m-%d}", f"{days}일", saved_at))

    def _selected(self):
        sel = self.tree.selection()
        return date.fromisoformat(sel[0]) if sel else None

    def _ok(self):
        st = self._selected()
        if st:
            self.result = st
            self.destroy()

    def _delete(self):
        st = self._selected()
        if st and messagebox.askyesno("삭제 확인", f"{st:%Y-%m-%d} 시작 근무표를 삭제할까요?", parent=self):
            self.db.delete_schedule(st)
            self.refresh()

class DirectEntryDialog(tk.Toplevel):
    """간호사 · 기간 · 근무 코드를 골라 한 번에 입력하는 대화상자 (입력한 칸을 바로 잠글 수도 있음)"""

    def __init__(self, master, view):
        super().__init__(master)
        self.title("직접 데이터 입력")
        self.configure(bg=C["bg"])
        self.resizable(False, False)
        self.transient(master.winfo_toplevel())
        self.result = None
        self.start = view["start"]
        self.end = self.start + timedelta(days=view["days"] - 1)
        names = [n["name"] for n in view["nurses"]]
        self.name_var = tk.StringVar(value=names[0] if names else "")
        self.s_var = tk.StringVar(value=self.start.isoformat())
        self.e_var = tk.StringVar(value=self.start.isoformat())
        self.code_var = tk.StringVar(value=f"D  {SHIFT_LABEL['D']}")
        self.lock_var = tk.IntVar(value=0)

        card = make_card(self)
        card.pack(padx=18, pady=18)
        f = tk.Frame(card, bg=C["card"])
        f.pack(padx=24, pady=20)
        make_label(f, "직접 데이터 입력", "head").pack(anchor="w")
        make_label(f, f"근무 기간: {self.start:%Y-%m-%d} ~ {self.end:%Y-%m-%d}   "
                      "(하루만 바꾸려면 시작일과 종료일을 같게)", "muted").pack(anchor="w", pady=(2, 12))
        make_label(f, "간호사", "field").pack(anchor="w")
        ttk.Combobox(f, textvariable=self.name_var, values=names, state="readonly",
                     font=FONT_BODY, width=28).pack(fill="x", pady=(2, 10))
        row = tk.Frame(f, bg=C["card"])
        row.pack(fill="x", pady=(0, 10))
        for label, var, pad in (("시작일 (YYYY-MM-DD)", self.s_var, (0, 8)), ("종료일 (YYYY-MM-DD)", self.e_var, (8, 0))):
            col = tk.Frame(row, bg=C["card"])
            col.pack(side="left", fill="x", expand=True, padx=pad)
            make_label(col, label, "field").pack(anchor="w")
            make_entry(col, var, 14).pack(fill="x", ipady=5, pady=(2, 0))
        make_label(f, "근무", "field").pack(anchor="w")
        ttk.Combobox(f, textvariable=self.code_var, values=[f"{c}  {SHIFT_LABEL[c]}" for c in "DENOV"],
                     state="readonly", font=FONT_BODY, width=28).pack(fill="x", pady=(2, 10))
        ttk.Checkbutton(f, text="🔒 입력한 칸을 잠금 (근무표를 다시 생성해도 그대로 유지)",
                        variable=self.lock_var, style="App.TCheckbutton").pack(anchor="w", pady=(0, 16))
        bf = tk.Frame(f, bg=C["card"])
        bf.pack(fill="x")
        make_btn(bf, "적용", self._ok).pack(side="left")
        make_btn(bf, "취소", self.destroy, "ghost").pack(side="right")
        self.bind("<Return>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        top = master.winfo_toplevel()
        self.geometry(f"+{top.winfo_rootx() + (top.winfo_width() - self.winfo_reqwidth()) // 2}"
                      f"+{top.winfo_rooty() + 140}")
        safe_grab(self)

    def _ok(self):
        try:
            s, e = parse_date(self.s_var.get()), parse_date(self.e_var.get())
        except ValueError:
            messagebox.showerror("입력 오류", "날짜는 YYYY-MM-DD 형식으로 입력해 주세요.\n(예: 2026-10-10)", parent=self)
            return
        if e < s:
            messagebox.showerror("입력 오류", "종료일이 시작일보다 빠릅니다.", parent=self)
            return
        if s < self.start or e > self.end:
            messagebox.showerror("범위 오류", f"현재 근무표 기간은 {self.start:%Y-%m-%d} ~ {self.end:%Y-%m-%d} 입니다.",
                                 parent=self)
            return
        self.result = (self.name_var.get(), (s - self.start).days, (e - self.start).days,
                       self.code_var.get()[0], bool(self.lock_var.get()))
        self.destroy()


class StatsDialog(tk.Toplevel):
    """현재 근무표의 간호사별 근무 통계와 날짜별 인원 요약"""
    COLS = ("이름", "등급", "D", "E", "N", "근무일", "휴무", "연차", "휴일근무", "최대연속", "피로도")

    def __init__(self, master, view):
        super().__init__(master)
        self.title("📈 근무 통계")
        self.configure(bg=C["bg"])
        self.transient(master.winfo_toplevel())
        start, days, nurses, rows = view["start"], view["days"], view["nurses"], view["rows"]
        end = start + timedelta(days=days - 1)
        tk.Label(self, text=f"근무 통계  ({start:%Y-%m-%d} ~ {end:%Y-%m-%d})", font=FONT_HEAD,
                 fg=C["text"], bg=C["bg"]).pack(anchor="w", padx=20, pady=(18, 8))
        frame, tree = make_table(self, self.COLS, (130, 130, 50, 50, 50, 70, 60, 60, 80, 80, 80),
                                 ["w", "center"] + ["center"] * 9, height=min(len(nurses) + 1, 14))
        frame.pack(fill="both", expand=True, padx=20)
        tree.tag_configure("total", background=C["soft"], font=FONT_BOLD)

        rest = [d for d in range(days) if is_rest_day(start + timedelta(days=d))]
        table = []
        for i, n in enumerate(nurses):
            row = rows[n["name"]]
            vals = [row.count("D"), row.count("E"), row.count("N"),
                    sum(1 for x in row if x in WORK), row.count("O"), row.count("V"),
                    sum(1 for d in rest if row[d] in WORK), max_streak(row), fatigue(row)]
            table.append(vals)
            tree.insert("", "end", tags=("odd",) if i % 2 else (),
                        values=(n["name"], LEVEL_LABEL.get(n["level"], n["level"]), *vals))
        if table:
            avg = [f"{sum(col) / len(table):.1f}" for col in zip(*table)]
            tree.insert("", "end", tags=("total",), values=("평균", "", *avg))

        daily = [sum(1 for r in rows.values() if r[d] in WORK) for d in range(days)]
        lines = []
        if table:
            works = [v[3] for v in table]
            lines.append(f"• 근무일  평균 {sum(works) / len(works):.1f}일  (최소 {min(works)}일 ~ 최대 {max(works)}일)")
            pref = {n["name"]: n["pref"] for n in nurses}
            nights = [rows[nm].count("N") for nm in rows if pref.get(nm, "Mixed") == "Mixed"]
            if nights:
                lines.append(f"• 야간(혼합 선호자)  최소 {min(nights)}회 ~ 최대 {max(nights)}회  (편차 {max(nights) - min(nights)}회)")
            fat = [v[8] for v in table]
            lines.append(f"• 피로도  최소 {min(fat)} ~ 최대 {max(fat)}  (평균 {sum(fat) / len(fat):.1f})")
        if daily:
            lo, hi = min(daily), max(daily)
            lo_days = [fmt_day(start, d) for d, c in enumerate(daily) if c == lo]
            more = f" 외 {len(lo_days) - 4}일" if len(lo_days) > 4 else ""
            lines.append(f"• 하루 근무 인원  최소 {lo}명 ({', '.join(lo_days[:4])}{more}) ~ 최대 {hi}명")
        tk.Label(self, text="\n".join(lines), justify="left", anchor="w", fg=C["text"], bg=C["soft"],
                 font=FONT_BODY, padx=16, pady=12, wraplength=860).pack(fill="x", padx=20, pady=(12, 0))
        bf = tk.Frame(self, bg=C["bg"])
        bf.pack(fill="x", padx=20, pady=14)
        make_btn(bf, "닫기", self.destroy, "ghost").pack(side="right")
        self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        top = master.winfo_toplevel()
        w = 900
        self.geometry(f"{w}x{self.winfo_reqheight()}+{top.winfo_rootx() + max(0, (top.winfo_width() - w) // 2)}"
                      f"+{top.winfo_rooty() + 80}")
        safe_grab(self)


class SchedulePage(BasePage):
    def __init__(self, master, app):
        super().__init__(master, app)
        right = page_header(self, "근무표", "시작일을 입력하면 다음 달 같은 날의 전날까지 한 기간으로 생성합니다. 칸을 클릭해 근무를 직접 고치거나 잠글 수 있습니다.")
        self.state_lbl = tk.Label(right, text="", bg=C["bg"], font=FONT_BOLD)
        self.state_lbl.pack(pady=10)

        self.start_var = tk.StringVar(value=self.app.default_start().isoformat())
        self.start_var.trace_add("write", lambda *_: self.update_period_label())

        # 도구 모음 (1행: 기간·생성·저장 / 2행: 편집 도구)
        bar = make_card(self)
        bar.pack(fill="x", padx=28)
        inner = tk.Frame(bar, bg=C["card"])
        inner.pack(fill="x", padx=16, pady=(12, 6))
        make_label(inner, "시작일").pack(side="left")
        make_entry(inner, self.start_var, 12).pack(side="left", padx=(6, 4), ipady=5)
        make_btn(inner, "◀", lambda: self.shift_period(-1), "ghost", width=2).pack(side="left", padx=(2, 0))
        make_btn(inner, "▶", lambda: self.shift_period(1), "ghost", width=2).pack(side="left", padx=(4, 18))
        make_btn(inner, "📅 근무표 생성", self.generate).pack(side="left")
        make_btn(inner, "💾 저장", self.save, "ghost").pack(side="left", padx=(8, 0))
        make_btn(inner, "📂 불러오기", self.load, "ghost").pack(side="left", padx=(8, 0))
        make_btn(inner, "🖨 인쇄용", self.export_html, "ghost").pack(side="right")
        make_btn(inner, "📊 엑셀 저장", self.save_excel, "ghost").pack(side="right", padx=(0, 8))
        self.period_lbl = tk.Label(bar, text="", anchor="w", bg=C["card"], font=FONT_SMALL)
        self.period_lbl.pack(fill="x", padx=18, pady=(0, 6))
        tk.Frame(bar, bg=C["border"], height=1).pack(fill="x", padx=16)
        tools = tk.Frame(bar, bg=C["card"])
        tools.pack(fill="x", padx=16, pady=(8, 10))
        make_label(tools, "편집 도구", "muted").pack(side="left", padx=(0, 10))
        self.swap_btn = make_btn(tools, "⇄ 근무 교환", self.toggle_swap_mode, "ghost")
        self.swap_btn.pack(side="left")
        make_btn(tools, "✎ 직접 입력", self.direct_entry, "ghost").pack(side="left", padx=(8, 0))
        make_btn(tools, "🧩 부족 채우기", self.auto_fill, "ghost").pack(side="left", padx=(8, 0))
        make_btn(tools, "🔓 잠금 해제", self.clear_locks, "ghost").pack(side="left", padx=(8, 0))
        make_btn(tools, "📈 통계", self.show_stats, "ghost").pack(side="left", padx=(8, 0))
        make_btn(tools, "📖 사용법", self.app.open_readme, "ghost").pack(side="left", padx=(8, 0))
        make_btn(tools, "↷", self.redo, "ghost", width=3).pack(side="right")
        make_btn(tools, "↶", self.undo, "ghost", width=3).pack(side="right", padx=(0, 6))
        self.update_period_label()

        # 범례
        legend = tk.Frame(self, bg=C["bg"])
        legend.pack(fill="x", padx=28, pady=(12, 8))
        for code in ("D", "E", "N", "O", "V"):
            bg, fg = SHIFT_STYLE[code]
            tk.Label(legend, text=f" {code} {SHIFT_LABEL[code]} ", bg=bg, fg=fg,
                     font=FONT_BOLD).pack(side="left", padx=(0, 6))
        tk.Label(legend, text=" ◥ 잠금 ", bg=C["soft"], fg=C["accent"], font=FONT_BOLD).pack(side="left", padx=(0, 6))
        self.mode_lbl = tk.Label(legend, text="", fg=C["accent"], bg=C["bg"], font=FONT_BOLD)
        self.mode_lbl.pack(side="left", padx=(12, 0))
        self.info_lbl = tk.Label(legend, text="", fg=C["muted"], bg=C["bg"], font=FONT_SMALL)
        self.info_lbl.pack(side="right")

        # 근무표 (이름 열 고정 + 가로 스크롤)
        card = make_card(self)
        card.pack(fill="both", expand=True, padx=28)
        card.columnconfigure(1, weight=1)
        card.rowconfigure(0, weight=1)
        self.left = tk.Canvas(card, width=NAME_W, bg=C["card"], highlightthickness=0)
        self.main = tk.Canvas(card, bg=C["card"], highlightthickness=0)
        self.foot_left = tk.Canvas(card, width=NAME_W, height=FOOT_H, bg=C["card"], highlightthickness=0)
        self.foot = tk.Canvas(card, height=FOOT_H, bg=C["card"], highlightthickness=0)
        self.vbar = ttk.Scrollbar(card, orient="vertical", command=self._yview)
        self.hbar = ttk.Scrollbar(card, orient="horizontal", command=self._xview)
        self.main.configure(xscrollcommand=self._on_xscroll, yscrollcommand=self._on_yscroll)
        self.left.grid(row=0, column=0, sticky="ns", padx=(1, 0), pady=1)
        self.main.grid(row=0, column=1, sticky="nsew", pady=1)
        self.vbar.grid(row=0, column=2, sticky="ns", pady=1, padx=(0, 1))
        tk.Frame(card, bg=C["border"], height=1).grid(row=1, column=0, columnspan=3, sticky="ew")
        self.foot_left.grid(row=2, column=0, sticky="ns", padx=(1, 0))
        self.foot.grid(row=2, column=1, sticky="ew")
        self.hbar.grid(row=3, column=0, columnspan=3, sticky="ew", padx=1, pady=(0, 1))
        self.main.bind("<Button-1>", self._click)
        self.main.bind("<Motion>", self._motion)
        for cv in (self.main, self.left):
            cv.bind("<MouseWheel>", lambda e: self._yview("scroll", int(-e.delta / 120), "units"))
        self.main.bind("<Shift-MouseWheel>",
                       lambda e: self.main.xview_scroll(int(-e.delta / 120), "units"))

        # 점검 결과
        head = tk.Frame(self, bg=C["bg"])
        head.pack(fill="x", padx=28, pady=(14, 4))
        tk.Label(head, text="규칙 점검 결과", fg=C["text"], bg=C["bg"], font=FONT_HEAD).pack(side="left")
        self.issue_count = tk.Label(head, text="", fg=C["muted"], bg=C["bg"], font=FONT_SMALL)
        self.issue_count.pack(side="left", padx=10)
        tk.Label(head, text="항목을 더블클릭하면 해당 날짜로 이동합니다", fg=C["muted"],
                 bg=C["bg"], font=FONT_SMALL).pack(side="right")
        frame, self.issue_tree = make_table(self, ("구분", "대상", "내용"), (110, 130, 700),
                                            ["center", "center", "w"], height=3)
        frame.pack(fill="x", padx=28, pady=(0, 20))
        for k, col in KIND_COLOR.items():
            self.issue_tree.tag_configure(k, foreground=col)
        self.issue_tree.tag_configure("ok", foreground=C["success"])
        self.issue_tree.bind("<Double-1>", self._goto_issue)
        self.issue_map = {}
        self.total_w = 1
        self.swap_mode, self.swap_first = False, None      # 근무 교환 모드 / 첫 번째로 고른 칸
        self.undo_stack, self.redo_stack = [], []          # 수정 이력 (되돌리기/다시 실행)

        self.draw()

    # ── 스크롤 동기화 ──
    def _yview(self, *a):
        self.left.yview(*a)
        self.main.yview(*a)

    def _on_yscroll(self, first, last):
        self.vbar.set(first, last)
        self.left.yview_moveto(first)

    def _xview(self, *a):
        self.main.xview(*a)

    def _on_xscroll(self, first, last):
        self.hbar.set(first, last)
        self.foot.xview_moveto(first)

    # ── 상태 표시 ──
    def set_state(self):
        v = self.app.view
        if not v:
            self.state_lbl.config(text="")
        elif v["saved"]:
            self.state_lbl.config(text="✓ 저장됨", fg=C["success"])
        else:
            self.state_lbl.config(text="● 저장되지 않음", fg=C["warning"])

    # ── 기간(시작일) ──
    def update_period_label(self):
        try:
            start = parse_date(self.start_var.get())
            end, days = period_of(start)
        except ValueError:
            self.period_lbl.config(text="시작일을 YYYY-MM-DD 형식으로 입력해 주세요. (예: 2026-10-10)",
                                   fg=C["danger"])
            return
        self.period_lbl.config(
            text=f"📆 근무 기간  {start:%Y-%m-%d}({WEEKDAYS[start.weekday()]}) ~ "
                 f"{end:%Y-%m-%d}({WEEKDAYS[end.weekday()]})  ·  총 {days}일   "
                 f"(시작일부터 다음 달 같은 날의 전날까지)", fg=C["accent"])

    def shift_period(self, direction):
        try:
            start = parse_date(self.start_var.get())
        except ValueError:
            start = date.today()
        self.start_var.set((add_month(start) if direction > 0 else sub_month(start)).isoformat())

    def _start(self):
        try:
            start = parse_date(self.start_var.get())
            if not 2000 <= start.year <= 2098:
                raise ValueError
        except ValueError:
            messagebox.showerror("입력 오류", "시작일을 YYYY-MM-DD 형식으로 입력해 주세요.\n(예: 2026-10-10)")
            return None
        self.start_var.set(start.isoformat())
        return start

    # ── 생성 / 저장 / 불러오기 ──
    def generate(self):
        start = self._start()
        if not start:
            return
        if not self.app.nurses:
            messagebox.showwarning("간호사 없음", "먼저 '간호사 관리'에서 간호사를 등록해 주세요.")
            return
        v = self.app.view
        if v and not v["saved"] and not messagebox.askyesno(
                "새로 생성", "저장하지 않은 근무표가 있습니다.\n새로 생성하면 사라집니다. 계속할까요?"):
            return
        end, days = period_of(start)
        leave_days = set()
        for nm, ds in self.app.leaves:
            try:
                d = parse_date(ds)
            except ValueError:
                continue
            if start <= d <= end:
                leave_days.add((nm, (d - start).days))

        # 직전 기간(바로 전날 끝나는 저장 근무표)의 마지막 근무를 이어서 반영
        prev = self.app.db.previous_schedule(start)
        history = {nm: row[-7:] for nm, row in prev[2]["rows"].items()} if prev and prev[2] else {}

        nurses = [dict(n) for n in self.app.nurses]
        names = {n["name"] for n in nurses}
        # 같은 기간의 근무표에 잠금 칸이 있으면 그 근무를 그대로 유지한 채 나머지를 다시 생성
        fixed = {}
        if v and v["start"] == start and v.get("locks"):
            fixed = {(nm, d): v["rows"][nm][d] for nm, d in v["locks"]
                     if nm in names and nm in v["rows"] and 0 <= d < len(v["rows"][nm])}

        self.app.config(cursor="watch")
        self.app.update_idletasks()
        try:
            engine = HospitalEngine(nurses, start, days, self.app.cfg, leave_days, history, fixed)
            rows, info = engine.generate()
        finally:
            self.app.config(cursor="")
        locks = {k for k, c in fixed.items() if rows[k[0]][k[1]] == c}      # 연차와 겹쳐 바뀐 칸은 잠금 해제
        self.app.view = {"start": start, "days": days, "nurses": nurses, "rows": rows,
                         "history": engine.history, "locks": locks, "saved": False}
        self.reset_edit_state()
        self.draw()
        n_issue = len(info["issues"])
        note = " 직전 기간의 마지막 근무를 이어서 반영했습니다." if engine.H else ""
        if locks:
            note += f" 잠금 {len(locks)}칸은 그대로 유지했습니다."
        label = f"{start:%m/%d}~{end:%m/%d}"
        if n_issue == 0:
            self.app.notify(f"{label} 근무표를 생성했습니다. 규칙 위반이 없습니다.{note}", "success")
        else:
            need = sum(self.app.cfg["need_" + s_] for s_ in "DEN")
            lack = math.ceil(need * days / self.app.cfg["max_work"])
            extra = f" 이 설정에는 간호사 최소 {lack}명이 필요합니다." if len(nurses) < lack else ""
            self.app.notify(f"{label} 근무표를 생성했습니다. 점검 항목 {n_issue}건을 확인하세요.{extra}{note}", "danger")

    def save(self):
        v = self.app.view
        if not v:
            messagebox.showwarning("저장할 근무표 없음", "먼저 근무표를 생성하거나 불러와 주세요.")
            return
        start, days = v["start"], v["days"]
        end = start + timedelta(days=days - 1)
        try:
            exists = self.app.db.load_schedule(start)[0] is not None
        except ValueError:
            exists = True            # 손상된 기존 저장본 → 덮어쓰기로 복구할 수 있음
        if exists and not messagebox.askyesno(
                "덮어쓰기", f"{start:%Y-%m-%d} 시작 근무표가 이미 저장되어 있습니다.\n덮어쓸까요?"):
            return
        overlap = [(s_, d_) for s_, d_, _ in self.app.db.list_schedules()
                   if s_ != start and s_ < start + timedelta(days=days) and start < s_ + timedelta(days=d_)]
        if overlap and not messagebox.askyesno(
                "기간 겹침", "기간이 겹치는 저장 근무표가 있습니다.\n" +
                "\n".join(f"· {s_:%Y-%m-%d} ~ {s_ + timedelta(days=d_ - 1):%Y-%m-%d}" for s_, d_ in overlap) +
                "\n\n그래도 저장할까요?"):
            return
        try:
            self.app.db.save_schedule(start, days, schedule_payload(v))
        except (sqlite3.Error, ValueError, OSError) as exc:
            messagebox.showerror("저장 실패", f"근무표를 저장하지 못했습니다.\n\n{exc}", parent=self)
            return
        v["saved"] = True
        self.set_state()
        self.app.notify(f"{start:%Y-%m-%d} ~ {end:%Y-%m-%d} 근무표를 저장했습니다.", "success")

    def load(self):
        if not self.app.db.list_schedules():
            messagebox.showinfo("저장된 근무표 없음", "저장된 근무표가 없습니다.")
            return
        dlg = PeriodDialog(self, self.app.db)
        self.wait_window(dlg)
        if not dlg.result:
            return
        v = self.app.view
        if v and not v["saved"] and not messagebox.askyesno(
                "불러오기", "저장하지 않은 근무표가 있습니다.\n불러오면 사라집니다. 계속할까요?"):
            return
        start = dlg.result
        try:
            data, saved_at = self.app.db.load_schedule(start)
        except (ValueError, sqlite3.Error) as exc:
            messagebox.showerror("근무표 불러오기 실패", str(exc), parent=self)
            return
        if data is None:
            messagebox.showwarning("근무표 없음", "선택한 근무표를 찾을 수 없습니다.", parent=self)
            return
        days = len(next(iter(data["rows"].values()), [])) or period_of(start)[1]
        self.app.view = {"start": start, "days": days, "nurses": data["nurses"],
                         "rows": data["rows"], "history": data.get("history", {}),
                         "locks": parse_locks(data, days), "saved": True}
        self.start_var.set(start.isoformat())
        self.reset_edit_state()
        self.draw()
        end = start + timedelta(days=days - 1)
        self.app.notify(f"{start:%Y-%m-%d} ~ {end:%Y-%m-%d} 근무표를 불러왔습니다. (저장: {saved_at})")

    def mark_dirty(self):
        if self.app.view:
            self.app.view["saved"] = False
            self.set_state()

    def draw(self):
        L, M, FL, F = self.left, self.main, self.foot_left, self.foot
        for cv in (L, M, FL, F):
            cv.delete("all")
        v = self.app.view
        self.set_state()
        clear_tree(self.issue_tree)
        self.issue_map = {}
        if not v:
            self.swap_mode, self.swap_first = False, None
            self.update_mode_label()
            for cv in (M, L, F, FL):
                cv.configure(scrollregion=(0, 0, 1, 1))
            M.create_text(40, 60, anchor="w", fill=C["muted"], font=FONT_BODY,
                          text="위에서 시작일을 입력하고 '근무표 생성'을 눌러 주세요.\n"
                               "간호사가 없다면 먼저 '간호사 관리'에서 등록하세요.")
            self.info_lbl.config(text="")
            self.issue_count.config(text="")
            return

        cfg, nurses, rows, days = self.app.cfg, v["nurses"], v["rows"], v["days"]
        start = v["start"]
        locks = v.setdefault("locks", set())
        end = start + timedelta(days=days - 1)
        issues = validate(rows, nurses, cfg, start, v.get("history"))
        bad = {(i["name"], i["day"]) for i in issues if i["kind"] == "rule"}
        short = {i["day"] for i in issues if i["kind"] in ("staff", "level")}
        today = date.today()
        rest = [d_ for d_ in range(days) if is_rest_day(start + timedelta(days=d_))]

        # 머리글
        L.create_rectangle(0, 0, NAME_W, HEAD_H, fill=C["soft"], outline=C["border"])
        L.create_text(14, HEAD_H / 2, anchor="w", text="간호사", font=FONT_BOLD, fill=C["text"])
        for d in range(days):
            x0 = d * CELL_W
            dt = start + timedelta(days=d)
            wd = dt.weekday()
            hol = is_holiday(dt)
            fg = C["danger"] if (wd == 6 or hol) else ("#3b82f6" if wd == 5 else C["text"])
            fill = C["danger_bg"] if d in short else C["soft"]
            M.create_rectangle(x0, 0, x0 + CELL_W, HEAD_H, fill=fill, outline=C["border"])
            if d == 0 or dt.day == 1:          # 월이 바뀌는 칸에 월 표시
                M.create_text(x0 + 4, 8, anchor="w", text=f"{dt.month}월",
                              font=(FF, 8, "bold"), fill=C["accent"])
            elif hol:
                M.create_text(x0 + CELL_W / 2, 8, text="휴", font=(FF, 8, "bold"), fill=C["danger"])
            is_today = dt == today
            if is_today:
                M.create_oval(x0 + 6, 15, x0 + CELL_W - 6, 35, fill=C["accent"], outline="")
            M.create_text(x0 + CELL_W / 2, 25, text=str(dt.day), font=FONT_BOLD,
                          fill="#ffffff" if is_today else fg)
            M.create_text(x0 + CELL_W / 2, 43, text=WEEKDAYS[wd], font=(FF, 8), fill=fg)
        sx = days * CELL_W
        for k, (label, w) in enumerate(zip(["D", "E", "N", "휴무", "휴일", "피로도"], SUM_W)):
            M.create_rectangle(sx, 0, sx + w, HEAD_H, fill=C["soft"], outline=C["border"])
            M.create_text(sx + w / 2, HEAD_H / 2, text=label, font=FONT_BOLD, fill=C["text"])
            sx += w

        # 본문
        for i, n in enumerate(nurses):
            nm, row = n["name"], rows[n["name"]]
            y0 = HEAD_H + i * ROW_H
            L.create_rectangle(0, y0, NAME_W, y0 + ROW_H, fill=C["card"], outline=C["border"])
            L.create_text(14, y0 + ROW_H / 2, anchor="w", text=nm, font=FONT_BOLD, fill=C["text"])
            lv = n["level"]
            L.create_text(NAME_W - 12, y0 + ROW_H / 2, anchor="e", text=LEVEL_SHORT.get(lv, lv),
                          font=(FF, 8, "bold"),
                          fill=C["accent"] if lv == "Charge" else (C["success"] if lv == "CN" else C["muted"]))
            for d, s in enumerate(row):
                bg, fg = SHIFT_STYLE.get(s, SHIFT_STYLE["O"])
                x0 = d * CELL_W
                is_bad = (nm, d) in bad
                picked = self.swap_first == (i, d)
                M.create_rectangle(x0 + 1, y0 + 1, x0 + CELL_W - 1, y0 + ROW_H - 1, fill=bg,
                                   outline=C["accent"] if picked else (C["danger"] if is_bad else bg),
                                   width=3 if picked else (2 if is_bad else 1))
                M.create_text(x0 + CELL_W / 2, y0 + ROW_H / 2, text=s, font=FONT_CELL, fill=fg)
                if (nm, d) in locks:               # 잠금 칸: 오른쪽 위 모서리 표시
                    M.create_polygon(x0 + CELL_W - 11, y0 + 2, x0 + CELL_W - 2, y0 + 2,
                                     x0 + CELL_W - 2, y0 + 11, fill=C["accent"], outline="")
            sx = days * CELL_W
            vals = [row.count("D"), row.count("E"), row.count("N"),
                    row.count("O") + row.count("V"),
                    sum(1 for d_ in rest if row[d_] in WORK), fatigue(row)]
            for val, w in zip(vals, SUM_W):
                M.create_rectangle(sx, y0, sx + w, y0 + ROW_H, fill=C["card"], outline=C["border"])
                M.create_text(sx + w / 2, y0 + ROW_H / 2, text=str(val), font=FONT_BODY, fill=C["text"])
                sx += w

        # 하단 인원 현황 (스크롤과 상관없이 항상 보이도록 별도 캔버스에 그림)
        for k, s_ in enumerate(("D", "E", "N")):
            y0 = 4 + k * ROW_H
            need = cfg["need_" + s_]
            FL.create_rectangle(0, y0, NAME_W, y0 + ROW_H, fill=C["soft"], outline=C["border"])
            FL.create_text(14, y0 + ROW_H / 2, anchor="w", font=FONT_BOLD, fill=C["text"],
                           text=f"{s_} 인원 (최소 {need})")
            for d in range(days):
                c = sum(1 for r in rows.values() if r[d] == s_)
                ok = c >= need
                x0 = d * CELL_W
                F.create_rectangle(x0 + 1, y0 + 1, x0 + CELL_W - 1, y0 + ROW_H - 1,
                                   fill=C["success_bg"] if ok else C["danger_bg"], outline="")
                F.create_text(x0 + CELL_W / 2, y0 + ROW_H / 2, text=str(c), font=FONT_BOLD,
                              fill=C["success"] if ok else C["danger"])

        self.total_w = days * CELL_W + sum(SUM_W)
        total_h = HEAD_H + len(nurses) * ROW_H + 4
        M.configure(scrollregion=(0, 0, self.total_w, total_h))
        L.configure(scrollregion=(0, 0, NAME_W, total_h))
        F.configure(scrollregion=(0, 0, self.total_w, FOOT_H))
        FL.configure(scrollregion=(0, 0, NAME_W, FOOT_H))
        lock_txt = f" · 잠금 {len(locks)}칸" if locks else ""
        self.info_lbl.config(text=f"{start:%Y-%m-%d} ~ {end:%Y-%m-%d} · 간호사 {len(nurses)}명{lock_txt}")

        # 점검 결과 표
        if not issues:
            self.issue_tree.insert("", "end", values=("✔ 이상 없음", "-", "모든 규칙과 최소 인원 기준을 충족합니다."),
                                   tags=("ok",))
            self.issue_count.config(text="")
        else:
            order = {"staff": 0, "level": 1, "rule": 2, "senior": 3, "nurse": 4}
            for it in sorted(issues, key=lambda x: (order[x["kind"]], x["day"] if x["day"] is not None else 99)):
                iid = self.issue_tree.insert("", "end", tags=(it["kind"],),
                                             values=(KIND_LABEL[it["kind"]], it["name"], it["text"]))
                self.issue_map[iid] = it
            self.issue_count.config(text=f"{len(issues)}건")

    # ── 상호작용 ──
    def _cell_at(self, e):
        v = self.app.view
        if not v:
            return None
        cx, cy = self.main.canvasx(e.x), self.main.canvasy(e.y)
        if cy < HEAD_H:
            return None
        d, r = int(cx // CELL_W), int((cy - HEAD_H) // ROW_H)
        if 0 <= d < v["days"] and 0 <= r < len(v["nurses"]):
            return r, d
        return None

    def _motion(self, e):
        self.main.config(cursor="hand2" if self._cell_at(e) else "")

    def _click(self, e):
        pos = self._cell_at(e)
        if not pos:
            return
        if self.swap_mode:
            self._swap_click(pos)
            return
        r, d = pos
        v = self.app.view
        name = v["nurses"][r]["name"]
        locked = (name, d) in v.setdefault("locks", set())
        menu = tk.Menu(self, tearoff=0, font=(FF, 10))
        menu.add_command(label=f"  {name} · {fmt_day(v['start'], d)}" + ("  🔒" if locked else ""),
                         state="disabled")
        menu.add_separator()
        for code in ("D", "E", "N", "O", "V"):
            menu.add_command(label=f"  {code}   {SHIFT_LABEL[code]}",
                             command=lambda c=code: self._set_cell(name, d, c))
        menu.add_separator()
        menu.add_command(label="  🔓  잠금 해제" if locked else "  🔒  이 칸 잠금 (다시 생성해도 유지)",
                         command=lambda: self._toggle_lock(name, d))
        try:
            menu.tk_popup(e.x_root, e.y_root)
        finally:
            menu.grab_release()

    # ── 칸 잠금 ──
    def _toggle_lock(self, name, d):
        v = self.app.view
        locks = v.setdefault("locks", set())
        if (name, d) in locks:
            locks.discard((name, d))
            self.app.notify(f"{name} · {fmt_day(v['start'], d)} 잠금을 해제했습니다.")
        else:
            locks.add((name, d))
            self.app.notify(f"{name} · {fmt_day(v['start'], d)} 칸을 잠갔습니다. 다시 생성해도 '{v['rows'][name][d]}' 근무가 유지됩니다.",
                            "success")
        self.mark_dirty()
        self.draw()

    def clear_locks(self):
        v = self.app.view
        if not v or not v.get("locks"):
            self.app.notify("해제할 잠금 칸이 없습니다.")
            return
        n = len(v["locks"])
        if not messagebox.askyesno("잠금 해제", f"잠긴 {n}칸을 모두 해제할까요?\n(근무 내용은 그대로 두고 잠금만 풉니다.)"):
            return
        v["locks"].clear()
        self.mark_dirty()
        self.draw()
        self.app.notify(f"잠금 {n}칸을 해제했습니다.")

    # ── 수정 이력 (되돌리기 / 다시 실행) ──
    def reset_edit_state(self):
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.swap_first = None
        self.update_mode_label()

    def apply_changes(self, changes):
        """changes: [(간호사, 일 인덱스, 새 근무)] 를 한 번의 수정으로 적용하고 이력에 남긴다."""
        rows = self.app.view["rows"]
        batch = []
        for name, d, new in changes:
            if name not in rows or not isinstance(d, int) or not 0 <= d < len(rows[name]):
                self.app.notify("수정 대상의 간호사 또는 날짜가 올바르지 않습니다.", "danger")
                return 0
            if new not in (*WORK, *OFF):
                self.app.notify("근무 코드는 D/E/N/O/V 중 하나여야 합니다.", "danger")
                return 0
        for name, d, new in changes:
            if rows[name][d] != new:
                batch.append((name, d, rows[name][d], new))
                rows[name][d] = new
        if not batch:
            return 0
        self.undo_stack.append(batch)
        del self.undo_stack[:-200]
        self.redo_stack.clear()
        self.mark_dirty()
        self.draw()
        return len(batch)

    def undo(self):
        v = self.app.view
        if not v or not self.undo_stack:
            self.app.notify("되돌릴 수정이 없습니다.")
            return
        batch = self.undo_stack.pop()
        for name, d, old, new in reversed(batch):
            v["rows"][name][d] = old
        self.redo_stack.append(batch)
        self.mark_dirty()
        self.draw()
        self.app.notify(f"수정 {len(batch)}건을 되돌렸습니다. (Ctrl+Y: 다시 실행)")

    def redo(self):
        v = self.app.view
        if not v or not self.redo_stack:
            self.app.notify("다시 실행할 수정이 없습니다.")
            return
        batch = self.redo_stack.pop()
        for name, d, old, new in batch:
            v["rows"][name][d] = new
        self.undo_stack.append(batch)
        self.mark_dirty()
        self.draw()
        self.app.notify(f"수정 {len(batch)}건을 다시 적용했습니다.")

    def _set_cell(self, name, d, code):
        self.apply_changes([(name, d, code)])

    # ── 근무 교환 ──
    def update_mode_label(self):
        if self.swap_mode:
            txt = ("⇄ 교환 모드 — 바꿀 첫 번째 칸을 클릭하세요 (Esc: 종료)" if self.swap_first is None
                   else "⇄ 교환 모드 — 두 번째 칸을 클릭하면 서로 바뀝니다 (Esc: 종료)")
        else:
            txt = ""
        self.mode_lbl.config(text=txt)
        self.swap_btn.config(text="⇄ 교환 끝내기" if self.swap_mode else "⇄ 근무 교환")

    def toggle_swap_mode(self):
        if not self.app.view:
            messagebox.showwarning("근무표 없음", "먼저 근무표를 생성하거나 불러와 주세요.")
            return
        self.swap_mode = not self.swap_mode
        self.swap_first = None
        self.update_mode_label()
        self.draw()

    def cancel_swap_mode(self):
        if self.swap_mode:
            self.swap_mode, self.swap_first = False, None
            self.update_mode_label()
            self.draw()

    def _swap_click(self, pos):
        v = self.app.view
        r, d = pos
        name = v["nurses"][r]["name"]
        if v["rows"][name][d] == "V":
            self.app.notify("연차(V) 칸은 교환할 수 없습니다. 다른 칸을 선택하세요.", "danger")
            return
        if (name, d) in v.setdefault("locks", set()):
            self.app.notify("잠긴 칸은 교환할 수 없습니다. 먼저 잠금을 해제하세요.", "danger")
            return
        if self.swap_first is None:
            self.swap_first = pos
            self.update_mode_label()
            self.draw()
            return
        r1, d1 = self.swap_first
        self.swap_first = None
        self.update_mode_label()
        if (r1, d1) == (r, d):
            self.draw()
            return
        n1 = v["nurses"][r1]["name"]
        a, b = v["rows"][n1][d1], v["rows"][name][d]
        if a == b:
            self.app.notify("두 칸의 근무가 같아서 바꿀 내용이 없습니다.")
            self.draw()
            return
        self.apply_changes([(n1, d1, b), (name, d, a)])
        self.app.notify(f"{n1} {fmt_day(v['start'], d1)}({a}) ↔ {name} {fmt_day(v['start'], d)}({b}) 교환 완료. "
                        "점검 결과를 확인하세요.", "success")

    # ── 직접 입력 (간호사·기간·근무를 한 번에) ──
    def direct_entry(self):
        v = self.app.view
        if not v:
            messagebox.showwarning("근무표 없음", "먼저 근무표를 생성하거나 불러와 주세요.")
            return
        dlg = DirectEntryDialog(self, v)
        self.wait_window(dlg)
        if not dlg.result:
            return
        name, d1, d2, code, lock = dlg.result
        n = self.apply_changes([(name, d, code) for d in range(d1, d2 + 1)])
        if lock:
            v.setdefault("locks", set()).update((name, d) for d in range(d1, d2 + 1))
            self.mark_dirty()
            self.draw()
        st = v["start"]
        lock_txt = " (잠금)" if lock else ""
        self.app.notify(f"{name} · {fmt_day(st, d1)}~{fmt_day(st, d2)} → {code}({SHIFT_LABEL[code]}) "
                        f"{n}칸을 변경했습니다.{lock_txt}" if n else
                        f"이미 같은 근무라 바꾼 칸이 없습니다.{lock_txt}",
                        "success" if n or lock else "info")

    # ── 부족 인원 자동 채우기 ──
    def _issue_count(self, name, row):
        hist = (self.app.view.get("history") or {}).get(name, [])
        return len(row_issues(list(hist) + row, self.app.cfg))

    def auto_fill(self):
        v = self.app.view
        if not v:
            messagebox.showwarning("근무표 없음", "먼저 근무표를 생성하거나 불러와 주세요.")
            return
        cfg = self.app.cfg
        locks = v.get("locks", set())
        rows = {nm: list(r) for nm, r in v["rows"].items()}      # 복사본에서 계산
        nurses = {n["name"]: n for n in v["nurses"]}
        changes, missing = [], 0

        def count(d, s_, lv=None):
            """d일 s_ 근무의 현재 인원 (lv를 주면 그 등급만)"""
            return sum(1 for nm, r in rows.items()
                       if r[d] == s_ and (lv is None or nurses[nm]["level"] == lv))

        def pick(d, s_, lv=None):
            """d일 s_ 근무에 넣을 가장 알맞은 간호사 이름 (없으면 None)"""
            best = None
            for nm, n in nurses.items():
                if lv is not None and n["level"] != lv:
                    continue
                row = rows[nm]
                if (row[d] != "O" or (nm, d) in locks or (n["pref"] == "Day" and s_ != "D")
                        or not pref_allows(n["pref"], s_)):          # All 선호는 해당 근무만
                    continue
                work = sum(1 for x in row if x in WORK)
                if work >= cfg["max_work"] or (s_ == "N" and row.count("N") >= cfg["max_night"]
                                               and n["pref"] != "NightAll"):
                    continue
                before = self._issue_count(nm, row)
                row[d] = s_
                after = self._issue_count(nm, row)
                row[d] = "O"
                if after > before:
                    continue
                score = work + (row.count("N") * 3 if s_ == "N" else 0)
                if best is None or score < best[0]:
                    best = (score, nm)
            return best[1] if best else None

        for d in range(v["days"]):
            for s_ in ("N", "E", "D"):
                for lv in reversed(LEVELS):                       # 1) 등급 지정 인원 먼저
                    lv_need = cfg.get(f"lv_{s_}_{lv}", 0)
                    while count(d, s_, lv) < lv_need:
                        nm = pick(d, s_, lv)
                        if nm is None:
                            missing += lv_need - count(d, s_, lv)
                            break
                        rows[nm][d] = s_
                        changes.append((nm, d, s_))
                need = cfg["need_" + s_]                          # 2) 근무별 전체 최소 인원
                while count(d, s_) < need:
                    nm = pick(d, s_)
                    if nm is None:
                        missing += need - count(d, s_)
                        break
                    rows[nm][d] = s_
                    changes.append((nm, d, s_))
        if not changes:
            self.app.notify("채울 수 있는 부족 인원이 없습니다." if missing else "부족한 인원이 없습니다.",
                            "danger" if missing else "info")
            return
        self.apply_changes(changes)
        msg = f"부족 인원 {len(changes)}명을 채웠습니다."
        if missing:
            msg += f" 규칙상 채울 수 없는 {missing}명은 점검 결과에 남아 있습니다."
        self.app.notify(msg + " (Ctrl+Z로 되돌릴 수 있습니다)", "danger" if missing else "success")

    def show_stats(self):
        v = self.app.view
        if not v:
            messagebox.showwarning("근무표 없음", "먼저 근무표를 생성하거나 불러와 주세요.")
            return
        StatsDialog(self, v)

    def _goto_issue(self, _):
        sel = self.issue_tree.selection()
        it = self.issue_map.get(sel[0]) if sel else None
        if it and it["day"] is not None:
            self.main.xview_moveto(max(0.0, (it["day"] * CELL_W - 120) / self.total_w))

    # ── 인쇄용 HTML ──
    def export_html(self):
        v = self.app.view
        if not v:
            messagebox.showwarning("저장할 근무표 없음", "먼저 근무표를 생성하거나 불러와 주세요.")
            return
        start, days = v["start"], v["days"]
        end = start + timedelta(days=days - 1)
        path = filedialog.asksaveasfilename(
            defaultextension=".html", initialfile=f"간호사_근무표_{start:%Y%m%d}-{end:%Y%m%d}.html",
            filetypes=[("HTML (브라우저에서 인쇄)", "*.html")])
        if not path:
            return
        cfg, nurses, rows = self.app.cfg, v["nurses"], v["rows"]
        esc = html.escape
        dts = [start + timedelta(days=d) for d in range(days)]

        def cls(t):
            return "sun" if (t.weekday() == 6 or is_holiday(t)) else ("sat" if t.weekday() == 5 else "")

        h1 = "".join(f'<th class="{cls(t)}">{t.day}</th>' for t in dts)
        h2 = "".join(f'<th class="{cls(t)}">{WEEKDAYS[t.weekday()]}</th>' for t in dts)
        rest = [i for i, t in enumerate(dts) if is_rest_day(t)]
        body = []
        for n in nurses:
            row = rows[n["name"]]
            tds = "".join(f'<td style="background:{SHIFT_STYLE[s][0]};color:{SHIFT_STYLE[s][1]}">{s}</td>' for s in row)
            vals = [row.count("D"), row.count("E"), row.count("N"), row.count("O") + row.count("V"),
                    sum(1 for i in rest if row[i] in WORK), fatigue(row)]
            sums = "".join(f'<td class="sum">{x}</td>' for x in vals)
            body.append(f'<tr><td class="name">{esc(n["name"])}</td>'
                        f'<td class="lv">{esc(LEVEL_SHORT.get(n["level"], n["level"]))}</td>{tds}{sums}</tr>')
        foot = []
        for s_ in ("D", "E", "N"):
            need = cfg["need_" + s_]
            cells = ""
            for d in range(days):
                c = sum(1 for r in rows.values() if r[d] == s_)
                cells += f'<td class="{"ok" if c >= need else "bad"}">{c}</td>'
            foot.append(f'<tr class="foot"><td colspan="2" class="name">{s_} 인원 (최소 {need})</td>{cells}'
                        f'<td colspan="6"></td></tr>')
        issues = validate(rows, nurses, cfg, start, v.get("history"))
        summary = "규칙 점검: 이상 없음" if not issues else f"규칙 점검: {len(issues)}건 확인 필요"
        hosp = f"{self.app.hospital} " if self.app.hospital else ""
        title = f"{hosp}간호사 근무표 ({start:%Y-%m-%d} ~ {end:%Y-%m-%d})"
        legend = "".join(f'<span style="background:{SHIFT_STYLE[c][0]};color:{SHIFT_STYLE[c][1]}">{c} {SHIFT_LABEL[c]}</span>'
                         for c in "DENOV")
        css = ("@page{size:A4 landscape;margin:8mm}"
               "body{font-family:'Malgun Gothic',sans-serif;margin:16px;color:#2b2f3a}"
               "h1{font-size:18px;margin:0 0 4px}.meta{font-size:12px;color:#6b7280;margin-bottom:8px}"
               "table{border-collapse:collapse;width:100%;table-layout:auto}"
               "th,td{border:1px solid #cfd4e4;text-align:center;font-size:11px;padding:2px 0;min-width:19px}"
               "th{background:#eef0fd}.sat{color:#2563eb}.sun{color:#e5484d}"
               "td.name{text-align:left;padding:2px 6px;font-weight:bold;white-space:nowrap}"
               "td.lv{color:#6b7280;font-size:10px;padding:0 4px;white-space:nowrap}"
               "td.sum{background:#fafbff}.foot td{font-weight:bold}.ok{background:#e6f6ee;color:#2f9e6e}"
               ".bad{background:#fdecec;color:#e5484d}.legend span{display:inline-block;padding:1px 8px;"
               "margin-right:6px;font-size:11px;font-weight:bold}"
               "*{-webkit-print-color-adjust:exact;print-color-adjust:exact}"
               "@media print{.noprint{display:none}}")
        page = (f'<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><title>{esc(title)}</title>'
                f"<style>{css}</style></head><body>"
                f'<button class="noprint" onclick="window.print()">🖨 인쇄 (Ctrl+P)</button>'
                f"<h1>{esc(title)}</h1><div class=\"meta\">간호사 {len(nurses)}명 · 총 {days}일 · {summary}</div>"
                f'<div class="legend" style="margin-bottom:6px">{legend}</div>'
                f'<table><thead><tr><th rowspan="2">이름</th><th rowspan="2">등급</th>{h1}'
                f'<th rowspan="2">D</th><th rowspan="2">E</th><th rowspan="2">N</th><th rowspan="2">휴무</th>'
                f'<th rowspan="2">휴일</th><th rowspan="2">피로도</th></tr><tr>{h2}</tr></thead>'
                f'<tbody>{"".join(body)}{"".join(foot)}</tbody></table></body></html>')
        tmp = path + ".tmp"
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                f.write(page)
            os.replace(tmp, path)
        except OSError as e:
            try:
                os.remove(tmp)
            except OSError:
                pass
            messagebox.showerror("저장 실패", f"파일을 저장하지 못했습니다.\n\n{e}")
            return
        try:
            webbrowser.open(Path(path).resolve().as_uri())
        except Exception:
            pass
        self.app.notify("인쇄용 HTML을 저장하고 브라우저로 열었습니다. Ctrl+P 로 인쇄하거나 PDF로 저장하세요.", "success")

    # ── 엑셀 ──
    def save_excel(self):
        v = self.app.view
        if not v:
            messagebox.showwarning("저장할 근무표 없음", "먼저 근무표를 생성하거나 불러와 주세요.")
            return
        if not _ensure_openpyxl():
            messagebox.showerror("모듈 필요", "엑셀 저장에는 openpyxl 이 필요합니다.\n\npip install openpyxl")
            return
        from openpyxl import Workbook
        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.properties import PageSetupProperties
        start, days = v["start"], v["days"]
        end = start + timedelta(days=days - 1)
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialfile=f"간호사_근무표_{start:%Y%m%d}-{end:%Y%m%d}.xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return

        cfg, nurses, rows = self.app.cfg, v["nurses"], v["rows"]
        wb = Workbook()
        ws = wb.active
        ws.title = f"{start:%m.%d}~{end:%m.%d} 근무표"
        thin = Side(style="thin", color="D0D4E4")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        center = Alignment(horizontal="center", vertical="center")

        def fill(hex_):
            return PatternFill("solid", start_color=hex_.lstrip("#"), end_color=hex_.lstrip("#"))

        T = 1                                   # 제목 줄 수 (아래 표는 그만큼 내려감)
        hosp = f"{self.app.hospital} " if self.app.hospital else ""
        ws.cell(row=1, column=1, value=f"{hosp}간호사 근무표  ({start:%Y-%m-%d} ~ {end:%Y-%m-%d})").font = \
            Font(name=FF, bold=True, size=14)
        ws.row_dimensions[1].height = 24
        dts = [start + timedelta(days=d) for d in range(days)]
        heads = ["이름", "등급"] + [f"{t.month}/{t.day}" for t in dts] + ["D", "E", "N", "휴무", "휴일", "피로도"]
        wds = ["", ""] + [WEEKDAYS[t.weekday()] for t in dts] + [""] * 6
        rest_idx = [i_ for i_, t in enumerate(dts) if is_rest_day(t)]
        for c, (h, w_) in enumerate(zip(heads, wds), start=1):
            for r, val in ((T + 1, h), (T + 2, w_)):
                cell = ws.cell(row=r, column=c, value=val)
                cell.fill, cell.border, cell.alignment = fill(C["soft"]), border, center
                cell.font = Font(name=FF, bold=True)
                if 3 <= c < 3 + days:
                    t = dts[c - 3]
                    if t.weekday() == 6 or is_holiday(t):
                        cell.font = Font(name=FF, bold=True, color="E5484D")
                    elif t.weekday() == 5:
                        cell.font = Font(name=FF, bold=True, color="3B82F6")
        for i, n in enumerate(nurses):
            r = T + 3 + i
            row = rows[n["name"]]
            vals = [n["name"], LEVEL_LABEL.get(n["level"], n["level"])] + row + \
                   [row.count("D"), row.count("E"), row.count("N"),
                    row.count("O") + row.count("V"),
                    sum(1 for i_ in rest_idx if row[i_] in WORK), fatigue(row)]
            for c, val in enumerate(vals, start=1):
                cell = ws.cell(row=r, column=c, value=val)
                cell.border, cell.alignment = border, center
                cell.font = Font(name=FF)
                if 3 <= c < 3 + days:
                    bg, fg = SHIFT_STYLE[val]
                    cell.fill = fill(bg)
                    cell.font = Font(name=FF, bold=True, color=fg.lstrip("#"))
        base = T + 3 + len(nurses) + 1
        for k, s in enumerate(("D", "E", "N")):
            r = base + k
            need = cfg["need_" + s]
            lab = ws.cell(row=r, column=1, value=f"{s} 인원 (최소 {need})")
            lab.font, lab.fill, lab.border = Font(name=FF, bold=True), fill(C["soft"]), border
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            for d in range(days):
                cnt = sum(1 for rr in rows.values() if rr[d] == s)
                cell = ws.cell(row=r, column=3 + d, value=cnt)
                ok = cnt >= need
                cell.fill = fill(C["success_bg"] if ok else C["danger_bg"])
                cell.font = Font(name=FF, bold=True, color=(C["success"] if ok else C["danger"]).lstrip("#"))
                cell.alignment, cell.border = center, border
        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["B"].width = 18
        for d in range(days):
            ws.column_dimensions[get_column_letter(3 + d)].width = 5.8
        for k in range(6):
            ws.column_dimensions[get_column_letter(3 + days + k)].width = 7.5
        ws.freeze_panes = f"C{T + 3}"
        # 인쇄 설정: A4 가로, 한 페이지 너비에 맞춤, 머리글 줄 반복
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.print_title_rows = f"{T + 1}:{T + 2}"
        ws.page_margins.left = ws.page_margins.right = 0.3

        ws2 = wb.create_sheet("점검 결과")
        ws2.append(["구분", "대상", "내용"])
        for c in ws2[1]:
            c.font, c.fill = Font(name=FF, bold=True), fill(C["soft"])
        issues = validate(rows, nurses, cfg, start, v.get("history"))
        for it in issues:
            ws2.append([KIND_LABEL[it["kind"]], it["name"], it["text"]])
        if not issues:
            ws2.append(["이상 없음", "-", "모든 규칙과 최소 인원 기준을 충족합니다."])
        ws2.column_dimensions["A"].width = 14
        ws2.column_dimensions["B"].width = 14
        ws2.column_dimensions["C"].width = 70
        tmp_path = path + ".tmp.xlsx"
        try:
            wb.save(tmp_path)
            os.replace(tmp_path, path)
        except (OSError, PermissionError) as e:
            try:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
            except OSError:
                pass
            messagebox.showerror("저장 실패", f"파일을 저장하지 못했습니다.\n엑셀에서 같은 파일이 열려 있는지 확인하세요.\n\n{e}")
            return
        finally:
            try:
                wb.close()
            except Exception:
                pass
        self.app.notify("엑셀로 저장했습니다.", "success")
        messagebox.showinfo("완료", "엑셀 저장이 완료되었습니다.")


# ─────────────────────────────────────────────
#  간호사 관리 페이지
# ─────────────────────────────────────────────
class NursePage(BasePage):
    def __init__(self, master, app):
        super().__init__(master, app)
        page_header(self, "간호사 관리", "간호사를 등록하고 등급·근무 선호를 설정합니다. 명단은 DB(nurse_real.db)에 저장되고 nurse_data.xlsx 에도 백업됩니다.")
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=28, pady=(0, 24))

        form = make_card(body)
        form.pack(side="left", fill="y", padx=(0, 18))
        f = tk.Frame(form, bg=C["card"])
        f.pack(padx=24, pady=22)
        make_label(f, "간호사 정보", "head").pack(anchor="w", pady=(0, 10))
        self.name_var = tk.StringVar()
        self.level_var = tk.StringVar(value=LEVEL_LABEL["RN"])
        self.pref_var = tk.StringVar(value=PREF_LABEL["Mixed"])
        make_label(f, "이름", "field").pack(anchor="w")
        e = make_entry(f, self.name_var, 28)
        e.pack(fill="x", ipady=6, pady=(2, 10))
        e.bind("<Return>", lambda _: self.save())
        make_label(f, "등급", "field").pack(anchor="w")
        ttk.Combobox(f, values=[LEVEL_LABEL[x] for x in LEVELS], textvariable=self.level_var,
                     state="readonly", font=FONT_BODY).pack(fill="x", pady=(2, 10))
        make_label(f, "근무 선호", "field").pack(anchor="w")
        ttk.Combobox(f, values=[PREF_LABEL[x] for x in PREFS], textvariable=self.pref_var,
                     state="readonly", font=FONT_BODY).pack(fill="x", pady=(2, 14))
        make_btn(f, "추가 / 수정 저장", self.save).pack(fill="x")
        make_btn(f, "입력 초기화", self.clear, "ghost").pack(fill="x", pady=(8, 0))
        make_btn(f, "📥 엑셀에서 불러오기", self.import_excel, "ghost").pack(fill="x", pady=(8, 0))
        make_btn(f, "📤 다른 이름으로 내보내기", self.export_excel, "ghost").pack(fill="x", pady=(8, 0))
        tk.Label(f, text="💾 실행할 때는 DB(nurse_real.db)의 명단을 사용합니다.\n"
                         "명단을 바꿀 때마다 nurse_data.xlsx 에도\n백업 저장되며, DB가 비었거나 이상이 있을 때만\n"
                         "엑셀에서 자동 복구합니다.\n필요하면 '엑셀에서 불러오기'를 누르세요.\n\n"
                         "목록에서 간호사를 선택하면 값이 채워집니다.\n같은 이름으로 저장하면 수정되고,\n다른 이름이면 새로 추가됩니다.\n\n"
                         "· 주간 선호: 주간(D) 위주 배정\n· 저녁 선호: 저녁(E) 우선 배정\n· 야간 선호: 야간(N)을 우선 배정\n"
                         "· 주간 선호(All): 주간(D)만 100% 배정\n· 저녁 선호(All): 저녁(E)만 100% 배정\n"
                         "· 야간 선호(All): 야간(N)만 100% 배정\n"
                         "· 책임/주임간호사는 근무조마다\n  1명 이상 배치를 시도합니다.",
                 justify="left", fg=C["muted"], bg=C["card"], font=FONT_SMALL).pack(anchor="w", pady=(14, 0))

        right = tk.Frame(body, bg=C["bg"])
        right.pack(side="left", fill="both", expand=True)
        frame, self.tree = make_table(right, ("이름", "등급", "근무 선호", "연차 신청"),
                                      (160, 160, 120, 100), ["w", "center", "center", "center"])
        frame.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        bf = tk.Frame(right, bg=C["bg"])
        bf.pack(fill="x", pady=(12, 0))
        make_btn(bf, "🗑  삭제", self.delete, "danger").pack(side="left")
        self.count_lbl = tk.Label(bf, text="", fg=C["muted"], bg=C["bg"], font=FONT_SMALL)
        self.count_lbl.pack(side="right")

    def refresh(self):
        clear_tree(self.tree)
        leave_cnt = {}
        for nm, _ in self.app.leaves:
            leave_cnt[nm] = leave_cnt.get(nm, 0) + 1
        for i, n in enumerate(self.app.nurses):
            self.tree.insert("", "end", iid=n["name"], tags=("odd",) if i % 2 else (),
                             values=(n["name"], LEVEL_LABEL.get(n["level"], n["level"]),
                                     PREF_LABEL.get(n["pref"], n["pref"]),
                                     f"{leave_cnt.get(n['name'], 0)}일"))
        sen = sum(1 for n in self.app.nurses if n["level"] in SENIOR)
        self.count_lbl.config(text=f"총 {len(self.app.nurses)}명 (책임·주임 {sen}명)")

    def _on_select(self, _):
        sel = self.tree.selection()
        if not sel:
            return
        n = next((x for x in self.app.nurses if x["name"] == sel[0]), None)
        if n:
            self.name_var.set(n["name"])
            self.level_var.set(LEVEL_LABEL.get(n["level"], LEVEL_LABEL["RN"]))
            self.pref_var.set(PREF_LABEL.get(n["pref"], PREF_LABEL["Mixed"]))

    def clear(self):
        self.name_var.set("")
        self.level_var.set(LEVEL_LABEL["RN"])
        self.pref_var.set(PREF_LABEL["Mixed"])
        sel = self.tree.selection()
        if sel:
            self.tree.selection_remove(*sel)

    def save(self):
        name = self.name_var.get().strip()
        if not name:
            messagebox.showwarning("입력 확인", "이름을 입력해 주세요.")
            return
        if len(name) > 20:
            messagebox.showwarning("입력 확인", "이름은 20자 이내로 입력해 주세요.")
            return
        if "|" in name:
            messagebox.showwarning("입력 확인", "이름에는 '|' 문자를 사용할 수 없습니다.")
            return
        level = next(k for k, v in LEVEL_LABEL.items() if v == self.level_var.get())
        pref = next(k for k, v in PREF_LABEL.items() if v == self.pref_var.get())
        cur = next((x for x in self.app.nurses if x["name"] == name), None)
        if cur:
            cur["level"], cur["pref"] = level, pref
            n, msg = cur, f"{name} 간호사 정보를 수정했습니다."
        else:
            n = {"name": name, "level": level, "ward": "Ward", "pref": pref}
            self.app.nurses.append(n)
            msg = f"{name} 간호사를 추가했습니다."
        self.app.db.save(n)
        ok = self.app.save_nurse_excel()            # nurse_data.xlsx 에도 백업 저장
        self.refresh()
        self.clear()
        self.app.notify(msg + (" (nurse_data.xlsx 백업 완료)" if ok else
                               " (주의: 엑셀 백업 실패 — 상태 표시줄을 확인하세요)"),
                        "success" if ok else "danger")

    def delete(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("선택 필요", "삭제할 간호사를 선택해 주세요.")
            return
        name = sel[0]
        if not messagebox.askyesno("삭제 확인",
                                   f"{name} 간호사와 연차 신청 내역을 삭제할까요?\n(이미 저장된 근무표는 그대로 유지됩니다.)"):
            return
        self.app.db.delete(name)
        self.app.nurses = [n for n in self.app.nurses if n["name"] != name]
        self.app.leaves = self.app.db.load_leaves()
        ok = self.app.save_nurse_excel()            # nurse_data.xlsx 에도 백업 저장
        self.refresh()
        self.clear()
        self.app.notify(f"{name} 간호사를 삭제했습니다." +
                        (" (엑셀 백업 완료)" if ok else " (엑셀 백업 실패)"),
                        "danger" if ok else "warning")

    # ── 엑셀 불러오기 / 내보내기 ──
    def import_excel(self):
        path = filedialog.askopenfilename(
            title="간호사 명단 엑셀 불러오기", initialdir=os.path.dirname(NURSE_XLSX),
            initialfile="nurse_data.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        nurses, err = import_nurses_xlsx(path)
        if err:
            messagebox.showerror("불러오기 실패", err)
            return
        if not nurses:
            messagebox.showwarning("명단 없음", "파일에서 간호사 이름을 찾을 수 없습니다.\n"
                                   "첫 줄에 '이름 / 등급 / 근무 선호' 머리글이 있는지 확인해 주세요.")
            return
        ans = messagebox.askyesnocancel(
            "불러오기 방식", f"간호사 {len(nurses)}명을 찾았습니다.\n\n"
            "[예]  현재 명단을 이 파일 내용으로 교체\n"
            "        (파일에 없는 간호사와 그 연차는 삭제됩니다)\n"
            "[아니오]  현재 명단에 추가 (같은 이름은 정보 덮어쓰기)\n"
            "[취소]  불러오지 않음")
        if ans is None:
            return
        db = self.app.db
        if ans:
            db.replace_nurses(nurses)
        else:
            for n in nurses:
                cur = next((x for x in self.app.nurses if x["name"] == n["name"]), None)
                if cur:
                    n["ward"] = cur["ward"]
                db.save(n)
        self.app.nurses = db.load()
        self.app.leaves = db.load_leaves()
        ok = self.app.save_nurse_excel()
        self.refresh()
        self.clear()
        self.app.notify(f"엑셀에서 간호사 {len(nurses)}명을 불러왔습니다." +
                        (" (백업 완료)" if ok else " (백업 실패)"),
                        "success" if ok else "danger")

    def export_excel(self):
        if not self.app.nurses:
            messagebox.showwarning("명단 없음", "내보낼 간호사가 없습니다.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="nurse_data.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        ok, err = export_nurses_xlsx(self.app.nurses, path)
        if ok:
            self.app.notify("간호사 명단을 엑셀로 내보냈습니다.", "success")
        else:
            messagebox.showerror("저장 실패", f"파일을 저장하지 못했습니다.\n\n{err}")


# ─────────────────────────────────────────────
#  연차 신청 페이지
# ─────────────────────────────────────────────
class LeavePage(BasePage):
    def __init__(self, master, app):
        super().__init__(master, app)
        page_header(self, "연차 신청", "등록한 연차는 근무표 생성 시 해당 날짜에 'V(연차)'로 자동 반영됩니다.")
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=28, pady=(0, 24))

        form = make_card(body)
        form.pack(side="left", fill="y", padx=(0, 18))
        f = tk.Frame(form, bg=C["card"])
        f.pack(padx=24, pady=22)
        make_label(f, "연차 등록", "head").pack(anchor="w", pady=(0, 10))
        self.nurse_var = tk.StringVar()
        self.start_var = tk.StringVar(value=date.today().isoformat())
        self.end_var = tk.StringVar(value=date.today().isoformat())
        make_label(f, "간호사", "field").pack(anchor="w")
        self.nurse_cb = ttk.Combobox(f, textvariable=self.nurse_var, state="readonly",
                                     font=FONT_BODY, width=26)
        self.nurse_cb.pack(fill="x", pady=(2, 10))
        make_label(f, "시작일 (YYYY-MM-DD)", "field").pack(anchor="w")
        make_entry(f, self.start_var, 28).pack(fill="x", ipady=6, pady=(2, 10))
        make_label(f, "종료일 (YYYY-MM-DD)", "field").pack(anchor="w")
        e = make_entry(f, self.end_var, 28)
        e.pack(fill="x", ipady=6, pady=(2, 14))
        e.bind("<Return>", lambda _: self.add())
        make_btn(f, "연차 등록", self.add).pack(fill="x")
        tk.Label(f, text="하루만 쓰려면 시작일과 종료일을\n같게 입력하세요. (최대 62일)\n\n"
                         "💡 연차가 아닌 '희망 휴무·고정 근무'는\n근무표에서 칸을 잠그면 됩니다.",
                 justify="left", fg=C["muted"], bg=C["card"], font=FONT_SMALL).pack(anchor="w", pady=(12, 0))

        right = tk.Frame(body, bg=C["bg"])
        right.pack(side="left", fill="both", expand=True)
        top = tk.Frame(right, bg=C["bg"])
        top.pack(fill="x", pady=(0, 10))
        tk.Label(top, text="간호사 필터", fg=C["muted"], bg=C["bg"], font=FONT_SMALL).pack(side="left")
        self.filter_var = tk.StringVar(value="전체")
        self.filter_cb = ttk.Combobox(top, textvariable=self.filter_var, state="readonly",
                                      font=FONT_BODY, width=18)
        self.filter_cb.pack(side="left", padx=8)
        self.filter_cb.bind("<<ComboboxSelected>>", lambda _: self.refresh_table())
        frame, self.tree = make_table(right, ("날짜", "요일", "간호사"), (160, 80, 200),
                                      ["center", "center", "w"], selectmode="extended")
        frame.pack(fill="both", expand=True)
        bf = tk.Frame(right, bg=C["bg"])
        bf.pack(fill="x", pady=(12, 0))
        make_btn(bf, "🗑  선택 삭제", self.delete, "danger").pack(side="left")
        tk.Label(bf, text="여러 줄을 Ctrl/Shift 로 선택할 수 있습니다", fg=C["muted"], bg=C["bg"],
                 font=FONT_SMALL).pack(side="left", padx=12)
        self.count_lbl = tk.Label(bf, text="", fg=C["muted"], bg=C["bg"], font=FONT_SMALL)
        self.count_lbl.pack(side="right")

    def refresh(self):
        names = [n["name"] for n in self.app.nurses]
        self.nurse_cb["values"] = names
        if self.nurse_var.get() not in names:
            self.nurse_var.set(names[0] if names else "")
        self.filter_cb["values"] = ["전체"] + names
        if self.filter_var.get() not in self.filter_cb["values"]:
            self.filter_var.set("전체")
        self.refresh_table()

    def refresh_table(self):
        clear_tree(self.tree)
        flt = self.filter_var.get()
        n = 0
        for nm, ds in self.app.leaves:
            if flt != "전체" and nm != flt:
                continue
            try:
                wd = WEEKDAYS[parse_date(ds).weekday()]
            except ValueError:
                wd = "-"
            self.tree.insert("", "end", iid=f"{nm}|{ds}", tags=("odd",) if n % 2 else (),
                             values=(ds, wd, nm))
            n += 1
        self.count_lbl.config(text=f"{n}건 표시 / 전체 {len(self.app.leaves)}건")

    def add(self):
        name = self.nurse_var.get()
        if not name:
            messagebox.showwarning("간호사 없음", "먼저 '간호사 관리'에서 간호사를 등록해 주세요.")
            return
        try:
            s, e = parse_date(self.start_var.get()), parse_date(self.end_var.get())
        except ValueError:
            messagebox.showerror("입력 오류", "날짜는 YYYY-MM-DD 형식으로 입력해 주세요.\n(예: 2026-10-12)")
            return
        if e < s:
            messagebox.showerror("입력 오류", "종료일이 시작일보다 빠릅니다.")
            return
        if (e - s).days > 61:
            messagebox.showerror("입력 오류", "한 번에 최대 62일까지 등록할 수 있습니다.")
            return
        items = [(name, (s + timedelta(days=i)).isoformat()) for i in range((e - s).days + 1)]
        self.app.db.add_leaves(items)
        self.app.leaves = self.app.db.load_leaves()
        self.refresh_table()
        self.app.notify(f"{name} 간호사의 연차 {len(items)}일을 등록했습니다.", "success")

    def delete(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("선택 필요", "삭제할 연차를 선택해 주세요.")
            return
        if not messagebox.askyesno("삭제 확인", f"선택한 연차 {len(sel)}건을 삭제할까요?"):
            return
        self.app.db.delete_leaves([tuple(iid.split("|", 1)) for iid in sel])
        self.app.leaves = self.app.db.load_leaves()
        self.refresh_table()
        self.app.notify(f"연차 {len(sel)}건을 삭제했습니다.", "danger")


# ─────────────────────────────────────────────
#  설정 페이지
# ─────────────────────────────────────────────
class SettingsPage(BasePage):
    FIELDS = [
        ("need_D", "주간(D) 최소 인원", "명", 0, 30),
        ("need_E", "저녁(E) 최소 인원", "명", 0, 30),
        ("need_N", "야간(N) 최소 인원", "명", 0, 30),
        ("max_consec", "최대 연속 근무일", "일", 1, 14),
        ("max_night_streak", "최대 연속 야간", "일", 1, 7),
        ("max_night", "월 최대 야간 횟수", "회", 0, 31),
        ("min_work", "월 최소 근무일", "일", 0, 31),
        ("max_work", "월 최대 근무일", "일", 1, 31),
        ("attempts", "생성 시도 횟수", "회", 1, 200),
    ]

    def __init__(self, master, app):
        super().__init__(master, app)
        page_header(self, "설정", "병동 최소 인원과 근무 규칙을 조정합니다. 근무표 생성과 규칙 점검에 모두 적용됩니다.")
        card = make_card(self)
        card.pack(fill="x", padx=28)
        f = tk.Frame(card, bg=C["card"])
        f.pack(padx=28, pady=24, fill="x")
        self.vars = {}
        for i, (key, label, unit, lo, hi) in enumerate(self.FIELDS):
            r, c = divmod(i, 2)
            cell = tk.Frame(f, bg=C["card"])
            cell.grid(row=r, column=c, sticky="w", padx=(0, 60), pady=8)
            make_label(cell, f"{label} ({unit})", "field").pack(anchor="w")
            var = tk.StringVar()
            ttk.Spinbox(cell, from_=lo, to=hi, width=10, textvariable=var,
                        font=FONT_BODY).pack(anchor="w", pady=(2, 0))
            self.vars[key] = (var, lo, hi, label)
        hf = tk.Frame(card, bg=C["card"])
        hf.pack(fill="x", padx=28, pady=(22, 0), before=f)
        make_label(hf, "병원 이름", "field").pack(anchor="w")
        self.hospital_var = tk.StringVar()
        make_entry(hf, self.hospital_var, 40).pack(anchor="w", ipady=5, pady=(2, 0))
        make_label(hf, "창 제목, 왼쪽 메뉴, 엑셀·인쇄 파일 제목에 표시됩니다.", "muted").pack(anchor="w", pady=(4, 0))
        make_label(hf, "추가 휴일 (YYYY-MM-DD, 쉼표로 구분)", "field").pack(anchor="w", pady=(14, 0))
        self.holiday_var = tk.StringVar()
        make_entry(hf, self.holiday_var, 70).pack(anchor="w", ipady=5, pady=(2, 0))
        hl = make_label(hf, "신정·삼일절·어린이날·현충일·광복절·개천절·한글날·성탄절은 자동으로 휴일 표시됩니다. "
                            "설날·추석·부처님오신날·대체공휴일 등은 여기에 입력하세요. "
                            "(근무표 머리글이 빨간색으로 표시되고 '휴일' 근무 횟수에 반영됩니다)", "muted")
        hl.config(wraplength=820, justify="left")
        hl.pack(anchor="w", pady=(4, 0))
        self.senior_var = tk.IntVar()
        ttk.Checkbutton(f, text="2명 이상 근무조에 책임·주임간호사 1명 이상 배치 시도",
                        variable=self.senior_var, style="App.TCheckbutton").grid(
            row=len(self.FIELDS) // 2 + 1, column=0, columnspan=2, sticky="w", pady=(12, 0))

        # 근무별 등급별 최소 인원 (0이면 해당 등급이 없어도 됨)
        lf = tk.Frame(card, bg=C["card"])
        lf.pack(fill="x", padx=28, pady=(18, 0))
        tk.Frame(lf, bg=C["border"], height=1).pack(fill="x", pady=(0, 14))
        make_label(lf, "근무별 등급별 최소 인원", "head").pack(anchor="w")
        make_label(lf, "0으로 두면 해당 등급이 없어도 됩니다. 등급별 인원의 합은 위의 근무별 최소 인원을 넘을 수 없습니다.",
                   "muted").pack(anchor="w", pady=(2, 8))
        grid = tk.Frame(lf, bg=C["card"])
        grid.pack(anchor="w")
        for c, lv in enumerate(LEVELS, start=1):
            tk.Label(grid, text=LEVEL_LABEL[lv], font=FONT_SMALL, fg=C["muted"], bg=C["card"]
                     ).grid(row=0, column=c, padx=(0, 22), pady=(0, 4), sticky="w")
        for r, s_ in enumerate(("D", "E", "N"), start=1):
            tk.Label(grid, text=f"{SHIFT_LABEL[s_]}({s_})", font=FONT_BOLD, fg=C["text"], bg=C["card"]
                     ).grid(row=r, column=0, padx=(0, 22), pady=4, sticky="w")
            for c, lv in enumerate(LEVELS, start=1):
                var = tk.StringVar()
                ttk.Spinbox(grid, from_=0, to=30, width=8, textvariable=var, font=FONT_BODY
                            ).grid(row=r, column=c, padx=(0, 22), pady=4, sticky="w")
                self.vars[f"lv_{s_}_{lv}"] = (var, 0, 30, f"{SHIFT_LABEL[s_]}({s_}) {LEVEL_LABEL[lv]}")

        bf = tk.Frame(card, bg=C["card"])
        bf.pack(fill="x", padx=28, pady=(18, 22))
        make_btn(bf, "설정 저장", self.save).pack(side="left")
        make_btn(bf, "기본값 복원", self.reset, "ghost").pack(side="left", padx=8)
        make_btn(bf, "📂 백업 폴더 열기", self.open_backup_dir, "ghost").pack(side="right")
        make_btn(bf, "💾 DB 지금 백업", self.backup_now, "ghost").pack(side="right", padx=(0, 8))

        self.calc = tk.Label(self, text="", justify="left", fg=C["text"], bg=C["soft"],
                             font=FONT_BODY, padx=18, pady=14, anchor="w")
        self.calc.pack(fill="x", padx=28, pady=(16, 0))

    def load_values(self, cfg):
        for key, (var, *_rest) in self.vars.items():
            var.set(str(cfg.get(key, DEFAULTS.get(key, 0))))
        self.senior_var.set(cfg["senior"])

    def refresh(self):
        self.load_values(self.app.cfg)
        self.hospital_var.set(self.app.hospital)
        self.holiday_var.set(self.app.db.get_text("holidays", ""))
        self.update_calc()

    def update_calc(self):
        cfg, n = self.app.cfg, len(self.app.nurses)
        need = cfg["need_D"] + cfg["need_E"] + cfg["need_N"]
        lack = math.ceil(need * 30 / cfg["max_work"]) if cfg["max_work"] else 0
        ok = "충분합니다." if n >= lack else f"{lack - n}명 부족합니다."
        txt = (f"📐 현재 설정으로 하루 {need}명이 근무해야 하고, 한 달(30일 기준) {need * 30}회 근무가 필요합니다.\n"
               f"    월 최대 {cfg['max_work']}일 근무 기준으로 최소 {lack}명의 간호사가 필요합니다. "
               f"(등록 {n}명 → {ok})")
        # 등급별 최소 인원 대비 등록 인원 안내
        warn = []
        for lv in LEVELS:
            lv_cnt = sum(1 for x in self.app.nurses if x["level"] == lv)
            need_lv = max(cfg.get(f"lv_{s_}_{lv}", 0) for s_ in "DEN")
            if need_lv and lv_cnt < need_lv:
                warn.append(f"{LEVEL_LABEL[lv]} 등록 {lv_cnt}명 < 근무별 최소 {need_lv}명")
        if warn:
            txt += "\n⚠ 등급별 인원이 부족합니다: " + " / ".join(warn)
        self.calc.config(text=txt)

    def _read(self):
        cfg = {}
        for key, (var, lo, hi, label) in self.vars.items():
            try:
                val = int(var.get())
            except ValueError:
                messagebox.showerror("입력 오류", f"'{label}'은(는) 숫자로 입력해 주세요.")
                return None
            if not lo <= val <= hi:
                messagebox.showerror("입력 오류", f"'{label}'은(는) {lo}~{hi} 사이로 입력해 주세요.")
                return None
            cfg[key] = val
        cfg["senior"] = int(self.senior_var.get())
        if cfg["min_work"] > cfg["max_work"]:
            messagebox.showerror("입력 오류", "월 최소 근무일이 최대 근무일보다 클 수 없습니다.")
            return None
        for s_ in ("D", "E", "N"):          # 등급별 인원의 합이 근무별 최소 인원을 넘으면 안 됨
            total = sum(cfg[f"lv_{s_}_{lv}"] for lv in LEVELS)
            if total > cfg["need_" + s_]:
                messagebox.showerror("입력 오류",
                                     f"{SHIFT_LABEL[s_]}({s_}) 등급별 최소 인원의 합({total}명)이 "
                                     f"{SHIFT_LABEL[s_]} 최소 인원({cfg['need_' + s_]}명)보다 큽니다.\n"
                                     "근무별 최소 인원을 늘리거나 등급별 인원을 줄여 주세요.")
                return None
        return cfg

    def save(self):
        cfg = self._read()
        if not cfg:
            return
        name = self.hospital_var.get().strip()
        if len(name) > 30:
            messagebox.showerror("입력 오류", "병원 이름은 30자 이내로 입력해 주세요.")
            return
        holidays, bad = parse_holidays(self.holiday_var.get())
        if bad:
            messagebox.showerror("입력 오류", "추가 휴일의 날짜 형식이 올바르지 않습니다.\n"
                                 f"(YYYY-MM-DD, 쉼표로 구분)\n\n확인할 항목: {', '.join(bad[:5])}")
            return
        self.app.hospital = name
        self.app.db.set_text("hospital_name", name)
        self.app.apply_hospital()
        self.app.db.set_text("holidays", ", ".join(sorted(d.isoformat() for d in holidays)))
        EXTRA_HOLIDAYS.clear()
        EXTRA_HOLIDAYS.update(holidays)
        self.holiday_var.set(self.app.db.get_text("holidays", ""))
        self.app.cfg = cfg
        self.app.db.save_settings(cfg)
        self.update_calc()
        self.app.pages["근무표"].draw()
        self.app.notify("설정을 저장했습니다. 현재 근무표의 점검 결과와 휴일 표시에도 반영되었습니다.", "success")

    def reset(self):
        self.load_values(DEFAULTS)

    def backup_now(self):
        try:
            path = self.app.db.backup()
        except (sqlite3.Error, OSError) as e:
            messagebox.showerror("백업 실패", f"DB를 백업하지 못했습니다.\n\n{e}")
            return
        self.app.notify(f"DB를 백업했습니다. ({os.path.basename(path)}, 최근 14개 보관)", "success")

    def open_backup_dir(self):
        if not open_folder(BACKUP_DIR):
            messagebox.showinfo("백업 폴더", f"백업 폴더 위치:\n{BACKUP_DIR}")


# ─────────────────────────────────────────────
#  라이선스 페이지
# ─────────────────────────────────────────────
class LicensePage(BasePage):
    def __init__(self, master, app):
        super().__init__(master, app)
        page_header(self, "라이선스", "사용 기간과 컴퓨터 정보를 확인하고, 라이선스 키를 입력합니다.")
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="x", padx=28)

        card = make_card(body)
        card.pack(fill="x")
        f = tk.Frame(card, bg=C["card"])
        f.pack(fill="x", padx=28, pady=22)
        self.state_lbl = tk.Label(f, text="", font=(FF, 17, "bold"), bg=C["card"], anchor="w")
        self.state_lbl.pack(fill="x")
        self.detail_lbl = tk.Label(f, text="", font=FONT_BODY, fg=C["text"], bg=C["card"], anchor="w")
        self.detail_lbl.pack(fill="x", pady=(4, 14))
        tk.Frame(f, bg=C["border"], height=1).pack(fill="x", pady=(0, 14))
        make_label(f, "이 컴퓨터의 ID (구매·갱신할 때 판매자에게 알려 주세요)", "field").pack(anchor="w")
        row = tk.Frame(f, bg=C["card"])
        row.pack(fill="x", pady=(2, 0))
        self.mid = self.app.license.machine_id()
        e = make_entry(row, width=28)
        e.insert(0, self.mid)
        e.config(state="readonly", readonlybackground="#ffffff", font=("Consolas", 12))
        e.pack(side="left", ipady=5)
        make_btn(row, "복사", self._copy, "ghost").pack(side="left", padx=(8, 0))

        card2 = make_card(body)
        card2.pack(fill="x", pady=(16, 0))
        g = tk.Frame(card2, bg=C["card"])
        g.pack(fill="x", padx=28, pady=22)
        make_label(g, "라이선스 키 입력 / 갱신", "head").pack(anchor="w")
        make_label(g, "새 키를 입력하면 기존 기간 뒤에 이어서 적용됩니다. (갱신 키는 기존 만료일부터 시작하도록 발급됩니다)",
                   "muted").pack(anchor="w", pady=(2, 8))
        r2 = tk.Frame(g, bg=C["card"])
        r2.pack(fill="x")
        self.key_var = tk.StringVar()
        ke = make_entry(r2, self.key_var, 60)
        ke.pack(side="left", fill="x", expand=True, ipady=7)
        ke.bind("<Return>", lambda _: self.activate())
        make_btn(r2, "인증", self.activate).pack(side="left", padx=(8, 0))
        tk.Label(g, text=f"💡 구매·갱신 문의:  📞 {LICENSE_CONTACT}", font=FONT_SMALL, fg=C["muted"],
                 bg=C["card"]).pack(anchor="w", pady=(12, 0))

    def refresh(self):
        st = self.app.update_license_label()
        title, detail, color, _ = describe_license(st)
        self.state_lbl.config(text=title, fg=color)
        self.detail_lbl.config(text=detail)

    def _copy(self):
        self.clipboard_clear()
        self.clipboard_append(self.mid)
        self.app.notify("컴퓨터 ID를 복사했습니다.", "success")

    def activate(self):
        ok, info = self.app.license.activate(self.key_var.get())
        if not ok:
            messagebox.showerror("인증 실패", info)
            return
        self.key_var.set("")
        self.refresh()
        self.app.notify(f"{info['name']}이(가) 적용되었습니다.", "success")
        messagebox.showinfo("인증 성공", f"✅ {info['name']}이(가) 적용되었습니다.")


# ─────────────────────────────────────────────
#  메인 앱
# ─────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()           # 라이선스 확인이 끝날 때까지 창이 깜박이지 않도록 처음부터 숨김
        self.title("🏥 병원 간호사 근무표 시스템")
        self.geometry("1500x900")
        self.minsize(1180, 700)
        self.configure(bg=C["bg"])
        for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            try:
                tkfont.nametofont(name).configure(family=FF, size=10)
            except tk.TclError:
                pass
        init_styles()

        self.db, self.db_problem = self.open_db()      # DB를 열고 이상 여부를 점검 (정상이면 "")
        self.db.auto_backup()                          # 오늘 백업이 없으면 하루 한 번 자동 백업
        self.license = LicenseSystem(db=self.db)
        self.nurses = self.db.load()                   # 명단은 DB 우선
        self.leaves = self.db.load_leaves()
        self.cfg = self.db.load_settings()
        self.hospital = self.db.get_text("hospital_name", "")
        found, _bad = parse_holidays(self.db.get_text("holidays", ""))
        EXTRA_HOLIDAYS.clear()
        EXTRA_HOLIDAYS.update(found)                   # 설정에서 추가한 휴일
        self.startup_msg, self.startup_kind = self.load_nurse_excel_at_start()
        self.view = None          # 현재 화면의 근무표 {start, days, nurses, rows, history, locks, saved}

        self.status = tk.Label(self, text="", anchor="w", bg=C["card"], fg=C["muted"],
                               font=FONT_SMALL, padx=16, pady=6,
                               highlightthickness=1, highlightbackground=C["border"])
        self.status.pack(side="bottom", fill="x")
        self._notify_job = None

        self.sidebar = Sidebar(self, self._switch)
        self.sidebar.pack(side="left", fill="y")
        tk.Frame(self, bg=C["border"], width=1).pack(side="left", fill="y")
        self.content = tk.Frame(self, bg=C["bg"])
        self.content.pack(side="left", fill="both", expand=True)

        self.pages = {
            "근무표": SchedulePage(self.content, self),
            "간호사 관리": NursePage(self.content, self),
            "연차 신청": LeavePage(self.content, self),
            "설정": SettingsPage(self.content, self),
            "라이선스": LicensePage(self.content, self),
        }
        self._current = None
        self.apply_hospital()
        self.update_license_label()
        self.sidebar.select("근무표" if self.nurses else "간호사 관리")

        for i, (_, name) in enumerate(Sidebar.ITEMS, start=1):
            self.bind(f"<Control-Key-{i}>", lambda e, n=name: self.sidebar.select(n))
        self.bind("<Control-s>", lambda e: self.pages["근무표"].save())
        self.bind("<Control-p>", lambda e: self.pages["근무표"].export_html())
        self.bind("<Control-z>", lambda e: self._edit_key(self.pages["근무표"].undo))
        self.bind("<Control-y>", lambda e: self._edit_key(self.pages["근무표"].redo))
        self.bind("<Escape>", lambda e: self.pages["근무표"].cancel_swap_mode())
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        if self.startup_msg:
            self.notify(self.startup_msg, self.startup_kind)
        else:
            self.notify("준비 완료 — 근무표 칸을 클릭하면 근무를 바꾸거나 잠글 수 있고, Ctrl+S 로 저장합니다.")

    def _edit_key(self, action):
        """입력칸에 글자를 쓰는 중이 아닐 때만 근무표 편집 단축키를 실행"""
        if self._current != "근무표":
            return
        try:
            w = self.focus_get()
        except (KeyError, tk.TclError):      # 콤보박스 목록이 열려 있을 때 focus_get 이 KeyError 를 낼 수 있음
            w = None
        if not isinstance(w, (tk.Entry, ttk.Entry, ttk.Spinbox)):
            action()

    # ── DB 열기 / 점검 ──
    def open_db(self):
        """nurse_real.db 를 열고 상태를 점검한다 → (DB, 이상 사유 또는 "")
        · 파일이 손상되어 열 수 없으면 손상 파일을 백업(.broken_날짜)으로 옮기고 새 DB를 만든다.
        · 간호사 명단에 잘못된 값이 있으면 사유만 돌려주고, 엑셀 복구는 load_nurse_excel_at_start 가 처리한다."""
        try:
            db = DB()
        except sqlite3.Error as e:
            return self._rebuild_db(None, f"DB 파일이 손상되어 열 수 없습니다 ({e})")
        kind, reason = db.check()
        if kind == "file":
            return self._rebuild_db(db, reason)
        return db, reason

    def _rebuild_db(self, db, reason):
        """손상된 DB 파일을 백업으로 옮기고 새 DB를 만든다 → (새 DB, 안내 문구)"""
        if db is not None:
            try:
                db.conn.close()
            except sqlite3.Error:
                pass
        backup = f"{DB_FILE}.broken_{datetime.now():%Y%m%d_%H%M%S}"
        try:
            os.replace(DB_FILE, backup)
            note = f"{reason} → 새 DB를 만들었습니다 (손상 파일 백업: {os.path.basename(backup)}; 자동 백업은 database/backup 폴더 확인)"
        except OSError:
            note = f"{reason} → 새 DB를 만들었습니다"
        return DB(), note

    # ── 간호사 명단 엑셀 (nurse_data.xlsx) ──
    def load_nurse_excel_at_start(self):
        """시작할 때 간호사 명단은 DB(nurse_real.db)를 우선 사용한다.
        nurse_data.xlsx 는 DB가 비었거나 이상이 있을 때만 읽어서 복구한다.
        (평소에 엑셀 내용이 필요하면 '간호사 관리 > 엑셀에서 불러오기' 사용)
        → (알림 문구, 종류)"""
        problem = self.db_problem
        if self.nurses and not problem:
            # 정상: 엑셀은 읽지 않는다. 백업용 엑셀이 없을 때만 DB 명단으로 새로 만든다.
            if not os.path.exists(NURSE_XLSX):
                ok, err = export_nurses_xlsx(self.nurses)
                if not ok:
                    return f"nurse_data.xlsx 저장 실패: {err}", "danger"
            return "", "info"

        # DB가 비었거나 이상이 있는 경우 → 엑셀에서 복구 시도
        reason = problem or "DB에 간호사 명단이 없어"
        if os.path.exists(NURSE_XLSX):
            nurses, err = import_nurses_xlsx(NURSE_XLSX)
            if err:        # 읽기 실패 시 원본 파일을 덮어쓰지 않도록 그대로 둔다
                return f"{reason}. nurse_data.xlsx로 복구하려 했지만 읽지 못했습니다. ({err.splitlines()[0]})", "danger"
            if nurses:
                self.db.replace_nurses(nurses)
                self.nurses = self.db.load()
                self.leaves = self.db.load_leaves()
                return f"{reason} → nurse_data.xlsx에서 간호사 {len(nurses)}명을 불러왔습니다.", "success"
        if problem:
            return f"{problem} (복구할 nurse_data.xlsx 명단이 없습니다)", "danger"
        return "", "info"

    def save_nurse_excel(self):
        """현재 간호사 명단을 nurse_data.xlsx 에 백업 저장 (명단이 바뀔 때마다 호출)"""
        ok, err = export_nurses_xlsx(self.nurses)
        if not ok:
            self.notify(f"nurse_data.xlsx 저장 실패: {err}  (엑셀에서 파일이 열려 있으면 닫아 주세요)", "danger")
        return ok

    def apply_hospital(self):
        """병원 이름을 창 제목과 사이드바에 반영"""
        name = self.hospital
        self.title(f"🏥 {name} 간호사 근무표 시스템" if name else "🏥 병원 간호사 근무표 시스템")
        self.sidebar.sub_lbl.config(text=name or "간호사 근무표")

    # ── 라이선스 ──
    def update_license_label(self):
        st = self.license.status()
        desc = describe_license(st)
        self.sidebar.lic_lbl.config(text=desc[3], fg=desc[2])
        return st

    def run_license_gate(self):
        """시작할 때 라이선스를 확인한다. 통과하면 True"""
        ok = check_license_and_continue(self, self.license)
        if ok:
            self.update_license_label()
        return ok

    def schedule_license_check(self):
        self.after(30 * 60 * 1000, self._license_tick)

    def _license_tick(self):
        """사용 중에 기간이 끝나는 경우를 대비해 30분마다 다시 확인"""
        if self.license.status()["state"] in ("licensed", "trial"):
            self.update_license_label()
        else:
            v = self.view
            if v and not v["saved"]:                      # 작업 중인 근무표는 먼저 저장
                try:
                    self.db.save_schedule(v["start"], v["days"], schedule_payload(v))
                    v["saved"] = True
                except (sqlite3.Error, ValueError, OSError):
                    pass                                  # 저장에 실패해도 라이선스 확인 절차는 계속 진행
            if not check_license_and_continue(self, self.license):
                self.db.conn.close()
                self.destroy()
                return
            self.update_license_label()
        self.schedule_license_check()

    def default_start(self):
        """시작일 기본값: 프로그램을 실행한 날짜(오늘)"""
        return date.today()

    def open_readme(self):
        """프로그램 폴더의 사용법.txt 파일을 읽어 사용법 창으로 표시합니다.

        사용법.txt는 Windows 메모장에서도 글자가 깨지지 않도록
        UTF-8(BOM 포함) 형식으로 저장하는 것을 권장합니다.
        """
        readme_path = os.path.join(BASE_DIR, "사용법.txt")

        if not os.path.exists(readme_path):
            messagebox.showerror(
                "사용법",
                "사용법.txt 파일을 찾을 수 없습니다.\n"
                "프로그램과 같은 폴더에 사용법.txt 파일을 넣어 주세요.\n\n"
                f"확인한 경로:\n{readme_path}",
                parent=self
            )
            return

        try:
            # UTF-8 BOM이 있어도 자동으로 제거하여 읽습니다.
            with open(readme_path, "r", encoding="utf-8-sig") as f:
                content = f.read()
        except UnicodeDecodeError:
            try:
                with open(readme_path, "r", encoding="cp949") as f:
                    content = f.read()
            except Exception as e:
                messagebox.showerror(
                    "사용법",
                    "사용법.txt 파일을 읽을 수 없습니다.\n"
                    "파일 인코딩을 UTF-8로 저장해 주세요.\n\n"
                    f"{e}",
                    parent=self
                )
                return
        except Exception as e:
            messagebox.showerror("사용법", f"사용법.txt 파일을 읽을 수 없습니다.\n\n{e}", parent=self)
            return

        win = tk.Toplevel(self)
        win.title("📖 사용법")
        win.configure(bg=C["bg"])
        win.geometry("980x720")
        win.transient(self)

        header = make_card(win)
        header.pack(fill="x", padx=18, pady=(18, 12))
        tk.Label(header, text="📖 사용법", bg=C["card"], fg=C["text"],
                 font=(FF, 15, "bold")).pack(anchor="w", padx=20, pady=14)

        body = tk.Frame(win, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=18, pady=(0, 18))

        text = tk.Text(
            body, wrap="word", bg=C["card"], fg=C["text"],
            insertbackground=C["accent"], relief="flat", bd=0,
            font=(FF, 10), padx=20, pady=18
        )
        vsb = ttk.Scrollbar(body, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        text.pack(side="left", fill="both", expand=True)

        text.insert("1.0", content)
        text.configure(state="disabled")

        btns = tk.Frame(win, bg=C["bg"])
        btns.pack(fill="x", padx=18, pady=(0, 18))
        make_btn(btns, "닫기", win.destroy, "ghost").pack(side="right")

        win.lift()
        win.focus_set()
        safe_grab(win)

    def notify(self, msg, kind="info"):
        color = {"info": C["muted"], "success": C["success"], "danger": C["danger"],
                 "warning": C["warning"]}.get(kind, C["muted"])
        self.status.config(text=f"  {msg}", fg=color)
        if self._notify_job:
            self.after_cancel(self._notify_job)
        self._notify_job = self.after(6000, lambda: self.status.config(text=""))

    def _switch(self, name):
        if self._current:
            self.pages[self._current].pack_forget()
        self._current = name
        self.pages[name].pack(fill="both", expand=True)
        self.pages[name].refresh()

    def on_close(self):
        if self.view and not self.view["saved"]:
            ans = messagebox.askyesnocancel("종료", "저장하지 않은 근무표가 있습니다.\n저장하고 종료할까요?")
            if ans is None:
                return
            if ans:
                self.pages["근무표"].save()
                if not self.view["saved"]:      # 덮어쓰기를 취소한 경우
                    return
        self.db.conn.close()
        self.destroy()

# ─────────────────────────────────────────────
#  실행
# ─────────────────────────────────────────────
if __name__ == "__main__":
    app = App()                         # 라이선스 확인이 끝날 때까지 메인 창은 숨겨진 상태
    if app.run_license_gate():
        app.deiconify()
        app.schedule_license_check()
        app.mainloop()
    else:
        app.db.conn.close()
        app.destroy()