"""기한 확인 — 트레이에 있는 동안 12:00(기한일 경고)·17:00(연장 확인)에 NAS `iplog` 차수를 본다. Qt·Outlook 을 모른다.

- 17:00 연장 확인: ChekPat 에서 기연을 의뢰하면 그 차수에 `ext_status='requested'`·`ext_requested_at`·`ext_months`
  가 적힌다. 회사 담당자는 보통 17:00 전에 기간연장신청서를 낸다. 그날 KIPRIS 서지 상세 서류 목록에 요청일 이후
  접수된 `[지정기간연장]`·`[법정기간연장]` 서류가 있으면(「접수중」 이어도) `confirmed` 를 적고, 연장 월수를 알면
  `due_extended`(대응기한 + 월수)를 적고 네이버 대응기한 일정을 옮긴다. 없으면 `unconfirmed` 를 적고 알린다(요청 뒤
  EXT_LOOKBACK_DAYS 동안 날마다 다시 본다). 마감기한(`ExpirationDuedateDate`)은 「수리」 뒤에야 늘어 그날은 못 쓴다.
  기연 요청 없이 KIPRIS 기한이 늦어진 진행 중 차수(대응기한이 가까운 것만 — KIPRIS 호출 수)도 고치고, 월수로 셈한
  연장 기한이 KIPRIS 에 반영된 기한과 다르면 KIPRIS 쪽으로 고친다.
- DB 기한과 일정 맞추기: 연장 확인을 마칠 때(같은 접속) 진행 중 차수의 `COALESCE(due_extended, due_date)` 가 마지막으로 일정을
  맞춘 날(`deadline_state.json` 의 `synced`: 차수 id → 일정을 실제로 확인한 날짜, `silenced`: 못 찾아 알린 DB 날짜)과 다르면 네이버 대응기한 일정을 그 날짜로 맞춘다 — ChekPat 이
  `due_extended` 를 직접 적어도 일정이 옛 날짜에 남지 않게. 일정을 새로 만들지 않는다(옮기거나, 이미 맞으면 기록만, 없으면 알림만).
- 12:00 기한일 경고: 오늘이 대응기한(`COALESCE(due_extended, due_date)`)인데 제출도 기연(확인)도 없는 진행 중 차수.
- 마지막으로 돈 날은 `deadline_state.json` — 앱이 꺼져 있어 놓친 확인은 켤 때 따라잡는다(「늦은 알림」).
- 알림: 앱 알림 창(main 이 넘긴 함수) + 로그(History 탭). 네이버 「알림」 캘린더 일정은 쓰지 않는다(10-29 사용자).
"""

import json
import logging
import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from typing import Callable, Dict, List, Optional, Tuple

from dateutil.relativedelta import relativedelta

import db
import kipris
import naver_cal

KINDS = ("warn", "ext")
KIND_NAMES = {"warn": "기한일 경고", "ext": "연장 확인"}
DEFAULT_TIMES = {"warn": "12:00", "ext": "17:00"}
CATCHUP_DAYS = 7                     # 이보다 오래 꺼져 있었으면 그 앞은 따라잡지 않는다
GRACE = timedelta(minutes=10)        # 정한 시각보다 이만큼 넘게 늦게 돌면 「늦은 알림」
RETRY_AFTER = timedelta(minutes=10)  # NAS 에 못 닿으면 이만큼 뒤에 다시
EXT_LOOKBACK_DAYS = 7                # 기연신청서가 안 보였거나 KIPRIS 오류였던 차수는 요청 뒤 이만큼 날마다 다시 본다
DRIFT_AHEAD_DAYS = 7                 # 기연 요청 없이 기한이 바뀌었나 — 대응기한이 이 안에 드는 차수만
UNREQ_BEHIND_DAYS, UNREQ_AHEAD_DAYS = 2, 3   # 의뢰 없이 낸 기연신청서 확인 — 기한이 [오늘-2일, 오늘+3일] 인 차수만(KIPRIS 호출 수)
EXT_FLOOR_MONTHS = 4                 # 이전 차수의 신청서를 빼는 하한 — 대응기한보다 이만큼 앞서 접수한 것부터
FR_DAY_STEP, FR_MAX_EXTENSIONS = 30, 2   # 거절결정·재심사 거절결정은 30일 단위 최대 2회(ChekPat extension_check 와 같다)
DEFAULT_EXT_MONTHS = 1               # 월수를 모를 때 가정(설정 ext_default_months)
UNCONFIRMED_ALERT_DAYS = 3           # 기연 의뢰 후 신청서가 안 보여도 기한까지 이 날수 이하일 때만 알림
DRIFT_BEHIND_DAYS = 7                #   (기한 당일 기연 → KIPRIS 반영은 하루 이틀 늦다)
CLOSED_STATUSES = ("completed", "allowed", "abandoned")
LATE_PREFIX = "늦은 알림"

_OPEN = ("p.submitted_date IS NULL AND (p.status IS NULL OR p.status NOT IN (%s))"
         % ", ".join("'%s'" % s for s in CLOSED_STATUSES))
_OPEN_STRICT = _OPEN + " AND p.closed_date IS NULL"      # 연장 기한을 쓰는 곳 — 종결 신호를 모두(closed_date 만 적힌 차수도 닫힌 것)
_ROUND_COLS = ("p.id, r.ref, r.app_no, p.stage, p.round_n, p.due_date, p.due_extended, p.ext_status, "
               "p.ext_requested_at, p.ext_months, p.issuance_date, p.round_kind, p.closed_date, COALESCE(p.due_extended, p.due_date) AS due")
_EXT_DOC = re.compile(r"\[(지정|법정)기간연장\]")   # 「[지정기간연장]기간 연장신청서·…」 — 「법정기간연장승인서」 는 아니다


@dataclass
class Alert:
    title: str
    lines: List[str] = field(default_factory=list)
    late: bool = False
    day: Optional[date] = None       # 확인한 날 (늦은 알림이면 그날을 적는다)

    @property
    def full_title(self) -> str:
        if not self.late:
            return self.title
        return f"{LATE_PREFIX}({self.day:%m-%d}) · {self.title}" if self.day else f"{LATE_PREFIX} · {self.title}"

    @property
    def text(self) -> str:
        return "\n".join(self.lines)


# ── 언제 도나 ─────────────────────────────────────────────────────────

def parse_times(times) -> Dict[str, time]:
    """{"warn": "12:00", "ext": "17:00"} → {kind: time}. 틀린 값은 기본 시각."""
    times = times if isinstance(times, dict) else {}
    out = {}
    for kind in KINDS:
        text = str(times.get(kind) or DEFAULT_TIMES[kind])
        m = re.fullmatch(r"\s*(\d{1,2}):(\d{2})\s*", text)
        try:
            out[kind] = time(int(m.group(1)), int(m.group(2))) if m else None
        except ValueError:
            out[kind] = None
        if out[kind] is None:
            h, mi = DEFAULT_TIMES[kind].split(":")
            out[kind] = time(int(h), int(mi))
    return out


def load_state(path: str) -> dict:
    """{kind: 마지막으로 확인을 마친 날 YYYY-MM-DD}. 파일이 없으면 {}."""
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except FileNotFoundError:
        return {}
    except Exception as e:
        logging.error(f"기한 확인 기록 로드 실패: {e}")
        return {}


def save_state(path: str, state: dict) -> bool:
    """상태 파일을 임시 파일에 쓴 뒤 바꿔치기. 성공하면 True(실패는 로그만 남기고 False)."""
    try:
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(state, f, indent=2, ensure_ascii=False)
        os.replace(tmp, path)
        return True
    except Exception as e:
        logging.error(f"기한 확인 기록 저장 실패: {e}")
        return False


def due_runs(state: dict, now: datetime, times: Dict[str, time]):
    """지금 돌릴 확인 [(kind, 그날, 늦었나)] — 시각 순. 마지막으로 마친 날 다음날부터 오늘까지(최대 CATCHUP_DAYS).

    기록이 없으면(처음) 오늘 것만.
    """
    runs = []
    today = now.date()
    for kind in KINDS:
        try:
            start = date.fromisoformat(state.get(kind) or "") + timedelta(days=1)
        except ValueError:
            start = today
        start = max(start, today - timedelta(days=CATCHUP_DAYS))
        day = start
        while day <= today:
            slot = datetime.combine(day, times[kind])
            if slot <= now:
                runs.append((slot, kind, day, now - slot > GRACE))
            day += timedelta(days=1)
    return [(kind, day, late) for _slot, kind, day, late in sorted(runs)]


# ── DB 값 ────────────────────────────────────────────────────────────

def as_date(value) -> Optional[date]:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return date.fromisoformat(str(value or "")[:10])
    except ValueError:
        return None


def round_label(row: dict) -> str:
    n = row.get("round_n")
    return " ".join(x for x in (row.get("ref") or "?", f"R{n}" if n else "", row.get("stage") or "") if x)


def round_due(notices: List[kipris.Notice], stage: str) -> Optional[date]:
    """KIPRIS 통지서 마감기한 가운데 이 차수의 것 — 차수 서류(OA·거절결정)와 맞는 가장 최신. 모르면 가장 최신."""
    stage = stage or ""
    if "거절" in stage:
        notice = kipris.pick_oa_due(notices, "거절결정")
    elif not stage or re.search(r"의견|OA|office", stage, re.I):
        notice = kipris.pick_oa_due(notices, "의견제출통지서")
    else:
        cands = [n for n in notices if n.due_date]
        notice = max(cands, key=lambda n: int(re.sub(r"\D", "", n.send_number) or 0)) if cands else None
    return as_date(notice.due_date) if notice else None


# ── 12:00 기한일 경고 ────────────────────────────────────────────────

def check_deadlines(conn, day: date, today: Optional[date] = None, fetch_docs=None,
                    default_months: int = DEFAULT_EXT_MONTHS) -> List[Alert]:
    """그날이 대응기한인데 제출도 기연(확인)도 없는 진행 중 차수. 기연을 의뢰했으나 확인 안 된(unconfirmed) 차수도 알린다.
    `fetch_docs` 가 있으면 의뢰 기록이 없는(NULL) 차수는 KIPRIS 서류를 읽기만 해서 기연신청서가 접수돼 있으면 「기연 접수됨」 으로 따로 알린다
    (DB·일정은 건드리지 않는다 — 17:00 연장 확인이 기한을 갱신). KIPRIS 가 실패하면 그 차수는 기존대로 알리고 글에 실패를 덧붙인다."""
    with conn.cursor() as cur:
        cur.execute(f"SELECT {_ROUND_COLS} FROM rounds p JOIN cases r ON r.id = p.case_id"
                    f" WHERE COALESCE(p.due_extended, p.due_date) = %s AND {_OPEN}"
                    " AND (p.ext_status IS NULL OR p.ext_status IN ('', 'unconfirmed')) ORDER BY r.ref, p.round_n",
                    (day.isoformat(),))
        rows = cur.fetchall()
    if not rows:
        logging.info(f"기한일 경고 {day}: 제출·기연 없는 차수 없음")
        return []
    docs = _KiprisCache(fetch_docs) if fetch_docs else None
    lines, filed_lines = [], []
    with conn.cursor() as cur:
        for r in rows:
            extra = ""
            if docs is not None and not r.get("ext_status") and as_date(r.get("due_date")):
                try:
                    filed, unclear = attributed_filings(cur, r, docs.get(r))
                    new, _a, warn = target_due(r, len(filed), default_months)
                    current = as_date(r.get("due"))
                    if unclear and not filed:
                        extra = " (기연 신청서 귀속 불명 — 사람이 확인)"
                    elif filed and warn:           # 3건↑ — 17:00 은 올리지 않는다: 마감 경고는 그대로 두고 사람이 확인하게만 덧붙인다
                        extra = f" (연장 {len(filed)}건 이상 — 사람이 확인)"
                    elif filed and new and current and new > current:
                        filed_lines.append(f"{round_label(r)} — 접수일 {', '.join(d.receipt_date for d in filed)}")
                        continue
                except kipris.KiprisError as e:
                    logging.error(f"기한일 경고 KIPRIS 확인 실패: {round_label(r)} — {e}")
                    extra = f" (KIPRIS 확인 실패 — {e})"
            lines.append(round_label(r) + (" — 기연 의뢰했으나 기연신청서 제출 확인 안 됨" if r.get("ext_status") == "unconfirmed" else "") + extra)
    when = "오늘" if day == (today or date.today()) else day.isoformat()
    alerts = []
    if lines:
        alerts.append(Alert(f"대응기한 {when} — 제출·기연 없음 {len(lines)}건", lines, day=day))
    if filed_lines:
        alerts.append(Alert(f"대응기한 {when} — 기연 접수됨, 17:00 에 갱신 {len(filed_lines)}건", filed_lines, day=day))
    return alerts


# ── 17:00 연장 확인 ──────────────────────────────────────────────────

# ── DB 기한·할 일 상태와 일정 맞추기 ──────────────────────────────────

SYNC_MAX_FAILS = 3                   # 네이버가 이만큼 연달아 실패하면 이번 판은 멈추고 다음에 다시
SYNC_MAX_ROUNDS = 40                 # 한 번에 맞추는 차수 — 첫 실행의 네이버 요청이 너무 많지 않게, 나머지는 다음 확인에
CAL_DEFAULT, CAL_RESPONSE, CAL_COMPLETE = "No_Instructions", "Response", "Complete"
CALENDARS = (CAL_DEFAULT, CAL_RESPONSE, CAL_COMPLETE)   # 논리 이름 — 실제 네이버 캘린더 이름은 설정 naver_calendars 로(없으면 같은 이름)
OA_TASK_KINDS = ("OA 대응", "FR 대응")   # instructions.task_kind — ChekPat `instructions.TASK_KINDS` (의견제출통지서·거절결정 대응 둘 다)
_KIND_SQL = "(" + ", ".join(f"'{k}'" for k in OA_TASK_KINDS) + ")"

Loc = Tuple[str, date]               # (캘린더, 날짜)


def parse_loc(value) -> Optional[Loc]:
    """state 값 → (캘린더, 날짜). 옛 state(날짜 문자열만)는 No_Instructions."""
    cal, _sep, day = str(value or "").rpartition("|")
    d = as_date(day)
    return ((cal if cal in CALENDARS else CAL_DEFAULT), d) if d else None


def fmt_loc(cal: str, day: date) -> str:
    """No_Instructions 는 옛 판과 같은 날짜 문자열 그대로 — 옛 판도 읽는다."""
    return day.isoformat() if cal == CAL_DEFAULT else f"{cal}|{day.isoformat()}"


def want_location(row: dict, tasks: dict) -> Optional[Tuple[str, Optional[date]]]:
    """차수가 있어야 할 (캘린더, 날짜). 날짜 None = 일정이 있던 날짜 그대로(Complete). 정할 수 없으면 None.
    진행 중 OA 대응 할 일이 있으면 Response·가장 이른 내부 기한 / 모두 완료면 Complete / 할 일이 없으면 No_Instructions·공식 기한."""
    t = tasks.get(str(row["id"])) or {}
    if t.get("todo"):
        return (CAL_RESPONSE, min(t["dues"])) if t.get("dues") else None
    if t.get("done"):
        return (CAL_COMPLETE, None)
    official = as_date(row.get("due"))
    return (CAL_DEFAULT, official) if official else None


def _satisfied(value, want) -> bool:
    loc = parse_loc(value)
    return bool(loc and loc[0] == want[0] and (want[1] is None or loc[1] == want[1]))


def load_tasks(conn) -> dict:
    """열린 차수 전체의 OA 대응 할 일을 한 번에 — {차수 id: {todo: 진행 중 수, dues: [내부 기한], done: 완료 수}}. 실패하면 예외."""
    tasks: dict = {}
    with conn.cursor() as cur:
        cur.execute("SELECT i.round_id, i.status, i.task_due FROM instructions i"
                    f" WHERE i.task_kind IN {_KIND_SQL} AND i.round_id > 0 AND i.status IN ('todo', 'done')")
        for r in cur.fetchall():
            t = tasks.setdefault(str(r["round_id"]), {"todo": 0, "dues": [], "done": 0})
            if r.get("status") == "todo":
                t["todo"] += 1
                if as_date(r.get("task_due")):
                    t["dues"].append(as_date(r.get("task_due")))
            else:
                t["done"] += 1
    return tasks


def align_action_event(session, names: Dict[str, str], subjects: List[str], olds, want, others=(), rec=None, closed=(), own=None) -> Tuple[str, str, Optional[Loc]]:
    """네이버 대응기한 일정을 `want`(캘린더, 날짜) 로 맞춘다 — **일정을 지우지도 새로 만들지도 않는다**: 날짜는 같은 주소에서 고치고
    (PUT + If-Match), 캘린더는 MOVE 한다(둘 다면 날짜 → MOVE 순서, 단계마다 `rec` 갱신).
    names: 논리 캘린더 이름 → 실제 이름. olds: 이 차수의 알려진 이전 위치 [(캘린더, 날짜)]. others: 같은 제목군 다른 열린 차수의 위치.
    rec: 이 차수 일정의 기록 {cal, name, day} — 있으면 그 주소만 쓰고(해시 재계산 안 함) 쓰기 전에 제목·날짜를 확인한다. 처음 찾으면 채워 돌려준다.
    (결과, 글, 맞춘 자리): ok · leftover(맞는 자리에 있으나 옛 자리에도 남음 — 알리기만) · shared(다른 차수와 같은 일정) · moved ·
    missing · ambiguous · conflict · samedate(다른 차수와 같은 자리를 원함) · complete_exists(기록 없이 Complete 에서 발견 — 알리기만) ·
    complete_pending(Complete 에 있으나 할 일은 진행 중 — 알리기만) · changed(기록한 일정이 바뀌어 있음 — 건드리지 않음) ·
    stale(고치는 사이 바뀜 412 — 쓰지 않음) · target_exists(대상에 이미 있음 — MOVE 하지 않음). 네이버 오류는 NaverError.
    own: 일정의 실제 날짜가 이 차수의 알려진 날짜(olds)면 정상 제자리 수정으로 허용하는 규칙의 제한 — {deny: 엄격히 열린 차수가 아니면 True(허용 안 함),
    files: 다른 열린 차수가 주소로 기록한 {(캘린더, 파일명)} — 그 파일이면 허용 안 함}. 파일명 날짜가 다른 차수의 날짜와 겹쳐도 허용 안 함."""
    others = {p for p in others if p}
    closed = {p for p in closed if p}            # 같은 Ref 닫힌 차수의 자리

    def closed_conflict(pos, fday=None):
        """닫힌 차수 보호 판정 — **이 함수 하나만** 쓴다(최초 탐색·재탐색·복구·apply 직전 모두). 일정의 실제 자리(본문 날짜)와
        파일명에 대응하는 원래 날짜(`fday`) 둘 중 하나라도 닫힌 차수의 자리면 True."""
        return pos in closed or (fday is not None and (pos[0], fday) in closed)
    rec = rec if rec is not None else {}
    cal_t, day_t = want
    known = [p for p in dict.fromkeys(olds) if p]
    dates = list(dict.fromkeys(d for _c, d in known))
    # Complete 는 이 차수의 기록(synced·silenced)이 그 자리를 가리킬 때만 옛 자리 후보 — 아니면 닫힌 이전 차수의 일정일 수 있다
    own_dates = set(dates) - {d for _c, d in others}      # DB 가 이 차수의 날짜라 말하는 날짜로 미리 고쳐 둔 일정은 사용자가 손댄 게 아니다(다른 차수의 날짜는 제외)
    own_deny, own_files = bool((own or {}).get("deny")), set((own or {}).get("files") or ())
    other_days = {d for _c, d in others}

    def own_ok(start, fday, cal, name):
        """실제 날짜 `start` 가 이 차수의 알려진 날짜라 정상 제자리 수정으로 볼 수 있나 — 엄격히 열린 차수이고, 그 파일(해시 날짜·주소)이 다른 열린 차수의 기록과 겹치지 않을 때만."""
        return (not own_deny and start in own_dates and fday not in other_days and (cal, name) not in own_files)

    full = [(c, d) for c in CALENDARS for d in dates if c != CAL_COMPLETE or (c, d) in known]
    targets = [(cal_t, day_t)] if day_t else [(cal_t, d) for d in dates]

    def has(pos, sub):
        return session.exists(names[pos[0]], sub, pos[1])

    def show(pos, sub=""):
        return f"{sub + ' ' if sub else ''}{pos[0]} {pos[1]}"

    def remember(pos, sub, name=None, fday=None):
        """찾은 일정의 주소를 기록 — `fday` = 파일명(해시)에 대응하는 원래 날짜(기록해 두었다가 이후 닫힌 차수 판정에 쓴다)."""
        rec.update(cal=pos[0], name=name or session.name_for(names[pos[0]], sub, pos[1]), day=pos[1], subject=sub,
                   fday=(fday or pos[1]).isoformat())

    mismatch: list = []
    complete_seen: list = []                     # 다른 캘린더 Complete 에서 제목·날짜 확인을 통과했지만 기록이 없어 쓰지 않은 일정 [(제목, 자리)] — missing 대신 알리기만

    def locate(pos, sub):
        """해시 주소 (캘린더·제목·날짜) 의 일정 → (실제 자리, 파일명). MOVE 는 파일명을 안 바꾸므로 그 파일명을 다른 캘린더에서도 찾고,
        본문의 제목·종일 날짜(해시 날짜 또는 이번 목표 날짜)를 확인한다 — 안 맞으면 완료로 치지 않고 mismatch 에 적는다."""
        name = session.name_for(names[pos[0]], sub, pos[1])
        hits = []
        for c in [pos[0]] + ([c for c in CALENDARS if c != pos[0]] if pos[0] == CAL_DEFAULT else []):   # 일정은 No_Instructions 에서 만들어진다 — 옮겨졌을 수 있는 건 그 해시 파일명뿐(요청 수 절약)
            url = session.url_for(names[c], name)
            if not (has(pos, sub) if c == pos[0] else session.etag(url) is not None):
                continue
            text = session.read(url)
            if text is None:
                continue
            start = naver_cal.ics_start(text)
            if naver_cal.ics_summary(text) != sub or start is None or not (start in (pos[1], day_t) or own_ok(start, pos[1], c, name)):
                mismatch.append((sub, (c, pos[1]), start))
                continue
            if c != pos[0] and c == CAL_COMPLETE and (c, start) not in known:
                complete_seen.append((sub, (c, start)))
                continue                         # 다른 캘린더에서 발견한 Complete 의 일정은 기록이 가리킬 때만 이 차수 것
            hits.append(((c, start), name, pos[1]))      # 같은 파일명이 두 캘린더에 있으면 서로 다른 파일 둘 — 모두 후보
        return hits

    def dest_duplicate(dest, cur, subject):
        """목적지 캘린더에 (이 일정 자신이 아닌) 같은 제목·날짜의 일정이 이미 있는가 — 주소가 아니라 실제 제목·날짜로 본다.
        MOVE 는 파일명을 안 바꾸므로 다른 캘린더 해시 이름으로 와 있는 파일도 목표 날짜의 해시 이름 셋(그 일정의 실제 제목 하나)을 읽어 확인한다 — GET 최대 3."""
        for sub in (subject,):
            for c in CALENDARS:
                name = session.name_for(names[c], sub, dest[1])
                if name == rec.get("name") and dest[0] == cur[0]:
                    continue
                text = session.read(session.url_for(names[dest[0]], name))
                if text is not None and naver_cal.ics_summary(text) == sub and naver_cal.ics_start(text) == dest[1]:
                    return True
        return False

    def apply(subject, cur, dest, *, fday, closed, keep_day=False):
        """기록된 주소의 일정을 cur → dest 로: 날짜(제자리 PUT + If-Match) 다음 캘린더(MOVE). 쓰기 전에 제목·날짜를 읽어 확인한다."""
        if fday is None or closed is None:       # 닫힌 차수 판정에 필요한 값을 못 받은 호출은 조용히 통과시키지 않는다
            raise ValueError("apply: 닫힌 차수 목록·파일명 날짜 없이는 일정을 고칠 수 없습니다.")
        if closed_conflict(cur, fday):           # 입구에서 한 번 더 강제 — 호출 쪽이 건너뛰어도 여기서 멈춘다
            return "closed", _closed_text(show(cur)), None
        url = session.url_for(names[cur[0]], rec["name"])
        etag = session.etag(url)                 # ETag 를 먼저 — 읽은 뒤 사용자가 고치면 PUT 이 412 로 막힌다
        probed = False
        upd: dict = {}                           # 닫힌 차수·다른 차수 검사를 통과한 뒤에만 기록(rec)에 반영한다
        if etag is None:                         # 기록한 캘린더에 없다 — 같은 파일명이 다른 캘린더로 옮겨졌나(이전 실행의 MOVE 뒤 저장 실패·사용자 이동)
            found_in = []                        # 끝까지 모두 본다 — 둘 이상이면 서로 다른 파일이라 어느 쪽도 고치지 않는다
            for c in dict.fromkeys([dest[0], *CALENDARS]):
                if c == cur[0]:
                    continue
                other = session.url_for(names[c], rec["name"])
                tag = session.etag(other)
                if tag is not None:
                    found_in.append((c, other, tag))
            if len(found_in) > 1:
                return "ambiguous", "옛 일정이 여러 개라 건드리지 않음 — " + ", ".join(f"{c} {rec['name']}" for c, _u, _t in found_in), None
            if found_in:
                c, url, etag = found_in[0]
                cur = (c, cur[1])
                upd["cal"] = c
                probed = True
        text = session.read(url) if etag else None
        if text is None:
            return None                          # 기록한 일정이 없어졌다
        subject = naver_cal.ics_summary(text)
        if subject not in subjects:
            return "changed", f"기록한 일정({show(cur)})의 제목이 바뀌어 있음 — 건드리지 않음", None
        upd["subject"] = subject
        start = naver_cal.ics_start(text)
        if start is None:
            return "changed", f"기록한 일정({show(cur)})이 종일 일정이 아니어서 날짜를 고치지 않음 — 건드리지 않음", None
        if start != cur[1] and start != dest[1] and not own_ok(start, fday, cur[0], rec["name"]):     # 기록한 날짜도 이번에 쓰려던 날짜도 아니다(이 차수의 알려진 날짜도 아니다) — 사용자가 손댔다
            return "changed", f"기록한 일정({show(cur)})의 날짜가 {start} 로 바뀌어 있음 — 건드리지 않음", None
        if keep_day:                             # 목표 날짜 없음(날짜 유지) — 목적지는 기록상 날짜가 아니라 일정의 실제 날짜(주소 없는 경로와 같다)
            dest = (dest[0], start)
        if closed_conflict(cur, fday) or closed_conflict((cur[0], start), fday) or closed_conflict(dest, fday):      # 목적지가 닫힌 차수 자리여도 쓰기 전에 멈춘다
            # 어떤 경로로 찾았든 항상 — 기록(파일명) 날짜·본문 날짜 어느 쪽이든 닫힌 차수 자리면 중단
            return "closed", _closed_text(show(cur, subject)), None
        if start != cur[1]:
            cur = (cur[0], start)                # 이전 실행에서 이미 고쳤으나 기록을 못 남겼다(멱등) — 검사를 마친 뒤에야 기록을 따라간다
            upd["day"] = start
        if cur in others:                        # 출발 자리가 다른 열린 차수의 알려진 자리와 겹친다 — 누구 일정인지 알 수 없다
            return "conflict", f"같은 제목의 다른 차수 날짜와 겹침 — 건드리지 않음 ({show(cur, subject)})", None
        rec.update(upd)                          # 검사를 모두 통과 — 이제 기록을 따라간다
        if cur == dest:
            return "ok", f"{show(cur, subject)} 에 이미 있음", cur
        if cur[0] == CAL_COMPLETE and cal_t == CAL_RESPONSE:        # 사용자가 Complete 로 옮겼다 — 되돌리지 않는다
            return "complete_pending", f"{show(cur, subject)} 에 있으나 할 일은 진행 중 — ChekPat 에서 완료 처리하세요", None
        if dest in others:
            return "samedate", f"같은 제목의 다른 차수와 같은 날짜 — 건드리지 않음 ({show(dest)})", None
        mine = rec["name"] if dest[0] == cur[0] else None             # 같은 캘린더 안 복귀는 이 일정 자신의 해시 주소를 만난다
        if any(session.name_for(names[dest[0]], sub, dest[1]) != mine and has(dest, sub) for sub in subjects):
            return "target_exists", f"{show(dest, subject)} 에 이미 일정이 있어 옮기지 않음 — 확인하세요", cur
        if dest_duplicate(dest, cur, subject):
            return "target_exists", f"{show(dest, subject)} 에 같은 제목·날짜의 일정이 이미 있어 옮기지 않음 — 확인하세요", cur
        if dest[1] != cur[1]:
            if session.set_date_in_place(url, dest[1], etag, text) == "changed":
                return "stale", f"{show(cur, subject)} 이(가) 고치는 사이 바뀌어 쓰지 않음 — 다음에 다시", cur
            rec["day"] = dest[1]
            cur = (cur[0], dest[1])
            text = session.read(url)
            if text is None:
                raise naver_cal.NaverError("고친 일정을 다시 읽지 못했습니다.")
            if naver_cal.ics_summary(text) != subject or naver_cal.ics_start(text) != dest[1]:
                return "changed", f"고친 일정({show(cur)})을 다시 읽으니 제목·날짜가 의도와 달라 옮기지 않음 — 확인하세요", cur
        if dest[0] != cur[0]:
            got = session.move_event(url, names[dest[0]], text)
            if got == "changed":
                return "stale", f"{show(cur, subject)} 이(가) 옮기기 직전에 바뀌어 옮기지 않음 — 다음에 다시", cur
            if got == "exists":
                return "target_exists", f"{dest[0]} 에 같은 일정 파일이 이미 있어 옮기지 않음 — 확인하세요", cur
            rec["cal"] = dest[0]
            cur = dest
        return "moved", f"일정 옮김 {subject} → {show(dest)}", cur

    if rec.get("cal") and rec.get("name") and rec.get("day") and as_date(rec.get("fday")):      # 기록한 주소(파일명 날짜 포함)
        subject = subjects[0] if subjects else ""
        got = apply(subject, (rec["cal"], rec["day"]), (cal_t, day_t or rec["day"]), fday=as_date(rec["fday"]), closed=closed, keep_day=day_t is None)
        if got:
            return got
        rec.clear()                              # 기록한 일정이 없어졌다 — 처음 찾기로
    elif rec:
        rec.clear()                              # 파일명 날짜가 없는 기록은 닫힌 차수 판정을 못 하므로 쓰지 않고 처음 찾기로

    def settle(target, subject, name, fday=None):
        if closed_conflict(target, fday):        # 닫힌 차수의 일정일 수 있다 — 건드리지 않음
            return "closed", _closed_text(show(target, subject)), None
        if target in others:                     # 같은 제목의 다른 열린 차수도 이 자리를 쓴다 — 누구 일정인지 알 수 없다
            return "shared", f"{show(target, subject)} 에 이미 있음 — 다른 차수와 같은 일정이라 건드리지 않음", target
        if target[0] == CAL_COMPLETE and target not in known:     # 기록 없이 Complete 에서 처음 발견 — 이 차수 것인지 알 수 없다
            return "complete_exists", f"{show(target, subject)} 에 이미 있음 — 이 차수 것인지 확인하세요(기록하지 않음)", None
        found_file = (names[target[0]], name)     # 방금 찾은 그 파일 — 제자리 날짜 수정으로 파일명이 옛 날짜 해시인 채 새 자리에 있을 수 있다
        stale = [(sub, p) for p in known if p != target and p not in others and not closed_conflict(p, p[1]) for sub in subjects
                 if (names[p[0]], session.name_for(names[p[0]], sub, p[1])) != found_file and has(p, sub)]   # 같은 파일을 옛 자리 잔존으로 또 세지 않는다
        remember(target, subject, name, fday)
        if stale:
            return "leftover", (f"{show(target, subject)} 에 있음 · 옛 자리 {', '.join(show(p, sub) for sub, p in stale)} 에도 "
                                "일정이 남아 있음 — 확인하고 직접 지우세요"), target
        return "ok", f"{show(target, subject)} 에 이미 있음", target

    elsewhere: List[tuple] = []                  # (제목, 실제 자리, 파일명) — 파일 하나가 후보 하나(같은 제목·자리라도 파일이 둘이면 둘)
    for target in targets:
        for subject in subjects:
            for hit in locate(target, subject):
                if (subject, hit[0], hit[1], hit[2]) not in elsewhere:
                    elsewhere.append((subject, hit[0], hit[1], hit[2]))
    for p in full:
        if p not in targets:
            for sub in subjects:
                for hit in locate(p, sub):
                    if (sub, hit[0], hit[1], hit[2]) not in elsewhere:
                        elsewhere.append((sub, hit[0], hit[1], hit[2]))
    at_target = [e for e in elsewhere if e[1] in targets]           # 이미 원하는 자리 — 직접 있거나, 이전 실행이 날짜·MOVE 를 끝냈으나 기록을 못 남겼다
    if len(at_target) > 1:
        return "ambiguous", "원하는 자리에 일정 파일이 여러 개라 건드리지 않음 — " + ", ".join(show(p, sub) for sub, p, _n, _f in at_target), None
    if at_target:
        sub, p, name, fday = at_target[0]
        return settle(p, sub, name, fday)
    if day_t and (cal_t, day_t) in others:       # 비어 있는 자리를 다른 열린 차수도 원한다 — 둘 다 옮기지 않는다
        return "samedate", f"같은 제목의 다른 차수와 같은 날짜 — 건드리지 않음 ({show((cal_t, day_t))})", None
    if day_t and closed_conflict((cal_t, day_t), day_t):
        return "closed", _closed_text(show((cal_t, day_t))), None
    found = [(sub, p) for sub, p, _n, _f in elsewhere]
    if not found and cal_t == CAL_RESPONSE and any(c == CAL_RESPONSE for c, _d in known):
        # 기록상 Response 인 차수 — 사용자가 Complete 로 옮겼는지 보기만 한다(검출 전용: 옮기거나 지우지 않는다)
        probe = [(CAL_COMPLETE, d) for d in dict.fromkeys(dates + [day_t]) if d and (CAL_COMPLETE, d) not in known]
        for p in probe:
            for sub in subjects:
                if has(p, sub):
                    return "complete_pending", f"{show(p, sub)} 에 있으나 할 일은 진행 중 — ChekPat 에서 완료 처리하세요", None
    if not found and mismatch:
        sub, p, start = mismatch[0]
        return "changed", f"해시 주소의 일정({show(p, sub)})의 실제 날짜가 {start or '종일 일정 아님'} 로 달라 건드리지 않음 — 확인하세요", None
    if not found and complete_seen:
        sub, p = complete_seen[0]                # 읽기만 — 기록(synced·silenced·res)은 남기지 않는다(닫힌 이전 차수 일정일 수 있다)
        return "complete_exists", f"{show(p, sub)} 에 이미 있음 — 이 차수 것인지 확인하세요(기록하지 않음)", None
    if not found:
        return "missing", (f"일정을 찾지 못함 — {', '.join(show(t) for t in targets)} 와 옛 자리 "
                           f"{', '.join(show(p) for p in known if p not in targets) or '없음'} 에 {subjects[0] if subjects else '?'} 없음"), None
    if cal_t == CAL_RESPONSE:
        in_complete = [(sub, p) for sub, p in found if p[0] == CAL_COMPLETE]
        if in_complete:                          # 사용자가 네이버에서 Complete 로 옮겼다 — 되돌리지 않는다
            sub, p = in_complete[0]
            return "complete_pending", f"{show(p, sub)} 에 있으나 할 일은 진행 중 — ChekPat 에서 완료 처리하세요", None
    fdays = {(sub, p): f for sub, p, _n, f in elsewhere}
    blocked = [(sub, p) for sub, p in found if closed_conflict(p, fdays[(sub, p)])]
    overlap = [(sub, p) for sub, p in found if p in others and (sub, p) not in blocked]
    found = [f for f in found if f not in overlap and f not in blocked]   # 다른 열린 차수·닫힌 차수의 알려진 자리와 겹치는 후보는 쓰지 않는다
    if blocked and not found and not overlap:
        return "closed", _closed_text(", ".join(show(p, sub) for sub, p in blocked)), None
    if (overlap or blocked) and not found:
        overlap += blocked
        return "conflict", "같은 제목의 다른 차수 날짜와 겹침 — 건드리지 않음 (" + ", ".join(show(p, sub) for sub, p in overlap) + ")", None
    if len(found) > 1:
        return "ambiguous", "옛 일정이 여러 개라 건드리지 않음 — " + ", ".join(show(p, sub) for sub, p in found), None
    subject, old = found[0]
    remember(old, subject, next(n for sub, p, n, _f in elsewhere if (sub, p) == (subject, old)), fdays[(subject, old)])
    got = apply(subject, old, (cal_t, day_t or old[1]), fday=fdays[(subject, old)], closed=closed)
    if got is None:
        rec.clear()
        return "missing", f"옛 일정 {show(old, subject)} 이(가) 없어짐", None
    return got


def log_calendar_names(session, names: Dict[str, str]) -> None:
    """네이버 캘린더 이름 목록을 INFO 한 줄로 남기고, 설정의 논리 이름(실제 이름)이 목록에 없으면 WARNING — 읽기만(이미 불러온 목록 재사용, 새 요청 없음)."""
    found = getattr(session, "_calendars", None)
    if found is None:
        return
    logging.info("네이버 캘린더 목록: " + ", ".join(sorted(found)))
    missing = [f"{logical}({names[logical]})" for logical in CALENDARS if names.get(logical) not in found]
    if missing:
        logging.warning("[기한 확인] 설정한 네이버 캘린더가 목록에 없음: " + ", ".join(missing))


def _closed_text(where: str) -> str:
    return f"같은 Ref 닫힌 차수의 일정일 수 있어 건드리지 않음 ({where}) — 이 일정은 네이버에서 직접 옮기세요"


def _title_group(row: dict):
    """같은 대응기한 일정 제목을 쓰는 차수끼리 — 제목은 Ref 와 (의견서 / 거절결정 계열) 로 정해진다."""
    return row.get("ref"), "거절" in (row.get("stage") or "")


MOVED_TITLES = {CAL_DEFAULT: "대응기한 일정을 DB 기한에 맞춤 {n}건",
                CAL_RESPONSE: "대응기한 일정을 Response 로 옮김(내부 기한) {n}건",
                CAL_COMPLETE: "대응기한 일정을 Complete 로 옮김 {n}건"}


def sync_calendar(conn, day: date, synced: dict, syncer: Callable, silenced: Optional[dict] = None,
                  cursor: Optional[str] = None, hints: Optional[dict] = None, res: Optional[dict] = None,
                  seen: Optional[dict] = None):
    """진행 중 차수의 대응기한 일정을 있어야 할 (캘린더, 날짜) 로 맞춘다 — 할 일 상태에 따라 No_Instructions(공식 기한) ·
    Response(내부 기한) · Complete(날짜 유지). 이미 맞춘 자리(`synced`)·알린 자리(`silenced`)와 같으면 손대지 않는다.

    syncer(row, 이전 위치들, 원하는 위치, 같은 제목군 다른 차수의 위치들) → (결과, 글) — 네이버 오류는 예외.
    `synced` = 마지막으로 **실제로 일정을 확인한** 자리(No_Instructions 는 날짜 문자열 그대로, 나머지는 「캘린더|날짜」) — 옛 일정을 찾는
    후보로 쓴다. `silenced` = 못 찾음·여럿·충돌 등으로 알린 자리 — 같은 알림 반복 방지에만 쓰고 `synced` 는 덮지 않는다.
    네이버 오류·옛 일정 삭제 실패는 어느 쪽에도 적지 않아 다음에 다시 한다. 닫힌 차수·할 일 조회 불가 때는 손대지 않는다.
    hints = 연장 확인이 남긴 {차수 id: [옛 기한 ISO]} — 옛 일정을 찾는 후보로 쓰고, 자리를 확인·이동한 차수의 것만 지운다(충돌 등으로 못 옮겼으면 남아
    풀릴 때 다시 쓰이고, 닫힌 차수의 것은 버린다). 소비 안 된 힌트가 있는 차수는 silenced 와 상관없이 매번 다시 보되, 같은 알림 글은 반복하지 않는다(`seen` = {차수 id: 마지막 알림 글}).
    res = 차수 일정의 실제 주소 기록 {차수 id: {cal, name}} — 있으면 그 주소만 쓴다(제자리에서 고침).
    한 번에 SYNC_MAX_ROUNDS 차수까지 — 마지막으로 시도한 차수 id(`cursor`)의 다음부터 돌아가며.
    돌려주는 것: (알림, 새 synced, 새 silenced, 새 cursor)."""
    with conn.cursor() as cur:
        cur.execute(f"SELECT {_ROUND_COLS} FROM rounds p JOIN cases r ON r.id = p.case_id"
                    f" WHERE {_OPEN} AND r.ref IS NOT NULL ORDER BY r.ref, p.round_n")
        rows = cur.fetchall()
    synced = synced if isinstance(synced, dict) else {}
    silenced = silenced if isinstance(silenced, dict) else {}
    ids = {str(r["id"]) for r in rows}
    out = {k: v for k, v in synced.items() if k in ids}
    quiet = {k: v for k, v in silenced.items() if k in ids}
    for d in (hints, res, seen):
        if d is not None:
            for k in [k for k in d if k not in ids]:
                d.pop(k)                         # 닫힌 차수의 힌트·주소 기록은 버린다
    try:
        tasks = load_tasks(conn)
    except Exception as e:                       # 표가 없거나 못 읽음 — 할 일이 없다고 보고 일정을 되돌리면 안 된다
        logging.warning(f"할 일 조회 실패 — 일정 맞추기를 건너뜁니다: {e}")
        return [], out, quiet, cursor
    groups: Dict[tuple, List[dict]] = {}
    for r in rows:
        groups.setdefault(_title_group(r), []).append(r)
    closed_pos: Dict[tuple, set] = {}
    refs = sorted({r["ref"] for r in rows if r.get("ref")})
    if refs:                                     # 같은 Ref 의 닫힌 차수 — 같은 제목·날짜의 원본이 No_Instructions·Response 에 남아 있을 수 있다
        try:
            with conn.cursor() as cur:
                cur.execute(f"SELECT {_ROUND_COLS} FROM rounds p JOIN cases r ON r.id = p.case_id WHERE NOT ({_OPEN})"
                            f" AND r.ref IN ({', '.join(['%s'] * len(refs))})", tuple(refs))
                for c in cur.fetchall():
                    closed_pos.setdefault(_title_group(c), set()).update(
                        (cal, as_date(c.get(k))) for k in ("due_date", "due") if as_date(c.get(k)) for cal in CALENDARS)
        except Exception as e:
            logging.warning(f"닫힌 차수 조회 실패 — 일정 맞추기를 건너뜁니다: {e}")
            return [], out, quiet, cursor

    hints0 = {k: list(v) for k, v in (hints or {}).items()}      # 처리 도중 소비되기 전 모양 — 다른 차수의 힌트도 충돌 검사에 쓴다

    def others_of(row):
        locs = []
        for o in groups[_title_group(row)]:
            if o is not row:
                w = want_location(o, tasks)
                oid = str(o["id"])
                locs += [parse_loc(synced.get(oid)), parse_loc(silenced.get(oid)),
                         *[(c, as_date(h)) for h in hints0.get(oid, []) if as_date(h) for c in CALENDARS],
                         *[(c, as_date(o.get(k))) for k in ("due_date", "due") if as_date(o.get(k)) for c in CALENDARS],
                         w if w and w[1] else None]
        return [p for p in locs if p]

    buckets = {k: [] for k in ("moved_" + c for c in CALENDARS)}
    buckets.update({k: [] for k in ("missing", "ambiguous", "conflict", "closed", "shared", "samedate", "cexists", "leftover", "pending", "changed", "stale", "texists", "failed")})
    todo = []
    for i, row in enumerate(rows):
        key, want = str(row["id"]), want_location(row, tasks)
        fresh = bool(hints and hints.get(key))          # 아직 소비 안 된 새 힌트 — silenced 를 무시하고 다시 탐색
        if want and not _satisfied(synced.get(key), want) and (fresh or not _satisfied(silenced.get(key), want)):
            todo.append((i, row, want))
        elif hints is not None and want:
            hints.pop(key, None)                 # 이미 맞은 자리 — 힌트는 더 필요 없다
            if seen is not None:
                seen.pop(key, None)
    pos = next((i for i, r in enumerate(rows) if str(r["id"]) == str(cursor)), -1)
    start = next((n for n, (i, _r, _w) in enumerate(todo) if i > pos), 0)
    todo = todo[start:] + todo[:start]               # 마지막으로 시도한 차수의 다음부터 돌아가며
    fails = nfail = done = 0
    last = None
    for _i, row, want in todo[:SYNC_MAX_ROUNDS]:
        key = str(row["id"])
        label = round_label(row)
        quiet_loc = parse_loc(silenced.get(key))
        if quiet_loc and quiet_loc[0] == CAL_COMPLETE:       # 기록 없이 발견만 한 Complete 자리는 옛 자리로 쓰지 않는다
            quiet_loc = None
        olds = [parse_loc(synced.get(key)), quiet_loc,
                *[(CAL_DEFAULT, as_date(h)) for h in (hints or {}).get(key, []) if as_date(h)],
                (CAL_DEFAULT, as_date(row.get("due_date"))) if as_date(row.get("due_date")) else None,
                (CAL_DEFAULT, as_date(row.get("due"))) if as_date(row.get("due")) else None]
        olds = [p for p in olds if p]
        last = key
        done += 1
        shown = f"{want[0]} {want[1] or '(날짜 유지)'}"
        entry: dict = {}
        if res is not None:                                  # 기록한 일정 주소 — 기록상 날짜(synced)와 짝이 맞을 때만 쓴다
            entry = dict(res.get(key) or {})
            at = parse_loc(synced.get(key))
            if entry.get("cal") and entry.get("name") and at and at[0] == entry["cal"]:
                entry["day"] = at[1]
            else:
                entry = {}
        start = (entry.get("cal"), entry.get("day"))

        def save_progress():
            """단계 하나가 끝날 때마다 기록과 실제 위치를 맞춘다 — 중간에 실패해도 현재 위치가 기록과 일치."""
            if res is not None and entry.get("cal") and entry.get("name"):
                res[key] = {k: entry[k] for k in ("cal", "name", "subject", "fday") if entry.get(k)}
                if entry.get("day") and (entry["cal"], entry["day"]) != start:
                    out[key] = fmt_loc(entry["cal"], entry["day"])
        try:
            closed_here = closed_pos.get(_title_group(row))
            args = (row, olds, want, others_of(row))
            guard = {}
            if row.get("closed_date"):                       # 종결일만 적힌 차수 — 엄격히 열린 차수가 아니라 미리 고친 날짜를 허용하지 않는다
                guard["deny"] = True
            files = {(e.get("cal"), e.get("name")) for o in groups[_title_group(row)] if o is not row
                     for e in [(res or {}).get(str(o["id"])) or {}] if e.get("cal") and e.get("name")}
            if files:
                guard["files"] = files
            kw = {"own": guard} if guard else {}
            if res is None:                                  # 평상시 경로는 아니지만 같은 판정을 우회하지 않게 닫힌 차수 자리를 넘긴다
                got = syncer(*args, **({"closed": list(closed_here)} if closed_here else {}), **kw)
            elif not closed_here:
                got = syncer(*args, entry, **kw)
            else:                                            # 닫힌 차수 자리는 모든 탐색 경로가 한 판정(closed_conflict)으로 쓰도록 넘긴다
                got = syncer(*args, entry, closed=list(closed_here), **kw)
            result, text = got[0], got[1]
            found_at = got[2] if len(got) > 2 else None
        except Exception as e:
            save_progress()
            fails += 1
            nfail += 1
            logging.error(f"대응기한 일정 맞추기 실패: {label} → {shown} — {e}")
            buckets["failed"].append(f"{label}: {shown} — ⚠ 일정 맞추기 실패({e}) — 네이버에서 직접 옮기세요")
            if fails >= SYNC_MAX_FAILS:
                buckets["failed"].append("네이버 오류가 이어져 나머지는 다음에 다시 맞춥니다")
                break
            continue
        logging.info(f"대응기한 일정 맞춤: {label} → {shown} ({result}: {text})")
        fails = 0
        if res is not None:
            if entry.get("cal") and entry.get("name"):
                res[key] = {k: entry[k] for k in ("cal", "name", "subject", "fday") if entry.get(k)}
            else:
                res.pop(key, None)
        mark = fmt_loc(want[0], want[1]) if want[1] else None
        if result in ("ok", "leftover", "moved"):            # 실제로 일정을 확인했다 — 힌트는 다 썼다
            loc = found_at or (want[0], want[1] or as_date(row.get("due")) or day)
            out[key] = fmt_loc(*loc)
            quiet.pop(key, None)
            if hints is not None:
                hints.pop(key, None)
            if seen is not None:
                seen.pop(key, None)
            if result == "leftover":                         # 두 일정이 남은 상태 — 같은 알림이 날마다 반복되지 않게 silenced 에도
                quiet[key] = fmt_loc(*loc)
                buckets["leftover"].append(f"{label}: {text}")
            elif result == "moved":
                buckets["moved_" + want[0]].append(f"{label}: {text}")
            continue
        if result == "stale":                                # 고치는 사이 바뀜 — 아무것도 쓰지 않았고 다음 실행에 다시(기록 그대로)
            buckets["stale"].append(f"{label}: {text}")
            continue
        if found_at and result == "target_exists":           # 날짜는 고쳤으나 MOVE 못 함 — 실제 위치를 기록
            out[key] = fmt_loc(*found_at)
        if result == "target_exists":                        # 충돌(대상에 이미 있음)은 silenced 로 막지 않는다 — 다음 실행에 대상을 다시 확인, 같은 알림 글은 한 번만
            repeat = seen is not None and seen.get(key) == text
            if seen is not None:
                seen[key] = text
            if not repeat:
                buckets["texists"].append(f"{label}: {text}")
            continue
        if result == "closed":                               # 닫힌 차수 충돌은 silenced(영구 건너뜀)에 넣지 않는다 — 조건이 풀리면 다음 실행에 정상 이동. 같은 (목표, 사유)는 한 번만 알린다(seen)
            tag = f"{shown}|{text}"
            repeat = seen is not None and seen.get(key) == tag
            if seen is not None:
                seen[key] = tag
            if not repeat:
                buckets["closed"].append(f"{label}: {text}")
            continue
        if mark:
            quiet[key] = mark                                # 알린 자리만 적는다 — synced 는 그대로
        else:
            quiet[key] = fmt_loc(CAL_COMPLETE, as_date(row.get("due")) or day)      # Complete(날짜 유지) — 캘린더만 같으면 건너뜀
        repeat = False
        if hints and hints.get(key) and seen is not None:    # 못 옮긴 힌트는 남기고 다시 볼 때 같은 알림 글은 반복하지 않는다
            repeat = seen.get(key) == text
            seen[key] = text
        if not repeat:
            buckets[{"complete_pending": "pending", "complete_exists": "cexists", "target_exists": "texists"}.get(result, result)].append(f"{label}: {text}")
    remaining = len(todo) - done
    alerts = []
    for cal in CALENDARS:
        lines = buckets["moved_" + cal]
        if lines:
            alerts.append(Alert(MOVED_TITLES[cal].format(n=len(lines)), lines, day=day))
    for title, lines in ((f"대응기한 일정을 찾지 못함 {len(buckets['missing'])}건", buckets["missing"]),
                         (f"대응기한 일정이 여러 개 — 건드리지 않음 {len(buckets['ambiguous'])}건", buckets["ambiguous"]),
                         (f"같은 제목의 다른 차수 날짜와 겹침 — 건드리지 않음 {len(buckets['conflict'])}건", buckets["conflict"]),
                         (f"닫힌 차수 일정과 겹쳐 건드리지 않음 — 네이버에서 직접 옮기세요 {len(buckets['closed'])}건", buckets["closed"]),
                         (f"이미 있음 — 다른 차수와 같은 일정 {len(buckets['shared'])}건", buckets["shared"]),
                         (f"같은 제목의 다른 차수와 같은 날짜 — 건드리지 않음 {len(buckets['samedate'])}건", buckets["samedate"]),
                         (f"Complete 에 이미 있음 — 확인 {len(buckets['cexists'])}건", buckets["cexists"]),
                         (f"옛 자리에도 일정이 남아 있음 — 직접 지우세요 {len(buckets['leftover'])}건", buckets["leftover"]),
                         (f"Complete 에 있으나 할 일은 진행 중 — ChekPat 에서 완료 처리하세요 {len(buckets['pending'])}건", buckets["pending"]),
                         (f"기록한 일정이 바뀌어 있음 — 건드리지 않음 {len(buckets['changed'])}건", buckets["changed"]),
                         (f"고치는 사이 일정이 바뀜 — 다음에 다시 {len(buckets['stale'])}건", buckets["stale"]),
                         (f"가려는 자리에 이미 일정이 있음 — 옮기지 않음 {len(buckets['texists'])}건", buckets["texists"]),
                         (f"대응기한 일정 맞추기 실패 {nfail}건", buckets["failed"])):
        if lines:
            alerts.append(Alert(title, lines, day=day))
    if remaining:
        logging.info(f"대응기한 일정 맞추기: 나머지 {remaining}차수는 다음 확인 때")
        alerts.append(Alert(f"대응기한 일정 맞추기 {remaining}차수 남음", ["한 번에 맞추는 수를 넘어 나머지는 다음 확인 때 이어서 맞춥니다"], day=day))
    return alerts, out, quiet, (last if remaining else None)


# ── 내부 기한일 경고 ─────────────────────────────────────────────────

def check_internal_deadlines(conn, day: date, today: Optional[date] = None) -> List[Alert]:
    """오늘이 내부 기한(`task_due`)인 진행 중 OA 대응 할 일이 있는 열린 차수 — 공식 기한 경고와 따로 세고 기연 조건은 보지 않는다.
    할 일 표를 못 읽으면 [] (공식 경고는 그대로 돈다)."""
    try:
        with conn.cursor() as cur:
            cur.execute(f"SELECT {_ROUND_COLS} FROM instructions i JOIN rounds p ON p.id = i.round_id JOIN cases r ON r.id = p.case_id"
                        f" WHERE i.status = 'todo' AND i.task_kind IN {_KIND_SQL} AND {_OPEN} AND i.task_due = %s"
                        " ORDER BY r.ref, p.round_n", (day.isoformat(),))
            rows = cur.fetchall()
    except Exception as e:
        logging.warning(f"내부 기한일 경고 {day}: 할 일 조회 실패 — {e}")
        return []
    seen, lines = set(), []
    for r in rows:
        if r["id"] not in seen:
            seen.add(r["id"])
            lines.append(round_label(r))
    if not lines:
        logging.info(f"내부 기한일 경고 {day}: 오늘이 내부 기한인 진행 중 할 일 없음")
        return []
    when = "오늘" if day == (today or date.today()) else day.isoformat()
    return [Alert(f"내부 기한 {when} — 진행 중 할 일 {len(lines)}건", lines, day=day)]


class _KiprisCache:
    """한 번 도는 동안 출원번호마다 KIPRIS 를 한 번만 부른다."""

    def __init__(self, fetch):
        self.fetch, self.got = fetch, {}

    def get(self, row: dict):
        app_no = row.get("app_no") or ""
        if app_no not in self.got:
            try:
                self.got[app_no] = self.fetch(app_no)
            except kipris.KiprisError as e:
                self.got[app_no] = e
        got = self.got[app_no]
        if isinstance(got, Exception):
            raise got
        return got

    def due(self, row: dict) -> Optional[date]:
        return round_due(self.get(row), row.get("stage") or "")


def extension_filed(docs: List[kipris.Document], since: date) -> Optional[kipris.Document]:
    """since(기연 요청일) 이후 접수된 기간연장신청서 가운데 처음 것. 처리 상태(접수중·수리)는 따지지 않는다."""
    for doc in docs:
        received = as_date(doc.receipt_date)
        if _EXT_DOC.search(doc.name) and received and received >= since:
            return doc
    return None



# ── 기연신청서 셈 (의뢰 기록 없이도) ─────────────────────────────────────

_REEXAM_STAGE = re.compile(r"재심사\s*(후\s*)?거절\s*결정")
_DISMISS_STAGE = re.compile(r"보정\s*각하")
_FR_STAGE = re.compile(r"거절\s*결정|final\s*rejection|\bFR\b", re.I)    # ChekPat casefile/store.py `_STAGE_RULES` 와 같은 순서·규칙(재심사 → 보정각하 → 거절결정)


def is_final_rejection(row: dict) -> bool:
    """거절결정·재심사 거절결정 차수인가 — 30일 단위 연장. 거절예고(OA 계열)·보정각하는 아니다. round_kind 가 있으면 그것이 먼저."""
    kind = row.get("round_kind") or ""
    if kind:
        return kind in ("FinalRejection", "Reexam")
    stage = row.get("stage") or ""
    if _REEXAM_STAGE.search(stage):
        return True
    if _DISMISS_STAGE.search(stage):
        return False
    return bool(_FR_STAGE.search(stage))


_PREP_STAGES = ("출원", "심사청구")          # ChekPat casefile/store.py `PREP_STAGES` — 통지서 차수가 아닌 준비 행


def is_prep_row(row: dict) -> bool:
    """준비 행인가(ChekPat `is_prep_stage` 와 같은 판별 + 차수 번호·대응기한·발송일이 모두 없는 행) — 귀속 판단에서 뺀다."""
    stage = unicodedata.normalize("NFC", str(row.get("stage") or "")).strip()
    return stage in _PREP_STAGES or (not row.get("round_n") and not row.get("due_date") and not row.get("issuance_date"))


def round_siblings(cur, row: dict) -> List[dict]:
    """같은 출원번호의 모든 차수(후보 아닌 것·닫힌 것 포함, 준비 행 제외)의 발송일 — 신청서를 한 차수에만 귀속시키는 데 쓴다. DB 만 읽는다."""
    app_no = row.get("app_no")
    if not app_no:
        return []
    cur.execute("SELECT p.id, p.issuance_date, p.due_date, p.stage, p.round_n FROM rounds p JOIN cases r ON r.id = p.case_id WHERE r.app_no = %s", (app_no,))
    return [sib for sib in cur.fetchall() if not is_prep_row(sib)]


def attributed_filings(cur, row: dict, docs: List[kipris.Document]):
    """이 차수에 속하는 기간연장신청서 — 접수일 이전(≤)에 발송된 차수 중 **발송일이 가장 늦은 차수 하나**에만 귀속한다
    (같은 출원번호의 R1·R2 가 모두 후보여도 한 서류로 둘 다 올리지 않는다). 돌려주는 값: (이 차수 것, 귀속 불명).
    같은 출원번호에 (준비 행이 아닌) 발송일 모르는 차수가 하나라도 있으면 그 출원번호의 접수는 어느 차수에도 귀속하지 않고 「귀속 불명」 으로만 —
    부분 귀속(한 차수는 알리고 다른 차수는 올림)은 없다."""
    found = filed_extensions(docs, extension_floor(row))
    if not found:
        return [], []
    if is_prep_row(row):
        return [], []                            # 준비 행은 신청서의 귀속 대상이 아니다
    others = [sib for sib in round_siblings(cur, row) if sib.get("id") != row.get("id")]
    mine = as_date(row.get("issuance_date"))
    if mine is None or any(as_date(sib.get("issuance_date")) is None for sib in others):
        return [], found
    known = [(as_date(sib.get("issuance_date")), sib.get("id")) for sib in others]
    out = []
    for doc in found:
        received = as_date(doc.receipt_date)
        if any(d <= received and (d > mine or (d == mine and str(i) > str(row.get("id")))) for d, i in known):
            continue                             # 더 늦게 발송된 차수가 이 접수일 이전에 있다 — 그 차수의 신청서
        out.append(doc)
    return out, []


def raise_due(cur, row: dict, new: date) -> bool:
    """조건부 쓰기 — 읽은 뒤 다른 쪽이 더 늦은 기한을 적었거나 차수가 닫혔으면 아무것도 쓰지 않는다(ext_status 도 그대로). 썼으면 True."""
    cur.execute("UPDATE rounds p SET p.due_extended = %s, p.ext_status = 'confirmed' WHERE p.id = %s"
                f" AND (p.due_extended IS NULL OR p.due_extended < %s) AND {_OPEN_STRICT}",
                (new.isoformat(), row["id"], new.isoformat()))
    if getattr(cur, "rowcount", 1) == 0:
        logging.warning(f"기한 쓰기 건너뜀(그새 바뀜): {round_label(row)} → {new}")
        return False
    return True


def extension_floor(row: dict) -> Optional[date]:
    """이 차수의 신청서만 세는 하한 — 통지서 발송일 이후, 그리고 대응기한 4개월 전 이후."""
    base = as_date(row.get("due_date"))
    cands = [as_date(row.get("issuance_date")), base - relativedelta(months=EXT_FLOOR_MONTHS) if base else None]
    cands = [d for d in cands if d]
    return max(cands) if cands else None


def filed_extensions(docs: List[kipris.Document], floor: Optional[date]) -> List[kipris.Document]:
    """하한 이후 접수된 기간연장신청서(`[지정기간연장]`·`[법정기간연장]`) — 접수일 기준, 처리 상태(접수중·수리)는 따지지 않는다."""
    out = []
    for doc in docs:
        received = as_date(doc.receipt_date)
        if _EXT_DOC.search(doc.name) and received and (floor is None or received >= floor):
            out.append(doc)
    return sorted(out, key=lambda d: d.receipt_date)


def target_due(row: dict, count: int, default_months: int = DEFAULT_EXT_MONTHS):
    """신청서 `count` 건이 반영된 기한 — 대응기한(due_date)에서 **절대 재계산**(상태 저장 없음, 두 PC 가 돌아도 이중 가산 없음).
    돌려주는 값: (목표 기한, 월수를 가정했나, 경고). OA 는 월 단위(월수 = row.ext_months, 없으면 가정), 거절결정류는 30일 × 건수 최대 2회."""
    base = as_date(row.get("due_date"))
    if base is None or count < 1:
        return None, False, ""
    if is_final_rejection(row):
        if count > FR_MAX_EXTENSIONS:
            return None, False, f"신청서 {count}건 — 30일 연장은 최대 {FR_MAX_EXTENSIONS}회라 이 확인은 기한을 올리지 않음(KIPRIS 반영 기한이 더 늦으면 그것으로 고쳐질 수 있음) — 사람이 확인"
        return base + timedelta(days=FR_DAY_STEP * count), False, ""
    months = row.get("ext_months")
    assumed = not months
    return base + relativedelta(months=int(months or default_months) * count), assumed, ""


HINTS_PER_ROUND = 4                  # 차수마다 남기는 옛 기한 힌트 수


def _hint(hints: Optional[dict], row: dict, *old_days) -> str:
    """바뀐 차수의 옛 기한을 힌트로 남긴다(일정은 건드리지 않는다 — 일정 맞추기가 옮긴다). 알림에 붙일 글을 돌려준다."""
    if hints is None:
        return ""
    new = [d.isoformat() for d in dict.fromkeys(old_days) if d]
    key = str(row["id"])
    hints[key] = list(dict.fromkeys(new + list(hints.get(key, []))))[:HINTS_PER_ROUND]
    return "일정은 일정 맞추기가 옮김"


def check_extensions(conn, day: date, fetch_docs=kipris.fetch_documents, fetch_due=kipris.fetch_due_dates,
                     hints: Optional[dict] = None, drift=True, default_months: int = DEFAULT_EXT_MONTHS) -> List[Alert]:
    """기연을 의뢰한 차수에 기간연장신청서가 들어갔는지 KIPRIS 서류 목록으로 확인한다(+ drift 면 KIPRIS 기한이 바뀐 차수).

    일정은 건드리지 않는다 — 기한이 바뀐 차수의 옛 기한을 `hints`({차수 id: [옛 기한 ISO]}) 에 남기면 일정 맞추기가 옛 일정을 찾는 후보로 쓴다.
    고친 값은 커밋하지 않는다(부르는 쪽이 커밋).
    """
    docs, kip = _KiprisCache(fetch_docs), _KiprisCache(fetch_due)
    confirmed, unconfirmed, failed, drifted, corrected = [], [], [], [], []
    with conn.cursor() as cur:
        cur.execute(f"SELECT {_ROUND_COLS} FROM rounds p JOIN cases r ON r.id = p.case_id"
                    " WHERE p.ext_status IN ('requested', 'unconfirmed') AND (DATE(p.ext_requested_at) BETWEEN %s AND %s"
                    f" OR ({_OPEN_STRICT} AND COALESCE(p.due_extended, p.due_date) BETWEEN %s AND %s))"    # 일찍 의뢰했어도 기한이 다가오면 다시 본다
                    " ORDER BY r.ref, p.round_n",
                    ((day - timedelta(days=EXT_LOOKBACK_DAYS)).isoformat(), day.isoformat(),
                     (day - timedelta(days=EXT_LOOKBACK_DAYS)).isoformat(), (day + timedelta(days=UNCONFIRMED_ALERT_DAYS)).isoformat()))
        requested = cur.fetchall()
        for row in requested:
            label, current = round_label(row), as_date(row.get("due"))
            since = as_date(row.get("ext_requested_at")) or day
            try:
                filed = extension_filed(docs.get(row), since)
            except kipris.KiprisError as e:
                logging.error(f"연장 확인 KIPRIS 실패: {label} — {e}")
                failed.append(f"{label} — KIPRIS 조회 실패({e}), 내일 다시 확인")
                continue
            if not filed:
                if row.get("ext_status") != "unconfirmed":
                    cur.execute("UPDATE rounds SET ext_status = 'unconfirmed' WHERE id = %s", (row["id"],))
                if current is not None and (current - day).days > UNCONFIRMED_ALERT_DAYS:    # 기한이 한참 남았으면 알리지 않음(상태·재확인은 그대로)
                    logging.info(f"기연신청서 제출 확인 안 됨(기한 {current}, 아직 알리지 않음): {label}")
                    continue
                logging.warning(f"기연신청서 제출 확인 안 됨: {label} — {since} 이후 접수된 기간연장신청서 없음")
                unconfirmed.append(f"{label} — {since} 이후 낸 기간연장신청서가 KIPRIS 에 없음")
                continue
            mine, unclear = attributed_filings(cur, row, docs.get(row))
            if not mine:                         # 이 차수에 귀속된 신청서가 없다(다른 차수 것이거나 귀속 불명) — 올리지 않고 확인 못 함으로 둔다
                if row.get("ext_status") != "unconfirmed":
                    cur.execute("UPDATE rounds SET ext_status = 'unconfirmed' WHERE id = %s", (row["id"],))
                reason = "귀속 불명 — 사람이 확인" if unclear else "접수된 신청서가 이 차수 것이 아님(더 늦게 발송된 차수에 귀속)"
                logging.warning(f"기연신청서 귀속 없음: {label} — {reason}")
                unconfirmed.append(f"{label} — {reason}")
                continue
            new, assumed, warn = target_due(row, len(mine), default_months)     # 의뢰 경로도 같은 절대 재계산 — current + months 로 더하지 않는다
            note = f" · 월수를 몰라 {default_months}개월로 가정 — 확인하세요" if assumed else ""
            if warn:
                cur.execute("UPDATE rounds SET ext_status = 'confirmed' WHERE id = %s", (row["id"],))
                change = f"⚠ {warn}"
            elif new and current and new > current:
                if raise_due(cur, row, new):
                    moved = _hint(hints, row, current, as_date(row.get("due_date")))
                    change = f"{current} → {new}{note}" + (f" · {moved}" if moved else "")
                else:
                    change = "기한을 쓰려는 사이 다른 쪽이 바꿔 쓰지 않음 — 다음에 다시 확인"
            else:
                cur.execute("UPDATE rounds SET ext_status = 'confirmed' WHERE id = %s", (row["id"],))
                change = f"기한 {current} 에 이미 반영돼 있음"
            text = f"기연신청서 {filed.receipt_date} {filed.status} · {change}"
            logging.info(f"기연신청서 제출 확인: {label} — {text}")
            confirmed.append(f"{label}: {text}")

        if drift:
            done = {r["id"] for r in requested}
            cur.execute(f"SELECT {_ROUND_COLS} FROM rounds p JOIN cases r ON r.id = p.case_id"
                        f" WHERE {_OPEN_STRICT} AND (p.ext_status IS NULL OR p.ext_status <> 'requested')"
                        " AND COALESCE(p.due_extended, p.due_date) BETWEEN %s AND %s"
                        " AND r.app_no IS NOT NULL AND r.app_no <> '' ORDER BY r.ref, p.round_n",
                        ((day - timedelta(days=DRIFT_BEHIND_DAYS)).isoformat(),
                         (day + timedelta(days=DRIFT_AHEAD_DAYS)).isoformat()))
            for row in cur.fetchall():
                if row["id"] in done:
                    continue
                label, current = round_label(row), as_date(row.get("due"))
                try:
                    new = kip.due(row)
                except kipris.KiprisError as e:
                    logging.error(f"기한 변경 확인 KIPRIS 실패: {label} — {e}")
                    continue
                # 늘었거나, 월수로 셈한 연장 기한이 KIPRIS 에 반영된 기한(처음 기한보다 늦음)과 다르면 고친다
                floor = min(d for d in (current, as_date(row.get("due_date"))) if d) if current else None
                if not (current and new and new != current and new > floor):
                    continue
                status = "confirmed" if row.get("ext_status") == "unconfirmed" else row.get("ext_status")
                cur.execute(f"UPDATE rounds p SET p.due_extended = %s, p.ext_status = %s WHERE p.id = %s AND {_OPEN_STRICT}",
                            (new.isoformat(), status or None, row["id"]))
                if getattr(cur, "rowcount", 1) == 0:     # 그새 닫혔다 — 쓰지 않는다
                    logging.warning(f"KIPRIS 기한 보정 건너뜀(그새 닫힘): {label} → {new}")
                    continue
                moved = _hint(hints, row, current, as_date(row.get("due_date")))
                line = f"{label}: {current} → {new}" + (f" · {moved}" if moved else "")
                if row.get("ext_status") == "confirmed":
                    logging.info(f"연장 기한을 KIPRIS 반영 기한으로 고침: {label} {current} → {new} ({moved})")
                    corrected.append(line)
                else:
                    logging.info(f"기연 요청 없이 KIPRIS 기한이 바뀜: {label} {current} → {new} ({moved})")
                    drifted.append(line)

    if not (requested or drifted or corrected):
        logging.info(f"연장 확인 {day}: 기연 의뢰한 차수 없음")
    alerts = []
    for title, lines in ((f"기연신청서 제출 확인 안 됨 {len(unconfirmed)}건", unconfirmed),
                         (f"기간연장 확인 실패 {len(failed)}건", failed),
                         (f"기연신청서 제출 확인 {len(confirmed)}건", confirmed),
                         (f"기연 요청 없이 대응기한이 바뀜 {len(drifted)}건", drifted),
                         (f"연장 기한이 KIPRIS 와 달라 고침 {len(corrected)}건", corrected)):
        if lines:
            alerts.append(Alert(title, lines, day=day))
    return alerts


def unrequested_extensions(conn, day: date, fetch_docs=kipris.fetch_documents, hints: Optional[dict] = None,
                           default_months: int = DEFAULT_EXT_MONTHS) -> List[Alert]:
    """ChekPat 에서 기연을 의뢰하지 않았어도 KIPRIS 서류 목록에 기간연장신청서가 접수돼 있으면 새 기한을 적는다(접수일 기준 — 수리 여부 무시).
    후보: 의뢰 중이 아닌(ext_status NULL/''/confirmed) 열린 차수 중 기한이 [day-2, day+3]. 목표 > 현재일 때만 올린다(내리지 않음).
    일정은 건드리지 않는다 — 옛 기한을 `hints` 에 남기면 같은 17:00 의 일정 맞추기가 옮긴다. 고친 값은 커밋하지 않는다(부르는 쪽이 커밋)."""
    docs = _KiprisCache(fetch_docs)
    raised, warned, failed, unclear_lines = [], [], [], []
    with conn.cursor() as cur:
        cur.execute(f"SELECT {_ROUND_COLS} FROM rounds p JOIN cases r ON r.id = p.case_id"
                    f" WHERE {_OPEN_STRICT} AND (p.ext_status IS NULL OR p.ext_status IN ('', 'confirmed'))"
                    " AND p.due_date IS NOT NULL AND COALESCE(p.due_extended, p.due_date) BETWEEN %s AND %s"
                    " AND r.app_no IS NOT NULL AND r.app_no <> '' ORDER BY r.ref, p.round_n",
                    ((day - timedelta(days=UNREQ_BEHIND_DAYS)).isoformat(), (day + timedelta(days=UNREQ_AHEAD_DAYS)).isoformat()))
        for row in cur.fetchall():
            label, current = round_label(row), as_date(row.get("due"))
            try:
                filed, unclear = attributed_filings(cur, row, docs.get(row))
            except kipris.KiprisError as e:
                logging.error(f"의뢰 없는 기연 확인 KIPRIS 실패: {label} — {e}")
                failed.append(f"{label} — KIPRIS 조회 실패({e}), 내일 다시 확인")
                continue
            if unclear:
                logging.warning(f"기연신청서 귀속 불명: {label}")
                unclear_lines.append(f"{label} — 접수일 {', '.join(d.receipt_date for d in unclear)} · 귀속 불명 — 사람이 확인")
            if not filed:
                continue
            new, assumed, warn = target_due(row, len(filed), default_months)
            if warn:
                logging.warning(f"기연신청서 건수 초과: {label} — {warn}")
                warned.append(f"{label}: {warn}")
                continue
            if not (new and current and new > current):
                continue                         # 이미 반영돼 있다 — 변화 없음
            if not raise_due(cur, row, new):
                continue                         # 그새 다른 쪽이 더 늦게 적었거나 닫혔다 — 아무것도 안 쓴다
            moved = _hint(hints, row, current, as_date(row.get("due_date")))
            note = f" · 월수를 몰라 {default_months}개월로 가정 — 확인하세요" if assumed else ""
            line = (f"{label}: 접수일 {', '.join(d.receipt_date for d in filed)}, 새 기한 {current} → {new}{note}"
                    + (f" · {moved}" if moved else ""))
            logging.info(f"의뢰 없이 접수된 기연신청서 반영: {line}")
            raised.append(line)
    alerts = []
    for title, lines in ((f"기간연장 확인 실패 {len(failed)}건", failed),
                         (f"기연신청서 귀속 불명 — 사람이 확인 {len(unclear_lines)}건", unclear_lines),
                         (f"기연신청서 건수 초과 — 이 확인은 기한을 올리지 않음 {len(warned)}건", warned),
                         (f"의뢰 없이 접수된 기연신청서 반영 {len(raised)}건", raised)):
        if lines:
            alerts.append(Alert(title, lines, day=day))
    return alerts


# ── 한 번 돌기 ───────────────────────────────────────────────────────

class Watcher:
    """tick(now) 을 자주(1분마다) 부르면 정한 시각이 지난 확인을 돌린다. 스레드 하나에서만 부른다."""

    def __init__(self, state_path: str, times_fn: Callable[[], dict], connect=None, fetch_due=None,
                 fetch_docs=None,
                 sync_factory: Optional[Callable[[], Callable]] = None, default_months_fn: Optional[Callable[[], int]] = None):
        self.state_path = state_path
        self.times_fn = times_fn
        self.connect = connect or db.connect
        self.fetch_due = fetch_due or kipris.fetch_due_dates
        self.fetch_docs = fetch_docs or kipris.fetch_documents
        self.sync_factory = sync_factory
        self.default_months_fn = default_months_fn
        self._retry_at: Optional[datetime] = None

    def default_months(self) -> int:
        try:
            return max(1, int(self.default_months_fn())) if self.default_months_fn else DEFAULT_EXT_MONTHS
        except (TypeError, ValueError):
            return DEFAULT_EXT_MONTHS

    def pending(self, now: Optional[datetime] = None):
        now = now or datetime.now()
        if self._retry_at and now < self._retry_at:
            return []
        return due_runs(load_state(self.state_path), now, parse_times(self.times_fn()))

    def tick(self, now: Optional[datetime] = None) -> List[Alert]:
        now = now or datetime.now()
        runs = self.pending(now)
        if not runs:
            return []
        last_ext = max((day for kind, day, _late in runs if kind == "ext"), default=None)
        syncers = []

        def syncer(row, olds, new_day, others=(), rec=None, closed=(), own=None):
            if not syncers:
                syncers.append(self.sync_factory())
            kw = {**({"closed": closed} if closed else {}), **({"own": own} if own else {})}
            return syncers[0](row, olds, new_day, others, rec, **kw)

        alerts = []
        for kind, day, late in runs:
            synced_new = silenced_new = hints = res_new = seen_new = cursor_new = None
            try:
                conn = self.connect()
                try:
                    if kind == "warn":
                        got = check_deadlines(conn, day, now.date(), self.fetch_docs, self.default_months()) + check_internal_deadlines(conn, day, now.date())
                    else:
                        hints = dict(load_state(self.state_path).get("prev") or {})
                        before = {k: list(v) for k, v in hints.items()}
                        got = unrequested_extensions(conn, day, self.fetch_docs, hints, self.default_months())
                        got += check_extensions(conn, day, self.fetch_docs, self.fetch_due, hints, drift=(day == last_ext),
                                                default_months=self.default_months())
                        if hints != before:              # 옛 기한은 DB 커밋·일정 이동 **앞서** 파일에 — 못 쓰면 커밋하지 않고 다음에 다시
                            st0 = load_state(self.state_path)
                            st0["prev"] = hints
                            if not save_state(self.state_path, st0):
                                raise RuntimeError("옛 기한 힌트를 상태 파일에 저장하지 못함")
                    conn.commit()                        # DB 먼저 — 일정이 DB 보다 앞서가지 않게(커밋이 실패하면 일정은 옮기지 않는다)
                    if kind == "ext" and self.sync_factory and day == last_ext:   # 연장 확인을 마친 뒤 일정을 DB 기한에 맞춘다
                        st = load_state(self.state_path)
                        res_new = {k: dict(v) for k, v in (st.get("res") or {}).items() if isinstance(v, dict)}
                        seen_new = dict(st.get("prev_seen") or {})
                        try:
                            sync_alerts, synced_new, silenced_new, cursor_new = sync_calendar(
                                conn, day, st.get("synced"), syncer, st.get("silenced"), st.get("sync_cursor"), hints,
                                res_new, seen_new)
                            got += sync_alerts
                        except Exception as e:           # DB 는 이미 커밋했다 — 일정 맞추기 실패는 알리고 다음에 다시
                            logging.error(f"일정 맞추기 실패: {e}")
                            got.append(Alert("대응기한 일정 맞추기 실패", [str(e)], day=day))
                finally:
                    conn.close()
            except Exception as e:
                self._retry_at = now + RETRY_AFTER
                logging.warning(f"{KIND_NAMES[kind]}({day}) 을(를) 하지 못했습니다 — {RETRY_AFTER.seconds // 60}분 뒤 다시: {e}")
                break
            logging.info(f"{KIND_NAMES[kind]} {day} 마침" + (" (따라잡기)" if late else ""))
            for a in got:
                a.late = late
            alerts += got
            state = load_state(self.state_path)
            state[kind] = day.isoformat()
            if hints is not None:                    # 연장 확인이 남긴 옛 기한 — 일정 맞추기가 소비하고 남은 것만
                if hints:
                    state["prev"] = hints
                else:
                    state.pop("prev", None)
            if res_new is not None:
                state["res"] = res_new
                if seen_new:
                    state["prev_seen"] = seen_new
                else:
                    state.pop("prev_seen", None)
            if synced_new is not None:
                state["synced"], state["silenced"] = synced_new, silenced_new
                if cursor_new:
                    state["sync_cursor"] = cursor_new
                else:
                    state.pop("sync_cursor", None)
            if not save_state(self.state_path, state):
                # 일정은 이미 고쳤을 수 있다 — 기록을 못 남겼으니 다시 돈다(다시 볼 때 날짜가 이미 반영돼 있으면 정상으로 따라간다)
                self._retry_at = now + RETRY_AFTER
                alerts.append(Alert("상태 파일을 저장하지 못함 — 다시 확인", ["일정 기록이 어긋날 수 있어 잠시 뒤 다시 맞춥니다"], day=day))
                break
        return alerts


def deliver(alerts: List[Alert], notify: Optional[Callable[[str, str], None]]) -> None:
    """알림 — 로그(History 탭) · 앱 알림 창(notify). 예외를 내지 않는다."""
    for a in alerts:
        title, text = a.full_title, a.text
        logging.warning(f"[기한 확인] {title}\n  " + "\n  ".join(a.lines))
        if notify:
            try:
                notify(title, text)
            except Exception as e:
                logging.error(f"알림 창 실패: {e}")
