"""기한 확인(deadline_watch.py)·네이버 일정 옮기기·알림(naver_cal.py) 테스트 — NAS·KIPRIS·네이버는 가짜."""

import os
import types
import tempfile
import unittest
from datetime import date, datetime, time, timedelta
from unittest.mock import MagicMock, patch

# test_calendar 가 (없으면) win32com·PySide6 를 가짜로 끼우고 임시 데이터 폴더를 정한다 — main 보다 먼저 들인다
import test_calendar  # noqa: F401

import deadline_watch as dw  # noqa: E402
import kipris  # noqa: E402
import main  # noqa: E402
import naver_cal  # noqa: E402

TIMES = {"warn": time(12, 0), "ext": time(17, 0)}


class FakeCursor:
    def __init__(self, conn):
        self.conn = conn
        self._rows = []

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def execute(self, sql, params=None):
        self.conn.executed.append((sql, params))
        self._rows = self.conn.respond(sql, params) if sql.startswith("SELECT") else []
        self.rowcount = len(self._rows) if sql.startswith("SELECT") else self.conn.update_rowcount
        return 1

    def fetchall(self):
        return list(self._rows)


class FakeConn:
    """SELECT 는 respond(sql, params) 가 돌려준 줄, UPDATE 는 기록만."""

    def __init__(self, respond):
        self.respond = respond
        self.executed = []
        self.update_rowcount = 1
        self.commits = 0
        self.closed = False

    def cursor(self):
        return FakeCursor(self)

    def commit(self):
        self.commits += 1

    def close(self):
        self.closed = True

    def updates(self):
        return [(sql, params) for sql, params in self.executed if sql.startswith("UPDATE")]


def _round(id_, ref="PA-2T8084", stage="의견제출통지서", due_date=date(2026, 10, 24), due_extended=None,
           ext_status=None, app_no="10-2025-7000694", round_n=2, ext_requested_at=None, ext_months=None, issuance_date="2026-08-01", round_kind=None):
    return {"issuance_date": issuance_date, "round_kind": round_kind, "id": id_, "ref": ref, "app_no": app_no, "stage": stage, "round_n": round_n, "due_date": due_date,
            "due_extended": due_extended, "ext_status": ext_status, "ext_requested_at": ext_requested_at,
            "ext_months": ext_months, "due": due_extended or due_date}


def _notice(due, title="의견제출통지서", send="9520260000001"):
    return kipris.Notice(send_number=send, title=title, due_date=due)


EXT_NAME = "[지정기간연장]기간 연장신청서·기간 단축신청서·기간 경과 구제신청서·절차 계속신청서"


def _doc(received, name=EXT_NAME, status="접수중"):
    return kipris.Document(name=name, receipt_date=received, status=status, number="1-1-2026-1315776-24")


class TestDueRuns(unittest.TestCase):
    def test_first_run_only_today_passed(self):
        runs = dw.due_runs({}, datetime(2026, 10, 24, 12, 5), TIMES)
        self.assertEqual(runs, [("warn", date(2026, 10, 24), False)])

    def test_catch_up_after_pc_off(self):
        """10-22 연장 확인까지 마치고 꺼졌다가 10-24 09:00 에 켬 — 10-23 둘 다 늦은 알림, 10-24 는 아직"""
        state = {"warn": "2026-10-22", "ext": "2026-10-22"}
        runs = dw.due_runs(state, datetime(2026, 10, 24, 9, 0), TIMES)
        self.assertEqual(runs, [("warn", date(2026, 10, 23), True), ("ext", date(2026, 10, 23), True)])

    def test_grace_and_done(self):
        state = {"warn": "2026-10-23", "ext": "2026-10-23"}
        self.assertEqual(dw.due_runs(state, datetime(2026, 10, 24, 17, 9), TIMES),
                         [("warn", date(2026, 10, 24), True), ("ext", date(2026, 10, 24), False)])
        state = {"warn": "2026-10-24", "ext": "2026-10-24"}
        self.assertEqual(dw.due_runs(state, datetime(2026, 10, 24, 23, 0), TIMES), [])

    def test_catch_up_limited(self):
        runs = dw.due_runs({"warn": "2026-01-01", "ext": "2026-01-01"}, datetime(2026, 10, 24, 8, 0), TIMES)
        self.assertEqual(min(d for _k, d, _l in runs), date(2026, 10, 24) - timedelta(days=dw.CATCHUP_DAYS))

    def test_parse_times(self):
        self.assertEqual(dw.parse_times({"warn": "9:30", "ext": "25:00"}), {"warn": time(9, 30), "ext": time(17, 0)})
        self.assertEqual(dw.parse_times(None), TIMES)


class TestCheckDeadlines(unittest.TestCase):
    def test_alert_rows(self):
        rows = [_round(1), _round(2, ref="PA-2T9001", stage="거절결정서", round_n=1, ext_status="unconfirmed")]
        conn = FakeConn(lambda sql, params: rows)
        alerts = dw.check_deadlines(conn, date(2026, 10, 24), today=date(2026, 10, 24))
        sql, params = conn.executed[0]
        self.assertEqual(params, ("2026-10-24",))
        self.assertIn("COALESCE(p.due_extended, p.due_date) = %s", sql)
        self.assertIn("p.submitted_date IS NULL", sql)
        self.assertIn("NOT IN ('completed', 'allowed', 'abandoned')", sql)
        self.assertIn("p.status IS NULL OR", sql)  # status 가 비어 있는 옛 차수도
        self.assertEqual(len(alerts), 1)
        self.assertEqual(alerts[0].title, "대응기한 오늘 — 제출·기연 없음 2건")
        self.assertEqual(alerts[0].lines, ["PA-2T8084 R2 의견제출통지서",
                                           "PA-2T9001 R1 거절결정서 — 기연 의뢰했으나 기연신청서 제출 확인 안 됨"])

    def test_nothing_no_alert(self):
        self.assertEqual(dw.check_deadlines(FakeConn(lambda s, p: []), date(2026, 10, 24)), [])

    def test_late_title(self):
        a = dw.Alert("대응기한 2026-10-23 — 제출·기연 없음 1건", ["x"], late=True, day=date(2026, 10, 23))
        self.assertEqual(a.full_title, "늦은 알림(10-23) · 대응기한 2026-10-23 — 제출·기연 없음 1건")


class TestCheckExtensions(unittest.TestCase):
    DAY = date(2026, 10, 23)
    ASKED = datetime(2026, 10, 23, 10, 30)

    def _conn(self, requested, drift=(), tasks=()):
        def respond(sql, params):
            if "FROM instructions" in sql:
                return list(tasks)
            return list(requested) if "ext_status IN ('requested', 'unconfirmed')" in sql else list(drift)
        return FakeConn(respond)

    def _asked(self, id_=7, **kw):
        kw.setdefault("due_date", date(2026, 11, 23))
        kw.setdefault("ext_status", "requested")
        return _round(id_, ext_requested_at=self.ASKED, **kw)

    def test_filed_today_leaves_hint_for_sync(self):
        """10-2021-7008131 처럼 — 옛 연장신청서(수리)는 빼고, 그날 낸 것(접수중)으로 확인. 일정은 건드리지 않고 옛 기한을 힌트로 남긴다"""
        conn = self._conn([self._asked(ext_months=1)])
        hints = {}
        docs = [_doc("2024-11-18", status="수리"), _doc("2026-10-23")]
        alerts = dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: docs, hints=hints, drift=False)
        self.assertEqual([u[1][:2] for u in conn.updates()], [("2026-12-23", 7)])
        self.assertIn("p.due_extended < %s", conn.updates()[0][0])
        self.assertEqual(hints, {"7": ["2026-11-23"]})
        self.assertEqual([a.title for a in alerts], ["기연신청서 제출 확인 1건"])
        self.assertIn("기연신청서 2026-10-23 접수중 · 2026-11-23 → 2026-12-23 · 일정은 일정 맞추기가 옮김", alerts[0].lines[0])
        sql, params = conn.executed[0]
        self.assertIn("DATE(p.ext_requested_at) BETWEEN %s AND %s", sql)
        self.assertIn("p.ext_months", sql)
        self.assertEqual(params, ("2026-10-16", "2026-10-23", "2026-10-16", "2026-10-26"))

    def test_extension_check_never_queries_tasks_or_touches_calendar(self):
        """x1 삭제 ③ — 연장 확인은 일정도 할 일 표도 건드리지 않는다(DB 와 힌트만)."""
        conn = self._conn([self._asked(ext_months=1)], tasks=[_task(7, "todo", date(2026, 12, 1))])
        hints = {}
        dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: [_doc("2026-10-23")], hints=hints, drift=False)
        self.assertFalse(any("FROM instructions" in sql for sql, _p in conn.executed))
        self.assertEqual(hints, {"7": ["2026-11-23"]})

    def test_drift_leaves_hint(self):
        row = _round(9, due_date=date(2026, 10, 24))
        conn = self._conn([], [row])
        hints = {}
        alerts = dw.check_extensions(conn, self.DAY, fetch_due=lambda app: [_notice("2026-11-24")], hints=hints, drift=True)
        self.assertEqual(len(conn.updates()), 1)                                    # DB(due_extended)는 고친다
        self.assertEqual(hints, {"9": ["2026-10-24"]})
        self.assertIn("일정은 일정 맞추기가 옮김", alerts[0].lines[0])

    def test_hints_merge_and_cap(self):
        conn = self._conn([self._asked(ext_months=1, due_extended=date(2026, 12, 23))])
        hints = {"7": ["2026-01-01", "2026-02-01", "2026-03-01", "2026-04-01", "2026-05-01"]}
        dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: [_doc("2026-10-01"), _doc("2026-10-23")], hints=hints, drift=False)
        self.assertEqual(len(hints["7"]), dw.HINTS_PER_ROUND)
        self.assertEqual(hints["7"][:2], ["2026-12-23", "2026-11-23"])               # 새 옛 기한이 앞

    def test_not_filed_is_unconfirmed(self):
        """요청일 전의 연장신청서·연장승인서는 이번 기연이 아니다"""
        conn = self._conn([self._asked(ext_months=1, due_date=date(2026, 10, 26))])      # 기한 3일 남음 — 알림 대상
        docs = [_doc("2026-10-20"), _doc("2026-10-23", name="법정기간연장승인서", status="발송처리완료")]
        alerts = dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: docs, hints={}, drift=False)
        self.assertEqual(conn.updates(), [("UPDATE rounds SET ext_status = 'unconfirmed' WHERE id = %s", (7,))])
        self.assertEqual(alerts[0].title, "기연신청서 제출 확인 안 됨 1건")
        self.assertIn("2026-10-23 이후 낸 기간연장신청서가 KIPRIS 에 없음", alerts[0].lines[0])

    def test_unconfirmed_rechecked_next_day(self):
        """17:00 뒤에 냈으면 다음 날 확인된다. 아직 없으면 다시 알리되 DB 는 그대로"""
        row = self._asked(ext_status="unconfirmed", ext_months=2)
        conn = self._conn([row])
        alerts = dw.check_extensions(conn, date(2026, 10, 24), fetch_docs=lambda app: [_doc("2026-10-23")],
                                     hints=None, drift=False)
        self.assertEqual(conn.updates()[0][1][:2], ("2027-01-23", 7))
        self.assertEqual(alerts[0].title, "기연신청서 제출 확인 1건")
        row["due"] = row["due_date"] = date(2026, 10, 26)
        conn = self._conn([row])
        alerts = dw.check_extensions(conn, date(2026, 10, 24), fetch_docs=lambda app: [], hints=None, drift=False)
        self.assertEqual(conn.updates(), [])
        self.assertEqual(alerts[0].title, "기연신청서 제출 확인 안 됨 1건")

    def test_unconfirmed_alert_only_when_due_within_3_days(self):
        """12-14 — 기한이 3일 넘게 남았으면 알림·WARNING 없이 INFO 만(상태 전이는 그대로), 3일·0일·지남·기한 없음은 알린다."""
        day = date(2026, 10, 23)
        for delta, alerted in ((4, False), (3, True), (0, True), (-5, True), (None, True)):
            due = None if delta is None else day + timedelta(days=delta)
            conn = self._conn([self._asked(due_date=due, ext_months=1)])
            with self.assertLogs(level="INFO") as cm:
                alerts = dw.check_extensions(conn, day, fetch_docs=lambda app: [], hints=None, drift=False)
            self.assertEqual(len(alerts) == 1, alerted, delta)
            self.assertEqual(any(r.levelname == "WARNING" for r in cm.records), alerted, delta)
            self.assertEqual(conn.updates(), [("UPDATE rounds SET ext_status = 'unconfirmed' WHERE id = %s", (7,))], delta)

    def _windowed(self, rows):
        """SELECT 의 두 창(의뢰일 / 기한+열림)을 파이썬으로 흉내 내는 가짜 — 창 조건이 SQL 에 실제로 있어야 통과한다."""
        def respond(sql, params):
            if "FROM instructions" in sql:
                return []
            if "ext_status IN ('requested', 'unconfirmed')" not in sql:
                return []
            a, b, c, d = params
            out = []
            for r in rows:
                asked = r["ext_requested_at"].date().isoformat() if r["ext_requested_at"] else None
                due = r["due"].isoformat() if r["due"] else None
                closed = r.get("status") in dw.CLOSED_STATUSES or r.get("closed_date")
                if (asked and a <= asked <= b) or (not closed and due and c <= due <= d):
                    out.append(r)
            return out
        return FakeConn(respond)

    def test_early_request_is_looked_up_by_due_window(self):
        """12-14 — 의뢰가 14일 전이어도 기한 창 안이면 조회: 4일 남음→조용, 3일·0일·지남(7일)→알림, 8일 지남→조회 안 함."""
        day, asked = date(2026, 10, 23), datetime(2026, 10, 9, 9, 0)
        calls = []
        for delta, looked, alerted in ((4, False, False), (3, True, True), (0, True, True), (-7, True, True), (-8, False, False)):
            row = _round(7, due_date=day + timedelta(days=delta), ext_status="requested", ext_requested_at=asked, ext_months=1)
            conn = self._windowed([row])
            calls.clear()
            alerts = dw.check_extensions(conn, day, fetch_docs=lambda app: calls.append(app) or [], hints=None, drift=False)
            self.assertEqual(bool(calls), looked, delta)
            self.assertEqual(len(alerts) == 1, alerted, delta)
        row = _round(7, due_date=day + timedelta(days=4), ext_status="requested", ext_requested_at=asked, ext_months=1)
        conn = self._windowed([row])
        with self.assertLogs(level="INFO") as cm:
            self.assertEqual(dw.check_extensions(conn, day, fetch_docs=lambda app: [], hints=None, drift=False), [])
        self.assertFalse(any(r.levelname == "WARNING" for r in cm.records))

    def test_closed_rounds_not_looked_up_by_due_window(self):
        day, asked = date(2026, 10, 23), datetime(2026, 10, 9, 9, 0)
        for extra in ({"status": "completed"}, {"status": "abandoned"}, {"closed_date": date(2026, 10, 20)}):
            row = dict(_round(7, due_date=day, ext_status="unconfirmed", ext_requested_at=asked), **extra)
            calls = []
            alerts = dw.check_extensions(self._windowed([row]), day, fetch_docs=lambda app: calls.append(app) or [], hints=None, drift=False)
            self.assertEqual((calls, alerts), ([], []), extra)

    def test_select_has_no_duplicate_when_both_windows_match(self):
        day = date(2026, 10, 23)
        row = _round(7, due_date=day, ext_status="requested", ext_requested_at=datetime(2026, 10, 22, 9, 0), ext_months=1)
        alerts = dw.check_extensions(self._windowed([row]), day, fetch_docs=lambda app: [], hints=None, drift=False)
        self.assertEqual(len(alerts[0].lines), 1)

    def test_quiet_unconfirmed_still_raises_when_filing_appears(self):
        """조용히 둔 unconfirmed 도 신청서가 나중에 보이면 기존대로 올린다."""
        row = self._asked(ext_status="unconfirmed", ext_months=1, due_date=date(2026, 11, 23))
        conn = self._conn([row])
        alerts = dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: [_doc("2026-10-23")], hints=None, drift=False)
        self.assertEqual(conn.updates()[0][1][:2], ("2026-12-23", 7))
        self.assertEqual(alerts[0].title, "기연신청서 제출 확인 1건")

    def test_months_unknown_assumes_default_and_says_so(self):
        """12-14 ext_fix — 월수를 모르면 기본 1개월을 가정해(절대 재계산) 올리고 알림에 가정이라고 적는다."""
        conn = self._conn([self._asked()])
        hints = {}
        alerts = dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: [_doc("2026-10-23")], hints=hints,
                                     drift=False)
        self.assertEqual(conn.updates()[0][1][:2], ("2026-12-23", 7))
        self.assertIn("1개월로 가정", alerts[0].lines[0])

    def test_statutory_extension_counts(self):
        """거절결정 뒤 기간은 「[법정기간연장]…」"""
        conn = self._conn([self._asked(stage="거절결정서", ext_months=1)])
        name = "[법정기간연장]기간 연장신청서·기간 단축신청서·기간 경과 구제신청서·절차 계속신청서"
        dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: [_doc("2026-10-23", name=name, status="수리")],
                            hints=None, drift=False)
        self.assertEqual(conn.updates()[0][1][:2], ("2026-12-23", 7))

    def test_kipris_failure_keeps_requested(self):
        conn = self._conn([self._asked()])

        def fail(app):
            raise kipris.KiprisError("연결 실패")
        alerts = dw.check_extensions(conn, self.DAY, fetch_docs=fail, hints={}, drift=False)
        self.assertEqual(conn.updates(), [])
        self.assertEqual(alerts[0].title, "기간연장 확인 실패 1건")

    def test_second_extension_adds_to_extended(self):
        conn = self._conn([self._asked(due_extended=date(2026, 12, 23), ext_months=1)])
        hints = {}
        dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: [_doc("2026-10-01"), _doc("2026-10-23")], hints=hints, drift=False)
        self.assertEqual(conn.updates()[0][1][:2], ("2027-01-23", 7))         # 절대 재계산: 11-23 + 신청서 2건 × 1개월
        self.assertEqual(hints["7"], ["2026-12-23", "2026-11-23"])

    def test_drift_without_request(self):
        requested = [self._asked(due_date=date(2026, 11, 2))]
        drift = [_round(7, due_date=date(2026, 11, 2)),           # 위에서 본 차수 — 다시 보지 않는다
                 _round(8, ref="PA-2T9001", app_no="10-2024-0000001", due_date=date(2026, 10, 30)),
                 _round(9, ref="PA-2T9002", app_no="10-2024-0000002", due_date=date(2026, 10, 30),
                        ext_status="unconfirmed"),
                 _round(10, ref="PA-2T9003", app_no="10-2024-0000003", due_date=date(2026, 10, 30))]
        dues = {"10-2024-0000001": "2026-11-30", "10-2024-0000002": "2026-11-30", "10-2024-0000003": "2026-10-30"}
        calls = []

        def fetch(app):
            calls.append(app)
            return [_notice(dues[app])]
        conn = self._conn(requested, drift)
        alerts = dw.check_extensions(conn, self.DAY, fetch_docs=lambda app: [], fetch_due=fetch,
                                     hints={})
        self.assertEqual(calls, ["10-2024-0000001", "10-2024-0000002", "10-2024-0000003"])
        ups = conn.updates()
        self.assertEqual(ups[0], ("UPDATE rounds SET ext_status = 'unconfirmed' WHERE id = %s", (7,)))
        self.assertEqual(ups[1][1], ("2026-11-30", None, 8))
        self.assertIn("p.closed_date IS NULL", ups[1][0])
        self.assertEqual(ups[2][1], ("2026-11-30", "confirmed", 9))
        self.assertEqual(len(ups), 3)
        drift_sql, drift_params = conn.executed[2]
        self.assertIn("p.ext_status <> 'requested'", drift_sql)
        self.assertEqual(drift_params, ("2026-10-16", "2026-10-30"))
        self.assertEqual(alerts[-1].title, "기연 요청 없이 대응기한이 바뀜 2건")

    def test_drift_corrects_counted_extension(self):
        """월수로 셈한 12-23 이 KIPRIS 수리 뒤 12-20 이면 고친다. KIPRIS 가 아직 처음 기한(11-23)이면 두고 본다"""
        row = _round(7, due_date=date(2026, 11, 23), due_extended=date(2026, 12, 23), ext_status="confirmed")
        for kipris_due, expect in (("2026-12-20", [("2026-12-20", "confirmed", 7)]), ("2026-11-23", []),
                                   ("2026-12-23", [])):
            conn = self._conn([], [row])
            hints = {}
            alerts = dw.check_extensions(conn, date(2026, 12, 10), fetch_docs=lambda app: [],
                                         fetch_due=lambda app: [_notice(kipris_due)], hints=hints)
            self.assertEqual([p for _s, p in conn.updates()], expect)
            if expect:
                self.assertEqual(hints, {"7": ["2026-12-23", "2026-11-23"]})
                self.assertEqual(alerts[-1].title, "연장 기한이 KIPRIS 와 달라 고침 1건")
            else:
                self.assertEqual(alerts, [])

    def test_one_kipris_call_per_app_no(self):
        rows = [self._asked(1), self._asked(2, round_n=3)]
        fetch = MagicMock(return_value=[_doc("2026-10-23")])
        dw.check_extensions(self._conn(rows), self.DAY, fetch_docs=fetch, hints=None, drift=False)
        fetch.assert_called_once_with("10-2025-7000694")

    def test_parse_documents(self):
        xml = ("<response><header><successYN>Y</successYN><resultCode>00</resultCode></header><body><item>"
               "<biblioSummaryInfo><applicationNumber>1020217008131</applicationNumber>"
               "<finalDisposal>거절결정 후 재심사중</finalDisposal></biblioSummaryInfo>"
               "<legalStatusInfoArray><legalStatusInfo><commonCodeName>수리 (Accepted)</commonCodeName>"
               "<documentEngName/><documentName>[지정기간연장]기간 연장신청서</documentName>"
               "<receiptDate>2024.11.18</receiptDate><receiptNumber>1-1-2024-1262771-06</receiptNumber>"
               "</legalStatusInfo><legalStatusInfo><commonCodeName>접수중 (On receiving)</commonCodeName>"
               "<documentEngName/><documentName>" + EXT_NAME + "</documentName>"
               "<receiptDate>2026.10.23</receiptDate><receiptNumber>1-1-2026-1315776-24</receiptNumber>"
               "</legalStatusInfo></legalStatusInfoArray></item></body></response>")
        docs = kipris.parse_documents(xml)
        self.assertEqual(docs, [kipris.Document("[지정기간연장]기간 연장신청서", "2024-11-18", "수리", "1-1-2024-1262771-06"),
                                kipris.Document(EXT_NAME, "2026-10-23", "접수중", "1-1-2026-1315776-24")])
        self.assertEqual(dw.extension_filed(docs, date(2026, 10, 23)), docs[1])
        self.assertIsNone(dw.extension_filed(docs, date(2026, 10, 24)))

    def test_round_due_by_stage(self):
        notices = [_notice("2026-11-02", "의견제출통지서", "9520260000001"),
                   _notice("2027-01-05", "거절결정서", "9520260000009")]
        self.assertEqual(dw.round_due(notices, "의견제출통지서"), date(2026, 11, 2))
        self.assertEqual(dw.round_due(notices, "OA"), date(2026, 11, 2))
        self.assertEqual(dw.round_due(notices, "재심사 거절결정서"), date(2027, 1, 5))
        self.assertEqual(dw.round_due(notices, "보정요구서"), date(2027, 1, 5))
        self.assertIsNone(dw.round_due([], "OA"))


class FakeCal:
    """가짜 네이버 CalDAV 세션 — 일정은 (캘린더, 파일명) 마다 제목·날짜·ETag·본문. 파일명은 만들 때의 (캘린더·제목·날짜) 해시라
    날짜를 제자리에서 고쳐도, 다른 캘린더로 MOVE 해도 그대로다(실제 네이버와 같음). `exists` 는 해시 주소를 GET 하는 것과 같다.
    지우는 호출은 없다 — 있었다면 AttributeError. edit_before_put 이면 PUT 직전에 사용자가 고친 것처럼 ETag 가 바뀐다(412).
    fail 이면 exists 가 NaverError, fail_move 면 MOVE 가 NaverError."""

    def __init__(self, events=(), fail=False, extra=None, fail_move=False, fail_put=False):
        self.store = {}                                       # (캘린더, 파일명) → {subject, day, etag, body}
        self.deletes = []                                     # 항상 비어 있다 — 지우는 코드가 없다
        for cal, evs in {dw.CAL_DEFAULT: set(events), **(extra or {})}.items():
            for subject, day in evs:
                self.put(cal, subject, day)
        self.fail, self.fail_move, self.fail_put = fail, fail_move, fail_put
        self.edit_before_put = self.silent_edit_before_put = self.edit_before_move = False
        self.moves, self.xmoves, self.adds, self.puts = [], [], [], []
        self.log = []

    # 시험용 도우미 ────────────────────────────────────
    def put(self, cal, subject, day, body="알림·설명"):
        name = self.name_for(cal, subject, day)
        self.store[(cal, name)] = {"subject": subject, "day": day, "etag": 1, "body": body}
        return name

    def remove(self, cal, subject, day):                      # 사용자가 네이버에서 직접 지움
        for k, e in list(self.store.items()):
            if k[0] == cal and (e["subject"], e["day"]) == (subject, day):
                del self.store[k]

    def edit(self, cal, subj, day, changes):                # 사용자가 네이버에서 직접 고침
        for k, e in self.store.items():
            if k[0] == cal and (e["subject"], e["day"]) == (subj, day):
                e.update(changes)
                e["etag"] += 1

    @property
    def cals(self):
        out = {c: set() for c in dw.CALENDARS}
        for (cal, _n), e in self.store.items():
            out.setdefault(cal, set()).add((e["subject"], e["day"]))
        return out

    @property
    def events(self):
        return self.cals[dw.CAL_DEFAULT]

    def body_of(self, cal, subject, day):
        return next(e["body"] for (c, _n), e in self.store.items() if c == cal and (e["subject"], e["day"]) == (subject, day))

    # 세션 ────────────────────────────────────────────
    def name_for(self, cal, subject, day):
        return naver_cal.Session.name_for(None, cal, subject, day)

    def url_for(self, cal, name):
        return f"fake://{cal}/{name}"

    def _key(self, url):
        cal, name = url[len("fake://"):].split("/", 1)
        return cal, name

    def exists(self, cal, subject, day):
        if self.fail:
            raise naver_cal.NaverError("연결 실패")
        return (cal, self.name_for(cal, subject, day)) in self.store

    def etag(self, url):
        e = self.store.get(self._key(url))
        return None if e is None else f'"{e["etag"]}"'

    def read(self, url):
        e = self.store.get(self._key(url))
        if e is None:
            return None
        return naver_cal.build_ics("u@fake", e["subject"], e["day"], e["body"])

    def set_date_in_place(self, url, new_day, etag, text=None):
        key = self._key(url)
        e = self.store.get(key)
        if e is None:
            raise naver_cal.NaverError("일정이 없어졌습니다 (HTTP 404).")
        if self.fail_put:
            raise naver_cal.NaverError("HTTP 500")
        if self.edit_before_put:
            e["etag"] += 1
        if self.silent_edit_before_put:                       # 같은 초의 편집 — ETag 는 그대로, 본문만 바뀐다
            e["body"] += " (사용자 편집)"
        if text is not None and text != self.read(url):
            return "changed"
        if etag != f'"{e["etag"]}"':
            return "changed"
        self.moves.append((e["subject"], e["day"], new_day))
        e["day"] = new_day
        e["etag"] += 1
        return "ok"

    def move_event(self, src_url, dst_calendar, expect_text=None):
        cal, name = self._key(src_url)
        if self.fail_move:
            raise naver_cal.NaverError("HTTP 500")
        if (dst_calendar, name) in self.store:
            return "exists"
        if self.edit_before_move:
            self.store[(cal, name)]["body"] += " (사용자 편집)"
        if expect_text is not None and expect_text != self.read(src_url):
            return "changed"
        e = self.store.pop((cal, name))
        self.store[(dst_calendar, name)] = e
        self.xmoves.append((cal, dst_calendar, e["subject"], e["day"], e["day"]))
        return "ok"

    def add_all_day(self, cal, subject, day, body):
        self.adds.append((subject, day))
        return True


NAMES = {c: c for c in dw.CALENDARS}
D, R, C = dw.CAL_DEFAULT, dw.CAL_RESPONSE, dw.CAL_COMPLETE


SUBJ = "PA-2T8084_의견서"


def conn_for(rows, tasks=(), closed=()):
    """열린 차수 줄은 rows, 닫힌 차수 질의(`NOT (…`)는 closed, 할 일 질의(`FROM instructions`)는 tasks 로 답하는 가짜 접속."""
    return FakeConn(lambda sql, params: list(tasks) if "FROM instructions" in sql else
                    list(closed) if "WHERE NOT (" in sql else list(rows))


class TestSyncCalendar(unittest.TestCase):
    DAY = date(2026, 12, 11)

    def run_sync(self, rows, cal, synced=None, silenced=None, tasks=()):
        conn = conn_for(rows, tasks)
        syncer = lambda row, olds, want, others=(): dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others)
        return dw.sync_calendar(conn, self.DAY, synced or {}, syncer, silenced or {})[:3]

    def test_moves_old_date_to_db_date(self):
        old, new = date(2026, 12, 20), date(2027, 1, 20)
        cal = FakeCal({(SUBJ, old)})
        alerts, synced, silenced = self.run_sync([_round(1, due_date=old, due_extended=new)], cal)
        self.assertEqual(cal.moves, [(SUBJ, old, new)])
        self.assertEqual(cal.adds, [])
        self.assertEqual((synced, silenced), ({"1": "2027-01-20"}, {}))
        self.assertEqual(len(alerts), 1)
        self.assertIn("맞춤 1건", alerts[0].title)

    def test_state_value_is_an_old_candidate(self):
        mid, new = date(2027, 1, 20), date(2027, 2, 20)
        cal = FakeCal({(SUBJ, mid)})
        _a, synced, _s = self.run_sync([_round(1, due_date=date(2026, 12, 20), due_extended=new)], cal, {"1": "2027-01-20"})
        self.assertEqual(cal.moves, [(SUBJ, mid, new)])
        self.assertEqual(synced, {"1": "2027-02-20"})

    def test_already_aligned_records_only(self):
        new = date(2027, 1, 20)
        cal = FakeCal({(SUBJ, new)})
        alerts, synced, _s = self.run_sync([_round(1, due_extended=new)], cal)
        self.assertEqual((cal.moves, cal.adds, cal.deletes, alerts), ([], [], [], []))
        self.assertEqual(synced, {"1": "2027-01-20"})

    def test_not_found_does_not_create_and_keeps_synced(self):
        """x1 3 — 못 찾음은 알린 날짜(silenced)만 적고, 마지막으로 확인한 날짜(synced)는 덮지 않는다."""
        cal = FakeCal()
        rows = [_round(1, due_date=date(2026, 12, 20), due_extended=date(2027, 1, 20))]
        alerts, synced, silenced = self.run_sync(rows, cal, {"1": "2026-12-25"})
        self.assertEqual((cal.moves, cal.adds), ([], []))
        self.assertIn("찾지 못함", alerts[0].title)
        self.assertEqual((synced, silenced), ({"1": "2026-12-25"}, {"1": "2027-01-20"}))
        alerts, _s, _q = self.run_sync(rows, cal, synced, silenced)             # 같은 기한 — 다시 알리지 않는다
        self.assertEqual(alerts, [])

    def test_user_fixed_then_db_changes_again_finds_the_real_event(self):
        """x1 3 — 사용자가 일정을 정리한 뒤 DB 기한이 다시 바뀌어도 실제 일정 날짜가 후보에 남아 찾는다."""
        a, b, c = date(2026, 12, 20), date(2027, 1, 5), date(2027, 2, 1)
        cal = FakeCal({(SUBJ, a), (SUBJ, b)})
        _al, synced, silenced = self.run_sync([_round(1, due_date=a, due_extended=c)], cal, {"1": "2027-01-05"})
        self.assertEqual(synced, {"1": "2027-01-05"})                           # 여럿 — synced 그대로
        self.assertEqual(silenced, {"1": "2027-02-01"})
        cal.remove(D, SUBJ, a)                                           # 사용자가 하나를 지웠다
        d = date(2027, 3, 1)
        alerts, synced, silenced = self.run_sync([_round(1, due_date=a, due_extended=d)], cal, synced, silenced)
        self.assertEqual(cal.moves, [(SUBJ, b, d)])
        self.assertEqual((synced, silenced), ({"1": "2027-03-01"}, {}))

    def test_several_old_events_are_left_alone(self):
        a, b, new = date(2026, 12, 20), date(2027, 1, 5), date(2027, 2, 1)
        cal = FakeCal({(SUBJ, a), (SUBJ, b)})
        alerts, _s, _q = self.run_sync([_round(1, due_date=a, due_extended=new)], cal, {"1": "2027-01-05"})
        self.assertEqual((cal.moves, cal.adds, cal.deletes), ([], [], []))
        self.assertIn("여러 개", alerts[0].title)

    def test_other_round_with_same_title_is_not_touched(self):
        """x1 1 — R1 의 일정은 없고 R1 의 처음 기한에 R2 의 일정만 있으면 R1 이 R2 의 일정을 옮기지 않는다."""
        d = date(2026, 12, 20)
        r1 = _round(1, round_n=1, due_date=d, due_extended=date(2027, 1, 20))
        r2 = _round(2, round_n=2, due_date=d)                                   # R2 의 기한 = d, 이미 맞춰 둠
        cal = FakeCal({(SUBJ, d)})
        alerts, synced, silenced = self.run_sync([r1, r2], cal, {"2": "2026-12-20"})
        self.assertEqual((cal.moves, cal.deletes, cal.events), ([], [], {(SUBJ, d)}))
        self.assertIn("다른 차수 날짜와 겹침", alerts[0].title)
        self.assertEqual(synced, {"2": "2026-12-20"})                           # R2 의 기록 그대로
        self.assertEqual(silenced, {"1": "2027-01-20"})

    def test_other_title_group_does_not_block(self):
        d, new = date(2026, 12, 20), date(2027, 1, 20)
        other = _round(2, ref="PA-9999", due_date=d)
        cal = FakeCal({(SUBJ, d)})
        self.run_sync([_round(1, due_date=d, due_extended=new), other], cal, {"2": "2026-12-20"})
        self.assertEqual(cal.moves, [(SUBJ, d, new)])

    def test_existing_new_event_with_leftover_old_is_only_notified(self):
        """확인·drift 가 먼저 새 일정을 만들고 옛 것이 남은 경우 — 지우지 않고 알린다."""
        old, new = date(2026, 12, 20), date(2027, 1, 20)
        cal = FakeCal({(SUBJ, old), (SUBJ, new)})
        alerts, synced, silenced = self.run_sync([_round(1, due_date=old, due_extended=new)], cal)
        self.assertEqual((cal.events, cal.deletes, cal.moves), ({(SUBJ, old), (SUBJ, new)}, [], []))
        self.assertIn("직접 지우세요", alerts[0].title)
        self.assertIn(str(old), alerts[0].text)
        self.assertEqual((synced, silenced), ({"1": "2027-01-20"}, {"1": "2027-01-20"}))

    def test_in_place_edited_single_event_is_not_leftover(self):
        """12-17 — 사용자가 일정 날짜를 제자리 수정(파일명은 옛 날짜 해시 그대로) → 일정은 하나뿐이라 옛 자리 잔존 알림이 없다."""
        old, new = date(2026, 12, 5), date(2027, 1, 5)
        cal = FakeCal({(SUBJ, old)})
        cal.edit(D, SUBJ, old, {"day": new})
        alerts, synced, _s = self.run_sync([_round(1, due_date=old, due_extended=new)], cal)
        self.assertEqual((alerts, cal.deletes, cal.moves, cal.adds), ([], [], [], []))
        self.assertEqual(synced, {"1": "2027-01-05"})

    def test_separate_file_at_old_place_is_still_leftover(self):
        """12-17 — 새 자리 일정이 제자리 수정된 파일이어도 옛 자리에 별도 파일(옛 날짜 해시)이 따로 있으면 알린다."""
        old, new = date(2026, 12, 5), date(2027, 1, 5)
        cal = FakeCal({(SUBJ, new)})
        cal.put(D, SUBJ, date(2026, 12, 5))
        cal.edit(D, SUBJ, new, {"day": new})                                    # 새 자리 파일(새 날짜 해시)은 그대로
        alerts, _s, _q = self.run_sync([_round(1, due_date=old, due_extended=new)], cal)
        self.assertEqual(len(alerts), 1)
        self.assertIn("직접 지우세요", alerts[0].title)
        self.assertEqual(cal.deletes, [])

    def test_leftover_old_that_is_another_rounds_deadline_is_kept(self):
        old, new = date(2026, 12, 20), date(2027, 1, 20)
        r2 = _round(2, round_n=2, due_date=old)                                  # 옛 날짜는 R2 의 기한
        cal = FakeCal({(SUBJ, old), (SUBJ, new)})
        self.run_sync([_round(1, round_n=1, due_date=old, due_extended=new), r2], cal, {"2": "2026-12-20"})
        self.assertEqual((cal.deletes, cal.events), ([], {(SUBJ, old), (SUBJ, new)}))

    def test_naver_failure_is_not_recorded_and_retried(self):
        old, new = date(2026, 12, 20), date(2027, 1, 20)
        rows = [_round(1, due_date=old, due_extended=new)]
        alerts, synced, silenced = self.run_sync(rows, FakeCal(fail=True))
        self.assertEqual((synced, silenced), ({}, {}))
        self.assertIn("실패 1건", alerts[0].title)
        self.assertIn("직접 옮기세요", alerts[0].text)
        cal = FakeCal({(SUBJ, old)})
        _a, synced, _q = self.run_sync(rows, cal, synced)                        # 다음에 다시
        self.assertEqual((cal.moves, synced), ([(SUBJ, old, new)], {"1": "2027-01-20"}))

    def test_idempotent(self):
        old, new = date(2026, 12, 20), date(2027, 1, 20)
        rows = [_round(1, due_date=old, due_extended=new)]
        cal = FakeCal({(SUBJ, old)})
        _a, synced, silenced = self.run_sync(rows, cal)
        alerts, again, _q = self.run_sync(rows, cal, synced, silenced)
        self.assertEqual((alerts, again, len(cal.moves)), ([], synced, 1))

    def test_closed_and_dateless_rounds_dropped(self):
        conn = FakeConn(lambda sql, params: [])
        dw.sync_calendar(conn, self.DAY, {}, MagicMock())
        sql = conn.executed[0][0]
        self.assertIn("p.submitted_date IS NULL", sql)                           # 닫힌·제출된 차수 제외
        self.assertIn("'completed'", sql)
        self.assertNotIn("COALESCE(p.due_extended, p.due_date) IS NOT NULL", sql)   # 공식 기한 없는 차수는 원하는 자리 계산 뒤에 거른다
        alerts, synced, silenced, _c = dw.sync_calendar(conn, self.DAY, {"7": "2026-12-01"}, MagicMock(), {"7": "2026-12-02"})
        self.assertEqual((alerts, synced, silenced), ([], {}, {}))               # 열린 차수가 아니면 기록도 버린다

    def test_stops_after_repeated_naver_failures(self):
        rows = [_round(i, ref=f"PA-{i}", due_extended=date(2027, 1, 20)) for i in range(1, 6)]
        seen = []

        def syncer(row, olds, new, others=()):
            seen.append(row["id"])
            raise naver_cal.NaverError("연결 실패")
        alerts, synced, _q, _c = dw.sync_calendar(conn_for(rows), self.DAY, {}, syncer)
        self.assertEqual((seen, synced), ([1, 2, 3], {}))
        self.assertIn("나머지는 다음에", alerts[0].text)

    def test_round_cap_per_run_resumes_next_time(self):
        rows = [_round(i, ref=f"PA-{i}", due_extended=date(2027, 1, 20)) for i in range(1, 8)]
        syncer = lambda row, olds, new, others=(): ("ok", "있음")
        with patch.object(dw, "SYNC_MAX_ROUNDS", 3):
            alerts, synced, _q, cur = dw.sync_calendar(conn_for(rows), self.DAY, {}, syncer)
            self.assertEqual((sorted(synced), cur), (["1", "2", "3"], "3"))
            self.assertIn("4차수 남음", alerts[-1].title)
            _a, synced, _q, cur = dw.sync_calendar(conn_for(rows), self.DAY, synced, syncer, None, cur)
            self.assertEqual((sorted(synced), cur), (["1", "2", "3", "4", "5", "6"], "6"))
            _a, synced, _q, cur = dw.sync_calendar(conn_for(rows), self.DAY, synced, syncer, None, cur)
            self.assertEqual((len(synced), cur), (7, None))

    def test_endless_failures_do_not_starve_later_rounds(self):
        """x2 2 — 앞 차수가 계속 delete_failed 여도 순환 시작점으로 41번째(뒤) 차수까지 순번이 온다."""
        rows = [_round(i, ref=f"PA-{i}", due_extended=date(2027, 1, 20)) for i in range(1, 11)]
        seen = []

        def syncer(row, olds, new, others=()):
            seen.append(row["id"])
            raise naver_cal.NaverError("삭제 실패")
        cur = None
        with patch.object(dw, "SYNC_MAX_ROUNDS", 4), patch.object(dw, "SYNC_MAX_FAILS", 99):
            for _ in range(2):
                _a, synced, _q, cur = dw.sync_calendar(conn_for(rows), self.DAY, {}, syncer, None, cur)
        self.assertEqual((seen, synced), ([1, 2, 3, 4, 5, 6, 7, 8], {}))        # 두 번째 실행은 5번부터
        self.assertEqual(cur, "8")
        with patch.object(dw, "SYNC_MAX_ROUNDS", 4), patch.object(dw, "SYNC_MAX_FAILS", 99):
            _a, _s, _q, cur = dw.sync_calendar(conn_for(rows), self.DAY, {}, syncer, None, cur)
        self.assertEqual(seen[8:], [9, 10, 1, 2])                                # 돌아서 처음으로

    def test_consecutive_failure_stop_kept_and_cursor_moves_on(self):
        """연속 실패 3건 중단은 계속되고, 다음 실행은 시도한 다음 차수부터."""
        rows = [_round(i, ref=f"PA-{i}", due_extended=date(2027, 1, 20)) for i in range(1, 9)]
        seen = []

        def syncer(row, olds, new, others=()):
            seen.append(row["id"])
            raise naver_cal.NaverError("삭제 실패")
        _a, _s, _q, cur = dw.sync_calendar(conn_for(rows), self.DAY, {}, syncer)
        self.assertEqual((seen, cur), ([1, 2, 3], "3"))
        dw.sync_calendar(conn_for(rows), self.DAY, {}, syncer, None, cur)
        self.assertEqual(seen, [1, 2, 3, 4, 5, 6])
        seen.clear()
        def mixed(row, olds, new, others=()):
            seen.append(row["id"])
            if row["id"] % 2:
                raise naver_cal.NaverError("x")
            return "ok", "있음"
        dw.sync_calendar(conn_for(rows), self.DAY, {}, mixed)
        self.assertEqual(seen, [1, 2, 3, 4, 5, 6, 7, 8])                         # 성공이 끼면 계속

    def test_cleanup_skipped_when_new_date_event_belongs_to_another_round(self):
        """x2 1(a) — 새 날짜 일정이 같은 제목 다른 열린 차수의 것이면 옛 일정을 지우지 않고 알리기만."""
        old, new = date(2026, 12, 20), date(2027, 1, 20)
        r1 = _round(1, round_n=1, due_date=old, due_extended=new)
        r2 = _round(2, round_n=2, due_date=new)                                  # R2 의 기한이 R1 의 새 기한과 같다
        cal = FakeCal({(SUBJ, old), (SUBJ, new)})
        alerts, synced, silenced = self.run_sync([r1, r2], cal, {"2": "2027-01-20"})
        self.assertEqual((cal.deletes, cal.moves, cal.events), ([], [], {(SUBJ, old), (SUBJ, new)}))
        self.assertIn("다른 차수와 같은 일정", alerts[0].title)
        self.assertEqual((synced, silenced), ({"2": "2027-01-20"}, {"1": "2027-01-20"}))

    def test_leftover_notice_counts_all_title_candidates_and_never_deletes(self):
        """옛 날짜에 약칭 붙은 제목·없는 제목이 섞여 남아도(둘 다 제목 후보) 아무것도 지우지 않고 모두 알린다."""
        a, b, new = date(2026, 12, 20), date(2027, 1, 5), date(2027, 2, 1)
        full, plain = "PA-2T8084_의견서_에어프로덕츠", SUBJ
        cal = FakeCal({(full, new), (full, a), (plain, b)})
        conn = conn_for([_round(1, due_date=a, due_extended=new)])
        syncer = lambda row, olds, n, others=(): dw.align_action_event(cal, NAMES, [full, plain], olds, n, others)
        alerts, synced, silenced, _c = dw.sync_calendar(conn, self.DAY, {"1": "2027-01-05"}, syncer)
        self.assertEqual((cal.deletes, cal.events), ([], {(full, new), (full, a), (plain, b)}))
        self.assertIn("직접 지우세요", alerts[0].title)
        self.assertIn(str(a), alerts[0].text)
        self.assertIn(str(b), alerts[0].text)
        self.assertEqual(synced, {"1": "2027-02-01"})

    def test_session_is_never_asked_to_delete_without_a_move(self):
        a, new = date(2026, 12, 20), date(2027, 2, 1)
        cal = FakeCal({(SUBJ, new), (SUBJ, a)})
        cal.delete_all_day = MagicMock(side_effect=AssertionError("삭제하면 안 됨"))
        res, _t, _l = dw.align_action_event(cal, NAMES, [SUBJ], [(D, a)], (D, new))
        self.assertEqual(res, "leftover")

    def test_move_path_uses_all_title_candidates(self):
        a, b, new = date(2026, 12, 20), date(2027, 1, 5), date(2027, 2, 1)
        full, plain = "PA-2T8084_의견서_에어프로덕츠", SUBJ
        cal = FakeCal({(full, a), (plain, b)})                   # 옛 날짜마다 다른 제목 — 여럿이라 옮기지 않는다
        res, _t, _l = dw.align_action_event(cal, NAMES, [full, plain], [(D, a), (D, b)], (D, new))
        self.assertEqual((res, cal.moves), ("ambiguous", []))

    def test_watcher_runs_sync_with_last_ext_run_and_saves_state(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "deadline_state.json")
            dw.save_state(path, {"warn": "2026-12-11", "ext": "2026-12-10"})
            new = date(2027, 1, 20)
            cal = FakeCal({(SUBJ, date(2026, 12, 20))})
            rows = [_round(1, due_date=date(2026, 12, 20), due_extended=new)]
            sync_factory = lambda: (lambda row, olds, n, others=(), rec=None: dw.align_action_event(cal, NAMES, [SUBJ], olds, n, others, rec))
            name = cal.name_for(D, SUBJ, date(2026, 12, 20))
            w = dw.Watcher(path, lambda: {}, connect=lambda: FakeConn(lambda s, p: rows if "r.ref IS NOT NULL" in s else []),
                           sync_factory=sync_factory)
            alerts = w.tick(datetime(2026, 12, 11, 17, 1))
            self.assertEqual(cal.moves, [(SUBJ, date(2026, 12, 20), new)])
            self.assertEqual(dw.load_state(path), {"warn": "2026-12-11", "ext": "2026-12-11",
                                                   "synced": {"1": "2027-01-20"}, "silenced": {},
                                                   "res": {"1": {"cal": D, "name": name, "subject": SUBJ, "fday": "2026-12-20"}}})   # 실제 주소·제목 기록
            self.assertTrue(any("맞춤" in a.title for a in alerts))
            self.assertEqual(w.tick(datetime(2026, 12, 11, 17, 2)), [])

    def test_db_commit_comes_before_calendar_moves_and_failure_blocks_them(self):
        """inplace 4 — DB 커밋을 먼저 하고 그 뒤에 일정을 옮긴다. 커밋이 실패하면 일정은 옮기지 않는다."""
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "deadline_state.json")
            dw.save_state(path, {"warn": "2026-12-11", "ext": "2026-12-10"})
            rows = [_round(1, due_date=date(2026, 12, 20), due_extended=date(2027, 1, 20))]
            order = []
            conn = FakeConn(lambda s, p: rows if "r.ref IS NOT NULL" in s else [])
            conn.commit = lambda: order.append("commit")
            sync = lambda row, olds, n, others=(), rec=None: (order.append("move"), ("ok", "있음", (n[0], n[1])))[1]
            dw.Watcher(path, lambda: {}, connect=lambda: conn, sync_factory=lambda: sync).tick(datetime(2026, 12, 11, 17, 1))
            self.assertEqual(order, ["commit", "move"])
            dw.save_state(path, {"warn": "2026-12-11", "ext": "2026-12-10"})
            order.clear()
            conn2 = FakeConn(lambda s, p: rows if "r.ref IS NOT NULL" in s else [])
            conn2.commit = MagicMock(side_effect=RuntimeError("커밋 실패"))
            alerts = dw.Watcher(path, lambda: {}, connect=lambda: conn2, sync_factory=lambda: sync).tick(datetime(2026, 12, 11, 17, 1))
            self.assertEqual((order, alerts), ([], []))                              # 이동 안 함
            self.assertEqual(dw.load_state(path).get("ext"), "2026-12-10")

    def test_watcher_old_state_without_silenced_still_works(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "deadline_state.json")
            dw.save_state(path, {"warn": "2026-12-11", "ext": "2026-12-10", "synced": {"1": "2026-12-20"}})
            cal = FakeCal({(SUBJ, date(2026, 12, 20))})
            rows = [_round(1, due_extended=date(2027, 1, 20))]
            w = dw.Watcher(path, lambda: {}, connect=lambda: FakeConn(lambda s, p: rows if "r.ref IS NOT NULL" in s else []),
                           sync_factory=lambda: (lambda row, olds, n, others=(), rec=None: dw.align_action_event(cal, NAMES, [SUBJ], olds, n, others)))
            w.tick(datetime(2026, 12, 11, 17, 1))
            self.assertEqual(dw.load_state(path)["synced"], {"1": "2027-01-20"})

    def test_watcher_failure_keeps_old_synced_state(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "deadline_state.json")
            dw.save_state(path, {"warn": "2026-12-11", "ext": "2026-12-10", "synced": {"1": "2026-12-20"}})
            rows = [_round(1, due_extended=date(2027, 1, 20))]
            w = dw.Watcher(path, lambda: {}, connect=lambda: FakeConn(lambda s, p: rows if "r.ref IS NOT NULL" in s else []),
                           sync_factory=lambda: (lambda row, olds, n, others=(), rec=None: (_ for _ in ()).throw(naver_cal.NaverError("x"))))
            w.tick(datetime(2026, 12, 11, 17, 1))
            self.assertEqual(dw.load_state(path)["synced"], {"1": "2026-12-20"})     # 적지 않았다


def _task(rid, status="todo", due=None):
    return {"round_id": rid, "status": status, "task_due": due}


class TestWorkflowCalendars(unittest.TestCase):
    DAY = date(2026, 12, 11)
    OLD, OFFICIAL, INTERNAL = date(2026, 12, 20), date(2027, 1, 20), date(2027, 1, 10)

    def run_sync(self, cal, rows=None, tasks=(), synced=None, silenced=None, cursor=None, hints=None, res=None, seen=None):
        rows = rows if rows is not None else [_round(1, due_date=self.OLD, due_extended=self.OFFICIAL)]
        syncer = lambda row, olds, want, others=(), rec=None: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec)
        return dw.sync_calendar(conn_for(rows, tasks), self.DAY, synced or {}, syncer, silenced or {}, cursor, hints, res, seen)

    def test_todo_moves_event_to_response_on_internal_due(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)])
        self.assertEqual((cal.moves, cal.xmoves), ([(SUBJ, self.OFFICIAL, self.INTERNAL)], [(D, R, SUBJ, self.INTERNAL, self.INTERNAL)]))
        self.assertEqual((cal.cals[D], cal.cals[R]), (set(), {(SUBJ, self.INTERNAL)}))
        self.assertEqual(cal.body_of(R, SUBJ, self.INTERNAL), "알림·설명")           # 본문(사용자가 넣은 알림·설명)은 그대로
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})
        self.assertEqual(cal.adds, [])
        self.assertIn("Response 로 옮김(내부 기한) 1건", alerts[0].title)

    def test_earliest_internal_due_of_several_todos(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        self.run_sync(cal, tasks=[_task(1, "todo", date(2027, 1, 15)), _task(1, "todo", self.INTERNAL), _task(1, "done")])
        self.assertEqual(cal.xmoves[0][-1], self.INTERNAL)

    def test_internal_due_change_moves_within_response(self):
        cal = FakeCal(extra={R: {(SUBJ, self.INTERNAL)}})
        new = date(2027, 1, 12)
        _a, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", new)], synced={"1": f"Response|{self.INTERNAL}"})
        self.assertEqual((cal.moves, cal.xmoves, cal.cals[R]), ([(SUBJ, self.INTERNAL, new)], [], {(SUBJ, new)}))
        self.assertEqual(synced, {"1": f"Response|{new}"})

    def test_all_done_moves_to_complete_keeping_date(self):
        cal = FakeCal(extra={R: {(SUBJ, self.INTERNAL)}})
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "done"), _task(1, "none")],
                                               synced={"1": f"Response|{self.INTERNAL}"})
        self.assertEqual(cal.xmoves, [(R, C, SUBJ, self.INTERNAL, self.INTERNAL)])
        self.assertEqual(synced, {"1": f"Complete|{self.INTERNAL}"})
        self.assertIn("Complete 로 옮김", alerts[0].title)
        alerts, synced2, _q, _c = self.run_sync(cal, tasks=[_task(1, "done")], synced=synced)     # 이미 맞음 — 손대지 않음
        self.assertEqual((alerts, synced2, len(cal.xmoves)), ([], synced, 1))

    def test_cancelled_task_returns_to_no_instructions_official_due(self):
        cal = FakeCal(extra={R: {(SUBJ, self.INTERNAL)}})
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[], synced={"1": f"Response|{self.INTERNAL}"})
        self.assertEqual((cal.moves, cal.xmoves), ([(SUBJ, self.INTERNAL, self.OFFICIAL)], [(R, D, SUBJ, self.OFFICIAL, self.OFFICIAL)]))
        self.assertEqual(synced, {"1": self.OFFICIAL.isoformat()})
        self.assertIn("DB 기한에 맞춤", alerts[0].title)

    def test_already_in_wanted_place_records_only(self):
        cal = FakeCal(extra={R: {(SUBJ, self.INTERNAL)}})                         # 사용자가 손으로 Response 에 옮겨 둠
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)])
        self.assertEqual((alerts, cal.xmoves, cal.moves, cal.deletes), ([], [], [], []))
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})

    def test_todo_without_internal_due_is_left_alone(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[_task(1, "todo", None)])
        self.assertEqual((alerts, synced, silenced, cal.xmoves), ([], {}, {}, []))

    def test_not_found_is_not_created(self):
        cal = FakeCal()
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)])
        self.assertEqual((cal.adds, cal.xmoves, synced), ([], [], {}))
        self.assertIn("찾지 못함", alerts[0].title)
        self.assertEqual(silenced, {"1": f"Response|{self.INTERNAL}"})

    def test_several_candidates_left_alone(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)}, extra={C: {(SUBJ, self.OFFICIAL)}})
        alerts, _s, _q, _c = self.run_sync(cal, tasks=[], synced={"1": f"Complete|{self.OFFICIAL}"})   # 할 일 없음 → 공식 기한 자리에 이미 있고 옛 Complete 에도 남음
        self.assertEqual((cal.xmoves, cal.deletes), ([], []))
        self.assertIn("직접 지우세요", alerts[0].title)

    def test_ambiguous_when_two_old_places(self):
        cal = FakeCal(extra={C: {(SUBJ, self.OFFICIAL)}, R: {(SUBJ, self.OFFICIAL)}})
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], synced={"1": f"Complete|{self.OFFICIAL}"})
        self.assertIn("Complete 에 있으나", alerts[0].title)                       # Complete 쪽이 먼저 걸린다 — 되돌리지 않음
        self.assertEqual(cal.xmoves, [])

    # ── x1 검토 지적 5건 ─────────────────────────────────────────────

    # ── x1 재확인 (삭제 경로 한 곳으로) ───────────────────────────────

    def test_done_round_does_not_record_old_complete_event_as_its_own(self):
        """fix2 2 — 현재 차수가 done 이어도 기록 없이 Complete 에서 처음 발견한 일정은 synced 에 쓰지 않는다. 할 일을 취소해도 옮기지 않는다."""
        cal = FakeCal(extra={C: {(SUBJ, self.OFFICIAL)}})
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[_task(1, "done")])
        self.assertEqual(synced, {})
        self.assertIn("Complete 에 이미 있음 — 확인 1건", [a.title for a in alerts])
        self.assertEqual(list(silenced), ["1"])
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[], synced=synced, silenced=silenced)   # 할 일 취소
        self.assertEqual((cal.xmoves, cal.moves, cal.deletes), ([], [], []))
        self.assertEqual(cal.cals[C], {(SUBJ, self.OFFICIAL)})
        self.assertEqual(synced, {})

    def test_recorded_complete_event_is_recorded_again(self):
        cal = FakeCal(extra={C: {(SUBJ, self.INTERNAL)}})
        _a, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "done")], synced={"1": f"Complete|{self.INTERNAL}"})
        self.assertEqual(synced, {"1": f"Complete|{self.INTERNAL}"})

    def test_complete_found_when_recorded_in_response_with_changed_internal_due(self):
        """fix2 3 — 기록상 Response, 일정은 사용자가 Complete 로 옮겼고 내부 기한이 바뀜 → 알림만(옮기지·지우지 않음)."""
        cal = FakeCal(extra={C: {(SUBJ, self.INTERNAL)}})
        later = date(2027, 1, 12)
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[_task(1, "todo", later)], synced={"1": f"Response|{self.INTERNAL}"})
        self.assertEqual((cal.xmoves, cal.moves, cal.deletes, cal.cals[C]), ([], [], [], {(SUBJ, self.INTERNAL)}))
        self.assertIn("Complete 에 있으나 할 일은 진행 중 — ChekPat 에서 완료 처리하세요", alerts[0].title)
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})

    def test_complete_found_on_wanted_date_when_recorded_in_response(self):
        cal = FakeCal(extra={C: {(SUBJ, self.INTERNAL)}})
        alerts, _s, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], synced={"1": f"Response|{date(2027, 1, 5)}"})
        self.assertIn("Complete 에 있으나", alerts[0].title)
        self.assertEqual((cal.xmoves, cal.deletes), ([], []))

    def test_hint_dates_are_old_place_candidates_and_consumed(self):
        """fix2 1 — 연장 확인이 남긴 옛 기한 힌트로 옛 일정을 찾아 옮기고, 맞추면 힌트를 지운다."""
        hint_day = date(2026, 11, 5)
        cal = FakeCal({(SUBJ, hint_day)})
        hints = {"1": [hint_day.isoformat()]}
        rows = [_round(1, due_date=self.OLD, due_extended=self.OFFICIAL)]
        syncer = lambda row, olds, want, others=(): dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others)
        _a, synced, _q, _c = dw.sync_calendar(conn_for(rows, []), self.DAY, {}, syncer, {}, None, hints)
        self.assertEqual(cal.moves, [(SUBJ, hint_day, self.OFFICIAL)])
        self.assertEqual(hints, {})

    def _two_rounds(self, cal, hints, tasks, **kw):
        seen, res = kw.get("seen"), kw.get("res")
        r1 = _round(1, round_n=1, due_date=date(2026, 12, 20), due_extended=self.OFFICIAL)
        r2 = _round(2, round_n=2, due_date=date(2027, 3, 1))
        syncer = lambda row, olds, want, others=(), rec=None: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec)
        return dw.sync_calendar(conn_for([r1, r2], tasks), self.DAY, kw.get("synced") or {}, syncer, kw.get("silenced") or {}, None, hints, res, seen)

    def test_other_rounds_prev_blocks_same_calendar_move(self):
        """fix3 1 — 같은 제목군 다른 열린 차수의 prev(이전 연장일)에만 있는 일정은 옮기거나 지우지 않는다(같은 캘린더)."""
        theirs = date(2026, 11, 5)
        cal = FakeCal({(SUBJ, theirs)})
        hints = {"1": [theirs.isoformat()], "2": [theirs.isoformat()]}
        alerts, synced, _q, _c = self._two_rounds(cal, hints, [])
        self.assertEqual((cal.moves, cal.xmoves, cal.deletes, cal.cals[D]), ([], [], [], {(SUBJ, theirs)}))
        self.assertTrue(any(a.title.startswith("같은 제목의 다른 차수 날짜와 겹침 — 건드리지 않음") for a in alerts))
        self.assertNotIn("1", synced)

    def test_other_rounds_prev_blocks_cross_calendar_move(self):
        theirs = date(2026, 11, 5)
        cal = FakeCal({(SUBJ, theirs)})
        hints = {"1": [theirs.isoformat()], "2": [theirs.isoformat()]}
        alerts, synced, _q, _c = self._two_rounds(cal, hints, [_task(1, "todo", self.INTERNAL)])
        self.assertEqual((cal.moves, cal.xmoves, cal.deletes, cal.cals[D]), ([], [], [], {(SUBJ, theirs)}))
        self.assertTrue(any(a.title.startswith("같은 제목의 다른 차수 날짜와 겹침 — 건드리지 않음") for a in alerts))

    def test_other_rounds_synced_and_silenced_block_old_place(self):
        theirs = date(2026, 11, 5)
        for kw in ({"synced": {"2": theirs.isoformat()}}, {"silenced": {"2": theirs.isoformat()}}):
            cal = FakeCal({(SUBJ, theirs)})
            self._two_rounds(cal, {"1": [theirs.isoformat()]}, [], **kw)
            self.assertEqual((cal.moves, cal.deletes), ([], []))

    def test_non_overlapping_old_place_still_moves_when_other_has_own(self):
        mine, theirs = date(2026, 11, 6), date(2026, 11, 5)
        cal = FakeCal({(SUBJ, mine), (SUBJ, theirs)})
        self._two_rounds(cal, {"1": [mine.isoformat()], "2": [theirs.isoformat()]}, [])
        self.assertIn((SUBJ, mine, self.OFFICIAL), cal.moves)
        self.assertNotIn(self.OFFICIAL, [m[1] for m in cal.moves])

    def test_new_hint_overrides_silenced(self):
        """fix3 2 — 같은 목표로 silenced 라도 아직 소비 안 된 새 힌트가 있으면 다시 탐색한다."""
        hint_day = date(2026, 11, 5)
        cal = FakeCal({(SUBJ, hint_day)})
        hints = {"1": [hint_day.isoformat()]}
        rows = [_round(1, due_date=self.OLD, due_extended=self.OFFICIAL)]
        syncer = lambda row, olds, want, others=(): dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others)
        _a, synced, silenced, _c = dw.sync_calendar(conn_for(rows, []), self.DAY, {}, syncer,
                                                    {"1": self.OFFICIAL.isoformat()}, None, hints)
        self.assertEqual(cal.moves, [(SUBJ, hint_day, self.OFFICIAL)])
        self.assertEqual((synced, silenced, hints), ({"1": self.OFFICIAL.isoformat()}, {}, {}))

    def test_hint_kept_when_nothing_moved_and_alert_not_repeated(self):
        """fix3 → inplace — 못 옮긴 차수의 힌트는 버리지 않는다(충돌이 풀리면 다시 쓰임). 같은 알림 글은 반복하지 않는다."""
        cal = FakeCal()
        hints, seen = {"1": ["2026-11-05"]}, {}
        alerts, _s, silenced, _c = self.run_sync(cal, hints=hints, seen=seen)
        self.assertEqual(hints, {"1": ["2026-11-05"]})
        self.assertEqual(len(alerts), 1)
        alerts, _s, silenced, _c = self.run_sync(cal, silenced=silenced, hints=hints, seen=seen)    # 힌트가 있으면 다시 보되 알림은 한 번
        self.assertEqual(alerts, [])
        self.assertEqual(hints, {"1": ["2026-11-05"]})

    def test_conflict_hint_survives_and_is_used_when_conflict_clears(self):
        theirs = date(2026, 11, 5)
        cal = FakeCal({(SUBJ, theirs)})
        hints, seen, res = {"1": [theirs.isoformat()], "2": [theirs.isoformat()]}, {}, {}
        alerts, synced, silenced, _c = self._two_rounds(cal, hints, [], seen=seen, res=res)
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertEqual(set(hints), {"1", "2"})                                    # 둘 다 힌트 보존
        r1 = _round(1, round_n=1, due_date=date(2026, 12, 20), due_extended=self.OFFICIAL)     # 차수 2 가 닫혀 충돌이 풀림
        syncer = lambda row, olds, want, others=(), rec=None: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec)
        dw.sync_calendar(conn_for([r1], []), self.DAY, synced, syncer, silenced, None, hints, res, seen)
        self.assertEqual(cal.moves, [(SUBJ, theirs, self.OFFICIAL)])
        self.assertEqual(hints, {})

    def test_protection_covers_all_three_calendars(self):
        """inplace 4 — 다른 열린 차수의 prev·기한은 세 캘린더 모두에서 보호된다(Response 에 있는 후보도 건드리지 않음)."""
        theirs = date(2027, 1, 5)
        cal = FakeCal(extra={R: {(SUBJ, theirs)}})
        r1 = _round(1, round_n=1, due_date=date(2026, 12, 20), due_extended=self.OFFICIAL)
        r2 = _round(2, round_n=2, due_date=date(2027, 3, 1))
        syncer = lambda row, olds, want, others=(), rec=None: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec)
        alerts, synced, _q, _c = dw.sync_calendar(conn_for([r1, r2], [_task(1, "todo", self.INTERNAL)]), self.DAY,
                                                  {"1": f"Response|{theirs}"}, syncer, {}, None, {"2": [theirs.isoformat()]}, {}, {})
        self.assertEqual((cal.moves, cal.xmoves, cal.cals[R]), ([], [], {(SUBJ, theirs)}))
        self.assertTrue(any(a.title.startswith("같은 제목의 다른 차수 날짜와 겹침") for a in alerts))

    def test_fr_task_kind_counts_with_oa(self):
        """ChekPat 의 업무 유형 「FR 대응」 도 「OA 대응」 과 같이 센다 — 질의가 두 유형을 모두 고르고, FR 대응 할 일로도 Response 로 간다."""
        self.assertEqual(dw.OA_TASK_KINDS, ("OA 대응", "FR 대응"))
        rows_by_kind = {"OA 대응": [], "FR 대응": [{"round_id": 1, "status": "todo", "task_due": self.INTERNAL}]}

        def respond(sql, params):
            if "FROM instructions" in sql:
                self.assertIn("i.task_kind IN ('OA 대응', 'FR 대응')", sql)
                return [r for k in dw.OA_TASK_KINDS if k in sql for r in rows_by_kind[k]]
            return [_round(1, stage="거절결정서", due_date=self.OLD, due_extended=self.OFFICIAL)] if "r.ref IS NOT NULL" in sql else []
        cal = FakeCal()
        cal.put(D, "PA-2T8084_재심사", self.OFFICIAL)
        syncer = lambda row, olds, want, others=(), rec=None: dw.align_action_event(cal, NAMES, ["PA-2T8084_재심사"], olds, want, others, rec)
        alerts, synced, _q, _c = dw.sync_calendar(FakeConn(respond), self.DAY, {}, syncer, {}, None, None, {}, {})
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})

    # ── fix (x1 inplace 지적 7건) ─────────────────────────────────────

    def test_recorded_path_start_overlap_with_other_round_is_left_alone(self):
        """fix 1 — 기록 주소로 옮길 때도 출발 자리가 다른 열린 차수의 알려진 자리와 겹치면 건드리지 않는다."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        res = {"1": {"cal": D, "name": cal.name_for(D, SUBJ, self.OFFICIAL), "subject": SUBJ, "fday": self.OFFICIAL.isoformat()}}
        r1 = _round(1, round_n=1, due_date=date(2026, 12, 20), due_extended=self.OFFICIAL)
        r2 = _round(2, round_n=2, due_date=date(2027, 3, 1))                              # 차수 2 가 같은 자리를 자기 것으로 기록
        syncer = lambda row, olds, want, others=(), rec=None: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec)
        alerts, synced, _q, _c = dw.sync_calendar(conn_for([r1, r2], [_task(1, "todo", self.INTERNAL)]), self.DAY,
                                                  {"1": self.OFFICIAL.isoformat(), "2": self.OFFICIAL.isoformat()}, syncer, {}, None, {}, res, {})
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertTrue(any(a.title.startswith("같은 제목의 다른 차수 날짜와 겹침") for a in alerts))

    def test_first_search_leaves_event_matching_a_closed_round_alone(self):
        """fix 1 — 같은 제목·날짜를 가진 닫힌 차수가 있으면(DB 로 앎) 처음 찾을 때 건드리지 않고 알린다."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        closed = [_round(9, round_n=1, due_date=self.OFFICIAL)]
        rows = [_round(1, round_n=2, due_date=date(2026, 12, 20), due_extended=self.OFFICIAL)]
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
        alerts, synced, _q, _c = dw.sync_calendar(conn_for(rows, [_task(1, "todo", self.INTERNAL)], closed), self.DAY, {}, syncer, {}, None, {}, {}, {})
        self.assertEqual((cal.moves, cal.xmoves, synced), ([], [], {}))
        self.assertTrue(any(a.title.startswith("닫힌 차수 일정과 겹쳐") for a in alerts))

    def test_move_rechecks_source_just_before_moving(self):
        """fix 2 — 실서버의 MOVE 는 조건 헤더를 무시한다 — 직전 재읽기로 사이 편집을 잡는다."""
        cal = FakeCal({(SUBJ, self.INTERNAL)})
        cal.edit_before_move = True
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res={}, synced={"1": self.INTERNAL.isoformat()})
        self.assertEqual(cal.xmoves, [])
        self.assertIn("고치는 사이 일정이 바뀜", alerts[0].title)

    def test_same_second_edit_is_caught_by_body_recheck(self):
        """fix 3 — ETag 가 같아도(같은 초 편집) 쓰기 직전 본문 재읽기가 다르면 쓰지 않는다."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        cal.silent_edit_before_put = True
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res={})
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertIn("고치는 사이 일정이 바뀜", alerts[0].title)

    def test_timed_event_is_not_edited(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        real = cal.read
        cal.read = lambda url: (real(url) or "").replace("DTSTART;VALUE=DATE:", "DTSTART;TZID=Asia/Seoul:").replace(self.OFFICIAL.strftime("%Y%m%d"), self.OFFICIAL.strftime("%Y%m%dT090000"))
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)],
                                               res={"1": {"cal": D, "name": cal.name_for(D, SUBJ, self.OFFICIAL)}}, synced={"1": self.OFFICIAL.isoformat()})
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertIn("기록한 일정이 바뀌어 있음", alerts[0].title)

    def test_return_to_original_date_edits_recorded_address(self):
        """fix 5 ① — 복귀(처음 날짜)는 해시 주소(자기 자신)에 막히지 않고 기록한 주소의 제자리 수정으로."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        res = {}
        _a, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res=res)
        cal.moves.clear(); cal.xmoves.clear()
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[], synced=synced, res=res)       # 할 일 취소 → 공식 기한(처음 날짜)로 복귀
        self.assertEqual(cal.cals[D], {(SUBJ, self.OFFICIAL)})
        self.assertEqual(synced, {"1": self.OFFICIAL.isoformat()})
        self.assertFalse(any("이미 일정이 있어" in a.title for a in alerts))

    def test_lost_address_rediscovery_still_protects_closed_round_event(self):
        """fix3 1 — 기록한 주소가 사라져 다시 찾을 때도 닫힌 차수와 같은 날짜의 원본은 옮기지 않는다."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)})                                    # 닫힌 차수 9 의 원본
        closed = [_round(9, round_n=1, due_date=self.OFFICIAL)]
        rows = [_round(1, round_n=2, due_date=self.OLD, due_extended=self.OFFICIAL)]
        res = {"1": {"cal": D, "name": "gone.ics", "subject": SUBJ, "fday": self.OFFICIAL.isoformat()}}              # 기록한 주소의 일정이 없다
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
        alerts, synced, _q, _c = dw.sync_calendar(conn_for(rows, [_task(1, "todo", self.INTERNAL)], closed), self.DAY,
                                                  {"1": self.OFFICIAL.isoformat()}, syncer, {}, None, {}, res, {})
        self.assertEqual((cal.moves, cal.xmoves, cal.cals[D]), ([], [], {(SUBJ, self.OFFICIAL)}))
        self.assertTrue(any(a.title.startswith("닫힌 차수 일정과 겹쳐") for a in alerts))

    def test_event_found_in_other_calendar_is_protected_from_closed_round(self):
        """fix4 1 — 기록한 주소에서 못 찾고 다른 캘린더에서 같은 파일명을 발견해도 닫힌 차수의 원본이면 고치지 않는다."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        cal.store[(R, name)] = cal.store.pop((D, name))                           # 닫힌 차수 9 의 원본이 Response 에 있다
        closed = [_round(9, round_n=1, due_date=self.OFFICIAL)]
        rows = [_round(1, round_n=2, due_date=self.OLD, due_extended=self.OFFICIAL)]
        res = {"1": {"cal": D, "name": name, "subject": SUBJ, "fday": self.OFFICIAL.isoformat()}}
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
        alerts, synced, _q, _c = dw.sync_calendar(conn_for(rows, [_task(1, "todo", self.INTERNAL)], closed), self.DAY,
                                                  {"1": self.OFFICIAL.isoformat()}, syncer, {}, None, {}, res, {})
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertEqual(cal.cals[R], {(SUBJ, self.OFFICIAL)})
        self.assertTrue(any(a.title.startswith("닫힌 차수 일정과 겹쳐") for a in alerts))

    def _run_recorded(self, cal, name, closed=(), synced=None):
        rows = [_round(1, round_n=2, due_date=self.OLD, due_extended=self.OFFICIAL)]
        res = {"1": {"cal": D, "name": name, "subject": SUBJ, "fday": self.OFFICIAL.isoformat()}}
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
        out = dw.sync_calendar(conn_for(rows, [_task(1, "todo", self.INTERNAL)], list(closed)), self.DAY,
                               synced or {"1": self.OFFICIAL.isoformat()}, syncer, {}, None, {}, res, {})
        return out, res

    def test_closed_round_check_comes_before_recording_a_followed_date(self):
        """fix9 1 — 다른 캘린더에서 찾은 일정의 본문 날짜가 목표일이어도 닫힌 차수 검사가 먼저 — 기록(res)을 바꾸지 않는다."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        e = cal.store.pop((D, name))
        e["day"] = self.INTERNAL
        cal.store[(R, name)] = e
        (alerts, synced, _q, _c), res = self._run_recorded(cal, name, closed=[_round(9, round_n=1, due_date=self.INTERNAL)])
        self.assertTrue(any(a.title.startswith("닫힌 차수 일정과 겹쳐") for a in alerts))
        self.assertEqual((cal.moves, cal.xmoves, synced), ([], [], {"1": self.OFFICIAL.isoformat()}))
        self.assertEqual(res["1"].get("cal"), D)
        self.assertNotIn("day", res["1"])

    def test_closed_round_protects_by_recorded_date_even_when_body_date_differs(self):
        """fix10 1 — 기록(파일명) 날짜가 닫힌 차수 자리면 본문 날짜가 목표일이어도 중단하고 기록은 그대로."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        e = cal.store.pop((D, name))
        e["day"] = self.INTERNAL
        cal.store[(R, name)] = e
        (alerts, synced, _q, _c), res = self._run_recorded(cal, name, closed=[_round(9, round_n=1, due_date=self.OFFICIAL)])
        self.assertTrue(any(a.title.startswith("닫힌 차수 일정과 겹쳐") for a in alerts))
        self.assertEqual((cal.moves, cal.xmoves, res["1"].get("cal")), ([], [], D))

    def test_closed_round_protection_covers_every_candidate_path(self):
        """fix11 — 파일명의 원래 날짜(닫힌 차수 공식일)를 유지한 채 본문만 목표일인 일정은, 기록 없음·기록 파일 사라짐·다른 캘린더 발견
        어느 경로로 찾아도 옮기지 않는다(닫힌 차수 판정은 closed_conflict 한 함수). 기록 있음(검증된 기록)도 같다 — 건너뛰는 분기가 없다."""
        X = self.OFFICIAL                                                         # 닫힌 차수 9 의 공식일 = 이 차수의 처음 기한
        T = date(2027, 1, 25)                                                     # 이 차수의 목표일(할 일 없음 → No_Instructions·T)
        for path in ("no_record", "record_file_gone", "other_calendar", "recorded_ok"):
            with self.subTest(path=path):
                cal = FakeCal()
                name = cal.put(D, SUBJ, X)                                        # 파일명 해시 = (No_Instructions, X)
                e = cal.store.pop((D, name))
                if path != "recorded_ok":
                    e["day"] = T                                                  # 본문은 목표일
                    cal.store[(R, name)] = e                                      # 위치는 Response
                else:
                    cal.store[(D, name)] = e
                rows = [_round(1, round_n=2, due_date=X, due_extended=T)]
                closed = [_round(9, round_n=1, due_date=X)]
                res = {} if path == "no_record" else {"1": {"cal": D, "name": "gone.ics" if path == "record_file_gone" else name, "subject": SUBJ, "fday": X.isoformat()}}
                synced = {} if path == "no_record" else {"1": X.isoformat()}
                syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
                alerts, *_ = dw.sync_calendar(conn_for(rows, [], closed), self.DAY, synced, syncer, {}, None, {}, res, {})
                self.assertEqual((cal.moves, cal.xmoves), ([], []))               # 기록이 살아 있어도(recorded_ok) 항상 닫힌 차수 판정을 먼저 거친다
                self.assertTrue(any(a.title.startswith("닫힌 차수 일정과 겹쳐") for a in alerts))

    def test_recovery_uses_recorded_file_name_date_not_last_synced_date(self):
        """fix12 2 — 기록 파일을 다른 캘린더에서 찾는 복구도 마지막 동기화 날짜가 아니라 기록한 파일명 날짜(fday)로 닫힌 차수를 판정한다."""
        Y = date(2027, 1, 22)
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)                                    # 파일명 날짜 = 닫힌 차수 공식일
        e = cal.store.pop((D, name))
        e["day"] = Y
        cal.store[(R, name)] = e
        rows = [_round(1, round_n=2, due_date=self.OFFICIAL, due_extended=Y)]
        res = {"1": {"cal": D, "name": name, "subject": SUBJ, "fday": self.OFFICIAL.isoformat()}}
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
        alerts, synced, *_ = dw.sync_calendar(conn_for(rows, [_task(1, "todo", self.INTERNAL)], [_round(9, round_n=1, due_date=self.OFFICIAL)]),
                                              self.DAY, {"1": Y.isoformat()}, syncer, {}, None, {}, res, {})
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertTrue(any(a.title.startswith("닫힌 차수 일정과 겹쳐") for a in alerts))

    def test_res_none_call_still_receives_closed_positions(self):
        """fix12 3 — 기록(res) 없이 부르는 경로도 닫힌 차수 자리를 syncer 에 넘긴다."""
        got = {}

        def syncer(row, olds, want, others=(), **kw):
            got.update(kw)
            return "ok", "x", None
        rows = [_round(1, round_n=2, due_date=self.OLD, due_extended=self.OFFICIAL)]
        dw.sync_calendar(conn_for(rows, [], [_round(9, round_n=1, due_date=self.OFFICIAL)]), self.DAY, {}, syncer, {}, None, None, None, None)
        self.assertTrue(got.get("closed"))

    def test_closed_conflict_is_not_silenced_and_moves_after_it_clears(self):
        """fix13 2 — 닫힌 차수 충돌은 silenced(영구 건너뜀)에 넣지 않는다: 알림은 한 번, 충돌이 사라지면 다음 실행에서 정상 이동·기록."""
        X, T = self.OFFICIAL, date(2027, 1, 25)
        cal = FakeCal()
        name = cal.put(D, SUBJ, X)
        rows = [_round(1, round_n=2, due_date=X, due_extended=T)]
        closed = [_round(9, round_n=1, due_date=X)]
        res, hints, seen = {}, {}, {}
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)

        def run(closed_rows, synced, silenced):
            return dw.sync_calendar(conn_for(rows, [], closed_rows), self.DAY, synced, syncer, silenced, None, hints, res, seen)
        alerts, synced, silenced, _c = run(closed, {}, {})
        self.assertEqual((cal.moves, silenced), ([], {}))                          # 영구 건너뜀에 넣지 않음
        self.assertEqual(len([a for a in alerts if a.title.startswith("닫힌 차수 일정과 겹쳐")]), 1)
        self.assertIn("직접 옮기세요", alerts[0].lines[0] if hasattr(alerts[0], "lines") else str(alerts[0]))
        alerts, synced, silenced, _c = run(closed, synced, silenced)               # 같은 충돌 — 알림 반복 없음
        self.assertEqual((alerts, cal.moves), ([], []))
        alerts, synced, silenced, _c = run([], synced, silenced)                  # 충돌 해소(닫힌 차수 없음) — 이동·기록
        self.assertEqual(cal.moves, [(SUBJ, X, T)])
        self.assertEqual(synced, {"1": T.isoformat()})

    def test_apply_requires_closed_context_and_every_call_passes_it(self):
        """fix12 구조 — apply 는 닫힌 차수 목록·파일명 날짜 없이는 오류, 모든 apply 호출이 둘을 명시해 넘긴다."""
        import inspect, re as _re
        src = inspect.getsource(dw.align_action_event)
        self.assertIn("def apply(subject, cur, dest, *, fday, closed, keep_day=False):", src)
        self.assertIn('raise ValueError("apply:', src)
        calls = _re.findall(r"\bapply\((?!subject, cur, dest)[^\n]*", src)
        self.assertTrue(calls)
        for c in calls:
            self.assertIn("fday=", c)
            self.assertIn("closed=closed", c)

    def test_record_without_file_name_date_is_not_trusted(self):
        """fix12 — 파일명 날짜 없는 기록은 닫힌 차수 판정을 못 하므로 버리고 처음 찾기로(조용히 통과하지 않음)."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        rows = [_round(1, round_n=2, due_date=self.OFFICIAL, due_extended=date(2027, 2, 20))]
        res = {"1": {"cal": D, "name": name, "subject": SUBJ}}
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
        dw.sync_calendar(conn_for(rows, []), self.DAY, {"1": self.OFFICIAL.isoformat()}, syncer, {}, None, {}, res, {})
        self.assertEqual(res["1"].get("fday"), self.OFFICIAL.isoformat())         # 처음 찾기로 다시 기록됨

    def test_every_discovery_path_uses_closed_conflict_only(self):
        """닫힌 차수 자리를 직접 비교하는 코드가 없고(closed_conflict 만 closed 를 읽는다) 우회가 없음을 고정."""
        import inspect
        src = inspect.getsource(dw.align_action_event)
        uses = [l for l in src.splitlines() if "closed" in l and "def closed_conflict" not in l]
        direct = [l for l in uses if " in closed" in l and "closed = {" not in l and "closed_conflict" not in l and "pos in closed" not in l and "(pos[0], fday) in closed" not in l]
        self.assertEqual(direct, [])

    def test_move_is_refused_when_title_changes_to_another_candidate_after_put(self):
        """fix10 2 — PUT 전 제목과 PUT 뒤 제목이 다르면(후보 안의 다른 제목이어도) MOVE 하지 않는다."""
        other = "PA-2T8084_다른후보"
        class Tampered(FakeCal):
            def set_date_in_place(self, url, new_day, etag, text=None):
                got = super().set_date_in_place(url, new_day, etag, text)
                self.store[self._key(url)]["subject"] = other
                return got
        cal = Tampered()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        rows = [_round(1, round_n=2, due_date=self.OLD, due_extended=self.OFFICIAL)]
        res = {"1": {"cal": D, "name": name, "subject": SUBJ, "fday": self.OFFICIAL.isoformat()}}
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ, other], olds, want, others, rec, **kw)
        alerts, *_ = dw.sync_calendar(conn_for(rows, [_task(1, "todo", self.INTERNAL)]), self.DAY, {"1": self.OFFICIAL.isoformat()}, syncer, {}, None, {}, res, {})
        self.assertEqual(cal.xmoves, [])
        self.assertTrue(any("기록한 일정이 바뀌어 있음" in a.title for a in alerts))

    def test_destination_check_reads_at_most_three_files(self):
        """fix10 4 — 목적지 중복 확인은 그 일정의 실제 제목 하나로 캘린더 수(3)만큼만 읽는다."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        reads = []
        inner = cal.read
        cal.read = lambda url: (reads.append(url), inner(url))[1]
        rows = [_round(1, round_n=2, due_date=self.OLD, due_extended=self.OFFICIAL)]
        res = {"1": {"cal": D, "name": name, "subject": SUBJ, "fday": self.OFFICIAL.isoformat()}}
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ, "PA-2T8084_다른후보"], olds, want, others, rec, **kw)
        dw.sync_calendar(conn_for(rows, [_task(1, "todo", self.INTERNAL)]), self.DAY, {"1": self.OFFICIAL.isoformat()}, syncer, {}, None, {}, res, {})
        dest_reads = [u for u in reads if u.startswith(f"fake://{R}/")]
        self.assertLessEqual(len(dest_reads), 3)

    def test_move_is_refused_when_reread_after_date_put_differs(self):
        """fix9 2 — 날짜 PUT 직후 다시 읽은 본문의 제목·날짜가 의도와 다르면 MOVE 하지 않고 알린다."""
        class Tampered(FakeCal):
            def set_date_in_place(self, url, new_day, etag, text=None):
                got = super().set_date_in_place(url, new_day, etag, text)
                self.store[self._key(url)]["subject"] = "다른 제목"
                return got
        cal = Tampered()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        (alerts, synced, _q, _c), res = self._run_recorded(cal, name)
        self.assertEqual(cal.xmoves, [])
        self.assertTrue(any("기록한 일정이 바뀌어 있음" in a.title for a in alerts))

    def test_destination_event_with_other_file_name_blocks_move(self):
        """fix9 3 — 목적지에 과거 파일명(다른 캘린더 해시)을 유지한 같은 제목·목표일 일정이 있으면 MOVE 하지 않는다."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        other = cal.put(D, SUBJ, self.INTERNAL)                                   # 해시는 No_Instructions 이지만 Response 에 와 있는 일정
        cal.store[(R, other)] = cal.store.pop((D, other))
        (alerts, synced, _q, _c), res = self._run_recorded(cal, name)
        self.assertEqual((cal.xmoves, cal.moves), ([], []))
        self.assertEqual(cal.cals[R], {(SUBJ, self.INTERNAL)})
        self.assertTrue(any("이미 일정이 있음" in a.title for a in alerts))

    def test_lost_address_same_file_name_in_two_other_calendars_is_ambiguous(self):
        """fix6 1 — 기록한 주소가 사라진 복구 경로도 Response·Complete 양쪽 같은 파일명이면 어느 쪽도 고치지 않고 모호성만 알린다."""
        cal = FakeCal()
        name = cal.put(R, SUBJ, self.OFFICIAL)
        cal.store[(C, name)] = dict(cal.store[(R, name)])
        res = {"1": {"cal": D, "name": name, "subject": SUBJ, "fday": self.OFFICIAL.isoformat()}}
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], synced={"1": self.OFFICIAL.isoformat()}, res=res)
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertTrue(any("여러 개" in a.title for a in alerts))

    def test_same_file_name_in_two_calendars_is_two_files_and_ambiguous(self):
        """fix5 1 — 같은 파일명이 No_Instructions 와 Response 양쪽에 있으면 서로 다른 파일 둘 — 하나만 골라 고치지 않는다."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        cal.store[(R, name)] = dict(cal.store[(D, name)])
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res={})
        self.assertEqual((cal.moves, cal.xmoves, synced), ([], [], {}))
        self.assertTrue(any("여러 개" in a.title for a in alerts))

    def test_two_distinct_files_in_same_place_are_ambiguous(self):
        """fix4 2 — Response 에 원래 파일과 MOVE 로 온 파일이 함께 있으면 하나로 합치지 않고 모호성만 알린다."""
        cal = FakeCal()
        cal.put(R, SUBJ, self.OFFICIAL)                                           # 원래 Response 에 있던 파일(해시: Response)
        name = cal.put(D, SUBJ, self.OFFICIAL)
        cal.store[(R, name)] = cal.store.pop((D, name))                           # MOVE 로 온 파일(해시: No_Instructions)
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res={})
        self.assertEqual((cal.moves, cal.xmoves, synced), ([], [], {}))
        self.assertTrue(any("여러 개" in a.title for a in alerts))

    def test_event_moved_before_state_save_failed_is_found_again(self):
        """fix3 2 — 첫 MOVE 뒤 상태 파일 저장이 실패해도 목적지에 남은(이전 캘린더 해시 파일명) 일정을 다시 찾는다."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        e = cal.store.pop((D, name))
        e["day"] = self.INTERNAL                                                  # 날짜 수정 + MOVE 가 끝난 상태
        cal.store[(R, name)] = e
        res = {}
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res=res)
        self.assertFalse(any("찾지 못함" in a.title for a in alerts))
        self.assertEqual((cal.moves, cal.xmoves, cal.adds), ([], [], []))
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})
        self.assertEqual(res["1"]["name"], name)

    def test_event_moved_but_date_not_yet_edited_is_found_and_finished(self):
        """fix3 2 — MOVE 만 끝나고 날짜는 옛 것인 경우도 찾아 이어서 날짜를 고친다."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        cal.store[(R, name)] = cal.store.pop((D, name))
        res = {}
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res=res)
        self.assertEqual(cal.moves, [(SUBJ, self.OFFICIAL, self.INTERNAL)])
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})
        self.assertEqual(cal.cals[R], {(SUBJ, self.INTERNAL)})

    def test_first_search_hash_hit_with_other_real_date_is_not_recorded_ok(self):
        """fix3 3 — 해시 주소만 맞고 실제 날짜가 다르면(사용자가 제자리에서 고침) 완료로 기록하지 않는다."""
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)
        cal.edit(D, SUBJ, self.OFFICIAL, {"day": date(2027, 3, 3)})
        res = {}
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[], res=res)           # 원하는 자리 = No_Instructions·공식 기한
        self.assertEqual((synced, res, cal.moves, cal.xmoves), ({}, {}, [], []))
        self.assertTrue(any("바뀌어" in a.title or "찾지 못함" in a.title for a in alerts))

    def test_already_applied_date_is_followed_when_state_save_was_lost(self):
        """fix 6 — PUT 은 됐는데 기록 저장이 실패해 기록이 옛 날짜인 채 다시 돌아도 「일정이 바뀜」 으로 멈추지 않고 따라간다(멱등)."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        res = {}
        tasks = [_task(1, "todo", self.INTERNAL)]
        _a, synced0, _q, _c = self.run_sync(cal, tasks=[], res=res)                          # 처음 찾아 기록(공식 기한 자리)
        res_before, synced_before = {k: dict(v) for k, v in res.items()}, dict(synced0)
        self.run_sync(cal, tasks=tasks, synced=synced_before, res=res)                       # 이번 실행 — 결과 저장이 날아갔다고 가정
        lost_res = {k: dict(v) for k, v in res_before.items()}
        cal.moves.clear(); cal.xmoves.clear()
        alerts, synced, _q, _c = self.run_sync(cal, tasks=tasks, synced=synced_before, res=lost_res)   # 다시 — 기록은 옛 날짜
        self.assertEqual(cal.cals[R], {(SUBJ, self.INTERNAL)})
        self.assertFalse(any("바뀌어 있음" in a.title for a in alerts))
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})

    def test_state_save_failure_is_alerted_and_retried(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "deadline_state.json")
            dw.save_state(path, {"warn": "2026-12-11", "ext": "2026-12-10"})
            rows = [_round(1, due_date=date(2026, 12, 20), due_extended=date(2027, 1, 20))]
            w = dw.Watcher(path, lambda: {}, connect=lambda: FakeConn(lambda s, p: rows if "r.ref IS NOT NULL" in s else []),
                           sync_factory=lambda: (lambda row, olds, n, others=(), rec=None: ("ok", "있음", (n[0], n[1]))))
            real = dw.save_state
            with patch.object(dw, "save_state", side_effect=lambda pth, st: real(pth, st) if False else False):
                alerts = w.tick(datetime(2026, 12, 11, 17, 1))
            self.assertTrue(any("상태 파일을 저장하지 못함" in a.title for a in alerts))
            self.assertEqual(w.pending(datetime(2026, 12, 11, 17, 2)), [])                  # 쉬는 중
            self.assertEqual(len(w.pending(datetime(2026, 12, 11, 17, 12))), 1)             # 다시 돈다

    def test_move_conflict_is_not_silenced_and_retried_when_cleared(self):
        """fix 7 — 대상에 이미 있어 못 옮겼으면 silenced 로 막지 않는다. 같은 알림은 한 번만, 충돌이 풀리면 다음 실행에 옮긴다."""
        cal = FakeCal({(SUBJ, self.INTERNAL)})
        name = cal.name_for(D, SUBJ, self.INTERNAL)
        cal.store[(R, name)] = {"subject": "다른 일정", "day": self.INTERNAL, "etag": 1, "body": ""}
        tasks = [_task(1, "todo", self.INTERNAL)]
        res, seen = {}, {}
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=tasks, synced={"1": self.INTERNAL.isoformat()}, res=res, seen=seen)
        self.assertEqual(len(alerts), 1)
        self.assertEqual(silenced, {})
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=tasks, synced=synced, silenced=silenced, res=res, seen=seen)
        self.assertEqual((alerts, cal.xmoves), ([], []))                                    # 같은 알림은 반복하지 않는다
        del cal.store[(R, name)]                                                            # 충돌이 풀림
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=tasks, synced=synced, silenced=silenced, res=res, seen=seen)
        self.assertEqual(cal.xmoves, [(D, R, SUBJ, self.INTERNAL, self.INTERNAL)])
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})

    def test_hint_kept_when_task_query_fails(self):
        hints = {"1": ["2026-11-05"]}
        rows = [_round(1, due_date=self.OLD, due_extended=self.OFFICIAL)]
        conn = FakeConn(lambda sql, params: (_ for _ in ()).throw(RuntimeError("표 없음")) if "FROM instructions" in sql else list(rows))
        dw.sync_calendar(conn, self.DAY, {}, MagicMock(), {}, None, hints)
        self.assertEqual(hints, {"1": ["2026-11-05"]})

    def test_unrecorded_round_does_not_use_complete_as_old_place(self):
        """x1 1 — 기록이 없는 차수의 처음 맞춤에서는 Complete 를 옛 자리 후보로 쓰지 않는다(닫힌 이전 차수의 일정일 수 있다)."""
        cal = FakeCal(extra={C: {(SUBJ, self.OFFICIAL)}})                           # 같은 Ref·제목·날짜의 닫힌 이전 차수 일정
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)])
        self.assertEqual((cal.xmoves, cal.moves, cal.deletes, cal.cals[C]), ([], [], [], {(SUBJ, self.OFFICIAL)}))
        self.assertIn("찾지 못함", alerts[0].title)                                  # Complete 에 있으나… 알림도 아니다
        self.assertEqual(synced, {})

    def test_unrecorded_done_round_does_not_move_other_rounds_complete_event(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)}, extra={C: {(SUBJ, self.OFFICIAL)}})
        alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "done")])
        self.assertEqual((cal.deletes, cal.moves), ([], []))                       # 아무것도 지우지 않는다
        self.assertEqual(cal.cals[D], {(SUBJ, self.OFFICIAL)})

    def test_two_open_rounds_wanting_the_same_empty_place_are_both_left(self):
        """x1 2 — 같은 제목군의 열린 두 차수가 같은 (Response, 날짜)를 원하면 둘 다 옮기지 않는다."""
        a1, a2 = date(2027, 1, 20), date(2027, 1, 25)
        r1 = _round(1, round_n=1, due_date=a1)
        r2 = _round(2, round_n=2, due_date=a2)
        cal = FakeCal({(SUBJ, a1), (SUBJ, a2)})
        alerts, synced, silenced, _c = self.run_sync(cal, [r1, r2], [_task(1, "todo", self.INTERNAL), _task(2, "todo", self.INTERNAL)])
        self.assertEqual((cal.xmoves, cal.moves, cal.deletes), ([], [], []))
        self.assertEqual(cal.cals[D], {(SUBJ, a1), (SUBJ, a2)})
        self.assertIn("같은 제목의 다른 차수와 같은 날짜 — 건드리지 않음 2건", [a.title for a in alerts])
        self.assertEqual(synced, {})

    def test_different_internal_dates_of_same_title_group_still_move(self):
        a1, a2 = date(2027, 1, 20), date(2027, 1, 25)
        r1, r2 = _round(1, round_n=1, due_date=a1), _round(2, round_n=2, due_date=a2)
        cal = FakeCal({(SUBJ, a1), (SUBJ, a2)})
        self.run_sync(cal, [r1, r2], [_task(1, "todo", date(2027, 1, 10)), _task(2, "todo", date(2027, 1, 11))])
        self.assertEqual(sorted(m[-1] for m in cal.xmoves), [date(2027, 1, 10), date(2027, 1, 11)])

    def test_same_calendar_move_with_filled_target_is_left_alone(self):
        """새 자리가 이미 차 있으면 옛 일정을 건드리지 않는다(삭제 코드가 없으므로 알림뿐)."""
        cal = FakeCal(extra={R: {(SUBJ, self.INTERNAL), (SUBJ, date(2027, 1, 12))}})
        res, text, loc = dw.align_action_event(cal, NAMES, [SUBJ], [(R, self.INTERNAL)], (R, date(2027, 1, 12)))
        self.assertEqual(res, "leftover")
        self.assertEqual((cal.moves, cal.xmoves, cal.cals[R]), ([], [], {(SUBJ, self.INTERNAL), (SUBJ, date(2027, 1, 12))}))

    def test_null_official_due_still_moves_to_response(self):
        """x1 5 — 공식 기한이 NULL 이어도 todo + 유효한 task_due 면 Response·내부 기한으로(걸러내기는 원하는 자리 계산 뒤)."""
        row = _round(1, due_date=None)
        row["due"] = None
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        alerts, synced, _q, _c = self.run_sync(cal, [row], [_task(1, "todo", self.INTERNAL)], {"1": self.OFFICIAL.isoformat()})
        self.assertEqual((cal.moves, cal.xmoves), ([(SUBJ, self.OFFICIAL, self.INTERNAL)], [(D, R, SUBJ, self.INTERNAL, self.INTERNAL)]))
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})

    def test_null_official_due_without_tasks_is_excluded(self):
        row = _round(1, due_date=None)
        row["due"] = None
        syncer = MagicMock()
        alerts, synced, silenced, _c = dw.sync_calendar(conn_for([row], []), self.DAY, {}, syncer)
        syncer.assert_not_called()
        self.assertEqual((alerts, synced, silenced), ([], {}, {}))

    def test_other_round_occupying_place_is_not_touched(self):
        other_loc = f"Response|{self.INTERNAL}"
        r1 = _round(1, round_n=1, due_date=self.OLD, due_extended=self.OFFICIAL)
        r2 = _round(2, round_n=2, due_date=self.OLD, due_extended=date(2027, 3, 1))
        cal = FakeCal(extra={R: {(SUBJ, self.INTERNAL)}})
        alerts, synced, silenced, _c = self.run_sync(cal, [r1, r2], [_task(1, "done")], {"1": other_loc, "2": other_loc})
        self.assertEqual((cal.xmoves, cal.moves, cal.deletes), ([], [], []))
        self.assertIn("다른 차수 날짜와 겹침", alerts[0].title)
        self.assertEqual(synced["2"], other_loc)

    def test_move_failure_after_date_fix_keeps_record_matching_reality(self):
        """두 단계(날짜 → MOVE) 중 MOVE 가 실패해도 기록은 실제 위치(날짜만 바뀐 상태)와 같고, 다음 실행은 MOVE 만 한다."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)}, fail_move=True)
        tasks = [_task(1, "todo", self.INTERNAL)]
        res, hints = {}, {}
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=tasks, res=res, hints=hints)
        self.assertEqual(cal.cals[D], {(SUBJ, self.INTERNAL)})                      # 날짜는 바뀌었다
        self.assertEqual(synced, {"1": self.INTERNAL.isoformat()})                  # 기록 = 실제 위치(No_Instructions·내부 기한)
        self.assertEqual(res["1"]["cal"], D)
        self.assertIn("실패 1건", alerts[0].title)
        cal.fail_move = False
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=tasks, synced=synced, res=res)
        self.assertEqual(cal.moves, [(SUBJ, self.OFFICIAL, self.INTERNAL)])         # 날짜는 다시 고치지 않는다
        self.assertEqual(cal.xmoves, [(D, R, SUBJ, self.INTERNAL, self.INTERNAL)])
        self.assertEqual((synced, res["1"]["cal"]), ({"1": f"Response|{self.INTERNAL}"}, R))

    def test_edit_between_read_and_write_is_not_overwritten(self):
        """읽는 사이 사용자 편집 — If-Match(ETag 불일치)로 쓰지 않고 건너뛴다(기록은 그대로, 다음에 다시)."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        cal.edit_before_put = True
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res={})
        self.assertEqual((cal.moves, cal.xmoves, cal.cals[D]), ([], [], {(SUBJ, self.OFFICIAL)}))
        self.assertIn("고치는 사이 일정이 바뀜", alerts[0].title)
        self.assertEqual((synced, silenced), ({}, {}))

    def test_move_skipped_when_target_file_exists(self):
        cal = FakeCal({(SUBJ, self.INTERNAL)}, extra={R: set()})
        name = cal.name_for(D, SUBJ, self.INTERNAL)
        cal.store[(R, name)] = {"subject": "다른 일정", "day": self.INTERNAL, "etag": 1, "body": ""}
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res={}, synced={"1": self.INTERNAL.isoformat()})
        self.assertEqual(cal.xmoves, [])
        self.assertIn("가려는 자리에 이미 일정이 있음", alerts[0].title)
        self.assertEqual(synced, {"1": self.INTERNAL.isoformat()})

    def _pre_edited(self, real, other_rows=()):
        """해시 날짜 12-17 인 일정을 사용자가 네이버에서 실제 날짜 `real` 로 미리 고쳐 둔 상태 — DB 는 due_date 12-17·due_extended 01-16, 목표 Response 12-31."""
        h, ext, internal = date(2026, 12, 17), date(2027, 1, 16), date(2026, 12, 31)
        cal = FakeCal({(SUBJ, h)})
        cal.edit(D, SUBJ, h, {"day": real})
        rows = [_round(1, due_date=h, due_extended=ext, ext_status="confirmed"), *other_rows]
        out = self.run_sync(cal, rows=rows, tasks=[_task(1, "todo", internal)], synced={"1": h.isoformat()})
        return cal, out, internal

    def test_event_pre_edited_to_db_date_is_fixed_and_moved(self):
        """12-17 — 실제 날짜가 DB 의 이 차수 날짜(due_extended)면 사용자가 손댄 게 아니라 정상 제자리 수정 → 목표일로 고치고 Response 로 MOVE."""
        cal, (alerts, synced, _q, _c), internal = self._pre_edited(date(2027, 1, 16))
        self.assertEqual(cal.cals[R], {(SUBJ, internal)})
        self.assertEqual(cal.cals[D], set())
        self.assertIn("Response 로 옮김", alerts[0].title)

    def test_event_pre_edited_to_unknown_date_stays_changed(self):
        cal, (alerts, _s, _q, _c), _i = self._pre_edited(date(2027, 2, 2))
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertTrue(any("건드리지 않음" in a.title or "건드리지 않음" in a.text for a in alerts))

    def test_event_pre_edited_to_other_rounds_date_is_not_allowed(self):
        """같은 제목군 다른 열린 차수의 날짜(01-16)와 같으면 허용하지 않는다."""
        other = _round(2, round_n=1, due_date=date(2027, 1, 16))
        cal, (alerts, _s, _q, _c), _i = self._pre_edited(date(2027, 1, 16), other_rows=[other])
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertEqual(cal.cals[D], {(SUBJ, date(2027, 1, 16))})

    # ── 12-17 fix2: 미리 고친 일정 허용(own_dates)의 안전 조건 ──
    H, EXT, INTERNAL2 = date(2026, 12, 17), date(2027, 1, 16), date(2026, 12, 31)

    def _sync2(self, cal, rows, synced=None, res=None):
        syncer = lambda row, olds, want, others=(), rec=None, closed=(), own=None: dw.align_action_event(
            cal, NAMES, [SUBJ], olds, want, others, rec, closed, own)
        return dw.sync_calendar(conn_for(rows, [_task(1, "todo", self.INTERNAL2)]), self.DAY, synced or {}, syncer, {}, None, None,
                                res if res is not None else {})

    def _case(self, real=None):
        cal = FakeCal({(SUBJ, self.H)})
        cal.edit(D, SUBJ, self.H, {"day": real or self.EXT})
        return cal, _round(1, due_date=self.H, due_extended=self.EXT, ext_status="confirmed")

    def test_pre_edited_event_with_other_open_rounds_recorded_address_is_not_moved(self):
        """x1 MAJOR 1 — 다른 열린 차수가 이 파일(해시 12-17)을 주소로 기록해 뒀으면 본문 날짜가 우리 날짜여도 옮기지 않는다."""
        for other_synced in (None, "2026-12-17"):
            cal, mine = self._case()
            other = _round(2, round_n=1, due_date=date(2027, 3, 1))
            res = {"2": {"cal": D, "name": cal.name_for(D, SUBJ, self.H), "fday": "2026-12-17"}}
            synced = {"2": other_synced} if other_synced else {}
            self._sync2(cal, [mine, other], synced, res)
            self.assertEqual((cal.moves, cal.xmoves), ([], []), other_synced)
            self.assertEqual(cal.cals[D], {(SUBJ, self.EXT)})

    def test_pre_edited_event_of_round_with_only_closed_date_is_not_moved(self):
        """x1 MAJOR 2 — 제출일·상태는 비었고 closed_date 만 있는 차수는 엄격히 열린 게 아니라 허용하지 않는다."""
        cal, mine = self._case()
        mine["closed_date"] = date(2026, 12, 10)
        self._sync2(cal, [mine])
        self.assertEqual((cal.moves, cal.xmoves), ([], []))
        self.assertEqual(cal.cals[D], {(SUBJ, self.EXT)})

    def test_pre_edited_event_with_saved_address_is_fixed_and_moved(self):
        """x1 MAJOR 3 — res 주소·synced=12-17 이 이미 있어도(apply 경로) 사례가 날짜 고침 + MOVE 로 끝난다."""
        cal, mine = self._case()
        res = {"1": {"cal": D, "name": cal.name_for(D, SUBJ, self.H), "fday": "2026-12-17"}}
        alerts, synced, _q, _c = self._sync2(cal, [mine], {"1": "2026-12-17"}, res)
        self.assertEqual(cal.cals[R], {(SUBJ, self.INTERNAL2)})
        self.assertEqual(cal.cals[D], set())
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL2}"})

    def test_saved_address_with_unknown_date_or_closed_date_stays_changed(self):
        for kind in ("unknown", "closed_date", "other_file"):
            cal, mine = self._case(date(2027, 2, 2) if kind == "unknown" else None)
            res = {"1": {"cal": D, "name": cal.name_for(D, SUBJ, self.H), "fday": "2026-12-17"}}
            rows = [mine]
            if kind == "closed_date":
                mine["closed_date"] = date(2026, 12, 10)
            if kind == "other_file":
                rows.append(_round(2, round_n=1, due_date=date(2026, 12, 17)))        # 다른 열린 차수의 날짜(해시 날짜와 겹침)
            self._sync2(cal, rows, {"1": "2026-12-17"}, res)
            self.assertEqual((cal.moves, cal.xmoves), ([], []), kind)

    def _complete_case(self, closed=()):
        """미리 고친 일정(해시 12-17·실제 01-16) + 저장 주소 + 할 일 완료 → 목표 Complete(날짜 유지)."""
        cal, mine = self._case()
        res = {"1": {"cal": D, "name": cal.name_for(D, SUBJ, self.H), "fday": "2026-12-17"}}
        syncer = lambda row, olds, want, others=(), rec=None, closed=(), own=None: dw.align_action_event(
            cal, NAMES, [SUBJ], olds, want, others, rec, closed, own)
        out = dw.sync_calendar(conn_for([mine], [_task(1, "done")], closed), self.DAY, {"1": "2026-12-17"}, syncer, {}, None, None, res)
        return cal, out

    def test_saved_address_complete_move_keeps_real_date(self):
        """x1b MAJOR 1 — Complete 로 옮길 때(날짜 유지) 저장 주소가 있어도 실제 날짜(01-16)를 12-17 로 되돌리지 않고 MOVE 만 한다."""
        cal, _out = self._complete_case()
        self.assertEqual(cal.puts, [])
        self.assertEqual(cal.cals[dw.CAL_COMPLETE], {(SUBJ, self.EXT)})

    def test_saved_address_destination_in_closed_round_stops_before_writing(self):
        """x1b MAJOR 2 — 같은 제목군 닫힌 차수의 자리가 목적지면 저장 주소 경로도 쓰기 전에 closed 로 멈춘다."""
        cal, mine = self._case()
        res = {"1": {"cal": D, "name": cal.name_for(D, SUBJ, self.H), "fday": "2026-12-17"}}
        closed_row = _round(9, round_n=1, due_date=self.INTERNAL2, ext_status=None)
        closed_row["status"] = "completed"
        syncer = lambda row, olds, want, others=(), rec=None, closed=(), own=None: dw.align_action_event(
            cal, NAMES, [SUBJ], olds, want, others, rec, closed, own)
        alerts, _s, _q, _c = dw.sync_calendar(conn_for([mine], [_task(1, "todo", self.INTERNAL2)], [closed_row]), self.DAY,
                                              {"1": "2026-12-17"}, syncer, {}, None, None, res)
        self.assertEqual((cal.moves, cal.xmoves, cal.puts), ([], [], []))
        self.assertEqual(cal.cals[D], {(SUBJ, self.EXT)})

    def test_recorded_address_with_changed_summary_or_date_is_left_alone(self):
        for change in ({"subject": "다른 제목"}, {"day": date(2027, 5, 5)}):
            cal = FakeCal({(SUBJ, self.OFFICIAL)})
            res = {"1": {"cal": D, "name": cal.name_for(D, SUBJ, self.OFFICIAL)}}
            cal.edit(D, SUBJ, self.OFFICIAL, change)                                # 사용자가 손댐
            alerts, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)],
                                                   synced={"1": self.OFFICIAL.isoformat()}, res=res)
            self.assertEqual((cal.moves, cal.xmoves), ([], []))
            self.assertIn("기록한 일정이 바뀌어 있음 — 건드리지 않음", alerts[0].title)
            self.assertEqual(synced, {"1": self.OFFICIAL.isoformat()})

    def test_recorded_address_used_after_in_place_edit(self):
        """제자리 수정으로 주소와 UID 해시가 날짜와 어긋나도 기록한 주소로 다시 찾는다."""
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        res = {}
        _a, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res=res)
        self.assertEqual(synced, {"1": f"Response|{self.INTERNAL}"})
        later = date(2027, 1, 13)
        cal.moves.clear(); cal.xmoves.clear()
        _a, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", later)], synced=synced, res=res)
        self.assertEqual((cal.moves, cal.xmoves), ([(SUBJ, self.INTERNAL, later)], []))
        self.assertEqual(synced, {"1": f"Response|{later}"})
        self.assertEqual(cal.cals[R], {(SUBJ, later)})

    def test_record_gone_falls_back_to_discovery(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        res = {"1": {"cal": D, "name": "없는파일.ics"}}
        _a, synced, _q, _c = self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)],
                                           synced={"1": self.OFFICIAL.isoformat()}, res=res)
        self.assertEqual(cal.cals[R], {(SUBJ, self.INTERNAL)})                      # 처음 찾기로 찾아 옮김
        self.assertEqual(res["1"]["cal"], R)

    def test_no_deletes_anywhere(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        self.run_sync(cal, tasks=[_task(1, "todo", self.INTERNAL)], res={})
        self.assertEqual(cal.deletes, [])
        self.assertFalse(hasattr(cal, "delete_all_day"))

    def test_user_moved_to_complete_while_todo_is_not_reverted(self):
        """추가 지시 — 할 일은 진행 중인데 일정이 Complete 에 있으면 되돌리지 않고 알리기만(silenced 로 반복 방지)."""
        cal = FakeCal(extra={C: {(SUBJ, self.INTERNAL)}})
        later = date(2027, 1, 12)                                                   # 내부 기한이 바뀌어 다시 살펴보게 된 때
        tasks = [_task(1, "todo", later)]
        recorded = {"1": f"Complete|{self.INTERNAL}"}                               # 이 차수의 기록상 자리가 Complete 일 때만
        alerts, synced, silenced, _c = self.run_sync(cal, tasks=tasks, synced=recorded)
        self.assertEqual((cal.xmoves, cal.moves, cal.deletes, cal.cals[C]), ([], [], [], {(SUBJ, self.INTERNAL)}))
        self.assertIn("Complete 에 있으나 할 일은 진행 중 — ChekPat 에서 완료 처리하세요", alerts[0].title)
        self.assertEqual(synced, recorded)                                          # 일정은 그대로, synced 도 그대로
        self.assertEqual(silenced, {"1": f"Response|{later}"})
        alerts, _s, _q, _c = self.run_sync(cal, tasks=tasks, synced=synced, silenced=silenced)
        self.assertEqual(alerts, [])                                                # 반복하지 않는다

    def test_old_state_is_read_as_no_instructions(self):
        self.assertEqual(dw.parse_loc("2027-01-20"), (D, date(2027, 1, 20)))
        self.assertEqual(dw.parse_loc("Response|2027-01-20"), (R, date(2027, 1, 20)))
        self.assertEqual(dw.parse_loc("엉뚱|2027-01-20"), (D, date(2027, 1, 20)))
        self.assertIsNone(dw.parse_loc("x"))
        self.assertEqual((dw.fmt_loc(D, date(2027, 1, 20)), dw.fmt_loc(C, date(2027, 1, 20))), ("2027-01-20", "Complete|2027-01-20"))
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        alerts, synced, _q, _c = self.run_sync(cal, synced={"1": self.OFFICIAL.isoformat()})   # 옛 state — 이미 맞음, 손대지 않음
        self.assertEqual((alerts, cal.xmoves), ([], []))

    def test_one_task_query_for_all_rounds(self):
        rows = [_round(i, ref=f"PA-{i}", due_extended=self.OFFICIAL) for i in range(1, 6)]
        conn = conn_for(rows, [_task(2, "todo", self.INTERNAL)])
        dw.sync_calendar(conn, self.DAY, {}, lambda *a: ("ok", "있음"), {})
        self.assertEqual(sum(1 for sql, _p in conn.executed if "FROM instructions" in sql), 1)

    def test_task_query_failure_skips_sync(self):
        def respond(sql, params):
            if "FROM instructions" in sql:
                raise RuntimeError("표 없음")
            return [_round(1, due_extended=self.OFFICIAL)]
        syncer = MagicMock()
        alerts, synced, silenced, cur = dw.sync_calendar(FakeConn(respond), self.DAY, {"1": "2027-01-01"}, syncer, {}, "9")
        syncer.assert_not_called()
        self.assertEqual((alerts, synced, cur), ([], {"1": "2027-01-01"}, "9"))

    def test_cursor_and_cap_still_work(self):
        rows = [_round(i, ref=f"PA-{i}", due_extended=self.OFFICIAL) for i in range(1, 8)]
        syncer = lambda *a: ("ok", "있음")
        with patch.object(dw, "SYNC_MAX_ROUNDS", 3):
            _a, synced, _q, cur = dw.sync_calendar(conn_for(rows), self.DAY, {}, syncer)
            self.assertEqual((sorted(synced), cur), (["1", "2", "3"], "3"))

    def test_internal_deadline_alert(self):
        rows = [_round(1, round_n=1), _round(1, round_n=1), _round(2, ref="PA-2T0002")]
        conn = FakeConn(lambda sql, params: rows if "FROM instructions" in sql else [])
        alerts = dw.check_internal_deadlines(conn, self.DAY, self.DAY)
        sql, params = conn.executed[0]
        self.assertEqual(params, (self.DAY.isoformat(),))
        for part in ("i.status = 'todo'", "i.task_kind IN ('OA 대응', 'FR 대응')", "p.submitted_date IS NULL", "'completed'"):
            self.assertIn(part, sql)                                               # 진행 중 OA 대응 할 일·열린 차수만
        self.assertNotIn("ext_status", sql.split(" WHERE ")[1])                    # 기연 조건은 적용하지 않는다
        self.assertEqual(len(alerts), 1)
        self.assertEqual(alerts[0].title, "내부 기한 오늘 — 진행 중 할 일 2건")      # 같은 차수 둘은 한 건
        self.assertEqual(dw.check_internal_deadlines(FakeConn(lambda s, p: []), self.DAY, self.DAY), [])
        self.assertEqual(dw.check_internal_deadlines(FakeConn(lambda s, p: (_ for _ in ()).throw(RuntimeError("x"))), self.DAY), [])

    def test_warn_run_has_both_official_and_internal_alerts(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "deadline_state.json")
            dw.save_state(path, {"warn": "2026-12-10", "ext": "2026-12-11"})

            def respond(sql, params):
                if "FROM instructions" in sql:
                    return [_round(5, ref="PA-INT")]
                return [_round(1, due_date=self.DAY)] if "= %s AND" in sql else []
            w = dw.Watcher(path, lambda: {}, connect=lambda: FakeConn(respond))
            alerts = w.tick(datetime(2026, 12, 11, 12, 1))
            self.assertEqual(sorted(a.title.split(" — ")[0] for a in alerts), ["내부 기한 오늘", "대응기한 오늘"])


class TestCompleteExists(unittest.TestCase):
    """12-12 — 기록 없이 Complete 에서 찾은(제목·날짜 확인 통과) 일정은 missing 대신 complete_exists — 읽기만, 기록 없음."""
    DAY = date(2026, 12, 11)
    OFFICIAL = date(2026, 12, 5)

    def sync(self, cal, closed=(), tasks=()):
        rows = [_round(1, due_date=self.OFFICIAL)]
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
        res, seen = {}, {}
        out = dw.sync_calendar(conn_for(rows, tasks, list(closed)), self.DAY, {}, syncer, {}, None, {}, res, seen)
        return out, res

    def moved_to_complete(self):
        cal = FakeCal()
        name = cal.put(D, SUBJ, self.OFFICIAL)                       # No_Instructions 에서 만들어진 해시 파일명 — 사용자가 Complete 로 옮겼다
        cal.store[(C, name)] = cal.store.pop((D, name))
        return cal

    def test_only_in_complete_without_record_is_complete_exists_and_not_recorded(self):
        cal = self.moved_to_complete()
        (alerts, synced, silenced, _c), res = self.sync(cal)
        self.assertTrue(any(a.title.startswith("Complete 에 이미 있음") for a in alerts), [a.title for a in alerts])
        self.assertIn("이 차수 것인지 확인하세요(기록하지 않음)", "\n".join(a.text for a in alerts))
        self.assertEqual((synced, res), ({}, {}))
        self.assertFalse(any("찾지 못함" in a.title for a in alerts))
        self.assertEqual((cal.moves, cal.xmoves, cal.deletes, cal.adds), ([], [], [], []))

    def test_nowhere_is_still_missing(self):
        (alerts, synced, _q, _c), res = self.sync(FakeCal())
        self.assertTrue(any("찾지 못함" in a.title for a in alerts), [a.title for a in alerts])
        self.assertFalse(any("Complete 에 이미 있음" in a.title for a in alerts))
        self.assertEqual((synced, res), ({}, {}))

    def test_closed_round_protection_is_unchanged(self):
        cal = FakeCal({(SUBJ, self.OFFICIAL)})
        closed = [_round(9, round_n=1, due_date=self.OFFICIAL)]
        rows = [_round(1, round_n=2, due_date=date(2026, 12, 20), due_extended=self.OFFICIAL)]
        syncer = lambda row, olds, want, others=(), rec=None, **kw: dw.align_action_event(cal, NAMES, [SUBJ], olds, want, others, rec, **kw)
        alerts, synced, _q, _c = dw.sync_calendar(conn_for(rows, [_task(1, "todo", date(2026, 12, 18))], closed), self.DAY, {}, syncer, {}, None, {}, {}, {})
        self.assertEqual((cal.moves, cal.xmoves, synced), ([], [], {}))
        self.assertTrue(any(a.title.startswith("닫힌 차수 일정과 겹쳐") for a in alerts))

    def test_calendar_name_log_and_missing_warning(self):
        sess = types.SimpleNamespace(_calendars={"No_Instructions": "u1", "Response": "u2"})
        with self.assertLogs(level="INFO") as cm:
            dw.log_calendar_names(sess, NAMES)
        text = "\n".join(cm.output)
        self.assertIn("네이버 캘린더 목록: No_Instructions, Response", text)
        self.assertIn("WARNING", text)
        self.assertIn("Complete", text.split("목록에 없음")[1])
        self.assertNotIn("Response(", text.split("목록에 없음")[1])
        full = types.SimpleNamespace(_calendars={n: "u" for n in NAMES.values()})
        with self.assertLogs(level="INFO") as cm:
            dw.log_calendar_names(full, NAMES)
        self.assertFalse(any("WARNING" in line for line in cm.output))
        dw.log_calendar_names(types.SimpleNamespace(_calendars=None), NAMES)     # 아직 안 불러왔으면 아무것도 안 함(새 요청 없음)

    def test_real_action_syncer_logs_once_without_extra_requests(self):
        import main
        class Sess:
            _calendars = None
            def __init__(self):
                self.calls = 0
            def calendars(self):
                self.calls += 1
                self._calendars = {n: "u" for n in NAMES.values() if n != NAMES[dw.CAL_COMPLETE]}
                return self._calendars
        sess = Sess()
        def fake_align(session, names, subjects, olds, want, others=(), rec=None, closed=()):
            session.calendars()
            return "ok", "있음", want
        with patch.object(main, "naver_cal", types.SimpleNamespace(Session=lambda: sess)), \
             patch.object(main, "calendar_names", lambda: NAMES), \
             patch.object(main, "action_subjects", lambda ref, stage=None: [SUBJ]), \
             patch.object(dw, "align_action_event", fake_align):
            sync = main.action_syncer()
            self.assertEqual(sess.calls, 0)                            # 만들 때는 요청 없음
            with self.assertLogs(level="INFO") as cm:
                sync({"ref": "X"}, [], (D, self.OFFICIAL))
                sync({"ref": "X"}, [], (D, self.OFFICIAL))
        self.assertEqual(sum("네이버 캘린더 목록" in l for l in cm.output), 1)
        self.assertEqual(sum("목록에 없음" in l for l in cm.output), 1)
        self.assertEqual(sess.calls, 2)                                # 로그가 요청을 더하지 않음


class TestUnrequestedExtensions(unittest.TestCase):
    """12-14 — ChekPat 의뢰 기록 없이 접수된 기간연장신청서 인정(접수일 기준·수리 무시), 절대 재계산, FR 30일 최대 2회."""
    DAY = date(2026, 11, 18)
    DUE = date(2026, 11, 20)

    def _row(self, id_=1, **kw):
        extra = {k: kw.pop(k) for k in ("issuance_date", "round_kind") if k in kw}
        row = _round(id_, due_date=kw.pop("due_date", self.DUE), **kw)
        row.update(extra)
        return row

    def _conn(self, rows):
        return FakeConn(lambda sql, params: list(rows) if "ext_status IN ('', 'confirmed')" in sql else [])

    def _run(self, rows, docs, hints=None, **kw):
        conn = self._conn(rows)
        calls = []
        def fetch(app):
            calls.append(app)
            if isinstance(docs, Exception):
                raise docs
            return docs
        alerts = dw.unrequested_extensions(conn, self.DAY, fetch_docs=fetch, hints=hints, **kw)
        return conn, alerts, calls

    def test_filed_without_request_raises_due_confirms_and_leaves_hint(self):
        hints = {}
        conn, alerts, calls = self._run([self._row()], [_doc("2026-11-16", status="수리")], hints)
        self.assertEqual([u[1][:2] for u in conn.updates()], [("2026-12-20", 1)])
        self.assertEqual(hints, {"1": ["2026-11-20"]})
        self.assertEqual(calls, ["10-2025-7000694"])
        self.assertEqual([a.title for a in alerts], ["의뢰 없이 접수된 기연신청서 반영 1건"])
        self.assertIn("접수일 2026-11-16, 새 기한 2026-11-20 → 2026-12-20", alerts[0].lines[0])
        self.assertIn("1개월로 가정", alerts[0].lines[0])
        sql, params = conn.executed[0]
        self.assertIn("ext_status IN ('', 'confirmed')", sql)
        self.assertNotIn("'requested'", sql)
        self.assertEqual(params, ("2026-11-16", "2026-11-21"))          # 후보 창 [day-2, day+3]

    def test_receipt_status_is_ignored(self):
        for status in ("접수중", "수리", "반려"):
            conn, alerts, _c = self._run([self._row()], [_doc("2026-11-16", status=status)])
            self.assertEqual(len(conn.updates()), 1, status)

    def test_rerun_after_reflecting_changes_nothing(self):
        row = self._row(due_extended=date(2026, 12, 20))
        conn, alerts, _c = self._run([row], [_doc("2026-11-16")])
        self.assertEqual((conn.updates(), alerts), ([], []))

    def test_two_filings_two_months_and_explicit_months_are_not_assumed(self):
        conn, alerts, _c = self._run([self._row()], [_doc("2026-11-10"), _doc("2026-11-16")])
        self.assertEqual(conn.updates()[0][1][0], "2027-01-20")
        conn, alerts, _c = self._run([self._row(ext_months=2)], [_doc("2026-11-16")])
        self.assertEqual(conn.updates()[0][1][0], "2027-01-20")
        self.assertNotIn("가정", alerts[0].lines[0])

    def test_default_months_setting(self):
        conn, _a, _c = self._run([self._row()], [_doc("2026-11-16")], default_months=2)
        self.assertEqual(conn.updates()[0][1][0], "2027-01-20")

    def test_final_rejection_30_days_up_to_two_then_warning(self):
        fr = lambda: self._row(stage="거절결정서", round_kind="FinalRejection")
        conn, alerts, _c = self._run([fr()], [_doc("2026-11-16")])
        self.assertEqual(conn.updates()[0][1][0], "2026-12-20")
        self.assertNotIn("가정", alerts[0].lines[0])
        conn, _a, _c = self._run([fr()], [_doc("2026-11-10"), _doc("2026-11-16")])
        self.assertEqual(conn.updates()[0][1][0], "2027-01-19")
        conn, alerts, _c = self._run([fr()], [_doc("2026-11-01"), _doc("2026-11-10"), _doc("2026-11-16")])
        self.assertEqual(conn.updates(), [])
        self.assertTrue(alerts[0].title.startswith("기연신청서 건수 초과"))
        conn, _a, _c = self._run([self._row(stage="거절결정서")], [_doc("2026-11-16")])         # round_kind 없이 단계 이름으로도
        self.assertEqual(conn.updates()[0][1][0], "2026-12-20")

    def test_older_round_filings_before_the_floor_are_excluded(self):
        old = _doc("2026-06-01")                                              # 대응기한 4개월 전(07-20)보다 앞
        conn, alerts, _c = self._run([self._row()], [old])
        self.assertEqual((conn.updates(), alerts), ([], []))
        row = self._row(issuance_date="2026-10-20")                           # 통지서 발송일보다 앞서 접수한 것
        conn, _a, _c = self._run([row], [_doc("2026-10-10"), _doc("2026-11-16")])
        self.assertEqual(conn.updates()[0][1][0], "2026-12-20")               # 1건만

    def test_does_not_raise_when_target_not_after_current(self):
        row = self._row(due_extended=date(2027, 3, 1))
        conn, alerts, _c = self._run([row], [_doc("2026-11-16")])
        self.assertEqual((conn.updates(), alerts), ([], []))

    def test_kipris_failure_alerts_and_changes_nothing(self):
        conn, alerts, _c = self._run([self._row()], kipris.KiprisError("실패"))
        self.assertEqual(conn.updates(), [])
        self.assertEqual([a.title for a in alerts], ["기간연장 확인 실패 1건"])

    def test_no_candidates_means_no_kipris_calls(self):
        conn, alerts, calls = self._run([], [_doc("2026-11-16")])
        self.assertEqual((calls, alerts), ([], []))

    def test_first_unrequested_then_second_request_chain(self):
        """1차 무의뢰(11-20→12-20) 뒤 12-11 의 2차 의뢰는 12-20+1개월 = 01-20."""
        conn, _a, _c = self._run([self._row()], [_doc("2026-11-16")])
        self.assertEqual(conn.updates()[0][1][0], "2026-12-20")
        second = self._row(due_extended=date(2026, 12, 20), ext_status="requested", ext_months=1,
                           ext_requested_at=datetime(2026, 12, 11, 10, 0))
        conn2 = FakeConn(lambda sql, p: [second] if "ext_status IN ('requested', 'unconfirmed')" in sql else [])
        alerts = dw.check_extensions(conn2, date(2026, 12, 11), fetch_docs=lambda a: [_doc("2026-11-16"), _doc("2026-12-11")], hints={}, drift=False)
        self.assertEqual(conn2.updates()[0][1][0], "2027-01-20")

    def test_requested_final_rejection_without_months_uses_30_days(self):
        row = self._row(stage="거절결정서", round_kind="FinalRejection", ext_status="requested", ext_requested_at=datetime(2026, 11, 16, 9, 0))
        conn = FakeConn(lambda sql, p: [row] if "ext_status IN ('requested', 'unconfirmed')" in sql else [])
        dw.check_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={}, drift=False)
        self.assertEqual(conn.updates()[0][1][0], "2026-12-20")

    def test_noon_alert_replaced_when_extension_already_filed(self):
        row = self._row()
        conn = FakeConn(lambda sql, p: [row])
        alerts = dw.check_deadlines(conn, self.DUE, today=self.DUE, fetch_docs=lambda a: [_doc("2026-11-16")])
        self.assertEqual([a.title for a in alerts], ["대응기한 오늘 — 기연 접수됨, 17:00 에 갱신 1건"])
        self.assertEqual(conn.updates(), [])
        alerts = dw.check_deadlines(conn, self.DUE, today=self.DUE, fetch_docs=lambda a: [])            # 접수 없음 → 기존 경고
        self.assertEqual([a.title for a in alerts], ["대응기한 오늘 — 제출·기연 없음 1건"])

    def test_noon_kipris_failure_keeps_old_alert_with_note(self):
        conn = FakeConn(lambda sql, p: [self._row()])
        def boom(app):
            raise kipris.KiprisError("막힘")
        alerts = dw.check_deadlines(conn, self.DUE, today=self.DUE, fetch_docs=boom)
        self.assertEqual([a.title for a in alerts], ["대응기한 오늘 — 제출·기연 없음 1건"])
        self.assertIn("KIPRIS 확인 실패", alerts[0].lines[0])
        self.assertEqual(conn.updates(), [])

    def test_watcher_ext_run_applies_it_and_commits(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "deadline_state.json")
            dw.save_state(path, {"warn": "2026-11-18", "ext": "2026-11-17"})
            conn = self._conn([self._row()])
            conn.commit = MagicMock()
            w = dw.Watcher(path, lambda: {}, connect=lambda: conn, fetch_docs=lambda a: [_doc("2026-11-16")], fetch_due=lambda a: [])
            alerts = w.tick(datetime(2026, 11, 18, 17, 1))
            self.assertIn("의뢰 없이 접수된 기연신청서 반영 1건", [a.title for a in alerts])
            conn.commit.assert_called()
            self.assertEqual(dw.load_state(path)["prev"], {"1": ["2026-11-20"]})


class TestExtensionFix(unittest.TestCase):
    """12-14 ext_fix — x1 보류 5건 + 판별: 두 경로 같은 절대 재계산, 종결 신호, 한 서류는 한 차수, 조건부 쓰기, 정오 3건↑, 거절결정 판별."""
    DAY = date(2026, 11, 18)
    DUE = date(2026, 11, 20)

    def _row(self, id_=1, **kw):
        extra = {k: kw.pop(k) for k in ("issuance_date", "round_kind") if k in kw}
        row = _round(id_, due_date=kw.pop("due_date", self.DUE), **kw)
        row.update(extra)
        return row

    def _conn(self, rows, siblings=(), requested=()):
        def respond(sql, params):
            if sql.startswith("SELECT p.id, p.issuance_date"):
                return list(siblings)
            if "ext_status IN ('requested', 'unconfirmed')" in sql:
                return list(requested)
            return list(rows) if "ext_status IN ('', 'confirmed')" in sql else []
        return FakeConn(respond)

    # 1 — 두 경로가 같은 신청서를 두 번 세지 않는다
    def test_requested_path_does_not_stack_on_already_reflected_filings(self):
        row = self._row(due_extended=date(2027, 1, 20), ext_status="requested", ext_months=1, ext_requested_at=datetime(2026, 11, 16, 9, 0))
        conn = self._conn([], requested=[row])
        dw.check_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-01"), _doc("2026-11-16")], hints={}, drift=False)
        self.assertEqual([u for u in conn.updates() if "due_extended" in u[0]], [])         # 11-20 + 2건×1개월 = 01-20 = 이미 반영
        self.assertEqual(len(conn.updates()), 1)                                              # confirmed 표시만

    def test_unrequested_then_request_for_same_filing_adds_nothing(self):
        conn = self._conn([self._row()])
        dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={})
        self.assertEqual(conn.updates()[0][1][:2], ("2026-12-20", 1))
        row = self._row(due_extended=date(2026, 12, 20), ext_status="requested", ext_months=1, ext_requested_at=datetime(2026, 11, 16, 17, 30))
        conn2 = self._conn([], requested=[row])
        dw.check_extensions(conn2, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={}, drift=False)
        self.assertEqual([u for u in conn2.updates() if "due_extended" in u[0]], [])

    # 2 — 종결 신호
    def test_candidates_and_writes_require_every_closing_signal(self):
        conn = self._conn([self._row()])
        dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={})
        select, update = conn.executed[0][0], conn.updates()[0][0]
        for sql in (select, update):
            self.assertIn("p.closed_date IS NULL", sql)
            self.assertIn("p.submitted_date IS NULL", sql)
            self.assertIn("'completed', 'allowed', 'abandoned'", sql)

    # 3 — 한 서류는 한 차수에만
    def test_one_filing_goes_only_to_the_latest_issued_round(self):
        r1 = self._row(1, issuance_date="2026-10-01", due_date=date(2026, 11, 20))
        r2 = self._row(2, issuance_date="2026-11-10", due_date=date(2026, 11, 21), round_n=3)
        sibs = [{"id": 1, "issuance_date": "2026-10-01"}, {"id": 2, "issuance_date": "2026-11-10"}]
        conn = self._conn([r1, r2], sibs)
        dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={})
        self.assertEqual([u[1][1] for u in conn.updates()], [2])                    # R2 만
        r1_only = self._conn([r1], sibs)                                           # R2 는 후보가 아니어도(닫힘 포함) 판단에 쓴다
        dw.unrequested_extensions(r1_only, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={})
        self.assertEqual(r1_only.updates(), [])
        before = self._conn([r1], sibs)                                            # R2 발송(11-10) 이전에 낸 신청서는 R1 것
        dw.unrequested_extensions(before, self.DAY, fetch_docs=lambda a: [_doc("2026-11-05")], hints={})
        self.assertEqual([u[1][1] for u in before.updates()], [1])

    # 4 — 조건부 쓰기
    def test_conditional_write_skips_everything_when_nothing_changed(self):
        conn = self._conn([self._row()])
        conn.update_rowcount = 0
        hints = {}
        alerts = dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints=hints)
        self.assertEqual((hints, alerts), ({}, []))
        self.assertEqual(len(conn.updates()), 1)                                    # 시도 한 번뿐 — ext_status 만 따로 쓰지 않는다
        self.assertIn("p.due_extended IS NULL OR p.due_extended < %s", conn.updates()[0][0])
        row = self._row(ext_status="requested", ext_months=1, ext_requested_at=datetime(2026, 11, 16, 9, 0))
        conn2 = self._conn([], requested=[row])
        conn2.update_rowcount = 0
        hints = {}
        dw.check_extensions(conn2, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints=hints, drift=False)
        self.assertEqual((hints, len(conn2.updates())), ({}, 1))

    # 5 — 정오 알림
    def test_noon_three_or_more_final_rejection_keeps_deadline_alert(self):
        row = self._row(stage="거절결정서", round_kind="FinalRejection")
        conn = FakeConn(lambda sql, p: [row] if "FROM rounds p JOIN cases" in sql and "BETWEEN" not in sql and not sql.startswith("SELECT p.id, p.issuance") else [])
        docs = [_doc("2026-11-01"), _doc("2026-11-10"), _doc("2026-11-16")]
        alerts = dw.check_deadlines(conn, self.DUE, today=self.DUE, fetch_docs=lambda a: docs)
        self.assertEqual([a.title for a in alerts], ["대응기한 오늘 — 제출·기연 없음 1건"])
        self.assertIn("연장 3건 이상 — 사람이 확인", alerts[0].lines[0])
        alerts = dw.check_deadlines(conn, self.DUE, today=self.DUE, fetch_docs=lambda a: docs[1:])
        self.assertEqual([a.title for a in alerts], ["대응기한 오늘 — 기연 접수됨, 17:00 에 갱신 1건"])

    def test_over_limit_text_matches_what_actually_can_happen(self):
        row = self._row(stage="거절결정서")
        conn = self._conn([row])
        alerts = dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-01"), _doc("2026-11-10"), _doc("2026-11-16")], hints={})
        self.assertEqual(conn.updates(), [])
        self.assertIn("이 확인은 기한을 올리지 않음", alerts[0].title)
        self.assertIn("KIPRIS 반영 기한이 더 늦으면 그것으로 고쳐질 수 있음", alerts[0].lines[0])

    # 6 — 거절결정 판별(ChekPat casefile/store.py _STAGE_RULES 와 같게)
    def test_final_rejection_detection_matches_chekpat_rules(self):
        for stage in ("FR", "Final Rejection", "final rejection", "거절 결정서", "거절결정서", "특허거절결정서", "재심사 거절결정서", "재심사후 거절결정서"):
            self.assertTrue(dw.is_final_rejection({"stage": stage}), stage)
        for stage in ("거절예고(진보성)", "보정각하결정서", "의견제출통지서", "OA", "", "FRAME"):
            self.assertFalse(dw.is_final_rejection({"stage": stage}), stage)
        self.assertTrue(dw.is_final_rejection({"stage": "x", "round_kind": "Reexam"}))
        self.assertFalse(dw.is_final_rejection({"stage": "거절결정서", "round_kind": "OA"}))


class TestExtensionFix2(unittest.TestCase):
    """12-14 ext_fix2 — 귀속 0건이면 올리지 않음(최소 1건 보정 제거), 발송일 모르는 차수는 귀속 불명, 17시 KIPRIS 기한 보정도 종결 신호."""
    DAY = date(2026, 11, 18)

    def _row(self, id_=1, **kw):
        extra = {k: kw.pop(k) for k in ("issuance_date", "round_kind") if k in kw}
        row = _round(id_, due_date=kw.pop("due_date", date(2026, 11, 20)), **kw)
        row.update(extra)
        return row

    def _conn(self, rows, siblings=(), requested=()):
        def respond(sql, params):
            if sql.startswith("SELECT p.id, p.issuance_date"):
                return list(siblings)
            if "ext_status IN ('requested', 'unconfirmed')" in sql:
                return list(requested)
            return list(rows) if "ext_status IN ('', 'confirmed')" in sql else []
        return FakeConn(respond)

    LATER = [{"id": 1, "issuance_date": "2026-10-01", "due_date": "2026-11-20"}, {"id": 2, "issuance_date": "2026-11-10", "due_date": "2026-12-20"}]

    def test_filing_belonging_to_a_later_round_raises_nothing_in_either_path(self):
        r1 = self._row(1, issuance_date="2026-10-01")
        conn = self._conn([r1], self.LATER)
        alerts = dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={})
        self.assertEqual((conn.updates(), alerts), ([], []))
        asked = self._row(1, issuance_date="2026-10-01", ext_status="requested", ext_months=1, ext_requested_at=datetime(2026, 11, 16, 9, 0))
        conn = self._conn([], self.LATER, requested=[asked])
        alerts = dw.check_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={}, drift=False)
        self.assertEqual([u for u in conn.updates() if "due_extended" in u[0]], [])
        self.assertEqual([u[0] for u in conn.updates()], ["UPDATE rounds SET ext_status = 'unconfirmed' WHERE id = %s"])
        self.assertEqual(alerts[0].title, "기연신청서 제출 확인 안 됨 1건")

    def test_any_non_prep_round_without_issuance_blocks_the_whole_application_number(self):
        """12-14 ext_fix3 — 준비 행이 아닌 차수 중 발송일이 없는 것이 하나라도 있으면 그 출원번호의 접수는 어느 차수에도 귀속하지 않는다(부분 귀속 금지)."""
        known = self._row(1, issuance_date="2026-10-01")
        far = {"id": 2, "issuance_date": None, "due_date": "2024-01-10", "stage": "의견제출통지서", "round_n": 1}
        sibs = [{"id": 1, "issuance_date": "2026-10-01", "due_date": "2026-11-20", "stage": "의견제출통지서", "round_n": 2}, far]
        conn = self._conn([known], sibs)
        alerts = dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={})
        self.assertEqual(conn.updates(), [])
        self.assertEqual([a.title for a in alerts], ["기연신청서 귀속 불명 — 사람이 확인 1건"])
        other = self._row(2, issuance_date="2026-11-10", due_date=date(2026, 11, 21), round_n=3)       # 두 후보 중 하나만 올리는 부분 귀속도 없다
        sibs2 = [sibs[0], {"id": 2, "issuance_date": "2026-11-10", "due_date": "2026-11-21", "stage": "의견제출통지서", "round_n": 3},
                 {"id": 3, "issuance_date": None, "due_date": "2026-01-01", "stage": "의견제출통지서", "round_n": 1}]
        conn = self._conn([known, other], sibs2)
        dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={})
        self.assertEqual(conn.updates(), [])

    def test_prep_rows_are_not_attribution_candidates_nor_unknown_rounds(self):
        known = self._row(1, issuance_date="2026-10-01")
        base = {"id": 1, "issuance_date": "2026-10-01", "due_date": "2026-11-20", "stage": "의견제출통지서", "round_n": 2}
        for prep in ({"id": 2, "issuance_date": None, "due_date": None, "stage": "출원", "round_n": 1},
                     {"id": 2, "issuance_date": None, "due_date": None, "stage": "심사청구", "round_n": None},
                     {"id": 2, "issuance_date": None, "due_date": None, "stage": "", "round_n": None},
                     {"id": 2, "issuance_date": "2026-11-10", "due_date": None, "stage": "출원", "round_n": 1}):   # 준비 행은 발송일이 있어도 귀속 후보가 아니다
            conn = self._conn([known], [base, prep])
            dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda a: [_doc("2026-11-16")], hints={})
            self.assertEqual(len(conn.updates()), 1, prep)
        self.assertTrue(dw.is_prep_row({"stage": "출원"}))
        self.assertTrue(dw.is_prep_row({"stage": " 심사청구 "}))
        self.assertFalse(dw.is_prep_row({"stage": "의견제출통지서", "round_n": 1, "due_date": "2026-01-01"}))

    def test_two_rounds_without_issuance_date_attribute_to_neither(self):
        a = self._row(1)
        sibs = [{"id": 1, "issuance_date": None, "due_date": "2026-11-20"}, {"id": 2, "issuance_date": None, "due_date": "2026-11-21"}]
        conn = self._conn([a], sibs)
        alerts = dw.unrequested_extensions(conn, self.DAY, fetch_docs=lambda x: [_doc("2026-11-16")], hints={})
        self.assertEqual(conn.updates(), [])
        self.assertIn("귀속 불명", alerts[0].title)
        asked = self._row(1, ext_status="requested", ext_months=1, ext_requested_at=datetime(2026, 11, 16, 9, 0))
        conn = self._conn([], sibs, requested=[asked])
        alerts = dw.check_extensions(conn, self.DAY, fetch_docs=lambda x: [_doc("2026-11-16")], hints={}, drift=False)
        self.assertEqual([u for u in conn.updates() if "due_extended" in u[0]], [])
        self.assertIn("귀속 불명", alerts[0].lines[0])

    def test_drift_correction_requires_every_closing_signal_and_skips_when_closed_meanwhile(self):
        row = self._row(9, due_date=date(2026, 11, 20))
        conn = FakeConn(lambda sql, p: [row] if "<> 'requested'" in sql else [])
        dw.check_extensions(conn, self.DAY, fetch_due=lambda a: [_notice("2026-12-20")], hints={}, drift=True)
        select = next(sql for sql, _p in conn.executed if "<> 'requested'" in sql)
        self.assertIn("p.closed_date IS NULL", select)
        self.assertIn("p.closed_date IS NULL", conn.updates()[0][0])
        conn = FakeConn(lambda sql, p: [row] if "<> 'requested'" in sql else [])
        conn.update_rowcount = 0                                                    # 읽은 뒤 닫혔다
        hints = {}
        alerts = dw.check_extensions(conn, self.DAY, fetch_due=lambda a: [_notice("2026-12-20")], hints=hints, drift=True)
        self.assertEqual((hints, alerts), ({}, []))


class TestWatcher(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = os.path.join(self.tmp.name, "deadline_state.json")

    def test_tick_syncer_passes_closed_to_the_real_action_syncer(self):
        """12-12 — Watcher.tick 의 syncer 가 실제 main.action_syncer 의 sync 서명(closed 포함)과 맞아야 한다(가짜 syncer 가 못 잡던 불일치)."""
        import main
        OFFICIAL, INTERNAL = date(2026, 12, 24), date(2026, 12, 18)
        cal = FakeCal({(SUBJ, OFFICIAL)})
        closed = [_round(9, round_n=1, due_date=OFFICIAL)]
        rows = [_round(1, round_n=2, due_date=date(2026, 12, 30), due_extended=OFFICIAL)]
        dw.save_state(self.path, {"warn": "2026-12-11", "ext": "2026-12-10"})
        conn = conn_for(rows, [_task(1, "todo", INTERNAL)], closed)
        with patch.object(main, "naver_cal", types.SimpleNamespace(Session=lambda: cal)), \
             patch.object(main, "calendar_names", lambda: NAMES), \
             patch.object(main, "action_subjects", lambda ref, stage=None: [SUBJ]):
            w = dw.Watcher(self.path, lambda: {}, connect=lambda: conn, sync_factory=main.action_syncer, fetch_due=MagicMock(return_value={}))
            alerts = w.tick(datetime(2026, 12, 11, 17, 1))
        self.assertFalse(any("맞추기 실패" in a.title for a in alerts), [(a.title, a.text) for a in alerts])
        self.assertEqual((cal.moves, cal.xmoves), ([], []))

    def test_runs_and_records_late(self):
        dw.save_state(self.path, {"warn": "2026-10-22", "ext": "2026-10-22"})
        conns = []

        def connect():
            conns.append(FakeConn(lambda sql, params: [_round(1, due_date=date(2026, 10, 23))]
                                  if "= %s AND" in sql else []))
            return conns[-1]
        w = dw.Watcher(self.path, lambda: {}, connect=connect, fetch_due=MagicMock())
        alerts = w.tick(datetime(2026, 10, 24, 9, 0))
        self.assertEqual(dw.load_state(self.path), {"warn": "2026-10-23", "ext": "2026-10-23"})
        self.assertEqual(len(alerts), 1)
        self.assertTrue(alerts[0].late)
        self.assertTrue(alerts[0].full_title.startswith("늦은 알림(10-23)"))
        self.assertTrue(all(c.closed and c.commits == 1 for c in conns))
        self.assertEqual(w.tick(datetime(2026, 10, 24, 9, 1)), [])

    def test_extension_hints_saved_then_consumed_by_sync(self):
        """fix2 1 — 연장 확인이 남긴 옛 기한은 state `prev` 에 저장되고, 일정 맞추기가 소비하면 지워진다."""
        dw.save_state(self.path, {"warn": "2026-10-23", "ext": "2026-10-22"})
        row = _round(7, ext_requested_at=date(2026, 10, 20), ext_status="requested", ext_months=1, due_date=date(2026, 11, 23))

        def respond(sql, params):
            if "FROM instructions" in sql:
                return []
            if "ext_status IN" in sql:
                return [row]
            return [_round(7, due_date=date(2026, 11, 23), due_extended=date(2026, 12, 23))] if "r.ref IS NOT NULL" in sql else []
        sync = MagicMock(side_effect=RuntimeError("네이버 오류"))
        sync_factory = lambda: (lambda r, olds, want, others=(): sync(r, olds, want))
        w = dw.Watcher(self.path, lambda: {}, connect=lambda: FakeConn(respond),
                       fetch_docs=lambda app: [_doc("2026-10-23")], sync_factory=sync_factory)
        w.tick(datetime(2026, 10, 23, 18, 0))
        self.assertEqual(dw.load_state(self.path).get("prev"), {"7": ["2026-11-23"]})   # 일정 맞추기가 실패했으니 힌트는 남는다

    def test_hint_save_failure_skips_commit_and_retries(self):
        """fix3 3 — 힌트를 상태 파일에 먼저 저장하고 그 다음 DB 커밋. 저장이 실패하면 커밋하지 않고 다음에 다시 한다."""
        dw.save_state(self.path, {"warn": "2026-10-23", "ext": "2026-10-22"})
        row = _round(7, ext_requested_at=date(2026, 10, 20), ext_status="requested", ext_months=1, due_date=date(2026, 11, 23))
        conns = []

        def connect():
            conns.append(FakeConn(lambda sql, params: [row] if "ext_status IN" in sql else []))
            return conns[-1]
        w = dw.Watcher(self.path, lambda: {}, connect=connect, fetch_docs=lambda app: [_doc("2026-10-23")])
        with patch.object(dw, "save_state", return_value=False):
            alerts = w.tick(datetime(2026, 10, 23, 18, 0))
        self.assertEqual((alerts, conns[0].commits), ([], 0))
        self.assertEqual(dw.load_state(self.path).get("ext"), "2026-10-22")         # 마침으로 기록하지 않음
        self.assertEqual(len(w.pending(datetime(2026, 10, 23, 18, 12))), 1)        # 다시 시도

    def test_hints_saved_before_commit(self):
        dw.save_state(self.path, {"warn": "2026-10-23", "ext": "2026-10-22"})
        row = _round(7, ext_requested_at=date(2026, 10, 20), ext_status="requested", ext_months=1, due_date=date(2026, 11, 23))
        order = []
        conn = FakeConn(lambda sql, params: [row] if "ext_status IN" in sql else [])
        real_commit = conn.commit
        conn.commit = lambda: (order.append(("commit", dw.load_state(self.path).get("prev"))), real_commit())[1]
        dw.Watcher(self.path, lambda: {}, connect=lambda: conn, fetch_docs=lambda app: [_doc("2026-10-23")]).tick(
            datetime(2026, 10, 23, 18, 0))
        self.assertEqual(order[0], ("commit", {"7": ["2026-11-23"]}))               # 커밋 때 이미 파일에 있다

    def test_db_down_retries_later_without_marking(self):
        connect = MagicMock(side_effect=main.db.DbError("NAS 꺼짐"))
        w = dw.Watcher(self.path, lambda: {"warn": "12:00"}, connect=connect)
        self.assertEqual(w.tick(datetime(2026, 10, 24, 12, 1)), [])
        self.assertEqual(dw.load_state(self.path), {})
        self.assertEqual(w.pending(datetime(2026, 10, 24, 12, 5)), [])        # 10분 쉬는 중
        self.assertEqual(len(w.pending(datetime(2026, 10, 24, 12, 12))), 1)
        self.assertEqual(connect.call_count, 1)

    def test_drift_only_on_last_ext_day(self):
        dw.save_state(self.path, {"warn": "2026-10-24", "ext": "2026-10-21"})
        seen = []
        with patch.object(dw, "check_extensions", side_effect=lambda conn, day, docs, due, hints, drift, **kw: seen.append(
                (day, drift)) or []):
            dw.Watcher(self.path, lambda: {}, connect=lambda: FakeConn(lambda s, p: [])).tick(
                datetime(2026, 10, 24, 18, 0))
        self.assertEqual(seen, [(date(2026, 10, 22), False), (date(2026, 10, 23), False), (date(2026, 10, 24), True)])

    def test_deliver(self):
        notify = MagicMock()
        dw.deliver([dw.Alert("대응기한 오늘 — 제출·기연 없음 1건", ["PA-2T8084 R2"])], notify)
        notify.assert_called_once_with("대응기한 오늘 — 제출·기연 없음 1건", "PA-2T8084 R2")
        notify.side_effect = RuntimeError("창 없음")
        dw.deliver([dw.Alert("x", ["y"])], notify)   # 예외를 내지 않는다
        dw.deliver([dw.Alert("x", ["y"])], None)


class TestNaverMoveAndAlert(unittest.TestCase):
    """naver_cal — 제자리 날짜 수정(PUT + If-Match)·MOVE·알림 일정(VALARM). 지우는 요청은 없다."""
    CALS = {"기한": "https://caldav.calendar.naver.com/calendars/me/a/", "알림": "https://caldav.calendar.naver.com/calendars/me/b/"}

    def _session(self, existing=(), body="출원인: 아우디 아게\n출원번호: 10-1"):
        s = naver_cal.Session("id", "pw")
        s._calendars = dict(self.CALS)
        store = {}                                            # url → {ics, etag}
        for c, subj, d in existing:
            store[naver_cal.event_url_for(s._calendars[c], naver_cal.make_uid(c, subj, d))] = {
                "ics": naver_cal.build_ics("u", subj, d, body), "etag": 1}
        calls = []
        s.edit_before_put = False
        s.ignore_conditions = True                            # 실서버 MOVE 는 Overwrite·If-Match·If-None-Match 를 모두 무시하고 덮어쓴다(12-11 시험)
        s.on_get = {}                                         # url → 그 주소를 처음 읽을 때 실행(읽는 사이 사용자 편집을 흉내)

        def request(method, url, body="", headers=None):
            headers = headers or {}
            calls.append((method, url, body, headers))
            e = store.get(url)
            if method == "GET":
                hook = s.on_get.pop(url, None)
                if hook:
                    hook()
                    e = store.get(url)
                return (200, url, e["ics"]) if e else (404, url, "")
            if method == "PROPFIND":
                if not e:
                    return 404, url, ""
                return 207, url, f'<d:multistatus xmlns:d="DAV:"><d:response><d:propstat><d:prop><d:getetag>"{e["etag"]}"</d:getetag></d:prop></d:propstat></d:response></d:multistatus>'
            if method == "PUT":
                if "If-None-Match" in headers and e:
                    return 412, url, ""
                if "If-Match" in headers:
                    if not e:
                        return 404, url, ""
                    if s.edit_before_put:
                        e["etag"] += 1
                    if headers["If-Match"] != f'"{e["etag"]}"':
                        return 412, url, ""
                store[url] = {"ics": body, "etag": (e["etag"] + 1) if e else 1}
                return (200 if e else 201), url, ""
            if method == "MOVE":
                dst = headers["Destination"]
                if not e:
                    return 404, url, ""
                if dst in store and headers.get("Overwrite") == "F" and not s.ignore_conditions:
                    return 412, url, ""
                store[dst] = store.pop(url)
                return 201, url, ""
            raise AssertionError(f"허용하지 않는 요청: {method}")        # DELETE 포함
        s._request = request
        return s, calls, store

    def _url(self, s, cal, subj, day):
        return naver_cal.event_url_for(s._calendars[cal], naver_cal.make_uid(cal, subj, day))

    def test_set_date_in_place_keeps_address_uid_and_body(self):
        s, calls, store = self._session([("기한", "PA-2T8084_의견서", date(2026, 11, 2))])
        url = self._url(s, "기한", "PA-2T8084_의견서", date(2026, 11, 2))
        etag = s.etag(url)
        self.assertEqual(etag, '"1"')
        self.assertEqual(s.set_date_in_place(url, date(2026, 12, 2), etag), "ok")
        put = [c for c in calls if c[0] == "PUT"][0]
        self.assertEqual(put[3]["If-Match"], '"1"')
        self.assertEqual(list(store), [url])                                        # 같은 주소 하나뿐
        body = store[url]["ics"].replace("\r\n ", "")
        self.assertIn("DTSTART;VALUE=DATE:20261202", body)
        self.assertIn("DTEND;VALUE=DATE:20261203", body)
        self.assertIn("UID:u", body)
        self.assertIn("DESCRIPTION:출원인: 아우디 아게\\n출원번호: 10-1", body)            # 설명칸 그대로
        self.assertEqual(naver_cal.ics_start(store[url]["ics"]), date(2026, 12, 2))

    def test_edit_during_update_gives_412_and_is_not_overwritten(self):
        """읽은 뒤 사용자가 고쳤다 — If-Match 가 412 로 막고 덮어쓰지 않는다."""
        s, calls, store = self._session([("기한", "x", date(2026, 11, 2))])
        url = self._url(s, "기한", "x", date(2026, 11, 2))
        etag = s.etag(url)
        s.edit_before_put = True
        before = store[url]["ics"]
        self.assertEqual(s.set_date_in_place(url, date(2026, 12, 2), etag), "changed")
        self.assertEqual(store[url]["ics"], before)
        self.assertEqual([c[0] for c in calls].count("PUT"), 1)                    # 재시도하지 않는다

    def test_move_event_keeps_file_name_and_body(self):
        s, calls, store = self._session([("기한", "x", date(2026, 11, 2))])
        src = self._url(s, "기한", "x", date(2026, 11, 2))
        ics = store[src]["ics"]
        self.assertEqual(s.move_event(src, "알림"), "ok")
        dst = s._calendars["알림"] + src.rsplit("/", 1)[-1]
        self.assertEqual(list(store), [dst])
        self.assertEqual(store[dst]["ics"], ics)                                    # 본문 그대로
        move = [c for c in calls if c[0] == "MOVE"][0]
        self.assertEqual((move[3]["Destination"], move[3]["Overwrite"]), (dst, "F"))

    def test_move_event_does_not_overwrite_existing_target(self):
        s, calls, store = self._session([("기한", "x", date(2026, 11, 2))])
        src = self._url(s, "기한", "x", date(2026, 11, 2))
        dst = s._calendars["알림"] + src.rsplit("/", 1)[-1]
        store[dst] = {"ics": "다른 일정", "etag": 1}
        self.assertEqual(s.move_event(src, "알림"), "exists")
        self.assertNotIn("MOVE", [c[0] for c in calls])                            # 사전 GET 으로 막는다
        self.assertEqual(store[dst]["ics"], "다른 일정")

    def test_move_event_412_is_exists(self):
        s, calls, store = self._session([("기한", "x", date(2026, 11, 2))])
        src = self._url(s, "기한", "x", date(2026, 11, 2))
        plain = s._request
        s._request = lambda m, u, b="", h=None: (412, u, "") if m == "MOVE" else (404, u, "") if (m == "GET" and u != src) else plain(m, u, b, h)
        self.assertEqual(s.move_event(src, "알림"), "exists")
        self.assertIn(src, store)

    def test_set_date_in_place_rechecks_body_before_writing(self):
        s, calls, store = self._session([("기한", "x", date(2026, 11, 2))])
        url = self._url(s, "기한", "x", date(2026, 11, 2))
        stale = store[url]["ics"].replace("출원번호: 10-1", "출원번호: 10-0")                  # 읽었을 때와 다른 본문(같은 초 편집)
        self.assertEqual(s.set_date_in_place(url, date(2026, 12, 2), s.etag(url), stale), "changed")
        self.assertNotIn("PUT", [c[0] for c in calls])

    def test_shift_handles_folded_date_lines_and_preserves_the_rest(self):
        ics = naver_cal.build_ics("u@x", "제목", date(2099, 1, 15), "b")
        ics = ics.replace("DTSTART;VALUE=DATE:20990115", "DTSTART;VALUE=\r\n DATE:20990115").replace("DTEND;VALUE=DATE:20990116", "DTEND;VALUE=DA\r\n TE:20990116")
        ics = ics.replace("TRANSP:TRANSPARENT", "RRULE:FREQ=YEARLY;COUNT=2\r\nEXDATE;VALUE=DATE:20990115\r\nBEGIN:VALARM\r\nTRIGGER:-PT15M\r\nDTSTART:20990115\r\nEND:VALARM")
        out = naver_cal.shift_ics_date(ics, date(2099, 2, 1))
        flat = out.replace("\r\n ", "")
        self.assertIn("DTSTART;VALUE=DATE:20990201", flat)
        self.assertIn("DTEND;VALUE=DATE:20990202", flat)
        self.assertIn("RRULE:FREQ=YEARLY;COUNT=2", flat)
        self.assertIn("EXDATE;VALUE=DATE:20990115", flat)                                  # 원문 그대로
        self.assertIn("TRIGGER:-PT15M\r\nDTSTART:20990115", flat)                          # 알림 안은 건드리지 않음
        self.assertEqual(naver_cal.ics_start(out), date(2099, 2, 1))
        with self.assertRaises(naver_cal.NaverError):
            naver_cal.shift_ics_date(ics.replace("DTSTART;VALUE=\r\n DATE:20990115", "DTSTART;TZID=Asia/Seoul:20990115T090000"), date(2099, 2, 1))

    def test_move_event_rechecks_source_before_move(self):
        s, calls, store = self._session([("기한", "x", date(2026, 11, 2))])
        src = self._url(s, "기한", "x", date(2026, 11, 2))
        self.assertEqual(s.move_event(src, "알림", "다른 본문"), "changed")
        self.assertNotIn("MOVE", [c[0] for c in calls])

    # ── 「조건 무시」 서버(실서버 MOVE 와 같음)에서도 MOVE 가 나가지 않는다 ──

    def _align_names(self, s):
        s._calendars["완료"] = "https://caldav.calendar.naver.com/calendars/me/c/"
        return {dw.CAL_DEFAULT: "기한", dw.CAL_RESPONSE: "알림", dw.CAL_COMPLETE: "완료"}

    def test_ignoring_server_existing_target_never_receives_move(self):
        s, calls, store = self._session([("기한", "x", date(2026, 11, 2))])
        src = self._url(s, "기한", "x", date(2026, 11, 2))
        dst = s._calendars["알림"] + src.rsplit("/", 1)[-1]
        store[dst] = {"ics": "다른 일정", "etag": 1}
        self.assertTrue(s.ignore_conditions)
        self.assertEqual(s.move_event(src, "알림", store[src]["ics"]), "exists")
        self.assertNotIn("MOVE", [c[0] for c in calls])                              # 요청이 서버에 도달하지 않았다
        self.assertEqual(store[dst]["ics"], "다른 일정")                              # 대상 본문 불변
        self.assertIn(src, store)

    def test_ignoring_server_source_edited_between_checks_never_receives_move(self):
        s, calls, store = self._session([("기한", "x", date(2026, 11, 2))])
        src = self._url(s, "기한", "x", date(2026, 11, 2))
        dst = s._calendars["알림"] + src.rsplit("/", 1)[-1]
        original = store[src]["ics"]
        s.on_get[dst] = lambda: store[src].update(ics=original.replace("출원번호: 10-1", "출원번호: 사용자 수정"))   # 사전 GET 사이 편집
        self.assertEqual(s.move_event(src, "알림", original), "changed")
        self.assertNotIn("MOVE", [c[0] for c in calls])
        self.assertIn("사용자 수정", store[src]["ics"])                                # 사용자 편집 그대로
        self.assertNotIn(dst, store)

    def test_ignoring_server_align_with_existing_target_sends_no_move(self):
        """align_action_event 전체 흐름 — 대상 캘린더에 같은 파일이 이미 있으면 MOVE 요청을 보내지 않고 대상 본문도 그대로."""
        s, calls, store = self._session([("기한", "PA-2T8084_의견서", date(2026, 11, 2))])
        names = self._align_names(s)
        src = self._url(s, "기한", "PA-2T8084_의견서", date(2026, 11, 2))
        dst = s._calendars["알림"] + src.rsplit("/", 1)[-1]
        store[dst] = {"ics": "다른 일정", "etag": 1}
        rec = {}
        res, text, loc = dw.align_action_event(s, names, ["PA-2T8084_의견서"], [(dw.CAL_DEFAULT, date(2026, 11, 2))],
                                               (dw.CAL_RESPONSE, date(2026, 11, 2)), (), rec)
        self.assertEqual(res, "target_exists")
        self.assertNotIn("MOVE", [c[0] for c in calls])
        self.assertEqual(store[dst]["ics"], "다른 일정")
        self.assertIn(src, store)

    def test_ignoring_server_align_with_source_edited_before_move_sends_no_move(self):
        s, calls, store = self._session([("기한", "PA-2T8084_의견서", date(2026, 11, 2))])
        names = self._align_names(s)
        src = self._url(s, "기한", "PA-2T8084_의견서", date(2026, 11, 2))
        dst = s._calendars["알림"] + src.rsplit("/", 1)[-1]
        s.on_get[dst] = lambda: store[src].update(ics=store[src]["ics"].replace("출원번호: 10-1", "출원번호: 사용자 수정"))
        res, text, loc = dw.align_action_event(s, names, ["PA-2T8084_의견서"], [(dw.CAL_DEFAULT, date(2026, 11, 2))],
                                               (dw.CAL_RESPONSE, date(2026, 11, 2)), (), {})
        self.assertEqual(res, "stale")
        self.assertNotIn("MOVE", [c[0] for c in calls])
        self.assertIn("사용자 수정", store[src]["ics"])
        self.assertNotIn(dst, store)

    def test_ignoring_server_free_target_still_moves(self):
        """대조 — 대상이 비어 있고 사이 편집도 없으면 MOVE 가 나간다."""
        s, calls, store = self._session([("기한", "PA-2T8084_의견서", date(2026, 11, 2))])
        names = self._align_names(s)
        res, text, loc = dw.align_action_event(s, names, ["PA-2T8084_의견서"], [(dw.CAL_DEFAULT, date(2026, 11, 2))],
                                               (dw.CAL_RESPONSE, date(2026, 11, 2)), (), {})
        self.assertEqual(res, "moved")
        self.assertEqual([c[0] for c in calls].count("MOVE"), 1)

    def test_no_delete_code_left(self):
        for name in ("delete_all_day", "move_all_day", "move_between"):
            self.assertFalse(hasattr(naver_cal.Session, name), name)
        with open(naver_cal.__file__, encoding="utf-8") as f:
            self.assertNotIn('"DELETE"', f.read())

    def test_summary_start_helpers_unfold_long_titles(self):
        ics = naver_cal.build_ics("u", "가" * 40 + "_의견서", date(2026, 1, 1), "")
        self.assertEqual(naver_cal.ics_summary(ics), "가" * 40 + "_의견서")
        self.assertEqual(naver_cal.ics_start(ics), date(2026, 1, 1))

    def test_ics_description_unescape(self):
        ics = naver_cal.build_ics("u", "s", date(2026, 1, 1), "a;b,c\\d\n" + "가" * 60)
        self.assertEqual(naver_cal.ics_description(ics), "a;b,c\\d\n" + "가" * 60)
        self.assertEqual(naver_cal.ics_description(naver_cal.build_ics("u", "s", date(2026, 1, 1), "")), "")


if __name__ == "__main__":
    unittest.main(verbosity=2)
