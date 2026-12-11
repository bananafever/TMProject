"""네이버 캘린더에 종일 일정 등록 (CalDAV). Qt·Outlook 을 모른다.

- 서버: https://caldav.calendar.naver.com — 네이버 2단계 인증을 켠 뒤 발급한 「애플리케이션 비밀번호」로 접속한다
  (네이버 로그인 비밀번호로는 안 된다).
- 계정: 환경변수 `NAVER_ID`·`NAVER_APP_PASSWORD` → 윈도는 %APPDATA%\\TMProject\\naver_cred.dat (DPAPI 봉인 JSON),
  맥은 키체인 「TMProject Naver」 항목(JSON, `security` 명령으로 읽고 쓴다 — 맥에는 DPAPI 가 없다, 10-29).
  `python naver_cal.py --setup` 으로 저장하고, 접속해서 캘린더 이름 목록을 보여 준다.
- 중복: UID 를 (캘린더·제목·날짜)로 정해 `{캘린더}/{UID}.ics` 에 PUT 한다. 이미 있으면 건너뛴다.
- 옮기기: 일정을 지우지 않는다 — 날짜는 같은 주소에 PUT + If-Match 로 고치고, 캘린더는 MOVE 한다.
- 표준 라이브러리만 쓴다(kipris.py 와 같이 urllib).
"""

import base64
import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Dict, Optional, Tuple

BASE_URL = "https://caldav.calendar.naver.com/"
TIMEOUT = 10
MAX_BODY = 2000                      # DESCRIPTION 에 넣을 본문 최대 글자 수

_ENTROPY = b"TMProject/naver/v1"     # DPAPI 보조 엔트로피 (비밀 아님)
_MAC_SERVICE = "TMProject Naver"      # 맥 키체인 항목
_MAC_ACCOUNT = "credentials"
_NS = {"d": "DAV:", "c": "urn:ietf:params:xml:ns:caldav"}


class NaverError(Exception):
    """네이버 캘린더 등록 실패(계정 없음·인증·네트워크·캘린더 없음·응답 형식)."""


# ── 계정 ─────────────────────────────────────────────────────────────

def _cred_path() -> Path:
    base = os.getenv("APPDATA")
    return (Path(base) / "TMProject" if base else Path.home() / ".tmproject") / "naver_cred.dat"


def _security(*args: str, stdin: str = "") -> subprocess.CompletedProcess:
    return subprocess.run(["security", *args], input=stdin, capture_output=True, text=True, timeout=10)


def credentials() -> Optional[Tuple[str, str]]:
    """환경변수 → 맥 키체인 / 윈도 naver_cred.dat. 없으면 None."""
    user = (os.getenv("NAVER_ID") or "").strip()
    password = (os.getenv("NAVER_APP_PASSWORD") or "").strip()
    if user and password:
        return user, password
    try:
        if sys.platform == "darwin":
            done = _security("find-generic-password", "-s", _MAC_SERVICE, "-a", _MAC_ACCOUNT, "-w")
            if done.returncode != 0:
                return None
            text = done.stdout.strip()
            raw = bytes.fromhex(text) if re.fullmatch(r"(?:[0-9a-f]{2})+", text) else text.encode("utf-8")  # ASCII 가 아니면 16진수로 나온다
        else:
            import win32crypt
            _desc, raw = win32crypt.CryptUnprotectData(_cred_path().read_bytes(), _ENTROPY, None, None, 0)
        values = json.loads(raw.decode("utf-8"))
        user, password = values.get("user", "").strip(), values.get("password", "").strip()
        return (user, password) if user and password else None
    except Exception:
        return None


def save_credentials(user: str, password: str) -> str:
    """저장한 곳을 돌려준다. 맥은 비밀번호가 명령줄(ps)에 보이지 않게 `security -i` 의 표준 입력으로,
    따옴표 걱정 없게 16진수(-X)로 넘긴다."""
    data = json.dumps({"user": user, "password": password})
    if sys.platform == "darwin":
        hexed = data.encode("utf-8").hex()
        done = _security("-i", stdin=f'add-generic-password -U -s "{_MAC_SERVICE}" -a {_MAC_ACCOUNT} -X {hexed}\n')
        if done.returncode != 0 or credentials() != (user, password):
            raise NaverError(f"키체인에 저장하지 못했습니다: {(done.stderr or done.stdout).strip()}")
        return f"키체인 「{_MAC_SERVICE}」"
    import win32crypt
    data = data.encode("utf-8")
    path = _cred_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(win32crypt.CryptProtectData(data, "TMProject Naver", _ENTROPY, None, None, 0))
    return str(path)


# ── iCalendar ────────────────────────────────────────────────────────

def make_uid(calendar_name: str, subject: str, day: date) -> str:
    """같은 캘린더·제목·날짜면 늘 같은 UID — 다시 등록하면 중복으로 알아챈다."""
    digest = hashlib.sha1(f"{calendar_name}|{subject}|{day.isoformat()}".encode("utf-8")).hexdigest()
    return f"{digest}@tmproject"


def event_url_for(calendar_url: str, uid: str) -> str:
    """네이버는 PUT 한 경로와 상관없이 일정을 `{UID 전체}.ics` 로 저장한다 — 같은 경로를 써야 다시 찾을 수 있다."""
    return calendar_url + urllib.parse.quote(uid, safe="") + ".ics"


def _escape(text: str) -> str:
    return (text.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\r", "\\n").replace("\n", "\\n"))


def _fold(line: str) -> str:
    """RFC 5545: 한 줄 75 옥텟 — UTF-8 글자를 쪼개지 않고 접는다."""
    out, cur, size = [], "", 0
    for ch in line:
        n = len(ch.encode("utf-8"))
        if size + n > 75:
            out.append(cur)
            cur, size = " ", 1
        cur += ch
        size += n
    out.append(cur)
    return "\r\n".join(out)


def build_ics(uid: str, subject: str, day: date, body: str, now: Optional[datetime] = None) -> str:
    """종일 일정 하나 (DTEND 는 다음날 — 종일 일정의 끝은 배타적)."""
    now = now or datetime.now(timezone.utc)
    if len(body) > MAX_BODY:
        body = body[:MAX_BODY] + "…"
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//TMProject//TaskManager//KO",
        "CALSCALE:GREGORIAN",
        "BEGIN:VEVENT",
        f"UID:{uid}",
        f"DTSTAMP:{now.astimezone(timezone.utc):%Y%m%dT%H%M%SZ}",
        f"DTSTART;VALUE=DATE:{day:%Y%m%d}",
        f"DTEND;VALUE=DATE:{day + timedelta(days=1):%Y%m%d}",
        f"SUMMARY:{_escape(subject)}",
        *([f"DESCRIPTION:{_escape(body)}"] if body else []),
        "TRANSP:TRANSPARENT",
        "END:VEVENT",
        "END:VCALENDAR",
    ]
    return "\r\n".join(_fold(line) for line in lines) + "\r\n"


def ics_description(ics: str) -> str:
    """일정 iCalendar 의 (VEVENT) DESCRIPTION 을 풀어 돌려준다. 없으면 ""."""
    unfolded = re.sub(r"\r?\n[ \t]", "", ics or "")
    in_alarm = False
    for line in unfolded.splitlines():
        if line == "BEGIN:VALARM":
            in_alarm = True
        elif line == "END:VALARM":
            in_alarm = False
        elif not in_alarm and re.match(r"DESCRIPTION[;:]", line):
            value = line.split(":", 1)[1] if ":" in line else ""
            return re.sub(r"\\([\\;,nN])", lambda m: "\n" if m.group(1) in "nN" else m.group(1), value)
    return ""


def _unfold(ics: str) -> str:
    return re.sub(r"\r?\n[ \t]", "", ics or "")


def _vevent_lines(ics: str):
    in_alarm = False
    for line in _unfold(ics).splitlines():
        if line == "BEGIN:VALARM":
            in_alarm = True
        elif line == "END:VALARM":
            in_alarm = False
        elif not in_alarm:
            yield line


def ics_summary(ics: str) -> str:
    """일정 iCalendar 의 (VEVENT) SUMMARY. 없으면 ""."""
    for line in _vevent_lines(ics):
        if re.match(r"SUMMARY[;:]", line):
            value = line.split(":", 1)[1] if ":" in line else ""
            return re.sub(r"\\([\\;,nN])", lambda m: "\n" if m.group(1) in "nN" else m.group(1), value)
    return ""


def ics_start(ics: str) -> Optional[date]:
    """종일 일정의 DTSTART 날짜. 종일이 아니거나 없으면 None."""
    for line in _vevent_lines(ics):
        m = re.match(r"DTSTART[^:]*:(\d{8})$", line)
        if m:
            return datetime.strptime(m.group(1), "%Y%m%d").date()
    return None


def shift_ics_date(ics: str, new_day: date) -> str:
    """종일 일정의 DTSTART·DTEND 만 새 날짜로(길이는 그대로) — 그 밖의 줄(제목·설명·알림·RRULE·EXDATE …)은 한 글자도 건드리지 않는다.
    줄 접기(RFC 5545)로 접힌 DTSTART·DTEND 도 풀어 고친 뒤 다시 접는다. 종일(VALUE=DATE)이 아니면 NaverError."""
    start = ics_start(ics)
    if start is None:
        raise NaverError("종일 일정이 아니어서 날짜를 고치지 않습니다.")
    delta = new_day - start
    out, alarm = [], False
    lines = re.findall(r"[^\n]*\n|[^\n]+", ics)
    i = 0
    while i < len(lines):
        block = [lines[i]]
        i += 1
        while i < len(lines) and lines[i][:1] in (" ", "\t"):        # 접힌 이어진 줄
            block.append(lines[i])
            i += 1
        raw = "".join(block)
        logical = re.sub(r"\r?\n[ \t]", "", raw).rstrip("\r\n")
        eol = raw[len(raw.rstrip("\r\n")):]
        if logical == "BEGIN:VALARM":
            alarm = True
        elif logical == "END:VALARM":
            alarm = False
        m = None if alarm else re.match(r"(DTSTART|DTEND)([^:]*):(\d{8})$", logical)
        if m:
            day = datetime.strptime(m.group(3), "%Y%m%d").date() + delta
            out.append(_fold(f"{m.group(1)}{m.group(2)}:{day:%Y%m%d}") + eol)
        else:
            out.append(raw)
    return "".join(out)


# ── CalDAV ───────────────────────────────────────────────────────────

class _NoRedirect(urllib.request.HTTPRedirectHandler):
    """PROPFIND·PUT 의 리다이렉트는 직접 따라간다(urllib 은 GET 만 따라감)."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


_opener = urllib.request.build_opener(_NoRedirect)


def _parse_multistatus(text: str) -> ET.Element:
    try:
        return ET.fromstring(text)
    except ET.ParseError:
        raise NaverError("네이버 캘린더 응답이 XML 이 아닙니다.")


class Session:
    """한 번의 등록(일정 여러 개) 동안 접속 정보·캘린더 목록을 재사용한다.

    만들 때는 아무것도 하지 않는다. 첫 호출에서 계정을 읽고 캘린더를 찾는다.
    한 번 실패하면 같은 오류를 그대로 내서, 네트워크가 끊겼을 때 일정마다 기다리지 않는다.
    """

    def __init__(self, user: str = "", password: str = ""):
        self._cred = (user, password) if user and password else None
        self._calendars: Optional[Dict[str, str]] = None
        self._error: Optional[NaverError] = None

    # 요청 ─────────────────────────────────────────────
    def _auth(self) -> str:
        if self._cred is None:
            self._cred = credentials()
        if self._cred is None:
            raise NaverError("네이버 계정이 없습니다 (python naver_cal.py --setup 또는 환경변수 NAVER_ID·NAVER_APP_PASSWORD).")
        token = base64.b64encode(f"{self._cred[0]}:{self._cred[1]}".encode("utf-8")).decode("ascii")
        return f"Basic {token}"

    def _request(self, method: str, url: str, body: str = "", headers: Optional[dict] = None):
        """(상태 코드, 최종 URL, 응답 본문). 2xx·404·412 가 아니면 NaverError."""
        headers = {"Authorization": self._auth(), **(headers or {})}
        data = body.encode("utf-8") if body else None
        for _hop in range(4):
            req = urllib.request.Request(url, data=data, headers=headers, method=method)
            try:
                with _opener.open(req, timeout=TIMEOUT) as res:
                    return res.status, url, res.read().decode("utf-8", errors="replace")
            except urllib.error.HTTPError as e:
                location = e.headers.get("Location") if e.headers else None
                if e.code in (301, 302, 303, 307, 308) and location:
                    nxt = urllib.parse.urljoin(url, location)
                    if urllib.parse.urlparse(nxt).netloc != urllib.parse.urlparse(BASE_URL).netloc:
                        raise NaverError(f"네이버 캘린더가 다른 서버로 보냈습니다: {nxt}")
                    url = nxt
                    continue
                if e.code in (404, 412):
                    return e.code, url, ""
                if e.code == 401:
                    raise NaverError("네이버 인증 실패 (아이디·애플리케이션 비밀번호 확인).")
                raise NaverError(f"네이버 캘린더가 HTTP {e.code} 로 답했습니다.")
            except (urllib.error.URLError, OSError) as e:
                raise NaverError(f"네이버 캘린더에 연결하지 못했습니다: {type(e).__name__}")
        raise NaverError("네이버 캘린더 리다이렉트가 너무 많습니다.")

    def _propfind(self, url: str, depth: str, prop_xml: str):
        body = ('<?xml version="1.0" encoding="utf-8"?>'
                f'<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:prop>{prop_xml}</d:prop></d:propfind>')
        status, final, text = self._request("PROPFIND", url, body, {
            "Depth": depth, "Content-Type": "application/xml; charset=utf-8"})
        if status != 207:
            raise NaverError(f"네이버 캘린더 PROPFIND 가 {status} 로 답했습니다.")
        return final, _parse_multistatus(text)

    def _href(self, url: str, prop_xml: str, path: str) -> str:
        final, root = self._propfind(url, "0", prop_xml)
        el = root.find(f".//d:prop/{path}/d:href", _NS)
        if el is None or not (el.text or "").strip():
            raise NaverError(f"네이버 캘린더에서 {path} 를 찾지 못했습니다.")
        return urllib.parse.urljoin(final, el.text.strip())

    # 캘린더 ───────────────────────────────────────────
    def calendars(self) -> Dict[str, str]:
        """{캘린더 이름: URL} — 일정(VEVENT)을 담을 수 있는 캘린더만."""
        if self._error:
            raise self._error
        if self._calendars is not None:
            return self._calendars
        try:
            principal = self._href(BASE_URL, "<d:current-user-principal/>", "d:current-user-principal")
            home = self._href(principal, "<c:calendar-home-set/>", "c:calendar-home-set")
            final, root = self._propfind(
                home, "1", "<d:displayname/><d:resourcetype/><c:supported-calendar-component-set/>")
            found = {}
            for resp in root.findall("d:response", _NS):
                href = resp.find("d:href", _NS)
                if href is None or resp.find(".//d:resourcetype/c:calendar", _NS) is None:
                    continue
                comps = resp.findall(".//c:supported-calendar-component-set/c:comp", _NS)
                if comps and not any(c.get("name") == "VEVENT" for c in comps):
                    continue
                name_el = resp.find(".//d:displayname", _NS)
                url = urllib.parse.urljoin(final, href.text.strip())
                name = (name_el.text or "").strip() if name_el is not None else ""
                found[name or url] = url if url.endswith("/") else url + "/"
            self._calendars = found
            return found
        except NaverError as e:
            self._error = e
            raise

    def _event_url(self, calendar_name: str, uid: str) -> str:
        url = self.calendars().get(calendar_name)
        if not url:
            raise NaverError(f"네이버 캘린더 「{calendar_name}」 가 없습니다.")
        return event_url_for(url, uid)

    def exists(self, calendar_name: str, subject: str, day: date) -> bool:
        """이 앱이 같은 캘린더·제목·날짜로 등록한 일정이 이미 있는가 (읽기만 함)."""
        status, _final, _text = self._request("GET", self._event_url(calendar_name, make_uid(calendar_name, subject, day)))
        return status != 404

    def add_all_day(self, calendar_name: str, subject: str, day: date, body: str) -> bool:
        """종일 일정 하나. 추가했으면 True, 이미 있으면 False. 실패하면 NaverError."""
        if self.exists(calendar_name, subject, day):
            return False
        uid = make_uid(calendar_name, subject, day)
        event_url = self._event_url(calendar_name, uid)
        status, _final, _text = self._request("PUT", event_url, build_ics(uid, subject, day, body), {
            "Content-Type": "text/calendar; charset=utf-8", "If-None-Match": "*"})
        if status == 412:
            return False
        if status == 404:
            raise NaverError(f"네이버 캘린더 「{calendar_name}」 에 일정을 쓰지 못했습니다 (HTTP 404).")
        return True

    # 옮기기 (기한 확인) ───────────────────────────────

    # 옮기기 — 일정을 지우지 않는다: 같은 주소에서 날짜만 고치거나(PUT + If-Match) 캘린더 사이를 MOVE 한다 ─────────
    def url_for(self, calendar_name: str, name: str) -> str:
        """캘린더 안의 일정 파일 주소 — `name` 은 파일명(`{UID}.ics`, 일정을 처음 만들 때 정해져 날짜를 고쳐도 그대로)."""
        url = self.calendars().get(calendar_name)
        if not url:
            raise NaverError(f"네이버 캘린더 「{calendar_name}」 가 없습니다.")
        return url + name

    def name_for(self, calendar_name: str, subject: str, day: date) -> str:
        """이 앱이 (캘린더·제목·날짜)로 등록한 일정의 파일명."""
        return urllib.parse.quote(make_uid(calendar_name, subject, day), safe="") + ".ics"

    def read(self, url: str) -> Optional[str]:
        """일정 본문(iCalendar). 없으면 None."""
        status, _final, text = self._request("GET", url)
        return None if status == 404 else text

    def etag(self, url: str) -> Optional[str]:
        """PROPFIND getetag — GET 응답에는 ETag 헤더가 없다. 일정이 없으면 None."""
        body = ('<?xml version="1.0" encoding="utf-8"?><d:propfind xmlns:d="DAV:"><d:prop><d:getetag/></d:prop></d:propfind>')
        status, _final, text = self._request("PROPFIND", url, body, {"Depth": "0", "Content-Type": "application/xml; charset=utf-8"})
        if status == 404:
            return None
        if status != 207:
            raise NaverError(f"네이버 캘린더 getetag 가 {status} 로 답했습니다.")
        el = _parse_multistatus(text).find(".//d:getetag", _NS)
        return (el.text or "").strip() or None if el is not None else None

    def set_date_in_place(self, url: str, new_day: date, etag: str, text: Optional[str] = None) -> str:
        """종일 일정의 날짜(DTSTART·DTEND)만 고쳐 같은 주소에 PUT + `If-Match: etag`. 「ok」 · 그 사이 바뀌었으면(412) 「changed」(쓰지 않음)."""
        if not etag:
            raise NaverError("ETag 가 없어 일정을 고치지 않습니다.")
        current = self.read(url)                 # ETag 는 초 단위라 같은 초의 편집은 못 잡는다 — 쓰기 직전에 본문을 다시 읽어 비교한다
        if current is None:
            raise NaverError("일정이 없어졌습니다.")
        if text is not None and current != text:
            return "changed"
        status, _final, _t = self._request("PUT", url, shift_ics_date(current, new_day), {
            "Content-Type": "text/calendar; charset=utf-8", "If-Match": etag})
        if status == 412:
            return "changed"
        if status == 404:
            raise NaverError("일정이 없어졌습니다 (HTTP 404).")
        return "ok"

    def move_event(self, src_url: str, dst_calendar: str, expect_text: Optional[str] = None) -> str:
        """다른 캘린더로 MOVE(같은 파일명). 대상에 이미 있으면(사전 GET 200 · 412) 「exists」 — 덮어쓰지 않는다. 옮겼으면 「ok」.

        실서버는 MOVE 의 `Overwrite: F`·`If-Match`·`If-None-Match` 를 **무시**한다(시험 12-11: 대상을 덮어쓰고 201) — 보호는 MOVE 직전의 GET 뿐이다:
        대상이 비어 있는지 확인한 뒤 원본을 다시 읽어 `expect_text`(앞서 읽은 본문)와 다르면 「changed」(사이에 편집됨).
        """
        dst_url = self.url_for(dst_calendar, src_url.rsplit("/", 1)[-1])
        status, _final, _t = self._request("GET", dst_url)
        if status != 404:
            return "exists"
        if expect_text is not None:
            now = self.read(src_url)
            if now is None:
                raise NaverError("옮길 일정이 없어졌습니다.")
            if now != expect_text:
                return "changed"
        status, _final, _t = self._request("MOVE", src_url, "", {"Destination": dst_url, "Overwrite": "F"})
        if status == 412:
            return "exists"
        if status == 404:
            raise NaverError("옮길 일정이 없어졌습니다 (HTTP 404).")
        return "ok"


# ── 설정 도우미 ──────────────────────────────────────────────────────

def _setup():
    import getpass
    user = input("네이버 아이디: ").strip()
    password = getpass.getpass("애플리케이션 비밀번호(입력이 보이지 않음): ").strip()
    if not user or not password:
        print("아이디·비밀번호가 비어 있습니다.")
        return 1
    try:
        names = sorted(Session(user, password).calendars())
    except NaverError as e:
        print(f"접속 실패: {e}")
        return 1
    try:
        print(f"저장: {save_credentials(user, password)}")
    except NaverError as e:
        print(e)
        return 1
    print("\n네이버 캘린더 목록:")
    for name in names:
        print(f"  - {name}")
    print('\nsettings.json 에 다음을 넣으세요 (이름은 위 목록에서):')
    print('  "naver_calendars": {"Mail": "<캘린더 이름>", "No_Instructions": "<캘린더 이름>"}')
    return 0


if __name__ == "__main__":
    import sys
    if "--setup" in sys.argv[1:]:
        sys.exit(_setup())
    print("사용법: python naver_cal.py --setup")
