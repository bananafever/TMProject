# -*- coding: utf-8 -*-
"""「서신 검색」 미리보기의 일본어 → 한국어 번역 화면(12-18, 맥 전용). 규칙·호출은 `ja_translate`(Qt 를 모른다) — 여기는 화면만.

Windows 에서는 이 클래스를 만들지 않는다(`MailSearchPage` 가 `ja_translate.supported()` 일 때만 만든다 — 단추·코드 경로 없음).
번역은 뒤 스레드에서, 결과는 Signal 로 GUI 스레드에 — 세대 번호(`_gen`)가 다르면(다른 메일을 골랐거나 닫음·취소) 늦은 결과를 버린다.
번역문은 저장하지 않는다(.eml·첨부 저장은 원문 그대로) — 이 PC 로컬 캐시만.
"""

import logging
import threading
from html import escape

from PySide6 import QtCore as qtc
from PySide6 import QtWidgets as qtw

import ja_translate

SIDE_MIN_WIDTH = 760            # 가운데(미리보기) 폭이 이보다 좁으면 나란히 대신 위아래 병기
STRIP_WIDTH = 26                # 접은 목록 띠 폭
BAND = "AI 번역(참고) — 회신·제출 근거로 쓰기 전에 원문을 확인하세요"
MODES = (("orig", "원문"), ("tr", "한국어 번역"), ("side", "나란히"))


def _para_html(text: str) -> str:
    return escape(text).replace("\n", "<br>")


class TranslateWindow(qtw.QWidget):
    """읽기 전용 별도 창 — 같은 나란히 보기. 크기·위치를 기억한다."""

    def __init__(self, settings=None):
        super().__init__(None, qtc.Qt.Window)
        self.setWindowTitle("번역 — 원문·한국어 나란히")
        self._settings = settings if settings is not None else qtc.QSettings("TaskManager", "MailTranslate")
        lay = qtw.QVBoxLayout(self)
        lay.setContentsMargins(10, 10, 10, 10)
        self.band = qtw.QLabel(BAND)
        self.band.setStyleSheet("color:#92400E;background:#FEF3C7;border-radius:6px;padding:4px 8px;")
        self.check = qtw.QLabel("")
        self.warn = qtw.QLabel("")                       # 노란 주의 줄(trwarn) — 단정할 수 없는 것
        self.warn.setStyleSheet("color:#7A5200;background:#FBF0D3;border-radius:4px;padding:1px 6px;")
        self.warn.setVisible(False)
        self.view = qtw.QTextBrowser()
        self.view.setReadOnly(True)
        lay.addWidget(self.band)
        lay.addWidget(self.check)
        lay.addWidget(self.warn)
        lay.addWidget(self.view, 1)
        geo = self._settings.value("geometry")
        if geo:
            self.restoreGeometry(geo)
        else:
            self.resize(1000, 700)

    def closeEvent(self, event):
        self._settings.setValue("geometry", self.saveGeometry())
        super().closeEvent(event)


class TranslateUi(qtc.QObject):
    engine_ready = qtc.Signal(object, object, str)       # (메일, Engine 또는 None, 이유)
    progress = qtc.Signal(int, object, int)               # (세대, ChunkResult, 전체 청크 수)
    finished = qtc.Signal(int, bool, str)                 # (세대, 취소됐나, 오류)

    def __init__(self, page, get_model, top_layout, box_layout, splitter, list_frame, body, preview, settings=None):
        super().__init__(page)
        self.page, self.get_model = page, get_model
        self.splitter, self.list_frame, self.body, self.preview = splitter, list_frame, body, preview
        self._settings = settings
        self._gen = 0
        self._tr = None                  # 진행·결과 {text, chunks, results, total, done, cancelled, error, model}
        self._mode = None                # None | orig | tr | side
        self._mail = None
        self._engine = None
        self._saved_sizes = None
        self._narrow_now = None
        self._window = None
        self._cache = None

        self.button = qtw.QPushButton("한국어 번역")
        self.button.setObjectName("secondaryButton")
        self.button.setVisible(False)
        self.button.clicked.connect(self.start)
        top_layout.insertWidget(max(top_layout.count() - 2, 1), self.button)

        self.bar = qtw.QFrame()
        self.bar.setVisible(False)
        bl = qtw.QVBoxLayout(self.bar)
        bl.setContentsMargins(0, 0, 0, 0)
        bl.setSpacing(4)
        row = qtw.QHBoxLayout()
        row.setSpacing(6)
        self.mode_buttons = {}
        for key, label in MODES:
            b = qtw.QPushButton(label)
            b.setCheckable(True)
            b.setObjectName("secondaryButton")
            b.clicked.connect(lambda _c=False, k=key: self.set_mode(k))
            self.mode_buttons[key] = b
            row.addWidget(b)
        self.progress_label = qtw.QLabel("")
        self.progress_label.setMinimumWidth(10)
        self.progress_bar = qtw.QProgressBar()
        self.progress_bar.setFixedWidth(90)
        self.progress_bar.setTextVisible(False)
        self.cancel_btn = qtw.QPushButton("취소")
        self.cancel_btn.setObjectName("secondaryButton")
        self.cancel_btn.clicked.connect(self.cancel)
        self.stack_btn = qtw.QPushButton("위아래로 보기")
        self.stack_btn.setCheckable(True)
        self.stack_btn.setObjectName("secondaryButton")
        self.stack_btn.clicked.connect(lambda _c=False: self._render())
        self.window_btn = qtw.QPushButton("번역 창으로")
        self.window_btn.setObjectName("secondaryButton")
        self.window_btn.clicked.connect(self.open_window)
        self.close_btn = qtw.QPushButton("닫기")
        self.close_btn.setObjectName("secondaryButton")
        self.close_btn.clicked.connect(self.close_view)
        for w in (self.progress_label, self.progress_bar, self.cancel_btn):
            row.addWidget(w)
        row.addStretch()
        row.addWidget(self.close_btn)
        bl.addLayout(row)
        row2 = qtw.QHBoxLayout()                        # 두 줄로 — 한 줄에 다 두면 미리보기 최소 폭이 커져 목록 폭을 되돌릴 수 없다
        row2.setSpacing(6)
        self.check_label = qtw.QLabel("")
        self.check_label.setWordWrap(True)
        self.check_label.setMinimumWidth(10)
        row2.addWidget(self.check_label, 1)
        row2.addWidget(self.stack_btn)
        row2.addWidget(self.window_btn)
        bl.addLayout(row2)
        self.warn_label = qtw.QLabel("")                # 노란 주의 줄(trwarn) — URL 뒤에 붙은 일본어처럼 단정할 수 없는 것
        self.warn_label.setObjectName("trwarn")
        self.warn_label.setStyleSheet("color:#7A5200;background:#FBF0D3;border-radius:4px;padding:1px 6px;")
        self.warn_label.setWordWrap(True)
        self.warn_label.setVisible(False)
        bl.addWidget(self.warn_label)
        self.band_label = qtw.QLabel(BAND)
        self.band_label.setStyleSheet("color:#92400E;background:#FEF3C7;border-radius:6px;padding:3px 8px;")
        self.band_label.setWordWrap(True)
        bl.addWidget(self.band_label)
        box_layout.insertWidget(box_layout.indexOf(body), self.bar)

        self.view = qtw.QTextBrowser()
        self.view.setObjectName("previewBody")
        self.view.setOpenExternalLinks(False)
        self.view.setVisible(False)
        box_layout.insertWidget(box_layout.indexOf(body) + 1, self.view, 1)

        self.strip = qtw.QPushButton("▸")
        self.strip.setToolTip("결과 목록 — 누르면 잠깐 펼칩니다")
        self.strip.setFixedWidth(STRIP_WIDTH)
        self.strip.setSizePolicy(qtw.QSizePolicy.Fixed, qtw.QSizePolicy.Expanding)       # 세로는 늘어난다 — 고정이면 스플리터 높이가 줄어든다
        self.strip.setVisible(False)
        self.strip.clicked.connect(self.peek_list)
        splitter.insertWidget(0, self.strip)

        self.engine_ready.connect(self._on_engine)
        self.progress.connect(self._on_progress)
        self.finished.connect(self._on_finished)
        preview.installEventFilter(self)
        page.installEventFilter(self)
        self._top = None

    # ── 메일이 바뀔 때 ──

    def on_select(self):
        """다른 메일을 골랐다 — 번역 보기·진행 중인 번역을 모두 닫고(늦은 결과는 세대 번호로 버림) 단추도 감춘다."""
        self.close_view()
        self.button.setVisible(False)
        self._mail, self._engine = None, None

    def offer(self, message, text: str):
        """본문을 받았다 — 일본어면 단추를 세운다(자동 번역 없음). 이 PC 의 Ollama·모델은 뒤 스레드에서 확인."""
        self._watch_top()
        self._mail, self._text = message, text
        if not ja_translate.is_japanese(text):
            self.button.setVisible(False)
            return
        self.button.setVisible(True)
        self.button.setEnabled(False)
        self.button.setToolTip("Ollama 확인 중…")
        model = self.get_model() or ""

        def run():
            try:
                eng, why = ja_translate.engine(model)
            except Exception as e:                       # noqa: BLE001
                eng, why = None, str(e)
            self.engine_ready.emit(message, eng, why)
        threading.Thread(target=run, daemon=True).start()

    def _on_engine(self, message, eng, why):
        if message is not self._mail:
            return
        self._engine = eng
        self.button.setEnabled(eng is not None)
        self.button.setToolTip(why if eng is None else f"{eng.model} · 이 PC 에서만 처리(밖으로 나가지 않음)")

    # ── 번역 시작·취소·닫기 ──

    def start(self):
        if self._engine is None or self._mail is None:
            return
        self._gen += 1
        gen, text, eng = self._gen, self._text, self._engine
        chunks = ja_translate.split(text)
        self._tr = {"text": text, "chunks": chunks, "results": [], "total": len(chunks), "done": False, "cancelled": False,
                    "error": "", "model": eng.model}
        self.button.setVisible(False)
        self.bar.setVisible(True)
        self.cancel_btn.setVisible(True)
        self.progress_bar.setRange(0, max(len(chunks), 1))
        self.progress_bar.setValue(0)
        self.set_mode("tr")
        if self._cache is None:
            self._cache = ja_translate.Cache()

        def run():
            try:
                ja_translate.translate(text, eng, cancel=lambda: gen != self._gen,
                                       progress=lambda r, n: self.progress.emit(gen, r, n), cache=self._cache)
                self.finished.emit(gen, gen != self._gen, "")
            except Exception as e:                       # noqa: BLE001
                logging.error(f"번역 실패: {e}")
                self.finished.emit(gen, False, str(e))
        threading.Thread(target=run, daemon=True).start()

    def cancel(self):
        if self._tr and not self._tr["done"]:
            self._gen += 1                               # 늦게 오는 결과는 버린다
            self._tr.update(done=True, cancelled=True)
            self._refresh_status()
            self._render()

    def close_view(self):
        self._gen += 1
        self._tr = None
        self._mode = None
        self.bar.setVisible(False)
        self.warn_label.setVisible(False)
        self.view.setVisible(False)
        self.body.setVisible(True)
        self._restore_list()
        if self._engine is not None and self._mail is not None and ja_translate.is_japanese(getattr(self, "_text", "")):
            self.button.setVisible(True)
        if self._window is not None:
            self._window.view.setHtml("<p style='color:#94A3B8'>번역한 메일이 없습니다 — 메일에서 「한국어 번역」을 누르세요.</p>")
            self._window.check.setText("")
            self._window.warn.setVisible(False)

    def _on_progress(self, gen, result, total):
        if gen != self._gen or self._tr is None:
            return
        self._tr["results"].append(result)
        if result.error:
            self._tr["error"] = result.error
        self.progress_bar.setValue(len(self._tr["results"]))
        self._refresh_status()
        self._render()

    def _on_finished(self, gen, cancelled, error):
        if gen != self._gen or self._tr is None:               # 다른 메일·닫음·취소 — 늦은 결과는 버린다
            return
        self._tr["done"] = True
        if error:
            self._tr["error"] = error
        self.cancel_btn.setVisible(False)
        self._refresh_status()
        self._render()

    # ── 보기 ──

    def set_mode(self, mode):
        if self._tr is None:
            return
        self._mode = mode
        for k, b in self.mode_buttons.items():
            b.setChecked(k == mode)
        self.body.setVisible(mode == "orig")
        self.view.setVisible(mode != "orig")
        if mode == "side":
            self._collapse_list()
        else:
            self._restore_list()
        self._render()

    def _paragraphs(self):
        """[(원문 문단, 번역 문단 또는 None)] — 긴 문단의 청크는 한 문단으로 묶는다. 일부만 되면 된 데까지 + 「…」."""
        tr = self._tr
        by_para = {}
        for i, ch in enumerate(tr["chunks"]):
            by_para.setdefault(ch.para, []).append(i)
        results = {r.index: r for r in tr["results"]}
        out = []
        for para in sorted(by_para):
            idx = by_para[para]
            orig = "".join(tr["chunks"][i].text for i in idx)
            got = [results[i].text for i in idx if i in results and not results[i].error]
            if len(got) == len(idx):
                out.append((orig, "".join(got)))
            elif got:
                out.append((orig, "".join(got) + " …"))
            else:
                out.append((orig, None))
        return out

    def _pending_text(self):
        tr = self._tr
        if tr["error"] or tr["cancelled"]:
            return "(번역되지 않음)"
        return "번역 중…"

    def narrow(self, width=None) -> bool:
        return self.stack_btn.isChecked() or (width if width is not None else self.preview.width()) < SIDE_MIN_WIDTH

    def view_html(self, mode, narrow) -> str:
        tr = self._tr
        if tr is None or mode in (None, "orig"):
            return ""
        grey = "color:#94A3B8;"
        parts = []
        paras = self._paragraphs()
        if mode == "tr":
            for _o, t in paras:
                parts.append("<p>%s</p>" % _para_html(t) if t is not None else "<p style='%s'>%s</p>" % (grey, self._pending_text()))
        elif narrow:
            for o, t in paras:
                parts.append("<p style='color:#94A3B8;font-size:11px;margin-bottom:0'>%s</p>" % _para_html(o))
                parts.append("<p style='margin-top:2px'>%s</p>" % _para_html(t) if t is not None
                             else "<p style='%s'>%s</p>" % (grey, self._pending_text()))
        else:
            rows = []
            for o, t in paras:
                cell = _para_html(t) if t is not None else "<span style='%s'>%s</span>" % (grey, self._pending_text())
                rows.append("<tr><td width='50%%' valign='top' style='border-bottom:1px solid #E2E8F0;color:#475569'>%s</td>"
                            "<td width='50%%' valign='top' style='border-bottom:1px solid #E2E8F0'>%s</td></tr>" % (_para_html(o), cell))
            parts.append("<table width='100%%' cellspacing='0' cellpadding='6'>%s</table>" % "".join(rows))
        return "".join(parts)

    def _render(self):
        if self._tr is None:
            return
        mode = self._mode
        if mode in ("tr", "side"):
            narrow = self.narrow()
            self._narrow_now = narrow
            self.view.setHtml(self.view_html(mode, narrow))
        if self._window is not None and self._window.isVisible():
            self._window.view.setHtml(self.view_html("side", self.narrow(self._window.view.width())))
            self._window.check.setText(self.check_label.text())
            self._window.check.setStyleSheet(self.check_label.styleSheet())
            self._window.warn.setText(self.warn_label.text())
            self._window.warn.setVisible(bool(self.warn_label.text()))

    def _refresh_status(self):
        tr = self._tr
        n, total = len(tr["results"]), tr["total"]
        if tr["error"]:
            state = "번역 실패"
        elif tr["cancelled"]:
            state = "취소됨"
        elif tr["done"]:
            state = "번역 끝 · %s · 이 PC 에서 번역" % tr["model"]
        else:
            state = "번역 중 · 문단 %d / %d" % (min(n + 1, total), total)
        self.progress_label.setText(state)
        missing = [m for r in tr["results"] if r.check for m in r.check.missing]
        notes = []
        for r in tr["results"]:
            for n_ in (r.check.notes if r.check else []):
                if n_ not in notes:
                    notes.append(n_)
        self.warn_label.setText(" · ".join(notes))
        self.warn_label.setVisible(bool(notes))
        if tr["error"]:
            self.check_label.setText("번역하지 못했습니다 — %s" % tr["error"])
            self.check_label.setStyleSheet("color:#B91C1C;")
        elif missing:
            self.check_label.setText("숫자 불일치 — 원문에 있는 %s 이(가) 번역문에 없습니다. 원문을 확인하세요." % " · ".join(missing))
            self.check_label.setStyleSheet("color:#B91C1C;font-weight:600;")
        elif tr["done"] and not tr["cancelled"] and n:
            self.check_label.setText("✓ 날짜·숫자 일치")
            self.check_label.setStyleSheet("color:#15803D;")
        else:
            self.check_label.setText("")

    def _watch_top(self):
        """상위(메인) 창을 지켜본다 — 실제 TM 의 닫기는 메인 창 숨김이다. 페이지가 창에 붙은 뒤에야 알 수 있어 그때그때 건다."""
        top = self.page.window()
        if top is not None and top is not self._top:
            if self._top is not None:
                self._top.removeEventFilter(self)
            self._top = top
            top.installEventFilter(self)

    def eventFilter(self, obj, event):
        if event.type() in (qtc.QEvent.ParentChange, qtc.QEvent.Show) and obj is self.page:
            self._watch_top()
        if obj is self._top and event.type() in (qtc.QEvent.Close, qtc.QEvent.Hide):
            self.close_view()                    # 메인 창을 닫거나(=숨김) 숨길 때도 같다
        if obj in (self.preview, self.page) and event.type() == qtc.QEvent.Close:
            self.close_view()                    # 미리보기 창을 닫으면 세대도 올려 대기 중 청크 호출을 멈추고 결과를 버린다
        if obj is self.preview and event.type() == qtc.QEvent.Resize and self._tr is not None and self._mode == "side":
            if self.narrow(event.size().width()) != self._narrow_now:
                self._render()
        return super().eventFilter(obj, event)

    # ── 목록 접기·복귀(「나란히」) ──

    def _collapse_list(self):
        if self._saved_sizes is None:
            self._saved_sizes = self.splitter.sizes()          # 접기 전 폭 — 복귀 때 그대로
        total = sum(self.splitter.sizes())
        self.list_frame.setVisible(False)
        self.strip.setVisible(True)
        self.splitter.setSizes([STRIP_WIDTH, 0, max(total - STRIP_WIDTH, 0)])

    def _restore_list(self):
        self.strip.setVisible(False)
        self.list_frame.setVisible(True)
        if self._saved_sizes is not None:
            self.splitter.refresh()                              # 다시 보이게 한 위젯의 배치를 먼저 마친 뒤 크기를 되돌린다
            self.splitter.setSizes(self._saved_sizes)
            self._saved_sizes = None

    def peek_list(self):
        """접힌 띠를 눌렀다 — 목록을 다시 펼친다(다른 메일을 고르면 번역 보기가 닫히므로 그대로 복귀)."""
        self._restore_list()

    # ── 번역 창 ──

    def open_window(self):
        if self._tr is None:
            return
        if self._window is None:
            self._window = TranslateWindow(self._settings)
        self._window.show()
        self._window.raise_()
        self._render()
