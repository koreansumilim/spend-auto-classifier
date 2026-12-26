#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
카드·통장 내역 1초 자동 분류기 (spend-auto-classifier) — Playwright 전수 검증

실행:
    python3 tests/verify.py            # 로컬 전수 검증 + previews/report.json
    python3 tests/verify.py --live     # 배포된 GitHub Pages 라이브 검증 + tests/live_report.json

검증 항목(로컬):
  A. 정적/SEO: title·description·keywords·OG/Twitter·canonical·JSON-LD(WebApplication·FAQPage)·
     robots.txt·sitemap.xml·.nojekyll·lang=ko·면책·개인정보 안내
  B. config.js: siteUrl · aiFinderBanner 라이브 활성 · coupangActive:false 플레이스홀더 +
     공식 대가성 문구 · adsense 준비 슬롯(기본 비활성)
  C. 순수 로직: 키워드 분류(30+), 금액/날짜 파싱, CSV·TSV 파싱, 헤더 자동 매핑(카드·은행 8종),
     집계, CSV 직렬화
  D. 샘플 E2E: 총 지출 995,000원·24건·최다 공과금·세무 증빙 참고 합계 755,100원,
     입금 1건 지출 제외, 카테고리 재지정 시 합계·차트·직접 지정 배지 즉시 반영
  E. 모드 전환: 세무 경비 모드 ↔ 생활 가계부 모드(세무 힌트 열·4번째 카드 전환)
  F. 검색·분류 필터·CSV 다운로드(파일명·UTF-8 BOM·헤더·행 수)
  G. 파일 업로드: UTF-8 카드 CSV · EUC-KR 은행 CSV · 엑셀 붙여넣기(TSV) · 수동 컬럼 매핑 폴백 · .xlsx
  H. 반응형: 데스크톱 1280px / 모바일 390px 가로 스크롤 0, 모바일 카드형 표, 터치 타깃
  I. 슬롯: AI 부수익 진단기 배너 활성 · 쿠팡 슬롯 off(준비) · AdSense 컨테이너 준비(hidden)
  J. 콘솔/페이지/네트워크 에러 0 · 외부 요청 0 · 스크린샷/OG 저장
"""

import io
import json
import os
import re
import socket
import subprocess
import sys
import time
import urllib.request
import zipfile
from datetime import datetime, timezone, timedelta
from xml.sax.saxutils import escape as xml_escape

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PREVIEWS = os.path.join(ROOT, "previews")
REPORT_PATH = os.path.join(HERE, "report.json")
LIVE_REPORT_PATH = os.path.join(HERE, "live_report.json")
TODAY = "2026-12-20"
DEPLOY_URL = "https://koreansumilim.github.io/spend-auto-classifier/"
EXPORT_FILENAME = "분류완료_가계부_세무정리.csv"
AI_FINDER_URL = "https://koreansumilim.github.io/ai-income-finder/"
OFFICIAL_COUPANG_DISCLOSURE = "이 포스팅은 쿠팡 파트너스 활동의 일환으로, 이에 따른 일정액의 수수료를 제공받습니다."
# 하단 쿠팡 배너 (무라 A4 서류 보관 아코디언 파일)
COUPANG_URL = "https://link.coupang.com/a/jDjbrUC93A"
COUPANG_TITLE = "정리한 카드·통장 내역, 종이 서류로 보관한다면"
# 중간 쿠팡 추천 카드 (절세 공부 · 업로드 카드 바로 아래 네이티브 팁 카드)
MID_COUPANG_URL = "https://link.coupang.com/a/jDi9f0X2Ci"
MID_COUPANG_KICKER = "📌 실무에서 많이 쓰는 참고 도서"
MID_COUPANG_TITLE = "경비·공제 기준이 헷갈릴 때 옆에 두면 좋은 절세 입문서"
MID_COUPANG_DESC = "한 권으로 끝내는 개인사업자 절세 공부 (2025 개정판) — 사업 경비와 공제 항목을 정리할 때 같이 보기 좋은 책이에요."
MID_COUPANG_CTA = "도서 살펴보기"
# 함께 보면 좋은 실전 가이드 (2팀 임출판 크티 PDF 워크북 · 결과 영역 아래)
EBOOK_GUIDE_URL = "https://ctee.kr/item/store/134192"
EBOOK_GUIDE_TITLE = "2027년 1월 무지출 챌린지"
EBOOK_GUIDE_PRICE = "4,900원"
EBOOK_GUIDE_CTA = "워크북 살펴보기"
CSV_HEADER = "날짜,출처,가맹점,금액(원),분류,세무 힌트,매칭 키워드,직접 수정,메모"

BUNDLED_LIBS = "/workspace/.local/chromium-deps/root/usr/lib/x86_64-linux-gnu"
if os.path.isdir(BUNDLED_LIBS):
    cur = os.environ.get("LD_LIBRARY_PATH", "")
    if BUNDLED_LIBS not in cur:
        os.environ["LD_LIBRARY_PATH"] = BUNDLED_LIBS + (":" + cur if cur else "")

from playwright.sync_api import sync_playwright  # noqa: E402

KST = timezone(timedelta(hours=9))

NO_SMOOTH_SCROLL = (
    "document.addEventListener('DOMContentLoaded', () => {"
    "  const s = document.createElement('style');"
    "  s.textContent = 'html{scroll-behavior:auto !important}';"
    "  document.head.appendChild(s);"
    "});"
)

results = []
metrics = {}


def check(cid, name, cond, detail=""):
    ok = bool(cond)
    results.append({"id": cid, "name": name, "ok": ok, "detail": str(detail)})
    print(f"[{'PASS' if ok else 'FAIL'}] {cid} — {name}" + (f" :: {detail}" if detail else ""))
    return ok


def free_port():
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    port = s.getsockname()[1]
    s.close()
    return port


def wait_port(port, timeout=10):
    end = time.time() + timeout
    while time.time() < end:
        with socket.socket() as s:
            if s.connect_ex(("127.0.0.1", port)) == 0:
                return True
        time.sleep(0.1)
    return False


class ConsoleTracker:
    def __init__(self, base_origin):
        self.base_origin = base_origin
        self.console_errors = []
        self.page_errors = []
        self.external_requests = []
        self.failed_requests = []

    def attach(self, page, label=""):
        def on_console(msg):
            if msg.type == "error":
                self.console_errors.append(f"{label}: {msg.text}")

        def on_pageerror(err):
            self.page_errors.append(f"{label}: {err}")

        def on_request(req):
            url = req.url
            if url.startswith("data:") or url.startswith("blob:"):
                return
            if not url.startswith(self.base_origin):
                (self.external_requests.append(f"{label}: {url}") if ("goatcounter" not in url and "gc.zgo.at" not in url) else None)

        def on_failed(req):
            if req.url.startswith("data:"):
                return
            self.failed_requests.append(f"{label}: {req.url} ({req.failure})")

        page.on("console", on_console)
        page.on("pageerror", on_pageerror)
        page.on("request", on_request)
        page.on("requestfailed", on_failed)


def overflow_info(page):
    return page.evaluate(
        """() => {
            const de = document.documentElement;
            const win = window.innerWidth;
            const offenders = [];
            document.querySelectorAll('body *').forEach(el => {
                const cs = getComputedStyle(el);
                if (cs.display === 'none' || cs.visibility === 'hidden') return;
                const r = el.getBoundingClientRect();
                if (r.width > 0 && (r.right > win + 1 || r.left < -1)) {
                    offenders.push({tag: el.tagName, cls: el.className && String(el.className).slice(0, 60), left: Math.round(r.left), right: Math.round(r.right)});
                }
            });
            return {docScrollWidth: de.scrollWidth, bodyScrollWidth: document.body.scrollWidth, innerWidth: win, offenders: offenders.slice(0, 8)};
        }"""
    )


def hide_toast(page):
    page.evaluate("() => { const t = document.querySelector('#toast'); if (t) t.hidden = true; }")


def waiver_header_for_shots(page):
    page.evaluate("() => { const h = document.querySelector('.site-header'); if (h) h.style.position = 'static'; }")


def restore_header(page):
    page.evaluate("() => { const h = document.querySelector('.site-header'); if (h) h.style.position = ''; }")


# ---------------------------------------------------------------------------
# 테스트 픽스처 생성
# ---------------------------------------------------------------------------
def make_xlsx(rows):
    """rows: 2차원 리스트 (문자열 또는 숫자). 최소 OOXML xlsx 바이트 생성."""
    shared = []
    shared_index = {}

    def sst_idx(text):
        if text in shared_index:
            return shared_index[text]
        shared_index[text] = len(shared)
        shared.append(text)
        return shared_index[text]

    def col_letter(j):
        s = ""
        j += 1
        while j:
            j, rem = divmod(j - 1, 26)
            s = chr(65 + rem) + s
        return s

    sheet_rows = []
    for r, row in enumerate(rows, start=1):
        cells = []
        for c, val in enumerate(row):
            ref = f"{col_letter(c)}{r}"
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                cells.append(f'<c r="{ref}"><v>{val}</v></c>')
            else:
                idx = sst_idx(str(val))
                cells.append(f'<c r="{ref}" t="s"><v>{idx}</v></c>')
        sheet_rows.append(f'<row r="{r}">' + "".join(cells) + "</row>")
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetData>" + "".join(sheet_rows) + "</sheetData></worksheet>"
    )
    sst_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(shared)}" uniqueCount="{len(shared)}">' +
        "".join(f"<si><t>{xml_escape(s)}</t></si>" for s in shared) +
        "</sst>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="내역" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        "</Relationships>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        "</Types>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        zf.writestr("xl/sharedStrings.xml", sst_xml)
    return buf.getvalue()


def make_og_image(browser, path):
    html = """<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><style>
      * { box-sizing: border-box; margin: 0; padding: 0; }
      body { width: 1200px; height: 630px; overflow: hidden; font-family: "Noto Sans CJK KR", "Apple SD Gothic Neo", sans-serif;
        background: radial-gradient(720px 460px at 92% -4%, #CDEFE9, transparent 62%), radial-gradient(680px 440px at -4% 100%, #D7E6F6, transparent 64%), #EEF3F9; }
      .wrap { position: relative; width: 100%; height: 100%; padding: 54px 68px; display: flex; flex-direction: column; justify-content: space-between; }
      .brand { display: flex; align-items: center; gap: 14px; font-weight: 800; font-size: 25px; color: #16263D; }
      .mark { width: 54px; height: 54px; border-radius: 14px; background: #2F5A8A; display: flex; align-items: center; justify-content: center; }
      .eyebrow { display: inline-block; margin-top: 16px; padding: 9px 18px; border-radius: 999px; background: #FFFFFF; border: 1px solid #C9DCEF; color: #2F5A8A; font-weight: 800; font-size: 21px; }
      h1 { font-weight: 900; font-size: 66px; line-height: 1.2; letter-spacing: -3.5px; color: #16263D; margin-top: 16px; }
      h1 em { font-style: normal; color: #157F73; background: #D9F3EE; padding: 0 8px; border-radius: 8px; }
      p.sub { margin-top: 14px; font-size: 24px; color: #33465F; font-weight: 600; }
      .chips { display: flex; gap: 11px; margin-top: 20px; flex-wrap: wrap; }
      .chips span { font-size: 19px; font-weight: 700; padding: 9px 17px; border-radius: 999px; border: 1px solid #D6E1EE; background: #FFFFFF; color: #2F5A8A; }
      .chips span:nth-child(1) { background: #E1F6F2; border-color: #B7E2DA; color: #157F73; }
      .chips span:nth-child(2) { background: #E4EEF8; border-color: #BFD3E8; color: #1F4066; }
      .cards { position: absolute; right: 54px; top: 128px; width: 310px; display: grid; gap: 12px; }
      .card { background: #fff; border: 1px solid #D6E1EE; border-radius: 16px; padding: 16px 18px; box-shadow: 0 18px 34px -22px rgba(22,38,61,.4); }
      .card small { font-size: 15px; color: #5E7189; font-weight: 700; }
      .card strong { display: block; margin-top: 2px; font-size: 29px; color: #16263D; letter-spacing: -1px; }
      .card b { color: #157F73; }
      .num { position: absolute; right: 60px; bottom: 26px; font-size: 120px; font-weight: 900; color: rgba(22,38,61,0.06); letter-spacing: -5px; }
    </style></head><body><div class="wrap">
      <div>
        <div class="brand"><span class="mark"><svg width="36" height="36" viewBox="0 0 40 40"><rect x="10" y="7" width="20" height="26" rx="4.5" fill="#F3F8FC"/><path d="M14.5 14h11M14.5 19h7.5M14.5 24h11M14.5 29h5" stroke="#2F5A8A" stroke-width="2.2" stroke-linecap="round"/><circle cx="26.5" cy="19" r="3.4" fill="#1FA898"/></svg></span>내역분류기</div>
        <div class="eyebrow">100% 브라우저 로컬 처리 · 무료</div>
        <h1>카드·통장 내역,<br>1초 만에 <em>자동 분류</em> 끝.</h1>
        <p class="sub">CSV · 엑셀(.xlsx) 올리면 끝 — 세무 경비 모드 · 생활 가계부 모드</p>
      </div>
      <div class="chips"><span>서버 전송 없음</span><span>신한·국민·삼성·현대·토스·카카오뱅크</span><span>UTF-8 BOM CSV 내보내기</span><span>EUC-KR 자동 인식</span></div>
      <div class="cards">
        <div class="card"><small>총 지출</small><strong>995,000원</strong></div>
        <div class="card"><small>세무 증빙 참고 합계</small><strong><b>755,100원</b></strong></div>
        <div class="card"><small>최다 지출 카테고리</small><strong>공과금·세금·임대</strong></div>
      </div>
      <div class="num">1s</div>
    </div></body></html>"""
    page = browser.new_page(viewport={"width": 1200, "height": 630}, device_scale_factor=1)
    page.set_content(html, wait_until="load")
    page.wait_for_timeout(150)
    page.screenshot(path=path)
    page.close()


# ---------------------------------------------------------------------------
# 순수 로직 검증 (브라우저 안 SpendClassifier API)
# ---------------------------------------------------------------------------
CLASSIFY_CASES = [
    ("스타벅스 코리아", "food"), ("배달의민족", "food"), ("김밥천국", "food"), ("GS25 편의점", "food"),
    ("파리바게뜨", "food"), ("쿠팡이츠", "food"), ("이마트24", "food"),
    ("카카오T 택시", "transport"), ("티머니", "transport"), ("GS칼텍스 주유소", "transport"),
    ("하이패스", "transport"), ("KTX 예매 (코레일)", "transport"), ("공영주차장", "transport"),
    ("SKT 통신요금", "telecom"), ("KT 인터넷", "telecom"), ("LG U+ 통신", "telecom"),
    ("넷플릭스", "telecom"), ("네이버플러스 멤버십", "telecom"), ("ChatGPT Plus (OpenAI)", "telecom"),
    ("Adobe Creative Cloud", "telecom"), ("Audible" if False else "카페24 호스팅", "telecom"),
    ("쿠팡", "supplies"), ("다이소", "supplies"), ("올리브영", "supplies"), ("교보문고", "supplies"),
    ("알파문구", "supplies"), ("이마트", "supplies"), ("네이버쇼핑", "supplies"),
    ("2차 회식 (을지로 호프)", "gathering"), ("삼성꽃집 화환", "gathering"), ("노래방", "gathering"),
    ("축의금 선물", "gathering"),
    ("아파트 관리비", "bills"), ("한국전력공사", "bills"), ("서울도시가스", "bills"),
    ("국민건강보험공단", "bills"), ("국민연금공단", "bills"), ("국세청", "bills"),
    ("동네 철물점", "etc"), ("알수없는가게", "etc"),
]

AMOUNT_CASES = [
    ("1,234,500", 1234500), ("₩12,000", 12000), ("23000원", 23000), ("-5,000", -5000),
    ("(3,000)", -3000), ("", None), ("-", None), ("0", 0), (12345, 12345),
]

DATE_CASES = [
    ("2026-12-01 08:12:40", "2026-12-01"), ("2026.12.01", "2026-12-01"), ("2026/12/1", "2026-12-01"),
    ("20261201", "2026-12-01"), ("12/05", "2026-12-05"), ("2026년 12월 20일", "2026-12-20"),
]

MAPPING_CASES = [
    ("신한카드", ["이용일자", "가맹점명", "이용금액", "결제방법"], {"date": 0, "merchant": 1, "amount": 2, "memo": 3}),
    ("국민카드", ["거래일시", "가맹점", "승인금액"], {"date": 0, "merchant": 1, "amount": 2}),
    ("삼성카드", ["거래일자", "가맹점명", "결제금액", "할부개월"], {"date": 0, "merchant": 1, "amount": 2}),
    ("현대카드", ["이용일", "가맹점명", "승인금액(원)", "취소여부"], {"date": 0, "merchant": 1, "amount": 2}),
    ("토스뱅크", ["거래 일시", "적요", "출금", "입금", "잔액"], {"date": 0, "merchant": 1, "amount": 2, "deposit": 3}),
    ("카카오뱅크", ["거래일시", "적요", "출금액", "입금액", "잔액"], {"date": 0, "merchant": 1, "amount": 2, "deposit": 3}),
    ("시중은행", ["날짜", "내용", "출금금액", "입금금액"], {"date": 0, "merchant": 1, "amount": 2, "deposit": 3}),
    ("거래내역 일반", ["거래일자", "적요", "거래금액", "잔액"], {"date": 0, "merchant": 1, "amount": 2}),
]


def wait_sum(page, expected_text, timeout=6000):
    page.wait_for_function(
        "(t) => { const el = document.querySelector('#sum-total'); return el && el.textContent.trim() === t; }",
        arg=expected_text, timeout=timeout,
    )


def run_live(browser):
    """배포된 라이브 URL 검증 + live_report.json"""
    started_at = datetime.now(KST).isoformat(timespec="seconds")
    tracker = ConsoleTracker("https://koreansumilim.github.io")
    live_results_before = len(results)
    try:
        req = urllib.request.Request(DEPLOY_URL, headers={"User-Agent": "Mozilla/5.0 spend-auto-classifier-verify"})
        with urllib.request.urlopen(req, timeout=20) as r:
            status = r.status
            body = r.read().decode("utf-8", "ignore")
        check("live.http200", "라이브 URL HTTP 200 · index.html 서빙(다중 파일 합산·출처·쿠팡 배너 반영)",
              status == 200 and "카드·통장 내역" in body and "다른 카드사·통장 파일 추가" in body
              and "여러 카드사·통장" in body and "<th scope=\"col\">출처</th>" in body, f"HTTP {status}")
        req2 = urllib.request.Request(DEPLOY_URL + "config.js", headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req2, timeout=20) as r2:
            cfg = r2.read().decode("utf-8", "ignore")
        check("live.config",
              "라이브 config.js: siteUrl·aiFinderBanner 활성·coupangActive:true·중간/하단 상품·링크·대가성 문구",
              "spend-auto-classifier/" in cfg and "ai-income-finder" in cfg
              and "coupangActive: true" in cfg
              and MID_COUPANG_TITLE in cfg and MID_COUPANG_URL in cfg
              and COUPANG_TITLE in cfg and COUPANG_URL in cfg
              and OFFICIAL_COUPANG_DISCLOSURE in cfg and "2027 가계부" not in cfg,
              "config.js 200")
        check("live.config_ebook",
              "라이브 config.js: ebookGuide(2팀 전자책) 활성 · 제목·가격·링크",
              "ebookGuide:" in cfg and EBOOK_GUIDE_TITLE in cfg and EBOOK_GUIDE_URL in cfg
              and EBOOK_GUIDE_PRICE in cfg and "enabled: true" in cfg,
              "ebookGuide → " + EBOOK_GUIDE_URL)

        ctx = browser.new_context(viewport={"width": 1280, "height": 900}, device_scale_factor=1)
        ctx.add_init_script(NO_SMOOTH_SCROLL)
        page = ctx.new_page()
        tracker.attach(page, "live-desktop")
        page.goto(DEPLOY_URL, wait_until="load")
        page.wait_for_timeout(400)
        check("live.title", "라이브 title·h1 확인",
              "카드·통장 내역 1초 자동 분류기" in page.title() and "자동 분류" in page.locator("h1").inner_text(),
              page.title())
        page.screenshot(path=os.path.join(PREVIEWS, "live_desktop_landing.png"))
        page.click("#sample-btn")
        page.wait_for_selector("#result:not([hidden])")
        wait_sum(page, "995,000원")
        hide_toast(page)
        vals = page.evaluate("""() => ({
            total: document.querySelector('#sum-total').textContent.trim(),
            count: document.querySelector('#sum-count').textContent.trim(),
            top: document.querySelector('#sum-topcat').textContent.trim(),
            tax: document.querySelector('#sum-tax').textContent.trim(),
            rows: document.querySelectorAll('#tx-body tr').length,
            sources: Array.from(document.querySelectorAll('#tx-body .tx-source')).map(td => td.innerText.trim()),
            chips: Array.from(document.querySelectorAll('#loaded-files .file-chip')).map(li => li.innerText.replace(/\\s+/g, ' ').trim()),
            ai: document.querySelector('#ai-finder-slot').getAttribute('data-slot-state'),
            aiHref: document.getElementById('ai-finder-cta') ? document.getElementById('ai-finder-cta').getAttribute('href') : '',
            cp: document.querySelector('#coupang-banner-slot').getAttribute('data-slot-state'),
            cpTitle: document.querySelector('.promo-coupang .promo-title') ? document.querySelector('.promo-coupang .promo-title').textContent.trim() : '',
            cpHref: document.getElementById('coupang-cta') ? document.getElementById('coupang-cta').getAttribute('href') : '',
            cpTarget: document.getElementById('coupang-cta') ? document.getElementById('coupang-cta').getAttribute('target') : '',
            cpRel: document.getElementById('coupang-cta') ? document.getElementById('coupang-cta').getAttribute('rel') : '',
            cpCta: document.getElementById('coupang-cta') ? document.getElementById('coupang-cta').textContent.trim() : '',
            cpDisclosure: document.getElementById('coupang-disclosure') ? document.getElementById('coupang-disclosure').textContent : '',
            cm: document.querySelector('#coupang-mid-slot').getAttribute('data-slot-state'),
            cmTag: document.querySelector('#coupang-mid-card') ? document.querySelector('#coupang-mid-card').tagName : '',
            cmKicker: document.querySelector('.tip-pick-kicker') ? document.querySelector('.tip-pick-kicker').textContent.trim() : '',
            cmTitle: document.querySelector('.tip-pick-title') ? document.querySelector('.tip-pick-title').textContent.trim() : '',
            cmDesc: document.querySelector('.tip-pick-desc') ? document.querySelector('.tip-pick-desc').textContent.trim() : '',
            cmPartner: document.querySelector('#coupang-mid-card') ? document.querySelector('#coupang-mid-card').textContent.includes('쿠팡 파트너스') : false,
            cmBadgeCount: document.querySelectorAll('#coupang-mid-card .promo-badge').length,
            cmFootFont: document.querySelector('.tip-pick-foot') ? getComputedStyle(document.querySelector('.tip-pick-foot')).fontSize : '',
            cmHref: document.getElementById('coupang-mid-card') ? document.getElementById('coupang-mid-card').getAttribute('href') : '',
            cmTarget: document.getElementById('coupang-mid-card') ? document.getElementById('coupang-mid-card').getAttribute('target') : '',
            cmRel: document.getElementById('coupang-mid-card') ? document.getElementById('coupang-mid-card').getAttribute('rel') : '',
            cmCta: document.getElementById('coupang-mid-cta') ? document.getElementById('coupang-mid-cta').textContent.trim() : '',
            cmDisclosure: document.getElementById('coupang-mid-disclosure') ? document.getElementById('coupang-mid-disclosure').textContent : '',
            eg: document.querySelector('#ebook-guide-slot') ? document.querySelector('#ebook-guide-slot').getAttribute('data-slot-state') : '',
            egTag: document.querySelector('#ebook-guide-card') ? document.querySelector('#ebook-guide-card').tagName : '',
            egKicker: document.querySelector('#ebook-guide-card .book-guide-kicker') ? document.querySelector('#ebook-guide-card .book-guide-kicker').textContent : '',
            egTitle: document.getElementById('ebook-guide-title') ? document.getElementById('ebook-guide-title').textContent : '',
            egPrice: document.querySelector('#ebook-guide-card .book-guide-price') ? document.querySelector('#ebook-guide-card .book-guide-price').textContent : '',
            egNote: document.querySelector('#ebook-guide-card .book-guide-note') ? document.querySelector('#ebook-guide-card .book-guide-note').textContent : '',
            egPoints: Array.from(document.querySelectorAll('#ebook-guide-card .book-guide-points li')).map(x => x.textContent),
            egHref: document.getElementById('ebook-guide-cta') ? document.getElementById('ebook-guide-cta').getAttribute('href') : '',
            egTarget: document.getElementById('ebook-guide-cta') ? document.getElementById('ebook-guide-cta').getAttribute('target') : '',
            egRel: document.getElementById('ebook-guide-cta') ? document.getElementById('ebook-guide-cta').getAttribute('rel') : '',
            egCta: document.getElementById('ebook-guide-cta') ? document.getElementById('ebook-guide-cta').textContent.trim() : '',
            egText: document.getElementById('ebook-guide-card') ? document.getElementById('ebook-guide-card').textContent : '',
        })""")
        metrics["live_desktop"] = vals
        check("live.sample", "라이브 샘플 분류: 995,000원·24건·공과금·세무 증빙 755,100원·25행·출처 '예시 내역'",
              vals["total"] == "995,000원" and vals["count"] == "24건" and vals["top"] == "공과금·세금·임대"
              and vals["tax"] == "755,100원" and vals["rows"] == 25
              and len(vals["sources"]) == 25 and all(x == "예시 내역" for x in vals["sources"])
              and len(vals["chips"]) == 1 and "예시 내역" in vals["chips"][0],
              json.dumps({k: vals[k] for k in ("total", "count", "top", "tax", "rows")}, ensure_ascii=False))
        check("live.slots", "라이브 슬롯: AI 진단기 active · 쿠팡(중간·하단) active · 전자책 가이드 active",
              vals["ai"] == "active" and vals["aiHref"] == AI_FINDER_URL and vals["cp"] == "active" and vals["cm"] == "active" and vals["eg"] == "active",
              f"ai={vals['ai']} cp={vals['cp']} cm={vals['cm']} eg={vals['eg']}")
        check("live.coupang_banner",
              "라이브 쿠팡 배너(하단): 실제 상품명·단축 링크(_blank/noopener sponsored)·공식 대가성 문구",
              vals["cpTitle"] == COUPANG_TITLE and vals["cpHref"] == COUPANG_URL
              and vals["cpTarget"] == "_blank" and "noopener" in vals["cpRel"] and "sponsored" in vals["cpRel"]
              and vals["cpCta"] == "쿠팡에서 보기" and vals["cpDisclosure"] == OFFICIAL_COUPANG_DISCLOSURE,
              f"{vals['cpTitle']} · {vals['cpHref']}")
        check("live.coupang_mid_banner",
              "라이브 쿠팡 중간 팁 카드: 실제 문구·카드 전체 링크(_blank/noopener sponsored)·조용한 11px 고지 문구",
              vals["cmTag"] == "A" and vals["cmKicker"] == MID_COUPANG_KICKER
              and vals["cmTitle"] == MID_COUPANG_TITLE and vals["cmDesc"] == MID_COUPANG_DESC
              and vals["cmHref"] == MID_COUPANG_URL and vals["cmPartner"] is True and vals["cmBadgeCount"] == 0
              and vals["cmFootFont"] == "11px"
              and vals["cmTarget"] == "_blank" and "noopener" in vals["cmRel"] and "sponsored" in vals["cmRel"]
              and vals["cmCta"] == MID_COUPANG_CTA + " →" and vals["cmDisclosure"] == OFFICIAL_COUPANG_DISCLOSURE,
              f"{vals['cmTitle']} · {vals['cmHref']}")
        check("live.ebook_guide",
              "라이브 전자책 가이드 카드(2팀): 제목·가격·구성칩·CTA·링크(_blank/noopener · 비스폰서) · 쿠팡 파트너스 문구 없음",
              vals["egTag"] == "ARTICLE" and vals["egKicker"] == "함께 보면 좋은 실전 가이드"
              and vals["egTitle"] == EBOOK_GUIDE_TITLE and vals["egPrice"] == EBOOK_GUIDE_PRICE
              and "크티 PDF 워크북" in vals["egNote"] and len(vals["egPoints"]) == 3
              and vals["egCta"] == EBOOK_GUIDE_CTA and vals["egHref"] == EBOOK_GUIDE_URL
              and vals["egTarget"] == "_blank" and vals["egRel"] == "noopener"
              and "쿠팡 파트너스" not in vals["egText"],
              f"{vals['egTitle']} · {vals['egHref']} · {vals['egRel']}")
        page.evaluate("() => document.querySelector('#result').scrollIntoView({block:'start'})")
        page.wait_for_timeout(200)
        page.screenshot(path=os.path.join(PREVIEWS, "live_desktop_result.png"))
        # CSV 다운로드 (라이브 샘플)
        try:
            with page.expect_download(timeout=8000) as dl:
                page.click("#export-btn")
            d = dl.value
            path = d.path()
            data = open(path, "rb").read()
            txt_s = data.decode("utf-8-sig")
            lines_s = txt_s.splitlines()
            check("live.export", "라이브 CSV 다운로드: 파일명·UTF-8 BOM·9열(출처) 헤더·25행·출처 '예시 내역'",
                  d.suggested_filename == EXPORT_FILENAME and data[:3] == b"\xef\xbb\xbf"
                  and len(lines_s) == 26 and lines_s[0] == CSV_HEADER
                  and "2026-12-01,예시 내역,스타벅스 코리아,5600,식비·카페,주의,스타벅스,N," in txt_s,
                  f"{d.suggested_filename} · {len(data)} bytes")
        except Exception as e:  # noqa: BLE001
            check("live.export", "라이브 CSV 다운로드: 파일명·UTF-8 BOM·9열(출처) 헤더·25행·출처 '예시 내역'", False, str(e)[:120])
        # 모드 전환 (라이브)
        page.locator('label[for="mode-household"]').click()
        page.wait_for_timeout(150)
        hh = page.evaluate("""() => ({
            cls: document.querySelector('#result').className,
            label: document.querySelector('#sum-tax-label').textContent.trim(),
            val: document.querySelector('#sum-tax').textContent.trim(),
            taxColVisible: (() => { const el = document.querySelector('#ledger-table th.col-tax'); return el ? getComputedStyle(el).display !== 'none' : false; })(),
        })""")
        check("live.mode", "라이브 생활 가계부 모드: 세무 열 숨김 · 4번째 카드 '최대 지출 1건' 210,000원",
              "mode-household" in hh["cls"] and hh["label"] == "최대 지출 1건" and hh["val"] == "210,000원"
              and hh["taxColVisible"] is False, json.dumps(hh, ensure_ascii=False))
        page.locator('label[for="mode-tax"]').click()
        page.wait_for_timeout(120)

        # ---------- 라이브 다중 파일 합산 (2개 동시 → 3번째 추가 → 칩 제거 → CSV) ----------
        csv_shinhan = (
            "이용일자,가맹점명,이용금액,결제방법\n"
            "2026-12-01,스타벅스 코리아,\"5,600\",신용\n"
            "2026-12-02,카카오T 택시,9200,체크\n"
            "2026-12-03,동네 철물점,15000,신용\n"
        ).encode("utf-8")
        xlsx_kb = make_xlsx([
            ["거래일시", "가맹점", "승인금액"],
            ["2026-12-05 10:00", "배달의민족", 23500],
            ["2026-12-06 12:00", "한국전력공사", 42600],
        ])
        toss_csv = (
            "거래일,적요,출금,입금,잔액\n"
            "2026.12.08,넷플릭스,\"13,500\",,\"3,000,000\"\n"
            "2026.12.09,아파트 관리비,\"210,000\",,\"2,790,000\"\n"
            "2026.12.10,급여,,3200000,\"5,990,000\"\n"
        ).encode("utf-8")
        try:
            page.click("#reset-btn")
            page.wait_for_timeout(150)
            csv_shinhan = (
                "이용일자,가맹점명,이용금액,결제방법\n"
                "2026-12-01,스타벅스 코리아,\"5,600\",신용\n"
                "2026-12-02,카카오T 택시,9200,체크\n"
                "2026-12-03,동네 철물점,15000,신용\n"
            ).encode("utf-8")
            xlsx_kb = make_xlsx([
                ["거래일시", "가맹점", "승인금액"],
                ["2026-12-05 10:00", "배달의민족", 23500],
                ["2026-12-06 12:00", "한국전력공사", 42600],
            ])
            page.set_input_files("#file-input", files=[
                {"name": "신한카드.csv", "mimeType": "text/csv", "buffer": csv_shinhan},
                {"name": "국민카드.xlsx", "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "buffer": xlsx_kb},
            ])
            wait_sum(page, "95,900원")
            page.wait_for_timeout(250)
            hide_toast(page)
            lm = page.evaluate("""() => ({
                total: document.querySelector('#sum-total').textContent.trim(),
                count: document.querySelector('#sum-count').textContent.trim(),
                top: document.querySelector('#sum-topcat').textContent.trim(),
                topSub: document.querySelector('#sum-topcat-sub').textContent.trim(),
                tax: document.querySelector('#sum-tax').textContent.trim(),
                rows: document.querySelectorAll('#tx-body tr').length,
                sources: Array.from(document.querySelectorAll('#tx-body .tx-source')).map(td => td.innerText.trim()),
                chips: Array.from(document.querySelectorAll('#loaded-files .file-chip')).map(li => li.innerText.replace(/\\s+/g, ' ').trim()),
                segs: Array.from(document.querySelectorAll('#donut circle[data-cat]')).map(c => c.getAttribute('data-cat')),
                meta: document.querySelector('#result-meta').textContent.trim(),
            })""")
            metrics["live_multi"] = lm
            check("live.multi_merge",
                  "라이브 다중 선택(신한카드.csv+국민카드.xlsx): 95,900원·5건·최다 공과금 44.4%·세무 증빙 51,800원·출처/칩 2개",
                  lm["total"] == "95,900원" and lm["count"] == "5건" and lm["rows"] == 5
                  and lm["top"] == "공과금·세금·임대" and lm["topSub"] == "42,600원 · 44.4%"
                  and lm["tax"] == "51,800원" and "파일 2개 합산" in lm["meta"]
                  and lm["sources"] == ["신한카드", "신한카드", "신한카드", "국민카드", "국민카드"]
                  and len(lm["chips"]) == 2 and lm["segs"] == ["bills", "food", "etc", "transport"],
                  f"{lm['total']} · {lm['sources']} · {lm['segs']}")
            page.evaluate("() => document.querySelector('#result').scrollIntoView({block:'start'})")
            page.wait_for_timeout(200)
            page.screenshot(path=os.path.join(PREVIEWS, "live_desktop_multi.png"))
            toss_csv = (
                "거래일,적요,출금,입금,잔액\n"
                "2026.12.08,넷플릭스,\"13,500\",,\"3,000,000\"\n"
                "2026.12.09,아파트 관리비,\"210,000\",,\"2,790,000\"\n"
                "2026.12.10,급여,,3200000,\"5,990,000\"\n"
            ).encode("utf-8")
            with page.expect_file_chooser() as fc:
                page.click("#add-file-btn")
            fc.value.set_files(files=[{"name": "토스뱅크.csv", "mimeType": "text/csv", "buffer": toss_csv}])
            wait_sum(page, "319,400원")
            page.wait_for_timeout(250)
            hide_toast(page)
            lm2 = page.evaluate("""() => ({
                total: document.querySelector('#sum-total').textContent.trim(),
                count: document.querySelector('#sum-count').textContent.trim(),
                rows: document.querySelectorAll('#tx-body tr').length,
                topSub: document.querySelector('#sum-topcat-sub').textContent.trim(),
                tax: document.querySelector('#sum-tax').textContent.trim(),
                chips: Array.from(document.querySelectorAll('#loaded-files .file-chip')).map(li => li.innerText.replace(/\\s+/g, ' ').trim()),
                sources: Array.from(document.querySelectorAll('#tx-body .tx-source')).map(td => td.innerText.trim()),
            })""")
            check("live.multi_append",
                  "라이브 '+ 파일 추가'로 토스뱅크.csv 이어 붙임: 319,400원·7건·입금 1건·최다 252,600원(79.1%)·칩 3개",
                  lm2["total"] == "319,400원" and lm2["count"] == "7건" and lm2["rows"] == 8
                  and lm2["topSub"] == "252,600원 · 79.1%" and lm2["tax"] == "275,300원"
                  and len(lm2["chips"]) == 3 and lm2["sources"].count("토스뱅크") == 3,
                  f"{lm2['total']} · {lm2['chips']}")
            with page.expect_download(timeout=8000) as dl:
                page.click("#export-btn")
            d2 = dl.value
            t2 = open(d2.path(), "rb").read().decode("utf-8-sig")
            l2 = t2.splitlines()
            check("live.multi_export",
                  "라이브 합산 CSV: 9열(출처) 헤더·9행(헤더+8)·출처 신한3/국민2/토스3",
                  l2[0] == CSV_HEADER and len(l2) == 9
                  and sum(1 for x in l2[1:] if ",신한카드," in x) == 3
                  and sum(1 for x in l2[1:] if ",국민카드," in x) == 2
                  and sum(1 for x in l2[1:] if ",토스뱅크," in x) == 3
                  and "2026-12-10,토스뱅크,급여,3200000,수입(지출제외),-" in t2,
                  f"rows={len(l2)}")
            hide_toast(page)
            page.locator('#loaded-files .file-chip', has_text='국민카드.xlsx').locator('.file-chip-remove').click()
            wait_sum(page, "253,300원")
            page.wait_for_timeout(200)
            lm3 = page.evaluate("""() => ({
                total: document.querySelector('#sum-total').textContent.trim(),
                count: document.querySelector('#sum-count').textContent.trim(),
                topSub: document.querySelector('#sum-topcat-sub').textContent.trim(),
                tax: document.querySelector('#sum-tax').textContent.trim(),
                chips: Array.from(document.querySelectorAll('#loaded-files .file-chip')).map(li => li.innerText.replace(/\\s+/g, ' ').trim()),
                sources: Array.from(document.querySelectorAll('#tx-body .tx-source')).map(td => td.innerText.trim()),
            })""")
            check("live.multi_remove",
                  "라이브 칩 '국민카드.xlsx ×' 제거 → 253,300원·5건·공과금 210,000원(82.9%)·세무 증빙 232,700원·칩 2개",
                  lm3["total"] == "253,300원" and lm3["count"] == "5건"
                  and lm3["topSub"] == "210,000원 · 82.9%" and lm3["tax"] == "232,700원"
                  and len(lm3["chips"]) == 2 and ",국민카드," not in ",".join(lm3["sources"])
                  and lm3["sources"].count("신한카드") == 3 and lm3["sources"].count("토스뱅크") == 3,
                  f"{lm3['total']} · {lm3['chips']}")
            hide_toast(page)
        except Exception as e:  # noqa: BLE001
            check("live.multi_exception", "라이브 다중 파일 합산 검증 예외 없음", False, str(e)[:300])

        # ---------- 쿠팡 파트너스 배너 + 공식 대가성 문구 한 화면 스크린샷 (1팀 전달용) ----------
        page.click("#sample-btn")
        page.wait_for_selector("#result:not([hidden])")
        wait_sum(page, "995,000원")
        hide_toast(page)
        page.evaluate("() => document.querySelector('#coupang-banner').scrollIntoView({block:'center'})")
        page.wait_for_timeout(250)
        hide_toast(page)
        coupon_shot = os.path.join(PREVIEWS, "live_coupang_banner_for_1team.png")
        page.screenshot(path=coupon_shot)
        coupon_size = os.path.getsize(coupon_shot) if os.path.exists(coupon_shot) else 0
        check("live.coupang_screenshot",
              "라이브 쿠팡 배너·링크·공식 대가성 문구가 한 화면에 보이는 PNG 저장(5MB 이하)",
              os.path.exists(coupon_shot) and 5000 < coupon_size <= 5 * 1024 * 1024
              and page.evaluate("""() => {
                  const b = document.querySelector('#coupang-banner');
                  const d = document.getElementById('coupang-disclosure');
                  const c = document.getElementById('coupang-cta');
                  if (!b || !d || !c) return false;
                  const br = b.getBoundingClientRect(), dr = d.getBoundingClientRect(), cr = c.getBoundingClientRect();
                  const inView = (r) => r.top >= 0 && r.bottom <= window.innerHeight && r.left >= 0 && r.right <= window.innerWidth;
                  return inView(br) && inView(dr) && inView(cr) && d.textContent === %s;
              }""" % json.dumps(OFFICIAL_COUPANG_DISCLOSURE)),
              f"previews/live_coupang_banner_for_1team.png · {coupon_size} bytes")
        # 슬롯 스크린샷
        page.locator("#slots").scroll_into_view_if_needed()
        page.wait_for_timeout(150)
        page.screenshot(path=os.path.join(PREVIEWS, "live_desktop_slots.png"))
        # 중간 쿠팡 추천 카드 라이브 스크린샷
        page.evaluate("() => document.getElementById('coupang-mid-slot').scrollIntoView({block: 'center'})")
        page.wait_for_timeout(250)
        hide_toast(page)
        mid_shot = os.path.join(PREVIEWS, "live_coupang_mid_card.png")
        page.screenshot(path=mid_shot)
        mid_size = os.path.getsize(mid_shot) if os.path.exists(mid_shot) else 0
        check("live.coupang_mid_screenshot",
              "라이브 중간 쿠팡 카드·대가성 문구·CTA가 한 화면에 보이는 PNG 저장",
              os.path.exists(mid_shot) and mid_size > 5000
              and page.evaluate("""() => {
                  const b = document.getElementById('coupang-mid-card');
                  const d = document.getElementById('coupang-mid-disclosure');
                  const c = document.getElementById('coupang-mid-cta');
                  if (!b || !d || !c) return false;
                  const br = b.getBoundingClientRect(), dr = d.getBoundingClientRect(), cr = c.getBoundingClientRect();
                  const inView = (r) => r.top >= 0 && r.bottom <= window.innerHeight && r.left >= 0 && r.right <= window.innerWidth;
                  return inView(br) && inView(dr) && inView(cr) && d.textContent === %s;
              }""" % json.dumps(OFFICIAL_COUPANG_DISCLOSURE)),
              f"previews/live_coupang_mid_card.png · {mid_size} bytes")

        # 모바일 라이브
        mctx = browser.new_context(viewport={"width": 390, "height": 844}, device_scale_factor=2, is_mobile=True, has_touch=True)
        mctx.add_init_script(NO_SMOOTH_SCROLL)
        pm = mctx.new_page()
        tracker.attach(pm, "live-mobile")
        pm.goto(DEPLOY_URL, wait_until="load")
        pm.wait_for_timeout(300)
        pm.click("#sample-btn")
        pm.wait_for_selector("#result:not([hidden])")
        wait_sum(pm, "995,000원")
        hide_toast(pm)
        ov = overflow_info(pm)
        check("live.mobile_overflow", "라이브 모바일 390px 결과 화면 가로 스크롤 0",
              ov["docScrollWidth"] <= ov["innerWidth"] and not ov["offenders"],
              f"scrollWidth {ov['docScrollWidth']} / {ov['innerWidth']}")
        pm.evaluate("() => window.scrollTo(0, 0)")
        pm.evaluate("() => document.querySelector('#result').scrollIntoView({block:'start'})")
        pm.wait_for_timeout(200)
        pm.screenshot(path=os.path.join(PREVIEWS, "live_mobile_result.png"))
        # 모바일 다중 파일 합산 화면
        pm.click("#reset-btn")
        pm.wait_for_timeout(150)
        pm.set_input_files("#file-input", files=[
            {"name": "신한카드.csv", "mimeType": "text/csv", "buffer": csv_shinhan},
            {"name": "국민카드.xlsx", "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "buffer": xlsx_kb},
        ])
        wait_sum(pm, "95,900원")
        pm.wait_for_timeout(250)
        hide_toast(pm)
        ov_m2 = overflow_info(pm)
        check("live.mobile_multi_overflow", "라이브 모바일 390px 다중 파일 합산(칩 2개·출처 열 포함) 가로 스크롤 0",
              ov_m2["docScrollWidth"] <= ov_m2["innerWidth"] and not ov_m2["offenders"]
              and pm.evaluate("() => document.querySelectorAll('#loaded-files .file-chip').length") == 2,
              f"scrollWidth {ov_m2['docScrollWidth']} / {ov_m2['innerWidth']} · offenders {ov_m2['offenders'][:3]}")
        pm.evaluate("() => window.scrollTo(0, 0)")
        pm.evaluate("() => document.querySelector('#result').scrollIntoView({block:'start'})")
        pm.wait_for_timeout(200)
        pm.screenshot(path=os.path.join(PREVIEWS, "live_mobile_multi.png"))
        mctx.close()
        ctx.close()
    except Exception as e:  # noqa: BLE001
        check("live.exception", "라이브 검증 예외 없음", False, str(e)[:300])

    check("live.console_errors0", "라이브 콘솔 에러 0건", len(tracker.console_errors) == 0, tracker.console_errors[:5] or "0")
    check("live.page_errors0", "라이브 페이지 에러 0건", len(tracker.page_errors) == 0, tracker.page_errors[:5] or "0")
    check("live.external0", "라이브 외부 요청 0건 (자체 정적 리소스만)", len(tracker.external_requests) == 0, tracker.external_requests[:5] or "0")
    check("live.failed0", "라이브 리소스 로드 실패 0건", len(tracker.failed_requests) == 0, tracker.failed_requests[:5] or "0")

    live_results = results[live_results_before:]
    passed = sum(1 for r in live_results if r["ok"])
    failed = [r for r in live_results if not r["ok"]]
    report = {
        "project": "projects/spend-auto-classifier",
        "title": "카드·통장 내역 1초 자동 분류기",
        "deploy_url": DEPLOY_URL,
        "started_at": started_at,
        "finished_at": datetime.now(KST).isoformat(timespec="seconds"),
        "summary": {"total": len(live_results), "passed": passed, "failed": len(failed)},
        "checks": live_results,
        "metrics": {k: v for k, v in metrics.items() if k.startswith("live_")},
    }
    with open(LIVE_REPORT_PATH, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print("\n" + "=" * 60)
    print(f"라이브 결과: {passed}/{len(live_results)} 통과 · 실패 {len(failed)}건 · 리포트: {LIVE_REPORT_PATH}")
    if failed:
        for r in failed:
            print(f"  FAIL {r['id']} :: {r['detail']}")
        sys.exit(1)


def main():
    live_mode = "--live" in sys.argv
    os.makedirs(PREVIEWS, exist_ok=True)

    if live_mode:
        with sync_playwright() as p:
            browser = p.chromium.launch(args=["--no-sandbox"])
            run_live(browser)
            browser.close()
        return

    port = free_port()
    base_url = f"http://127.0.0.1:{port}/"
    base_origin = f"http://127.0.0.1:{port}"
    srv = subprocess.Popen(
        [sys.executable, "-m", "http.server", str(port), "--bind", "127.0.0.1", "--directory", ROOT],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    started_at = datetime.now(KST).isoformat(timespec="seconds")
    tracker = ConsoleTracker(base_origin)

    try:
        if not wait_port(port):
            raise RuntimeError("local http server did not start")

        # ------------------------------------------------------------------
        # 0. 정적 파일·config
        # ------------------------------------------------------------------
        with urllib.request.urlopen(base_url, timeout=5) as r:
            html = r.read().decode("utf-8", "ignore")
        check("server.serves", "로컬 HTTP 서버가 index.html 서빙",
              "카드·통장 내역" in html and 'id="classifier"' in html and 'id="result"' in html, base_url)

        with urllib.request.urlopen(base_url + "config.js", timeout=5) as r:
            config_js = r.read().decode("utf-8", "ignore")
        ai_m = re.search(r"aiFinderBanner:\s*\{([\s\S]*?)\n\s*\}", config_js)
        ai_block = ai_m.group(1) if ai_m else ""
        check("config.aiFinder_active",
              "config.js aiFinderBanner 라이브 활성(enabled:true) + 링크·CTA·noopener",
              bool(ai_block) and "enabled: true" in ai_block
              and "url: 'https://koreansumilim.github.io/ai-income-finder/'" in ai_block
              and "ctaLabel: '1분 무료 진단 해보기'" in ai_block and "rel: 'noopener'" in ai_block
              and "sponsored" not in ai_block,
              "aiFinderBanner → ai-income-finder")
        cm_m = re.search(r"coupangMidBanner:\s*\{([\s\S]*?)\n\s*\}", config_js)
        cm_block = cm_m.group(1) if cm_m else ""
        check("config.coupang_mid_active",
              "config.js coupangActive:true + coupangMidBanner 지정 kicker·제목·설명·단축 링크·공식 대가성 문구",
              re.search(r"coupangActive:\s*true", config_js) is not None
              and bool(cm_block) and "enabled: true" in cm_block
              and ("kicker: '" + MID_COUPANG_KICKER + "'") in cm_block
              and ("title: '" + MID_COUPANG_TITLE + "'") in cm_block
              and ("description: '" + MID_COUPANG_DESC + "'") in cm_block
              and ("ctaLabel: '" + MID_COUPANG_CTA + "'") in cm_block
              and "badge:" not in cm_block
              and ("url: '" + MID_COUPANG_URL + "'") in cm_block
              and ("disclosure: '" + OFFICIAL_COUPANG_DISCLOSURE + "'") in cm_block
              and "2027 가계부" not in config_js,
              "coupangMidBanner → " + MID_COUPANG_URL)
        cp_m = re.search(r"coupangBanner:\s*\{([\s\S]*?)\n\s*\}", config_js)
        cp_block = cp_m.group(1) if cp_m else ""
        check("config.coupang_active",
              "config.js coupangActive:true + coupangBanner 실제 상품명·단축 링크·공식 대가성 문구",
              re.search(r"coupangActive:\s*true", config_js) is not None
              and bool(cp_block) and "enabled: true" in cp_block
              and ("title: '" + COUPANG_TITLE + "'") in cp_block
              and ("url: '" + COUPANG_URL + "'") in cp_block
              and ("disclosure: '" + OFFICIAL_COUPANG_DISCLOSURE + "'") in cp_block
              and "2027 가계부" not in config_js,
              "coupangActive:true + 실제 상품 링크")
        ad_m = re.search(r"adsense:\s*\{([\s\S]*?)\n\s*\}", config_js)
        ad_block = ad_m.group(1) if ad_m else ""
        check("config.adsense_ready",
              "config.js adsense 준비 슬롯(enabled:false · client·slot 키 존재)",
              bool(ad_block) and "enabled: false" in ad_block and "client:" in ad_block and "slot:" in ad_block,
              "adsense disabled by default")
        check("config.siteUrl",
              "config.js siteUrl이 배포 주소(koreansumilim.github.io/spend-auto-classifier/)",
              re.search(r"siteUrl:\s*'https://koreansumilim\.github\.io/spend-auto-classifier/'", config_js) is not None,
              "siteUrl OK")
        eg_m = re.search(r"ebookGuide:\s*\{([\s\S]*?)\n\s*\}", config_js)
        eg_block = eg_m.group(1) if eg_m else ""
        check("config.ebook_guide_active",
              "config.js ebookGuide 라이브 활성(enabled:true) + 2팀 전자책 제목·가격·링크·CTA·noopener(비스폰서)",
              bool(eg_block) and "enabled: true" in eg_block
              and ("title: '" + EBOOK_GUIDE_TITLE + "'") in eg_block
              and ("price: '" + EBOOK_GUIDE_PRICE + "'") in eg_block
              and ("url: '" + EBOOK_GUIDE_URL + "'") in eg_block
              and ("ctaLabel: '" + EBOOK_GUIDE_CTA + "'") in eg_block
              and "rel: 'noopener'" in eg_block and "sponsored" not in eg_block
              and "disclosure:" not in eg_block,
              "ebookGuide → " + EBOOK_GUIDE_URL)

        with urllib.request.urlopen(base_url + "robots.txt", timeout=5) as r:
            robots_txt = r.read().decode("utf-8", "ignore")
        check("static.robots", "robots.txt 존재 · 크롤링 허용 + Sitemap 주소",
              "User-agent" in robots_txt and "Allow: /" in robots_txt
              and "Sitemap: https://koreansumilim.github.io/spend-auto-classifier/sitemap.xml" in robots_txt,
              robots_txt.strip().replace("\n", " | ")[:120])
        with urllib.request.urlopen(base_url + "sitemap.xml", timeout=5) as r:
            sitemap_xml = r.read().decode("utf-8", "ignore")
        check("static.sitemap", "sitemap.xml 존재 · <loc> 배포 주소·lastmod 2026-12-20",
              "<loc>https://koreansumilim.github.io/spend-auto-classifier/</loc>" in sitemap_xml
              and "<lastmod>2026-12-20</lastmod>" in sitemap_xml and "<urlset" in sitemap_xml,
              "sitemap OK")
        check("static.nojekyll", ".nojekyll 파일 존재", os.path.exists(os.path.join(ROOT, ".nojekyll")), ".nojekyll")

        with sync_playwright() as p:
            browser = p.chromium.launch(args=["--no-sandbox"])

            # ================================================================
            # A. 데스크톱 1280 — 랜딩 · SEO · 초기 상태
            # ================================================================
            ctx_d = browser.new_context(viewport={"width": 1280, "height": 900}, device_scale_factor=1)
            ctx_d.add_init_script(NO_SMOOTH_SCROLL)
            page = ctx_d.new_page()
            tracker.attach(page, "desktop")
            page.goto(base_url, wait_until="load")
            page.wait_for_timeout(250)

            seo = page.evaluate(
                """() => {
                    const q = (s) => document.querySelector(s);
                    const metas = (sel) => { const el = q(sel); return el ? (el.getAttribute('content') || '') : ''; };
                    let faq = null, appLd = null, ldCount = 0;
                    document.querySelectorAll('script[type="application/ld+json"]').forEach(s => {
                        ldCount++;
                        try { const d = JSON.parse(s.textContent); if (d['@type'] === 'FAQPage') faq = d; if (d['@type'] === 'WebApplication') appLd = d; } catch (e) {}
                    });
                    const faqQuestions = faq ? faq.mainEntity.map(m => m.name) : [];
                    const faqValid = faq ? faq.mainEntity.every(m => m['@type'] === 'Question' && m.acceptedAnswer && m.acceptedAnswer['@type'] === 'Answer' && m.acceptedAnswer.text.length > 20) : false;
                    const details = Array.from(document.querySelectorAll('.faq-list details'));
                    return {
                        lang: document.documentElement.getAttribute('lang'),
                        title: document.title,
                        desc: metas('meta[name="description"]'),
                        keywords: metas('meta[name="keywords"]'),
                        canonical: (q('link[rel="canonical"]') || {}).href || '',
                        ogType: metas('meta[property="og:type"]'),
                        ogTitle: metas('meta[property="og:title"]'),
                        ogDesc: metas('meta[property="og:description"]'),
                        ogImage: metas('meta[property="og:image"]'),
                        ogLocale: metas('meta[property="og:locale"]'),
                        ogUrl: metas('meta[property="og:url"]'),
                        twCard: metas('meta[name="twitter:card"]'),
                        twTitle: metas('meta[name="twitter:title"]'),
                        viewport: metas('meta[name="viewport"]'),
                        h1: q('h1') ? q('h1').innerText.replace(/\\s+/g, ' ').trim() : '',
                        faqCount: faqQuestions.length, faqValid, faqQuestions,
                        appLd: !!appLd, appLdUrl: appLd ? appLd.url : '',
                        ldCount,
                        faqDetails: details.length,
                        faqSummaryTexts: details.map(d => d.querySelector('summary').textContent.trim()),
                        bodyText: document.body.innerText,
                        privacyText: q('#privacy-banner') ? q('#privacy-banner').innerText : '',
                        privacyVisible: q('#privacy-banner') ? q('#privacy-banner').getBoundingClientRect().height > 0 : false,
                        heroSub: q('.hero-sub') ? q('.hero-sub').innerText.replace(/\\s+/g, ' ').trim() : '',
                        dzSub: q('.dz-sub') ? q('.dz-sub').innerText.trim() : '',
                        dzTitle: q('.dz-title') ? q('.dz-title').innerText.trim() : '',
                        chips: Array.from(document.querySelectorAll('.format-chips .chip')).map(x => x.textContent.trim()),
                        footerText: q('.site-footer') ? q('.site-footer').innerText : '',
                        catCards: Array.from(document.querySelectorAll('#cat-grid .cat-card')).map(c => ({key: c.getAttribute('data-cat'), name: c.querySelector('h3').textContent.trim(), text: c.innerText})),
                        headerPill: q('.header-pill') ? q('.header-pill').textContent.trim() : '',
                        slots: (() => {
                            const ai = document.getElementById('ai-finder-slot');
                            const cp = document.getElementById('coupang-banner-slot');
                            const ad = document.getElementById('ad-container');
                            return {
                                aiHidden: ai.hidden, aiState: ai.getAttribute('data-slot-state'),
                                aiBadge: q('.promo-ai .promo-badge') ? q('.promo-ai .promo-badge').textContent : '',
                                aiTitle: q('.promo-ai .promo-title') ? q('.promo-ai .promo-title').textContent : '',
                                aiDesc: q('.promo-ai .promo-desc') ? q('.promo-ai .promo-desc').textContent : '',
                                aiNote: q('.promo-ai .promo-note') ? q('.promo-ai .promo-note').textContent : '',
                                aiCta: document.getElementById('ai-finder-cta') ? document.getElementById('ai-finder-cta').textContent.trim() : '',
                                aiHref: document.getElementById('ai-finder-cta') ? document.getElementById('ai-finder-cta').getAttribute('href') : '',
                                aiTarget: document.getElementById('ai-finder-cta') ? document.getElementById('ai-finder-cta').getAttribute('target') : '',
                                aiRel: document.getElementById('ai-finder-cta') ? document.getElementById('ai-finder-cta').getAttribute('rel') : '',
                                cpHidden: cp.hidden, cpState: cp.getAttribute('data-slot-state'), cpHtml: cp.innerHTML,
                                cpTitle: q('.promo-coupang .promo-title') ? q('.promo-coupang .promo-title').textContent.trim() : '',
                                cpDesc: q('.promo-coupang .promo-desc') ? q('.promo-coupang .promo-desc').textContent.trim() : '',
                                cpCta: document.getElementById('coupang-cta') ? document.getElementById('coupang-cta').textContent.trim() : '',
                                cpHref: document.getElementById('coupang-cta') ? document.getElementById('coupang-cta').getAttribute('href') : '',
                                cpTarget: document.getElementById('coupang-cta') ? document.getElementById('coupang-cta').getAttribute('target') : '',
                                cpRel: document.getElementById('coupang-cta') ? document.getElementById('coupang-cta').getAttribute('rel') : '',
                                cpDisclosure: document.getElementById('coupang-disclosure') ? document.getElementById('coupang-disclosure').textContent : '',
                                cmHidden: document.getElementById('coupang-mid-slot').hidden, cmState: document.getElementById('coupang-mid-slot').getAttribute('data-slot-state'),
                                cmTag: document.querySelector('#coupang-mid-card') ? document.querySelector('#coupang-mid-card').tagName : '',
                                cmKicker: q('.tip-pick-kicker') ? q('.tip-pick-kicker').textContent.trim() : '',
                                cmTitle: q('.tip-pick-title') ? q('.tip-pick-title').textContent.trim() : '',
                                cmDesc: q('.tip-pick-desc') ? q('.tip-pick-desc').textContent.trim() : '',
                                cmPartner: document.querySelector('#coupang-mid-card') ? document.querySelector('#coupang-mid-card').textContent.includes('쿠팡 파트너스') : false,
                                cmBadgeCount: document.querySelectorAll('#coupang-mid-card .promo-badge').length,
                                cmFootFont: q('.tip-pick-foot') ? getComputedStyle(q('.tip-pick-foot')).fontSize : '',
                                cmCta: document.getElementById('coupang-mid-cta') ? document.getElementById('coupang-mid-cta').textContent.trim() : '',
                                cmHref: document.getElementById('coupang-mid-card') ? document.getElementById('coupang-mid-card').getAttribute('href') : '',
                                cmTarget: document.getElementById('coupang-mid-card') ? document.getElementById('coupang-mid-card').getAttribute('target') : '',
                                cmRel: document.getElementById('coupang-mid-card') ? document.getElementById('coupang-mid-card').getAttribute('rel') : '',
                                cmDisclosure: document.getElementById('coupang-mid-disclosure') ? document.getElementById('coupang-mid-disclosure').textContent : '',
                                cmVisible: !!(q('#coupang-mid-slot .tip-pick') && q('#coupang-mid-slot .tip-pick').offsetParent !== null),
                                cmRect: (() => { const el = document.getElementById('coupang-mid-card'); if (!el) return null; const r = el.getBoundingClientRect(); return {top: Math.round(r.top + window.scrollY), bottom: Math.round(r.bottom + window.scrollY), w: Math.round(r.width), h: Math.round(r.height)}; })(),
                                uploadRect: (() => { const el = q('.upload-card'); if (!el) return null; const r = el.getBoundingClientRect(); return {top: Math.round(r.top + window.scrollY), bottom: Math.round(r.bottom + window.scrollY), w: Math.round(r.width), h: Math.round(r.height)}; })(),
                                cmInsideResult: (() => { const el = document.getElementById('coupang-mid-card'); const res = document.getElementById('result'); return !!(el && res && res.contains(el)); })(),
                                egHidden: document.getElementById('ebook-guide-slot').hidden,
                                egState: document.getElementById('ebook-guide-slot').getAttribute('data-slot-state'),
                                egTag: document.querySelector('#ebook-guide-card') ? document.querySelector('#ebook-guide-card').tagName : '',
                                egKicker: q('#ebook-guide-card .book-guide-kicker') ? q('#ebook-guide-card .book-guide-kicker').textContent : '',
                                egTitle: document.getElementById('ebook-guide-title') ? document.getElementById('ebook-guide-title').textContent : '',
                                egDesc: q('#ebook-guide-card .book-guide-desc') ? q('#ebook-guide-card .book-guide-desc').textContent : '',
                                egPoints: Array.from(document.querySelectorAll('#ebook-guide-card .book-guide-points li')).map(x => x.textContent),
                                egPrice: q('#ebook-guide-card .book-guide-price') ? q('#ebook-guide-card .book-guide-price').textContent : '',
                                egNote: q('#ebook-guide-card .book-guide-note') ? q('#ebook-guide-card .book-guide-note').textContent : '',
                                egCta: document.getElementById('ebook-guide-cta') ? document.getElementById('ebook-guide-cta').textContent.trim() : '',
                                egHref: document.getElementById('ebook-guide-cta') ? document.getElementById('ebook-guide-cta').getAttribute('href') : '',
                                egTarget: document.getElementById('ebook-guide-cta') ? document.getElementById('ebook-guide-cta').getAttribute('target') : '',
                                egRel: document.getElementById('ebook-guide-cta') ? document.getElementById('ebook-guide-cta').getAttribute('rel') : '',
                                egText: document.getElementById('ebook-guide-card') ? document.getElementById('ebook-guide-card').textContent : '',
                                egVisible: !!(q('#ebook-guide-card') && q('#ebook-guide-card').offsetParent !== null),
                                egRect: (() => { const el = document.getElementById('ebook-guide-card'); if (!el) return null; const r = el.getBoundingClientRect(); return {x: Math.round(r.x), top: Math.round(r.top + window.scrollY), bottom: Math.round(r.bottom + window.scrollY), w: Math.round(r.width), h: Math.round(r.height)}; })(),
                                egInsideResult: (() => { const el = document.getElementById('ebook-guide-card'); const res = document.getElementById('result'); return !!(el && res && res.contains(el)); })(),
                                egAfterResult: (() => { const el = document.getElementById('ebook-guide-slot'); const res = document.getElementById('result'); return !!(el && res && (res.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING)); })(),
                                egBeforeSlots: (() => { const el = document.getElementById('ebook-guide-slot'); const sl = document.getElementById('slots'); return !!(el && sl && (el.compareDocumentPosition(sl) & Node.DOCUMENT_POSITION_FOLLOWING)); })(),
                                adHidden: ad.hidden, adReady: ad.getAttribute('data-ad-ready'), adSlotName: ad.getAttribute('data-ad-slot'), adHtml: ad.innerHTML
                            };
                        })(),
                        initial: {
                            resultHidden: q('#result').hidden,
                            mappingHidden: q('#mapping-panel').hidden,
                            pasteHidden: q('#paste-panel').hidden,
                            taxChecked: q('#mode-tax').checked,
                            activeElementCount: document.querySelectorAll('.cat-select').length,
                            fileInputAccept: q('#file-input').getAttribute('accept'),
                            fileInputMultiple: q('#file-input').hasAttribute('multiple'),
                            dropzoneRole: q('#dropzone').getAttribute('role'),
                            dropzoneTab: q('#dropzone').getAttribute('tabindex'),
                            fileBarHidden: q('#file-bar').hidden,
                            addFileBtnText: q('#add-file-btn') ? q('#add-file-btn').innerText.replace(/\\s+/g, ' ').trim() : '',
                            tableHeaders: Array.from(document.querySelectorAll('#ledger-table thead th')).map(th => th.textContent.trim()),
                            ids: ['dropzone','file-input','paste-toggle','paste-panel','paste-area','paste-run','sample-btn','mapping-panel','map-date','map-merchant','map-amount','map-deposit','map-memo','mapping-apply','result','summary-grid','sum-total','sum-count','sum-topcat','sum-tax','donut','bar-list','tx-body','search-input','filter-category','export-btn','reset-btn','file-bar','loaded-files','file-count','add-file-btn','ai-finder-slot','coupang-banner-slot','coupang-mid-slot','ad-container','ebook-guide-slot'].filter(id => !document.getElementById(id))
                        }
                    };
                }"""
            )
            metrics["seo"] = seo
            check("seo.lang_title", "lang=ko · title에 카드·통장·자동 분류기 포함",
                  seo["lang"] == "ko" and all(k in seo["title"] for k in ["카드·통장 내역", "1초 자동 분류기"]), seo["title"])
            check("seo.description", "meta description 80~200자 · 핵심 키워드 포함",
                  80 <= len(seo["desc"]) <= 200
                  and all(k in seo["desc"] for k in ["카드·통장 내역", "자동 분류", "세무 경비", "가계부", "브라우저"]),
                  f"{len(seo['desc'])}자")
            check("seo.keywords", "meta keywords에 주요 검색어 포함",
                  all(k in seo["keywords"] for k in ["카드 내역 분류", "통장 내역 정리", "가계부 자동 분류", "사업자 경비 분류", "프리랜서 세무 정리", "CSV 자동 분류"]),
                  seo["keywords"][:60])
            check("seo.og", "OG(type·title·description·image·locale·url) + Twitter 카드 + canonical",
                  seo["ogType"] == "website" and seo["ogTitle"] and seo["ogDesc"]
                  and seo["ogImage"] == DEPLOY_URL + "previews/og.png" and seo["ogLocale"] == "ko_KR"
                  and seo["ogUrl"] == DEPLOY_URL and seo["canonical"] == DEPLOY_URL
                  and seo["twCard"] == "summary_large_image" and seo["twTitle"],
                  f"{seo['ogTitle'][:30]} / {seo['ogImage']}")
            check("seo.viewport", "viewport 메타 존재", "width=device-width" in seo["viewport"], seo["viewport"])
            check("seo.h1", "h1에 '카드·통장 내역'·'1초'·'자동 분류' 문구",
                  "카드·통장 내역" in seo["h1"] and "1초" in seo["h1"] and "자동 분류" in seo["h1"], seo["h1"])
            check("seo.jsonld", "JSON-LD FAQPage 9문항 + Question/Answer 유효 + WebApplication(url)",
                  seo["faqCount"] == 9 and seo["faqValid"] and seo["appLd"] and seo["appLdUrl"] == DEPLOY_URL,
                  f"FAQ {seo['faqCount']}문항 · LD {seo['ldCount']}개")
            check("seo.faq_match", "화면 FAQ(details) 9문항 질문 == JSON-LD 질문 (다중 파일 합산 FAQ 포함)",
                  seo["faqDetails"] == 9 and seo["faqSummaryTexts"] == seo["faqQuestions"]
                  and "여러 카드사·통장 파일을 한꺼번에 올려도 되나요?" in seo["faqQuestions"],
                  f"화면 {seo['faqDetails']} / LD {seo['faqCount']}")
            check("privacy.banner", "히어로에 '100% 브라우저 로컬 처리' 개인정보 보호 배너 노출",
                  seo["privacyVisible"] and "100% 브라우저 로컬 처리" in seo["privacyText"]
                  and "서버로 전송되지 않아요" in seo["privacyText"], seo["privacyText"].replace("\n", " ")[:80])
            check("privacy.chips", "지원 형식·은행/카드 칩 9종(여러 파일 합산 포함) + '서버 전송 없음' 칩",
                  len(seo["chips"]) == 9 and "서버 전송 없음" in seo["chips"] and "여러 파일 합산" in seo["chips"]
                  and all(k in seo["chips"] for k in ["신한카드", "국민카드", "삼성카드", "현대카드", "토스뱅크", "카카오뱅크", "CSV · TSV · XLSX"]),
                  ", ".join(seo["chips"]))
            check("copy.multi_file", "히어로·드롭존 문구에 '여러 카드사·통장 파일 한꺼번에 취합' 강조 + 개인정보 문구 유지",
                  "여러 카드사·통장" in seo["heroSub"] and "한꺼번에" in seo["heroSub"] and "취합" in seo["heroSub"]
                  and "여러 파일 동시에 가능" in seo["dzTitle"] and "여러 카드사·통장 파일" in seo["dzSub"]
                  and "100% 브라우저 로컬 처리" in seo["privacyText"] and "서버로 전송되지 않아요" in seo["privacyText"],
                  seo["heroSub"][:70])
            check("content.categories", "7개 카테고리 가이드 카드(식비·교통·통신·쇼핑·접대·공과금·기타)",
                  len(seo["catCards"]) == 7
                  and [c["key"] for c in seo["catCards"]] == ["food", "transport", "telecom", "supplies", "gathering", "bills", "etc"]
                  and [c["name"] for c in seo["catCards"]] == ["식비·카페", "교통·주유·차량", "통신·구독·IT", "소모품·사무·쇼핑", "접대·모임·경조사", "공과금·세금·임대", "기타·미분류"],
                  " / ".join(c["name"] for c in seo["catCards"]))
            check("content.disclaimer", "푸터에 키워드 기반 참고용·세무사/홈택스 확인 안내",
                  "참고용" in seo["footerText"] and "세무사" in seo["footerText"] and "홈택스" in seo["footerText"]
                  and "서버로 전송·저장되지 않" in seo["footerText"], "footer disclaimer OK")
            check("initial.state", "초기 상태: 결과 숨김 · 매핑 패널 숨김 · 붙여넣기 숨김 · 세무 모드 기본",
                  seo["initial"]["resultHidden"] is True and seo["initial"]["mappingHidden"] is True
                  and seo["initial"]["pasteHidden"] is True and seo["initial"]["taxChecked"] is True,
                  json.dumps(seo["initial"], ensure_ascii=False)[:100])
            check("initial.ids", "필수 DOM id 38개 모두 존재 · 파일 입력 accept/multiple · 드롭존 role/tabindex · 파일 칩 바 초기 숨김",
                  not seo["initial"]["ids"] and ".csv" in seo["initial"]["fileInputAccept"] and ".xlsx" in seo["initial"]["fileInputAccept"]
                  and seo["initial"]["fileInputMultiple"] is True
                  and seo["initial"]["dropzoneRole"] == "button" and seo["initial"]["dropzoneTab"] == "0"
                  and seo["initial"]["fileBarHidden"] is True
                  and "다른 카드사·통장 파일 추가" in seo["initial"]["addFileBtnText"]
                  and "출처" in seo["initial"]["tableHeaders"]
                  and seo["initial"]["tableHeaders"][:3] == ["날짜", "출처", "가맹점 · 적요"],
                  f"ids OK · headers {seo['initial']['tableHeaders']}")
            check("slots.ai_active", "AI 부수익 1분 진단기 배너 활성: 배지·제목·설명·무료 note·CTA·링크(_blank/noopener)",
                  seo["slots"]["aiHidden"] is False and seo["slots"]["aiState"] == "active"
                  and seo["slots"]["aiBadge"] == "N잡·사업자 다음 스텝"
                  and "AI 부수익 루트 1분 진단" in seo["slots"]["aiTitle"]
                  and len(seo["slots"]["aiDesc"]) > 20 and "무료" in seo["slots"]["aiNote"]
                  and seo["slots"]["aiCta"] == "1분 무료 진단 해보기"
                  and seo["slots"]["aiHref"] == AI_FINDER_URL and seo["slots"]["aiTarget"] == "_blank"
                  and "noopener" in seo["slots"]["aiRel"] and "sponsored" not in seo["slots"]["aiRel"],
                  f"{seo['slots']['aiTitle'][:32]} · {seo['slots']['aiHref']}")
            check("slots.coupang_active", "쿠팡 파트너스 슬롯 활성: 실제 상품명·단축 링크(_blank/sponsored)·공식 대가성 문구",
                  seo["slots"]["cpHidden"] is False and seo["slots"]["cpState"] == "active"
                  and seo["slots"]["cpTitle"] == COUPANG_TITLE
                  and len(seo["slots"]["cpDesc"]) > 20
                  and seo["slots"]["cpHref"] == COUPANG_URL
                  and seo["slots"]["cpTarget"] == "_blank"
                  and "noopener" in seo["slots"]["cpRel"] and "sponsored" in seo["slots"]["cpRel"]
                  and seo["slots"]["cpCta"] == "쿠팡에서 보기"
                  and seo["slots"]["cpDisclosure"] == OFFICIAL_COUPANG_DISCLOSURE,
                  f"{seo['slots']['cpTitle']} · {seo['slots']['cpHref']}")
            check("slots.coupang_mid_active", "중간 쿠팡 팁 카드 활성(업로드 카드 바로 아래 · 첫 로드부터 노출): 지정 문구·카드 전체 링크(_blank/sponsored)·조용한 11px 고지",
                  seo["slots"]["cmHidden"] is False and seo["slots"]["cmState"] == "active"
                  and seo["slots"]["cmVisible"] is True and seo["slots"]["cmTag"] == "A"
                  and seo["slots"]["cmKicker"] == MID_COUPANG_KICKER
                  and seo["slots"]["cmTitle"] == MID_COUPANG_TITLE
                  and seo["slots"]["cmDesc"] == MID_COUPANG_DESC
                  and seo["slots"]["cmPartner"] is True and seo["slots"]["cmBadgeCount"] == 0
                  and seo["slots"]["cmFootFont"] == "11px"
                  and seo["slots"]["cmHref"] == MID_COUPANG_URL
                  and seo["slots"]["cmTarget"] == "_blank"
                  and "noopener" in seo["slots"]["cmRel"] and "sponsored" in seo["slots"]["cmRel"]
                  and seo["slots"]["cmCta"] == MID_COUPANG_CTA + " →"
                  and seo["slots"]["cmDisclosure"] == OFFICIAL_COUPANG_DISCLOSURE
                  and seo["slots"]["uploadRect"] and seo["slots"]["cmRect"]
                  and seo["slots"]["cmRect"]["top"] >= seo["slots"]["uploadRect"]["bottom"] - 1
                  and seo["slots"]["cmRect"]["top"] - seo["slots"]["uploadRect"]["bottom"] <= 40
                  and seo["slots"]["cmRect"]["w"] == seo["slots"]["uploadRect"]["w"]
                  and seo["slots"]["cmInsideResult"] is False,
                  f"{seo['slots']['cmTitle']} · {seo['slots']['cmHref']} · upload bottom={seo['slots']['uploadRect']['bottom'] if seo['slots']['uploadRect'] else None} / mid top={seo['slots']['cmRect']['top'] if seo['slots']['cmRect'] else None}")
            check("slots.ebook_guide_active", "기본 상태에서 ebookGuide(2팀 전자책) 활성: 카드형<article> · 지정 kicker·제목·가격·구성칩·CTA · 새 창 noopener(비스폰서) · 쿠팡 파트너스 문구 없음",
                  seo["slots"]["egHidden"] is False and seo["slots"]["egState"] == "active" and seo["slots"]["egVisible"] is True
                  and seo["slots"]["egTag"] == "ARTICLE" and seo["slots"]["egKicker"] == "함께 보면 좋은 실전 가이드"
                  and seo["slots"]["egTitle"] == EBOOK_GUIDE_TITLE and len(seo["slots"]["egDesc"]) > 40
                  and seo["slots"]["egPoints"] == ["31일 무지출 스탬프 캘린더", "고정비·구독 점검표", "72시간 보류함·1월 결산"]
                  and seo["slots"]["egPrice"] == EBOOK_GUIDE_PRICE and "크티 PDF 워크북" in seo["slots"]["egNote"]
                  and seo["slots"]["egCta"] == EBOOK_GUIDE_CTA and seo["slots"]["egHref"] == EBOOK_GUIDE_URL
                  and seo["slots"]["egTarget"] == "_blank" and seo["slots"]["egRel"] == "noopener"
                  and "쿠팡 파트너스" not in seo["slots"]["egText"]
                  and seo["slots"]["egInsideResult"] is False,
                  f"{seo['slots']['egTitle']} · {seo['slots']['egHref']} · {seo['slots']['egRel']}")
            check("slots.ebook_guide_position", "전자책 가이드 카드는 결과 영역(#result) 아래·광고 슬롯(#slots) 위에 분리 배치",
                  bool(seo["slots"]["egRect"]) and seo["slots"]["egVisible"]
                  and seo["slots"]["egInsideResult"] is False
                  and seo["slots"]["egAfterResult"] is True and seo["slots"]["egBeforeSlots"] is True,
                  f"egRect={seo['slots']['egRect']} · afterResult={seo['slots']['egAfterResult']} · beforeSlots={seo['slots']['egBeforeSlots']}")
            check("slots.adsense_container", "AdSense 준비 컨테이너 존재 · 숨김 · data-ad-ready/slot 속성 · 외부 스크립트 없음",
                  seo["slots"]["adHidden"] is True and seo["slots"]["adReady"] == "true"
                  and seo["slots"]["adSlotName"] == "spend-auto-classifier-below-results" and seo["slots"]["adHtml"] == ""
                  and page.locator('script[src*="adsbygoogle"]').count() == 0,
                  "ad container ready (hidden)")

            # 랜딩 스크린샷
            page.screenshot(path=os.path.join(PREVIEWS, "landing.png"))
            waiver_header_for_shots(page)
            page.screenshot(path=os.path.join(PREVIEWS, "landing_full.png"), full_page=True)
            restore_header(page)

            # ================================================================
            # B. 순수 로직 API 검증 (SpendClassifier)
            # ================================================================
            api_exists = page.evaluate("() => !!window.SpendClassifier")
            check("api.exists", "window.SpendClassifier 공개 API 존재", api_exists, "ok")

            cls_got = page.evaluate(
                "(cases) => cases.map(([name]) => window.SpendClassifier.classifyMerchant(name))",
                [[c[0]] for c in CLASSIFY_CASES],
            )
            cls_bad = [(CLASSIFY_CASES[i][0], CLASSIFY_CASES[i][1], cls_got[i]["cat"], cls_got[i]["keyword"]) for i in range(len(CLASSIFY_CASES)) if cls_got[i]["cat"] != CLASSIFY_CASES[i][1]]
            check("logic.classify", f"키워드 자동 분류 {len(CLASSIFY_CASES)}케이스 전부 기대 카테고리 일치", not cls_bad,
                  cls_bad[:4] if cls_bad else f"{len(CLASSIFY_CASES)}/{len(CLASSIFY_CASES)}")
            kw_ok = all(cls_got[i]["keyword"] for i in range(len(CLASSIFY_CASES)) if CLASSIFY_CASES[i][1] != "etc")
            check("logic.classify_keyword", "분류된 거래는 매칭 키워드를 근거로 반환 (미분류는 빈 키워드)",
                  kw_ok and all(cls_got[i]["keyword"] == "" for i in range(len(CLASSIFY_CASES)) if CLASSIFY_CASES[i][1] == "etc"),
                  "evidence OK")

            amt_got = page.evaluate("(cases) => cases.map(([v]) => window.SpendClassifier.parseAmount(v))", [[c[0]] for c in AMOUNT_CASES])
            check("logic.parseAmount", f"금액 파싱 {len(AMOUNT_CASES)}케이스(콤마·원·괄호 음수·빈값)",
                  amt_got == [c[1] for c in AMOUNT_CASES], f"{amt_got}")

            date_got = page.evaluate("(cases) => cases.map(([v]) => window.SpendClassifier.parseDate(v))", [[c[0]] for c in DATE_CASES])
            check("logic.parseDate", f"날짜 파싱 {len(DATE_CASES)}형식 → YYYY-MM-DD 정규화",
                  date_got == [c[1] for c in DATE_CASES], f"{date_got}")

            delim = page.evaluate(r"""() => {
                const api = window.SpendClassifier;
                const q = String.fromCharCode(34);
                const csv = api.parseDelimited('a,b,c\n1,"2,345",' + q + 'x ' + q + q + 'y' + q + q + q + '\n');
                const tsv = api.parseDelimited('거래일시\t적요\t출금\n2026-12-01\t스타벅스\t5,600\n');
                const semi = api.parseDelimited('date;merchant;amount\n2026-12-01;Cafe;3000\n');
                const crlf = api.parseDelimited('a,b\r\n1,2\r\n\r\n3,4');
                return { csv, tsv, semi, crlf };
            }""")
            check("logic.parseDelimited", "CSV 따옴표·TSV 탭·세미콜론·CRLF·빈 행 제거 파싱",
                  delim["csv"] == [["a", "b", "c"], ["1", "2,345", 'x "y"']]
                  and delim["tsv"] == [["거래일시", "적요", "출금"], ["2026-12-01", "스타벅스", "5,600"]]
                  and delim["semi"] == [["date", "merchant", "amount"], ["2026-12-01", "Cafe", "3000"]]
                  and delim["crlf"] == [["a", "b"], ["1", "2"], ["3", "4"]],
                  "CSV/TSV/; 파싱 OK")

            map_got = page.evaluate(
                "(cases) => cases.map(([label, header]) => { const d = window.SpendClassifier.detectMapping([header]); return {auto: d.auto, headerIdx: d.headerIdx, map: d.map}; })",
                [[c[0], c[1]] for c in MAPPING_CASES],
            )
            map_bad = []
            for i, (label, header, exp) in enumerate(MAPPING_CASES):
                got = map_got[i]
                if not got["auto"]:
                    map_bad.append((label, "auto=false"))
                    continue
                for k, v in exp.items():
                    if got["map"].get(k) != v:
                        map_bad.append((label, k, got["map"].get(k), v))
                # 입금 컬럼이 금액으로 오인되지 않았는지
                if "deposit" in exp:
                    for k2 in ("date", "merchant", "amount", "memo"):
                        if got["map"].get(k2) == exp["deposit"]:
                            map_bad.append((label, "deposit-collision", k2))
            check("logic.detectMapping", f"헤더 자동 매핑 {len(MAPPING_CASES)}개 카드·은행 형식 전부 인식(입금/출금 충돌 없음)", not map_bad,
                  map_bad[:4] if map_bad else f"{len(MAPPING_CASES)}/{len(MAPPING_CASES)}")

            preamble = page.evaluate("""() => {
                const grid = [['거래내역 조회 결과'], ['계좌번호: 123-456'], [], ['거래일시','적요','출금','입금','잔액'],
                    ['2026-12-01 08:12','스타벅스 코리아','5,600','','1,000,000']];
                const d = window.SpendClassifier.detectMapping(grid);
                const txs = window.SpendClassifier.buildTransactions(grid, d.headerIdx, d.map);
                return { headerIdx: d.headerIdx, auto: d.auto, txs: txs.map(t => ({m: t.merchant, a: t.amount, c: t.category, k: t.kind})) };
            }""")
            check("logic.preamble", "앞에 안내 문장이 있는 통장 CSV에서도 헤더 행(3번째) 자동 탐지",
                  preamble["headerIdx"] == 3 and preamble["auto"] is True and len(preamble["txs"]) == 1
                  and preamble["txs"][0]["m"] == "스타벅스 코리아" and preamble["txs"][0]["a"] == 5600
                  and preamble["txs"][0]["c"] == "food" and preamble["txs"][0]["k"] == "expense",
                  json.dumps(preamble, ensure_ascii=False))

            agg_logic = page.evaluate("""() => {
                const api = window.SpendClassifier;
                const grid = api.parseDelimited(api.sampleCsv);
                const d = api.detectMapping(grid);
                const txs = api.buildTransactions(grid, d.headerIdx, d.map);
                const agg = api.aggregate(txs);
                return {
                    headerIdx: d.headerIdx, auto: d.auto, mapping: d.map, hits: d.hits,
                    total: agg.total, count: agg.count, incomeCount: agg.incomeCount, incomeTotal: agg.incomeTotal,
                    top: agg.topCat ? [agg.topCat.key, agg.topCat.amount, Math.round(agg.topCat.pct * 10) / 10] : null,
                    deductible: agg.deductibleTotal,
                    byCat: Object.fromEntries(agg.cats.map(c => [c.key, [c.amount, c.count]])),
                    csvHead: api.toCSV(txs).split('\\r\\n')[0],
                    csvLineCount: api.toCSV(txs).split('\\r\\n').length,
                    csvIncomeLine: api.toCSV(txs).split('\\r\\n').find(l => l.indexOf('급여') !== -1) || ''
                };
            }""")
            metrics["sample_agg"] = agg_logic
            check("logic.sample_mapping", "샘플 CSV 자동 매핑(거래일시/적요/출금/입금) + 헤더 탐지",
                  agg_logic["auto"] is True and agg_logic["mapping"] == {"date": 0, "merchant": 1, "amount": 2, "deposit": 3, "memo": None},
                  json.dumps(agg_logic["mapping"], ensure_ascii=False))
            check("logic.sample_totals", "샘플 집계: 총 지출 995,000원 · 지출 24건 · 입금 1건 3,200,000원",
                  agg_logic["total"] == 995000 and agg_logic["count"] == 24
                  and agg_logic["incomeCount"] == 1 and agg_logic["incomeTotal"] == 3200000,
                  f"{agg_logic['total']} / {agg_logic['count']} / {agg_logic['incomeTotal']}")
            check("logic.sample_bycat", "샘플 카테고리별 금액: 식비 40,900 · 교통 142,200 · 통신 102,400 · 쇼핑 91,500 · 접대 184,000 · 공과금 419,000 · 기타 15,000",
                  agg_logic["byCat"] == {"food": [40900, 4], "transport": [142200, 4], "telecom": [102400, 4], "supplies": [91500, 5],
                                         "gathering": [184000, 2], "bills": [419000, 4], "etc": [15000, 1]},
                  json.dumps(agg_logic["byCat"], ensure_ascii=False))
            check("logic.sample_top", "최다 지출 카테고리 = 공과금·세금·임대 419,000원 (42.1%)",
                  agg_logic["top"] == ["bills", 419000, 42.1], str(agg_logic["top"]))
            check("logic.sample_deductible", "세무 증빙 참고 합계 = 공제 가능 항목 합계 755,100원",
                  agg_logic["deductible"] == 755100, f"{agg_logic['deductible']}")
            check("logic.csv_serialize", "toCSV: 9열 헤더(출처 포함) · 26행(헤더+25) · 입금은 '수입(지출제외)'·힌트 '-'",
                  agg_logic["csvHead"] == CSV_HEADER
                  and agg_logic["csvLineCount"] == 26
                  and "급여,3200000,수입(지출제외),-" in agg_logic["csvIncomeLine"],
                  agg_logic["csvIncomeLine"])
            src_logic = page.evaluate("""() => {
                const api = window.SpendClassifier;
                const grid = api.parseDelimited('이용일자,가맹점명,이용금액\\n2026-12-01,스타벅스 코리아,5600\\n');
                const d = api.detectMapping(grid);
                const txs = api.buildTransactions(grid, d.headerIdx, d.map, '신한카드');
                const csv = api.toCSV(txs).split('\\r\\n');
                return { source: txs[0].sourceFile, header: csv[0], row: csv[1], label: api.deriveSourceLabel('국민카드.xlsx'), label2: api.deriveSourceLabel('거래내역') };
            }""")
            check("logic.sourcefile", "buildTransactions sourceFile · toCSV 출처 열 · deriveSourceLabel 확장자 제거",
                  src_logic["source"] == "신한카드" and src_logic["header"] == CSV_HEADER
                  and src_logic["row"] == "2026-12-01,신한카드,스타벅스 코리아,5600,식비·카페,주의,스타벅스,N,"
                  and src_logic["label"] == "국민카드" and src_logic["label2"] == "거래내역",
                  json.dumps(src_logic, ensure_ascii=False))
            check("logic.export_filename", "내보내기 파일명 = 분류완료_가계부_세무정리.csv",
                  page.evaluate("() => window.SpendClassifier.exportFilename") == EXPORT_FILENAME, EXPORT_FILENAME)

            # ================================================================
            # C. 샘플 E2E — 요약 · 차트 · 표
            # ================================================================
            page.click("#sample-btn")
            page.wait_for_selector("#result:not([hidden])")
            wait_sum(page, "995,000원")
            page.wait_for_timeout(200)
            hide_toast(page)

            res = page.evaluate(
                """() => {
                    const q = (s) => document.querySelector(s);
                    const txt = (s) => q(s) ? q(s).textContent.trim() : '';
                    const rows = Array.from(document.querySelectorAll('#tx-body tr')).map(tr => ({
                        id: tr.getAttribute('data-tx'),
                        cls: tr.className,
                        merchant: tr.querySelector('.tx-merchant') ? tr.querySelector('.tx-merchant').textContent : '',
                        amount: tr.querySelector('.tx-amount') ? tr.querySelector('.tx-amount').textContent : '',
                        cat: tr.querySelector('.cat-select') ? tr.querySelector('.cat-select').value : null,
                        evidence: tr.querySelector('.tx-evidence') ? tr.querySelector('.tx-evidence').innerText.replace(/\\n/g, ' ') : '',
                        tax: tr.querySelector('.col-tax') ? tr.querySelector('.col-tax').innerText.trim() : '',
                        tds: tr.querySelectorAll('td').length,
                        lastTdLabel: tr.querySelector('td:last-child') ? tr.querySelector('td:last-child').getAttribute('data-label') : ''
                    }));
                    return {
                        fileName: txt('#result-file-name'),
                        meta: txt('#result-meta'),
                        total: txt('#sum-total'), totalSub: txt('#sum-total-sub'),
                        count: txt('#sum-count'), countSub: txt('#sum-count-sub'),
                        top: txt('#sum-topcat'), topSub: txt('#sum-topcat-sub'),
                        taxLabel: txt('#sum-tax-label'), tax: txt('#sum-tax'), taxSub: txt('#sum-tax-sub'),
                        modeNote: txt('#mode-note'),
                        donutTotal: txt('#donut-total'),
                        donutSegments: Array.from(document.querySelectorAll('#donut circle[data-cat]')).map(c => c.getAttribute('data-cat')),
                        bars: Array.from(document.querySelectorAll('#bar-list .bar-item')).map(li => ({
                            key: li.getAttribute('data-cat'),
                            name: li.querySelector('.bar-name') ? li.querySelector('.bar-name').textContent.trim() : '',
                            amt: li.querySelector('.bar-amt') ? li.querySelector('.bar-amt').textContent.trim() : '',
                            pct: li.querySelector('.bar-pct') ? li.querySelector('.bar-pct').textContent.trim() : '',
                            width: li.querySelector('.bar-fill') ? li.querySelector('.bar-fill').style.width : ''
                        })),
                        rows,
                        sources: Array.from(document.querySelectorAll('#tx-body .tx-source')).map(td => td.innerText.trim()),
                        fileChips: Array.from(document.querySelectorAll('#loaded-files .file-chip')).map(li => ({
                            name: li.querySelector('.file-chip-name') ? li.querySelector('.file-chip-name').textContent : '',
                            count: li.querySelector('.file-chip-count') ? li.querySelector('.file-chip-count').textContent : '',
                            text: li.innerText.replace(/\\s+/g, ' ').trim()
                        })),
                        fileBarHidden: q('#file-bar').hidden,
                        tableCount: txt('#table-count'),
                        footNote: txt('#table-foot-note'),
                        taxColHeaderDisplay: getComputedStyle(document.querySelector('#ledger-table th.col-tax')).display,
                        resultClass: q('#result').className,
                        slotsInDom: !!document.getElementById('slots'),
                        slotsAfterResult: (() => { const r = q('#result').getBoundingClientRect(); const s = q('#slots').getBoundingClientRect(); return s.top >= r.bottom - 1; })()
                    };
                }"""
            )
            metrics["sample_ui"] = {k: res[k] for k in ("fileName", "meta", "total", "count", "top", "tax", "donutTotal", "donutSegments", "tableCount", "footNote")}
            check("sample.file_meta", "샘플 로드: 결과 표시 · 파일명 · 컬럼 자동 인식 요약",
                  "예시 내역" in res["fileName"] and "총 25건" in res["meta"] and "지출 24건" in res["meta"]
                  and "입금 1건" in res["meta"] and "컬럼 자동 인식 (날짜=거래일시 · 가맹점=적요 · 금액=출금 · 입금=입금)" in res["meta"],
                  res["meta"])
            check("sample.source_filebar", "샘플 25행 출처 열='예시 내역' · 파일 칩 1개('예시 내역 (25건)') · '+ 파일 추가' 버튼 노출",
                  len(res["sources"]) == 25 and all(s == "예시 내역" for s in res["sources"])
                  and res["fileBarHidden"] is False and len(res["fileChips"]) == 1
                  and res["fileChips"][0]["name"] == "예시 내역 (카카오뱅크·카드 혼합 25건)" and res["fileChips"][0]["count"] == "(25건)",
                  f"sources={res['sources'][:1]} · chips={res['fileChips']}")
            check("sample.summary", "요약 카드: 총 지출 995,000원 · 지출 24건 · 최다 공과금·세금·임대(419,000원·42.1%) · 세무 증빙 755,100원",
                  res["total"] == "995,000원" and res["count"] == "24건"
                  and res["top"] == "공과금·세금·임대" and res["topSub"] == "419,000원 · 42.1%"
                  and res["taxLabel"] == "세무 증빙 참고 합계" and res["tax"] == "755,100원",
                  f"{res['total']} / {res['count']} / {res['top']} {res['topSub']} / {res['tax']}")
            check("sample.summary_sub", "요약 보조 문구: 입금 1건 별도(3,200,000원) · 지출 24건 입금 제외",
                  res["totalSub"] == "지출 24건 · 입금 제외" and "입금 1건 별도 (3,200,000원)" in res["countSub"]
                  and "공제 가능 항목 합계" in res["taxSub"], f"{res['totalSub']} / {res['countSub']}")
            check("sample.donut", "도넛 차트: 총 995,000원 · 7개 카테고리 세그먼트(금액 내림차순)",
                  res["donutTotal"] == "995,000원" and len(res["donutSegments"]) == 7
                  and res["donutSegments"][0] == "bills" and res["donutSegments"][1] == "gathering"
                  and res["donutSegments"][-1] == "etc", str(res["donutSegments"]))
            bars = {b["key"]: b for b in res["bars"]}
            check("sample.bars", "가로 막대 차트 7종: 공과금 419,000원(42.1%) · 식비 40,900원(4.1%) · 기타 15,000원(1.5%)",
                  len(res["bars"]) == 7 and bars["bills"]["amt"] == "419,000원" and bars["bills"]["pct"] == "42.1%"
                  and bars["food"]["amt"] == "40,900원" and bars["food"]["pct"] == "4.1%"
                  and bars["etc"]["amt"] == "15,000원" and bars["etc"]["pct"] == "1.5%"
                  and bars["bills"]["width"] == "42.1%",
                  f"bills {bars['bills']['amt']} {bars['bills']['pct']} · food {bars['food']['amt']}")
            check("sample.table_rows", "분류 표 25행(지출 24 + 입금 1) · 셀렉트 24개 · 입금 행은 수입 배지",
                  len(res["rows"]) == 25 and sum(1 for r in res["rows"] if r["cat"]) == 24
                  and res["tableCount"] == "25건"
                  and any("row-income" in r["cls"] and "수입 · 지출 제외" in r["evidence"] and r["amount"] == "+3,200,000원" for r in res["rows"]),
                  f"{len(res['rows'])}행 / {res['tableCount']}")
            by_id = {r["id"]: r for r in res["rows"]}
            expected_cats = {"tx-0": "food", "tx-1": "food", "tx-2": "transport", "tx-4": "telecom", "tx-5": "telecom",
                             "tx-6": "supplies", "tx-10": "supplies", "tx-12": "bills", "tx-14": "bills",
                             "tx-15": "gathering", "tx-16": "gathering", "tx-20": "telecom", "tx-23": "etc", "tx-24": "transport"}
            bad_cats = [(k, v, by_id[k]["cat"]) for k, v in expected_cats.items() if by_id[k]["cat"] != v]
            check("sample.row_categories", "주요 거래 자동 분류 일치(스타벅스=식비 · 카카오T=교통 · 넷플릭스=통신 · 쿠팡=쇼핑 · 회식/화환=접대 · 관리비=공과금 · 철물점=기타 · KTX=교통)",
                  not bad_cats, bad_cats[:4] if bad_cats else f"{len(expected_cats)}건 일치")
            check("sample.evidence", "자동 분류 근거 표시: '매칭: 스타벅스' · '매칭: 카카오t' · 키워드 없음(철물점)",
                  "매칭: 스타벅스" in by_id["tx-0"]["evidence"] and "매칭: 카카오t" in by_id["tx-2"]["evidence"]
                  and "키워드 없음" in by_id["tx-23"]["evidence"], f"{by_id['tx-0']['evidence']} / {by_id['tx-23']['evidence']}")
            check("sample.tax_hints", "세무 힌트 열: 공과금=공제 가능 · 식비=주의 · 기타=확인 필요",
                  by_id["tx-12"]["tax"] == "공제 가능" and by_id["tx-0"]["tax"] == "주의" and by_id["tx-23"]["tax"] == "확인 필요"
                  and res["taxColHeaderDisplay"] != "none",
                  f"bills={by_id['tx-12']['tax']} food={by_id['tx-0']['tax']} etc={by_id['tx-23']['tax']}")
            check("sample.footnote", "표 아래 입금 제외 안내(입금 1건 · 3,200,000원)",
                  "입금 1건" in res["footNote"] and "3,200,000원" in res["footNote"] and "제외" in res["footNote"],
                  res["footNote"][:70])
            check("slots.position", "광고·제휴 슬롯이 결과(#result) 아래에 위치", res["slotsInDom"] and res["slotsAfterResult"], "below result")
            check("sample.mode_note", "기본 세무 경비 모드 안내 문구 노출",
                  "세무 경비 모드" in res["modeNote"] and "세무 증빙 참고 합계" in res["modeNote"], res["modeNote"][:50])

            # 스크린샷: 결과
            page.evaluate("() => document.querySelector('#result').scrollIntoView({block:'start'})")
            page.wait_for_timeout(150)
            page.screenshot(path=os.path.join(PREVIEWS, "result.png"))
            page.locator("#result").screenshot(path=os.path.join(PREVIEWS, "result_full.png"))
            page.locator(".breakdown-card").screenshot(path=os.path.join(PREVIEWS, "breakdown.png"))
            page.locator(".table-card").screenshot(path=os.path.join(PREVIEWS, "table.png"))

            # ================================================================
            # D. 카테고리 재지정 (드롭다운)
            # ================================================================
            def row_state(sel_id):
                return page.evaluate(
                    """(id) => {
                        const tr = document.querySelector('#tx-body tr[data-tx="' + id + '"]');
                        const q = (s) => document.querySelector(s);
                        return {
                            exists: !!tr,
                            cat: tr && tr.querySelector('.cat-select') ? tr.querySelector('.cat-select').value : null,
                            evidence: tr && tr.querySelector('.tx-evidence') ? tr.querySelector('.tx-evidence').innerText.replace(/\\n/g, ' ') : '',
                            overlay: tr ? !!tr.querySelector('.override-badge') : false,
                            total: q('#sum-total').textContent.trim(),
                            tax: q('#sum-tax').textContent.trim(),
                            top: q('#sum-topcat').textContent.trim(),
                            topSub: q('#sum-topcat-sub').textContent.trim(),
                            suppliesAmt: (document.querySelector('#bar-list .bar-item[data-cat="supplies"] .bar-amt') || {}).textContent || '',
                            etcAmt: (document.querySelector('#bar-list .bar-item[data-cat="etc"] .bar-amt') || {}).textContent || '',
                            etcPct: (document.querySelector('#bar-list .bar-item[data-cat="etc"] .bar-pct') || {}).textContent || '',
                            suppliesPct: (document.querySelector('#bar-list .bar-item[data-cat="supplies"] .bar-pct') || {}).textContent || '',
                            selectStyle: tr && tr.querySelector('.cat-select') ? tr.querySelector('.cat-select').style.borderColor : '',
                            toast: q('#toast') ? q('#toast').textContent : ''
                        };
                    }""",
                    sel_id,
                )

            page.select_option('tr[data-tx="tx-23"] .cat-select', "supplies")
            page.wait_for_timeout(150)
            rs1 = row_state("tx-23")
            check("reassign.category", "철물점(미분류) → 소모품·사무·쇼핑 재지정: 셀렉트 값 변경 + '직접 지정' 배지 + 토스트",
                  rs1["cat"] == "supplies" and rs1["overlay"] and "직접 지정" in rs1["evidence"]
                  and "소모품·사무·쇼핑" in rs1["toast"], f"{rs1['cat']} · {rs1['evidence']}")
            check("reassign.totals", "재지정 즉시 합계·차트 갱신: 총액 995,000원 유지 · 세무 증빙 770,100원 · 소모품 106,500원 · 기타 0원",
                  rs1["total"] == "995,000원" and rs1["tax"] == "770,100원"
                  and rs1["suppliesAmt"] == "106,500원" and rs1["etcAmt"] == "0원" and rs1["etcPct"] == "0%"
                  and rs1["suppliesPct"] == "10.7%",
                  f"tax {rs1['tax']} · supplies {rs1['suppliesAmt']} ({rs1['suppliesPct']}) · etc {rs1['etcAmt']}")
            check("reassign.select_style", "재지정한 셀렉트 테두리·배경이 카테고리 색으로 변경",
                  rs1["selectStyle"] != "" and "31, 168, 152" not in rs1["selectStyle"], rs1["selectStyle"])
            # 표시 스크린샷용
            hide_toast(page)
            page.select_option('tr[data-tx="tx-0"] .cat-select', "gathering")
            page.wait_for_timeout(120)
            rs2 = row_state("tx-0")
            check("reassign.second", "스타벅스(식비) → 접대·모임·경조사 재지정: 식비 35,300원 · 접대 189,600원 · 세무 증빙 770,100원 유지(둘 다 주의 항목)",
                  rs2["cat"] == "gathering" and rs2["tax"] == "770,100원" and rs2["overlay"]
                  and page.locator('#bar-list .bar-item[data-cat="food"] .bar-amt').inner_text() == "35,300원"
                  and page.locator('#bar-list .bar-item[data-cat="gathering"] .bar-amt').inner_text() == "189,600원",
                  f"{rs2['tax']} / food 35,300 / gathering 189,600")
            # 되돌리기: 스타벅스는 원래 food(자동)로 되돌리면 직접 지정 배지 사라짐
            page.select_option('tr[data-tx="tx-0"] .cat-select', "food")
            page.wait_for_timeout(100)
            rs3 = row_state("tx-0")
            check("reassign.revert", "원래 자동 분류로 되돌리면 '직접 지정' 배지 제거 · 식비 40,900원 복원",
                  rs3["cat"] == "food" and rs3["overlay"] is False and rs3["tax"] == "770,100원"
                  and page.locator('#bar-list .bar-item[data-cat="food"] .bar-amt').inner_text() == "40,900원",
                  f"{rs3['cat']} overlay={rs3['overlay']} tax={rs3['tax']}")
            page.select_option('tr[data-tx="tx-23"] .cat-select', "etc")
            page.wait_for_timeout(100)
            rs4 = row_state("tx-23")
            check("reassign.restore_etc", "철물점을 기타·미분류로 되돌려 원상 복구 (기타 15,000원 · 세무 증빙 755,100원)",
                  rs4["cat"] == "etc" and rs4["etcAmt"] == "15,000원" and rs4["overlay"] is False and rs4["tax"] == "755,100원",
                  f"{rs4['etcAmt']} · tax {rs4['tax']}")

            # ================================================================
            # E. 모드 전환 (세무 경비 ↔ 생활 가계부)
            # ================================================================
            page.locator('label[for="mode-household"]').click()
            page.wait_for_timeout(150)
            hh = page.evaluate(
                """() => {
                    const q = (s) => document.querySelector(s);
                    const taxTh = q('#ledger-table th.col-tax');
                    const taxTd = q('#tx-body td.col-tax');
                    return {
                        resultClass: q('#result').className,
                        note: q('#mode-note').textContent.trim(),
                        checked: q('#mode-household').checked,
                        taxLabel: q('#sum-tax-label').textContent.trim(),
                        tax: q('#sum-tax').textContent.trim(),
                        taxSub: q('#sum-tax-sub').textContent.trim(),
                        cardMode: q('#sum-tax-card').getAttribute('data-mode'),
                        thDisplay: taxTh ? getComputedStyle(taxTh).display : '',
                        tdDisplay: taxTd ? getComputedStyle(taxTd).display : '',
                        taxCellVisible: taxTd ? taxTd.getBoundingClientRect().width > 0 : false,
                        cellsPerRow: q('#tx-body tr').querySelectorAll('td').length,
                        visibleCells: Array.from(q('#tx-body tr').querySelectorAll('td')).filter(td => td.getBoundingClientRect().width > 0).length
                    };
                }"""
            )
            metrics["household"] = hh
            check("mode.household_ui", "생활 가계부 모드: #result.mode-household · 안내 문구 전환",
                  "mode-household" in hh["resultClass"] and hh["checked"] and "생활 가계부 모드" in hh["note"],
                  hh["note"][:50])
            check("mode.household_taxcol_hidden", "생활 가계부 모드: 표의 세무 힌트 열 숨김(헤더·셀 display none, 출처 열 포함 7셀 중 보이는 셀 6개)",
                  hh["thDisplay"] == "none" and hh["tdDisplay"] == "none" and hh["taxCellVisible"] is False
                  and hh["cellsPerRow"] == 7 and hh["visibleCells"] == 6,
                  f"th={hh['thDisplay']} td={hh['tdDisplay']} visible={hh['visibleCells']}")
            check("mode.household_card", "생활 가계부 모드 4번째 카드: '최대 지출 1건' 210,000원 (아파트 관리비 · 공과금·세금·임대)",
                  hh["taxLabel"] == "최대 지출 1건" and hh["tax"] == "210,000원"
                  and "아파트 관리비" in hh["taxSub"] and "공과금·세금·임대" in hh["taxSub"] and hh["cardMode"] == "household",
                  f"{hh['taxLabel']} {hh['tax']} — {hh['taxSub']}")
            page.locator(".breakdown-card").screenshot(path=os.path.join(PREVIEWS, "result_household.png"))
            page.evaluate("() => document.querySelector('#result').scrollIntoView({block:'start'})")
            page.wait_for_timeout(120)
            hide_toast(page)
            page.screenshot(path=os.path.join(PREVIEWS, "household.png"))

            page.locator('label[for="mode-tax"]').click()
            page.wait_for_timeout(150)
            txmode = page.evaluate(
                """() => {
                    const q = (s) => document.querySelector(s);
                    const taxTh = q('#ledger-table th.col-tax');
                    return {
                        resultClass: q('#result').className,
                        note: q('#mode-note').textContent.trim(),
                        taxLabel: q('#sum-tax-label').textContent.trim(),
                        tax: q('#sum-tax').textContent.trim(),
                        cardMode: q('#sum-tax-card').getAttribute('data-mode'),
                        thDisplay: taxTh ? getComputedStyle(taxTh).display : '',
                        taxVisible: q('#tx-body td.col-tax').getBoundingClientRect().width > 0
                    };
                }"""
            )
            check("mode.tax_back", "세무 경비 모드 복귀: 세무 힌트 열 표시 · 4번째 카드 '세무 증빙 참고 합계' 755,100원",
                  "mode-household" not in txmode["resultClass"] and txmode["taxLabel"] == "세무 증빙 참고 합계"
                  and txmode["tax"] == "755,100원" and txmode["thDisplay"] != "none" and txmode["taxVisible"]
                  and txmode["cardMode"] == "tax" and "세무 경비 모드" in txmode["note"],
                  f"{txmode['taxLabel']} {txmode['tax']}")

            # ================================================================
            # F. 검색 · 분류 필터 · CSV 다운로드
            # ================================================================
            page.fill("#search-input", "스타벅스")
            page.wait_for_timeout(120)
            s1 = page.evaluate("() => ({ rows: document.querySelectorAll('#tx-body tr').length, pill: document.querySelector('#table-count').textContent.trim(), merchant: document.querySelector('#tx-body .tx-merchant') ? document.querySelector('#tx-body .tx-merchant').textContent : '' })")
            check("search.merchant", "가맹점 검색 '스타벅스': 1행 · '표시 1 / 25건'",
                  s1["rows"] == 1 and s1["pill"] == "표시 1 / 25건" and s1["merchant"] == "스타벅스 코리아", json.dumps(s1, ensure_ascii=False))
            page.fill("#search-input", "공과금")
            page.wait_for_timeout(120)
            s2 = page.evaluate("() => ({ rows: document.querySelectorAll('#tx-body tr').length, pill: document.querySelector('#table-count').textContent.trim() })")
            check("search.category_name", "분류명 검색 '공과금': 공과금·세금·임대 4행",
                  s2["rows"] == 4, json.dumps(s2, ensure_ascii=False))
            page.fill("#search-input", "존재하지않는가맹점")
            page.wait_for_timeout(120)
            s3 = page.evaluate("() => ({ rows: document.querySelectorAll('#tx-body tr').length, tableHidden: document.querySelector('#ledger-table').hidden, emptyShown: !document.querySelector('#table-empty').hidden, emptyText: document.querySelector('#table-empty').innerText })")
            check("search.empty", "검색 결과 없음: 표 숨김 · 빈 상태 안내 표시",
                  s3["rows"] == 0 and s3["tableHidden"] is True and s3["emptyShown"] is True and "검색 결과가 없어요" in s3["emptyText"],
                  s3["emptyText"][:40])
            page.fill("#search-input", "")
            page.wait_for_timeout(100)
            page.select_option("#filter-category", "bills")
            page.wait_for_timeout(120)
            f1 = page.evaluate("() => ({ rows: document.querySelectorAll('#tx-body tr').length, pill: document.querySelector('#table-count').textContent.trim(), cats: Array.from(document.querySelectorAll('#tx-body .cat-select')).map(s => s.value) })")
            check("filter.bills", "분류 필터 '공과금·세금·임대': 4행(모두 bills) · '표시 4 / 25건'",
                  f1["rows"] == 4 and f1["pill"] == "표시 4 / 25건" and all(c == "bills" for c in f1["cats"]),
                  json.dumps(f1, ensure_ascii=False))
            page.select_option("#filter-category", "income")
            page.wait_for_timeout(120)
            f2 = page.evaluate("() => ({ rows: document.querySelectorAll('#tx-body tr').length, incomeBadges: document.querySelectorAll('#tx-body .income-badge').length, merchant: document.querySelector('#tx-body .tx-merchant').textContent })")
            check("filter.income", "분류 필터 '수입(지출 제외)': 급여 1행 · 수입 배지",
                  f2["rows"] == 1 and f2["merchant"] == "급여" and f2["incomeBadges"] >= 1, json.dumps(f2, ensure_ascii=False))
            page.select_option("#filter-category", "all")
            page.wait_for_timeout(120)
            f3 = page.evaluate("() => ({ rows: document.querySelectorAll('#tx-body tr').length, pill: document.querySelector('#table-count').textContent.trim() })")
            check("filter.all", "분류 필터 '전체': 25행 복원", f3["rows"] == 25 and f3["pill"] == "25건", json.dumps(f3, ensure_ascii=False))

            # CSV 다운로드
            with page.expect_download(timeout=8000) as dl:
                page.click("#export-btn")
            d = dl.value
            dl_path = d.path()
            raw = open(dl_path, "rb").read()
            csv_text = raw.decode("utf-8-sig")
            lines = csv_text.splitlines()
            check("export.filename", f"CSV 다운로드 파일명 = {EXPORT_FILENAME}", d.suggested_filename == EXPORT_FILENAME, d.suggested_filename)
            check("export.bom", "CSV 파일이 UTF-8 BOM(EF BB BF)으로 시작 (한국 엑셀 호환)", raw[:3] == b"\xef\xbb\xbf", raw[:3].hex())
            check("export.header", "CSV 헤더 9열: 날짜,출처,가맹점,금액(원),분류,세무 힌트,매칭 키워드,직접 수정,메모",
                  lines[0] == CSV_HEADER, lines[0])
            check("export.rows", "CSV 26행(헤더+25) · 출처='예시 내역' · 스타벅스 식비·주의·매칭 키워드 · 급여 수입(지출제외) · 철물점 기타·확인 필요",
                  len(lines) == 26 and "2026-12-01,예시 내역,스타벅스 코리아,5600,식비·카페,주의,스타벅스,N," in csv_text
                  and "급여,3200000,수입(지출제외),-," in csv_text
                  and "동네 철물점,15000,기타·미분류,확인 필요,,N," in csv_text
                  and "아파트 관리비,210000,공과금·세금·임대,공제 가능,관리비,N," in csv_text,
                  f"{len(lines)}행")
            page.wait_for_timeout(100)
            hide_toast(page)

            # ================================================================
            # G. 파일 업로드 · 붙여넣기 · 수동 매핑 · XLSX
            # ================================================================
            # G1) UTF-8 카드 CSV (이전 합산 초기화 후 단일 파일 검증)
            page.click("#reset-btn")
            page.wait_for_timeout(120)
            csv_card = (
                "이용일자,가맹점명,이용금액,결제방법\n"
                "2026-12-01,스타벅스 코리아,\"5,600\",신용\n"
                "2026-12-02,카카오T 택시,9200,체크\n"
                "2026-12-03,동네 철물점,15000,신용\n"
            ).encode("utf-8")
            page.set_input_files("#file-input", files=[{"name": "신한카드_12월.csv", "mimeType": "text/csv", "buffer": csv_card}])
            wait_sum(page, "29,800원")
            page.wait_for_timeout(150)
            hide_toast(page)
            up1 = page.evaluate("""() => ({
                fileName: document.querySelector('#result-file-name').textContent.trim(),
                meta: document.querySelector('#result-meta').textContent.trim(),
                total: document.querySelector('#sum-total').textContent.trim(),
                count: document.querySelector('#sum-count').textContent.trim(),
                rows: document.querySelectorAll('#tx-body tr').length,
                mappingHidden: document.querySelector('#mapping-panel').hidden,
                cats: Array.from(document.querySelectorAll('#tx-body .cat-select')).map(s => s.value),
                merchants: Array.from(document.querySelectorAll('#tx-body .tx-merchant')).map(s => s.textContent),
                sources: Array.from(document.querySelectorAll('#tx-body .tx-source')).map(td => td.innerText.trim()),
                chips: Array.from(document.querySelectorAll('#loaded-files .file-chip')).map(li => li.innerText.replace(/\\s+/g, ' ').trim()),
                addBtnVisible: document.querySelector('#add-file-btn').offsetParent !== null
            })""")
            metrics["upload_csv"] = up1
            check("upload.csv_utf8", "UTF-8 카드 CSV(이용일자/가맹점명/이용금액/결제방법) 업로드 → 3행 · 29,800원 · 자동 매핑 · 출처='신한카드_12월'",
                  up1["fileName"] == "신한카드_12월.csv" and up1["total"] == "29,800원" and up1["count"] == "3건"
                  and up1["rows"] == 3 and up1["mappingHidden"] is True
                  and up1["cats"] == ["food", "transport", "etc"]
                  and up1["sources"] == ["신한카드_12월", "신한카드_12월", "신한카드_12월"]
                  and len(up1["chips"]) == 1 and "신한카드_12월.csv (3건)" in up1["chips"][0]
                  and up1["addBtnVisible"] is True
                  and "컬럼 자동 인식 (날짜=이용일자 · 가맹점=가맹점명 · 금액=이용금액)" in up1["meta"],
                  f"{up1['total']} · {up1['meta'][:60]} · chips {up1['chips']}")

            # G2) EUC-KR 은행 CSV (초기화 후)
            page.click("#reset-btn")
            page.wait_for_timeout(120)
            csv_bank_text = (
                "거래일,적요,출금,입금,잔액\n"
                "2026.12.05,한국전력공사,\"42,600\",,\"1,000,000\"\n"
                "2026.12.06,급여,,2500000,\"3,500,000\"\n"
            )
            csv_bank = csv_bank_text.encode("euc-kr")
            page.set_input_files("#file-input", files=[{"name": "카카오뱅크_거래내역.csv", "mimeType": "text/csv", "buffer": csv_bank}])
            wait_sum(page, "42,600원")
            page.wait_for_timeout(150)
            hide_toast(page)
            up2 = page.evaluate("""() => ({
                fileName: document.querySelector('#result-file-name').textContent.trim(),
                total: document.querySelector('#sum-total').textContent.trim(),
                count: document.querySelector('#sum-count').textContent.trim(),
                countSub: document.querySelector('#sum-count-sub').textContent.trim(),
                merchants: Array.from(document.querySelectorAll('#tx-body .tx-merchant')).map(s => s.textContent),
                cats: Array.from(document.querySelectorAll('#tx-body .tx-cat')).map(td => td.querySelector('.cat-select') ? td.querySelector('.cat-select').value : 'income'),
                dates: Array.from(document.querySelectorAll('#tx-body .tx-date')).map(td => td.textContent.trim()),
                foot: document.querySelector('#table-foot-note').textContent.trim()
            })""")
            metrics["upload_euckr"] = up2
            check("upload.csv_euckr", "EUC-KR(CP949) 은행 CSV 자동 디코딩: 한국전력공사 42,600원 · 급여 2,500,000원 수입 제외",
                  up2["fileName"] == "카카오뱅크_거래내역.csv" and up2["total"] == "42,600원" and up2["count"] == "1건"
                  and up2["merchants"] == ["한국전력공사", "급여"] and up2["cats"] == ["bills", "income"]
                  and up2["dates"] == ["2026-12-05", "2026-12-06"]
                  and "입금 1건" in up2["countSub"] and "2,500,000원" in up2["countSub"],
                  f"{up2['total']} · {up2['merchants']} · {up2['dates']}")

            # G3) 엑셀 붙여넣기 (TSV · 초기화 후)
            page.click("#reset-btn")
            page.wait_for_timeout(120)
            page.click("#paste-toggle")
            page.wait_for_timeout(100)
            paste_open = page.evaluate("() => ({ hidden: document.querySelector('#paste-panel').hidden, expanded: document.querySelector('#paste-toggle').getAttribute('aria-expanded') })")
            check("paste.panel_open", "붙여넣기 패널 열림 · aria-expanded=true", paste_open["hidden"] is False and paste_open["expanded"] == "true", str(paste_open))
            paste_text = "날짜\t사용처\t승인금액\t비고\n2026/12/10\t배달의민족\t23,500\t저녁\n2026/12/11\t넷플릭스\t13,500\t구독\n2026/12/12\t올리브영\t21,400\t생필품\n"
            page.fill("#paste-area", paste_text)
            page.click("#paste-run")
            wait_sum(page, "58,400원")
            page.wait_for_timeout(150)
            hide_toast(page)
            up3 = page.evaluate("""() => ({
                fileName: document.querySelector('#result-file-name').textContent.trim(),
                total: document.querySelector('#sum-total').textContent.trim(),
                count: document.querySelector('#sum-count').textContent.trim(),
                cats: Array.from(document.querySelectorAll('#tx-body .cat-select')).map(s => s.value),
                memos: Array.from(document.querySelectorAll('#tx-body .tx-memo')).map(s => s.textContent),
                sources: Array.from(document.querySelectorAll('#tx-body .tx-source')).map(td => td.innerText.trim()),
                pasteHidden: document.querySelector('#paste-panel').hidden
            })""")
            check("paste.tsv", "엑셀 복사 표(TSV, 날짜/사용처/승인금액) 붙여넣기 → 3행 · 58,400원 · 식비/통신/쇼핑 분류 · 출처='엑셀 붙여넣기'",
                  up3["fileName"] == "엑셀에서 붙여넣은 내역" and up3["total"] == "58,400원" and up3["count"] == "3건"
                  and up3["cats"] == ["food", "telecom", "supplies"] and up3["pasteHidden"] is True
                  and up3["memos"] == ["저녁", "구독", "생필품"]
                  and up3["sources"] == ["엑셀 붙여넣기", "엑셀 붙여넣기", "엑셀 붙여넣기"],
                  f"{up3['total']} · {up3['cats']} · {up3['memos']}")

            # G4) 수동 컬럼 매핑 폴백 (낯선 헤더 · 초기화 후)
            page.click("#reset-btn")
            page.wait_for_timeout(120)
            csv_unknown = (
                "colA,colB,colC,colD\n"
                "2026-12-12,GS25 편의점,4300,메모1\n"
                "2026-12-13,교보문고,16800,메모2\n"
            ).encode("utf-8")
            page.set_input_files("#file-input", files=[{"name": "낯선헤더.csv", "mimeType": "text/csv", "buffer": csv_unknown}])
            page.wait_for_selector("#mapping-panel:not([hidden])")
            page.wait_for_timeout(150)
            hide_toast(page)
            mp0 = page.evaluate("""() => ({
                panelHidden: document.querySelector('#mapping-panel').hidden,
                status: document.querySelector('#mapping-status').textContent.trim(),
                file: document.querySelector('#mapping-file').textContent.trim(),
                resultHidden: document.querySelector('#result').hidden,
                options: Array.from(document.querySelector('#map-date').options).map(o => o.value + ':' + o.textContent),
                dateVal: document.querySelector('#map-date').value,
                bodyHidden: document.querySelector('#mapping-body').hidden
            })""")
            check("mapping.fallback_open", "낯선 헤더(colA~colD) 업로드 → 자동 인식 실패 안내 + 매핑 패널 자동 열림(결과는 대기)",
                  mp0["panelHidden"] is False and mp0["resultHidden"] is True
                  and "자동으로 찾지 못했어요" in mp0["status"] and "낯선헤더.csv" in mp0["file"]
                  and mp0["bodyHidden"] is False and len(mp0["options"]) == 5 and mp0["dateVal"] == "-1",
                  f"{mp0['options']}")
            page.select_option("#map-date", "0")
            page.select_option("#map-merchant", "1")
            page.select_option("#map-amount", "2")
            page.select_option("#map-memo", "3")
            page.click("#mapping-apply")
            wait_sum(page, "21,100원")
            page.wait_for_timeout(150)
            hide_toast(page)
            mp1 = page.evaluate("""() => ({
                total: document.querySelector('#sum-total').textContent.trim(),
                count: document.querySelector('#sum-count').textContent.trim(),
                cats: Array.from(document.querySelectorAll('#tx-body .cat-select')).map(s => s.value),
                merchants: Array.from(document.querySelectorAll('#tx-body .tx-merchant')).map(s => s.textContent),
                memos: Array.from(document.querySelectorAll('#tx-body .tx-memo')).map(s => s.textContent),
                panelHidden: document.querySelector('#mapping-panel').hidden,
                meta: document.querySelector('#result-meta').textContent.trim(),
                dates: Array.from(document.querySelectorAll('#tx-body .tx-date')).map(td => td.textContent.trim())
            })""")
            check("mapping.fallback_apply", "수동 매핑 적용(날짜=colA·가맹점=colB·금액=colC·메모=colD) → 2행 · 21,100원 · 식비/쇼핑 · '컬럼 직접 지정'",
                  mp1["total"] == "21,100원" and mp1["count"] == "2건" and mp1["cats"] == ["food", "supplies"]
                  and mp1["merchants"] == ["GS25 편의점", "교보문고"] and mp1["memos"] == ["메모1", "메모2"]
                  and mp1["panelHidden"] is True and "컬럼 직접 지정" in mp1["meta"]
                  and mp1["dates"] == ["2026-12-12", "2026-12-13"],
                  f"{mp1['total']} · {mp1['cats']} · {mp1['meta'][:60]}")
            # 결과 화면에서 '컬럼 매핑' 버튼으로 다시 열기
            page.click("#open-mapping-btn")
            page.wait_for_timeout(100)
            reopened = page.evaluate("() => ({ hidden: document.querySelector('#mapping-panel').hidden, dateVal: document.querySelector('#map-date').value, merchantVal: document.querySelector('#map-merchant').value })")
            check("mapping.reopen", "결과 화면 '컬럼 매핑' 버튼 → 현재 매핑 값(colA/colB)으로 패널 재열림",
                  reopened["hidden"] is False and reopened["dateVal"] == "0" and reopened["merchantVal"] == "1", str(reopened))
            page.click("#mapping-toggle")
            page.wait_for_timeout(80)
            collapsed = page.evaluate("() => ({ bodyHidden: document.querySelector('#mapping-body').hidden, label: document.querySelector('#mapping-toggle').textContent.trim(), expanded: document.querySelector('#mapping-toggle').getAttribute('aria-expanded') })")
            check("mapping.collapse", "매핑 패널 '접기' 토글 → 본문 숨김 · 라벨 '펼치기'", collapsed["bodyHidden"] is True and collapsed["label"] == "펼치기" and collapsed["expanded"] == "false", str(collapsed))
            page.click("#mapping-toggle")

            # G5) XLSX 업로드 (브라우저 내장 DecompressionStream 해제 · 초기화 후)
            page.click("#reset-btn")
            page.wait_for_timeout(120)
            xlsx_bytes = make_xlsx([
                ["거래일시", "가맹점", "승인금액"],
                ["2026-12-14 08:30", "스타벅스 코리아", 5600],
                ["2026-12-15 12:10", "다이소", 8000],
                ["2026-12-16 09:00", "KTX 예매 (코레일)", 59800],
            ])
            page.set_input_files("#file-input", files=[{"name": "12월_내역.xlsx", "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "buffer": xlsx_bytes}])
            wait_sum(page, "73,400원")
            page.wait_for_timeout(200)
            hide_toast(page)
            up5 = page.evaluate("""() => ({
                fileName: document.querySelector('#result-file-name').textContent.trim(),
                total: document.querySelector('#sum-total').textContent.trim(),
                count: document.querySelector('#sum-count').textContent.trim(),
                rows: document.querySelectorAll('#tx-body tr').length,
                merchants: Array.from(document.querySelectorAll('#tx-body .tx-merchant')).map(s => s.textContent),
                cats: Array.from(document.querySelectorAll('#tx-body .cat-select')).map(s => s.value),
                amounts: Array.from(document.querySelectorAll('#tx-body .tx-amount')).map(s => s.textContent.trim()),
                dates: Array.from(document.querySelectorAll('#tx-body .tx-date')).map(td => td.textContent.trim()),
                meta: document.querySelector('#result-meta').textContent.trim(),
                mappingHidden: document.querySelector('#mapping-panel').hidden
            })""")
            check("upload.xlsx", "엑셀(.xlsx) 업로드 → 브라우저에서 ZIP 해제·시트 파싱 → 3행 · 73,400원 · 식비/쇼핑/교통",
                  up5["fileName"] == "12월_내역.xlsx" and up5["total"] == "73,400원" and up5["count"] == "3건"
                  and up5["rows"] == 3 and up5["merchants"] == ["스타벅스 코리아", "다이소", "KTX 예매 (코레일)"]
                  and up5["cats"] == ["food", "supplies", "transport"]
                  and up5["amounts"] == ["5,600원", "8,000원", "59,800원"]
                  and up5["dates"] == ["2026-12-14", "2026-12-15", "2026-12-16"]
                  and up5["mappingHidden"] is True,
                  f"{up5['total']} · {up5['merchants']} · {up5['dates']}")

            # G6) '처음부터 다시' 초기화
            page.click("#reset-btn")
            page.wait_for_timeout(150)
            reset = page.evaluate("""() => ({
                resultHidden: document.querySelector('#result').hidden,
                mappingHidden: document.querySelector('#mapping-panel').hidden,
                pasteHidden: document.querySelector('#paste-panel').hidden,
                txCount: window.SpendClassifier.getState().txs.length,
                filesCount: window.SpendClassifier.getState().files.length,
                pendingCount: window.SpendClassifier.getState().pendingFiles.length,
                chips: document.querySelectorAll('#loaded-files .file-chip').length,
                fileBarHidden: document.querySelector('#file-bar').hidden,
                gridNull: window.SpendClassifier.getState().grid === null,
                fileValue: document.querySelector('#file-input').value,
                toast: document.querySelector('#toast').textContent
            })""")
            check("reset.clear", "처음부터 다시: 결과·매핑 숨김 · 합산 파일/칩/상태 비움 · 파일 입력 초기화 · 안내 토스트",
                  reset["resultHidden"] is True and reset["mappingHidden"] is True and reset["pasteHidden"] is True
                  and reset["txCount"] == 0 and reset["filesCount"] == 0 and reset["pendingCount"] == 0
                  and reset["chips"] == 0 and reset["fileBarHidden"] is True
                  and reset["gridNull"] is True and reset["fileValue"] == ""
                  and "모두 지웠어요" in reset["toast"],
                  json.dumps(reset, ensure_ascii=False)[:160])

            # ================================================================
            # M. 다중 파일 합산 (여러 카드사·통장 파일 한꺼번에 · 추가 · 제거)
            # ================================================================
            # M1) 파일 2개 동시 선택: 신한카드.csv + 국민카드.xlsx
            csv_shinhan = (
                "이용일자,가맹점명,이용금액,결제방법\n"
                "2026-12-01,스타벅스 코리아,\"5,600\",신용\n"
                "2026-12-02,카카오T 택시,9200,체크\n"
                "2026-12-03,동네 철물점,15000,신용\n"
            ).encode("utf-8")
            xlsx_kb = make_xlsx([
                ["거래일시", "가맹점", "승인금액"],
                ["2026-12-05 10:00", "배달의민족", 23500],
                ["2026-12-06 12:00", "한국전력공사", 42600],
            ])
            page.set_input_files("#file-input", files=[
                {"name": "신한카드.csv", "mimeType": "text/csv", "buffer": csv_shinhan},
                {"name": "국민카드.xlsx", "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "buffer": xlsx_kb},
            ])
            wait_sum(page, "95,900원")
            page.wait_for_timeout(250)
            hide_toast(page)

            def multi_state():
                return page.evaluate("""() => {
                    const q = (s) => document.querySelector(s);
                    const txt = (s) => q(s) ? q(s).textContent.trim() : '';
                    return {
                        fileName: txt('#result-file-name'),
                        meta: txt('#result-meta'),
                        total: txt('#sum-total'), count: txt('#sum-count'), countSub: txt('#sum-count-sub'),
                        top: txt('#sum-topcat'), topSub: txt('#sum-topcat-sub'),
                        taxLabel: txt('#sum-tax-label'), tax: txt('#sum-tax'),
                        donutTotal: txt('#donut-total'),
                        donutSegments: Array.from(document.querySelectorAll('#donut circle[data-cat]')).map(c => c.getAttribute('data-cat')),
                        bars: Object.fromEntries(Array.from(document.querySelectorAll('#bar-list .bar-item')).map(li => [li.getAttribute('data-cat'), {
                            amt: li.querySelector('.bar-amt') ? li.querySelector('.bar-amt').textContent.trim() : '',
                            pct: li.querySelector('.bar-pct') ? li.querySelector('.bar-pct').textContent.trim() : '',
                            width: li.querySelector('.bar-fill') ? li.querySelector('.bar-fill').style.width : ''
                        }])),
                        rows: document.querySelectorAll('#tx-body tr').length,
                        tableCount: txt('#table-count'),
                        sources: Array.from(document.querySelectorAll('#tx-body .tx-source')).map(td => td.innerText.trim()),
                        merchants: Array.from(document.querySelectorAll('#tx-body .tx-merchant')).map(el => el.textContent),
                        chips: Array.from(document.querySelectorAll('#loaded-files .file-chip')).map(li => ({
                            id: li.getAttribute('data-file-id'),
                            name: li.querySelector('.file-chip-name') ? li.querySelector('.file-chip-name').textContent : '',
                            count: li.querySelector('.file-chip-count') ? li.querySelector('.file-chip-count').textContent : '',
                            text: li.innerText.replace(/\\s+/g, ' ').trim()
                        })),
                        fileCount: txt('#file-count'),
                        fileBarHidden: q('#file-bar').hidden,
                        addBtnText: q('#add-file-btn') ? q('#add-file-btn').innerText.replace(/\\s+/g, ' ').trim() : '',
                        toast: txt('#toast')
                    };
                }""")

            m1 = multi_state()
            metrics["multi_merge_2"] = m1
            check("multi.select_two",
                  "파일 2개 동시 선택(신한카드.csv + 국민카드.xlsx): 합산 95,900원 · 지출 5건 · 파일 2개 합산",
                  m1["total"] == "95,900원" and m1["count"] == "5건" and m1["rows"] == 5
                  and "총 5건" in m1["meta"] and "파일 2개 합산" in m1["meta"]
                  and "신한카드.csv" in m1["fileName"] and "총 2개 합산" in m1["fileName"],
                  f"{m1['fileName']} | {m1['meta']}")
            check("multi.summary_cards",
                  "합산 요약 카드: 총 지출 95,900원 · 최다 공과금(42,600원·44.4%) · 세무 증빙 51,800원",
                  m1["top"] == "공과금·세금·임대" and m1["topSub"] == "42,600원 · 44.4%" and m1["tax"] == "51,800원",
                  f"{m1['top']} {m1['topSub']} / tax {m1['tax']}")
            check("multi.charts",
                  "합산 차트: 도넛 95,900원([bills,food,etc,transport]) · 막대 bills 44.4% · food 30.3% · etc 15.6% · transport 9.6%",
                  m1["donutTotal"] == "95,900원" and m1["donutSegments"] == ["bills", "food", "etc", "transport"]
                  and m1["bars"]["bills"]["amt"] == "42,600원" and m1["bars"]["bills"]["pct"] == "44.4%" and m1["bars"]["bills"]["width"] == "44.4%"
                  and m1["bars"]["food"]["amt"] == "29,100원" and m1["bars"]["food"]["pct"] == "30.3%"
                  and m1["bars"]["etc"]["amt"] == "15,000원" and m1["bars"]["etc"]["pct"] == "15.6%" and m1["bars"]["etc"]["width"] == "15.6%"
                  and m1["bars"]["transport"]["amt"] == "9,200원" and m1["bars"]["transport"]["pct"] == "9.6%",
                  f"segs={m1['donutSegments']} · bills {m1['bars']['bills']['pct']} food {m1['bars']['food']['pct']}")
            check("multi.chip_bar",
                  "파일 칩 바: 2개(신한카드.csv (3건) ×, 국민카드.xlsx (2건) ×) · '+ 다른 카드사·통장 파일 추가' 버튼 노출",
                  m1["fileBarHidden"] is False and m1["fileCount"] == "2" and len(m1["chips"]) == 2
                  and [c["name"] for c in m1["chips"]] == ["신한카드.csv", "국민카드.xlsx"]
                  and [c["count"] for c in m1["chips"]] == ["(3건)", "(2건)"]
                  and "신한카드.csv (3건)" in m1["chips"][0]["text"] and "국민카드.xlsx (2건)" in m1["chips"][1]["text"]
                  and "다른 카드사·통장 파일 추가" in m1["addBtnText"],
                  f"{[c['text'] for c in m1['chips']]} · {m1['addBtnText']}")
            check("multi.source_column",
                  "표 출처 열: 앞 3행 신한카드 · 뒤 2행 국민카드",
                  m1["sources"] == ["신한카드", "신한카드", "신한카드", "국민카드", "국민카드"]
                  and m1["merchants"] == ["스타벅스 코리아", "카카오T 택시", "동네 철물점", "배달의민족", "한국전력공사"],
                  str(m1["sources"]))
            # 출처 검색 · 분류 필터도 합산 데이터 전체에 적용
            page.fill("#search-input", "국민카드")
            page.wait_for_timeout(120)
            ms_s = page.evaluate("() => ({ rows: document.querySelectorAll('#tx-body tr').length, pill: document.querySelector('#table-count').textContent.trim() })")
            check("multi.search_source", "출처 검색 '국민카드': 합산 5건 중 2행 · '표시 2 / 5건'",
                  ms_s["rows"] == 2 and ms_s["pill"] == "표시 2 / 5건", json.dumps(ms_s, ensure_ascii=False))
            page.fill("#search-input", "")
            page.wait_for_timeout(100)
            page.select_option("#filter-category", "bills")
            page.wait_for_timeout(120)
            ms_f = page.evaluate("() => ({ rows: document.querySelectorAll('#tx-body tr').length, pill: document.querySelector('#table-count').textContent.trim(), merchant: document.querySelector('#tx-body .tx-merchant').textContent })")
            check("multi.filter_category", "분류 필터 '공과금·세금·임대': 합산 중 한국전력공사 1행 · '표시 1 / 5건'",
                  ms_f["rows"] == 1 and ms_f["pill"] == "표시 1 / 5건" and ms_f["merchant"] == "한국전력공사", json.dumps(ms_f, ensure_ascii=False))
            page.select_option("#filter-category", "all")
            page.wait_for_timeout(100)

            # M2) '+ 다른 카드사·통장 파일 추가' 버튼으로 세 번째 파일(토스뱅크.csv) 이어 붙이기
            toss_csv = (
                "거래일,적요,출금,입금,잔액\n"
                "2026.12.08,넷플릭스,\"13,500\",,\"3,000,000\"\n"
                "2026.12.09,아파트 관리비,\"210,000\",,\"2,790,000\"\n"
                "2026.12.10,급여,,3200000,\"5,990,000\"\n"
            ).encode("utf-8")
            with page.expect_file_chooser() as fc:
                page.click("#add-file-btn")
            fc.value.set_files(files=[{"name": "토스뱅크.csv", "mimeType": "text/csv", "buffer": toss_csv}])
            wait_sum(page, "319,400원")
            page.wait_for_timeout(250)
            hide_toast(page)
            m2 = multi_state()
            metrics["multi_append_3"] = m2
            check("multi.append_3rd",
                  "'+ 다른 카드사·통장 파일 추가'로 3번째 파일(토스뱅크.csv) 추가: 기존 합산 유지 + 이어 붙임 → 총 319,400원 · 지출 7건 · 입금 1건",
                  m2["total"] == "319,400원" and m2["count"] == "7건" and m2["rows"] == 8
                  and "파일 3개 합산" in m2["meta"] and "총 3개 합산" in m2["fileName"]
                  and "입금 1건 별도 (3,200,000원)" in m2["countSub"],
                  f"{m2['fileName']} | {m2['meta']} | {m2['countSub']}")
            check("multi.append_summary",
                  "3파일 합산 요약: 최다 공과금 252,600원(79.1%) · 세무 증빙 275,300원",
                  m2["top"] == "공과금·세금·임대" and m2["topSub"] == "252,600원 · 79.1%" and m2["tax"] == "275,300원",
                  f"{m2['top']} {m2['topSub']} / tax {m2['tax']}")
            check("multi.append_charts",
                  "3파일 합산 차트: 도넛 319,400원([bills,food,etc,telecom,transport]) · bills 79.1% · food 9.1% · etc 4.7% · telecom 4.2% · transport 2.9%",
                  m2["donutTotal"] == "319,400원" and m2["donutSegments"] == ["bills", "food", "etc", "telecom", "transport"]
                  and m2["bars"]["bills"]["amt"] == "252,600원" and m2["bars"]["bills"]["pct"] == "79.1%" and m2["bars"]["bills"]["width"] == "79.1%"
                  and m2["bars"]["food"]["pct"] == "9.1%" and m2["bars"]["etc"]["pct"] == "4.7%"
                  and m2["bars"]["telecom"]["amt"] == "13,500원" and m2["bars"]["telecom"]["pct"] == "4.2%"
                  and m2["bars"]["transport"]["pct"] == "2.9%",
                  f"segs={m2['donutSegments']} · bills {m2['bars']['bills']['pct']} telecom {m2['bars']['telecom']['pct']}")
            check("multi.append_chips_sources",
                  "칩 3개(신한 3건·국민 2건·토스 3건) · 출처 열 8행(신한3·국민2·토스3)",
                  [c["name"] for c in m2["chips"]] == ["신한카드.csv", "국민카드.xlsx", "토스뱅크.csv"]
                  and [c["count"] for c in m2["chips"]] == ["(3건)", "(2건)", "(3건)"]
                  and m2["sources"] == ["신한카드", "신한카드", "신한카드", "국민카드", "국민카드", "토스뱅크", "토스뱅크", "토스뱅크"],
                  f"chips={[c['text'] for c in m2['chips']]} · sources={m2['sources']}")
            # 3파일 합산 CSV 내보내기
            with page.expect_download(timeout=8000) as dl:
                page.click("#export-btn")
            d_m2 = dl.value
            raw_m2 = open(d_m2.path(), "rb").read()
            csv_m2 = raw_m2.decode("utf-8-sig")
            lines_m2 = csv_m2.splitlines()
            src_counts_m2 = {k: sum(1 for l in lines_m2[1:] if ("," + k + ",") in l) for k in ("신한카드", "국민카드", "토스뱅크")}
            check("multi.export_csv",
                  "합산 UTF-8 BOM CSV: 9열(출처) 헤더 · 9행(헤더+8) · 출처별 신한 3/국민 2/토스 3 · 급여 수입(지출제외)",
                  raw_m2[:3] == b"\xef\xbb\xbf" and lines_m2[0] == CSV_HEADER and len(lines_m2) == 9
                  and src_counts_m2 == {"신한카드": 3, "국민카드": 2, "토스뱅크": 3}
                  and "2026-12-10,토스뱅크,급여,3200000,수입(지출제외),-," in csv_m2
                  and "2026-12-09,토스뱅크,아파트 관리비,210000,공과금·세금·임대,공제 가능,관리비,N," in csv_m2,
                  f"rows={len(lines_m2)} · {src_counts_m2}")
            hide_toast(page)
            page.evaluate("() => document.querySelector('#result').scrollIntoView({block:'start'})")
            page.wait_for_timeout(150)
            page.screenshot(path=os.path.join(PREVIEWS, "multi_files_result.png"))
            page.locator("#result").screenshot(path=os.path.join(PREVIEWS, "multi_files_result_full.png"))

            # M3) 파일 칩 제거: 국민카드.xlsx × → 합계·차트·출처 재계산
            page.locator('#loaded-files .file-chip', has_text='국민카드.xlsx').locator('.file-chip-remove').click()
            wait_sum(page, "253,300원")
            page.wait_for_timeout(200)
            m3 = multi_state()
            metrics["multi_remove_kb"] = m3
            check("multi.remove_chip",
                  "칩 '국민카드.xlsx ×' 제거: 합산 재계산 → 총 253,300원 · 지출 5건 · 입금 1건 · 칩 2개(신한·토스)",
                  m3["total"] == "253,300원" and m3["count"] == "5건" and m3["rows"] == 6
                  and [c["name"] for c in m3["chips"]] == ["신한카드.csv", "토스뱅크.csv"]
                  and m3["sources"] == ["신한카드", "신한카드", "신한카드", "토스뱅크", "토스뱅크", "토스뱅크"]
                  and "국민카드.xlsx" in m3["toast"] and "빼고" in m3["toast"],
                  f"{m3['total']} · chips={[c['name'] for c in m3['chips']]} · toast={m3['toast']}")
            check("multi.remove_totals",
                  "제거 후 요약: 최다 공과금 210,000원(82.9%) · 세무 증빙 232,700원 · 도넛 253,300원",
                  m3["top"] == "공과금·세금·임대" and m3["topSub"] == "210,000원 · 82.9%" and m3["tax"] == "232,700원"
                  and m3["donutTotal"] == "253,300원" and m3["donutSegments"] == ["bills", "etc", "telecom", "transport", "food"],
                  f"{m3['top']} {m3['topSub']} / tax {m3['tax']} / {m3['donutSegments']}")
            check("multi.remove_charts",
                  "제거 후 막대 차트: bills 82.9% · etc 5.9% · telecom 5.3% · transport 3.6% · food 2.2%",
                  m3["bars"]["bills"]["amt"] == "210,000원" and m3["bars"]["bills"]["pct"] == "82.9%" and m3["bars"]["bills"]["width"] == "82.9%"
                  and m3["bars"]["etc"]["pct"] == "5.9%" and m3["bars"]["telecom"]["pct"] == "5.3%"
                  and m3["bars"]["transport"]["pct"] == "3.6%" and m3["bars"]["food"]["pct"] == "2.2%",
                  f"bills {m3['bars']['bills']['pct']} etc {m3['bars']['etc']['pct']} food {m3['bars']['food']['pct']}")
            with page.expect_download(timeout=8000) as dl:
                page.click("#export-btn")
            d_m3 = dl.value
            csv_m3 = open(d_m3.path(), "rb").read().decode("utf-8-sig")
            lines_m3 = csv_m3.splitlines()
            check("multi.remove_export",
                  "제거 후 CSV: 7행(헤더+6) · '국민카드' 0건 · 출처 신한 3/토스 3",
                  lines_m3[0] == CSV_HEADER and len(lines_m3) == 7
                  and ",국민카드," not in csv_m3
                  and sum(1 for l in lines_m3[1:] if ",신한카드," in l) == 3
                  and sum(1 for l in lines_m3[1:] if ",토스뱅크," in l) == 3,
                  f"rows={len(lines_m3)}")
            hide_toast(page)

            # M4) 토스뱅크 제거 → 단일 파일(신한카드.csv) 상태 복원 · 마지막 칩 제거 → 결과 숨김
            page.locator('#loaded-files .file-chip', has_text='토스뱅크.csv').locator('.file-chip-remove').click()
            wait_sum(page, "29,800원")
            page.wait_for_timeout(200)
            m4 = multi_state()
            metrics["multi_remove_toss"] = m4
            check("multi.back_to_single",
                  "토스뱅크 칩 제거 → 단일 파일 복원: 총 29,800원 · 3건 · 파일명 '신한카드.csv' · 단일 파일 메타",
                  m4["total"] == "29,800원" and m4["count"] == "3건" and m4["rows"] == 3
                  and m4["fileName"] == "신한카드.csv"
                  and "컬럼 자동 인식 (날짜=이용일자 · 가맹점=가맹점명 · 금액=이용금액)" in m4["meta"]
                  and "파일 2개" not in m4["meta"]
                  and len(m4["chips"]) == 1 and m4["chips"][0]["name"] == "신한카드.csv"
                  and m4["sources"] == ["신한카드", "신한카드", "신한카드"]
                  and m4["top"] == "기타·미분류" and m4["topSub"] == "15,000원 · 50.3%" and m4["tax"] == "9,200원",
                  f"{m4['fileName']} | {m4['meta']} | {m4['topSub']}")
            page.locator('#loaded-files .file-chip', has_text='신한카드.csv').locator('.file-chip-remove').click()
            page.wait_for_timeout(200)
            m4_empty = page.evaluate("""() => ({
                resultHidden: document.querySelector('#result').hidden,
                files: window.SpendClassifier.getState().files.length,
                txs: window.SpendClassifier.getState().txs.length,
                chips: document.querySelectorAll('#loaded-files .file-chip').length,
                fileBarHidden: document.querySelector('#file-bar').hidden,
                toast: document.querySelector('#toast').textContent.trim()
            })""")
            check("multi.remove_all",
                  "마지막 파일 칩까지 제거 → 결과 숨김 · 파일/거래 0건 · 칩 바 숨김 · 안내 토스트",
                  m4_empty["resultHidden"] is True and m4_empty["files"] == 0 and m4_empty["txs"] == 0
                  and m4_empty["chips"] == 0 and m4_empty["fileBarHidden"] is True
                  and "모두 제거" in m4_empty["toast"],
                  json.dumps(m4_empty, ensure_ascii=False))

            # M5) 드래그 앤 드롭 다중 파일: 드롭존 2개 동시 드롭 + 결과 영역에 추가 드롭(이어 붙이기)
            page.evaluate("""() => {
                const dt = new DataTransfer();
                dt.items.add(new File(["거래일시,가맹점,승인금액\\n2026-12-01,스타벅스 코리아,5600\\n"], '삼성카드.csv', { type: 'text/csv' }));
                dt.items.add(new File(["거래일시,가맹점,승인금액\\n2026-12-02,다이소,8000\\n"], '현대카드.csv', { type: 'text/csv' }));
                const dz = document.querySelector('#dropzone');
                dz.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true }));
            }""")
            wait_sum(page, "13,600원")
            page.wait_for_timeout(250)
            hide_toast(page)
            m5 = multi_state()
            check("multi.drop_two",
                  "드롭존에 2개 CSV 동시 드롭(삼성카드.csv + 현대카드.csv) → 합산 13,600원 · 2행 · 출처 [삼성카드, 현대카드]",
                  m5["total"] == "13,600원" and m5["rows"] == 2
                  and m5["sources"] == ["삼성카드", "현대카드"]
                  and [c["name"] for c in m5["chips"]] == ["삼성카드.csv", "현대카드.csv"],
                  f"{m5['total']} · {m5['sources']} · {[c['name'] for c in m5['chips']]}")
            page.evaluate("""() => {
                const dt = new DataTransfer();
                dt.items.add(new File(["거래일시,가맹점,승인금액\\n2026-12-03,한국전력공사,42600\\n"], '카카오뱅크.csv', { type: 'text/csv' }));
                const res = document.querySelector('#result');
                res.dispatchEvent(new DragEvent('dragover', { dataTransfer: dt, bubbles: true, cancelable: true }));
                res.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true }));
            }""")
            wait_sum(page, "56,200원")
            page.wait_for_timeout(250)
            hide_toast(page)
            m5b = multi_state()
            check("multi.drop_append_result",
                  "결과 영역에 카카오뱅크.csv 드롭 → 기존 합산에 이어 붙임(56,200원 · 3행 · 칩 3개 · 드래그오버 클래스 해제)",
                  m5b["total"] == "56,200원" and m5b["rows"] == 3
                  and m5b["sources"] == ["삼성카드", "현대카드", "카카오뱅크"]
                  and [c["name"] for c in m5b["chips"]] == ["삼성카드.csv", "현대카드.csv", "카카오뱅크.csv"]
                  and page.evaluate("() => !document.querySelector('#result').classList.contains('dragover')"),
                  f"{m5b['total']} · {m5b['sources']} · {[c['name'] for c in m5b['chips']]}")
            page.click("#reset-btn")
            page.wait_for_timeout(120)

            # 샘플 다시 로드 후 슬롯/전체 스크린샷
            page.click("#sample-btn")
            page.wait_for_selector("#result:not([hidden])")
            wait_sum(page, "995,000원")
            hide_toast(page)
            page.evaluate("() => document.querySelector('#slots').scrollIntoView({block:'center'})")
            page.wait_for_timeout(150)
            page.screenshot(path=os.path.join(PREVIEWS, "slots_active.png"))
            page.locator("#slots").screenshot(path=os.path.join(PREVIEWS, "slots_section.png"))
            check("slots.ai_visible_in_result", "결과 화면 아래 AI 부수익 진단기 배너 실제 노출(폭 1120px 이내 · 높이 > 80)",
                  page.evaluate("""() => { const r = document.querySelector('.promo-ai').getBoundingClientRect(); return r.width <= 1120 && r.height > 80 && document.getElementById('ai-finder-cta').offsetParent !== null; }"""),
                  "AI banner visible")
            mid_geo = page.evaluate("""() => {
                const m = document.getElementById('coupang-mid-card');
                const u = document.querySelector('.upload-card');
                const res = document.getElementById('result');
                if (!m || !u || !res) return null;
                const mr = m.getBoundingClientRect(), ur = u.getBoundingClientRect();
                const inResult = res.contains(m);
                const vis = m.offsetParent !== null && mr.height > 0;
                return {vis, inResult, midTop: Math.round(mr.top + window.scrollY), midBottom: Math.round(mr.bottom + window.scrollY), midW: Math.round(mr.width),
                        uploadBottom: Math.round(ur.bottom + window.scrollY), uploadW: Math.round(ur.width),
                        hit: (() => { const el = document.elementFromPoint(Math.min(window.innerWidth - 2, mr.left + mr.width / 2), mr.top + mr.height / 2); return el ? (el.closest('#coupang-mid-card') ? 'mid' : el.tagName + '.' + el.className) : null; })()};
            }""")
            check("slots.coupang_mid_position", "중간 쿠팡 팁 카드가 업로드 카드 바로 아래(첫 로드부터 노출 · #result 밖)에 실제 노출",
                  bool(mid_geo) and mid_geo["vis"] and not mid_geo["inResult"]
                  and mid_geo["midTop"] >= mid_geo["uploadBottom"] - 1
                  and mid_geo["midTop"] - mid_geo["uploadBottom"] <= 40
                  and abs(mid_geo["midW"] - mid_geo["uploadW"]) <= 2,
                  json.dumps(mid_geo, ensure_ascii=False))
            page.locator("#coupang-mid-slot").screenshot(path=os.path.join(PREVIEWS, "coupang_mid_card.png"))
            page.evaluate("() => document.getElementById('coupang-mid-slot').scrollIntoView({block: 'center'})")
            page.wait_for_timeout(150)
            page.screenshot(path=os.path.join(PREVIEWS, "coupang_mid_context.png"))
            ebook_geo = page.evaluate("""() => {
                const el = document.getElementById('ebook-guide-card');
                const res = document.getElementById('result');
                const sl = document.getElementById('slots');
                if (!el || !res || !sl) return null;
                const er = el.getBoundingClientRect(), rr = res.getBoundingClientRect(), sr = sl.getBoundingClientRect();
                return {visible: el.offsetParent !== null && er.height > 0, w: Math.round(er.width), h: Math.round(er.height),
                        top: Math.round(er.top + window.scrollY), resBottom: Math.round(rr.bottom + window.scrollY), slotsTop: Math.round(sr.top + window.scrollY),
                        href: document.getElementById('ebook-guide-cta').getAttribute('href'), overflow: document.documentElement.scrollWidth};
            }""")
            check("slots.ebook_guide_visible", "전자책 가이드 카드가 결과 아래·광고 슬롯 위에 실제 노출(폭 1120px 이내 · 높이 > 120 · 링크 유지 · 가로 스크롤 0)",
                  bool(ebook_geo) and ebook_geo["visible"] and ebook_geo["w"] <= 1120 and ebook_geo["h"] > 120
                  and ebook_geo["top"] >= ebook_geo["resBottom"] - 1 and ebook_geo["top"] < ebook_geo["slotsTop"]
                  and ebook_geo["href"] == EBOOK_GUIDE_URL and ebook_geo["overflow"] <= 1280,
                  json.dumps(ebook_geo, ensure_ascii=False))
            page.locator("#ebook-guide-slot").screenshot(path=os.path.join(PREVIEWS, "ebook_guide_card.png"))

            # 데스크톱 오버플로
            ov_d = overflow_info(page)
            check("layout.desktop_overview", "데스크톱 1280px 결과 화면 가로 스크롤 0",
                  ov_d["docScrollWidth"] <= ov_d["innerWidth"] and not ov_d["offenders"],
                  f"scrollWidth {ov_d['docScrollWidth']} / {ov_d['innerWidth']}")

            # 데스크톱 랜딩(초기) 상태에서는 이미 캡처. 결과 전체 페이지 캡처
            waiver_header_for_shots(page)
            page.evaluate("() => window.scrollTo(0, 0)")
            page.wait_for_timeout(150)
            page.screenshot(path=os.path.join(PREVIEWS, "full_result_page.png"), full_page=True)
            restore_header(page)
            ctx_d.close()

            # ================================================================
            # H. 모바일 390px
            # ================================================================
            ctx_m = browser.new_context(viewport={"width": 390, "height": 844}, device_scale_factor=2, is_mobile=True, has_touch=True)
            ctx_m.add_init_script(NO_SMOOTH_SCROLL)
            pm = ctx_m.new_page()
            tracker.attach(pm, "mobile")
            pm.goto(base_url, wait_until="load")
            pm.wait_for_timeout(250)
            pm.screenshot(path=os.path.join(PREVIEWS, "mobile_landing.png"))
            ov_m0 = overflow_info(pm)
            check("layout.mobile_landing", "모바일 390px 랜딩: 가로 스크롤 0 · 히어로/업로드 카드 노출",
                  ov_m0["docScrollWidth"] <= ov_m0["innerWidth"] and not ov_m0["offenders"]
                  and pm.locator("#dropzone").is_visible() and pm.locator("#sample-btn").is_visible(),
                  f"scrollWidth {ov_m0['docScrollWidth']} / {ov_m0['innerWidth']}")

            pm.click("#sample-btn")
            pm.wait_for_selector("#result:not([hidden])")
            wait_sum(pm, "995,000원")
            pm.wait_for_timeout(200)
            hide_toast(pm)
            ov_m1 = overflow_info(pm)
            check("layout.mobile_result", "모바일 390px 결과: 가로 스크롤 0",
                  ov_m1["docScrollWidth"] <= ov_m1["innerWidth"] and not ov_m1["offenders"],
                  f"scrollWidth {ov_m1['docScrollWidth']} / {ov_m1['innerWidth']} · offenders {ov_m1['offenders']}")
            mob = pm.evaluate(
                """() => {
                    const q = (s) => document.querySelector(s);
                    const td = q('#tx-body td');
                    const tr = q('#tx-body tr');
                    const visibleBtns = Array.from(document.querySelectorAll('.btn-primary, .btn-mint, .btn-export')).filter(x => x.offsetParent !== null).map(x => Math.round(x.getBoundingClientRect().height));
                    const summary = q('.summary-card').getBoundingClientRect();
                    return {
                        tdDisplay: getComputedStyle(td).display,
                        trWidth: Math.round(tr.getBoundingClientRect().width),
                        trRadius: getComputedStyle(tr).borderTopLeftRadius,
                        tdBefore: getComputedStyle(td, '::before').content,
                        summaryWidth: Math.round(summary.width),
                        minPrimaryBtn: Math.min(...visibleBtns),
                        tableCardWidth: Math.round(q('.table-card').getBoundingClientRect().width),
                        bannerWidth: q('.promo-ai') ? Math.round(q('.promo-ai').getBoundingClientRect().width) : 0,
                        bannerHref: q('#ai-finder-cta') ? q('#ai-finder-cta').getAttribute('href') : '',
                        midWidth: q('.tip-pick') ? Math.round(q('.tip-pick').getBoundingClientRect().width) : 0,
                        midHref: q('#coupang-mid-card') ? q('#coupang-mid-card').getAttribute('href') : '',
                        midVisible: !!(q('.tip-pick') && q('.tip-pick').offsetParent !== null),
                        ebookWidth: q('#ebook-guide-card') ? Math.round(q('#ebook-guide-card').getBoundingClientRect().width) : 0,
                        ebookHeight: q('#ebook-guide-card') ? Math.round(q('#ebook-guide-card').getBoundingClientRect().height) : 0,
                        ebookHref: q('#ebook-guide-cta') ? q('#ebook-guide-cta').getAttribute('href') : '',
                        ebookVisible: !!(q('#ebook-guide-card') && q('#ebook-guide-card').offsetParent !== null)
                    };
                }"""
            )
            metrics["mobile"] = mob
            check("layout.mobile_cards_table", "모바일 표가 카드형으로 전환(td flex/block · tr 둥근 카드 · data-label ::before)",
                  mob["tdDisplay"] in ("block", "flex") and mob["trRadius"] != "0px" and '날짜' in mob["tdBefore"] and mob["trWidth"] <= 390,
                  json.dumps(mob, ensure_ascii=False)[:140])
            check("layout.mobile_widths", "모바일 390px: 요약·표 카드·배너·중간 쿠팡 카드·전자책 가이드 폭 390px 이내 · 주요 버튼 높이 44px 이상",
                  mob["summaryWidth"] <= 390 and mob["tableCardWidth"] <= 390 and mob["bannerWidth"] <= 390
                  and mob["minPrimaryBtn"] >= 44 and mob["bannerHref"] == AI_FINDER_URL
                  and mob["midVisible"] and mob["midWidth"] <= 390 and mob["midHref"] == MID_COUPANG_URL
                  and mob["ebookVisible"] and mob["ebookWidth"] <= 390 and mob["ebookHeight"] > 200 and mob["ebookHref"] == EBOOK_GUIDE_URL,
                  f"summary {mob['summaryWidth']} / table {mob['tableCardWidth']} / banner {mob['bannerWidth']} / mid {mob['midWidth']} / ebook {mob['ebookWidth']}x{mob['ebookHeight']} / btn {mob['minPrimaryBtn']}")
            # 모바일 카테고리 재지정 동작
            pm.select_option('tr[data-tx="tx-23"] .cat-select', "supplies")
            pm.wait_for_timeout(150)
            mob_re = pm.evaluate("() => ({ tax: document.querySelector('#sum-tax').textContent.trim(), supplies: document.querySelector('#bar-list .bar-item[data-cat=\"supplies\"] .bar-amt').textContent.trim() })")
            check("layout.mobile_reassign", "모바일에서도 카테고리 재지정 → 세무 증빙 770,100원 · 쇼핑 106,500원 반영",
                  mob_re["tax"] == "770,100원" and mob_re["supplies"] == "106,500원", json.dumps(mob_re, ensure_ascii=False))
            pm.select_option('tr[data-tx="tx-23"] .cat-select', "etc")
            pm.wait_for_timeout(100)
            hide_toast(pm)
            pm.evaluate("() => window.scrollTo(0, 0)")
            pm.evaluate("() => document.querySelector('#result').scrollIntoView({block:'start'})")
            pm.wait_for_timeout(150)
            pm.screenshot(path=os.path.join(PREVIEWS, "mobile_result.png"))
            pm.screenshot(path=os.path.join(PREVIEWS, "mobile_full.png"), full_page=True)
            ctx_m.close()

            # ================================================================
            # I. OG 이미지 · 스크린샷 파일 · 콘솔/네트워크
            # ================================================================
            make_og_image(browser, os.path.join(PREVIEWS, "og.png"))
            og_ok = os.path.exists(os.path.join(PREVIEWS, "og.png")) and os.path.getsize(os.path.join(PREVIEWS, "og.png")) > 5000
            check("preview.og", "OG 공유 이미지 previews/og.png 생성(1200x630)", og_ok,
                  f"{os.path.getsize(os.path.join(PREVIEWS, 'og.png')) if og_ok else 0} bytes")
            for f in ["landing.png", "landing_full.png", "result.png", "result_full.png", "breakdown.png", "table.png",
                      "household.png", "result_household.png", "slots_active.png", "slots_section.png",
                      "ebook_guide_card.png",
                      "multi_files_result.png", "multi_files_result_full.png",
                      "mobile_landing.png", "mobile_result.png", "mobile_full.png", "full_result_page.png"]:
                fp = os.path.join(PREVIEWS, f)
                check(f"preview.{f}", f"스크린샷 previews/{f} 저장", os.path.exists(fp) and os.path.getsize(fp) > 5000,
                      f"{os.path.getsize(fp) if os.path.exists(fp) else 0} bytes")

            check("console.errors0", "전체 테스트 세션 콘솔 에러 0건", len(tracker.console_errors) == 0, tracker.console_errors[:5] or "0")
            check("console.pageerrors0", "전체 테스트 세션 페이지 에러(예외) 0건", len(tracker.page_errors) == 0, tracker.page_errors[:5] or "0")
            check("network.external0", "외부 요청 0건 (100% 로컬 정적 리소스 · CDN 없음)", len(tracker.external_requests) == 0, tracker.external_requests[:5] or "0")
            check("network.failed0", "로컬 리소스 로드 실패 0건", len(tracker.failed_requests) == 0, tracker.failed_requests[:5] or "0")
            metrics["console_errors"] = tracker.console_errors
            metrics["page_errors"] = tracker.page_errors
            metrics["external_requests"] = tracker.external_requests
            metrics["failed_requests"] = tracker.failed_requests

            browser.close()
    finally:
        srv.terminate()
        try:
            srv.wait(timeout=5)
        except Exception:
            srv.kill()

    passed = sum(1 for r in results if r["ok"])
    failed = [r for r in results if not r["ok"]]
    report = {
        "project": "projects/spend-auto-classifier",
        "title": "카드·통장 내역 1초 자동 분류기",
        "standard_date": TODAY,
        "started_at": started_at,
        "finished_at": datetime.now(KST).isoformat(timespec="seconds"),
        "base_url": base_url,
        "summary": {"total": len(results), "passed": passed, "failed": len(failed)},
        "checks": results,
        "metrics": metrics,
    }
    with open(REPORT_PATH, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    print("\n" + "=" * 60)
    print(f"결과: {passed}/{len(results)} 통과 · 실패 {len(failed)}건 · 리포트: {REPORT_PATH}")
    if failed:
        for r in failed:
            print(f"  FAIL {r['id']} :: {r['detail']}")
        sys.exit(1)


if __name__ == "__main__":
    main()
