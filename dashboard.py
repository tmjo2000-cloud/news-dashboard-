"""
실시간 기사 수집 대시보드.
브라우저에서 http://localhost:5000 접속하면 검색어로 최신 기사 목록을 볼 수 있고,
마음에 드는 기사는 저장해서 나중에 다시 볼 수 있습니다.
"""

import csv
import io
import json
import os
import smtplib
import sqlite3
import sys
from datetime import date
from email.mime.text import MIMEText
from email.utils import parsedate_to_datetime
from urllib.parse import urlparse
from flask import Flask, render_template_string, request, redirect, url_for, send_file
import requests
import anthropic
from apscheduler.schedulers.background import BackgroundScheduler
from openpyxl import Workbook
from settings import (
    NAVER_CLIENT_ID,
    NAVER_CLIENT_SECRET,
    ANTHROPIC_API_KEY,
    SMTP_SERVER,
    SMTP_PORT,
    EMAIL_SENDER,
    EMAIL_APP_PASSWORD,
    EMAIL_RECEIVER,
)

DEFAULT_KEYWORD = "삼성화재"
REFRESH_SECONDS = 60  # 브라우저 자동 새로고침 주기
SAVED_FILE = "saved_articles.csv"
SAVED_FIELDS = ["press", "title", "tone", "pubDate", "url"]
KEYWORDS_FILE = "keywords.txt"  # 검색어 탭 목록 저장 파일
TONE_CACHE_FILE = "tone_cache.json"  # 기사별 톤 분류 결과 캐시 (URL당 1회만 분류)
ALERTED_FILE = "alerted_urls.txt"  # 이미 부정 알림 메일을 보낸 기사 URL 기록
HISTORY_DB = "history.db"  # 통계용 기사 이력 저장소

claude = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

TONE_COLORS = {"긍정": "#16a34a", "부정": "#dc2626", "중립": "#9ca3af"}

PRESS_NAME_MAP = {
    "chosun.com": "조선일보",
    "biz.chosun.com": "조선비즈",
    "joongang.co.kr": "중앙일보",
    "joins.com": "중앙일보",
    "donga.com": "동아일보",
    "hani.co.kr": "한겨레",
    "khan.co.kr": "경향신문",
    "hankookilbo.com": "한국일보",
    "seoul.co.kr": "서울신문",
    "munhwa.com": "문화일보",
    "segye.com": "세계일보",
    "kmib.co.kr": "국민일보",
    "hankyung.com": "한국경제",
    "mk.co.kr": "매일경제",
    "mt.co.kr": "머니투데이",
    "edaily.co.kr": "이데일리",
    "fnnews.com": "파이낸셜뉴스",
    "news1.kr": "뉴스1",
    "yna.co.kr": "연합뉴스",
    "newsis.com": "뉴시스",
    "ytn.co.kr": "YTN",
    "sbs.co.kr": "SBS",
    "kbs.co.kr": "KBS",
    "imnews.imbc.com": "MBC",
    "mbc.co.kr": "MBC",
    "jtbc.co.kr": "JTBC",
    "businesspost.co.kr": "비즈니스포스트",
    "news.mtn.co.kr": "머니투데이방송",
    "dailian.co.kr": "데일리안",
    "nspna.com": "NSP통신",
    "ekn.kr": "에너지경제",
    "kbanker.co.kr": "한국금융신문",
    "ftoday.co.kr": "파이낸셜투데이",
    "pinpointnews.co.kr": "핀포인트뉴스",
    "esgeconomy.com": "ESG경제",
    "paxetv.com": "팍스넷TV",
    "newspim.com": "뉴스핌",
    "bizwatch.co.kr": "비즈워치",
    "mediapen.com": "미디어펜",
    "newsfc.co.kr": "뉴스에프씨",
    "newsdream.kr": "뉴스드림",
    "sisajournal-e.com": "시사저널e",
    "dnews.co.kr": "대한경제",
    "ajunews.com": "아주경제",
    "webeconomy.co.kr": "웹이코노미",
    "greened.kr": "그린데일리",
    "whitepaper.co.kr": "화이트페이퍼",
    "mydaily.co.kr": "마이데일리",
    "weeklytoday.com": "주간한국",
    "doctorstimes.com": "메디칼타임즈",
    "koreareport.co.kr": "코리아리포트",
    "pointdaily.co.kr": "포인트데일리",
    "dt.co.kr": "디지털타임스",
    "n.news.naver.com": "네이버뉴스",
}

app = Flask(__name__)

BASE_STYLE = """
    :root {
      color-scheme: light;
      --navy: #0a1f44;
      --navy-2: #10285c;
      --brand: #1428a0;
      --brand-dark: #0c1c78;
      --brand-light: #e8eafb;
      --bg: #f2f4f9;
      --card-shadow: 0 2px 10px rgba(10, 31, 68, 0.08);
    }
    body { font-family: "Segoe UI", "Pretendard", sans-serif; margin: 0; background: var(--bg); color: #1c2333; }
    header {
      background: linear-gradient(135deg, var(--navy), var(--navy-2));
      color: #fff; padding: 22px 32px;
      border-bottom: 3px solid var(--brand);
    }
    header h1 { margin: 0; font-size: 20px; letter-spacing: -0.2px; }
    header p { margin: 4px 0 0; color: #b9c2e0; font-size: 13px; }
    nav { margin-top: 14px; }
    nav a {
      color: #dbe2f7; text-decoration: none; margin-right: 18px; font-size: 13px; font-weight: 500;
      padding-bottom: 2px; border-bottom: 2px solid transparent;
    }
    nav a:hover { color: #fff; border-bottom-color: var(--brand); }
    main { padding: 24px 32px; }
    .search-box { margin-bottom: 20px; }
    .search-box input[type=text] {
      padding: 8px 12px; border: 1px solid #d3d9ea; border-radius: 6px; width: 240px; font-size: 14px;
    }
    .search-box button {
      padding: 8px 16px; border: none; border-radius: 6px; background: var(--brand); color: #fff;
      font-size: 14px; cursor: pointer; font-weight: 500;
    }
    .search-box button:hover { background: var(--brand-dark); }
    table { border-collapse: collapse; width: 100%; background: #fff; border-radius: 12px; overflow: hidden;
      box-shadow: var(--card-shadow); }
    th, td { padding: 10px 12px; text-align: left; border-bottom: 1px solid #eef0f6; font-size: 14px; }
    th { background: var(--brand-light); color: var(--navy); font-weight: 700; }
    tr:hover { background: #f7f9ff; }
    .press { color: #666; font-size: 13px; }
    .save-btn {
      padding: 5px 10px; border: 1px solid var(--brand); border-radius: 6px; background: #fff; color: var(--brand);
      font-size: 13px; cursor: pointer; font-weight: 500;
    }
    .save-btn:hover { background: var(--brand); color: #fff; }
    .save-btn.saved { border-color: #16a34a; color: #16a34a; cursor: default; }
    .count-badge {
      display: inline-block; background: var(--brand-light); color: var(--brand-dark); padding: 2px 10px;
      border-radius: 999px; font-size: 13px; margin-left: 8px; font-weight: 600;
    }
    .tabs { display: flex; gap: 6px; margin-bottom: 16px; flex-wrap: wrap; }
    .tab-item {
      display: inline-flex; align-items: center; border-radius: 999px; background: #fff;
      border: 1px solid #d3d9ea; overflow: hidden;
    }
    .tab-item a {
      padding: 6px 12px; color: #33395a; text-decoration: none; font-size: 13px;
    }
    .tab-item a:hover { background: var(--brand-light); }
    .tab-item a.active { background: var(--brand); color: #fff; }
    .tab-item form { display: inline; }
    .tab-remove {
      border: none; background: transparent; color: #999; cursor: pointer; padding: 6px 10px 6px 0;
      font-size: 13px; line-height: 1;
    }
    .tab-remove:hover { color: #dc2626; }
    .tone { padding: 2px 10px; border-radius: 999px; font-size: 12px; font-weight: 600; }
    .tone.긍정 { background: #dcfce7; color: #16a34a; }
    .tone.부정 { background: #fee2e2; color: #dc2626; }
    .tone.중립 { background: #e5e7eb; color: #4b5563; }
    .export-btn {
      display: inline-block; padding: 8px 16px; border-radius: 6px; background: var(--brand); color: #fff;
      text-decoration: none; font-size: 14px; margin-bottom: 16px; font-weight: 500;
    }
    .export-btn:hover { background: var(--brand-dark); }
    .summary-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 16px; }
    .summary-card {
      background: #fff; border-radius: 12px; padding: 16px 20px; box-shadow: var(--card-shadow);
      border-left: 4px solid #d1d5db;
    }
    .summary-card.has-negative { border-left-color: #dc2626; }
    .summary-card h3 { margin: 0 0 8px; font-size: 16px; }
    .summary-card h3 a { color: var(--navy); text-decoration: none; }
    .summary-card .stats { font-size: 13px; color: #666; margin-bottom: 10px; }
    .summary-card .neg-count { color: #dc2626; font-weight: 700; }
    .summary-card ul { margin: 0; padding-left: 18px; font-size: 13px; }
    .summary-card li { margin-bottom: 4px; }
    .summary-card li a { color: #333; text-decoration: none; }
    .summary-card li a:hover { text-decoration: underline; }
    .summary-card .no-issue { color: #16a34a; font-size: 13px; }
    .stats-section { background: #fff; border-radius: 12px; padding: 20px 24px; box-shadow: var(--card-shadow);
      margin-bottom: 20px; }
    .stats-section h2 { margin: 0 0 4px; font-size: 16px; color: var(--navy); }
    .stats-section .sub { margin: 0 0 16px; font-size: 12px; color: #888; }
    .legend { display: flex; gap: 16px; margin-bottom: 14px; font-size: 12px; color: #555; }
    .legend .dot { display: inline-block; width: 10px; height: 10px; border-radius: 50%; margin-right: 5px; }
    .bar-row { display: flex; align-items: center; gap: 10px; margin-bottom: 8px; }
    .bar-label { width: 100px; font-size: 13px; color: #444; flex-shrink: 0; }
    .bar-track { flex: 1; background: #eef0f6; border-radius: 4px; height: 20px; display: flex; overflow: hidden; }
    .bar-seg { height: 100%; }
    .bar-total { width: 40px; text-align: right; font-size: 12px; color: #666; }
    .status-form { display: flex; align-items: center; gap: 4px; flex-wrap: wrap; }
    .status-select {
      border-radius: 6px; border: 1px solid #d3d9ea; padding: 4px 6px; font-size: 12px; background: #eef0f6;
      color: #555;
    }
    .status-select.status-확인함 { background: var(--brand-light); color: var(--brand-dark); border-color: #c3cbf0; }
    .status-select.status-대응완료 { background: #dcfce7; color: #16a34a; border-color: #bbf7d0; }
    .memo-input {
      border-radius: 6px; border: 1px solid #d3d9ea; padding: 4px 6px; font-size: 12px; width: 90px;
    }
    .memo-save {
      border: 1px solid #d3d9ea; border-radius: 6px; background: #fff; color: #555; font-size: 12px;
      padding: 4px 8px; cursor: pointer;
    }
    .memo-save:hover { background: #eef0f6; }
"""

PAGE_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <meta http-equiv="refresh" content="{{ refresh }}">
  <title>실시간 기사 모니터링 대시보드</title>
  <style>""" + BASE_STYLE + """</style>
</head>
<body>
  <header>
    <h1>실시간 기사 모니터링</h1>
    <p>{{ refresh }}초마다 자동 새로고침됩니다.</p>
    <nav><a href="/">실시간 기사</a><a href="/summary">전체 요약</a><a href="/stats">통계</a><a href="/saved">저장한 기사</a></nav>
  </header>
  <main>
    <div class="tabs">
      {% for kw in keywords %}
        <span class="tab-item">
          <a href="/?q={{ kw }}" class="{{ 'active' if kw == keyword else '' }}">{{ kw }}</a>
          <form method="post" action="/remove-keyword" onsubmit="return confirm('\'{{ kw }}\' 검색어를 삭제할까요?');">
            <input type="hidden" name="keyword" value="{{ kw }}">
            <button type="submit" class="tab-remove" title="삭제">×</button>
          </form>
        </span>
      {% endfor %}
    </div>
    <form class="search-box" method="get" action="/">
      <input type="text" name="q" value="" placeholder="새 검색어 추가 (예: 삼성화재)">
      <button type="submit">검색</button>
      <span class="count-badge">{{ articles|length }}건</span>
    </form>
    <table>
      <tr><th>언론사</th><th>제목</th><th>톤</th><th>상태 / 메모</th><th>발행일</th><th>원문</th><th>저장</th></tr>
      {% for a in articles %}
      <tr>
        <td class="press">{{ a.press }}</td>
        <td>{{ a.title }}</td>
        <td><span class="tone {{ a.tone }}">{{ a.tone }}</span></td>
        <td>
          <form method="post" action="/update-status" class="status-form">
            <input type="hidden" name="url" value="{{ a.url }}">
            <input type="hidden" name="q" value="{{ keyword }}">
            <select name="status" class="status-select status-{{ a.status }}" onchange="this.form.submit()">
              {% for opt in status_options %}
                <option value="{{ opt }}" {{ 'selected' if opt == a.status else '' }}>{{ opt }}</option>
              {% endfor %}
            </select>
            <input type="text" name="memo" value="{{ a.memo }}" placeholder="메모" class="memo-input">
            <button type="submit" class="memo-save">저장</button>
          </form>
        </td>
        <td>{{ a.pubDate }}</td>
        <td><a href="{{ a.url }}" target="_blank">기사 보기</a></td>
        <td>
          {% if a.url in saved_urls %}
            <button class="save-btn saved" disabled>저장됨</button>
          {% else %}
            <form method="post" action="/save">
              <input type="hidden" name="press" value="{{ a.press }}">
              <input type="hidden" name="title" value="{{ a.title }}">
              <input type="hidden" name="tone" value="{{ a.tone }}">
              <input type="hidden" name="pubDate" value="{{ a.pubDate }}">
              <input type="hidden" name="url" value="{{ a.url }}">
              <input type="hidden" name="q" value="{{ keyword }}">
              <button class="save-btn" type="submit">저장</button>
            </form>
          {% endif %}
        </td>
      </tr>
      {% endfor %}
    </table>
  </main>
</body>
</html>
"""

SUMMARY_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <meta http-equiv="refresh" content="{{ refresh }}">
  <title>전체 요약 대시보드</title>
  <style>""" + BASE_STYLE + """</style>
</head>
<body>
  <header>
    <h1>전체 요약</h1>
    <p>모니터링 중인 검색어 {{ summaries|length }}개, {{ refresh }}초마다 자동 새로고침됩니다.</p>
    <nav><a href="/">실시간 기사</a><a href="/summary">전체 요약</a><a href="/stats">통계</a><a href="/saved">저장한 기사</a></nav>
  </header>
  <main>
    <div class="summary-grid">
      {% for s in summaries %}
      <div class="summary-card {{ 'has-negative' if s.negative_count > 0 else '' }}">
        <h3><a href="/?q={{ s.keyword }}">{{ s.keyword }}</a></h3>
        <div class="stats">
          총 {{ s.total }}건 · <span class="neg-count">부정 {{ s.negative_count }}건</span>
        </div>
        {% if s.negative_articles %}
        <ul>
          {% for a in s.negative_articles %}
          <li><a href="{{ a.url }}" target="_blank">{{ a.title }}</a></li>
          {% endfor %}
        </ul>
        {% else %}
        <div class="no-issue">부정 기사 없음</div>
        {% endif %}
      </div>
      {% endfor %}
    </div>
  </main>
</body>
</html>
"""

STATS_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>통계</title>
  <style>""" + BASE_STYLE + """</style>
</head>
<body>
  <header>
    <h1>통계</h1>
    <p>지금까지 수집한 기사 이력 기준입니다.</p>
    <nav><a href="/">실시간 기사</a><a href="/summary">전체 요약</a><a href="/stats">통계</a><a href="/saved">저장한 기사</a></nav>
  </header>
  <main>
    <div class="stats-section">
      <h2>검색어별 톤 분포</h2>
      <p class="sub">검색어마다 지금까지 쌓인 기사의 긍정/부정/중립 비율입니다.</p>
      <div class="legend">
        <span><span class="dot" style="background:#16a34a"></span>긍정</span>
        <span><span class="dot" style="background:#dc2626"></span>부정</span>
        <span><span class="dot" style="background:#9ca3af"></span>중립</span>
      </div>
      {% for row in tone_by_keyword %}
      <div class="bar-row">
        <div class="bar-label">{{ row.keyword }}</div>
        <div class="bar-track" title="긍정 {{ row.긍정 }} · 부정 {{ row.부정 }} · 중립 {{ row.중립 }}">
          {% if row.긍정 %}<div class="bar-seg" style="width:{{ row.긍정_pct }}%; background:#16a34a"></div>{% endif %}
          {% if row.부정 %}<div class="bar-seg" style="width:{{ row.부정_pct }}%; background:#dc2626"></div>{% endif %}
          {% if row.중립 %}<div class="bar-seg" style="width:{{ row.중립_pct }}%; background:#9ca3af"></div>{% endif %}
        </div>
        <div class="bar-total">{{ row.total }}건</div>
      </div>
      {% endfor %}
    </div>

    <div class="stats-section">
      <h2>일별 기사량 추이 (최근 14일)</h2>
      <p class="sub">발행일 기준, 전체 검색어 합계입니다.</p>
      {% for row in daily_volume %}
      <div class="bar-row">
        <div class="bar-label">{{ row.date }}</div>
        <div class="bar-track" title="{{ row.count }}건">
          <div class="bar-seg" style="width:{{ row.pct }}%; background:#2563eb"></div>
        </div>
        <div class="bar-total">{{ row.count }}건</div>
      </div>
      {% endfor %}
    </div>

    <div class="stats-section">
      <h2>부정 기사 많은 언론사 TOP 5</h2>
      <p class="sub">지금까지 쌓인 이력 기준입니다.</p>
      {% for row in top_negative_press %}
      <div class="bar-row">
        <div class="bar-label">{{ row.press }}</div>
        <div class="bar-track" title="{{ row.count }}건">
          <div class="bar-seg" style="width:{{ row.pct }}%; background:#dc2626"></div>
        </div>
        <div class="bar-total">{{ row.count }}건</div>
      </div>
      {% endfor %}
      {% if not top_negative_press %}
      <p class="sub">아직 부정 기사 이력이 없습니다.</p>
      {% endif %}
    </div>
  </main>
</body>
</html>
"""

SAVED_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>저장한 기사</title>
  <style>""" + BASE_STYLE + """</style>
</head>
<body>
  <header>
    <h1>저장한 기사</h1>
    <p>총 {{ articles|length }}건 저장됨</p>
    <nav><a href="/">실시간 기사</a><a href="/summary">전체 요약</a><a href="/stats">통계</a><a href="/saved">저장한 기사</a></nav>
  </header>
  <main>
    <a class="export-btn" href="/saved/export">엑셀로 내보내기</a>
    <table>
      <tr><th>언론사</th><th>제목</th><th>톤</th><th>발행일</th><th>원문</th></tr>
      {% for a in articles %}
      <tr>
        <td class="press">{{ a.press }}</td>
        <td>{{ a.title }}</td>
        <td><span class="tone {{ a.tone }}">{{ a.tone }}</span></td>
        <td>{{ a.pubDate }}</td>
        <td><a href="{{ a.url }}" target="_blank">기사 보기</a></td>
      </tr>
      {% endfor %}
    </table>
  </main>
</body>
</html>
"""


STATUS_OPTIONS = ["미확인", "확인함", "대응완료"]


def init_history_db():
    with sqlite3.connect(HISTORY_DB) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS history (
                keyword TEXT NOT NULL,
                url TEXT NOT NULL,
                press TEXT,
                title TEXT,
                tone TEXT,
                pub_date TEXT,
                status TEXT NOT NULL DEFAULT '미확인',
                memo TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (keyword, url)
            )
        """)
        existing_columns = {row[1] for row in conn.execute("PRAGMA table_info(history)")}
        if "status" not in existing_columns:
            conn.execute("ALTER TABLE history ADD COLUMN status TEXT NOT NULL DEFAULT '미확인'")
        if "memo" not in existing_columns:
            conn.execute("ALTER TABLE history ADD COLUMN memo TEXT NOT NULL DEFAULT ''")


def record_history(keyword, article):
    try:
        pub_date = parsedate_to_datetime(article["pubDate"]).date().isoformat()
    except (TypeError, ValueError):
        pub_date = date.today().isoformat()
    with sqlite3.connect(HISTORY_DB) as conn:
        conn.execute(
            "INSERT OR IGNORE INTO history (keyword, url, press, title, tone, pub_date) VALUES (?, ?, ?, ?, ?, ?)",
            (keyword, article["url"], article["press"], article["title"], article["tone"], pub_date),
        )


def load_statuses(keyword):
    with sqlite3.connect(HISTORY_DB) as conn:
        rows = conn.execute(
            "SELECT url, status, memo FROM history WHERE keyword = ?", (keyword,)
        ).fetchall()
    return {url: {"status": status, "memo": memo} for url, status, memo in rows}


def update_status(keyword, url, status, memo):
    with sqlite3.connect(HISTORY_DB) as conn:
        conn.execute(
            "UPDATE history SET status = ?, memo = ? WHERE keyword = ? AND url = ?",
            (status, memo, keyword, url),
        )


init_history_db()


def fetch_articles(keyword, display=30):
    url = "https://openapi.naver.com/v1/search/news.json"
    headers = {
        "X-Naver-Client-Id": NAVER_CLIENT_ID,
        "X-Naver-Client-Secret": NAVER_CLIENT_SECRET,
    }
    params = {"query": keyword, "display": display, "sort": "date"}
    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()

    articles = []
    for item in response.json()["items"]:
        article_url = item["originallink"] or item["link"]
        articles.append({
            "press": get_press_name(article_url),
            "title": strip_html(item["title"]),
            "pubDate": item["pubDate"],
            "url": article_url,
        })
    return articles


def strip_html(text):
    return text.replace("<b>", "").replace("</b>", "").replace("&quot;", '"').replace("&amp;", "&")


def get_press_name(url):
    domain = urlparse(url).netloc.removeprefix("www.")
    return PRESS_NAME_MAP.get(domain, domain)


CLASSIFY_PROMPT = """다음은 '{keyword}'를 검색해서 나온 기사 제목이야.
기사 전체의 논조가 아니라, 이 기사가 '{keyword}'에 대해 긍정적인지 부정적인지 중립적인지를 판단해줘.
(예: 기사 전반은 부정적이어도 '{keyword}'는 피해자·수혜자로 언급되면 긍정/중립일 수 있음)
반드시 아래 JSON 형식으로만 답해줘. 다른 말은 붙이지 마.
{{"톤": "긍정|부정|중립"}}

제목: {title}"""


def load_tone_cache():
    if not os.path.exists(TONE_CACHE_FILE):
        return {}
    with open(TONE_CACHE_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def save_tone_cache(cache):
    with open(TONE_CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)


def classify_tone(title, keyword):
    message = claude.messages.create(
        model="claude-haiku-4-5-20251001",
        max_tokens=50,
        messages=[{"role": "user", "content": CLASSIFY_PROMPT.format(title=title, keyword=keyword)}],
    )
    raw = message.content[0].text.strip().removeprefix("```json").removeprefix("```").removesuffix("```").strip()
    return json.loads(raw)["톤"]


def attach_tones(articles, keyword):
    cache = load_tone_cache()
    changed = False
    newly_classified_urls = set()
    for article in articles:
        cache_key = f"{keyword}::{article['url']}"
        if cache_key in cache:
            article["tone"] = cache[cache_key]
        else:
            try:
                tone = classify_tone(article["title"], keyword)
                cache[cache_key] = tone
                changed = True
                newly_classified_urls.add(article["url"])
            except Exception:
                tone = "미분류"
            article["tone"] = tone
        if article["tone"] != "미분류":
            record_history(keyword, article)
    if changed:
        save_tone_cache(cache)
    return articles, newly_classified_urls


def load_alerted_urls():
    if not os.path.exists(ALERTED_FILE):
        return set()
    with open(ALERTED_FILE, "r", encoding="utf-8") as f:
        return set(line.strip() for line in f)


def mark_alerted(url):
    with open(ALERTED_FILE, "a", encoding="utf-8") as f:
        f.write(url + "\n")


def send_negative_alert(article):
    body = f"언론사: {article['press']}\n톤: {article['tone']}\n원문: {article['url']}"
    msg = MIMEText(body)
    msg["Subject"] = f"[부정 기사 알림] {article['title']}"
    msg["From"] = EMAIL_SENDER
    msg["To"] = EMAIL_RECEIVER

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(EMAIL_SENDER, EMAIL_APP_PASSWORD)
        server.send_message(msg)


def send_negative_alerts(articles, newly_classified_urls):
    alerted = load_alerted_urls()
    for article in articles:
        if (
            article["tone"] == "부정"
            and article["url"] in newly_classified_urls
            and article["url"] not in alerted
        ):
            send_negative_alert(article)
            mark_alerted(article["url"])


def build_daily_summary(target_date=None):
    target_date = target_date or date.today().isoformat()
    with sqlite3.connect(HISTORY_DB) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute(
            "SELECT keyword, press, title, tone, url FROM history WHERE pub_date = ?", (target_date,)
        ).fetchall()

    by_keyword = {}
    for r in rows:
        entry = by_keyword.setdefault(r["keyword"], {"긍정": 0, "부정": 0, "중립": 0, "negatives": []})
        if r["tone"] in entry:
            entry[r["tone"]] += 1
        if r["tone"] == "부정":
            entry["negatives"].append({"title": r["title"], "press": r["press"], "url": r["url"]})
    return target_date, by_keyword


def send_daily_summary_email(target_date=None):
    target_date, by_keyword = build_daily_summary(target_date)

    lines = [f"{target_date} 언론 모니터링 일일 요약\n"]
    if not by_keyword:
        lines.append("오늘 수집된 기사가 없습니다.")
    for keyword, stats in by_keyword.items():
        total = stats["긍정"] + stats["부정"] + stats["중립"]
        lines.append(f"■ {keyword} — 총 {total}건 (긍정 {stats['긍정']} / 부정 {stats['부정']} / 중립 {stats['중립']})")
        for neg in stats["negatives"]:
            lines.append(f"  - [부정] {neg['title']} ({neg['press']}) {neg['url']}")
        lines.append("")

    msg = MIMEText("\n".join(lines))
    msg["Subject"] = f"[일일 요약] {target_date} 언론 모니터링"
    msg["From"] = EMAIL_SENDER
    msg["To"] = EMAIL_RECEIVER

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(EMAIL_SENDER, EMAIL_APP_PASSWORD)
        server.send_message(msg)


def load_keywords():
    if not os.path.exists(KEYWORDS_FILE):
        return [DEFAULT_KEYWORD]
    with open(KEYWORDS_FILE, "r", encoding="utf-8") as f:
        keywords = [line.strip() for line in f if line.strip()]
    return keywords or [DEFAULT_KEYWORD]


def add_keyword(keyword):
    keywords = load_keywords()
    if keyword in keywords:
        return
    keywords.append(keyword)
    with open(KEYWORDS_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(keywords) + "\n")


def remove_keyword(keyword):
    keywords = [kw for kw in load_keywords() if kw != keyword]
    with open(KEYWORDS_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(keywords) + "\n" if keywords else "")


def load_saved_articles():
    if not os.path.exists(SAVED_FILE):
        return []
    with open(SAVED_FILE, "r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def save_article(article):
    saved = load_saved_articles()
    if any(a["url"] == article["url"] for a in saved):
        return
    file_exists = os.path.exists(SAVED_FILE)
    with open(SAVED_FILE, "a", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=SAVED_FIELDS)
        if not file_exists:
            writer.writeheader()
        writer.writerow(article)


@app.route("/")
def dashboard():
    keyword = request.args.get("q", "").strip()
    if keyword:
        add_keyword(keyword)
    else:
        keyword = load_keywords()[0]
    articles, newly_classified_urls = attach_tones(fetch_articles(keyword), keyword)
    send_negative_alerts(articles, newly_classified_urls)
    saved_urls = {a["url"] for a in load_saved_articles()}
    statuses = load_statuses(keyword)
    for article in articles:
        info = statuses.get(article["url"], {"status": "미확인", "memo": ""})
        article["status"] = info["status"]
        article["memo"] = info["memo"]
    return render_template_string(
        PAGE_TEMPLATE,
        articles=articles,
        keyword=keyword,
        keywords=load_keywords(),
        refresh=REFRESH_SECONDS,
        saved_urls=saved_urls,
        status_options=STATUS_OPTIONS,
    )


@app.route("/summary")
def summary():
    summaries = []
    for keyword in load_keywords():
        articles, newly_classified_urls = attach_tones(fetch_articles(keyword, display=15), keyword)
        send_negative_alerts(articles, newly_classified_urls)
        negative_articles = [a for a in articles if a["tone"] == "부정"]
        summaries.append({
            "keyword": keyword,
            "total": len(articles),
            "negative_count": len(negative_articles),
            "negative_articles": negative_articles[:3],
        })
    return render_template_string(SUMMARY_TEMPLATE, summaries=summaries, refresh=REFRESH_SECONDS)


@app.route("/stats")
def stats():
    with sqlite3.connect(HISTORY_DB) as conn:
        conn.row_factory = sqlite3.Row

        tone_rows = conn.execute(
            "SELECT keyword, tone, COUNT(*) AS cnt FROM history GROUP BY keyword, tone"
        ).fetchall()
        tone_by_keyword = {}
        for r in tone_rows:
            entry = tone_by_keyword.setdefault(r["keyword"], {"긍정": 0, "부정": 0, "중립": 0})
            if r["tone"] in entry:
                entry[r["tone"]] = r["cnt"]
        tone_by_keyword_list = []
        for keyword, counts in tone_by_keyword.items():
            total = counts["긍정"] + counts["부정"] + counts["중립"]
            row = {"keyword": keyword, "total": total, **counts}
            for tone in ["긍정", "부정", "중립"]:
                row[f"{tone}_pct"] = round(counts[tone] / total * 100, 1) if total else 0
            tone_by_keyword_list.append(row)

        volume_rows = conn.execute(
            """SELECT pub_date, COUNT(*) AS cnt FROM history
               WHERE pub_date >= date('now', '-14 days')
               GROUP BY pub_date ORDER BY pub_date"""
        ).fetchall()
        max_volume = max((r["cnt"] for r in volume_rows), default=1)
        daily_volume = [
            {"date": r["pub_date"], "count": r["cnt"], "pct": round(r["cnt"] / max_volume * 100, 1)}
            for r in volume_rows
        ]

        press_rows = conn.execute(
            """SELECT press, COUNT(*) AS cnt FROM history WHERE tone = '부정'
               GROUP BY press ORDER BY cnt DESC LIMIT 5"""
        ).fetchall()
        max_press = max((r["cnt"] for r in press_rows), default=1)
        top_negative_press = [
            {"press": r["press"], "count": r["cnt"], "pct": round(r["cnt"] / max_press * 100, 1)}
            for r in press_rows
        ]

    return render_template_string(
        STATS_TEMPLATE,
        tone_by_keyword=tone_by_keyword_list,
        daily_volume=daily_volume,
        top_negative_press=top_negative_press,
    )


@app.route("/remove-keyword", methods=["POST"])
def remove_keyword_route():
    remove_keyword(request.form.get("keyword", ""))
    return redirect(url_for("dashboard"))


@app.route("/update-status", methods=["POST"])
def update_status_route():
    keyword = request.form.get("q", DEFAULT_KEYWORD)
    url = request.form.get("url", "")
    status = request.form.get("status", "미확인")
    memo = request.form.get("memo", "")
    update_status(keyword, url, status, memo)
    return redirect(url_for("dashboard", q=keyword))


@app.route("/save", methods=["POST"])
def save():
    article = {field: request.form.get(field, "") for field in SAVED_FIELDS}
    save_article(article)
    return redirect(url_for("dashboard", q=request.form.get("q", DEFAULT_KEYWORD)))


@app.route("/saved")
def saved():
    articles = load_saved_articles()
    return render_template_string(SAVED_TEMPLATE, articles=articles)


@app.route("/saved/export")
def export_saved():
    articles = load_saved_articles()
    wb = Workbook()
    ws = wb.active
    ws.title = "저장한 기사"
    ws.append(["언론사", "제목", "톤", "발행일", "원문URL"])
    for a in articles:
        ws.append([a["press"], a["title"], a.get("tone", ""), a["pubDate"], a["url"]])

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return send_file(
        buffer,
        as_attachment=True,
        download_name="저장한_기사.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/send-daily-summary")
def send_daily_summary_route():
    send_daily_summary_email()
    return "요약 메일을 발송했습니다. <a href='/'>돌아가기</a>"


def _is_flask_debug_reloader_parent():
    return (
        "gunicorn" not in sys.argv[0]
        and os.environ.get("WERKZEUG_RUN_MAIN") is None
        and os.environ.get("FLASK_DEBUG", "true").lower() == "true"
    )


if not _is_flask_debug_reloader_parent():
    scheduler = BackgroundScheduler()
    scheduler.add_job(send_daily_summary_email, "cron", hour=9, minute=0)
    scheduler.start()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_DEBUG", "true").lower() == "true"
    app.run(host="0.0.0.0", port=port, debug=debug)
