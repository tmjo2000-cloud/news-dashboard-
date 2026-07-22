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
from email.mime.text import MIMEText
from urllib.parse import urlparse
from flask import Flask, render_template_string, request, redirect, url_for, send_file
import requests
import anthropic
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

claude = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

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
    :root { color-scheme: light; }
    body { font-family: "Segoe UI", sans-serif; margin: 0; background: #f6f7f9; color: #222; }
    header { background: #1f2937; color: #fff; padding: 20px 32px; }
    header h1 { margin: 0; font-size: 20px; }
    header p { margin: 4px 0 0; color: #cbd5e1; font-size: 13px; }
    nav { margin-top: 12px; }
    nav a { color: #93c5fd; text-decoration: none; margin-right: 16px; font-size: 13px; }
    main { padding: 24px 32px; }
    .search-box { margin-bottom: 20px; }
    .search-box input[type=text] {
      padding: 8px 12px; border: 1px solid #cbd5e1; border-radius: 6px; width: 240px; font-size: 14px;
    }
    .search-box button {
      padding: 8px 16px; border: none; border-radius: 6px; background: #2563eb; color: #fff;
      font-size: 14px; cursor: pointer;
    }
    .search-box button:hover { background: #1d4ed8; }
    table { border-collapse: collapse; width: 100%; background: #fff; border-radius: 8px; overflow: hidden;
      box-shadow: 0 1px 3px rgba(0,0,0,0.08); }
    th, td { padding: 10px 12px; text-align: left; border-bottom: 1px solid #eef0f2; font-size: 14px; }
    th { background: #f1f3f5; color: #555; font-weight: 600; }
    tr:hover { background: #f9fafb; }
    .press { color: #666; font-size: 13px; }
    .save-btn {
      padding: 5px 10px; border: 1px solid #2563eb; border-radius: 6px; background: #fff; color: #2563eb;
      font-size: 13px; cursor: pointer;
    }
    .save-btn:hover { background: #2563eb; color: #fff; }
    .save-btn.saved { border-color: #16a34a; color: #16a34a; cursor: default; }
    .count-badge {
      display: inline-block; background: #eef2ff; color: #4338ca; padding: 2px 10px; border-radius: 999px;
      font-size: 13px; margin-left: 8px;
    }
    .tabs { display: flex; gap: 6px; margin-bottom: 16px; flex-wrap: wrap; }
    .tab-item {
      display: inline-flex; align-items: center; border-radius: 999px; background: #fff;
      border: 1px solid #dde1e6; overflow: hidden;
    }
    .tab-item a {
      padding: 6px 12px; color: #444; text-decoration: none; font-size: 13px;
    }
    .tab-item a:hover { background: #eef2ff; }
    .tab-item a.active { background: #2563eb; color: #fff; }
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
      display: inline-block; padding: 8px 16px; border-radius: 6px; background: #16a34a; color: #fff;
      text-decoration: none; font-size: 14px; margin-bottom: 16px;
    }
    .export-btn:hover { background: #15803d; }
    .summary-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 16px; }
    .summary-card {
      background: #fff; border-radius: 10px; padding: 16px 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.08);
      border-left: 4px solid #d1d5db;
    }
    .summary-card.has-negative { border-left-color: #dc2626; }
    .summary-card h3 { margin: 0 0 8px; font-size: 16px; }
    .summary-card h3 a { color: #1f2937; text-decoration: none; }
    .summary-card .stats { font-size: 13px; color: #666; margin-bottom: 10px; }
    .summary-card .neg-count { color: #dc2626; font-weight: 700; }
    .summary-card ul { margin: 0; padding-left: 18px; font-size: 13px; }
    .summary-card li { margin-bottom: 4px; }
    .summary-card li a { color: #333; text-decoration: none; }
    .summary-card li a:hover { text-decoration: underline; }
    .summary-card .no-issue { color: #16a34a; font-size: 13px; }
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
    <nav><a href="/">실시간 기사</a><a href="/summary">전체 요약</a><a href="/saved">저장한 기사</a></nav>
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
      <tr><th>언론사</th><th>제목</th><th>톤</th><th>발행일</th><th>원문</th><th>저장</th></tr>
      {% for a in articles %}
      <tr>
        <td class="press">{{ a.press }}</td>
        <td>{{ a.title }}</td>
        <td><span class="tone {{ a.tone }}">{{ a.tone }}</span></td>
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
    <nav><a href="/">실시간 기사</a><a href="/summary">전체 요약</a><a href="/saved">저장한 기사</a></nav>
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
    <nav><a href="/">실시간 기사</a><a href="/summary">전체 요약</a><a href="/saved">저장한 기사</a></nav>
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
            continue
        try:
            tone = classify_tone(article["title"], keyword)
            cache[cache_key] = tone
            changed = True
            newly_classified_urls.add(article["url"])
        except Exception:
            tone = "미분류"
        article["tone"] = tone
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
    return render_template_string(
        PAGE_TEMPLATE,
        articles=articles,
        keyword=keyword,
        keywords=load_keywords(),
        refresh=REFRESH_SECONDS,
        saved_urls=saved_urls,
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


@app.route("/remove-keyword", methods=["POST"])
def remove_keyword_route():
    remove_keyword(request.form.get("keyword", ""))
    return redirect(url_for("dashboard"))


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


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_DEBUG", "true").lower() == "true"
    app.run(host="0.0.0.0", port=port, debug=debug)
