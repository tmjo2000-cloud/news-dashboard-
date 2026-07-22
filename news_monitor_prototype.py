"""
언론기사 실시간 모니터링 프로토타입 골격 코드.
네이버 검색 API로 기사를 수집하고, AI로 톤(긍정/부정/중립/복합)을 분류합니다.
실행 전 NAVER_CLIENT_ID / NAVER_CLIENT_SECRET을 채워 넣어야 합니다.
"""

import json
import time
import smtplib
from email.mime.text import MIMEText
import requests
import anthropic
from config import (
    NAVER_CLIENT_ID,
    NAVER_CLIENT_SECRET,
    SMTP_SERVER,
    SMTP_PORT,
    EMAIL_SENDER,
    EMAIL_APP_PASSWORD,
    EMAIL_RECEIVER,
    ANTHROPIC_API_KEY,
)

claude = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

KEYWORDS = ["[회사명]"]  # 모니터링할 키워드 목록
SEEN_URLS_FILE = "seen_urls.txt"  # 이미 확인한 기사 URL 기록 파일
COLLECT_INTERVAL_SECONDS = 10 * 60  # 수집 주기: 10분


def search_news(keyword, display=20):
    url = "https://openapi.naver.com/v1/search/news.json"
    headers = {
        "X-Naver-Client-Id": NAVER_CLIENT_ID,
        "X-Naver-Client-Secret": NAVER_CLIENT_SECRET,
    }
    params = {"query": keyword, "display": display, "sort": "date"}
    response = requests.get(url, headers=headers, params=params)
    response.raise_for_status()
    return response.json()["items"]


def load_seen_urls():
    try:
        with open(SEEN_URLS_FILE, "r", encoding="utf-8") as f:
            return set(line.strip() for line in f)
    except FileNotFoundError:
        return set()


def save_seen_url(url):
    with open(SEEN_URLS_FILE, "a", encoding="utf-8") as f:
        f.write(url + "\n")


CLASSIFY_PROMPT = """다음 기사 제목과 요약을 보고 톤을 긍정/부정/중립/복합 중 하나로 분류하고, 한 줄로 요약해줘.
복합인 경우 요약에 긍정 요소와 부정 요소를 각각 한 줄씩 적어줘.
반드시 아래 JSON 형식으로만 답해줘. 다른 말은 붙이지 마.
{{"톤": "긍정|부정|중립|복합", "요약": "..."}}

제목: {title}
요약: {description}"""


def classify_tone(title, description):
    message = claude.messages.create(
        model="claude-sonnet-5",
        max_tokens=300,
        messages=[{
            "role": "user",
            "content": CLASSIFY_PROMPT.format(title=title, description=description),
        }],
    )
    result = json.loads(message.content[0].text)
    return result["톤"], result["요약"]


def send_alert_email(title, tone, summary, url):
    body = f"톤: {tone}\n요약: {summary}\n원문: {url}"
    msg = MIMEText(body)
    msg["Subject"] = f"[부정/복합 기사 알림] {title}"
    msg["From"] = EMAIL_SENDER
    msg["To"] = EMAIL_RECEIVER

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(EMAIL_SENDER, EMAIL_APP_PASSWORD)
        server.send_message(msg)


def run_once():
    seen = load_seen_urls()
    rows = []
    for keyword in KEYWORDS:
        for item in search_news(keyword):
            article_url = item["originallink"] or item["link"]
            if article_url in seen:
                continue
            tone, summary = classify_tone(item["title"], item["description"])
            rows.append({
                "언론사": item["link"],
                "제목": item["title"],
                "URL": article_url,
                "톤": tone,
                "요약": summary,
            })
            save_seen_url(article_url)

    for row in rows:
        print(row)
        if row["톤"] in ("부정", "복합"):
            send_alert_email(row["제목"], row["톤"], row["요약"], row["URL"])


def run_forever():
    while True:
        run_once()
        time.sleep(COLLECT_INTERVAL_SECONDS)


if __name__ == "__main__":
    run_forever()
