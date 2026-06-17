"""
신문기사 제목 생성기 서버
주제를 입력하면 ChatGPT API로 신문기사 제목 5개를 생성한다.
OPENAI_API_KEY 환경변수를 사용한다 (.env 또는 셸 환경변수로 설정).
"""

import json
import os
import urllib.request
import urllib.error
from pathlib import Path

from flask import Flask, jsonify, request, send_from_directory

app = Flask(__name__)

OPENAI_API_URL = "https://api.openai.com/v1/chat/completions"
MODEL = os.environ.get("OPENAI_MODEL", "gpt-4o-mini")


@app.route("/")
def index():
    return send_from_directory(Path(__file__).parent, "news_headlines.html")


@app.route("/api/headlines", methods=["POST"])
def generate_headlines():
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        return jsonify({"error": "서버에 OPENAI_API_KEY 환경변수가 설정되어 있지 않습니다."}), 500

    data = request.get_json(silent=True) or {}
    topic = (data.get("topic") or "").strip()
    if not topic:
        return jsonify({"error": "주제를 입력해주세요."}), 400

    payload = {
        "model": MODEL,
        "messages": [
            {
                "role": "system",
                "content": "너는 신문기사 제목을 짓는 기자야. 주어진 주제로 신문기사 제목 5개를 한국어로 만들어줘. "
                            "각 제목은 한 줄씩, 번호나 불릿 없이 줄바꿈으로만 구분해서 출력해.",
            },
            {"role": "user", "content": f"주제: {topic}"},
        ],
        "temperature": 0.8,
    }

    req = urllib.request.Request(
        OPENAI_API_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        },
        method="POST",
    )

    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            result = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return jsonify({"error": f"OpenAI API 오류: {e.read().decode('utf-8')}"}), 502
    except urllib.error.URLError as e:
        return jsonify({"error": f"OpenAI API 호출 실패: {e}"}), 502

    content = result["choices"][0]["message"]["content"]
    headlines = [line.strip("-• ").strip() for line in content.splitlines() if line.strip()]

    return jsonify({"headlines": headlines[:5]})


if __name__ == "__main__":
    app.run(debug=True, port=5000)
