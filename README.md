# 🧭 청년 자립 지원 내비게이터

2026 AI 챔피언 해커톤 출품작 (A-1)

나의 조건(나이·지역·소득·상태)을 입력하면 받을 수 있는 청년 자립 지원 정책을 맞춤 추천하는 서비스입니다.
자산형성·주거·일자리·창업·복지·문화 등 전 분야를 포괄합니다.

## 실행
```bash
pip install -r requirements.txt
streamlit run app.py
```

## 배포
Streamlit Community Cloud로 배포되었습니다.

## 신문기사 제목 생성기 (ChatGPT API)

주제를 입력하면 ChatGPT API로 신문기사 제목 5개를 생성하는 부가 기능입니다.

```bash
export OPENAI_API_KEY="sk-..."   # 환경변수로 API 키 설정
python news_headlines_server.py
```

브라우저에서 `http://localhost:5000` 접속 후 주제를 입력하면 됩니다.
API 키는 서버 환경변수(`OPENAI_API_KEY`)에서만 읽으며, 클라이언트(HTML/JS)에는 노출되지 않습니다.
