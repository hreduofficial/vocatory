# 보카토리 스터디

화성직영어학원 보카토리(신 보카토리 1~10권) 단어 학습·자기주도 시험 사이트.

- 사이트: https://hreduofficial.github.io/vocatory/
- `index.html`: 배포되는 사이트 (단어 데이터 내장, 학원 모드 기본)
- `src/`: 원본 (`app.html` 화면·기능, `data.json` 단어 데이터, `build.py` 빌드)
- `server/Code.gs`: 결과 저장용 구글 시트 Apps Script

## Sight Words 6~10

`src/data.json` holds the Sight Words 6~10 books as volumes 11~15 (`"sw": 6..10`, 10 DAYs × 20 words each, 1,000 words not used in Sight Words 1~5). The home, Test Center, stickers and teacher screens treat them like the VOCA books, with DAY counts read from the data.
