# UGC Competitor Scraper

Аналіз конкурентів для Instagram + YouTube: метрики, хуки, outlier score, транскрипти.

## Можливості

- **Instagram** (Apify): пости + рілси, caption, хештеги, транскрипти рілсів
- **YouTube** (Data API v3): пошук каналу за IG username, відео, публічні auto-captions
- Звіти: CSV, Excel (6+ листів), Markdown

## Швидкий старт

```bash
pip install apify-client pandas openpyxl python-dateutil youtube-transcript-api
cp .env.example .env   # Windows: copy .env.example .env
```

Заповни `.env`:
- `APIFY_TOKEN` — для Instagram ([Apify](https://console.apify.com/account/integrations))
- `YOUTUBE_API_KEY` — для YouTube ([Google Cloud](https://console.cloud.google.com/) → YouTube Data API v3)

```bash
python competitor_scraper.py   # повний аналіз IG + YouTube
python run_test.py             # тест: 5 постів + 5 відео @opulcess
python competitor_scraper.py posts.json reels.json   # офлайн IG (без Apify API)
```

## Документація

- [HOW_TO_RUN.md](HOW_TO_RUN.md) — 3 шляхи запуску (офлайн IG, автомат, YouTube)
- [Strategy_Niche_Apify.md](Strategy_Niche_Apify.md) — ніша, аватар, медіаплан

## Вихідні файли

| Файл | Опис |
|---|---|
| `competitor_analysis.md` | Instagram звіт |
| `competitor_analysis.xlsx` | Excel: Summary, Top 20, Hook Types… |
| `youtube_analysis.md` | YouTube звіт + транскрипти |
| `youtube_analysis.xlsx` | Excel з листом Transcripts |
