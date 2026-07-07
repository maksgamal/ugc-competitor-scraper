# Як отримати competitor_analysis.md — 3 шляхи

Instagram через Apify може бути недоступний (billing, host). YouTube працює
окремо через `YOUTUBE_API_KEY` (безкоштовна квота + публічні транскрипти).

---

## ШЛЯХ A — Instagram офлайн (рекомендую зараз), 3 кроки

**1. Пости + рілси (метрики, caption, хештеги).**
Відкрий https://apify.com/apify/instagram-scraper → вкладка Input → перемкни в JSON → встав:

```json
{
  "directUrls": [
    "https://www.instagram.com/opulcess/",
    "https://www.instagram.com/thecoltonkuhn/",
    "https://www.instagram.com/yuvladi/",
    "https://www.instagram.com/contentclubbers/",
    "https://www.instagram.com/theliber/",
    "https://www.instagram.com/vacationee/",
    "https://www.instagram.com/thejadedeuro/",
    "https://www.instagram.com/elizavetasavkova/",
    "https://www.instagram.com/miko_ps/",
    "https://www.instagram.com/valeri_yutsik/"
  ],
  "resultsType": "posts",
  "resultsLimit": 60,
  "onlyPostsNewerThan": "2025-01-01",
  "addParentData": true
}
```
Start → коли SUCCEEDED → **Export → JSON** → збережи як `posts.json`.

**2. Рілси з ТРАНСКРИПТАМИ.**
Відкрий https://apify.com/apify/instagram-reel-scraper → Input (JSON):

```json
{
  "username": ["opulcess","thecoltonkuhn","yuvladi","contentclubbers","theliber","vacationee","thejadedeuro","elizavetasavkova","miko_ps","valeri_yutsik"],
  "resultsLimit": 40,
  "onlyPostsNewerThan": "2025-01-01"
}
```
Export → JSON → `reels.json`.

**3. Згенеруй MD** (без токена, без мережі):
```bash
pip install pandas openpyxl
python competitor_scraper.py posts.json reels.json
```
→ `competitor_analysis.md` (по акаунтах + кожен пост + повний транскрипт) + `competitors_raw.csv`.

> Або: просто **закинь `posts.json` + `reels.json` мені в чат** — я зроблю
> `competitor_analysis.md` офлайн і віддам готовий.

Орієнтовна вартість: 10×60 постів + 10×40 рілсів ≈ **$1.3–1.7** (free-план Apify ~$5/міс покриває).

---

## ШЛЯХ B — повний автомат Instagram (потрібен Apify)

```bash
pip install apify-client pandas openpyxl python-dateutil youtube-transcript-api
# .env: APIFY_TOKEN=...  YOUTUBE_API_KEY=...
python competitor_scraper.py
```
Скрипт скрапить IG + YouTube (якщо є ключі) і пише `.md` + `.xlsx` + `.csv`.

> Якщо Apify падає з `Too many outstanding invoices` — оплати інвойси в
> [Apify Billing](https://console.apify.com/billing) або використовуй **Шлях A**
> для Instagram. YouTube частина продовжить працювати.

---

## ШЛЯХ C — YouTube (працює без Apify)

У `.env` додай `YOUTUBE_API_KEY` (Google Cloud → YouTube Data API v3).

```bash
pip install pandas openpyxl youtube-transcript-api
python run_test.py          # тест: 5 відео @opulcess
python competitor_scraper.py  # усі 10 профілів × 20 відео + транскрипти
```

На виході: `youtube_analysis.md`, `youtube_raw.csv`, `youtube_analysis.xlsx`
(лист **Transcripts** — повні тексти).

Пошук каналу: за IG username → YouTube channel (score match).
Транскрипти: публічні auto-captions (en/uk/ru).

---

## Що буде в competitor_analysis.md

- **Топ-20 по всій ніші** (таблиця: акаунт / формат / eng / ❤ / 💬 / ▶ / хук) — банк форматів-переможців.
- На кожен @акаунт: зведення (формат-мікс, медіани, ER, топ-хуки, топ-хештеги, кращий день) + **усі пости** з датою, метриками, хуком, повним caption, хештегами і **повним транскриптом** рілсів.

`competitor_analysis_SAMPLE.md` у вкладенні — це формат на умовних (несправжніх) даних, щоб ти побачив структуру.
