# Нова контент-ніша: стратегія, аватар, медіаплан

> Документ-супровід до `Media_Plan_Master.xlsx` (104 пости + 20 скриптів + 12 каруселей + 12 сторіз + 20 threads) і `competitor_scraper.py`.

---

## 0. Чесно про вхідні дані

Контент 11 референс-акаунтів закритий пейволом Instagram — напряму «прочитати» їхні пости я не можу. Тому логіка така: **аналіз будуєш скрапером** (`competitor_scraper.py`), а нижче — ніша й медіаплан, виведені з патерну хендлів + твоєї наявної інфраструктури (Marco Conti / Elio / Alistair). Скрапер = джерело істини; стратегія = робоча гіпотеза, яку цифри або підтвердять, або скоригують.

---

## 1. Як аналізувати профілі (Apify)

Офіційний Instagram API публічні дані не дає з 2020 — тому Apify-актори. Ціни звірені (травень 2026), pay-per-result, без логіну/кукіз:

| Актор | Ціна | Для чого |
|---|---|---|
| `apify/instagram-scraper` | $1.50 / 1k | універсал: пости + рілси + профіль (5 типів) |
| `apify/instagram-post-scraper` | $1.00 / 1k | тільки пости + метрики |
| `apify/instagram-reel-scraper` | $1.00 / 1k | **рілси + транскрипт + shares** (для аналізу хуків) |
| `apify/instagram-profile-scraper` | $1.60 / 1k | біо, фоловери |
| `apidojo/instagram-scraper` | $0.50 / 1k | швидший/дешевший |
| `sones/instagram-posts-scraper-lowcost` | $0.30 / 1k | найдешевший (HTTP-only) |
| `clockworks/tiktok-scraper` | $1.70 / 1k | TikTok тих самих авторів |

**Threads** — окремий Threads Profile Scraper, але username спільні з IG.

**Скільки коштуватиме твій аналіз:** 10 профілів × 60 постів = 600 рядків ≈ **$0.6–0.9**. Free-план Apify (~$5/міс) це покриває з запасом.

**Запуск:**
```bash
pip install apify-client pandas openpyxl python-dateutil
set APIFY_TOKEN=apify_api_xxx        # Windows: set / PowerShell: $env:APIFY_TOKEN=
python competitor_scraper.py
```
На виході: `competitors_raw.csv` + `competitor_analysis.xlsx` з трьома листами:
- **Summary** — на кожен профіль: формат-мікс (% Reel/Carousel/Image), медіанні likes/comments/views, proxy-ER, **типи хуків** (how-to / listicle / POV / secret / story), топ-хештеги, найкращий день, топ-3 пости.
- **All Posts** — усі пости, відсортовані за engagement.
- **Top 20 (whole niche)** — що реально залітає в ніші незалежно від автора. Це твій банк перевірених форматів.

**Що шукати в даних (як читати):**
1. У **Top 20** дивись `first_line` + `format` → це готові хук-шаблони, бери й адаптуй.
2. У **Summary** порівняй `eng_rate_%` vs `posts_per_week` — підтверджуєш свій інсайт з @maksgamal: вищий обсяг ≠ вищий reach. Знаходиш «золоту» частоту ніші.
3. `top_hook_types` по всіх профілях → які хуки домінують. Дублюєш переможців.
4. `format_%` → яке співвідношення рілсів/каруселей дає engagement. Підлаштовуєш план.

---

## 2. Ніша: рекомендація

Хендли референсів кластеризуються навколо **aspirational European / quiet-luxury lifestyle + faceless/avatar-естетика + контент-освіта** (`opulcess`, `thejadedeuro`, `vacationee`, `theliber` — естетика; `contentclubbers`, `thecoltonkuhn` — «як це будувати й монетизувати»; іменні акаунти — UGC/персональний бренд).

Це майже ідеально лягає на те, що в тебе **вже побудовано** (Marco Conti: «La Bella Figura», «Hidden Italy», Secret Map на Google My Maps, лід-магніти за коментарями через `build_brochures.py`).

### Три варіанти (обирай головного)

| # | Концепт | Аватар | Плюси | Мінуси |
|---|---|---|---|---|
| **A ⭐ (рекомендую)** | Aspirational European lifestyle + soft self-improvement для жінок | **Жіночий AI-аватар** (Franco-Italian, ~30, живе між Como / Парижем / Лісабоном) | величезна Tier-1 жіноча аудиторія, найвищі saves/shares, пряме перевикористання Marco-IP, ідеально під твій пайплайн (Nano Banana + Kling Avatar + ElevenLabs) | конкурентна ніша → виграєш якістю/системністю |
| B | «Jaded Euro» culture-commentary + гумор | Чоловічий або жіночий аватар, dry wit | віральність на «US hustle vs EU life», легко робити, дешево | слабша пряма монетизація, менше saves |
| C | Build-in-public / «як я будую AI-аватарів» | **Ти сам** | автентичність, продаєш свій метод | це вже @maksgamal — не плоди дубль |

> Варіант **C ти вже закриваєш** особистим брендом @maksgamal. Тому новий акаунт = **A** (а «jaded euro» з варіанта B вшитий окремою рубрикою в план для віральності).

### Чому A
- **Візуал-first** — твій пайплайн (Nano Banana Pro стіли + Kling Avatar відео + ElevenLabs голос + ffmpeg + PostBridge) дає саме те, що ця ніша споживає.
- **Tier-1 англомовна аудиторія** — твоя ціль; жіноча lifestyle-ніша = найбільший обсяг + найвищий save/share-rate.
- **Монетизація з коробки** — PDF-гайди, Notion, Google My Maps, лід-магніти за ключовими словами в коментах. Усе вже є в твоєму стеку.
- **Перевикористання IP** — «La Bella Figura», «Hidden Italy», Secret Map просто перешиваються під жіночу персону.

---

## 3. Персона аватара (робочий бриф)

| Параметр | Значення |
|---|---|
| Робоче ім'я | *Aurélie* (перейменуй) |
| Вік / типаж | ~30–34, Franco-Italian, «elevated everyday», не «багатий інфлюенсер» |
| Локації | Lake Como · Paris · Lisbon (ротація сезонно) |
| Тон голосу | теплий, дотепний, трохи «jaded», ніколи не «girlboss» |
| Візуальний код | linen, нейтральна палітра, плівкове зерно, золота година, нуль логотипів |
| ElevenLabs | один стабільний голос, темп повільний, легкий європейський акцент |
| Kling Avatar | 6–8 кліпів на рілс, slow zoom, без різких рухів |
| Nano Banana Pro | стіли для каруселей + lookbook (capsule, films, towns) |
| Підпис у профілі | «slow european living · la bella figura · free guides ↓» |

**Дисклеймер:** додай у біо/перші сторіз позначку «AI-assisted / digital persona» — і для довіри, і під майбутні правила платформ щодо синтетичного контенту.

---

## 4. Контент-архітектура (8 рубрик)

| Рубрика | Роль у воронці | Формат-ядро |
|---|---|---|
| 🎬 POV / A Day In | reach (top) | Reel |
| 🌱 Becoming Her | saves | Reel / Carousel |
| 🇮🇹 La Bella Figura | shares | Reel |
| 👗 Quiet Luxury Style | saves + продукт | Carousel / Reel |
| 🍷 Romanticize Your Life | relatability | Reel |
| 📚 The Edit / Lists | saves + My Maps | Carousel |
| 😌 Jaded Euro | comments/shares | Reel / Threads |
| 💌 Lead Magnet / Sell | конверсія | Reel / Threads |

**Каденс (90 днів):** ~8 одиниць/тиждень у стрічці = 3–4 Reel (крос на TikTok+Shorts) + 1–2 Carousel + 1–2 Threads, плюс щоденні сторіз із 12 шаблонів. Усе розписано в `Media Plan` (104 рядки) з тижнями W1–W13.

---

## 5. Механіка росту

1. **Comment-keyword → DM** (твій `build_brochures.py`): SUMMER, ELEGANCE, SLOW, MAP, CAPSULE, SOFT, HOME, RESET, BOOKS, FILMS, ITALY, HER. Кожен тригерить свій лід-магніт. ManyChat/власний вебхук на IG + дублюй у TikTok.
2. **Лінки — не в тілі поста** (твій інсайт з @maksgamal: X/IG душать лінки). Тільки «коментуй слово» + лінк у DM/біо.
3. **Reply-driven growth** (теж твій інсайт): 20–30 осмислених відповідей/день у топ-акаунтах ніші. Напівавтоматизуй ( те, що ти скоупив для PostRoutine: Reply Discovery / Voice Rewriter).
4. **1 формат-переможець → 3 платформи**: Reel = IG + TikTok + Shorts; Carousel = IG + TikTok photo; теза = Threads + IG note. Планувальник — PostBridge.
5. **Тест-перш-ніж-масштаб**: спочатку 2 тижні, дивись saves/shares/retention у `competitor_analysis` патернах → подвоюй переможні рубрики.

---

## 6. Монетизаційна воронка

Free лід-магніт → tripwire €9 → core €29–34 → premium €97 → membership €7/міс. Повна мапа з ключовими словами й перевикористанням твого стека — на листі **Products & Monetization**. Перший реліз: **The European Summer Edit** (PDF) — найшвидший до запуску, бо це перешита Marco-механіка.

---

## 7. Перші 7 днів (план дій)

1. Запусти `competitor_scraper.py` → відкрий **Top 20**, познач 10 хуків-переможців.
2. Зафіксуй персону (ім'я, голос ElevenLabs, 1 reference-стіль у Nano Banana).
3. Згенеруй 5 рілсів зі скриптів (вкладка **Reel Scripts** №1–5) через Kling Avatar.
4. Збери **The European Summer Edit** (PDF) + 5 лід-магнітів; підключи comment-keyword → DM.
5. Постав PostBridge на W1 з `Media Plan`; став щоденні сторіз із шаблонів.
6. Запусти reply-систему (20/день) у топ-акаунтах ніші.
7. Через 14 днів — звір метрики з гіпотезою, переразподіли рубрики.
