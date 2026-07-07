"""Тестовий запуск: 5 постів/відео одного акаунта (@opulcess)."""
import json
import competitor_scraper as cs
from datetime import datetime

TEST_USER = ["opulcess"]
IG_LIMIT = 5
YT_LIMIT = 5
OUT_PREFIX = "test_"


def process_ig(df):
    df = df.copy()
    df.drop_duplicates(subset=["url"], inplace=True)
    df = cs.enrich(df)
    df.to_csv(f"{OUT_PREFIX}competitors_raw.csv", index=False, encoding="utf-8-sig")
    report = cs.analyze(df)
    cs.write_excel(df, report, path=f"{OUT_PREFIX}competitor_analysis.xlsx")
    cs.build_markdown(df, report, path=f"{OUT_PREFIX}competitor_analysis.md")
    return df


def process_yt(df, channels):
    cs._process_youtube_and_save(df, channels, prefix=OUT_PREFIX)


print(f"[{datetime.now():%H:%M:%S}] Тест Instagram: {IG_LIMIT} постів @{TEST_USER[0]}...")
ig_items = []
try:
    posts = cs.scrape_posts(TEST_USER, IG_LIMIT)
    print(f"   пости: {len(posts)} (live Apify)")
    ig_items.extend(posts)
    try:
        reels = cs.scrape_reels(TEST_USER, IG_LIMIT)
        print(f"   рілси: {len(reels)} (live Apify, з транскриптами)")
        ig_items.extend(reels)
    except Exception as e:
        print(f"   рілси пропущено: {e}")
except Exception as e:
    print(f"   live IG не вдався: {e}")
    print("   -> офлайн test_posts.json")
    with open("test_posts.json", encoding="utf-8") as f:
        ig_items = json.load(f)

ig_df = cs.normalize(ig_items)
if not ig_df.empty:
    process_ig(ig_df)
    print(f"-> {OUT_PREFIX}competitor_analysis.md")

print(f"\n[{datetime.now():%H:%M:%S}] Тест YouTube: {YT_LIMIT} відео @{TEST_USER[0]}...")
if cs.YOUTUBE_API_KEY:
    try:
        channels, videos = cs.scrape_youtube_for_profiles(TEST_USER, YT_LIMIT)
        yt_df = cs.normalize_youtube(videos)
        if not yt_df.empty:
            process_yt(yt_df, channels)
        else:
            print("   YouTube: канал/відео не знайдено")
    except Exception as e:
        print(f"   YouTube помилка: {e}")
else:
    print("   пропущено: додай YOUTUBE_API_KEY у .env")

print("\nГотово.")
