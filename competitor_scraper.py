"""
competitor_scraper.py
=====================
Скрапить пости + рілси референс-профілів через Apify і будує
конкурентний аналіз: топ-контент, engagement rate, частота, формати,
ПАТЕРНИ ХУКІВ, OUTLIER SCORE (вірусні формати), ratios, OCR каруселей.
Результат -> CSV + зведений Excel-звіт + Markdown із транскриптами.

Стек: Python (Windows ok).
Env: APIFY_TOKEN (Instagram), YOUTUBE_API_KEY (YouTube Data API v3).
Залежності:
    pip install apify-client pandas openpyxl python-dateutil youtube-transcript-api
OCR каруселей (опційно, вмикається ENABLE_CAROUSEL_OCR):
    pip install easyocr requests

Як отримати токен: apify.com -> Settings -> Integrations -> API token.
YouTube API key: console.cloud.google.com -> YouTube Data API v3 -> Credentials.

YouTube: пошук каналу + відео — через Data API v3 (безкоштовна квота).
Транскрипти — публічні auto-captions (youtube-transcript-api; офіційний
captions.download потребує OAuth і працює лише для власних відео).

ВАЖЛИВО про saves: збереження публічним скрапінгом НЕ дістаються
(їх бачить лише власник акаунта). save-worthiness рахуємо як
коментарі на 100 лайків — публічний проксі.
"""

import json
import os
import re
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from collections import Counter
from pathlib import Path

import numpy as np
import pandas as pd

try:
    from apify_client import ApifyClient
    _HAS_APIFY = True
except ImportError:
    _HAS_APIFY = False

try:
    from youtube_transcript_api import YouTubeTranscriptApi
    _HAS_YT_TRANSCRIPT = True
except ImportError:
    _HAS_YT_TRANSCRIPT = False

# ----------------------------------------------------------------------------
# 0. КОНФІГ
# ----------------------------------------------------------------------------
def _load_dotenv():
    env_path = Path(__file__).resolve().parent / ".env"
    if not env_path.is_file():
        return
    for line in env_path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        key, val = key.strip(), val.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = val


_load_dotenv()
APIFY_TOKEN = os.getenv("APIFY_TOKEN", "")
YOUTUBE_API_KEY = os.getenv("YOUTUBE_API_KEY", "")

PROFILES = [
    "opulcess", "thecoltonkuhn", "yuvladi", "contentclubbers", "theliber",
    "vacationee", "thejadedeuro", "elizavetasavkova", "miko_ps", "valeri_yutsik",
]

POSTS_PER_PROFILE = 60
ONLY_NEWER_THAN = "2025-01-01"

ENABLE_CAROUSEL_OCR = False        # True -> качає слайди й робить OCR (pip install easyocr requests)
OCR_LANGS = ["en"]                 # для кирилиці: ["en", "ru"]
OUTLIER_THRESHOLD = 3.0            # >=3x медіани акаунта = вірусний формат

POST_ACTOR = "apify/instagram-scraper"
REEL_ACTOR = "apify/instagram-reel-scraper"

ENABLE_YOUTUBE = True
YOUTUBE_VIDEOS_PER_CHANNEL = 20
YOUTUBE_TRANSCRIPT_LANGS = ["en", "uk", "ru"]
YOUTUBE_API_BASE = "https://www.googleapis.com/youtube/v3"
YOUTUBE_PUBLISHED_AFTER = ONLY_NEWER_THAN  # YYYY-MM-DD, фільтр відео


def _client():
    if not _HAS_APIFY:
        raise SystemExit("Постав: pip install apify-client (для живого скрапінгу).")
    return ApifyClient(APIFY_TOKEN)


# ----------------------------------------------------------------------------
# 1. СКРАПІНГ
# ----------------------------------------------------------------------------
def scrape_posts(usernames, limit):
    run_input = {
        "directUrls": [f"https://www.instagram.com/{u}/" for u in usernames],
        "resultsType": "posts",
        "resultsLimit": limit,
        "onlyPostsNewerThan": ONLY_NEWER_THAN,
        "addParentData": True,
    }
    run = _client().actor(POST_ACTOR).call(run_input=run_input)
    return list(_client().dataset(run["defaultDatasetId"]).iterate_items())


def scrape_reels(usernames, limit):
    run_input = {
        "username": usernames,
        "resultsLimit": limit,
        "onlyPostsNewerThan": ONLY_NEWER_THAN,
    }
    run = _client().actor(REEL_ACTOR).call(run_input=run_input)
    return list(_client().dataset(run["defaultDatasetId"]).iterate_items())


# ----------------------------------------------------------------------------
# 1b. YOUTUBE (Data API v3 + публічні транскрипти)
# ----------------------------------------------------------------------------
def _parse_iso8601_duration(iso):
    if not iso:
        return 0.0
    m = re.fullmatch(
        r"PT(?:(?P<hours>\d+)H)?(?:(?P<minutes>\d+)M)?(?:(?P<seconds>\d+)S)?",
        iso,
    )
    if not m:
        return 0.0
    g = m.groupdict()
    return int(g["hours"] or 0) * 3600 + int(g["minutes"] or 0) * 60 + int(g["seconds"] or 0)


def _yt_api(resource, params):
    if not YOUTUBE_API_KEY:
        raise ValueError("Додай YOUTUBE_API_KEY у .env")
    params = {**params, "key": YOUTUBE_API_KEY}
    url = f"{YOUTUBE_API_BASE}/{resource}?{urllib.parse.urlencode(params)}"
    try:
        with urllib.request.urlopen(url, timeout=30) as resp:
            return json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        body = e.read().decode(errors="replace")
        raise RuntimeError(f"YouTube API {resource}: {e.code} {body}") from e


def _channel_handle_match(channel_snippet, handle):
    handle = handle.lower().lstrip("@")
    custom = (channel_snippet.get("customUrl") or "").lower().lstrip("@")
    title = (channel_snippet.get("title") or "").lower()
    if custom == handle or custom.endswith(f"/{handle}"):
        return 100
    if handle in custom.split("/"):
        return 90
    if title.replace(" ", "") == handle or handle in title.lower():
        return 70
    if handle in title:
        return 50
    return 0


def search_youtube_channel(handle):
    """Шукає YouTube-канал за IG username (Data API v3 search.list)."""
    best = None
    best_score = 0
    for q in (handle, f"@{handle}"):
        data = _yt_api("search", {
            "part": "snippet",
            "type": "channel",
            "q": q,
            "maxResults": 8,
        })
        for item in data.get("items", []):
            cid = item["id"].get("channelId")
            if not cid:
                continue
            ch = _yt_api("channels", {
                "part": "snippet,contentDetails,statistics",
                "id": cid,
            }).get("items", [])
            if not ch:
                continue
            ch = ch[0]
            score = _channel_handle_match(ch["snippet"], handle)
            if score > best_score:
                best_score = score
                best = {
                    "channel_id": cid,
                    "title": ch["snippet"].get("title", ""),
                    "custom_url": ch["snippet"].get("customUrl", ""),
                    "url": f"https://www.youtube.com/channel/{cid}",
                    "subscribers": to_int(ch["statistics"].get("subscriberCount")),
                    "uploads_playlist_id": ch["contentDetails"]["relatedPlaylists"]["uploads"],
                    "match_score": score,
                }
    return best if best_score >= 50 else None


def _fetch_youtube_transcript(video_id):
    if not _HAS_YT_TRANSCRIPT:
        return "", "", False
    api = YouTubeTranscriptApi()
    langs = list(dict.fromkeys(YOUTUBE_TRANSCRIPT_LANGS + ["en"]))
    try:
        fetched = api.fetch(video_id, languages=langs)
        text = " ".join(s.text for s in fetched.snippets).strip()
        return text, fetched.language_code, fetched.is_generated
    except Exception:
        try:
            fetched = api.fetch(video_id)
            text = " ".join(s.text for s in fetched.snippets).strip()
            return text, fetched.language_code, fetched.is_generated
        except Exception:
            return "", "", False


def get_channel_videos(channel_info, limit):
    """Останні відео каналу + метрики + транскрипти."""
    playlist_id = channel_info["uploads_playlist_id"]
    published_after = f"{YOUTUBE_PUBLISHED_AFTER}T00:00:00Z"
    items = []
    page_token = None
    while len(items) < limit:
        params = {
            "part": "snippet,contentDetails",
            "playlistId": playlist_id,
            "maxResults": min(50, limit - len(items)),
        }
        if page_token:
            params["pageToken"] = page_token
        pl = _yt_api("playlistItems", params)
        batch = pl.get("items", [])
        if not batch:
            break
        for it in batch:
            pub = it["snippet"].get("publishedAt", "")
            if pub and pub < published_after:
                continue
            vid = it["contentDetails"].get("videoId") or it["snippet"]["resourceId"].get("videoId")
            if vid:
                items.append({"video_id": vid, "snippet": it["snippet"]})
            if len(items) >= limit:
                break
        page_token = pl.get("nextPageToken")
        if not page_token:
            break

    if not items:
        return []

    video_ids = [it["video_id"] for it in items]
    details = {}
    for i in range(0, len(video_ids), 50):
        chunk = ",".join(video_ids[i:i + 50])
        vd = _yt_api("videos", {"part": "snippet,statistics,contentDetails", "id": chunk})
        for v in vd.get("items", []):
            details[v["id"]] = v

    rows = []
    for it in items:
        vid = it["video_id"]
        v = details.get(vid, {})
        stats = v.get("statistics", {})
        snippet = v.get("snippet") or it["snippet"]
        duration_s = round(_parse_iso8601_duration(v.get("contentDetails", {}).get("duration")), 1)
        transcript, tr_lang, tr_auto = _fetch_youtube_transcript(vid)
        title = snippet.get("title", "")
        desc = snippet.get("description", "")
        rows.append({
            "video_id": vid,
            "title": title,
            "description": desc,
            "published_at": snippet.get("publishedAt"),
            "views": to_int(stats.get("viewCount")),
            "likes": to_int(stats.get("likeCount")),
            "comments": to_int(stats.get("commentCount")),
            "duration_s": duration_s,
            "url": f"https://www.youtube.com/watch?v={vid}",
            "transcript": transcript,
            "transcript_lang": tr_lang,
            "transcript_auto": tr_auto,
            "is_short": duration_s <= 60,
        })
    return rows


def scrape_youtube_for_profiles(handles, limit=None):
    limit = limit or YOUTUBE_VIDEOS_PER_CHANNEL
    channels = []
    all_videos = []
    for handle in handles:
        print(f"   YouTube: шукаю канал @{handle}...")
        ch = search_youtube_channel(handle)
        if not ch:
            print(f"      канал не знайдено (score < 50)")
            continue
        print(f"      -> {ch['title']} ({ch['url']}) score={ch['match_score']}")
        ch["instagram_handle"] = handle
        channels.append(ch)
        vids = get_channel_videos(ch, limit)
        print(f"      {len(vids)} відео, транскриптів: {sum(1 for v in vids if v['transcript'])}")
        for v in vids:
            v["instagram_handle"] = handle
            v["channel_id"] = ch["channel_id"]
            v["channel_title"] = ch["title"]
            v["channel_url"] = ch["url"]
            v["channel_subscribers"] = ch["subscribers"]
        all_videos.extend(vids)
    return channels, all_videos


def normalize_youtube(videos):
    rows = []
    for v in videos:
        title = v.get("title") or ""
        desc = v.get("description") or ""
        fmt = "YouTube Short" if v.get("is_short") else "YouTube Video"
        rows.append({
            "username": v.get("instagram_handle") or v.get("channel_title"),
            "followers": to_int(v.get("channel_subscribers")),
            "type": "youtube_short" if v.get("is_short") else "youtube_video",
            "url": v.get("url"),
            "timestamp": v.get("published_at"),
            "likes": to_int(v.get("likes")),
            "comments": to_int(v.get("comments")),
            "views": to_int(v.get("views")),
            "shares": 0,
            "duration_s": v.get("duration_s") or 0,
            "is_video": True,
            "slide_count": 0,
            "slides": "",
            "music_title": "",
            "music_original": None,
            "caption": desc,
            "first_line": title[:120],
            "hashtags": " ".join(re.findall(r"#\w+", desc)),
            "transcript": v.get("transcript") or "",
            "platform": "youtube",
            "video_id": v.get("video_id"),
            "channel_title": v.get("channel_title"),
            "channel_url": v.get("channel_url"),
            "transcript_lang": v.get("transcript_lang") or "",
            "transcript_auto": v.get("transcript_auto"),
        })
    df = pd.DataFrame(rows)
    if not df.empty:
        df["dt"] = pd.to_datetime(df["timestamp"], errors="coerce", utc=True)
        df["weekday"] = df["dt"].dt.day_name()
        df["hour"] = df["dt"].dt.hour
        df["format"] = df.apply(
            lambda r: "YouTube Short" if r["type"] == "youtube_short" else "YouTube Video",
            axis=1,
        )
        df["eng_total"] = df["likes"] + df["comments"] + df["shares"]
    return df


def build_youtube_markdown(df, report, channels, path="youtube_analysis.md"):
    L = []
    L.append("# YouTube — конкурентний аналіз\n")
    L.append(f"_Згенеровано {datetime.now():%Y-%m-%d %H:%M} · "
             f"{len(df)} відео · {df['username'].nunique()} акаунтів_\n")

    L.append("\n## 📺 Знайдені канали\n")
    L.append("| IG handle | YouTube канал | Підписники | URL |")
    L.append("|---|---|--:|---|")
    for ch in channels:
        L.append(
            f"| @{ch['instagram_handle']} | {ch['title']} | {_fmt_num(ch['subscribers'])} | {ch['url']} |"
        )

    L.append("\n## 🔥 Топ-20 відео (за engagement)\n")
    L.append("| # | Акаунт | Формат | Eng | ▶ | 💬 | ❤ | Транскрипт | Назва |")
    L.append("|--:|---|---|--:|--:|--:|--:|---|---|")
    top = df.sort_values("eng_total", ascending=False).head(20)
    for i, (_, r) in enumerate(top.iterrows(), 1):
        tr = "✅" if str(r.get("transcript", "")).strip() else "❌"
        title = (r.get("first_line") or "").replace("|", "/")[:50]
        L.append(
            f"| {i} | @{r['username']} | {r['format']} | {_fmt_num(r['eng_total'])} | "
            f"{_fmt_num(r['views'])} | {_fmt_num(r['comments'])} | {_fmt_num(r['likes'])} | {tr} | {title} |"
        )

    rep = report.set_index("username")
    for user, g in df.groupby("username"):
        s = rep.loc[user] if user in rep.index else None
        ch_url = g["channel_url"].iloc[0] if "channel_url" in g.columns and len(g) else ""
        L.append(f"\n---\n\n## @{user} · YouTube\n")
        if ch_url:
            L.append(f"**Канал:** {ch_url}\n")
        if s is not None:
            L.append(
                f"**Зведення:** 👥{_fmt_num(s['followers'])} · {s['posts_analyzed']} відео · "
                f"{s['posts_per_week']}/тиждень · формати: {s['format_%']} · "
                f"медіана ▶{_fmt_num(s['median_views'])} ❤{_fmt_num(s['median_likes'])} · "
                f"транскриптів: {int(g['transcript'].astype(str).str.strip().astype(bool).sum())}/{len(g)}\n"
            )
        for i, (_, r) in enumerate(g.sort_values("eng_total", ascending=False).iterrows(), 1):
            d = r["dt"].strftime("%Y-%m-%d") if pd.notna(r["dt"]) else "—"
            dur = f" · {r['duration_s']}с" if r["duration_s"] else ""
            L.append(
                f"#### {i}. [{r['format']}] {d} · ▶{_fmt_num(r['views'])} "
                f"❤{_fmt_num(r['likes'])} 💬{_fmt_num(r['comments'])}{dur}"
            )
            if r["url"]:
                L.append(f"{r['url']}")
            if r["first_line"]:
                L.append(f"**Назва / хук ({r['hook_type'] or 'n/a'}):** {r['first_line']}")
            tr = str(r.get("transcript") or "").strip()
            lang = r.get("transcript_lang") or ""
            auto = r.get("transcript_auto")
            if tr:
                tr_md = tr.replace("\n", "\n> ")
                src = f" ({lang}, {'auto' if auto else 'manual'})" if lang else ""
                L.append(f"**Транскрипт{src}:**\n> {tr_md}")
            else:
                L.append("**Транскрипт:** _(нема публічних субтитрів)_")
            if r.get("caption"):
                cap = str(r["caption"]).strip()[:500]
                if cap:
                    L.append(f"**Опис:**\n> {cap.replace(chr(10), chr(10)+'> ')}")
            L.append("")

    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(L))
    return path


def _process_youtube_and_save(df, channels, prefix=""):
    if df.empty:
        return
    df = df.copy()
    df.drop_duplicates(subset=["url"], inplace=True)
    df = enrich(df)
    p = prefix or ""
    df.to_csv(f"{p}youtube_raw.csv", index=False, encoding="utf-8-sig")
    report = analyze(df)
    report.to_csv(f"{p}youtube_summary.csv", index=False, encoding="utf-8-sig")
    path = f"{p}youtube_analysis.xlsx"
    df_x = df.copy()
    if "dt" in df_x.columns:
        df_x["dt"] = pd.to_datetime(df_x["dt"], errors="coerce").dt.tz_localize(None)
    cols = [c for c in ALL_POSTS_COLS if c in df_x.columns]
    yt_cols = cols + [c for c in ["transcript", "transcript_lang", "channel_url", "video_id"] if c in df_x.columns]
    with pd.ExcelWriter(path, engine="openpyxl") as xl:
        report.to_excel(xl, sheet_name="Summary", index=False)
        df_x[df_x["is_viral"]].sort_values("outlier_eng_x", ascending=False)[cols].to_excel(
            xl, sheet_name="Viral Outliers", index=False
        )
        df_x.sort_values("eng_total", ascending=False).head(20)[cols].to_excel(
            xl, sheet_name="Top 20", index=False
        )
        hook_breakdown(df_x).to_excel(xl, sheet_name="Hook Types", index=False)
        df_x.sort_values("eng_total", ascending=False)[yt_cols].to_excel(
            xl, sheet_name="Transcripts", index=False
        )
    build_youtube_markdown(df, report, channels, path=f"{p}youtube_analysis.md")
    print(f"-> {p}youtube_raw.csv ({len(df)} відео)")
    print(f"-> {p}youtube_analysis.xlsx / {p}youtube_analysis.md")


# ----------------------------------------------------------------------------
# 2. НОРМАЛІЗАЦІЯ
# ----------------------------------------------------------------------------
def to_int(x):
    try:
        return int(x)
    except (TypeError, ValueError):
        return 0


def _extract_slides(it):
    slides = []
    for ch in (it.get("childPosts") or []):
        u = ch.get("displayUrl") or ch.get("url") or ch.get("imageUrl")
        if u:
            slides.append(u)
    if not slides:
        for u in (it.get("images") or []):
            if u:
                slides.append(u)
    if not slides and it.get("displayUrl"):
        slides.append(it["displayUrl"])
    return slides


def _extract_music(it):
    m = it.get("musicInfo") or {}
    if isinstance(m, dict):
        title = m.get("song_name") or m.get("artist_name") or ""
        return title, m.get("uses_original_audio")
    return "", None


def normalize(items):
    rows = []
    for it in items:
        caption = it.get("caption") or it.get("text") or ""
        ts = it.get("timestamp") or it.get("takenAt") or it.get("taken_at")
        slides = _extract_slides(it)
        music_title, music_original = _extract_music(it)
        followers = to_int(
            it.get("ownerFollowersCount")
            or it.get("followersCount")
            or (it.get("owner") or {}).get("followersCount")
        )
        rows.append({
            "username": it.get("ownerUsername") or it.get("username") or it.get("ownerUserName"),
            "followers": followers,
            "type": (it.get("productType") or it.get("type") or "").lower(),
            "url": it.get("url") or it.get("postUrl"),
            "timestamp": ts,
            "likes": to_int(it.get("likesCount") or it.get("likes")),
            "comments": to_int(it.get("commentsCount") or it.get("comments")),
            "views": to_int(it.get("videoViewCount") or it.get("videoPlayCount")
                            or it.get("playCount") or it.get("views")),
            "shares": to_int(it.get("reshareCount") or it.get("shares")),
            "duration_s": round(float(it.get("videoDuration") or 0), 1),
            "is_video": bool(it.get("videoUrl") or it.get("isVideo") or "clip" in str(it.get("productType", ""))),
            "slide_count": len(slides),
            "slides": " | ".join(slides),
            "music_title": music_title,
            "music_original": music_original,
            "caption": caption,
            "first_line": (caption.strip().split("\n")[0][:120] if caption else ""),
            "hashtags": " ".join(it.get("hashtags", []) or re.findall(r"#\w+", caption)),
            "transcript": it.get("transcript") or "",
        })
    df = pd.DataFrame(rows)
    if not df.empty:
        df["dt"] = pd.to_datetime(df["timestamp"], errors="coerce", utc=True)
        df["weekday"] = df["dt"].dt.day_name()
        df["hour"] = df["dt"].dt.hour
        df["format"] = df.apply(
            lambda r: "Reel" if (r["is_video"] or r["type"] == "clips")
            else ("Carousel" if (r["type"] in ("sidecar", "carousel") or r["slide_count"] > 1) else "Image"),
            axis=1,
        )
        df["eng_total"] = df["likes"] + df["comments"] + df["shares"]
    return df


# ----------------------------------------------------------------------------
# 2b. ЗБАГАЧЕННЯ
# ----------------------------------------------------------------------------
def classify_hook(text):
    t = (text or "").lower().strip()
    if not t:
        return ""
    if re.search(r"\bpov\b", t):
        return "POV"
    if re.search(r"^\s*\d+\b|\b\d+\s+(things|ways|reasons|tips|signs|rules|steps|mistakes|habits|речей|способ|причин|порад)\b", t):
        return "Listicle/число"
    if re.search(r"\bhow to\b|\bяк \b|як зробити|як я ", t):
        return "How-to"
    if re.search(r"secret|nobody (tells|talks)|truth about|що ніхто|секрет|насправді", t):
        return "Secret/інсайд"
    if re.search(r"\byou (should|need|have to|must|shouldn'?t|stop)\b|тобі треба|перестань|почни", t):
        return "Пряма порада"
    if re.search(r"\bi (used to|spent|tried|quit|moved|started|stopped)\b|я (колись|почав|почала|кинув|переїхав|перестав)", t):
        return "Особиста історія"
    if re.search(r"everyone|nobody|most people|all of us|усі|більшість|ніхто", t):
        return "Контраст/масовість"
    if "?" in t:
        return "Питання"
    if re.search(r"\b\d+%|\b\d{3,}\b", t):
        return "Статистика/цифра"
    return "Естетика/інше"


def enrich(df):
    if df.empty:
        return df
    likes = df["likes"].replace(0, np.nan)
    followers = df["followers"].replace(0, np.nan)
    df["comments_per_100_likes"] = (df["comments"] / likes * 100).round(1)
    med_eng = df.groupby("username")["eng_total"].transform("median").replace(0, np.nan)
    df["outlier_eng_x"] = (df["eng_total"] / med_eng).round(2)
    pv = df["views"].where(df["views"] > 0)
    med_v = pv.groupby(df["username"]).transform("median")
    df["outlier_views_x"] = (df["views"] / med_v).round(2)
    df["views_per_follower"] = (df["views"] / followers).round(2)
    df["eng_per_follower_%"] = (df["eng_total"] / followers * 100).round(2)
    df["hook_type"] = (df["first_line"].fillna("") + " " + df["transcript"].fillna("")).apply(classify_hook)
    df["is_viral"] = df["outlier_eng_x"] >= OUTLIER_THRESHOLD
    return df


def ocr_carousels(df):
    df["slide_text"] = ""
    if not ENABLE_CAROUSEL_OCR:
        return df
    try:
        import requests
        import easyocr
    except ImportError:
        print("   OCR пропущено: postav `pip install easyocr requests`")
        return df
    reader = easyocr.Reader(OCR_LANGS, gpu=False)
    targets = df[(df["format"] == "Carousel") | (df["slide_count"] > 1)]
    print(f"   OCR каруселей: {len(targets)} постів...")
    for idx, r in targets.iterrows():
        urls = [s for s in str(r["slides"]).split(" | ") if s.startswith("http")]
        parts = []
        for j, u in enumerate(urls, 1):
            try:
                img = requests.get(u, timeout=30).content
                res = reader.readtext(img, detail=0, paragraph=True)
                t = " ".join(res).strip()
                if t:
                    parts.append(f"[слайд {j}] {t}")
            except Exception:
                parts.append(f"[слайд {j}] OCR-помилка")
        df.at[idx, "slide_text"] = "\n".join(parts)
    return df


# ----------------------------------------------------------------------------
# 3. АНАЛІЗ
# ----------------------------------------------------------------------------
def analyze(df):
    out = {}
    for user, g in df.groupby("username"):
        g = g.copy()
        posts = len(g)
        span_days = max((g["dt"].max() - g["dt"].min()).days, 1) if g["dt"].notna().any() else 1
        per_week = round(posts / span_days * 7, 1)
        fmt = g["format"].value_counts(normalize=True).mul(100).round(0).to_dict()
        med_likes = int(g["likes"].median())
        med_comments = int(g["comments"].median())
        med_views = int(g[g["views"] > 0]["views"].median()) if (g["views"] > 0).any() else 0
        er = round((med_likes + med_comments) / med_views * 100, 1) if med_views else None
        followers = int(g["followers"].max()) if g["followers"].max() else 0
        med_cpl_raw = g["comments_per_100_likes"].median(skipna=True)
        med_cpl = round(float(med_cpl_raw), 1) if pd.notna(med_cpl_raw) else None
        viral = int(g["is_viral"].sum())
        viral_share = round(viral / posts * 100, 0) if posts else 0
        ht = g["hook_type"].replace("", pd.NA).mode()
        top_ht = ht.iat[0] if not ht.empty else ""
        caro = g[g["format"] == "Carousel"]
        avg_slides = round(caro["slide_count"].mean(), 1) if len(caro) else 0
        known = g["music_original"].dropna()
        trending_share = round((known == False).mean() * 100, 0) if len(known) else None
        tags = Counter(re.findall(r"#\w+", " ".join(g["hashtags"].fillna("")).lower()))
        top_tags = ", ".join(t for t, _ in tags.most_common(8))
        top3 = g.sort_values("eng_total", ascending=False).head(3)
        top_urls = " | ".join(top3["url"].fillna("").tolist())
        top_lines = " || ".join(top3["first_line"].fillna("").tolist())

        out[user] = {
            "followers": followers,
            "posts_analyzed": posts,
            "posts_per_week": per_week,
            "format_%": "; ".join(f"{k}:{int(v)}%" for k, v in fmt.items()),
            "median_likes": med_likes,
            "median_comments": med_comments,
            "median_views": med_views,
            "eng_rate_%": er,
            "comments_per_100_likes": med_cpl,
            "viral_posts_3x": viral,
            "viral_share_%": viral_share,
            "top_hook_type": top_ht,
            "avg_carousel_slides": avg_slides,
            "trending_sound_%": trending_share,
            "top_hashtags": top_tags,
            "best_posting_weekday": g["weekday"].mode().iat[0] if not g["weekday"].mode().empty else "",
            "top3_first_lines": top_lines,
            "top3_urls": top_urls,
        }
    return pd.DataFrame(out).T.reset_index().rename(columns={"index": "username"})


def hook_breakdown(df):
    g = df[df["hook_type"] != ""].groupby("hook_type")
    tbl = g.agg(
        posts=("hook_type", "size"),
        median_eng=("eng_total", "median"),
        median_outlier_x=("outlier_eng_x", "median"),
        viral_posts=("is_viral", "sum"),
    ).reset_index().sort_values("median_outlier_x", ascending=False)
    return tbl


# ----------------------------------------------------------------------------
# 3b. MARKDOWN
# ----------------------------------------------------------------------------
def _fmt_num(n):
    n = int(n or 0)
    if n >= 1_000_000:
        return f"{n/1_000_000:.1f}M"
    if n >= 1_000:
        return f"{n/1_000:.1f}k"
    return str(n)


def build_markdown(df, report, path="competitor_analysis.md"):
    L = []
    L.append("# Конкурентний аналіз — Instagram / Reels\n")
    L.append(f"_Згенеровано {datetime.now():%Y-%m-%d %H:%M} · "
             f"{len(df)} постів · {df['username'].nunique()} акаунтів_\n")

    L.append("\n## 🚀 Вірусні аутлаєри (>=3x медіани акаунта) — копіюй першими\n")
    L.append("| # | Акаунт | Формат | Outlier | Хук-тип | Eng | ▶ | Перший рядок |")
    L.append("|--:|---|---|--:|---|--:|--:|---|")
    vir = df[df["is_viral"]].sort_values("outlier_eng_x", ascending=False).head(25)
    for i, (_, r) in enumerate(vir.iterrows(), 1):
        fl = (r["first_line"] or "").replace("|", "/")[:70]
        L.append(f"| {i} | @{r['username']} | {r['format']} | {r['outlier_eng_x']}x | "
                 f"{r['hook_type']} | {_fmt_num(r['eng_total'])} | {_fmt_num(r['views'])} | {fl} |")

    L.append("\n## 🔥 Топ-20 по всій ніші (за engagement)\n")
    L.append("| # | Акаунт | Формат | Eng | ❤ | 💬 | ▶ | c/100❤ | Перший рядок |")
    L.append("|--:|---|---|--:|--:|--:|--:|--:|---|")
    top = df.sort_values("eng_total", ascending=False).head(20)
    for i, (_, r) in enumerate(top.iterrows(), 1):
        fl = (r["first_line"] or "").replace("|", "/")[:70]
        L.append(f"| {i} | @{r['username']} | {r['format']} | {_fmt_num(r['eng_total'])} | "
                 f"{_fmt_num(r['likes'])} | {_fmt_num(r['comments'])} | {_fmt_num(r['views'])} | "
                 f"{r['comments_per_100_likes']} | {fl} |")

    hb = hook_breakdown(df)
    L.append("\n## 🪝 Які типи хуків працюють у ніші\n")
    L.append("| Тип хука | Постів | Медіана Eng | Медіана Outlier | Вірусних |")
    L.append("|---|--:|--:|--:|--:|")
    for _, r in hb.iterrows():
        L.append(f"| {r['hook_type']} | {int(r['posts'])} | {_fmt_num(r['median_eng'])} | "
                 f"{r['median_outlier_x']}x | {int(r['viral_posts'])} |")

    rep = report.set_index("username")
    for user, g in df.groupby("username"):
        s = rep.loc[user] if user in rep.index else None
        L.append(f"\n---\n\n## @{user}\n")
        if s is not None:
            L.append(
                f"**Зведення:** 👥{_fmt_num(s['followers'])} · {s['posts_analyzed']} постів · "
                f"{s['posts_per_week']}/тиждень · формати: {s['format_%']} · "
                f"медіана ❤{_fmt_num(s['median_likes'])} 💬{_fmt_num(s['median_comments'])} "
                f"▶{_fmt_num(s['median_views'])} · ER≈{s['eng_rate_%']}% · "
                f"вірусних: {s['viral_posts_3x']} ({s['viral_share_%']}%) · "
                f"кращий день: {s['best_posting_weekday']}\n")
            L.append(f"**Домінантний хук:** {s['top_hook_type'] or '—'} · "
                     f"коментарів/100❤: {s['comments_per_100_likes']} · "
                     f"сер. слайдів у каруселі: {s['avg_carousel_slides']}  ")
            L.append(f"**Топ-хештеги:** {s['top_hashtags'] or '—'}\n")
        L.append("### Пости\n")
        for i, (_, r) in enumerate(g.iterrows(), 1):
            d = r["dt"].strftime("%Y-%m-%d") if pd.notna(r["dt"]) else "—"
            ox = f" · 🔥{r['outlier_eng_x']}x" if pd.notna(r["outlier_eng_x"]) and r["outlier_eng_x"] >= 2 else ""
            dur = f" · {r['duration_s']}с" if r["duration_s"] else ""
            L.append(f"#### {i}. [{r['format']}] {d} · ❤{_fmt_num(r['likes'])} "
                     f"💬{_fmt_num(r['comments'])} ▶{_fmt_num(r['views'])} ↗{_fmt_num(r['shares'])}{dur}{ox}")
            if r["url"]:
                L.append(f"{r['url']}")
            if r["first_line"]:
                L.append(f"**Хук ({r['hook_type'] or 'n/a'}):** {r['first_line']}")
            if r["caption"]:
                cap = str(r["caption"]).strip().replace("\n", "\n> ")
                L.append(f"**Caption:**\n> {cap}")
            if r["hashtags"]:
                L.append(f"**Хештеги:** {r['hashtags']}")
            if r["format"] == "Carousel":
                st = str(r.get("slide_text") or "").strip()
                if st:
                    st = st.replace("\n", "\n> ")
                    L.append(f"**Текст слайдів (OCR):**\n> {st}")
                else:
                    L.append(f"**Слайдів:** {r['slide_count']} _(OCR вимкнено — увімкни ENABLE_CAROUSEL_OCR)_")
            tr = str(r["transcript"]).strip()
            if tr:
                tr = tr.replace("\n", "\n> ")
                L.append(f"**Транскрипт:**\n> {tr}")
            elif r["format"] == "Reel":
                L.append("**Транскрипт:** _(нема — актор без транскрипту)_")
            L.append("")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(L))
    return path


ALL_POSTS_COLS = [
    "username", "format", "dt", "likes", "comments", "views", "shares",
    "eng_total", "outlier_eng_x", "outlier_views_x", "comments_per_100_likes",
    "views_per_follower", "eng_per_follower_%", "duration_s", "slide_count",
    "hook_type", "first_line", "music_title", "hashtags", "url",
]


def write_excel(df, report, path="competitor_analysis.xlsx"):
    df = df.copy()
    if "dt" in df.columns:                       # Excel не вміє tz-aware дати
        df["dt"] = pd.to_datetime(df["dt"], errors="coerce").dt.tz_localize(None)
    cols = [c for c in ALL_POSTS_COLS if c in df.columns]
    caro_cols = [c for c in ["username", "slide_count", "outlier_eng_x", "eng_total",
                             "first_line", "slide_text", "url"] if c in df.columns]
    carousels = df[df["format"] == "Carousel"][caro_cols].sort_values("eng_total", ascending=False)
    with pd.ExcelWriter(path, engine="openpyxl") as xl:
        report.to_excel(xl, sheet_name="Summary", index=False)
        df[df["is_viral"]].sort_values("outlier_eng_x", ascending=False)[cols] \
          .to_excel(xl, sheet_name="Viral Outliers", index=False)
        df.sort_values("eng_total", ascending=False).head(20)[cols] \
          .to_excel(xl, sheet_name="Top 20 (niche)", index=False)
        hook_breakdown(df).to_excel(xl, sheet_name="Hook Types", index=False)
        carousels.to_excel(xl, sheet_name="Carousels", index=False)
        df.sort_values(["username", "eng_total"], ascending=[True, False])[cols] \
          .to_excel(xl, sheet_name="All Posts", index=False)
    return path


def _process_and_save(df):
    df.drop_duplicates(subset=["url"], inplace=True)
    df = enrich(df)
    df = ocr_carousels(df)
    df.to_csv("competitors_raw.csv", index=False, encoding="utf-8-sig")
    report = analyze(df)
    write_excel(df, report)
    build_markdown(df, report)
    print(f"-> competitors_raw.csv ({len(df)} рядків)")
    print("-> competitor_analysis.xlsx (Summary / Viral Outliers / Top 20 / Hook Types / Carousels / All Posts)")
    print("-> competitor_analysis.md (по акаунтах + постах + транскрипти + OCR)")


def main():
    posts, reels = [], []

    if APIFY_TOKEN:
        print(f"[{datetime.now():%H:%M:%S}] Скрапимо пости...")
        try:
            posts = scrape_posts(PROFILES, POSTS_PER_PROFILE)
            print(f"   зібрано {len(posts)} постів")
        except Exception as e:
            print(f"   пости пропущено: {e}")
        print(f"[{datetime.now():%H:%M:%S}] Скрапимо рілси...")
        try:
            reels = scrape_reels(PROFILES, POSTS_PER_PROFILE)
            print(f"   зібрано {len(reels)} рілсів")
        except Exception as e:
            print(f"   рілси пропущено: {e}")
    else:
        print("   Instagram пропущено: нема APIFY_TOKEN у .env")

    df = normalize(posts + reels)
    if not df.empty:
        _process_and_save(df)
    elif APIFY_TOKEN:
        print("   Instagram: порожньо (перевір username / Apify billing / токен).")
        print("   -> Variant A (HOW_TO_RUN): eksportuj posts.json + reels.json z Apify Console")
        print("     python competitor_scraper.py posts.json reels.json")

    if ENABLE_YOUTUBE and YOUTUBE_API_KEY:
        print(f"[{datetime.now():%H:%M:%S}] YouTube: пошук каналів + транскрипти...")
        try:
            channels, videos = scrape_youtube_for_profiles(PROFILES, YOUTUBE_VIDEOS_PER_CHANNEL)
            yt_df = normalize_youtube(videos)
            if not yt_df.empty:
                _process_youtube_and_save(yt_df, channels)
            else:
                print("   YouTube: канали/відео не знайдено")
        except Exception as e:
            print(f"   YouTube пропущено: {e}")
    elif ENABLE_YOUTUBE:
        print("   YouTube пропущено: додай YOUTUBE_API_KEY у .env")
    print("Готово.")


def from_dataset(*paths):
    """OFFLINE: python competitor_scraper.py posts.json [reels.json]"""
    import json
    items = []
    for p in paths:
        if p.endswith(".csv"):
            items += pd.read_csv(p).to_dict("records")
        else:
            with open(p, encoding="utf-8") as f:
                items += json.load(f)
    df = normalize(items)
    if df.empty:
        raise SystemExit("Порожньо у датасеті.")
    _process_and_save(df)


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1:
        from_dataset(*sys.argv[1:])
    else:
        main()
