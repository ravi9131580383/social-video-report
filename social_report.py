#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Social Video Report  (100% free, offline)
-----------------------------------------
1. Downloads videos of a YouTube / Instagram / Facebook account into your folder
2. Converts what is spoken in each video to text (Whisper, runs on your PC)
3. Writes a report for every video (topic, full description, key points)  (Ollama, runs on your PC)
4. Builds one overall summary of the whole account  ->  Excel + HTML report

Run:  python social_report.py            (asks everything step by step)
      python social_report.py --help     (all options)
"""
import argparse
import os
import json
import re
import shutil
import subprocess
import sys
import time
from collections import Counter
from datetime import datetime
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

VIDEO_EXT = {".mp4", ".mkv", ".webm", ".mov", ".m4v"}
OLLAMA_URL = "http://127.0.0.1:11434"
DEFAULT_LLM = "gemma3:4b"
CHUNK_CHARS = 7000      # long transcripts are summarised in pieces of this size
BATCH_SIZE = 25         # videos per batch for the final account summary


def free_gb(path) -> float:
    p = Path(path)
    while not p.exists() and p != p.parent:
        p = p.parent
    try:
        return shutil.disk_usage(p).free / 1e9
    except OSError:
        return 999.0


DISK_FULL_MSG = """
!!! {drive} ड्राइव में जगह लगभग ख़त्म ({free:.1f} GB बची) — डाउनलोड रोक दिया गया।
    उपाय: (1) उस ड्राइव से कुछ फ़ाइलें हटाएँ, या
          (2) दोबारा चलाते समय दूसरी ड्राइव का फ़ोल्डर दें, या
          (3) "रिपोर्ट के बाद वीडियो हटाएँ?" वाले सवाल पर y दबाएँ (--delete-videos)।
"""


FIREFOX_LIKE = {"firefox": [r"Mozilla\Firefox\Profiles"], "zen": [r"zen\Profiles"],
                "floorp": [r"Floorp\Profiles"], "librewolf": [r"librewolf\Profiles"],
                "waterfox": [r"Waterfox\Profiles"]}


def find_browser_profile(browser: str):
    """Folder of the most recently used Firefox-type profile (normal, Microsoft Store, etc.)."""
    if browser not in FIREFOX_LIKE:
        return None
    appdata = Path(os.environ.get("APPDATA", Path.home() / "AppData/Roaming"))
    local = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData/Local"))
    roots = [appdata / sub for sub in FIREFOX_LIKE[browser]]
    if browser == "firefox":   # Microsoft Store version keeps profiles somewhere else
        roots += [p / "LocalCache/Roaming/Mozilla/Firefox/Profiles"
                  for p in (local / "Packages").glob("Mozilla.Firefox*")]
        roots += [Path.home() / "scoop/persist/firefox/profile"]
    found = []
    for r in roots:
        if r.exists():
            found += [c for c in r.rglob("cookies.sqlite")]
    if not found:
        return None
    return max(found, key=lambda c: c.stat().st_mtime).parent


def browser_cookie_spec(cfg):
    """(browser, profile_dir) – profile_dir is None if not found."""
    prof = find_browser_profile(cfg.browser)
    if cfg.browser in FIREFOX_LIKE and prof is None:
        say("\n!!! Firefox का लॉगिन (cookies) इस कंप्यूटर पर नहीं मिला।")
        say("    क्या Firefox में Instagram/Facebook पर लॉगिन किया है? अगर हाँ, तो README में")
        say("    'cookies.txt' वाला तरीका अपनाएँ और टूल में उस फ़ाइल का पाथ दें।\n")
    return cfg.browser, prof


def say(msg=""):
    print(msg, flush=True)


# --------------------------------------------------------------------------- #
#  Helpers
# --------------------------------------------------------------------------- #
def detect_platform(url: str) -> str:
    u = url.lower()
    if Path(url).is_file():
        return "links"
    if "youtube.com" in u or "youtu.be" in u:
        return "youtube"
    if "instagram.com" in u:
        return "instagram"
    if "facebook.com" in u or "fb.watch" in u:
        return "facebook"
    return "other"


def account_slug(url: str, platform: str) -> str:
    if platform == "links":
        return Path(url).stem
    m = None
    if platform == "youtube":
        m = re.search(r"youtube\.com/(?:@|c/|channel/|user/)([^/?#]+)", url)
    elif platform in ("instagram", "facebook"):
        m = re.search(r"\.com/([^/?#]+)", url)
    name = m.group(1) if m else "account"
    name = re.sub(r"[^\w.-]+", "_", name).strip("_") or "account"
    return f"{platform}_{name}"


def fmt_duration(sec):
    try:
        sec = int(float(sec))
    except (TypeError, ValueError):
        return ""
    h, rem = divmod(sec, 3600)
    m, s = divmod(rem, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m}:{s:02d}"


def parse_json(text: str) -> dict:
    try:
        return json.loads(text)
    except Exception:
        m = re.search(r"\{.*\}", text or "", re.S)
        if m:
            try:
                return json.loads(m.group(0))
            except Exception:
                pass
    return {}


# --------------------------------------------------------------------------- #
#  STEP 1 – Download
# --------------------------------------------------------------------------- #
def ytdlp_options(dest: Path, cfg, archive: Path) -> dict:
    has_ffmpeg = shutil.which("ffmpeg") is not None
    opts = {
        "outtmpl": str(dest / "%(upload_date>%Y-%m-%d)s_%(id)s.%(ext)s"),
        "format": ("bv*[height<=720]+ba/b[height<=720]/b" if has_ffmpeg
                   else "b[ext=mp4]/b"),
        "merge_output_format": "mp4",
        "writeinfojson": True,
        "allow_playlist_files": False,
        "download_archive": str(archive),
        "ignoreerrors": True,
        "retries": 5,
        "sleep_interval": 2,
        "max_sleep_interval": 6,
        "windowsfilenames": True,
        "concurrent_fragment_downloads": 4,
        # YouTube's own captions: if present, Whisper is skipped (much faster)
        "writesubtitles": True,
        "writeautomaticsub": True,
        "subtitleslangs": ["hi", "en", "hi-orig", "en-orig"],
        "subtitlesformat": "vtt",
        "noprogress": True,
    }
    if cfg.cookies_file:
        opts["cookiefile"] = cfg.cookies_file
    elif cfg.browser:
        b, prof = cfg.browser_spec
        opts["cookiesfrombrowser"] = (b, str(prof)) if prof else (b,)
    return opts


def archived_ids(archive: Path) -> set:
    if not archive.exists():
        return set()
    return {l.split()[-1] for l in archive.read_text(encoding="utf-8", errors="ignore").splitlines()
            if l.strip()}


def list_youtube(url: str, opts: dict, limit: int, skip_ids=frozenset()) -> list:
    """Returns up to `limit` NEW video links of a channel/playlist (videos + shorts + lives)."""
    import yt_dlp
    flat = dict(opts, extract_flat="in_playlist", quiet=True, skip_download=True,
                writeinfojson=False, writesubtitles=False, writeautomaticsub=False)
    flat.pop("download_archive", None)
    found = []

    def walk(u, depth=0):
        if len(found) >= limit or depth > 3:
            return
        with yt_dlp.YoutubeDL(flat) as ydl:
            info = ydl.extract_info(u, download=False)
        if not info:
            return
        if "entries" not in info:
            found.append(info.get("webpage_url") or u)
            return
        for e in info.get("entries") or []:
            if len(found) >= limit:
                break
            if not e:
                continue
            eu = e.get("url") or e.get("webpage_url")
            if not eu:
                continue
            if e.get("_type") == "playlist" or e.get("ie_key") == "YoutubeTab":
                walk(eu, depth + 1)
            elif e.get("id") in skip_ids:
                continue                          # downloaded in an earlier run
            else:
                found.append(eu)

    walk(url)
    return found[:limit]


def count_videos(dest: Path) -> int:
    return sum(1 for p in dest.glob("*") if p.suffix.lower() in VIDEO_EXT
               and not re.search(r"\.f\d+\.\w+$", p.name) and ".part" not in p.name)


def download_with_ytdlp(urls: list, dest: Path, cfg, archive: Path, new_limit=None):
    """Downloads several videos at the same time (cfg.parallel)."""
    import threading
    import yt_dlp
    from concurrent.futures import ThreadPoolExecutor
    start = count_videos(dest)
    lock = threading.Lock()
    done = [0]

    stop = [False]

    def one(item):
        i, u = item
        if stop[0] or (new_limit and count_videos(dest) - start >= new_limit):
            return
        if free_gb(dest) < cfg.min_free_gb:
            with lock:
                if not stop[0]:
                    stop[0] = True
                    say(DISK_FULL_MSG.format(drive=Path(dest).anchor, free=free_gb(dest)))
            return
        try:
            with yt_dlp.YoutubeDL(ytdlp_options(dest, cfg, archive)) as ydl:
                ydl.download([u])
        except Exception as e:              # one bad video must not stop the rest
            say(f"   ! छोड़ दिया गया ({u}): {e}")
        with lock:
            done[0] += 1
            say(f"[डाउनलोड {done[0]}/{len(urls)}] {u}")

    workers = max(1, cfg.parallel)
    say(f"एक साथ {workers} वीडियो डाउनलोड होंगे।")
    with ThreadPoolExecutor(max_workers=workers) as pool:
        list(pool.map(one, enumerate(urls, 1)))


def download_instagram(url: str, dest: Path, cfg, archive: Path):
    if free_gb(dest) < cfg.min_free_gb:
        say(DISK_FULL_MSG.format(drive=Path(dest).anchor, free=free_gb(dest)))
        return
    m = re.search(r"instagram\.com/([^/?#]+)", url)
    user = m.group(1) if m else ""
    if user in ("reel", "reels", "p", "tv", ""):
        target = url                         # a single post/reel link
    else:
        target = f"https://www.instagram.com/{user}/reels/"
    cmd = [sys.executable, "-m", "gallery_dl",
           "--range", f"1-{count_videos(dest) + cfg.max}",
           "--write-metadata",
           "--download-archive", str(archive),
           "--filter", "extension in ('mp4', 'webm', 'mov', 'm4v')",
           "-D", str(dest),
           "-f", "{post_shortcode}_{num}.{extension}"]
    if cfg.cookies_file:
        cmd += ["--cookies", cfg.cookies_file]
    elif cfg.browser:
        b, prof = cfg.browser_spec
        cmd += ["--cookies-from-browser", f"{b}:{prof}" if prof else b]
    cmd.append(target)
    if count_videos(dest):
        say(f"{count_videos(dest)} वीडियो पहले से डाउनलोड हैं, सिर्फ़ नए लिए जाएँगे।")
    say("चल रहा है: gallery-dl " + target)
    subprocess.run(cmd)


def step_download(cfg, out: Path) -> Path:
    platform = cfg.platform
    dest = out / "videos" / platform
    dest.mkdir(parents=True, exist_ok=True)
    archive = out / f".downloaded_{platform}.txt"

    say(f"\n=== STEP 1: वीडियो डाउनलोड ({platform}) → {dest}")
    if platform == "youtube":
        opts = ytdlp_options(dest, cfg, archive)
        say("वीडियो की लिस्ट बन रही है...")
        done_ids = archived_ids(archive)
        if done_ids:
            say(f"{len(done_ids)} वीडियो पहले से डाउनलोड हैं, वो छोड़े जाएँगे।")
        urls = list_youtube(cfg.url, opts, cfg.max, done_ids)
        say(f"{len(urls)} नए वीडियो मिले।")
        download_with_ytdlp(urls, dest, cfg, archive)
    elif platform == "instagram":
        download_instagram(cfg.url, dest, cfg, out / ".downloaded_instagram.sqlite3")
    elif platform in ("facebook", "links", "other"):
        if platform == "links":
            lines = Path(cfg.url).read_text(encoding="utf-8", errors="ignore").splitlines()
            urls = [l.strip() for l in lines if l.strip().startswith("http")]
        else:
            urls = [cfg.url]
        urls = list(dict.fromkeys(urls))
        say(f"{len(urls)} लिंक मिले (पहले से डाउनलोड वाले अपने-आप छूट जाएँगे)।")
        download_with_ytdlp(urls, dest, cfg, archive, new_limit=cfg.max)
    return out / "videos"


# --------------------------------------------------------------------------- #
#  STEP 2 – Metadata + transcription
# --------------------------------------------------------------------------- #
def load_meta(video: Path) -> dict:
    for c in (video.with_suffix(".info.json"), Path(str(video) + ".json")):
        if c.exists():
            try:
                return json.loads(c.read_text(encoding="utf-8"))
            except Exception:
                pass
    return {}


def video_info(video: Path, videos_root: Path) -> dict:
    m = load_meta(video)
    try:
        platform = video.relative_to(videos_root).parts[0]
        if platform == video.name:
            platform = "local"
    except ValueError:
        platform = "local"

    desc = m.get("description") or m.get("caption") or ""
    title = m.get("title") or ""
    if not title or title.lower().startswith("video by"):
        title = (desc.strip().splitlines() or [video.stem])[0][:90]

    date = ""
    if m.get("upload_date"):
        d = str(m["upload_date"])
        date = f"{d[:4]}-{d[4:6]}-{d[6:8]}"
    elif m.get("date"):
        date = str(m["date"])[:10]
    elif m.get("timestamp"):
        date = datetime.fromtimestamp(m["timestamp"]).strftime("%Y-%m-%d")

    url = m.get("webpage_url") or m.get("post_url") or ""
    if not url and m.get("post_shortcode"):
        url = f"https://www.instagram.com/reel/{m['post_shortcode']}/"

    return {
        "id": f"{platform}_{video.stem}",
        "platform": platform,
        "file": str(video),
        "title": title,
        "caption": desc[:3000],
        "date": date,
        "duration": m.get("duration") or m.get("video_duration") or "",
        "views": m.get("view_count") or m.get("video_view_count") or m.get("play_count") or "",
        "likes": m.get("like_count") or m.get("likes") or "",
        "comments": m.get("comment_count") or "",
        "url": url,
        "uploader": m.get("uploader") or m.get("channel") or m.get("username") or "",
    }


_whisper = None


def get_whisper(cfg):
    global _whisper
    if _whisper is None:
        from faster_whisper import WhisperModel
        device = "cuda" if cfg.gpu else "cpu"
        ctype = "float16" if cfg.gpu else "int8"
        say(f"Whisper मॉडल '{cfg.whisper}' लोड हो रहा है (पहली बार डाउनलोड होगा)...")
        _whisper = WhisperModel(cfg.whisper, device=device, compute_type=ctype,
                                cpu_threads=os.cpu_count() or 4)
    return _whisper


def read_captions(video: Path):
    """Use subtitles downloaded with the video (YouTube) instead of running Whisper."""
    subs = sorted(video.parent.glob(video.stem + ".*.vtt"))
    if not subs:
        return None
    rank = lambda p: (0 if "-orig" in p.name or ".hi." in p.name else 1)
    for sub in sorted(subs, key=rank):
        lines, plain, last = [], [], ""
        stamp = ""
        for raw in sub.read_text(encoding="utf-8", errors="ignore").splitlines():
            m = re.match(r"(\d+):(\d+):(\d+)\.\d+ -->", raw) or re.match(r"(\d+):(\d+)\.\d+ -->", raw)
            if m:
                g = [int(x) for x in m.groups()]
                sec = g[0] * 3600 + g[1] * 60 + g[2] if len(g) == 3 else g[0] * 60 + g[1]
                stamp = f"{sec // 60:02d}:{sec % 60:02d}"
                continue
            t = re.sub(r"<[^>]+>", "", raw).strip()
            if not t or t == last or t.startswith(("WEBVTT", "Kind:", "Language:", "NOTE")):
                continue
            last = t
            lines.append(f"[{stamp}] {t}")
            plain.append(t)
        if len(" ".join(plain)) > 40:
            return "\n".join(lines), " ".join(plain), None
    return None


def transcribe_local(video: Path, cfg):
    model = get_whisper(cfg)
    try:
        segments, info = model.transcribe(str(video), language=cfg.language or None,
                                          vad_filter=True, beam_size=cfg.beam,
                                          condition_on_previous_text=False)
        lines, plain = [], []
        for s in segments:
            t = s.text.strip()
            if t:
                mm, ss = divmod(int(s.start), 60)
                lines.append(f"[{mm:02d}:{ss:02d}] {t}")
                plain.append(t)
        return "\n".join(lines), " ".join(plain), getattr(info, "duration", None)
    except Exception as e:
        say(f"   ! आवाज़ नहीं पढ़ी जा सकी ({e})")
        return None


# ---- Online engines (Groq = free, Claude = paid) -------------------------- #
STATE = {"groq_audio_off": False, "groq_models_off": set(), "ollama_ready": False}


def wait_seconds(resp, default=20.0):
    for h in ("retry-after", "x-ratelimit-reset-requests", "x-ratelimit-reset-tokens"):
        v = resp.headers.get(h)
        if not v:
            continue
        try:
            return float(v)
        except ValueError:          # e.g. "2m59.56s" / "7.66s"
            m = re.findall(r"([\d.]+)(h|ms|m|s)", v)
            if m:
                mult = {"h": 3600, "m": 60, "s": 1, "ms": 0.001}
                return sum(float(n) * mult[u] for n, u in m)
    return default


def safe_unlink(p: Path):
    for _ in range(3):
        try:
            p.unlink(missing_ok=True)
            return
        except OSError:
            time.sleep(1)


def audio_pieces(video: Path, tmp: Path, piece_min=20):
    """Small mono mp3 pieces (Groq free tier accepts max 25 MB per file)."""
    tmp.mkdir(parents=True, exist_ok=True)
    for old in tmp.glob("piece_*.mp3"):
        safe_unlink(old)
    if not shutil.which("ffmpeg"):
        return [video] if video.stat().st_size < 24_000_000 else []
    if free_gb(tmp) < 0.3:
        return []
    subprocess.run(["ffmpeg", "-loglevel", "quiet", "-y", "-i", str(video), "-vn",
                    "-ac", "1", "-ar", "16000", "-b:a", "32k", "-f", "segment",
                    "-segment_time", str(piece_min * 60), str(tmp / "piece_%03d.mp3")])
    pieces = sorted(tmp.glob("piece_*.mp3"))
    if not pieces or any(p.stat().st_size < 1000 for p in pieces):
        for p in pieces:
            safe_unlink(p)
        return []                       # ffmpeg failed (e.g. disk full / no audio)
    return pieces


def transcribe_groq(video: Path, cfg):
    import requests
    pieces = audio_pieces(video, Path(cfg.tmp_dir))
    if not pieces:
        return None
    lines, plain, offset = [], [], 0.0
    for piece in pieces:
        for attempt in range(6):
            with open(piece, "rb") as fh:
                data = {"model": "whisper-large-v3", "response_format": "verbose_json",
                        "temperature": "0"}
                if cfg.language:
                    data["language"] = cfg.language
                r = requests.post("https://api.groq.com/openai/v1/audio/transcriptions",
                                  headers={"Authorization": f"Bearer {cfg.groq_key}"},
                                  data=data, files={"file": (piece.name, fh)}, timeout=600)
            if r.status_code == 429:
                w = wait_seconds(r)
                if w > 900:
                    say("   ! Groq की आज की फ़्री लिमिट ख़त्म, अब कंप्यूटर वाला Whisper चलेगा")
                    STATE["groq_audio_off"] = True
                    return None
                say(f"   (Groq लिमिट, {int(w) + 1} सेकंड रुककर फिर)")
                time.sleep(w + 1)
                continue
            if r.status_code == 400 and "empty" in r.text.lower():
                return None                       # nothing to send, don't retry
            if r.status_code in (401, 403):
                say("   ! Groq key सही नहीं है, कंप्यूटर वाला Whisper चलेगा")
                STATE["groq_audio_off"] = True
                return None
            if not r.ok:
                say(f"   ! Groq error {r.status_code}: {r.text[:150]}")
                time.sleep(5)
                continue
            js = r.json()
            segs = js.get("segments") or [{"start": 0, "text": js.get("text", "")}]
            for sgm in segs:
                t = (sgm.get("text") or "").strip()
                if t:
                    sec = int(offset + float(sgm.get("start", 0)))
                    lines.append(f"[{sec // 60:02d}:{sec % 60:02d}] {t}")
                    plain.append(t)
            offset += float(js.get("duration") or 0)
            break
        else:
            return None
    for p in pieces:
        if p != video:
            safe_unlink(p)
    return "\n".join(lines), " ".join(plain), offset or None


def transcribe(video: Path, cfg):
    if not cfg.always_whisper:
        caps = read_captions(video)
        if caps:
            say("   (YouTube के कैप्शन मिल गए)")
            return caps
    if cfg.groq_key and not STATE["groq_audio_off"]:
        res = transcribe_groq(video, cfg)
        if res is not None:
            return res
    return transcribe_local(video, cfg)


# --------------------------------------------------------------------------- #
#  STEP 3 – AI summaries  (Claude -> Groq free -> Ollama on this PC)
# --------------------------------------------------------------------------- #
def ensure_ollama(cfg):
    import requests
    def up():
        try:
            return requests.get(OLLAMA_URL + "/api/tags", timeout=3).ok
        except Exception:
            return False
    exe = shutil.which("ollama") or str(Path.home() / "AppData/Local/Programs/Ollama/ollama.exe")
    if not up() and Path(exe).exists():
        say("Ollama चालू किया जा रहा है...")
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.Popen([exe, "serve"], stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=flags)
        for _ in range(20):
            time.sleep(1)
            if up():
                break
    if not up():
        sys.exit("ऑनलाइन AI उपलब्ध नहीं और Ollama भी नहीं चल रहा। Groq/Claude key डालें, "
                 "या setup.bat में offline AI इंस्टॉल करें।")
    names = [m.get("name", "") for m in requests.get(OLLAMA_URL + "/api/tags").json().get("models", [])]
    if not any(n == cfg.llm or n.split(":")[0] == cfg.llm for n in names):
        say(f"AI मॉडल '{cfg.llm}' डाउनलोड हो रहा है (एक ही बार, कुछ GB)...")
        subprocess.run([exe, "pull", cfg.llm])
    STATE["ollama_ready"] = True


def llm_claude(prompt, cfg, json_mode):
    import requests
    if json_mode:
        prompt += "\n\nजवाब में सिर्फ़ JSON ऑब्जेक्ट दो, उसके पहले या बाद में कुछ नहीं।"
    body = {"model": cfg.claude_model, "max_tokens": 2500,
            "messages": [{"role": "user", "content": prompt}]}
    for attempt in range(6):
        try:
            r = requests.post("https://api.anthropic.com/v1/messages", json=body, timeout=300,
                              headers={"x-api-key": cfg.claude_key,
                                       "anthropic-version": "2023-06-01"})
        except Exception as e:
            say(f"   ! Claude से कनेक्ट नहीं हुआ ({e})")
            time.sleep(5)
            continue
        if r.status_code in (429, 529) or r.status_code >= 500:
            time.sleep(wait_seconds(r, 15) + 1)
            continue
        if r.status_code in (401, 403):
            say("   ! Claude key सही नहीं है, अब दूसरा AI इस्तेमाल होगा")
            cfg.claude_key = ""
            return None
        if r.status_code == 400 and "credit" in r.text.lower():
            say("   ! Claude अकाउंट में क्रेडिट ख़त्म, अब दूसरा AI इस्तेमाल होगा")
            cfg.claude_key = ""
            return None
        if not r.ok:
            say(f"   ! Claude error {r.status_code}: {r.text[:200]}")
            return None
        return "".join(b.get("text", "") for b in r.json().get("content", []))
    return None


def llm_groq(prompt, cfg, json_mode):
    import requests
    for model in cfg.groq_models:
        if model in STATE["groq_models_off"]:
            continue
        body = {"model": model, "temperature": 0.2, "max_completion_tokens": 3000,
                "messages": [{"role": "user", "content": prompt}]}
        if json_mode:
            body["response_format"] = {"type": "json_object"}
        for attempt in range(4):
            try:
                r = requests.post("https://api.groq.com/openai/v1/chat/completions", json=body,
                                  headers={"Authorization": f"Bearer {cfg.groq_key}"}, timeout=300)
            except Exception as e:
                say(f"   ! Groq से कनेक्ट नहीं हुआ ({e})")
                time.sleep(5)
                continue
            if r.status_code == 429:
                w = wait_seconds(r)
                if w > 300:                       # daily limit of this model used up
                    say(f"   (Groq मॉडल {model} की आज की लिमिट ख़त्म, अगला मॉडल)")
                    STATE["groq_models_off"].add(model)
                    break
                time.sleep(w + 1)
                continue
            if r.status_code in (401, 403):
                say("   ! Groq key सही नहीं है")
                STATE["groq_models_off"].update(cfg.groq_models)
                return None
            if r.status_code in (400, 404) and ("model" in r.text.lower()
                                                 or "decommission" in r.text.lower()):
                STATE["groq_models_off"].add(model)
                break
            if r.status_code == 400 and "response_format" in body:
                body.pop("response_format")       # model without JSON mode: ask in text only
                continue
            if not r.ok:
                time.sleep(5)
                continue
            text = r.json()["choices"][0]["message"].get("content") or ""
            return re.sub(r"<think>.*?</think>", "", text, flags=re.S).strip()
    return None


def llm_ollama(prompt, cfg, json_mode):
    import requests
    if not STATE["ollama_ready"]:
        ensure_ollama(cfg)
    body = {
        "model": cfg.llm,
        "messages": [{"role": "user", "content": prompt}],
        "stream": False,
        "keep_alive": "30m",
        "options": {"temperature": 0.2, "num_ctx": 8192, "num_predict": 1200},
    }
    if json_mode:
        body["format"] = "json"
    for attempt in range(3):
        try:
            r = requests.post(OLLAMA_URL + "/api/chat", json=body, timeout=1800)
            r.raise_for_status()
            return r.json()["message"]["content"]
        except Exception as e:
            say(f"   ! AI से जवाब नहीं आया, फिर कोशिश ({e})")
            time.sleep(5)
    return ""


def llm(prompt: str, cfg, json_mode=True) -> str:
    if cfg.claude_key:
        out = llm_claude(prompt, cfg, json_mode)
        if out:
            return out
    if cfg.groq_key and len(STATE["groq_models_off"]) < len(cfg.groq_models):
        out = llm_groq(prompt, cfg, json_mode)
        if out:
            return out
    return llm_ollama(prompt, cfg, json_mode)


VIDEO_PROMPT = """तुम एक सोशल मीडिया कंटेंट एनालिस्ट हो। नीचे एक वीडियो की जानकारी और उसमें बोली गई बातें (ट्रांसक्रिप्ट) दी गई हैं।
इसे ध्यान से पढ़कर सिर्फ़ यह JSON लौटाओ (सारी वैल्यू सरल हिंदी में, देवनागरी में):
{{
  "topic": "वीडियो का मुख्य टॉपिक, 5-10 शब्दों में",
  "category": "1-3 शब्द की कैटेगरी, जैसे: शिक्षा, बिज़नेस, मोटिवेशन, कॉमेडी, टेक, हेल्थ, राजनीति, लाइफ़स्टाइल, प्रोडक्ट प्रमोशन",
  "summary": "वीडियो में कुल मिलाकर क्या बोला गया है उसका पूरा विवरण, 6-12 वाक्यों में, शुरू से अंत तक क्रम में",
  "key_points": ["मुख्य बात 1", "मुख्य बात 2", "..."],
  "tone": "बोलने का अंदाज़ (जैसे: जानकारी देने वाला, मज़ाकिया, भावुक, जोशीला)",
  "target_audience": "यह वीडियो किन लोगों के लिए है",
  "call_to_action": "दर्शकों से क्या करने को कहा गया (अगर कुछ नहीं तो 'नहीं')"
}}
अगर ट्रांसक्रिप्ट ख़ाली है तो टाइटल/कैप्शन से अनुमान लगाओ और summary में लिखो कि वीडियो में बोली गई बात नहीं मिली।
कुछ भी मनगढ़ंत मत लिखो।

टाइटल: {title}
तारीख़: {date}
कैप्शन/डिस्क्रिप्शन: {caption}

ट्रांसक्रिप्ट:
{transcript}
"""

CHUNK_PROMPT = """नीचे एक लंबे वीडियो की ट्रांसक्रिप्ट का हिस्सा {i}/{n} है। इस हिस्से में जो भी बातें कही गई हैं उन्हें
क्रम से, विस्तार में, सरल हिंदी बुलेट पॉइंट्स में लिखो। कुछ भी मनगढ़ंत मत जोड़ो।

{text}
"""


def analyse_video(info: dict, plain: str, cfg) -> dict:
    text = plain
    if len(text) > CHUNK_CHARS:
        parts = [text[i:i + CHUNK_CHARS] for i in range(0, len(text), CHUNK_CHARS)]
        notes = []
        for i, p in enumerate(parts, 1):
            say(f"   लंबा वीडियो: हिस्सा {i}/{len(parts)} पढ़ा जा रहा है...")
            notes.append(llm(CHUNK_PROMPT.format(i=i, n=len(parts), text=p), cfg, json_mode=False))
        text = "(लंबे वीडियो के हिस्सों के नोट्स)\n" + "\n\n".join(notes)
    prompt = VIDEO_PROMPT.format(title=info["title"], date=info["date"] or "पता नहीं",
                                 caption=info["caption"][:1500] or "—",
                                 transcript=text or "(ख़ाली — वीडियो में बोली गई बात नहीं मिली)")
    data = parse_json(llm(prompt, cfg))
    kp = data.get("key_points") or []
    if isinstance(kp, str):
        kp = [kp]
    return {
        "topic": str(data.get("topic", "")).strip(),
        "category": str(data.get("category", "")).strip() or "अन्य",
        "summary": str(data.get("summary", "")).strip(),
        "key_points": [str(k) for k in kp],
        "tone": str(data.get("tone", "")).strip(),
        "target_audience": str(data.get("target_audience", "")).strip(),
        "call_to_action": str(data.get("call_to_action", "")).strip(),
    }


def video_markdown(r: dict) -> str:
    kp = "\n".join(f"- {k}" for k in r["key_points"]) or "-"
    return f"""# {r['title']}

- **प्लेटफ़ॉर्म:** {r['platform']}  |  **तारीख़:** {r['date'] or '—'}  |  **अवधि:** {fmt_duration(r['duration']) or '—'}
- **व्यूज़:** {r['views'] or '—'}  |  **लाइक्स:** {r['likes'] or '—'}
- **लिंक:** {r['url'] or '—'}
- **फ़ाइल:** {r['file']}

## टॉपिक
{r['topic']}  (कैटेगरी: {r['category']})

## पूरा विवरण — वीडियो में क्या बोला गया
{r['summary']}

## मुख्य बातें
{kp}

**अंदाज़:** {r['tone']}
**किसके लिए:** {r['target_audience']}
**दर्शकों से अपील:** {r['call_to_action']}
"""


def ready_videos(videos_root: Path, downloading: bool) -> list:
    """Finished video files only (skips half-downloaded / temporary pieces)."""
    out = []
    now = time.time()
    for p in videos_root.rglob("*"):
        if p.suffix.lower() not in VIDEO_EXT:
            continue
        n = p.name
        if ".part" in n or ".temp." in n or ".ytdl" in n or re.search(r"\.f\d+\.\w+$", n):
            continue
        try:
            if downloading and now - p.stat().st_mtime < 15:   # still being written
                continue
        except OSError:
            continue
        out.append(p)
    return sorted(out)


def process_one(f: Path, n: int, videos_root: Path, rep_dir: Path, tr_dir: Path, cfg):
    info = video_info(f, videos_root)
    cache = rep_dir / f"{info['id']}.json"
    if cache.exists():                 # already done earlier -> skip (resume)
        old = json.loads(cache.read_text(encoding="utf-8"))
        # reports made by an older version without any speech are retried once
        if old.get("transcript_chars") or old.get("silent_checked"):
            return
    say(f"\n[रिपोर्ट {n}] {info['title'][:70]}")
    t0 = time.time()
    say("   आवाज़ → टेक्स्ट ...")
    res = transcribe(f, cfg)
    if res is None:
        say("   ! ये वीडियो अभी छोड़ा गया, अगली बार दोबारा कोशिश होगी")
        return
    timed, plain, dur = res
    info["silent_checked"] = True
    if not info["duration"] and dur:
        info["duration"] = round(dur)
    (tr_dir / f"{info['id']}.txt").write_text(
        f"{info['title']}\n{info['url']}\n\n{timed or '(बोली गई बात नहीं मिली)'}",
        encoding="utf-8")
    say("   AI रिपोर्ट ...")
    info.update(analyse_video(info, plain, cfg))
    info["transcript_chars"] = len(plain)
    cache.write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    (rep_dir / f"{info['id']}.md").write_text(video_markdown(info), encoding="utf-8")
    say(f"   ✓ {info['topic']}  ({int(time.time() - t0)} सेकंड)")
    if cfg.delete_videos:
        try:
            f.unlink()
        except OSError:
            pass


def step_process(cfg, videos_root: Path, out: Path, downloader=None) -> list:
    rep_dir = out / "reports" / "videos"
    tr_dir = out / "transcripts"
    rep_dir.mkdir(parents=True, exist_ok=True)
    tr_dir.mkdir(parents=True, exist_ok=True)
    videos_root.mkdir(parents=True, exist_ok=True)

    say("\n=== STEP 2-3: हर वीडियो की रिपोर्ट"
        + (" (डाउनलोड के साथ-साथ)" if downloader else ""))
    if not downloader and not ready_videos(videos_root, False):
        return []
    import tempfile
    cfg.tmp_dir = tempfile.mkdtemp(prefix="svr_audio_")   # own folder, so two windows never clash
    say("   आवाज़ → टेक्स्ट: " + ("Groq (ऑनलाइन, फ़्री)" if cfg.groq_key else "इसी कंप्यूटर पर (Whisper)"))
    say("   रिपोर्ट लिखने वाला AI: " + ("Claude (ऑनलाइन)" if cfg.claude_key else
        "Groq (ऑनलाइन, फ़्री)" if cfg.groq_key else "इसी कंप्यूटर पर (Ollama)"))

    done, n = set(), 0
    while True:
        downloading = downloader is not None and downloader.is_alive()
        pending = [f for f in ready_videos(videos_root, downloading) if f not in done]
        if not pending:
            if downloading:
                time.sleep(5)
                continue
            break
        for f in pending:
            done.add(f)
            n += 1
            try:
                process_one(f, n, videos_root, rep_dir, tr_dir, cfg)
            except OSError as e:
                if getattr(e, "errno", None) == 28 or "No space left" in str(e):
                    raise
                say(f"   ! इस वीडियो में गड़बड़ ({e}) — छोड़ा गया, अगली बार दोबारा कोशिश होगी")
            except Exception as e:
                say(f"   ! इस वीडियो में गड़बड़ ({e}) — छोड़ा गया, अगली बार दोबारा कोशिश होगी")
    shutil.rmtree(cfg.tmp_dir, ignore_errors=True)
    # every report made so far (also of videos deleted earlier to save space)
    results = []
    for j in sorted(rep_dir.glob("*.json")):
        try:
            results.append(json.loads(j.read_text(encoding="utf-8")))
        except Exception:
            pass
    return results


# --------------------------------------------------------------------------- #
#  STEP 4 – Account summary + Excel + HTML
# --------------------------------------------------------------------------- #
BATCH_PROMPT = """नीचे एक सोशल मीडिया अकाउंट के कुछ वीडियो की लिस्ट है (तारीख़ | टॉपिक | कैटेगरी | छोटा सार)।
इन वीडियो में कौन-से टॉपिक/थीम बार-बार आती हैं, क्या संदेश दिए जाते हैं और कंटेंट का अंदाज़ कैसा है —
इसके नोट्स सरल हिंदी में बुलेट पॉइंट्स में लिखो। हर थीम के साथ लगभग कितने वीडियो हैं वो भी लिखो।

{lines}
"""

FINAL_PROMPT = """तुम एक सोशल मीडिया स्ट्रैटेजिस्ट हो। एक अकाउंट के कुल {count} वीडियो का विश्लेषण हुआ है।
नीचे आँकड़े और अलग-अलग हिस्सों के नोट्स हैं। इनसे पूरे अकाउंट की एक साफ़, विस्तृत रिपोर्ट सरल हिंदी में
Markdown में लिखो, इन हेडिंग्स के साथ:

## 1. अकाउंट किस बारे में है (कुल मिलाकर)
## 2. मुख्य टॉपिक और कैटेगरी (हर एक का छोटा विवरण और लगभग कितने वीडियो)
## 3. बार-बार दिए जाने वाले संदेश और बातें
## 4. कंटेंट का अंदाज़, फ़ॉर्मेट और दर्शक
## 5. समय के साथ कंटेंट में बदलाव
## 6. सबसे ज़्यादा चलने वाले वीडियो किस तरह के हैं (अगर व्यूज़ के आँकड़े हैं)
## 7. कमियाँ और आगे के लिए सुझाव

सिर्फ़ दी गई जानकारी पर आधारित रहो, कुछ भी मनगढ़ंत मत लिखो।

आँकड़े:
{stats}

नोट्स:
{notes}
"""


def to_int(x):
    try:
        return int(x)
    except (TypeError, ValueError):
        return None


def build_stats(results: list) -> dict:
    cats = Counter(r["category"].strip().lower() for r in results if r.get("category"))
    dates = sorted(r["date"] for r in results if r.get("date"))
    total_sec = sum(float(r["duration"]) for r in results
                    if str(r.get("duration", "")).replace(".", "", 1).isdigit())
    with_views = [r for r in results if to_int(r.get("views")) is not None]
    top = sorted(with_views, key=lambda r: to_int(r["views"]), reverse=True)[:10]
    return {
        "count": len(results),
        "platforms": dict(Counter(r["platform"] for r in results)),
        "first_date": dates[0] if dates else "",
        "last_date": dates[-1] if dates else "",
        "total_duration": fmt_duration(total_sec),
        "categories": cats.most_common(),
        "top": top,
        "no_speech": sum(1 for r in results if not r.get("transcript_chars")),
    }


def stats_text(s: dict) -> str:
    cats = ", ".join(f"{c} ({n})" for c, n in s["categories"][:20])
    top = "\n".join(f"- {r['views']} व्यूज़: {r['topic']} ({r['date']})" for r in s["top"])
    return (f"कुल वीडियो: {s['count']}\nप्लेटफ़ॉर्म: {s['platforms']}\n"
            f"समय-सीमा: {s['first_date'] or '?'} से {s['last_date'] or '?'}\n"
            f"कुल अवधि: {s['total_duration']}\nबिना बोली वाले वीडियो: {s['no_speech']}\n"
            f"कैटेगरी: {cats}\nसबसे ज़्यादा व्यूज़:\n{top or '- आँकड़े उपलब्ध नहीं'}")


def account_summary(results: list, stats: dict, cfg) -> str:
    ordered = sorted(results, key=lambda r: r.get("date") or "")
    notes = []
    for i in range(0, len(ordered), BATCH_SIZE):
        chunk = ordered[i:i + BATCH_SIZE]
        say(f"   हिस्सा {i // BATCH_SIZE + 1}/{(len(ordered) - 1) // BATCH_SIZE + 1} ...")
        lines = "\n".join(
            f"{r['date'] or '?'} | {r['topic']} | {r['category']} | {r['summary'][:220]}"
            for r in chunk)
        notes.append(f"### वीडियो {i + 1}–{i + len(chunk)}\n" +
                     llm(BATCH_PROMPT.format(lines=lines), cfg, json_mode=False))
    say("   आख़िरी रिपोर्ट लिखी जा रही है ...")
    return llm(FINAL_PROMPT.format(count=len(results), stats=stats_text(stats),
                                   notes="\n\n".join(notes)), cfg, json_mode=False)


def write_excel(results: list, stats: dict, path: Path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "सभी वीडियो"
    cols = [("#", 5), ("तारीख़", 12), ("प्लेटफ़ॉर्म", 11), ("टाइटल", 40), ("टॉपिक", 35),
            ("कैटेगरी", 16), ("पूरा विवरण", 80), ("मुख्य बातें", 60), ("अंदाज़", 20),
            ("किसके लिए", 25), ("अवधि", 9), ("व्यूज़", 11), ("लाइक्स", 10), ("लिंक", 40),
            ("फ़ाइल", 40)]
    head_fill = PatternFill("solid", fgColor="1F4E78")
    for c, (name, width) in enumerate(cols, 1):
        cell = ws.cell(row=1, column=c, value=name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head_fill
        ws.column_dimensions[cell.column_letter].width = width
    rows = sorted(results, key=lambda r: r.get("date") or "", reverse=True)
    for i, r in enumerate(rows, 2):
        vals = [i - 1, r["date"], r["platform"], r["title"], r["topic"], r["category"],
                r["summary"], "\n".join("• " + k for k in r["key_points"]), r["tone"],
                r["target_audience"], fmt_duration(r["duration"]), to_int(r["views"]),
                to_int(r["likes"]), r["url"], r["file"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i, column=c, value=v)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        if r["url"]:
            ws.cell(row=i, column=14).hyperlink = r["url"]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    ws2 = wb.create_sheet("कैटेगरी")
    ws2.append(["कैटेगरी", "वीडियो की संख्या"])
    for cell in ws2[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head_fill
    for c, n in stats["categories"]:
        ws2.append([c, n])
    ws2.column_dimensions["A"].width = 30
    ws2.column_dimensions["B"].width = 18
    wb.save(path)


HTML_TMPL = """<!DOCTYPE html><html lang="hi"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title><style>
body{{font-family:"Nirmala UI","Mangal","Noto Sans Devanagari",Segoe UI,sans-serif;max-width:980px;margin:auto;
padding:24px;line-height:1.7;color:#1d2330;background:#f7f8fb}}
h1{{color:#1F4E78;margin-bottom:4px}} h2{{color:#1F4E78;border-bottom:2px solid #dfe5ee;padding-bottom:4px;margin-top:32px}}
.cards{{display:flex;flex-wrap:wrap;gap:12px;margin:18px 0}}
.card{{background:#fff;border:1px solid #e3e7ef;border-radius:10px;padding:12px 16px;min-width:140px}}
.card b{{display:block;font-size:22px;color:#1F4E78}}
table{{border-collapse:collapse;width:100%;background:#fff}} td,th{{border:1px solid #e3e7ef;padding:6px 10px;text-align:left}}
th{{background:#1F4E78;color:#fff}} details{{background:#fff;border:1px solid #e3e7ef;border-radius:8px;margin:8px 0;padding:8px 14px}}
summary{{cursor:pointer;font-weight:600}} .muted{{color:#6b7385;font-size:14px}}
</style></head><body>
<h1>{title}</h1><div class="muted">बनाया गया: {made}</div>
<div class="cards">
<div class="card"><b>{count}</b>कुल वीडियो</div>
<div class="card"><b>{total}</b>कुल अवधि</div>
<div class="card"><b>{ncat}</b>कैटेगरी</div>
<div class="card"><b>{span}</b>समय-सीमा</div></div>
<h2>कैटेगरी के हिसाब से वीडियो</h2>
<table><tr><th>कैटेगरी</th><th>वीडियो</th></tr>{cat_rows}</table>
{summary_html}
<h2>हर वीडियो की रिपोर्ट</h2>
{video_blocks}
</body></html>"""


def write_html(results, stats, summary_md, path: Path, title: str):
    import html
    import markdown
    cat_rows = "".join(f"<tr><td>{html.escape(c)}</td><td>{n}</td></tr>"
                       for c, n in stats["categories"])
    blocks = []
    for r in sorted(results, key=lambda r: r.get("date") or "", reverse=True):
        body = markdown.markdown(video_markdown(r).split("\n", 2)[2])
        blocks.append(f"<details><summary>{html.escape(r['date'] or '')} — "
                      f"{html.escape(r['topic'] or r['title'])}</summary>{body}</details>")
    span = f"{stats['first_date']} → {stats['last_date']}" if stats["first_date"] else "—"
    path.write_text(HTML_TMPL.format(
        title=html.escape(title), made=datetime.now().strftime("%d-%m-%Y %H:%M"),
        count=stats["count"], total=stats["total_duration"] or "—",
        ncat=len(stats["categories"]), span=span, cat_rows=cat_rows,
        summary_html=markdown.markdown(summary_md or ""),
        video_blocks="\n".join(blocks)), encoding="utf-8")


def step_report(results: list, cfg, out: Path, title: str, videos_root: Path = None):
    if not results:
        say("कोई वीडियो नहीं मिला, रिपोर्ट नहीं बनी।")
        return
    say(f"\n=== STEP 4: पूरे अकाउंट की समरी ({len(results)} वीडियो)")
    stats = build_stats(results)
    summary = account_summary(results, stats, cfg)
    md = f"# {title}\n\n```\n{stats_text(stats)}\n```\n\n{summary}\n"
    (out / "Final_Report.md").write_text(md, encoding="utf-8")
    write_excel(results, stats, out / "Report.xlsx")
    write_html(results, stats, summary, out / "Final_Report.html", title)
    say("\n✅ सब तैयार है:")
    say(f"   पूरी रिपोर्ट (ब्राउज़र में खोलें): {out / 'Final_Report.html'}")
    say(f"   Excel शीट:                     {out / 'Report.xlsx'}")
    say(f"   हर वीडियो की रिपोर्ट:           {out / 'reports' / 'videos'}")
    say(f"   स्क्रिप्ट (बोली गई बातें):         {out / 'transcripts'}")
    say(f"   वीडियो:                         {videos_root or out / 'videos'}")


# --------------------------------------------------------------------------- #
#  Interactive questions
# --------------------------------------------------------------------------- #
def ask(q, default=""):
    v = input(f"{q}{f' [{default}]' if default else ''}: ").strip().strip('"')
    return v or default


def interactive(cfg):
    say("=" * 60)
    say("   सोशल वीडियो रिपोर्ट टूल")
    say("=" * 60)
    say("1) YouTube चैनल      उदाहरण: https://www.youtube.com/@channelname")
    say("2) Instagram अकाउंट  उदाहरण: https://www.instagram.com/username/")
    say("3) Facebook          (वीडियो लिंक वाली .txt फ़ाइल, README देखें)")
    say("4) सिर्फ़ रिपोर्ट      (पहले से डाउनलोड किए वीडियो वाला फ़ोल्डर)")
    say("(दोबारा चलाने पर पहले वाले वीडियो छूट जाते हैं, सिर्फ़ नए डाउनलोड होते हैं)")
    choice = ask("नंबर चुनें", "1")
    if choice == "4":
        cfg.process_only = ask("वीडियो वाले फ़ोल्डर का पाथ")
    elif choice == "3":
        cfg.url = ask("लिंक वाली .txt फ़ाइल का पाथ (या एक वीडियो लिंक)")
    else:
        cfg.url = ask("अकाउंट का लिंक")
    if choice != "4":
        cfg.out = ask("वीडियो और रिपोर्ट कहाँ सेव हों (फ़ोल्डर पाथ)", str(Path.home() / "Desktop" / "SocialReports"))
        m = ask("कितने नए वीडियो डाउनलोड करने हैं? सारे वीडियो के लिए सीधे Enter दबाएँ", "सभी")
        cfg.max = int(m) if m.isdigit() else 0
        say(f"   (इस ड्राइव में अभी {free_gb(cfg.out):.0f} GB ख़ाली है। 100 वीडियो ≈ 7–15 GB)")
        d = ask("जगह बचानी है? रिपोर्ट बनने के बाद वीडियो फ़ाइल हटा दें? (y/n)", "n")
        cfg.delete_videos = d.lower().startswith("y")
        if choice in ("2", "3"):
            say("\nInstagram/Facebook के लिए लॉगिन चाहिए। Firefox में लॉगिन रखें (Chrome/Edge से अक्सर नहीं चलता)।")
            c = ask("cookies.txt फ़ाइल का पाथ दें, या Enter दबाकर Firefox इस्तेमाल करें", "").strip('"')
            if c:
                cfg.cookies_file = c
            else:
                cfg.browser = "firefox"
    lang = ask("वीडियो की भाषा: 1) हिंदी/हिंग्लिश  2) अंग्रेज़ी  3) अपने-आप पहचानें", "1")
    cfg.language = {"1": "hi", "2": "en"}.get(lang, None)
    return cfg


KEYS_FILE = Path(__file__).with_name("keys.json")


def setup_keys(cfg, can_ask: bool):
    saved = {}
    if KEYS_FILE.exists():
        try:
            saved = json.loads(KEYS_FILE.read_text(encoding="utf-8"))
        except Exception:
            saved = {}
    cfg.groq_key = cfg.groq_key or os.environ.get("GROQ_API_KEY") or saved.get("groq", "")
    cfg.claude_key = cfg.claude_key or os.environ.get("ANTHROPIC_API_KEY") or saved.get("claude", "")
    if can_ask and (cfg.setup_keys or not KEYS_FILE.exists()):
        say("\n--- ऑनलाइन AI (तेज़) — एक ही बार पूछा जाएगा, बाद में keys.json में सेव रहेगा ---")
        say("Groq key (फ़्री): https://console.groq.com/keys  — README का सेक्शन 'ऑनलाइन मोड' देखें")
        g = ask("Groq API key पेस्ट करें (छोड़ना हो तो Enter)", "")
        say("Claude key (पेड, सबसे अच्छी हिंदी रिपोर्ट): https://console.anthropic.com")
        c = ask("Claude API key पेस्ट करें (छोड़ना हो तो Enter)", "")
        cfg.groq_key = g or cfg.groq_key
        cfg.claude_key = c or cfg.claude_key
        KEYS_FILE.write_text(json.dumps({"groq": cfg.groq_key, "claude": cfg.claude_key}, indent=2),
                             encoding="utf-8")
        say("सेव हो गया। बदलनी हो तो: run.bat --setup-keys")


# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Download account videos and build a Hindi report.")
    ap.add_argument("--url", help="account / channel link, or a .txt file with video links")
    ap.add_argument("--out", help="folder where videos & reports are saved")
    ap.add_argument("--max", type=int, default=0, help="how many NEW videos to download (0 = all, default)")
    ap.add_argument("--delete-videos", action="store_true",
                    help="delete each video after its report is made (saves disk space)")
    ap.add_argument("--min-free-gb", type=float, default=3.0,
                    help="stop downloading when free disk space is below this (default 3 GB)")
    ap.add_argument("--parallel", type=int, default=4,
                    help="videos downloaded at the same time for YouTube/Facebook (default 4)")
    ap.add_argument("--browser", help="take login cookies from this browser (firefox recommended)")
    ap.add_argument("--cookies-file", help="cookies.txt exported from your browser")
    ap.add_argument("--process-only", help="skip download; analyse videos already in this folder")
    ap.add_argument("--language", default="hi", help="hi / en / auto  (default hi)")
    ap.add_argument("--whisper", default="small", help="tiny/base/small/medium/large-v3 (default small)")
    ap.add_argument("--llm", default=DEFAULT_LLM, help=f"Ollama model (default {DEFAULT_LLM})")
    ap.add_argument("--gpu", action="store_true", help="use NVIDIA GPU for Whisper")
    ap.add_argument("--best", action="store_true",
                    help="slower but more accurate speech-to-text (beam 5)")
    ap.add_argument("--always-whisper", action="store_true",
                    help="ignore YouTube captions, always use Whisper")
    ap.add_argument("--skip-download", action="store_true", help="only (re)build reports")
    ap.add_argument("--groq-key", default="", help="Groq API key (free) – fast online speech-to-text & AI")
    ap.add_argument("--claude-key", default="", help="Claude API key (paid) – best Hindi reports")
    ap.add_argument("--claude-model", default="claude-haiku-5-5")
    ap.add_argument("--groq-models", default="openai/gpt-oss-120b,qwen/qwen3.8-27b,openai/gpt-oss-20b",
                    help="Groq chat models to use, in order (comma separated)")
    ap.add_argument("--offline", action="store_true", help="do not use any online AI")
    ap.add_argument("--setup-keys", action="store_true", help="enter / change API keys")
    cfg = ap.parse_args()
    cfg.beam = 5 if cfg.best else 1
    if cfg.language == "auto":
        cfg.language = None

    cfg.groq_models = [m.strip() for m in cfg.groq_models.split(",") if m.strip()]
    asking = not cfg.url and not cfg.process_only
    if asking:
        cfg = interactive(cfg)
    setup_keys(cfg, asking or cfg.setup_keys)
    cfg.browser_spec = browser_cookie_spec(cfg) if cfg.browser else (None, None)
    if cfg.browser and cfg.browser_spec[1]:
        say(f"Firefox लॉगिन मिला: {cfg.browser_spec[1]}")
    if not cfg.max or cfg.max < 0:
        cfg.max = 100000                       # 0 = all videos of the account
    if cfg.offline:
        cfg.groq_key = cfg.claude_key = ""

    downloader = None
    if cfg.process_only:
        videos_root = Path(cfg.process_only)
        out = videos_root / "_report"
        title = f"रिपोर्ट: {videos_root.name}"
    else:
        cfg.platform = detect_platform(cfg.url)
        slug = account_slug(cfg.url, cfg.platform)
        out = Path(cfg.out or Path.home() / "Desktop" / "SocialReports") / slug
        out.mkdir(parents=True, exist_ok=True)
        title = f"अकाउंट रिपोर्ट: {slug}"
        videos_root = out / "videos"
        if not cfg.skip_download:
            import threading
            downloader = threading.Thread(target=step_download, args=(cfg, out), daemon=True)
            downloader.start()
    out.mkdir(parents=True, exist_ok=True)

    results = step_process(cfg, videos_root, out, downloader)
    step_report(results, cfg, out, title, videos_root)


if __name__ == "__main__":
    try:
        main()
    except OSError as e:
        if getattr(e, "errno", None) == 28 or "No space left" in str(e):
            say("\n!!! डिस्क भर गई। कुछ जगह ख़ाली करके दोबारा चलाएँ — काम वहीं से आगे शुरू होगा।")
        else:
            raise
    except KeyboardInterrupt:
        say("\nरोका गया। दोबारा चलाने पर वहीं से शुरू होगा जहाँ छोड़ा था।")
