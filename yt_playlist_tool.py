#!/usr/bin/env python3
"""
YT Playlist Tool - extract links or download videos from YouTube channels, playlists
or a YouTube-wide search, filtered by topic, keywords and duration.

Setup (Linux, inside a venv):
    python3 -m venv ~/.venvs/yt
    ~/.venvs/yt/bin/pip install yt-dlp openpyxl
    sudo apt install python3-tk ffmpeg        # GUI + high-quality downloads / mp3

Run:
    ~/.venvs/yt/bin/python yt_playlist_tool.py            # GUI
    ~/.venvs/yt/bin/python yt_playlist_tool.py --cli -h   # command-line options
"""
from __future__ import annotations

import argparse
import csv
import json
import queue
import re
import shutil
import sys
import threading
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path

try:
    import yt_dlp
except ImportError:
    sys.exit("yt-dlp is missing. Install it with:  pip install yt-dlp")

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

APP_DIR = Path(__file__).resolve().parent
CONFIG_FILE = APP_DIR / "yt_tool_config.json"
CACHE_FILE = APP_DIR / "yt_tool_cache.json"      # video descriptions, so re-runs are fast
HAS_FFMPEG = shutil.which("ffmpeg") is not None

DEFAULT_SOURCES = [
    "https://www.youtube.com/@freecodecamp/playlists",
    "https://www.youtube.com/@coreyms/playlists",
    "https://www.youtube.com/@ArjanCodes/playlists",
    "https://www.youtube.com/@mCoding/playlists",
    "https://www.youtube.com/@TechWithTim/playlists",
    "https://www.youtube.com/@realpython/playlists",
    "https://www.youtube.com/@sentdex/playlists",
    "https://www.youtube.com/playlist?list=PLDoPjvoNmBAyE_gei5d18qkfIe-Z8mocs",
]

# Built-in topics (read-only). Your own topics are stored in yt_tool_config.json.
BUILTIN_TOPICS: dict[str, list[str]] = {
    "Python basics": ["python", "بايثون", "mastering python", "every python function",
                      "python tips", "python features", "recipes"],
    "Web (Django / Flask / FastAPI)": ["django", "flask", "fastapi", "asgi", "web app", "rest api"],
    "Data analysis": ["pandas", "numpy", "matplotlib", "data analysis", "data science",
                      "jupyter", "google takeout"],
    "Machine / Deep learning & AI": ["machine learning", "deep learning", "pytorch", "tensorflow",
                                     "keras", "neural network", "reinforcement", "stable baselines",
                                     "gpt", "chatbot", "ai"],
    "Computer vision": ["opencv", "facial recognition", "image", "self-driving"],
    "Automation & scraping": ["selenium", "beautiful soup", "beautifulsoup", "scraping",
                              "automation", "slack bot", "discord", "bot"],
    "GUI, games & apps": ["tkinter", "pygame", "kivy", "gui", "game", "checkers", "hangman"],
    "Software design & testing": ["software design", "design pattern", "code smells", "code roast",
                                  "clean code", "testing", "pytest", "refactor", "architecture"],
    "Projects": ["project", "projects", "mini python", "complete project"],
    "Interview & algorithms": ["leetcode", "interview", "algorithm", "data structure"],
}
CUSTOM_MARK = "★ "     # shown before your own topics in the GUI


def split_words(text: str) -> list[str]:
    return [w.strip() for w in re.split(r"[,،\n]", text or "") if w.strip()]


# --------------------------------------------------------------------------- settings
@dataclass
class Settings:
    sources: list[str] = field(default_factory=lambda: list(DEFAULT_SOURCES))
    topics: list[str] = field(default_factory=list)             # selected topics only
    custom_topics: dict[str, list[str]] = field(default_factory=dict)
    include: list[str] = field(default_factory=list)
    exclude: list[str] = field(default_factory=lambda: ["shorts", "live stream", "livestream"])
    match_on: str = "both"            # playlist | video | both
    search_desc: bool = False         # also match keywords in video descriptions (slow)
    language: str = "both"            # ar | en | both
    precise_lang: bool = False        # ask YouTube for each video's language (slower)
    channel_videos: bool = False      # also scan each channel's Videos tab
    search_query: str = ""            # YouTube-wide search (used when no sources, or always if set)
    search_count: int = 50
    search_sort: str = "relevance"    # relevance | newest
    min_minutes: int = 0              # 0 = no limit
    max_minutes: int = 0              # 0 = no limit
    mode: str = "links"               # links | video | audio
    quality: str = "720"              # 360 | 480 | 720 | 1080 | best
    max_per_playlist: int = 0         # 0 = all
    skip_shorts: bool = True
    dedupe: bool = True
    subtitles: bool = False
    output_dir: str = str(Path.home() / "YT_Python")

    def all_topics(self) -> dict[str, list[str]]:
        out = dict(BUILTIN_TOPICS)
        out.update(self.custom_topics)
        return out

    def keywords(self) -> list[str]:
        topics = self.all_topics()
        words = list(self.include)
        for t in self.topics:
            words += topics.get(t, [])
        return sorted({w.strip().lower() for w in words if w.strip()})

    @classmethod
    def load(cls) -> "Settings":
        if CONFIG_FILE.exists():
            try:
                data = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
                known = {k: v for k, v in data.items() if k in cls.__dataclass_fields__}
                s = cls(**known)
                # built-in names can't be overridden by custom ones
                s.custom_topics = {k: v for k, v in s.custom_topics.items()
                                   if k not in BUILTIN_TOPICS}
                return s
            except Exception:
                pass
        return cls()

    def save(self) -> None:
        CONFIG_FILE.write_text(json.dumps(asdict(self), ensure_ascii=False, indent=2),
                               encoding="utf-8")


# --------------------------------------------------------------------------- matching
def _compile(words: list[str]) -> list[re.Pattern]:
    pats = []
    for w in words:
        w = w.strip().lower()
        if not w:
            continue
        # short latin words (ai, gpt, api) must match as whole words
        if len(w) <= 3 and re.fullmatch(r"[a-z0-9]+", w):
            pats.append(re.compile(rf"\b{re.escape(w)}\b"))
        else:
            pats.append(re.compile(re.escape(w)))
    return pats


def matches(text: str, pats: list[re.Pattern]) -> bool:
    t = (text or "").lower()
    return any(p.search(t) for p in pats)


LANG_LABELS = {"ar": "عربي", "en": "إنجليزي", "other": "أخرى", "": "غير محدد"}
_AR_CHARS = re.compile(r"[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]")
_LATIN_CHARS = re.compile(r"[A-Za-z]")
_OTHER_SCRIPTS = re.compile(r"[\u0400-\u04FF\u0900-\u0DFF\u3040-\u30FF\u4E00-\u9FFF\uAC00-\uD7AF]")
_AR_HINTS = re.compile(r"\b(in arabic|arabic)\b|بالعربي|بالعربية|عربي|شرح", re.I)


def lang_from_title(title: str) -> str:
    """Guess ar / en / other from the title's script. Returns '' if there is no text."""
    t = title or ""
    if _AR_CHARS.search(t) or _AR_HINTS.search(t):
        return "ar"            # e.g. "Learn Python in Arabic #001" is an Arabic lesson
    if _OTHER_SCRIPTS.search(t):
        return "other"
    if _LATIN_CHARS.search(t):
        return "en"
    return ""


def lang_from_code(code: str | None) -> str:
    """Map YouTube's language code (ar, ar-SA, en-US, ...) to ar / en / other."""
    c = (code or "").lower()
    if not c:
        return ""
    if c.startswith("ar"):
        return "ar"
    if c.startswith("en"):
        return "en"
    return "other"


def classify_source(src: str) -> tuple[str, str]:
    """Return (kind, value): search_all | search_url | playlist | video | channel | unknown."""
    from urllib.parse import parse_qs, unquote_plus, urlparse
    u = src.strip()
    if not re.match(r"https?://", u):
        u = "https://" + u
    p = urlparse(u)
    host = p.netloc.lower().removeprefix("www.").removeprefix("m.")
    q = parse_qs(p.query)
    path = p.path.rstrip("/")
    if host == "youtu.be" and path:
        return "video", path.lstrip("/")
    if host not in ("youtube.com", "music.youtube.com"):
        return "unknown", src
    if "list" in q:
        return "playlist", q["list"][0]
    if path in ("", "/feed/trending", "/feed/explore"):
        return "search_all", ""
    if path == "/results":
        text = unquote_plus((q.get("search_query") or q.get("q") or [""])[0]).strip()
        return ("search_url", text) if text else ("search_all", "")
    if path == "/watch" and "v" in q:
        return "video", q["v"][0]
    m = re.match(r"/shorts/([\w-]+)$", path)
    if m:
        return "video", m.group(1)
    m = re.match(r"(/@[^/]+|/channel/[^/]+|/c/[^/]+|/user/[^/]+)", path)
    if m:
        return "channel", "https://www.youtube.com" + m.group(1)
    return "unknown", src


# --------------------------------------------------------------------------- core
class Stopped(Exception):
    pass


@dataclass
class Row:
    channel: str
    playlist: str
    title: str
    video_id: str
    duration: int | None
    index: int
    matched_in: str = ""          # title | description | playlist | search | link
    lang: str = ""                # ar | en | other | ""

    @property
    def url(self) -> str:
        return f"https://www.youtube.com/watch?v={self.video_id}"


@dataclass
class Group:
    """A list of videos to scan: a playlist, a channel's Videos tab, or a search."""
    channel: str
    title: str
    url: str
    kind: str                     # playlist | uploads | search | video


class Engine:
    def __init__(self, settings: Settings, log=print, stop: threading.Event | None = None):
        self.s = settings
        self.log = log
        self.stop = stop or threading.Event()
        self.inc = _compile(settings.keywords())
        self.exc = _compile(settings.exclude)
        self.cache = self._load_cache()

    # ---- helpers
    def _check(self):
        if self.stop.is_set():
            raise Stopped()

    @staticmethod
    def _flat(url: str) -> dict:
        opts = {"quiet": True, "no_warnings": True, "extract_flat": True,
                "skip_download": True, "ignoreerrors": True}
        with yt_dlp.YoutubeDL(opts) as ydl:
            return ydl.extract_info(url, download=False) or {}

    @staticmethod
    def _full(video_id: str) -> dict:
        opts = {"quiet": True, "no_warnings": True, "skip_download": True,
                "ignoreerrors": True}
        with yt_dlp.YoutubeDL(opts) as ydl:
            return ydl.extract_info(f"https://www.youtube.com/watch?v={video_id}",
                                    download=False) or {}

    @staticmethod
    def _load_cache() -> dict:
        try:
            return json.loads(CACHE_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def _save_cache(self):
        try:
            CACHE_FILE.write_text(json.dumps(self.cache, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    def details(self, vid: str) -> dict:
        """Description + duration for one video (cached on disk)."""
        if vid not in self.cache or "lang" not in self.cache[vid]:
            info = self._full(vid)
            self.cache[vid] = {"desc": info.get("description") or "",
                               "dur": info.get("duration"),
                               "lang": info.get("language") or ""}
            if len(self.cache) % 20 == 0:
                self._save_cache()
        return self.cache[vid]

    def video_lang(self, vid: str, title: str) -> str:
        """YouTube's own language field when known (precise mode or already cached),
        otherwise a guess from the title."""
        cached = self.cache.get(vid)
        if self.s.precise_lang or (cached and cached.get("lang")):
            code = self.details(vid).get("lang")
            if lang_from_code(code):
                return lang_from_code(code)
        return lang_from_title(title)

    def duration_ok(self, dur) -> bool:
        if not dur:
            return True                                  # unknown -> keep
        if self.s.skip_shorts and dur <= 60:
            return False
        if self.s.min_minutes and dur < self.s.min_minutes * 60:
            return False
        if self.s.max_minutes and dur > self.s.max_minutes * 60:
            return False
        return True

    # ---- step 1: what to scan, in source order
    def search_queries(self) -> list[str]:
        if self.s.search_query.strip():
            return [q.strip() for q in self.s.search_query.split("|") if q.strip()]
        # no query typed: one search per selected topic / include keyword
        return list(self.s.topics) + list(self.s.include)

    def groups(self) -> list[Group]:
        out: list[Group] = []
        seen: set[str] = set()
        url_queries: list[str] = []          # from youtube.com/results?search_query=... links
        wants_search = False                 # youtube.com home page = "search all of YouTube"
        real_sources = 0

        for src in (x.strip() for x in self.s.sources):
            if not src:
                continue
            self._check()
            kind, value = classify_source(src)

            if kind == "search_all":
                wants_search = True
                continue
            if kind == "search_url":
                url_queries.append(value)
                continue
            if kind == "unknown":
                self.log(f"[skipped] not a YouTube channel, playlist or video link: {src}")
                continue
            real_sources += 1

            if kind == "video":
                if value not in seen:
                    seen.add(value)
                    out.append(Group("", "Single videos",
                                     f"https://www.youtube.com/watch?v={value}", "video"))
                continue

            if kind == "playlist":
                if value not in seen:
                    seen.add(value)
                    url = f"https://www.youtube.com/playlist?list={value}"
                    info = self._flat(url)
                    ch = info.get("channel") or info.get("uploader") or ""
                    out.append(Group(ch, info.get("title", value), url, "playlist"))
                    self.log(f"[playlist] {info.get('title', value)}")
                continue

            # channel
            base = value
            info = self._flat(base + "/playlists")
            ch = info.get("channel") or info.get("uploader") or base
            entries = [e for e in (info.get("entries") or []) if e and e.get("id")]
            self.log(f"[channel] {ch}: {len(entries)} playlists")
            for e in entries:
                if e["id"] not in seen:
                    seen.add(e["id"])
                    out.append(Group(ch, e.get("title", ""),
                                     f"https://www.youtube.com/playlist?list={e['id']}",
                                     "playlist"))
            if self.s.channel_videos:
                # after the playlists, so "remove duplicates" keeps the playlist copy
                out.append(Group(ch, "Videos (channel tab)", base + "/videos", "uploads"))

        if real_sources == 0 or wants_search or url_queries or self.s.search_query.strip():
            n = max(1, int(self.s.search_count or 50))
            prefix = "ytsearchdate" if self.s.search_sort == "newest" else "ytsearch"
            queries = url_queries + self.search_queries()
            if not queries:
                self.log("Nothing to search: type a search text, or select a topic or keyword.")
            for q in dict.fromkeys(queries):           # keep order, drop repeats
                # a topic name is searched by its keywords, not its label
                topic_words = self.s.all_topics().get(q)
                text = " ".join(topic_words[:4]) if topic_words else q
                out.append(Group("", f"Search: {q}", f"{prefix}{n}:{text}", "search"))
                self.log(f"[search] {text}  (up to {n} results, {self.s.search_sort})")
        return out

    # ---- step 2: filter and collect videos
    def collect(self) -> list[Row]:
        rows: list[Row] = []
        seen_videos: set[str] = set()
        no_filter = not self.inc
        use_desc = self.s.search_desc and self.s.match_on in ("video", "both")
        if use_desc:
            self.log("Description search is on: each candidate video is opened (slower).")
        if self.s.language != "both":
            self.log(f"Language: only {LANG_LABELS[self.s.language]} videos"
                     + (" (checking each video with YouTube)" if self.s.precise_lang
                        else " (detected from titles)"))

        try:
            for g in self.groups():
                self._check()
                if g.kind == "playlist" and matches(g.title, self.exc):
                    continue

                if g.kind == "video":
                    group_ok, video_level = True, False     # you asked for it by link
                elif g.kind == "search":
                    # the search itself is the topic filter; keywords only narrow it
                    # further when you typed your own search text
                    group_ok = no_filter or not self.s.search_query.strip()
                    video_level = not group_ok
                elif g.kind == "uploads":
                    group_ok = no_filter
                    video_level = True
                else:
                    group_ok = no_filter or (self.s.match_on in ("playlist", "both")
                                             and matches(g.title, self.inc))
                    video_level = self.s.match_on in ("video", "both")
                if not group_ok and not video_level:
                    continue

                info = self._flat(g.url)
                entries = info.get("entries")
                if entries is None and info.get("id"):          # a single video link
                    entries = [info]
                entries = [e for e in (entries or []) if e and e.get("id")]
                kept = 0
                for i, e in enumerate(entries, 1):
                    self._check()
                    vid = e["id"]
                    title = e.get("title") or ""
                    if title in ("[Private video]", "[Deleted video]"):
                        continue
                    if matches(title, self.exc):
                        continue
                    if self.s.dedupe and vid in seen_videos:
                        continue
                    dur = e.get("duration")
                    if not self.duration_ok(dur):
                        continue

                    how = {"search": "search", "video": "link"}.get(g.kind, "playlist")
                    if not group_ok:
                        if matches(title, self.inc):
                            how = "title"
                        elif use_desc:
                            d = self.details(vid)
                            dur = dur or d["dur"]
                            if not self.duration_ok(dur) or not matches(d["desc"], self.inc):
                                continue
                            how = "description"
                        else:
                            continue
                    if (self.s.min_minutes or self.s.max_minutes) and not dur:
                        dur = self.details(vid)["dur"]           # need it for the filter
                        if not self.duration_ok(dur):
                            continue

                    lang = self.video_lang(vid, title)
                    if self.s.language in ("ar", "en") and lang != self.s.language:
                        continue

                    seen_videos.add(vid)
                    ch = g.channel or e.get("channel") or e.get("uploader") or ""
                    rows.append(Row(ch, g.title, title, vid, dur, i, how, lang))
                    kept += 1
                    if self.s.max_per_playlist and kept >= self.s.max_per_playlist:
                        break
                if kept:
                    self.log(f"   + {g.title}: {kept} videos")
        finally:
            self._save_cache()
        self.log(f"Total: {len(rows)} videos")
        return rows

    # ---- step 3a: export links
    def export(self, rows: list[Row]) -> list[Path]:
        out = Path(self.s.output_dir)
        out.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        files = []

        txt = out / f"links_{stamp}.txt"
        txt.write_text("\n".join(r.url for r in rows), encoding="utf-8")
        files.append(txt)

        head = ["#", "اسم القناة", "قائمة التشغيل / المصدر", "عنوان الفيديو", "المدة",
                "اللغة", "سبب المطابقة", "رابط الفيديو"]
        if HAS_XLSX:
            path = out / f"videos_{stamp}.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Videos"
            ws.append(head)
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="306998")
                c.alignment = Alignment(horizontal="center")
            for n, r in enumerate(rows, 1):
                ws.append([n, r.channel, r.playlist, r.title, fmt_dur(r.duration),
                           LANG_LABELS.get(r.lang, r.lang), r.matched_in, r.url])
                cell = ws.cell(row=n + 1, column=8)
                cell.hyperlink = r.url
                cell.font = Font(color="0563C1", underline="single")
            for col, w in zip("ABCDEFGH", (7, 22, 40, 70, 10, 10, 14, 45)):
                ws.column_dimensions[col].width = w
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            summary = wb.create_sheet("Summary")
            summary.append(["اسم القناة", "قائمة التشغيل / المصدر", "عدد الفيديوهات"])
            counts: dict[tuple[str, str], int] = {}
            for r in rows:
                counts[(r.channel, r.playlist)] = counts.get((r.channel, r.playlist), 0) + 1
            for (ch, pl), n in counts.items():
                summary.append([ch, pl, n])
            summary.append([])
            summary.append(["اللغة", "", "عدد الفيديوهات"])
            for code in ("ar", "en", "other", ""):
                n_lang = sum(1 for r in rows if r.lang == code)
                if n_lang:
                    summary.append([LANG_LABELS[code], "", n_lang])
            for col, w in zip("ABC", (22, 50, 15)):
                summary.column_dimensions[col].width = w
            wb.save(path)
        else:
            path = out / f"videos_{stamp}.csv"
            with path.open("w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(head)
                for n, r in enumerate(rows, 1):
                    w.writerow([n, r.channel, r.playlist, r.title, fmt_dur(r.duration),
                                LANG_LABELS.get(r.lang, r.lang), r.matched_in, r.url])
        files.append(path)
        for p in files:
            self.log(f"Saved: {p}")
        return files

    # ---- step 3b: download
    def download(self, rows: list[Row]) -> None:
        out = Path(self.s.output_dir)
        out.mkdir(parents=True, exist_ok=True)
        q = self.s.quality

        if self.s.mode == "audio":
            fmt = "bestaudio/best"
        elif q == "best":
            fmt = "bv*+ba/b" if HAS_FFMPEG else "b"
        elif HAS_FFMPEG:
            fmt = f"bv*[height<={q}]+ba/b[height<={q}]/b"
        else:
            fmt = f"b[height<={q}]/b"
            self.log("ffmpeg not found: using single-file formats (often max 360p/720p).")

        def hook(d):
            if self.stop.is_set():
                raise Stopped()
            if d.get("status") == "finished":
                self.log(f"   done: {Path(d.get('filename', '')).name}")

        for n, r in enumerate(rows, 1):
            self._check()
            folder = out / safe(r.channel) / safe(r.playlist)
            opts = {
                "format": fmt,
                "outtmpl": str(folder / f"{r.index:03d} - %(title)s.%(ext)s"),
                "download_archive": str(out / "downloaded.txt"),   # skip already-downloaded
                "ignoreerrors": True,
                "quiet": True,
                "no_warnings": True,
                "progress_hooks": [hook],
                "noplaylist": True,
            }
            if self.s.mode == "audio" and HAS_FFMPEG:
                opts["postprocessors"] = [{"key": "FFmpegExtractAudio",
                                           "preferredcodec": "mp3", "preferredquality": "192"}]
            if self.s.subtitles:
                opts.update({"writesubtitles": True, "writeautomaticsub": True,
                             "subtitleslangs": ["ar", "en"], "subtitlesformat": "srt/best"})
            self.log(f"[{n}/{len(rows)}] {r.title}")
            with yt_dlp.YoutubeDL(opts) as ydl:
                ydl.download([r.url])
        self.log("Downloads finished.")

    def run(self, preview_only: bool = False) -> list[Row]:
        rows = self.collect()
        if preview_only or not rows:
            return rows
        self.export(rows)               # always keep a list of what was found / downloaded
        if self.s.mode != "links":
            self.download(rows)
        return rows


def fmt_dur(sec) -> str:
    if not sec:
        return ""
    sec = int(sec)
    h, m, s = sec // 3600, sec % 3600 // 60, sec % 60
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m}:{s:02d}"


def safe(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|]+', " ", name or "untitled").strip()
    return name[:80] or "untitled"


# --------------------------------------------------------------------------- GUI
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog, ttk
    from tkinter.scrolledtext import ScrolledText

    s = Settings.load()
    root = tk.Tk()
    root.title("YT Playlist Tool")
    root.geometry("1060x880")
    logq: queue.Queue = queue.Queue()
    stop = threading.Event()
    custom = dict(s.custom_topics)          # edited live, saved with the settings

    main = ttk.Frame(root, padding=10)
    main.pack(fill="both", expand=True)
    main.columnconfigure(0, weight=1)
    main.columnconfigure(1, weight=2)

    # ---------- sources + search
    f_src = ttk.LabelFrame(main, text="Channels / playlists / videos (one URL per line). Empty, or https://www.youtube.com/ "
                                      "= search all of YouTube", padding=6)
    f_src.grid(row=0, column=0, columnspan=2, sticky="nsew")
    f_src.columnconfigure(0, weight=1)
    txt_src = tk.Text(f_src, height=6, wrap="none")
    txt_src.grid(row=0, column=0, columnspan=8, sticky="nsew")
    txt_src.insert("1.0", "\n".join(s.sources))

    ttk.Label(f_src, text="YouTube search (use | between several searches):").grid(
        row=1, column=0, sticky="w", pady=(6, 0))
    v_query = tk.StringVar(value=s.search_query)
    ttk.Entry(f_src, textvariable=v_query).grid(row=2, column=0, sticky="ew")
    ttk.Label(f_src, text=" Results per search:").grid(row=2, column=1)
    v_count = tk.IntVar(value=s.search_count)
    ttk.Spinbox(f_src, from_=5, to=500, increment=5, textvariable=v_count,
                width=6).grid(row=2, column=2)
    ttk.Label(f_src, text=" Sort:").grid(row=2, column=3)
    v_sort = tk.StringVar(value=s.search_sort)
    ttk.Combobox(f_src, textvariable=v_sort, values=["relevance", "newest"], width=10,
                 state="readonly").grid(row=2, column=4)
    v_chvid = tk.BooleanVar(value=s.channel_videos)
    ttk.Checkbutton(f_src, text="Also scan each channel's Videos tab",
                    variable=v_chvid).grid(row=3, column=0, sticky="w", pady=(4, 0))
    ttk.Label(f_src, foreground="#555",
              text="With no URLs, the search text is used; if it is empty, each selected "
                   "topic and keyword becomes its own search.").grid(
        row=4, column=0, columnspan=5, sticky="w")

    # ---------- topics
    f_top = ttk.LabelFrame(main, text="Topics (only selected ones are used)", padding=6)
    f_top.grid(row=1, column=0, sticky="nsew", pady=6)
    f_top.columnconfigure(0, weight=1)
    f_top.rowconfigure(0, weight=1)
    lb = tk.Listbox(f_top, selectmode="multiple", height=12, exportselection=False)
    lb.grid(row=0, column=0, columnspan=3, sticky="nsew")
    kw_view = ttk.Label(f_top, text="", foreground="#555", wraplength=300, justify="left")
    kw_view.grid(row=2, column=0, columnspan=3, sticky="w", pady=(4, 0))

    def topic_name(i: int) -> str:
        return lb.get(i).removeprefix(CUSTOM_MARK)

    def selected_topics() -> list[str]:
        return [topic_name(i) for i in lb.curselection()]

    def refresh_topics(select: list[str]):
        lb.delete(0, "end")
        names = list(BUILTIN_TOPICS) + sorted(custom)
        for i, name in enumerate(names):
            lb.insert("end", (CUSTOM_MARK if name in custom else "") + name)
            if name in select:
                lb.selection_set(i)
        show_keywords()

    def show_keywords(_=None):
        active = lb.index("active") if lb.size() else None
        if active is None:
            return
        name = topic_name(active)
        words = custom.get(name) or BUILTIN_TOPICS.get(name, [])
        tag = "your topic" if name in custom else "built-in"
        kw_view.config(text=f"{name} ({tag}): {', '.join(words)}")

    def topic_dialog(title, name="", words=""):
        name = simpledialog.askstring(title, "Topic name:", initialvalue=name, parent=root)
        if not name or not name.strip():
            return None
        name = name.strip()
        words = simpledialog.askstring(title, "Keywords (comma-separated):",
                                       initialvalue=words, parent=root)
        if words is None:
            return None
        kws = split_words(words)
        if not kws:
            messagebox.showwarning(title, "Add at least one keyword.")
            return None
        return name, kws

    def add_topic():
        res = topic_dialog("Add topic")
        if not res:
            return
        name, kws = res
        if name in BUILTIN_TOPICS:
            messagebox.showwarning("Add topic", "A built-in topic already has this name.")
            return
        custom[name] = kws
        refresh_topics(selected_topics() + [name])

    def current_custom():
        sel = lb.curselection()
        name = topic_name(lb.index("active")) if not sel else topic_name(sel[-1])
        if name not in custom:
            messagebox.showinfo("Topics", "Built-in topics can't be changed. "
                                          "Select one of your topics (marked ★).")
            return None
        return name

    def edit_topic():
        name = current_custom()
        if not name:
            return
        res = topic_dialog("Edit topic", name, ", ".join(custom[name]))
        if not res:
            return
        new, kws = res
        if new != name and (new in BUILTIN_TOPICS or new in custom):
            messagebox.showwarning("Edit topic", "That name is already used.")
            return
        sel = [new if t == name else t for t in selected_topics()]
        custom.pop(name)
        custom[new] = kws
        refresh_topics(sel)

    def delete_topic():
        name = current_custom()
        if name and messagebox.askyesno("Delete topic", f"Delete your topic \"{name}\"?"):
            custom.pop(name)
            refresh_topics([t for t in selected_topics() if t != name])

    fbt = ttk.Frame(f_top)
    fbt.grid(row=1, column=0, columnspan=3, sticky="w", pady=(4, 0))
    ttk.Button(fbt, text="Add topic", command=add_topic).pack(side="left")
    ttk.Button(fbt, text="Edit", command=edit_topic).pack(side="left", padx=4)
    ttk.Button(fbt, text="Delete", command=delete_topic).pack(side="left")
    lb.bind("<<ListboxSelect>>", show_keywords)
    refresh_topics(s.topics)

    # ---------- keywords + options
    f_kw = ttk.LabelFrame(main, text="Keywords & options", padding=6)
    f_kw.grid(row=1, column=1, sticky="nsew", pady=6, padx=(6, 0))
    f_kw.columnconfigure(1, weight=1)
    r = 0

    def row_label(text):
        nonlocal r
        ttk.Label(f_kw, text=text).grid(row=r, column=0, sticky="w", pady=2)

    row_label("Include (comma):")
    e_inc = ttk.Entry(f_kw)
    e_inc.insert(0, ", ".join(s.include))
    e_inc.grid(row=r, column=1, sticky="ew"); r += 1

    row_label("Exclude (comma):")
    e_exc = ttk.Entry(f_kw)
    e_exc.insert(0, ", ".join(s.exclude))
    e_exc.grid(row=r, column=1, sticky="ew"); r += 1

    row_label("Match on:")
    v_match = tk.StringVar(value=s.match_on)
    fm = ttk.Frame(f_kw)
    fm.grid(row=r, column=1, sticky="w"); r += 1
    for val, lab in (("playlist", "Playlist title"), ("video", "Video title"), ("both", "Both")):
        ttk.Radiobutton(fm, text=lab, value=val, variable=v_match).pack(side="left")

    v_desc = tk.BooleanVar(value=s.search_desc)
    ttk.Checkbutton(f_kw, text="Also search video descriptions (slower; cached for next time)",
                    variable=v_desc).grid(row=r, column=1, sticky="w"); r += 1

    row_label("Language:")
    v_lang = tk.StringVar(value=s.language)
    fl = ttk.Frame(f_kw)
    fl.grid(row=r, column=1, sticky="w"); r += 1
    for val, lab in (("ar", "Arabic"), ("en", "English"), ("both", "Both")):
        ttk.Radiobutton(fl, text=lab, value=val, variable=v_lang).pack(side="left")
    v_plang = tk.BooleanVar(value=s.precise_lang)
    ttk.Checkbutton(fl, text="Precise (ask YouTube per video, slower)",
                    variable=v_plang).pack(side="left", padx=(10, 0))

    row_label("Duration (minutes):")
    fd = ttk.Frame(f_kw)
    fd.grid(row=r, column=1, sticky="w"); r += 1
    v_min = tk.IntVar(value=s.min_minutes)
    v_max_min = tk.IntVar(value=s.max_minutes)
    ttk.Label(fd, text="from").pack(side="left")
    ttk.Spinbox(fd, from_=0, to=1000, textvariable=v_min, width=6).pack(side="left", padx=3)
    ttk.Label(fd, text="to").pack(side="left")
    ttk.Spinbox(fd, from_=0, to=1000, textvariable=v_max_min, width=6).pack(side="left", padx=3)
    ttk.Label(fd, text="(0 = no limit)", foreground="#555").pack(side="left")

    row_label("Mode:")
    v_mode = tk.StringVar(value=s.mode)
    fmo = ttk.Frame(f_kw)
    fmo.grid(row=r, column=1, sticky="w"); r += 1
    for val, lab in (("links", "Links only"), ("video", "Download video"),
                     ("audio", "Download audio")):
        ttk.Radiobutton(fmo, text=lab, value=val, variable=v_mode).pack(side="left")

    row_label("Max quality:")
    v_q = tk.StringVar(value=s.quality)
    ttk.Combobox(f_kw, textvariable=v_q, values=["360", "480", "720", "1080", "best"],
                 width=8, state="readonly").grid(row=r, column=1, sticky="w"); r += 1

    row_label("Max per playlist (0=all):")
    v_max = tk.IntVar(value=s.max_per_playlist)
    ttk.Spinbox(f_kw, from_=0, to=1000, textvariable=v_max, width=8).grid(
        row=r, column=1, sticky="w"); r += 1

    v_shorts = tk.BooleanVar(value=s.skip_shorts)
    v_dedupe = tk.BooleanVar(value=s.dedupe)
    v_subs = tk.BooleanVar(value=s.subtitles)
    fc = ttk.Frame(f_kw)
    fc.grid(row=r, column=0, columnspan=2, sticky="w", pady=4); r += 1
    ttk.Checkbutton(fc, text="Skip Shorts", variable=v_shorts).pack(side="left")
    ttk.Checkbutton(fc, text="Remove duplicates", variable=v_dedupe).pack(side="left", padx=8)
    ttk.Checkbutton(fc, text="Subtitles (ar/en)", variable=v_subs).pack(side="left")

    row_label("Output folder:")
    v_out = tk.StringVar(value=s.output_dir)
    fo = ttk.Frame(f_kw)
    fo.grid(row=r, column=1, sticky="ew"); r += 1
    fo.columnconfigure(0, weight=1)
    ttk.Entry(fo, textvariable=v_out).grid(row=0, column=0, sticky="ew")
    ttk.Button(fo, text="Browse", command=lambda: v_out.set(
        filedialog.askdirectory(initialdir=v_out.get()) or v_out.get())).grid(row=0, column=1)

    if not HAS_FFMPEG:
        ttk.Label(f_kw, text="ffmpeg not found: downloads limited, no mp3 conversion.",
                  foreground="#b45309").grid(row=r, column=0, columnspan=2, sticky="w")

    # ---------- buttons
    fb = ttk.Frame(main)
    fb.grid(row=2, column=0, columnspan=2, sticky="ew")
    btn_prev = ttk.Button(fb, text="Preview")
    btn_run = ttk.Button(fb, text="Start")
    btn_stop = ttk.Button(fb, text="Stop", state="disabled")
    btn_prev.pack(side="left")
    btn_run.pack(side="left", padx=6)
    btn_stop.pack(side="left")
    status = ttk.Label(fb, text="")
    status.pack(side="right")

    # ---------- log + results
    nb = ttk.Notebook(main)
    nb.grid(row=3, column=0, columnspan=2, sticky="nsew", pady=(6, 0))
    main.rowconfigure(3, weight=1)
    log = ScrolledText(nb, height=10, state="disabled")
    tree = ttk.Treeview(nb, columns=("ch", "pl", "title", "dur", "lang", "how", "url"),
                        show="headings")
    for col, lab, w in (("ch", "Channel", 130), ("pl", "Playlist / source", 200),
                        ("title", "Title", 340), ("dur", "Duration", 70),
                        ("lang", "Language", 70),
                        ("how", "Matched in", 90), ("url", "URL", 200)):
        tree.heading(col, text=lab)
        tree.column(col, width=w, anchor="w")
    nb.add(log, text="Log")
    nb.add(tree, text="Results")

    def read_settings() -> Settings:
        ns = Settings(
            sources=[l.strip() for l in txt_src.get("1.0", "end").splitlines() if l.strip()],
            topics=selected_topics(), custom_topics=dict(custom),
            include=split_words(e_inc.get()), exclude=split_words(e_exc.get()),
            match_on=v_match.get(), search_desc=v_desc.get(), channel_videos=v_chvid.get(),
            language=v_lang.get(), precise_lang=v_plang.get(),
            search_query=v_query.get().strip(), search_count=int(v_count.get() or 50),
            search_sort=v_sort.get(), min_minutes=int(v_min.get() or 0),
            max_minutes=int(v_max_min.get() or 0), mode=v_mode.get(), quality=v_q.get(),
            max_per_playlist=int(v_max.get() or 0), skip_shorts=v_shorts.get(),
            dedupe=v_dedupe.get(), subtitles=v_subs.get(), output_dir=v_out.get())
        ns.save()
        return ns

    def busy(on: bool):
        for b in (btn_prev, btn_run):
            b.config(state="disabled" if on else "normal")
        btn_stop.config(state="normal" if on else "disabled")
        status.config(text="Working..." if on else "")

    def start(preview: bool):
        try:
            ns = read_settings()
        except (tk.TclError, ValueError):
            messagebox.showwarning("Settings", "Check the number fields.")
            return
        if ns.min_minutes and ns.max_minutes and ns.min_minutes > ns.max_minutes:
            messagebox.showwarning("Duration", "'from' is larger than 'to'.")
            return
        if ns.mode != "links" and not preview:
            if not messagebox.askyesno("Download", "Start downloading the matching videos?"):
                return
        stop.clear()
        tree.delete(*tree.get_children())
        busy(True)
        log.config(state="normal")
        log.delete("1.0", "end")                 # fresh log for every run
        log.config(state="disabled")
        nb.select(log)

        def work():
            try:
                rows = Engine(ns, log=logq.put, stop=stop).run(preview_only=preview)
                logq.put(("ROWS", rows))
            except Stopped:
                logq.put("Stopped.")
            except Exception as ex:  # keep the GUI alive on network errors
                logq.put(f"Error: {ex}")
            finally:
                logq.put(("DONE", None))

        threading.Thread(target=work, daemon=True).start()

    def pump():
        try:
            while True:
                item = logq.get_nowait()
                if isinstance(item, tuple):
                    kind, data = item
                    if kind == "ROWS":
                        for row in data:
                            tree.insert("", "end", values=(row.channel, row.playlist, row.title,
                                                           fmt_dur(row.duration),
                                                           {"ar": "Arabic", "en": "English",
                                                            "other": "Other"}.get(row.lang, "?"),
                                                           row.matched_in, row.url))
                        nb.select(tree)
                    elif kind == "DONE":
                        busy(False)
                    continue
                log.config(state="normal")
                log.insert("end", str(item) + "\n")
                log.see("end")
                log.config(state="disabled")
        except queue.Empty:
            pass
        root.after(150, pump)

    def on_close():
        try:
            read_settings()                 # keep your topics and choices
        except Exception:
            pass
        root.destroy()

    btn_prev.config(command=lambda: start(True))
    btn_run.config(command=lambda: start(False))
    btn_stop.config(command=stop.set)
    root.protocol("WM_DELETE_WINDOW", on_close)
    pump()
    root.mainloop()


# --------------------------------------------------------------------------- CLI
def run_cli(argv):
    s = Settings.load()
    p = argparse.ArgumentParser(description="Extract links or download YouTube videos.")
    p.add_argument("--cli", action="store_true", help="use the command line instead of the GUI")
    p.add_argument("--source", action="append", help="channel/playlist URL (repeatable)")
    p.add_argument("--no-sources", action="store_true", help="ignore saved URLs (search only)")
    p.add_argument("--search", help="YouTube-wide search text (use | for several)")
    p.add_argument("--search-count", type=int, help="results per search (default 50)")
    p.add_argument("--newest", action="store_true", help="sort search results by date")
    p.add_argument("--channel-videos", action="store_true", help="also scan channels' Videos tab")
    p.add_argument("--topic", action="append", help="topic name (repeatable)")
    p.add_argument("--add-topic", metavar="NAME:kw1,kw2", help="save a topic of your own")
    p.add_argument("--remove-topic", metavar="NAME", help="delete a topic of your own")
    p.add_argument("--include", help="comma-separated keywords")
    p.add_argument("--exclude", help="comma-separated keywords to skip")
    p.add_argument("--match-on", choices=["playlist", "video", "both"])
    p.add_argument("--desc", action="store_true", help="also search video descriptions (slow)")
    p.add_argument("--lang", choices=["ar", "en", "both"], help="video language filter")
    p.add_argument("--precise-lang", action="store_true",
                   help="ask YouTube for each video's language instead of guessing from the title")
    p.add_argument("--min-minutes", type=int)
    p.add_argument("--max-minutes", type=int)
    p.add_argument("--mode", choices=["links", "video", "audio"])
    p.add_argument("--quality", choices=["360", "480", "720", "1080", "best"])
    p.add_argument("--max", type=int, help="max videos per playlist (0 = all)")
    p.add_argument("--keep-shorts", action="store_true")
    p.add_argument("--subtitles", action="store_true")
    p.add_argument("--out", help="output folder")
    p.add_argument("--preview", action="store_true", help="only list matches, save nothing")
    p.add_argument("--list-topics", action="store_true")
    a = p.parse_args(argv)

    if a.add_topic:
        name, _, words = a.add_topic.partition(":")
        name, kws = name.strip(), split_words(words)
        if not name or not kws:
            sys.exit('Use:  --add-topic "Name:keyword1,keyword2"')
        if name in BUILTIN_TOPICS:
            sys.exit("A built-in topic already has this name.")
        s.custom_topics[name] = kws
        s.save()
        print(f"Saved topic: {name}: {', '.join(kws)}")
        return
    if a.remove_topic:
        if a.remove_topic in BUILTIN_TOPICS:
            sys.exit("Built-in topics can't be removed.")
        if s.custom_topics.pop(a.remove_topic, None) is None:
            sys.exit("No topic of yours has that name.")
        s.save()
        print(f"Removed topic: {a.remove_topic}")
        return
    if a.list_topics:
        for t, words in s.all_topics().items():
            mark = CUSTOM_MARK if t in s.custom_topics else "- "
            sel = "  [selected]" if t in s.topics else ""
            print(f"{mark}{t}: {', '.join(words)}{sel}")
        return

    if a.topic:
        unknown = [t for t in a.topic if t not in s.all_topics()]
        if unknown:
            sys.exit(f"Unknown topic(s): {', '.join(unknown)}  (see --list-topics)")
    if a.no_sources: s.sources = []
    if a.source: s.sources = a.source
    if a.search is not None: s.search_query = a.search
    if a.search_count: s.search_count = a.search_count
    if a.newest: s.search_sort = "newest"
    if a.channel_videos: s.channel_videos = True
    if a.topic: s.topics = a.topic
    if a.include is not None: s.include = split_words(a.include)
    if a.exclude is not None: s.exclude = split_words(a.exclude)
    if a.match_on: s.match_on = a.match_on
    if a.desc: s.search_desc = True
    if a.lang: s.language = a.lang
    if a.precise_lang: s.precise_lang = True
    if a.min_minutes is not None: s.min_minutes = a.min_minutes
    if a.max_minutes is not None: s.max_minutes = a.max_minutes
    if a.mode: s.mode = a.mode
    if a.quality: s.quality = a.quality
    if a.max is not None: s.max_per_playlist = a.max
    if a.keep_shorts: s.skip_shorts = False
    if a.subtitles: s.subtitles = True
    if a.out: s.output_dir = a.out

    try:
        rows = Engine(s).run(preview_only=a.preview)
    except KeyboardInterrupt:
        print("\nStopped.")
        return
    if a.preview:
        for n, r in enumerate(rows, 1):
            print(f"{n:4d}. [{r.channel} / {r.playlist}] {r.title} "
                  f"({fmt_dur(r.duration)}, {r.lang or '?'}, {r.matched_in})  {r.url}")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        run_cli(sys.argv[1:])
    else:
        try:
            run_gui()
        except ImportError:
            print("Tkinter is not installed (sudo apt install python3-tk). Using CLI.\n")
            run_cli(["-h"])
