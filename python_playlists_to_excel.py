"""
Extract Python-related playlist videos from YouTube channels into an Excel file.

Setup (one time):
    pip install yt-dlp openpyxl

Run:
    python python_playlists_to_excel.py          # Python playlists only
    python python_playlists_to_excel.py --all    # every playlist of every channel

Output: python_videos.xlsx (same folder), ordered by channel, then playlist, then video.
"""
import re
import sys

import yt_dlp
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# Channels and playlists in the order you gave them
SOURCES = [
    "https://www.youtube.com/@freecodecamp/playlists",
    "https://www.youtube.com/@coreyms/playlists",
    "https://www.youtube.com/@ArjanCodes/playlists",
    "https://www.youtube.com/@mCoding/playlists",
    "https://www.youtube.com/@TechWithTim/playlists",
    "https://www.youtube.com/@realpython/playlists",
    "https://www.youtube.com/@sentdex/playlists",
    "https://www.youtube.com/playlist?list=PLDoPjvoNmBAyE_gei5d18qkfIe-Z8mocs",
]

# A playlist counts as "Python" if its title matches one of these words
PYTHON_WORDS = [
    "python", "pythonista", "بايثون", "django", "flask", "fastapi", "pandas", "numpy",
    "matplotlib", "tkinter", "pygame", "pytorch", "tensorflow", "keras", "scikit",
    "sklearn", "selenium", "beautiful soup", "beautifulsoup", "opencv", "kivy",
    "discord", "jupyter", "pytest", "asyncio", "asgi", "qiskit", "data analysis",
    "data science", "machine learning", "deep learning", "neural network",
    "software design", "code smells", "code roast", "tuesday tips", "under the hood",
    "programming concepts", "software testing", "packages",
]

ALL = "--all" in sys.argv

QUIET = {"quiet": True, "no_warnings": True, "extract_flat": True,
         "skip_download": True, "ignoreerrors": True}


def is_python(title: str) -> bool:
    t = (title or "").lower()
    return any(w in t for w in PYTHON_WORDS)


def flat(url: str):
    with yt_dlp.YoutubeDL(QUIET) as ydl:
        return ydl.extract_info(url, download=False) or {}


def playlist_rows(pl_url: str, channel_hint: str = ""):
    info = flat(pl_url)
    pl_title = info.get("title", "")
    channel = channel_hint or info.get("channel") or info.get("uploader") or ""
    rows = []
    for e in info.get("entries") or []:
        if not e or not e.get("id"):
            continue
        rows.append((channel, pl_title, e.get("title", ""),
                     f"https://www.youtube.com/watch?v={e['id']}"))
    return rows


def main():
    rows, seen_pl = [], set()
    for src in SOURCES:
        if "playlist?list=" in src:
            pid = re.search(r"list=([\w-]+)", src).group(1)
            if pid not in seen_pl:
                seen_pl.add(pid)
                print("Playlist:", pid)
                rows += playlist_rows(src)
            continue

        info = flat(src)
        channel = info.get("channel") or info.get("uploader") or src
        playlists = [e for e in (info.get("entries") or []) if e and e.get("id")]
        print(f"{channel}: {len(playlists)} playlists")
        for p in playlists:
            title = p.get("title", "")
            if p["id"] in seen_pl or not (ALL or is_python(title)):
                continue
            seen_pl.add(p["id"])
            print("   ->", title)
            rows += playlist_rows(f"https://www.youtube.com/playlist?list={p['id']}", channel)

    wb = Workbook()
    ws = wb.active
    ws.title = "Python videos"
    ws.sheet_view.rightToLeft = False
    headers = ["#", "اسم القناة", "قائمة التشغيل", "عنوان الفيديو", "رابط الفيديو"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="306998")
        c.alignment = Alignment(horizontal="center")
    for i, (ch, pl, title, url) in enumerate(rows, 1):
        ws.append([i, ch, pl, title, url])
        ws.cell(row=i + 1, column=5).hyperlink = url
        ws.cell(row=i + 1, column=5).font = Font(color="0563C1", underline="single")
    for col, w in zip("ABCDE", (7, 22, 40, 70, 45)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save("python_videos.xlsx")
    print(f"\nDone: {len(rows)} videos -> python_videos.xlsx")


if __name__ == "__main__":
    main()
