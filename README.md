# YouTube Playlist Video Reader

Small Python project for fetching the individual videos inside a YouTube playlist.
It includes:

- a CLI for quick checks
- a Flask web interface for browsing playlists
- Excel export for downloading the playlist contents

## Setup

```powershell
pip install -r requirements.txt
```

`yt-dlp` still works in this environment on Python 3.7, but it now recommends Python 3.8+ for future compatibility.

## Web App

Start the local server:

```powershell
python app.py
```

Then open `http://127.0.0.1:5000/` in your browser, paste a playlist URL or ID,
and use the **Download Excel** button after the playlist loads.

You can also paste a free-text topic prompt like `best python tutorial for beginners`
into the topic search box. The app will search YouTube and keep only videos that pass
conservative screening based on:

- topic relevance
- verified or established channels
- strong view counts
- public like/comment counts when YouTube exposes them

If YouTube does not expose public like or comment counts for a candidate, the app falls
back to stronger channel-trust and view-count thresholds instead of pretending that data exists.
The screened search results can also be downloaded directly as Excel from the search summary.

## CLI Usage

Pass either a full playlist URL or a raw playlist ID:

```powershell
python playlist_videos.py "https://www.youtube.com/playlist?list=PL590L5WQmH8fJ54FvDUO8wJxOdk_3wR0x"
python playlist_videos.py PL590L5WQmH8fJ54FvDUO8wJxOdk_3wR0x --json
```

## Import In Other Code

```python
from playlist_videos import list_playlist_videos, playlist_workbook_bytes

data = list_playlist_videos("PL590L5WQmH8fJ54FvDUO8wJxOdk_3wR0x")
for video in data["videos"]:
    print(video["title"], video["video_url"])

excel_file = playlist_workbook_bytes(data)
```
