"""Fetch video entries from a YouTube playlist.

This module can be imported or used as a small CLI:

    python playlist_videos.py "https://www.youtube.com/playlist?list=..."
    python playlist_videos.py PLxxxxxxxx --json
"""

import argparse
import json
import re
import sys
from io import BytesIO
from typing import Any, Dict, List, Optional
from urllib.parse import parse_qs, quote_plus, urlparse

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover - handled at runtime for app users.
    Workbook = None
    Font = None
    PatternFill = None
    get_column_letter = None

try:
    from yt_dlp import YoutubeDL
except ImportError:  # pragma: no cover - handled at runtime for CLI users.
    YoutubeDL = None


MIN_TRUSTED_FOLLOWERS = 50000
MIN_VIEWER_VALIDATION = 10000
MIN_RECOMMENDATION_SCORE = 45


def configure_console_encoding() -> None:
    """Prefer UTF-8 stdout/stderr so playlist titles print cleanly on Windows."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8")
            except ValueError:
                pass


def extract_playlist_id(value: str) -> Optional[str]:
    """Return the playlist ID from a raw ID or a YouTube URL."""
    parsed = urlparse(value)

    if parsed.scheme and parsed.netloc:
        query_params = parse_qs(parsed.query)
        playlist_ids = query_params.get("list")
        if playlist_ids:
            return playlist_ids[0]
        return None

    candidate = value.strip()
    return candidate or None


def build_playlist_url(value: str) -> str:
    """Normalize a playlist ID or URL to a YouTube playlist URL."""
    playlist_id = extract_playlist_id(value)
    if not playlist_id:
        raise ValueError(
            "Could not find a playlist ID. Pass a playlist URL or a raw playlist ID."
        )

    return "https://www.youtube.com/playlist?list={0}".format(quote_plus(playlist_id))


def build_video_url(video_id: Optional[str]) -> Optional[str]:
    """Build a YouTube watch URL from a video ID."""
    if not video_id:
        return None
    return "https://www.youtube.com/watch?v={0}".format(video_id)


def normalize_entry(entry: Dict[str, Any], fallback_index: int) -> Dict[str, Any]:
    """Map yt-dlp playlist entry data to a stable response shape."""
    video_id = entry.get("id") or entry.get("url")
    playlist_index = entry.get("playlist_index") or fallback_index
    video_url = build_video_url(video_id)

    return {
        "position": playlist_index,
        "video_id": video_id,
        "title": entry.get("title"),
        "video_url": video_url,
        "channel": entry.get("channel") or entry.get("uploader"),
        "duration_seconds": entry.get("duration"),
        "availability": entry.get("availability"),
    }


def tokenize_text(value: Optional[str]) -> List[str]:
    """Split free text into normalized search tokens."""
    if not value:
        return []
    return re.findall(r"[a-z0-9]+", value.lower())


def build_search_queries(topic: str) -> List[str]:
    """Generate a small set of related search phrases for a topic."""
    clean_topic = (topic or "").strip()
    if not clean_topic:
        return []

    queries = [clean_topic]

    tokens = clean_topic.split()
    if len(tokens) == 2:
        reversed_topic = "{0} {1}".format(tokens[1], tokens[0])
        if reversed_topic.lower() not in [query.lower() for query in queries]:
            queries.append(reversed_topic)

    expansions = [
        "{0} tutorial".format(clean_topic),
        "{0} workflow".format(clean_topic),
        "{0} tips".format(clean_topic),
        "{0} tricks".format(clean_topic),
    ]
    for query in expansions:
        if query.lower() not in [item.lower() for item in queries] and len(queries) < 5:
            queries.append(query)

    return queries[:5]


def format_number(value: Optional[int]) -> str:
    """Render large integers in a compact human-readable form."""
    if value is None:
        return ""

    numeric_value = int(value)
    absolute_value = abs(numeric_value)
    if absolute_value >= 1000000:
        compact = "{0:.1f}".format(numeric_value / 1000000.0).rstrip("0").rstrip(".")
        return "{0}M".format(compact)
    if absolute_value >= 1000:
        compact = "{0:.1f}".format(numeric_value / 1000.0).rstrip("0").rstrip(".")
        return "{0}K".format(compact)
    return str(numeric_value)


def format_upload_date(upload_date: Optional[str]) -> str:
    """Render upload dates from YYYYMMDD into YYYY-MM-DD."""
    if not upload_date or len(upload_date) != 8:
        return upload_date or ""
    return "{0}-{1}-{2}".format(upload_date[0:4], upload_date[4:6], upload_date[6:8])


def normalize_search_entry(entry: Dict[str, Any], fallback_index: int) -> Dict[str, Any]:
    """Map yt-dlp search result data to a stable response shape."""
    video_id = entry.get("id") or entry.get("url")
    video_url = entry.get("webpage_url") or build_video_url(video_id)
    description = entry.get("description")

    return {
        "position": fallback_index,
        "video_id": video_id,
        "title": entry.get("title"),
        "video_url": video_url,
        "channel": entry.get("channel") or entry.get("uploader"),
        "channel_is_verified": bool(entry.get("channel_is_verified")),
        "channel_follower_count": entry.get("channel_follower_count"),
        "duration_seconds": entry.get("duration"),
        "view_count": entry.get("view_count"),
        "like_count": entry.get("like_count"),
        "comment_count": entry.get("comment_count"),
        "availability": entry.get("availability"),
        "upload_date": entry.get("upload_date"),
        "live_status": entry.get("live_status"),
        "description": description[:280] if isinstance(description, str) else description,
    }


def score_search_video(video: Dict[str, Any], query: str) -> Dict[str, Any]:
    """Score a topic-search video using relevance, trust, and engagement signals."""
    score = 0
    notes = []
    blockers = []

    query_tokens = set(tokenize_text(query))
    title_tokens = set(tokenize_text(video.get("title")))
    description_tokens = set(tokenize_text(video.get("description")))
    matched_terms = sorted(query_tokens & (title_tokens | description_tokens))
    exact_query_match = query.strip() and query.strip().lower() in (
        (video.get("title") or "").lower()
    )

    if matched_terms:
        score += min(len(matched_terms) * 7, 28)
        notes.append("Matched topic terms: {0}".format(", ".join(matched_terms[:5])))
    if exact_query_match:
        score += 12
        notes.append("Strong title match to the topic prompt")

    availability = video.get("availability")
    if availability not in (None, "public"):
        blockers.append("Video is not public")

    live_status = video.get("live_status")
    if live_status not in (None, "not_live"):
        blockers.append("Live or upcoming videos are excluded")

    if video.get("channel_is_verified"):
        score += 22
        notes.append("Verified channel")
    else:
        score -= 6

    follower_count = video.get("channel_follower_count")
    if follower_count is None:
        notes.append("Subscriber count unavailable")
    elif follower_count >= 1000000:
        score += 20
        notes.append("Large established audience")
    elif follower_count >= 100000:
        score += 14
        notes.append("Established audience")
    elif follower_count >= MIN_TRUSTED_FOLLOWERS:
        score += 10
        notes.append("Solid subscriber base")
    elif not video.get("channel_is_verified"):
        blockers.append(
            "Channel is neither verified nor above {0} followers".format(
                MIN_TRUSTED_FOLLOWERS
            )
        )

    view_count = video.get("view_count")
    if view_count is None:
        blockers.append("View count unavailable")
    elif view_count >= 1000000:
        score += 20
        notes.append("Very strong viewer interest")
    elif view_count >= 100000:
        score += 14
        notes.append("Strong viewer interest")
    elif view_count >= MIN_VIEWER_VALIDATION:
        score += 8
        notes.append("Meaningful viewer interest")
    else:
        blockers.append(
            "Too little viewer validation ({0} views)".format(view_count)
        )

    like_count = video.get("like_count")
    comment_count = video.get("comment_count")
    visible_engagement = False

    if like_count is not None:
        visible_engagement = True
        if like_count >= 5000:
            score += 10
            notes.append("Strong public like count")
        elif like_count >= 500:
            score += 7
            notes.append("Healthy public like count")
        elif like_count >= 100:
            score += 4
        else:
            blockers.append("Public like count is very low")

    if comment_count is not None:
        visible_engagement = True
        if comment_count >= 1000:
            score += 8
            notes.append("Highly active comment section")
        elif comment_count >= 100:
            score += 5
            notes.append("Active comment section")
        elif comment_count >= 20:
            score += 3
        else:
            blockers.append("Comment activity is too low")

    if not visible_engagement:
        notes.append("Public like/comment counts are unavailable from YouTube metadata")
        if not view_count or view_count < 100000:
            blockers.append(
                "Not enough public engagement evidence when likes/comments are hidden"
            )

    duration_seconds = video.get("duration_seconds")
    if duration_seconds is not None and duration_seconds < 60:
        score -= 5
        notes.append("Very short video")

    recommended = not blockers and score >= MIN_RECOMMENDATION_SCORE
    if recommended:
        notes.append("Passed trust and viewer-appreciation screening")

    evaluated = dict(video)
    evaluated.update(
        {
            "recommendation_score": score,
            "screening_notes": notes,
            "screening_summary": " | ".join(notes),
            "blockers": blockers,
            "is_recommended": recommended,
        }
    )
    return evaluated


def search_topic_videos(
    query: str, max_results: int = 10, candidate_pool: int = 20
) -> Dict[str, Any]:
    """Search YouTube for a topic and return only screened, recommended videos."""
    if YoutubeDL is None:
        raise RuntimeError(
            "Missing dependency 'yt-dlp'. Install it with: pip install -r requirements.txt"
        )

    topic = (query or "").strip()
    if not topic:
        raise ValueError("Enter a topic prompt to search for YouTube videos.")

    ydl_options = {
        "quiet": True,
        "no_warnings": True,
        "skip_download": True,
        "ignoreerrors": True,
        "extract_flat": "in_playlist",
    }
    candidate_queries = build_search_queries(topic)
    executed_queries = []
    candidates = []
    seen_video_ids = set()
    per_query_pool = max(6, min(candidate_pool, 10))
    early_stop_target = max(2, min(max_results, 4))

    with YoutubeDL(ydl_options) as ydl:
        for search_phrase in candidate_queries:
            executed_queries.append(search_phrase)
            search_query = "ytsearch{0}:{1}".format(per_query_pool, search_phrase)
            info = ydl.extract_info(search_query, download=False)
            raw_entries = info.get("entries") or []
            for entry in raw_entries:
                if not entry:
                    continue
                video_id = entry.get("id") or entry.get("url")
                if video_id and video_id in seen_video_ids:
                    continue
                if video_id:
                    seen_video_ids.add(video_id)
                normalized = normalize_search_entry(entry, len(candidates) + 1)
                candidates.append(score_search_video(normalized, topic))

            recommended_count = len(
                [video for video in candidates if video.get("is_recommended")]
            )
            if recommended_count >= early_stop_target and len(candidates) >= per_query_pool:
                break
            if len(candidates) >= candidate_pool * 2:
                break

    recommended_videos = [
        video for video in candidates if video.get("is_recommended")
    ]
    recommended_videos.sort(
        key=lambda video: (
            -(video.get("recommendation_score", 0) or 0),
            -(video.get("view_count", 0) or 0),
            video.get("position", 0) or 0,
        ),
    )

    filtered_videos = recommended_videos[:max_results]
    return {
        "query": topic,
        "queries_used": executed_queries,
        "candidate_count": len(candidates),
        "video_count": len(filtered_videos),
        "excluded_count": max(len(candidates) - len(filtered_videos), 0),
        "heuristics_note": (
            "Results are filtered conservatively using channel verification, "
            "subscriber scale, view count, and public likes/comments when YouTube exposes them."
        ),
        "videos": filtered_videos,
    }


def format_duration(duration_seconds: Optional[int]) -> str:
    """Render seconds as HH:MM:SS or MM:SS for display."""
    if duration_seconds is None:
        return ""

    total_seconds = int(duration_seconds)
    hours, remainder = divmod(total_seconds, 3600)
    minutes, seconds = divmod(remainder, 60)
    if hours:
        return "{0}:{1:02d}:{2:02d}".format(hours, minutes, seconds)
    return "{0}:{1:02d}".format(minutes, seconds)


def list_playlist_videos(playlist: str) -> Dict[str, Any]:
    """Fetch videos from a YouTube playlist and return serializable metadata."""
    if YoutubeDL is None:
        raise RuntimeError(
            "Missing dependency 'yt-dlp'. Install it with: pip install -r requirements.txt"
        )

    playlist_url = build_playlist_url(playlist)
    ydl_options = {
        "quiet": True,
        "no_warnings": True,
        "skip_download": True,
        "extract_flat": "in_playlist",
        "ignoreerrors": True,
        "noplaylist": False,
    }

    with YoutubeDL(ydl_options) as ydl:
        info = ydl.extract_info(playlist_url, download=False)

    if not info:
        raise RuntimeError("No playlist information was returned by yt-dlp.")

    raw_entries = info.get("entries") or []
    videos = []
    for index, entry in enumerate(raw_entries, start=1):
        if not entry:
            continue
        videos.append(normalize_entry(entry, index))

    return {
        "playlist_id": info.get("id") or extract_playlist_id(playlist_url),
        "playlist_title": info.get("title"),
        "playlist_url": playlist_url,
        "video_count": len(videos),
        "videos": videos,
    }


def build_safe_excel_filename(base_name: Any, fallback_name: str) -> str:
    """Generate a filesystem-safe Excel filename stem."""
    base_text = str(base_name or fallback_name)
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", base_text).strip("._")
    if not safe_name:
        safe_name = fallback_name
    return safe_name[:80]


def build_excel_filename(playlist_data: Dict[str, Any]) -> str:
    """Generate a filesystem-safe Excel filename from playlist metadata."""
    base_name = (
        playlist_data.get("playlist_title")
        or playlist_data.get("playlist_id")
        or "youtube_playlist"
    )
    return "{0}_videos.xlsx".format(
        build_safe_excel_filename(base_name, "youtube_playlist")
    )


def build_search_excel_filename(search_data: Dict[str, Any]) -> str:
    """Generate a filesystem-safe Excel filename from a search query."""
    base_name = search_data.get("query") or "youtube_search"
    return "{0}_recommended_videos.xlsx".format(
        build_safe_excel_filename(base_name, "youtube_search")
    )


def style_worksheet_header(worksheet) -> None:
    """Apply the shared header style for exported worksheets."""
    header_fill = PatternFill(fill_type="solid", fgColor="D96C47")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font


def autosize_worksheet_columns(worksheet) -> None:
    """Resize worksheet columns to fit the exported content."""
    for column_index, column_cells in enumerate(worksheet.columns, start=1):
        max_length = 0
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        column_letter = get_column_letter(column_index)
        worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 48)


def add_hyperlink_if_present(worksheet, row_number: int, column_number: int) -> None:
    """Turn a URL cell into a clickable hyperlink when a value is present."""
    url_cell = worksheet.cell(row=row_number, column=column_number)
    if url_cell.value:
        url_cell.hyperlink = url_cell.value
        url_cell.style = "Hyperlink"


def create_playlist_workbook(playlist_data: Dict[str, Any]):
    """Build an Excel workbook for playlist videos."""
    if Workbook is None:
        raise RuntimeError(
            "Missing dependency 'openpyxl'. Install it with: pip install -r requirements.txt"
        )

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Playlist Videos"
    worksheet.freeze_panes = "A2"

    headers = [
        "Position",
        "Title",
        "Video ID",
        "Video URL",
        "Channel",
        "Duration",
        "Duration (seconds)",
        "Availability",
    ]
    worksheet.append(headers)
    style_worksheet_header(worksheet)

    for video in playlist_data.get("videos", []):
        worksheet.append(
            [
                video.get("position"),
                video.get("title"),
                video.get("video_id"),
                video.get("video_url"),
                video.get("channel"),
                format_duration(video.get("duration_seconds")),
                video.get("duration_seconds"),
                video.get("availability"),
            ]
        )
        add_hyperlink_if_present(worksheet, worksheet.max_row, 4)

    autosize_worksheet_columns(worksheet)

    return workbook


def playlist_workbook_bytes(playlist_data: Dict[str, Any]) -> BytesIO:
    """Serialize a playlist workbook to an in-memory byte stream."""
    workbook = create_playlist_workbook(playlist_data)
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def create_search_workbook(search_data: Dict[str, Any]):
    """Build an Excel workbook for topic-search results."""
    if Workbook is None:
        raise RuntimeError(
            "Missing dependency 'openpyxl'. Install it with: pip install -r requirements.txt"
        )

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Recommended Videos"
    worksheet.freeze_panes = "A2"

    headers = [
        "Position",
        "Title",
        "Channel",
        "Verified Channel",
        "Channel Followers",
        "View Count",
        "Like Count",
        "Comment Count",
        "Upload Date",
        "Duration",
        "Duration (seconds)",
        "Video ID",
        "Video URL",
        "Recommendation Score",
        "Why Included",
        "Search Query",
    ]
    worksheet.append(headers)
    style_worksheet_header(worksheet)

    for video in search_data.get("videos", []):
        worksheet.append(
            [
                video.get("position"),
                video.get("title"),
                video.get("channel"),
                "Yes" if video.get("channel_is_verified") else "No",
                video.get("channel_follower_count"),
                video.get("view_count"),
                video.get("like_count"),
                video.get("comment_count"),
                format_upload_date(video.get("upload_date")),
                format_duration(video.get("duration_seconds")),
                video.get("duration_seconds"),
                video.get("video_id"),
                video.get("video_url"),
                video.get("recommendation_score"),
                video.get("screening_summary"),
                search_data.get("query"),
            ]
        )
        add_hyperlink_if_present(worksheet, worksheet.max_row, 13)

    autosize_worksheet_columns(worksheet)
    return workbook


def search_workbook_bytes(search_data: Dict[str, Any]) -> BytesIO:
    """Serialize a search-results workbook to an in-memory byte stream."""
    workbook = create_search_workbook(search_data)
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="List the videos inside a YouTube playlist."
    )
    parser.add_argument(
        "playlist",
        help="A YouTube playlist URL or raw playlist ID.",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="Print the results as formatted JSON.",
    )
    return parser


def main() -> int:
    configure_console_encoding()
    parser = build_parser()
    args = parser.parse_args()

    try:
        result = list_playlist_videos(args.playlist)
    except Exception as exc:
        print("Error: {0}".format(exc), file=sys.stderr)
        return 1

    if args.json:
        print(json.dumps(result, indent=2, ensure_ascii=True))
        return 0

    print("Playlist: {0}".format(result["playlist_title"] or "Unknown"))
    print("Videos found: {0}".format(result["video_count"]))
    for video in result["videos"]:
        title = video["title"] or "Untitled"
        print("{0}. {1}".format(video["position"], title))
        print("   {0}".format(video["video_url"] or "No video URL"))

    return 0


if __name__ == "__main__":
    sys.exit(main())
