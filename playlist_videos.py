"""Fetch video entries from a YouTube playlist.

This module can be imported or used as a small CLI:

    python playlist_videos.py "https://www.youtube.com/playlist?list=..."
    python playlist_videos.py PLxxxxxxxx --json
"""

import argparse
import html
import json
import re
import sys
from collections import Counter
from io import BytesIO
from typing import Any, Dict, List, Optional
from urllib.parse import parse_qs, quote, quote_plus, urlencode, urlparse
from urllib.request import Request, urlopen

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
MIN_BOOK_DOWNLOADS = 25
MIN_BOOK_RECOMMENDATION_SCORE = 34

COMMON_STOPWORDS = {
    "a",
    "an",
    "and",
    "at",
    "by",
    "for",
    "from",
    "how",
    "in",
    "into",
    "of",
    "on",
    "or",
    "the",
    "to",
    "with",
}
BOOK_QUERY_STOPWORDS = COMMON_STOPWORDS | {
    "advanced",
    "all",
    "basics",
    "beginner",
    "beginners",
    "best",
    "book",
    "books",
    "class",
    "course",
    "courses",
    "deep",
    "explained",
    "guide",
    "handbook",
    "learn",
    "masterclass",
    "playlist",
    "prompt",
    "reference",
    "search",
    "series",
    "tips",
    "topic",
    "topics",
    "training",
    "tutorial",
    "tutorials",
    "video",
    "videos",
    "workflow",
}
BLOCKED_BOOK_TERMS = (
    "bulletin",
    "cd-rom",
    "coverdisk",
    "crack",
    "dvd-rom",
    "journal",
    "keygen",
    "magazine",
    "newsletter",
    "serial number",
    "torrent",
    "warez",
)
ARCHIVE_SOURCE_NAME = "Internet Archive"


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


def dedupe_texts(values: List[str], limit: int = 5) -> List[str]:
    """Return unique strings in original order, ignoring case."""
    unique_values = []
    seen_values = set()
    for value in values:
        normalized = value.strip()
        if not normalized:
            continue
        marker = normalized.lower()
        if marker in seen_values:
            continue
        seen_values.add(marker)
        unique_values.append(normalized)
        if len(unique_values) >= limit:
            break
    return unique_values


def build_book_search_queries(topic: str) -> List[str]:
    """Generate a small set of book-focused search phrases for a topic."""
    clean_topic = (topic or "").strip()
    if not clean_topic:
        return []

    tokens = clean_topic.split()
    candidates = [clean_topic]
    if len(tokens) == 2:
        candidates.append("{0} {1}".format(tokens[1], tokens[0]))

    candidates.extend(
        [
            "{0} book".format(clean_topic),
            "{0} guide".format(clean_topic),
            "{0} handbook".format(clean_topic),
            "{0} reference".format(clean_topic),
        ]
    )
    return dedupe_texts(candidates)


def extract_relevant_tokens(
    value: Optional[str], stopwords: Optional[set] = None
) -> List[str]:
    """Return topic-bearing tokens with common filler words removed."""
    stopwords = stopwords or set()
    raw_tokens = tokenize_text(value)
    filtered_tokens = [
        token for token in raw_tokens if token not in stopwords and len(token) > 1
    ]
    return filtered_tokens or raw_tokens


def join_text_values(value: Any) -> str:
    """Normalize strings and string-lists into a compact display value."""
    if isinstance(value, list):
        parts = [str(item).strip() for item in value if str(item).strip()]
        return ", ".join(parts)
    if value is None:
        return ""
    return str(value).strip()


def clean_text_snippet(value: Any, limit: int = 240) -> str:
    """Strip HTML and collapse whitespace for descriptions and notes."""
    text = join_text_values(value)
    if not text:
        return ""
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)
    text = re.sub(r"\s+", " ", text).strip()
    if len(text) > limit:
        text = "{0}...".format(text[: limit - 3].rstrip())
    return text


def fetch_json_response(url: str, params: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Load JSON from a remote endpoint with a stable user agent."""
    target_url = url
    if params:
        target_url = "{0}?{1}".format(url, urlencode(params, doseq=True))
    request = Request(
        target_url,
        headers={
            "Accept": "application/json",
            "User-Agent": "youtube-research/1.0 (+https://archive.org)",
        },
    )
    with urlopen(request, timeout=20) as response:
        return json.load(response)


def search_archive_books(query: str, rows: int = 8) -> List[Dict[str, Any]]:
    """Search Internet Archive texts for book-like matches."""
    payload = fetch_json_response(
        "https://archive.org/advancedsearch.php",
        params={
            "q": "({0}) AND mediatype:texts".format(query),
            "fl[]": [
                "identifier",
                "title",
                "creator",
                "year",
                "downloads",
                "subject",
                "publisher",
            ],
            "sort[]": "downloads desc",
            "rows": rows,
            "page": 1,
            "output": "json",
        },
    )
    return payload.get("response", {}).get("docs", [])


def build_archive_details_url(identifier: str) -> str:
    """Build an Internet Archive details page URL."""
    return "https://archive.org/details/{0}".format(quote(identifier, safe=""))


def build_archive_pdf_url(identifier: str, file_name: str) -> str:
    """Build a direct Internet Archive PDF download URL."""
    return "https://archive.org/download/{0}/{1}".format(
        quote(identifier, safe=""), quote(file_name, safe="")
    )


def extract_archive_pdf_file(files: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """Pick the strongest public PDF candidate from Internet Archive file metadata."""
    candidates = []
    for item in files:
        file_name = item.get("name") or ""
        if not file_name.lower().endswith(".pdf"):
            continue
        file_format = (item.get("format") or "").lower()
        source = (item.get("source") or "").lower()
        if item.get("private"):
            continue
        if "encrypted" in file_name.lower() or "encrypted" in file_format:
            continue
        score = 0
        if "text pdf" in file_format or file_format == "pdf":
            score += 3
        elif "pdf" in file_format:
            score += 2
        if source == "original":
            score += 1
        candidates.append((score, item))

    if not candidates:
        return None

    candidates.sort(
        key=lambda candidate: (-candidate[0], (candidate[1].get("name") or "").lower())
    )
    return candidates[0][1]


def extract_archive_pdf_name(files: List[Dict[str, Any]]) -> Optional[str]:
    """Return the chosen public PDF filename when one exists."""
    pdf_file = extract_archive_pdf_file(files)
    if not pdf_file:
        return None
    return pdf_file.get("name")


def is_truthy_flag(value: Any) -> bool:
    """Interpret common API truthy flags consistently."""
    return str(value or "").strip().lower() in {"1", "true", "yes"}


def parse_year_value(value: Any) -> int:
    """Extract a sortable year from string-like metadata."""
    match = re.search(r"(19|20)\d{2}", str(value or ""))
    if not match:
        return 0
    return int(match.group(0))


def validate_pdf_download_url(url: Optional[str]) -> bool:
    """Confirm that a direct PDF link is publicly downloadable."""
    if not url:
        return False

    request_headers = {"User-Agent": "youtube-research/1.0 (+https://archive.org)"}
    checks = [
        Request(url, method="HEAD", headers=request_headers),
        Request(url, headers=dict(request_headers, Range="bytes=0-0")),
    ]
    for request in checks:
        try:
            with urlopen(request, timeout=20) as response:
                content_type = (response.headers.get("Content-Type") or "").lower()
                if "application/pdf" in content_type:
                    return True
        except Exception:
            continue
    return False


def normalize_book_family_key(title: Optional[str]) -> str:
    """Collapse edition markers so related book versions group together."""
    key = (title or "").lower()
    key = key.split(":", 1)[0]
    key = re.sub(r"\b(?:cs|cc)\d+\b", " ", key)
    key = re.sub(r"\b(?:19|20)\d{2}\b", " ", key)
    key = re.sub(
        r"\b(?:\d+(?:st|nd|rd|th)|first|second|third|fourth|fifth|sixth)\s+edition\b",
        " ",
        key,
    )
    key = re.sub(r"\b(?:edition|revised|updated|version)\b", " ", key)
    key = re.sub(r"[^a-z0-9]+", " ", key)
    return re.sub(r"\s+", " ", key).strip()


def normalize_archive_book(
    search_doc: Dict[str, Any], metadata_payload: Dict[str, Any], fallback_index: int
) -> Dict[str, Any]:
    """Map Internet Archive search and metadata results to a stable book shape."""
    metadata = metadata_payload.get("metadata", {})
    identifier = search_doc.get("identifier") or metadata.get("identifier")
    pdf_file = extract_archive_pdf_file(metadata_payload.get("files", []))
    pdf_file_name = pdf_file.get("name") if pdf_file else None
    subjects = join_text_values(metadata.get("subject") or search_doc.get("subject"))
    publisher = join_text_values(metadata.get("publisher") or search_doc.get("publisher"))
    authors = join_text_values(metadata.get("creator") or search_doc.get("creator"))
    description = clean_text_snippet(metadata.get("description"), limit=260)
    is_access_restricted = is_truthy_flag(metadata.get("access-restricted-item"))

    return {
        "position": fallback_index,
        "identifier": identifier,
        "title": join_text_values(metadata.get("title") or search_doc.get("title")),
        "authors": authors,
        "publisher": publisher,
        "year": join_text_values(metadata.get("year") or search_doc.get("year")),
        "language": join_text_values(metadata.get("language")),
        "subject_summary": subjects,
        "description": description,
        "download_count": int(search_doc.get("downloads") or 0),
        "source_name": ARCHIVE_SOURCE_NAME,
        "details_url": build_archive_details_url(identifier) if identifier else None,
        "pdf_url": (
            build_archive_pdf_url(identifier, pdf_file_name)
            if identifier and pdf_file_name
            else None
        ),
        "pdf_file_name": pdf_file_name,
        "is_access_restricted": is_access_restricted,
        "is_download_validated": False,
        "family_key": normalize_book_family_key(
            join_text_values(metadata.get("title") or search_doc.get("title"))
        ),
    }


def build_reason_summary(notes: List[str], limit: int = 4) -> str:
    """Render a short one-line explanation for why a book was selected."""
    if not notes:
        return ""
    return "{0}.".format(", ".join(notes[:limit]))


def build_empty_pdf_result(query: str, note: Optional[str] = None) -> Dict[str, Any]:
    """Return an empty but workbook-friendly PDF result payload."""
    return {
        "query": (query or "").strip(),
        "queries_used": [],
        "candidate_count": 0,
        "pdf_count": 0,
        "excluded_count": 0,
        "source_label": ARCHIVE_SOURCE_NAME,
        "heuristics_note": note
        or "Only publicly downloadable, validated PDF links are included.",
        "pdfs": [],
    }


def build_shortlisted_book(book_versions: List[Dict[str, Any]], position: int) -> Dict[str, Any]:
    """Summarize a family of validated book editions into one shortlist row."""
    versions = sorted(
        book_versions,
        key=lambda book: (
            parse_year_value(book.get("year")),
            book.get("recommendation_score", 0) or 0,
            book.get("download_count", 0) or 0,
        ),
        reverse=True,
    )
    latest = versions[0]
    penultimate = versions[1] if len(versions) > 1 else None
    best = max(
        versions,
        key=lambda book: (
            book.get("recommendation_score", 0) or 0,
            book.get("download_count", 0) or 0,
        ),
    )

    summary_notes = ["validated public PDF link"]
    if latest.get("year"):
        summary_notes.append("latest validated version {0}".format(latest["year"]))
    if penultimate and penultimate.get("year"):
        summary_notes.append(
            "previous validated version {0}".format(penultimate["year"])
        )
    if best.get("authors"):
        summary_notes.append("named author")
    elif best.get("publisher"):
        summary_notes.append("named publisher")
    summary_notes.append("trusted archive source")

    return {
        "position": position,
        "title": best.get("title") or latest.get("title"),
        "authors": best.get("authors") or latest.get("authors"),
        "publisher": best.get("publisher") or latest.get("publisher"),
        "subject_summary": best.get("subject_summary") or latest.get("subject_summary"),
        "description": best.get("description") or latest.get("description"),
        "source_name": ARCHIVE_SOURCE_NAME,
        "version_count": len(versions),
        "recommendation_score": max(
            version.get("recommendation_score", 0) or 0 for version in versions
        )
        + (3 if penultimate else 0),
        "selection_summary": build_reason_summary(summary_notes, limit=5),
        "latest_title": latest.get("title"),
        "latest_year": latest.get("year"),
        "latest_download_count": latest.get("download_count"),
        "latest_pdf_url": latest.get("pdf_url"),
        "latest_details_url": latest.get("details_url"),
        "penultimate_title": penultimate.get("title") if penultimate else "",
        "penultimate_year": penultimate.get("year") if penultimate else "",
        "penultimate_download_count": (
            penultimate.get("download_count") if penultimate else None
        ),
        "penultimate_pdf_url": penultimate.get("pdf_url") if penultimate else "",
        "penultimate_details_url": penultimate.get("details_url") if penultimate else "",
    }


def score_archive_book(book: Dict[str, Any], query: str) -> Dict[str, Any]:
    """Score a book candidate for topic fit, trust, and downloadability."""
    score = 0
    notes = []
    blockers = []

    searchable_text = " ".join(
        [
            book.get("title") or "",
            book.get("authors") or "",
            book.get("publisher") or "",
            book.get("subject_summary") or "",
            book.get("description") or "",
        ]
    ).lower()
    for blocked_term in BLOCKED_BOOK_TERMS:
        if blocked_term in searchable_text:
            blockers.append("Result looks like software, piracy, or non-book material")
            break

    query_tokens = set(extract_relevant_tokens(query, BOOK_QUERY_STOPWORDS))
    title_tokens = set(extract_relevant_tokens(book.get("title"), BOOK_QUERY_STOPWORDS))
    subject_tokens = set(
        extract_relevant_tokens(book.get("subject_summary"), BOOK_QUERY_STOPWORDS)
    )
    description_tokens = set(
        extract_relevant_tokens(book.get("description"), BOOK_QUERY_STOPWORDS)
    )

    matched_title_terms = sorted(query_tokens & title_tokens)
    matched_subject_terms = sorted(query_tokens & subject_tokens)
    matched_description_terms = sorted(query_tokens & description_tokens)
    exact_query_match = query.strip() and query.strip().lower() in (
        (book.get("title") or "").lower()
    )

    if matched_title_terms:
        score += min(len(matched_title_terms) * 10, 30)
        notes.append("strong title match")
    if matched_subject_terms:
        score += min(len(matched_subject_terms) * 6, 18)
        notes.append("matching book subjects")
    if matched_description_terms and not (matched_title_terms or matched_subject_terms):
        score += min(len(matched_description_terms) * 3, 9)
        notes.append("matching description terms")
    if exact_query_match:
        score += 14
        notes.append("exact topic phrase in title")
    if not (matched_title_terms or matched_subject_terms or exact_query_match):
        blockers.append("Book topic match is too weak")

    if book.get("is_access_restricted"):
        blockers.append("Archive item is access restricted")
    elif not book.get("pdf_url"):
        blockers.append("No direct downloadable PDF was found")
    elif not book.get("is_download_validated"):
        blockers.append("PDF link could not be validated")
    else:
        score += 18
        notes.append("validated public PDF link")

    if book.get("authors"):
        score += 8
        notes.append("named author")
    elif book.get("publisher"):
        score += 4
        notes.append("named publisher")

    publisher_text = (book.get("publisher") or "").lower()
    if any(
        marker in publisher_text
        for marker in ("academy", "college", "institute", "press", "society", "university")
    ):
        score += 6
        notes.append("institutional publisher")

    download_count = book.get("download_count") or 0
    if download_count >= 50000:
        score += 16
        notes.append("very strong archive readership")
    elif download_count >= 5000:
        score += 12
        notes.append("strong archive readership")
    elif download_count >= 500:
        score += 8
        notes.append("solid archive readership")
    elif download_count >= MIN_BOOK_DOWNLOADS:
        score += 4
        notes.append("some archive readership")
    else:
        blockers.append(
            "Too little reader validation in the archive ({0} downloads)".format(
                download_count
            )
        )

    notes.append("trusted archive source")

    recommended = not blockers and score >= MIN_BOOK_RECOMMENDATION_SCORE
    if recommended:
        notes.append("passed trusted PDF screening")

    evaluated = dict(book)
    evaluated.update(
        {
            "recommendation_score": score,
            "selection_notes": notes,
            "selection_summary": build_reason_summary(notes),
            "blockers": blockers,
            "is_recommended": recommended,
        }
    )
    return evaluated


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


def search_trusted_book_pdfs(
    query: str, max_results: int = 6, candidate_pool: int = 18
) -> Dict[str, Any]:
    """Search trusted archive books and keep only validated public PDF matches."""
    topic = (query or "").strip()
    if not topic:
        raise ValueError("Enter a topic prompt to search for downloadable book PDFs.")

    candidate_queries = build_book_search_queries(topic)
    executed_queries = []
    edition_candidates = []
    seen_identifiers = set()
    per_query_pool = max(6, min(candidate_pool, 8))
    early_stop_target = max(2, min(max_results, 4))
    validation_cache = {}

    try:
        for search_phrase in candidate_queries:
            executed_queries.append(search_phrase)
            raw_docs = search_archive_books(search_phrase, rows=per_query_pool)
            for doc in raw_docs:
                identifier = doc.get("identifier")
                if not identifier or identifier in seen_identifiers:
                    continue
                seen_identifiers.add(identifier)
                try:
                    metadata_payload = fetch_json_response(
                        "https://archive.org/metadata/{0}".format(
                            quote(identifier, safe="")
                        )
                    )
                except Exception:
                    continue
                normalized = normalize_archive_book(
                    doc, metadata_payload, len(edition_candidates) + 1
                )
                if normalized.get("is_access_restricted") or not normalized.get("pdf_url"):
                    continue

                pdf_url = normalized.get("pdf_url")
                if pdf_url not in validation_cache:
                    validation_cache[pdf_url] = validate_pdf_download_url(pdf_url)
                normalized["is_download_validated"] = validation_cache[pdf_url]
                if not normalized["is_download_validated"]:
                    continue

                scored = score_archive_book(normalized, topic)
                if scored.get("is_recommended"):
                    edition_candidates.append(scored)

            recommended_count = len(
                {
                    book.get("family_key")
                    for book in edition_candidates
                    if book.get("family_key")
                }
            )
            if (
                recommended_count >= early_stop_target
                and len(edition_candidates) >= per_query_pool
            ):
                break
            if len(edition_candidates) >= candidate_pool * 2:
                break
    except Exception as exc:
        raise RuntimeError(
            "Could not reach Internet Archive for downloadable book PDFs."
        ) from exc

    grouped_books = {}
    for book in edition_candidates:
        grouped_books.setdefault(book.get("family_key") or book.get("identifier"), []).append(
            book
        )

    shortlisted_books = []
    for family_books in grouped_books.values():
        shortlisted_books.append(build_shortlisted_book(family_books, 0))

    shortlisted_books.sort(
        key=lambda book: (
            -(book.get("recommendation_score", 0) or 0),
            -parse_year_value(book.get("latest_year")),
            -(book.get("latest_download_count", 0) or 0),
        )
    )

    for position, book in enumerate(shortlisted_books, start=1):
        book["position"] = position

    selected_books = shortlisted_books[:max_results]
    if not selected_books:
        empty_result = build_empty_pdf_result(
            topic,
            note=(
                "Only publicly downloadable, validated PDF links are included. "
                "No validated public book PDFs were found for this topic."
            ),
        )
        empty_result["queries_used"] = executed_queries
        return empty_result

    return {
        "query": topic,
        "queries_used": executed_queries,
        "candidate_count": len(edition_candidates),
        "pdf_count": len(selected_books),
        "excluded_count": max(len(edition_candidates) - len(selected_books), 0),
        "source_label": ARCHIVE_SOURCE_NAME,
        "heuristics_note": (
            "Books are shortlisted from topic-matched archive items, grouped into related "
            "editions, then reduced to the latest and previous publicly downloadable PDF "
            "versions whose direct links validate successfully."
        ),
        "pdfs": selected_books,
    }


def derive_book_query_from_playlist(playlist_data: Dict[str, Any]) -> str:
    """Build a book-search topic from playlist title and leading video titles."""
    playlist_title = (playlist_data.get("playlist_title") or "").strip()
    title_tokens = extract_relevant_tokens(playlist_title, BOOK_QUERY_STOPWORDS)
    if len(title_tokens) >= 2:
        return " ".join(title_tokens[:5])

    token_counter = Counter(title_tokens)
    for video in (playlist_data.get("videos") or [])[:8]:
        token_counter.update(
            extract_relevant_tokens(video.get("title"), BOOK_QUERY_STOPWORDS)
        )

    if token_counter:
        return " ".join(
            token for token, _count in token_counter.most_common(5)
        ).strip()

    return playlist_title or (playlist_data.get("playlist_id") or "").strip()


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


def create_pdf_worksheet(workbook, pdf_data: Dict[str, Any]):
    """Append a dedicated worksheet for validated PDF recommendations."""
    worksheet = workbook.create_sheet("Trusted PDFs")
    worksheet.freeze_panes = "A2"

    headers = [
        "Position",
        "Book Title",
        "Author",
        "Publisher",
        "Current Version Title",
        "Current Version Year",
        "Current Version Downloads",
        "Current Version PDF URL",
        "Previous Version Title",
        "Previous Version Year",
        "Previous Version Downloads",
        "Previous Version PDF URL",
        "Recommendation Score",
        "Why Included",
        "Search Query",
        "Source",
    ]
    worksheet.append(headers)
    style_worksheet_header(worksheet)

    for book in pdf_data.get("pdfs", []):
        worksheet.append(
            [
                book.get("position"),
                book.get("title"),
                book.get("authors"),
                book.get("publisher"),
                book.get("latest_title"),
                book.get("latest_year"),
                book.get("latest_download_count"),
                book.get("latest_pdf_url"),
                book.get("penultimate_title"),
                book.get("penultimate_year"),
                book.get("penultimate_download_count"),
                book.get("penultimate_pdf_url"),
                book.get("recommendation_score"),
                book.get("selection_summary"),
                pdf_data.get("query"),
                pdf_data.get("source_label"),
            ]
        )
        add_hyperlink_if_present(worksheet, worksheet.max_row, 8)
        add_hyperlink_if_present(worksheet, worksheet.max_row, 12)

    autosize_worksheet_columns(worksheet)
    return worksheet


def create_playlist_workbook(
    playlist_data: Dict[str, Any], pdf_data: Optional[Dict[str, Any]] = None
):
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

    if pdf_data is not None:
        create_pdf_worksheet(workbook, pdf_data)

    return workbook


def playlist_workbook_bytes(
    playlist_data: Dict[str, Any], pdf_data: Optional[Dict[str, Any]] = None
) -> BytesIO:
    """Serialize a playlist workbook to an in-memory byte stream."""
    workbook = create_playlist_workbook(playlist_data, pdf_data=pdf_data)
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def create_search_workbook(
    search_data: Dict[str, Any], pdf_data: Optional[Dict[str, Any]] = None
):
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

    if pdf_data is not None:
        create_pdf_worksheet(workbook, pdf_data)

    return workbook


def search_workbook_bytes(
    search_data: Dict[str, Any], pdf_data: Optional[Dict[str, Any]] = None
) -> BytesIO:
    """Serialize a search-results workbook to an in-memory byte stream."""
    workbook = create_search_workbook(search_data, pdf_data=pdf_data)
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
