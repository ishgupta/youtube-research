from playlist_videos import (
    build_book_search_queries,
    build_search_queries,
    build_excel_filename,
    build_search_excel_filename,
    build_playlist_url,
    derive_book_query_from_playlist,
    create_playlist_workbook,
    create_search_workbook,
    extract_playlist_id,
    format_duration,
    format_number,
    format_upload_date,
    normalize_entry,
    normalize_search_entry,
    score_archive_book,
    score_search_video,
)


def test_extract_playlist_id_from_url():
    playlist_id = extract_playlist_id(
        "https://www.youtube.com/playlist?list=PL1234567890ABCDE&si=demo"
    )
    assert playlist_id == "PL1234567890ABCDE"


def test_extract_playlist_id_from_raw_id():
    assert extract_playlist_id("PL1234567890ABCDE") == "PL1234567890ABCDE"


def test_build_playlist_url_from_raw_id():
    url = build_playlist_url("PL1234567890ABCDE")
    assert url == "https://www.youtube.com/playlist?list=PL1234567890ABCDE"


def test_normalize_entry_uses_playlist_index_and_builds_watch_url():
    entry = {
        "id": "abc123",
        "title": "Sample Video",
        "playlist_index": 4,
        "channel": "Sample Channel",
        "duration": 91,
    }

    normalized = normalize_entry(entry, fallback_index=1)

    assert normalized["position"] == 4
    assert normalized["video_id"] == "abc123"
    assert normalized["video_url"] == "https://www.youtube.com/watch?v=abc123"
    assert normalized["title"] == "Sample Video"
    assert normalized["channel"] == "Sample Channel"
    assert normalized["duration_seconds"] == 91


def test_format_duration_supports_short_and_long_values():
    assert format_duration(91) == "1:31"
    assert format_duration(3665) == "1:01:05"
    assert format_duration(None) == ""


def test_format_number_compacts_large_values():
    assert format_number(950) == "950"
    assert format_number(12500) == "12.5K"
    assert format_number(2400000) == "2.4M"
    assert format_number(None) == ""


def test_format_upload_date_formats_yyyymmdd():
    assert format_upload_date("20260318") == "2026-03-18"
    assert format_upload_date(None) == ""


def test_build_search_queries_expands_short_topic():
    queries = build_search_queries("Lightroom advanced")
    assert queries[0] == "Lightroom advanced"
    assert "Lightroom advanced tutorial" in queries
    assert "advanced Lightroom" in queries


def test_build_book_search_queries_adds_book_focused_variants():
    queries = build_book_search_queries("Lightroom advanced")
    assert queries[0] == "Lightroom advanced"
    assert "Lightroom advanced book" in queries
    assert "Lightroom advanced guide" in queries


def test_build_excel_filename_sanitizes_playlist_title():
    filename = build_excel_filename({"playlist_title": "My Playlist / Spring 2026"})
    assert filename == "My_Playlist_Spring_2026_videos.xlsx"


def test_build_search_excel_filename_sanitizes_query():
    filename = build_search_excel_filename({"query": "Lightroom advanced tips"})
    assert filename == "Lightroom_advanced_tips_recommended_videos.xlsx"


def test_create_playlist_workbook_contains_video_rows():
    playlist_data = {
        "playlist_title": "Sample Playlist",
        "playlist_id": "PL123",
        "videos": [
            {
                "position": 1,
                "title": "First Video",
                "video_id": "abc123",
                "video_url": "https://www.youtube.com/watch?v=abc123",
                "channel": "Demo Channel",
                "duration_seconds": 185,
                "availability": "public",
            }
        ],
    }

    pdf_data = {
        "query": "python programming",
        "source_label": "Internet Archive",
        "pdfs": [
            {
                "position": 1,
                "title": "Fundamentals of Python Programming",
                "authors": "Richard L. Halterman",
                "publisher": "Southern Adventist University",
                "latest_title": "Fundamentals of Python Programming",
                "latest_year": "2018",
                "latest_download_count": 55256,
                "latest_pdf_url": "https://archive.org/download/2018Fundamentals.ofPython/2018_fundamentals.of-python.pdf",
                "penultimate_title": "Fundamentals of Python Programming (2017 draft)",
                "penultimate_year": "2017",
                "penultimate_download_count": 1200,
                "penultimate_pdf_url": "https://archive.org/download/2017Fundamentals.ofPython/2017_fundamentals.of-python.pdf",
                "recommendation_score": 64,
                "selection_summary": "Validated public PDF link, latest validated version 2018.",
            }
        ],
    }

    workbook = create_playlist_workbook(playlist_data, pdf_data=pdf_data)
    worksheet = workbook["Playlist Videos"]
    pdf_worksheet = workbook["Trusted PDFs"]

    assert worksheet["A1"].value == "Position"
    assert worksheet["B2"].value == "First Video"
    assert worksheet["D2"].value == "https://www.youtube.com/watch?v=abc123"
    assert worksheet["D2"].hyperlink.target == "https://www.youtube.com/watch?v=abc123"
    assert worksheet["F2"].value == "3:05"
    assert pdf_worksheet["B2"].value == "Fundamentals of Python Programming"
    assert pdf_worksheet["H2"].hyperlink.target.endswith("2018_fundamentals.of-python.pdf")
    assert pdf_worksheet["L2"].hyperlink.target.endswith("2017_fundamentals.of-python.pdf")


def test_create_search_workbook_contains_screened_video_rows():
    search_data = {
        "query": "best python tutorial",
        "videos": [
            {
                "position": 1,
                "title": "Best Python Tutorial for Beginners",
                "channel": "Trusted Channel",
                "channel_is_verified": True,
                "channel_follower_count": 350000,
                "view_count": 420000,
                "like_count": None,
                "comment_count": None,
                "upload_date": "20260310",
                "duration_seconds": 185,
                "video_id": "abc123",
                "video_url": "https://www.youtube.com/watch?v=abc123",
                "recommendation_score": 78,
                "screening_summary": "Verified channel | Strong viewer interest",
            }
        ],
    }

    pdf_data = {
        "query": "python programming",
        "source_label": "Internet Archive",
        "pdfs": [
            {
                "position": 1,
                "title": "Fundamentals of Python Programming",
                "authors": "Richard L. Halterman",
                "publisher": "Southern Adventist University",
                "latest_title": "Fundamentals of Python Programming",
                "latest_year": "2018",
                "latest_download_count": 55256,
                "latest_pdf_url": "https://archive.org/download/2018Fundamentals.ofPython/2018_fundamentals.of-python.pdf",
                "penultimate_title": "Fundamentals of Python Programming (2017 draft)",
                "penultimate_year": "2017",
                "penultimate_download_count": 1200,
                "penultimate_pdf_url": "https://archive.org/download/2017Fundamentals.ofPython/2017_fundamentals.of-python.pdf",
                "recommendation_score": 64,
                "selection_summary": "Validated public PDF link, latest validated version 2018.",
            }
        ],
    }

    workbook = create_search_workbook(search_data, pdf_data=pdf_data)
    worksheet = workbook["Recommended Videos"]
    pdf_worksheet = workbook["Trusted PDFs"]

    assert worksheet["A1"].value == "Position"
    assert worksheet["B2"].value == "Best Python Tutorial for Beginners"
    assert worksheet["D2"].value == "Yes"
    assert worksheet["M2"].value == "https://www.youtube.com/watch?v=abc123"
    assert worksheet["M2"].hyperlink.target == "https://www.youtube.com/watch?v=abc123"
    assert worksheet["N2"].value == 78
    assert worksheet["P2"].value == "best python tutorial"
    assert pdf_worksheet["B2"].value == "Fundamentals of Python Programming"
    assert pdf_worksheet["H2"].hyperlink.target.endswith("2018_fundamentals.of-python.pdf")
    assert pdf_worksheet["L2"].hyperlink.target.endswith("2017_fundamentals.of-python.pdf")


def test_derive_book_query_from_playlist_uses_relevant_title_keywords():
    playlist_data = {
        "playlist_title": "Python Tutorials for Beginners Playlist",
        "playlist_id": "PL123",
        "videos": [
            {"title": "Python basics and variables"},
            {"title": "Python loops and functions"},
        ],
    }

    query = derive_book_query_from_playlist(playlist_data)

    assert query.startswith("python")
    assert "functions" in query


def test_normalize_search_entry_maps_search_metadata():
    entry = {
        "id": "abc123",
        "title": "Python Basics",
        "webpage_url": "https://www.youtube.com/watch?v=abc123",
        "channel": "Trusted Channel",
        "channel_is_verified": True,
        "channel_follower_count": 125000,
        "view_count": 99000,
        "like_count": None,
        "comment_count": None,
        "availability": "public",
        "upload_date": "20260310",
        "duration": 601,
        "live_status": "not_live",
        "description": "A detailed beginner tutorial.",
    }

    normalized = normalize_search_entry(entry, 3)

    assert normalized["position"] == 3
    assert normalized["video_id"] == "abc123"
    assert normalized["channel_is_verified"] is True
    assert normalized["channel_follower_count"] == 125000
    assert normalized["video_url"] == "https://www.youtube.com/watch?v=abc123"


def test_score_search_video_accepts_trusted_high_interest_video():
    video = {
        "position": 1,
        "video_id": "abc123",
        "title": "Best Python Tutorial for Beginners",
        "video_url": "https://www.youtube.com/watch?v=abc123",
        "channel": "Trusted Channel",
        "channel_is_verified": True,
        "channel_follower_count": 250000,
        "duration_seconds": 900,
        "view_count": 450000,
        "like_count": None,
        "comment_count": None,
        "availability": "public",
        "upload_date": "20260301",
        "live_status": "not_live",
        "description": "Python tutorial for beginners with examples.",
    }

    scored = score_search_video(video, "best python tutorial for beginners")

    assert scored["is_recommended"] is True
    assert scored["recommendation_score"] >= 45
    assert "Passed trust and viewer-appreciation screening" in scored["screening_notes"]


def test_score_search_video_rejects_untrusted_low_signal_video():
    video = {
        "position": 2,
        "video_id": "def456",
        "title": "Python Tips",
        "video_url": "https://www.youtube.com/watch?v=def456",
        "channel": "Unknown Channel",
        "channel_is_verified": False,
        "channel_follower_count": 900,
        "duration_seconds": 45,
        "view_count": 300,
        "like_count": 2,
        "comment_count": 0,
        "availability": "public",
        "upload_date": "20260315",
        "live_status": "not_live",
        "description": "Quick python tips.",
    }

    scored = score_search_video(video, "python tips")

    assert scored["is_recommended"] is False
    assert scored["blockers"]


def test_score_archive_book_accepts_relevant_trusted_pdf():
    book = {
        "position": 1,
        "identifier": "2018Fundamentals.ofPython",
        "title": "Fundamentals of Python Programming",
        "authors": "Richard L. Halterman",
        "publisher": "Southern Adventist University",
        "year": "2018",
        "language": "eng",
        "subject_summary": "Computer science, Programming languages, Python",
        "description": "A practical introduction to Python programming.",
        "download_count": 55256,
        "source_name": "Internet Archive",
        "details_url": "https://archive.org/details/2018Fundamentals.ofPython",
        "pdf_url": "https://archive.org/download/2018Fundamentals.ofPython/2018_fundamentals.of-python.pdf",
        "is_access_restricted": False,
        "is_download_validated": True,
    }

    scored = score_archive_book(book, "python programming")

    assert scored["is_recommended"] is True
    assert scored["recommendation_score"] >= 34
    assert "validated public PDF link" in scored["selection_summary"]


def test_score_archive_book_rejects_blocked_non_book_material():
    book = {
        "position": 1,
        "identifier": "adobe-lightroom-crack-plus-serial-number-2025",
        "title": "Adobe Lightroom Crack Plus Serial Number 2025",
        "authors": "",
        "publisher": "",
        "year": "2025",
        "language": "eng",
        "subject_summary": "adobe, lightroom",
        "description": "Suspicious software download.",
        "download_count": 97,
        "source_name": "Internet Archive",
        "details_url": "https://archive.org/details/adobe-lightroom-crack-plus-serial-number-2025",
        "pdf_url": "https://archive.org/download/adobe-lightroom-crack-plus-serial-number-2025/file.pdf",
        "is_access_restricted": False,
        "is_download_validated": True,
    }

    scored = score_archive_book(book, "lightroom advanced")

    assert scored["is_recommended"] is False
    assert scored["blockers"]


def test_score_archive_book_rejects_unvalidated_pdf_link():
    book = {
        "position": 1,
        "identifier": "completerawworkf0000andr",
        "title": "Complete raw workflow guide",
        "authors": "Philip Andrews",
        "publisher": "",
        "year": "2008",
        "language": "eng",
        "subject_summary": "Lightroom, Photoshop, photography",
        "description": "Workflow guide for raw image editing.",
        "download_count": 45,
        "source_name": "Internet Archive",
        "details_url": "https://archive.org/details/completerawworkf0000andr",
        "pdf_url": "https://archive.org/download/completerawworkf0000andr/completerawworkf0000andr.pdf",
        "is_access_restricted": False,
        "is_download_validated": False,
    }

    scored = score_archive_book(book, "lightroom advanced")

    assert scored["is_recommended"] is False
    assert "PDF link could not be validated" in scored["blockers"]
