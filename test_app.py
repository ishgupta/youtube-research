from io import BytesIO

from openpyxl import load_workbook

import app as playlist_app


def sample_playlist_result():
    return {
        "playlist_id": "PL123",
        "playlist_title": "Sample Playlist",
        "playlist_url": "https://www.youtube.com/playlist?list=PL123",
        "video_count": 2,
        "videos": [
            {
                "position": 1,
                "video_id": "abc123",
                "title": "First Video",
                "video_url": "https://www.youtube.com/watch?v=abc123",
                "channel": "Demo Channel",
                "duration_seconds": 185,
                "availability": None,
            },
            {
                "position": 2,
                "video_id": "def456",
                "title": "Second Video",
                "video_url": "https://www.youtube.com/watch?v=def456",
                "channel": "Demo Channel",
                "duration_seconds": 61,
                "availability": "public",
            },
        ],
    }


def sample_search_result():
    return {
        "query": "best python tutorial",
        "queries_used": ["best python tutorial", "best python tutorial tutorial"],
        "candidate_count": 12,
        "video_count": 1,
        "excluded_count": 11,
        "heuristics_note": "Results are filtered conservatively.",
        "videos": [
            {
                "position": 1,
                "video_id": "abc123",
                "title": "Best Python Tutorial for Beginners",
                "video_url": "https://www.youtube.com/watch?v=abc123",
                "channel": "Trusted Channel",
                "channel_is_verified": True,
                "channel_follower_count": 350000,
                "duration_seconds": 185,
                "view_count": 420000,
                "like_count": None,
                "comment_count": None,
                "availability": "public",
                "upload_date": "20260310",
                "live_status": "not_live",
                "recommendation_score": 78,
                "screening_summary": "Verified channel | Strong viewer interest",
            }
        ],
    }


def sample_pdf_result(query="best python tutorial"):
    return {
        "query": query,
        "queries_used": [query, "{0} book".format(query)],
        "candidate_count": 9,
        "pdf_count": 1,
        "excluded_count": 8,
        "source_label": "Internet Archive",
        "heuristics_note": "PDFs come from trusted archive sources.",
        "pdfs": [
            {
                "position": 1,
                "title": "Fundamentals of Python Programming",
                "authors": "Richard L. Halterman",
                "publisher": "Southern Adventist University",
                "source_name": "Internet Archive",
                "version_count": 2,
                "subject_summary": "Computer science, Programming languages, Python",
                "description": "A practical introduction to Python programming.",
                "latest_title": "Fundamentals of Python Programming",
                "latest_year": "2018",
                "latest_download_count": 55256,
                "latest_details_url": "https://archive.org/details/2018Fundamentals.ofPython",
                "latest_pdf_url": "https://archive.org/download/2018Fundamentals.ofPython/2018_fundamentals.of-python.pdf",
                "penultimate_title": "Fundamentals of Python Programming (2017 draft)",
                "penultimate_year": "2017",
                "penultimate_download_count": 1200,
                "penultimate_details_url": "https://archive.org/details/2017Fundamentals.ofPython",
                "penultimate_pdf_url": "https://archive.org/download/2017Fundamentals.ofPython/2017_fundamentals.of-python.pdf",
                "recommendation_score": 64,
                "selection_summary": "Validated public PDF link, latest validated version 2018, previous validated version 2017.",
            }
        ],
    }


def test_home_page_loads():
    playlist_app.app.config["TESTING"] = True

    with playlist_app.app.test_client() as client:
        response = client.get("/")

    assert response.status_code == 200
    assert "Playlist URL or ID" in response.get_data(as_text=True)
    assert "Topic Prompt" in response.get_data(as_text=True)
    assert "downloadable book PDFs" in response.get_data(as_text=True)


def test_fetch_playlist_renders_results(monkeypatch):
    playlist_app.app.config["TESTING"] = True
    monkeypatch.setattr(
        playlist_app, "list_playlist_videos", lambda playlist: sample_playlist_result()
    )
    monkeypatch.setattr(
        playlist_app,
        "derive_book_query_from_playlist",
        lambda playlist_data: "python programming",
    )
    monkeypatch.setattr(
        playlist_app,
        "search_trusted_book_pdfs",
        lambda query: sample_pdf_result(query),
    )

    with playlist_app.app.test_client() as client:
        response = client.post("/", data={"playlist": "PL123"})

    body = response.get_data(as_text=True)
    assert response.status_code == 200
    assert "Sample Playlist" in body
    assert "Download Excel" in body
    assert "First Video" in body
    assert '>https://www.youtube.com/watch?v=abc123<' in body
    assert "Playlist-Matched Trusted Books" in body
    assert "Fundamentals of Python Programming" in body
    assert (
        '>https://archive.org/download/2018Fundamentals.ofPython/'
        '2018_fundamentals.of-python.pdf<'
    ) in body
    assert (
        '>https://archive.org/download/2017Fundamentals.ofPython/'
        '2017_fundamentals.of-python.pdf<'
    ) in body


def test_download_returns_excel_file(monkeypatch):
    playlist_app.app.config["TESTING"] = True
    monkeypatch.setattr(
        playlist_app, "list_playlist_videos", lambda playlist: sample_playlist_result()
    )
    monkeypatch.setattr(
        playlist_app,
        "derive_book_query_from_playlist",
        lambda playlist_data: "python programming",
    )
    monkeypatch.setattr(
        playlist_app, "search_trusted_book_pdfs", lambda query: sample_pdf_result(query)
    )

    with playlist_app.app.test_client() as client:
        response = client.post("/download", data={"playlist": "PL123"})

    assert response.status_code == 200
    assert response.headers["Content-Type"].startswith(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    workbook = load_workbook(BytesIO(response.data))
    worksheet = workbook["Playlist Videos"]
    pdf_worksheet = workbook["Trusted PDFs"]
    assert worksheet["A1"].value == "Position"
    assert worksheet["B2"].value == "First Video"
    assert worksheet["D2"].value == "https://www.youtube.com/watch?v=abc123"
    assert pdf_worksheet["A1"].value == "Position"
    assert pdf_worksheet["B2"].value == "Fundamentals of Python Programming"
    assert pdf_worksheet["H2"].value.endswith("2018_fundamentals.of-python.pdf")
    assert pdf_worksheet["L2"].value.endswith("2017_fundamentals.of-python.pdf")


def test_search_route_renders_screened_results(monkeypatch):
    playlist_app.app.config["TESTING"] = True
    monkeypatch.setattr(
        playlist_app, "search_topic_videos", lambda query: sample_search_result()
    )
    monkeypatch.setattr(
        playlist_app, "search_trusted_book_pdfs", lambda query: sample_pdf_result(query)
    )

    with playlist_app.app.test_client() as client:
        response = client.post("/search", data={"topic": "best python tutorial"})

    body = response.get_data(as_text=True)
    assert response.status_code == 200
    assert "Recommended videos for" in body
    assert "Best Python Tutorial for Beginners" in body
    assert "Verified" in body
    assert '>https://www.youtube.com/watch?v=abc123<' in body
    assert "Trusted Books with Validated PDFs" in body
    assert "Fundamentals of Python Programming" in body
    assert (
        '>https://archive.org/download/2018Fundamentals.ofPython/'
        '2018_fundamentals.of-python.pdf<'
    ) in body
    assert (
        '>https://archive.org/download/2017Fundamentals.ofPython/'
        '2017_fundamentals.of-python.pdf<'
    ) in body


def test_search_download_returns_excel_file(monkeypatch):
    playlist_app.app.config["TESTING"] = True
    monkeypatch.setattr(
        playlist_app, "search_topic_videos", lambda query: sample_search_result()
    )
    monkeypatch.setattr(
        playlist_app, "search_trusted_book_pdfs", lambda query: sample_pdf_result(query)
    )

    with playlist_app.app.test_client() as client:
        response = client.post("/download-search", data={"topic": "best python tutorial"})

    assert response.status_code == 200
    assert response.headers["Content-Type"].startswith(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    workbook = load_workbook(BytesIO(response.data))
    worksheet = workbook["Recommended Videos"]
    pdf_worksheet = workbook["Trusted PDFs"]
    assert worksheet["A1"].value == "Position"
    assert worksheet["B2"].value == "Best Python Tutorial for Beginners"
    assert worksheet["M2"].value == "https://www.youtube.com/watch?v=abc123"
    assert worksheet["N2"].value == 78
    assert pdf_worksheet["B2"].value == "Fundamentals of Python Programming"
    assert pdf_worksheet["H2"].value.endswith("2018_fundamentals.of-python.pdf")
    assert pdf_worksheet["L2"].value.endswith("2017_fundamentals.of-python.pdf")
