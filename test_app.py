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


def test_home_page_loads():
    playlist_app.app.config["TESTING"] = True

    with playlist_app.app.test_client() as client:
        response = client.get("/")

    assert response.status_code == 200
    assert "Playlist URL or ID" in response.get_data(as_text=True)
    assert "Topic Prompt" in response.get_data(as_text=True)


def test_fetch_playlist_renders_results(monkeypatch):
    playlist_app.app.config["TESTING"] = True
    monkeypatch.setattr(
        playlist_app, "list_playlist_videos", lambda playlist: sample_playlist_result()
    )

    with playlist_app.app.test_client() as client:
        response = client.post("/", data={"playlist": "PL123"})

    body = response.get_data(as_text=True)
    assert response.status_code == 200
    assert "Sample Playlist" in body
    assert "Download Excel" in body
    assert "First Video" in body
    assert '>https://www.youtube.com/watch?v=abc123<' in body


def test_download_returns_excel_file(monkeypatch):
    playlist_app.app.config["TESTING"] = True
    monkeypatch.setattr(
        playlist_app, "list_playlist_videos", lambda playlist: sample_playlist_result()
    )

    with playlist_app.app.test_client() as client:
        response = client.post("/download", data={"playlist": "PL123"})

    assert response.status_code == 200
    assert response.headers["Content-Type"].startswith(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    workbook = load_workbook(BytesIO(response.data))
    worksheet = workbook.active
    assert worksheet["A1"].value == "Position"
    assert worksheet["B2"].value == "First Video"
    assert worksheet["D2"].value == "https://www.youtube.com/watch?v=abc123"


def test_search_route_renders_screened_results(monkeypatch):
    playlist_app.app.config["TESTING"] = True
    monkeypatch.setattr(
        playlist_app, "search_topic_videos", lambda query: sample_search_result()
    )

    with playlist_app.app.test_client() as client:
        response = client.post("/search", data={"topic": "best python tutorial"})

    body = response.get_data(as_text=True)
    assert response.status_code == 200
    assert "Recommended videos for" in body
    assert "Best Python Tutorial for Beginners" in body
    assert "Verified" in body
    assert '>https://www.youtube.com/watch?v=abc123<' in body


def test_search_download_returns_excel_file(monkeypatch):
    playlist_app.app.config["TESTING"] = True
    monkeypatch.setattr(
        playlist_app, "search_topic_videos", lambda query: sample_search_result()
    )

    with playlist_app.app.test_client() as client:
        response = client.post("/download-search", data={"topic": "best python tutorial"})

    assert response.status_code == 200
    assert response.headers["Content-Type"].startswith(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    workbook = load_workbook(BytesIO(response.data))
    worksheet = workbook.active
    assert worksheet["A1"].value == "Position"
    assert worksheet["B2"].value == "Best Python Tutorial for Beginners"
    assert worksheet["M2"].value == "https://www.youtube.com/watch?v=abc123"
    assert worksheet["N2"].value == 78
