"""Flask web app for browsing YouTube playlist videos and exporting Excel."""

import inspect

from flask import Flask, render_template, request, send_file

from playlist_videos import (
    build_empty_pdf_result,
    build_excel_filename,
    build_search_excel_filename,
    derive_book_query_from_playlist,
    format_duration,
    format_number,
    format_upload_date,
    list_playlist_videos,
    playlist_workbook_bytes,
    search_trusted_book_pdfs,
    search_topic_videos,
    search_workbook_bytes,
)

app = Flask(__name__)
DOWNLOAD_NAME_ARG = (
    "download_name"
    if "download_name" in inspect.signature(send_file).parameters
    else "attachment_filename"
)


def render_home(
    playlist_error=None,
    playlist_input="",
    playlist_result=None,
    playlist_pdf_error=None,
    playlist_pdf_result=None,
    search_error=None,
    search_input="",
    search_result=None,
    search_pdf_error=None,
    search_pdf_result=None,
    status_code=200,
):
    """Render the shared home page template."""
    return (
        render_template(
            "index.html",
            format_duration=format_duration,
            format_number=format_number,
            format_upload_date=format_upload_date,
            playlist_input=playlist_input,
            playlist_error=playlist_error,
            playlist_result=playlist_result,
            playlist_pdf_error=playlist_pdf_error,
            playlist_pdf_result=playlist_pdf_result,
            search_error=search_error,
            search_input=search_input,
            search_result=search_result,
            search_pdf_error=search_pdf_error,
            search_pdf_result=search_pdf_result,
        ),
        status_code,
    )


@app.route("/", methods=["GET", "POST"])
def index():
    """Show the form and optionally render fetched playlist results."""
    playlist_input = ""
    playlist_result = None
    playlist_error = None
    playlist_pdf_result = None
    playlist_pdf_error = None

    if request.method == "POST":
        playlist_input = request.form.get("playlist", "").strip()
        if not playlist_input:
            playlist_error = "Paste a YouTube playlist URL or raw playlist ID."
        else:
            try:
                playlist_result = list_playlist_videos(playlist_input)
            except Exception as exc:
                playlist_error = str(exc)
            else:
                try:
                    playlist_pdf_result = search_trusted_book_pdfs(
                        derive_book_query_from_playlist(playlist_result)
                    )
                except Exception as exc:
                    playlist_pdf_error = str(exc)

    return render_home(
        playlist_input=playlist_input,
        playlist_result=playlist_result,
        playlist_error=playlist_error,
        playlist_pdf_result=playlist_pdf_result,
        playlist_pdf_error=playlist_pdf_error,
        status_code=200 if playlist_error is None else 400,
    )


@app.route("/search", methods=["POST"])
def search():
    """Search YouTube videos for a topic and return screened recommendations."""
    search_input = request.form.get("topic", "").strip()
    if not search_input:
        return render_home(
            search_input=search_input,
            search_error="Enter a topic prompt to search for YouTube videos.",
            status_code=400,
        )

    try:
        search_result = search_topic_videos(search_input)
    except Exception as exc:
        return render_home(
            search_input=search_input,
            search_error=str(exc),
            status_code=400,
        )

    search_pdf_result = None
    search_pdf_error = None
    try:
        search_pdf_result = search_trusted_book_pdfs(search_input)
    except Exception as exc:
        search_pdf_error = str(exc)

    return render_home(
        search_input=search_input,
        search_result=search_result,
        search_pdf_result=search_pdf_result,
        search_pdf_error=search_pdf_error,
    )


@app.route("/download-search", methods=["POST"])
def download_search():
    """Fetch screened search results and return them as an Excel file."""
    search_input = request.form.get("topic", "").strip()
    if not search_input:
        return render_home(
            search_input=search_input,
            search_error="Enter a topic prompt to search for YouTube videos.",
            status_code=400,
        )

    try:
        search_result = search_topic_videos(search_input)
    except Exception as exc:
        return render_home(
            search_input=search_input,
            search_error=str(exc),
            status_code=400,
        )

    try:
        search_pdf_result = search_trusted_book_pdfs(search_input)
    except Exception:
        search_pdf_result = build_empty_pdf_result(
            search_input,
            note=(
                "No validated public book PDFs were available when the workbook was generated."
            ),
        )

    workbook_stream = search_workbook_bytes(search_result, pdf_data=search_pdf_result)
    send_file_kwargs = {
        DOWNLOAD_NAME_ARG: build_search_excel_filename(search_result),
        "as_attachment": True,
        "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }
    return send_file(workbook_stream, **send_file_kwargs)


@app.route("/download", methods=["POST"])
def download():
    """Fetch a playlist and return the results as an Excel file."""
    playlist_input = request.form.get("playlist", "").strip()
    if not playlist_input:
        return render_home(
            playlist_input=playlist_input,
            playlist_error="Paste a YouTube playlist URL or raw playlist ID.",
            status_code=400,
        )

    try:
        result = list_playlist_videos(playlist_input)
    except Exception as exc:
        return render_home(
            playlist_input=playlist_input,
            playlist_error=str(exc),
            status_code=400,
        )

    try:
        playlist_pdf_result = search_trusted_book_pdfs(
            derive_book_query_from_playlist(result)
        )
    except Exception:
        playlist_pdf_result = build_empty_pdf_result(
            derive_book_query_from_playlist(result),
            note=(
                "No validated public book PDFs were available when the workbook was generated."
            ),
        )

    workbook_stream = playlist_workbook_bytes(result, pdf_data=playlist_pdf_result)
    send_file_kwargs = {
        DOWNLOAD_NAME_ARG: build_excel_filename(result),
        "as_attachment": True,
        "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }
    return send_file(workbook_stream, **send_file_kwargs)


if __name__ == "__main__":
    app.run(debug=True)
