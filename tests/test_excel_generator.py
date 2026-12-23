"""Unit and API tests for excel_generator and /generateExcel Flask routes.

All Instagram scraping, image downloads, and Gemini API calls are mocked.
"""

from __future__ import annotations

import io
import json
import time
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment

from app import create_app
from excel_generator import (
    OUTPUT_COLUMNS,
    CarouselSlide,
    GeminiConfig,
    InstagramScrapeError,
    _sort_dom_carousel_slides,
    build_generated_excel_bytes,
    concat_achievement,
    extract_instagram_carousel,
    load_trusted_source_excel,
    normalize_student_program,
    parse_instagram_shortcode,
    run_generate_excel_pipeline,
)


def _make_mock_response(status_code: int = 200, json_data=None, text: str = "", headers=None):
    class _Resp:
        def __init__(self):
            self.status_code = status_code
            self._json = json_data
            self.text = text
            self.headers = headers or {}

        def json(self):
            return self._json

    return _Resp()


def test_normalize_student_program_mappings():
    assert normalize_student_program("International Business Management - Regular Class", "2024") == "IBM RC - 2024"
    assert normalize_student_program("International Business Management (International Class)", "23") == "IBM IC - 2023"
    assert normalize_student_program("IBM RC", "2025") == "IBM RC - 2025"
    assert normalize_student_program("IBM IC", "'24") == "IBM IC - 2024"
    assert normalize_student_program("Medical Regular Class", "2022") == "MED - 2022"
    assert normalize_student_program("Medical International Class", "2023") == "MED IC - 2023"
    assert normalize_student_program("Kedokteran", "2024") == "MED - 2024"
    assert normalize_student_program("Kedokteran (International Class)", "2024") == "MED IC - 2024"
    assert normalize_student_program("Dental Medicine", "2025") == "DEM - 2025"
    assert normalize_student_program("Kedokteran Gigi", "2024") == "DEM - 2024"
    assert normalize_student_program("Informatics", "2024") == "IMT - 2024"
    assert normalize_student_program("Information Multimedia Technology & Communication", "2023") == "IMT - 2023"
    assert normalize_student_program("IMT-AI", "2025") == "IMT - 2025"
    assert normalize_student_program("Communication Science", "2024") == "COM - 2024"
    assert normalize_student_program("Communication Business and Media", "2025") == "COM - 2025"
    assert normalize_student_program("Hotel & Tourism Business", "2024") == "HTEB - 2024"
    assert normalize_student_program("Hotel Tourism and Event Business", "2025") == "HTEB - 2025"
    assert normalize_student_program("Food Technology", "2024") == "FTP - 2024"
    assert normalize_student_program("Psychology", "2023") == "PSY - 2023"
    assert normalize_student_program("School of Creative Industry", "2025") == "SCI - 2025"
    assert normalize_student_program("Visual Communication Design", "2024") == "VCD - 2024"


def test_concat_achievement():
    assert concat_achievement("Gold III Medal\n", "11th Brawijaya\nChoir Festival") == "Gold III Medal 11th Brawijaya Choir Festival"
    assert concat_achievement("Juara 1", "") == "Juara 1"


def test_load_trusted_source_excel_merged_cells_and_comments(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Prestasi UCS"
    ws.append(["No", "Bulan", "Prestasi", "Nama Acara", "Nama Mahasiswa"])
    ws.append([1, "Juli", "Juara 2", "HIGC Season 2", "Nama Lengkap: Jason Christian\nProdi: COM\nTahun Angkatan: 2024"])
    ws.append([None, None, "Juara 3", "Ekspectanica", None])
    ws.merge_cells("E2:E3")

    # Comment fallback row when cell E4 is blank
    ws.append([2, "Juli", "Juara 1", "NASBUC 2025", None])
    ws["E4"].comment = Comment(
        "Comment:\nNama lengkap: Alvin Wilbertson Gunawan\nProdi: IBM-RC\nTahun angkatan: 2024",
        "Tester",
    )

    xlsx_path = tmp_path / "trusted.xlsx"
    wb.save(xlsx_path)

    records = load_trusted_source_excel(xlsx_path)
    assert len(records) == 3
    assert records[0].achievement == "Juara 2 HIGC Season 2"
    assert "Jason Christian" in records[0].students_text
    assert records[1].achievement == "Juara 3 Ekspectanica"
    assert "Jason Christian" in records[1].students_text  # propagated from merged E2:E3
    assert records[2].achievement == "Juara 1 NASBUC 2025"
    assert "Alvin Wilbertson Gunawan" in records[2].students_text  # from comment


def test_extract_instagram_carousel_from_mock_api_and_manual():
    assert parse_instagram_shortcode("https://www.instagram.com/p/DaSP1MYFK-S/?img_index=1") == "DaSP1MYFK-S"

    def fake_get(url, headers=None, timeout=15):
        if "web_info" in url:
            return _make_mock_response(
                200,
                json_data={
                    "items": [
                        {
                            "carousel_media": [
                                {"image_versions2": {"candidates": [{"url": "https://cdn.example.com/1.jpg", "width": 1080, "height": 1350}]}},
                                {"image_versions2": {"candidates": [{"url": "https://cdn.example.com/2.jpg", "width": 1080, "height": 1350}]}},
                                {"image_versions2": {"candidates": [{"url": "https://cdn.example.com/3.jpg", "width": 1080, "height": 1350}]}},
                            ]
                        }
                    ]
                },
                headers={"Content-Type": "application/json"},
            )
        return _make_mock_response(404)

    slides = extract_instagram_carousel(
        "https://www.instagram.com/p/DaSP1MYFK-S/?img_index=1",
        http_get=fake_get,
    )
    assert len(slides) == 3
    assert slides[0].ig_url == "https://www.instagram.com/p/DaSP1MYFK-S/?img_index=1"
    assert slides[0].photo_url == "https://cdn.example.com/1.jpg"
    assert slides[1].ig_url == "https://www.instagram.com/p/DaSP1MYFK-S/?img_index=2"
    assert slides[2].photo_url == "https://cdn.example.com/3.jpg"

    manual = extract_instagram_carousel(
        "https://www.instagram.com/p/DaSP1MYFK-S/?img_index=1",
        manual_slide_urls=["https://m.example.com/a.jpg", "https://m.example.com/b.jpg"],
    )
    assert [s.photo_url for s in manual] == ["https://m.example.com/a.jpg", "https://m.example.com/b.jpg"]


def test_pipeline_ok_warning_and_failed_plus_excel_export(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Prestasi UCS"
    ws.append(["Prestasi", "Nama Acara", "Nama Mahasiswa"])
    ws.append(["Juara 1", "Coding Fest 2026", "Nama Lengkap: Andi Wijaya\nProdi: Informatika\nTahun Angkatan: 2024"])
    src_path = tmp_path / "src.xlsx"
    wb.save(src_path)
    records = load_trusted_source_excel(src_path)

    def fake_extractor(url, manual_slide_urls=None, manual_slide_images=None):
        return [
            CarouselSlide(1, "https://www.instagram.com/p/ABC/?img_index=1", "https://cdn.example.com/cover.jpg"),
            CarouselSlide(2, "https://www.instagram.com/p/ABC/?img_index=2", "https://cdn.example.com/s2.jpg"),
            CarouselSlide(3, "https://www.instagram.com/p/ABC/?img_index=3", "https://cdn.example.com/s3.jpg"),
        ]

    call_count = {"n": 0}

    def fake_gemini(cfg, parts):
        call_count["n"] += 1
        # Slide 2 Vision: 2 students (1 matched in Excel, 1 not in Excel)
        if call_count["n"] == 1:
            return {
                "detection_ok": True,
                "failure_reason": "",
                "achievement_title": "Juara 1 Coding Fest 2026",
                "students": [
                    {"name": "Andi W.", "program_raw": "IMT", "year_raw": "24"},
                    {"name": "Mister X", "program_raw": "Psychology", "year_raw": "2025"},
                ],
            }
        # Slide 2 Matching
        if call_count["n"] == 2:
            return {
                "results": [
                    {
                        "detected_name": "Andi W.",
                        "matched": True,
                        "source_row": 2,
                        "winner_name": "Andi Wijaya",
                        "prodi_raw": "Informatika",
                        "year_raw": "2024",
                    },
                    {
                        "detected_name": "Mister X",
                        "matched": False,
                        "source_row": None,
                        "winner_name": "Mister X",
                        "prodi_raw": "Psychology",
                        "year_raw": "2025",
                    },
                ]
            }
        # Slide 3 Vision: unreadable
        return {
            "detection_ok": False,
            "failure_reason": "Teks buram",
            "achievement_title": "",
            "students": [],
        }

    result = run_generate_excel_pipeline(
        "https://www.instagram.com/p/ABC/?img_index=1",
        records,
        GeminiConfig(api_key="real-looking-test-key", model="gemini-2.5-flash"),
        carousel_extractor=fake_extractor,
        image_downloader=lambda u: (b"\xff\xd8\xff\xe0img", "image/jpeg"),
        gemini_caller=fake_gemini,
    )

    assert result["summary"]["ok"] == 1
    assert result["summary"]["warning"] == 1
    assert result["summary"]["failed"] == 1

    r_ok, r_warn, r_fail = result["rows"]
    assert r_ok["WINNER_NAME"] == "Andi Wijaya"
    assert r_ok["STUDENT_PROGRAM"] == "IMT - 2024"
    assert r_ok["ACHIEVEMENT"] == "Juara 1 Coding Fest 2026"
    assert r_ok["WARNING"] == ""

    assert r_warn["status"] == "warning"
    assert r_warn["STUDENT_PROGRAM"] == "PSY - 2025"
    assert r_warn["WARNING"].startswith("WARNING:")

    assert r_fail["status"] == "failed"
    assert r_fail["WARNING"] == "FAILED: Teks buram"

    xlsx_bytes = build_generated_excel_bytes(result["rows"])
    out_wb = load_workbook(io.BytesIO(xlsx_bytes))
    out_ws = out_wb["Recipients"]
    headers = [c.value for c in out_ws[1]]
    assert headers == OUTPUT_COLUMNS
    assert out_ws.cell(row=2, column=1).value in (None, "")  # email empty
    assert out_ws.cell(row=2, column=4).value in (None, "")  # PARENT_NAME empty
    assert out_ws.cell(row=2, column=10).value in (None, "")
    assert "FFEDD5" in (out_ws.cell(row=3, column=10).fill.start_color.rgb or "")
    assert "FEE2E2" in (out_ws.cell(row=4, column=10).fill.start_color.rgb or "")
    out_wb.close()


def test_flask_generate_excel_routes(tmp_path: Path):
    (tmp_path / "template.html").write_text("<p>{{WINNER_NAME}}</p>", encoding="utf-8")
    env_file = tmp_path / ".env"
    env_file.write_text(
        "GEMINI_API_KEY=test-gemini-key-123\n"
        "GEMINI_MODEL=gemini-2.5-flash\n",
        encoding="utf-8",
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Prestasi UCS"
    ws.append(["Prestasi", "Nama Acara", "Nama Mahasiswa"])
    ws.append(["Juara 1", "Test Cup 2026", "Nama Lengkap: Budi\nProdi: IBM IC\nTahun Angkatan: 2025"])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    def fake_extractor(url, manual_slide_urls=None, manual_slide_images=None):
        return [
            CarouselSlide(1, "https://www.instagram.com/p/XYZ/?img_index=1", "https://cdn.example.com/1.jpg"),
            CarouselSlide(2, "https://www.instagram.com/p/XYZ/?img_index=2", "https://cdn.example.com/2.jpg"),
        ]

    seq = {"n": 0}

    def fake_gemini(cfg, parts):
        seq["n"] += 1
        if seq["n"] == 1:
            return {
                "detection_ok": True,
                "failure_reason": "",
                "achievement_title": "Juara 1 Test Cup 2026",
                "students": [{"name": "Budi", "program_raw": "IBM IC", "year_raw": "2025"}],
            }
        return {
            "results": [
                {
                    "detected_name": "Budi",
                    "matched": True,
                    "source_row": 2,
                    "winner_name": "Budi",
                    "prodi_raw": "IBM IC",
                    "year_raw": "2025",
                }
            ]
        }

    app = create_app(
        base_dir=tmp_path,
        env_path=env_file,
        log_path=tmp_path / "send_log.csv",
        prefs_path=tmp_path / "user_preferences.json",
        state_dir=tmp_path / ".postic_state",
        carousel_extractor=fake_extractor,
        slide_image_downloader=lambda u: (b"\xff\xd8\xff\xe0img", "image/jpeg"),
        gemini_caller=fake_gemini,
    )
    client = app.test_client()

    assert client.get("/generateExcel").status_code == 200
    assert client.get("/static/generate_excel.js").status_code == 200

    cfg = client.get("/api/generate-excel/config").get_json()
    assert cfg["gemini_configured"] is True
    assert "gemini_api_key" not in cfg

    start_res = client.post(
        "/api/generate-excel/start",
        data={
            "monthly_ig_url": "https://www.instagram.com/p/XYZ/?img_index=1",
            "trusted_excel": (buf, "trusted.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert start_res.status_code == 202
    job_id = start_res.get_json()["job_id"]

    job = None
    for _ in range(50):
        job = client.get(f"/api/generate-excel/{job_id}").get_json()
        if job["status"] in {"done", "error"}:
            break
        time.sleep(0.05)

    assert job is not None and job["status"] == "done"
    assert job["summary"]["ok"] == 1
    assert job["rows"][0]["STUDENT_PROGRAM"] == "IBM IC - 2025"

    export_res = client.post("/api/generate-excel/export", json={"rows": job["rows"]})
    assert export_res.status_code == 200
    assert export_res.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    handoff = client.post(
        "/api/generate-excel/send-to-postic",
        json={"rows": job["rows"], "filename": "auto_batch.xlsx"},
    )
    assert handoff.status_code == 200
    assert handoff.get_json()["ok"] is True
    assert (tmp_path / ".postic_state" / "last_upload.xlsx").is_file()


def test_scrape_diagnostics_and_escaped_context_json():
    # 1. Properly decode JSON-escaped contextJSON from embed/captioned
    inner = {
        "gql_data": {
            "shortcode_media": {
                "edge_sidecar_to_children": {
                    "edges": [
                        {"node": {"display_url": "https://cdn.example.com/s1.jpg"}},
                        {"node": {"display_url": "https://cdn.example.com/s2.jpg"}},
                    ]
                }
            }
        }
    }
    escaped_context = json.dumps(json.dumps(inner))
    embed_html = f'<script>var cfg = {{"contextJSON":{escaped_context}}};</script>'

    def fake_embed_get(url, headers=None, timeout=15):
        if "embed/captioned" in url:
            return _make_mock_response(200, text=embed_html, headers={"Content-Type": "text/html"})
        return _make_mock_response(401, text='{"message":"Please wait"}', headers={"Content-Type": "application/json"})

    slides = extract_instagram_carousel(
        "https://www.instagram.com/p/TestCtx/?img_index=1",
        http_get=fake_embed_get,
    )
    assert [s.photo_url for s in slides] == [
        "https://cdn.example.com/s1.jpg",
        "https://cdn.example.com/s2.jpg",
    ]

    # 2. Parse <script type="application/json"> from public post HTML
    post_payload = {
        "require": [
            {
                "edge_sidecar_to_children": {
                    "edges": [
                        {"node": {"display_url": "https://cdn.example.com/p1.jpg"}},
                        {"node": {"display_url": "https://cdn.example.com/p2.jpg"}},
                    ]
                }
            }
        ]
    }
    post_html = f'<html><script type="application/json">{json.dumps(post_payload)}</script></html>'

    def fake_post_html_get(url, headers=None, timeout=15):
        if url.endswith("/p/TestPost/"):
            return _make_mock_response(200, text=post_html, headers={"Content-Type": "text/html"})
        return _make_mock_response(403, text="", headers={"Content-Type": "text/html"})

    slides2 = extract_instagram_carousel(
        "https://www.instagram.com/p/TestPost/?img_index=1",
        http_get=fake_post_html_get,
    )
    assert [s.photo_url for s in slides2] == [
        "https://cdn.example.com/p1.jpg",
        "https://cdn.example.com/p2.jpg",
    ]

    # 3. All endpoints fail -> InstagramScrapeError carries detailed diagnostics
    def fake_fail_get(url, headers=None, timeout=15):
        return _make_mock_response(401, text='{"message":"require_login"}', headers={"Content-Type": "application/json"})

    with pytest.raises(InstagramScrapeError) as exc_info:
        extract_instagram_carousel(
            "https://www.instagram.com/p/FailCode/?img_index=1",
            http_get=fake_fail_get,
        )
    joined = "\n".join(exc_info.value.diagnostics)
    assert "api/web_info" in joined
    assert "HTTP 401" in joined
    assert "post HTML" in joined
    assert "Playwright" in joined


def test_flask_generate_excel_returns_scrape_diagnostics(tmp_path: Path):
    (tmp_path / "template.html").write_text("<p>{{WINNER_NAME}}</p>", encoding="utf-8")
    env_file = tmp_path / ".env"
    env_file.write_text("GEMINI_API_KEY=test-gemini-key-123\n", encoding="utf-8")

    wb = Workbook()
    ws = wb.active
    ws.title = "Prestasi UCS"
    ws.append(["Prestasi", "Nama Acara", "Nama Mahasiswa"])
    ws.append(["Juara 1", "Cup", "Budi"])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    def failing_extractor(url, manual_slide_urls=None, manual_slide_images=None):
        raise InstagramScrapeError(
            "Gagal mengambil gambar carousel dari Instagram.",
            diagnostics=["api/web_info: HTTP 401", "embed: redirect ke login"],
        )

    app = create_app(
        base_dir=tmp_path,
        env_path=env_file,
        log_path=tmp_path / "send_log.csv",
        prefs_path=tmp_path / "user_preferences.json",
        state_dir=tmp_path / ".postic_state",
        carousel_extractor=failing_extractor,
    )
    client = app.test_client()

    start = client.post(
        "/api/generate-excel/start",
        data={
            "monthly_ig_url": "https://www.instagram.com/p/FailCode/?img_index=1",
            "trusted_excel": (buf, "trusted.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert start.status_code == 202
    job_id = start.get_json()["job_id"]

    job = None
    for _ in range(50):
        job = client.get(f"/api/generate-excel/{job_id}").get_json()
        if job["status"] in {"done", "error"}:
            break
        time.sleep(0.05)

    assert job is not None and job["status"] == "error"
    assert job["diagnostics"] == ["api/web_info: HTTP 401", "embed: redirect ke login"]


def test_sort_dom_carousel_slides():
    entries = [
        (1437, "https://cdn.example.com/slide4.jpg"),
        (0, "https://cdn.example.com/slide1.jpg"),
        (479, "https://cdn.example.com/slide2.jpg"),
        (479, "https://cdn.example.com/slide2_dup.jpg"),
        (958, "https://cdn.example.com/s150x150/avatar.jpg"),
        (958, "https://cdn.example.com/slide3.jpg"),
        (1916, "https://cdn.example.com/slide1.jpg"),
    ]
    assert _sort_dom_carousel_slides(entries) == [
        "https://cdn.example.com/slide1.jpg",
        "https://cdn.example.com/slide2.jpg",
        "https://cdn.example.com/slide3.jpg",
        "https://cdn.example.com/slide4.jpg",
    ]
