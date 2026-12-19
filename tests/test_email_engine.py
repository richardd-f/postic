"""Unit and API tests for email_engine, CLI helpers, and Flask Web UI.

All SMTP interactions are mocked; no real emails are ever sent.
"""

from __future__ import annotations

import io
import smtplib
import time
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from app import create_app
from email_engine import (
    SMTPConfig,
    extract_image_placeholders,
    extract_placeholders,
    extract_static_images,
    generate_excel_bytes,
    generate_excel_file,
    load_excel_data,
    load_user_preferences,
    prepare_email_html_and_assets,
    prepare_html_and_inline_assets,
    read_send_log,
    render_previews,
    render_template_string,
    rewrite_asset_paths_for_preview,
    rewrite_asset_paths_for_web,
    save_user_preferences,
    send_emails_batch,
    validate_dataset,
)

ROOT_DIR = Path(__file__).resolve().parent.parent


class FakeSMTP:
    def __init__(self, host: str, port: int, context=None, fail_on: set[str] | None = None):
        self.host = host
        self.port = port
        self.context = context
        self.fail_on = fail_on or set()
        self.logged_in_as: tuple[str, str] | None = None
        self.sent_messages = []
        self.closed = False

    def login(self, user: str, password: str) -> None:
        self.logged_in_as = (user, password)

    def send_message(self, msg) -> None:
        to_addr = str(msg["To"])
        if to_addr in self.fail_on:
            raise smtplib.SMTPException(f"Rejected {to_addr}")
        self.sent_messages.append(msg)

    def quit(self) -> None:
        self.closed = True


def test_extract_placeholders_default_template():
    content = (ROOT_DIR / "template.html").read_text(encoding="utf-8")
    found = extract_placeholders(content)
    assert found == [
        "WINNER_IG_URL",
        "WINNER_PHOTO_URL",
        "PARENT_NAME",
        "WINNER_NAME",
        "STUDENT_PROGRAM",
        "ACHIEVEMENT",
        "MONTHLY_IG_URL",
        "MONTHLY_PHOTO_URL",
    ]


def test_extract_placeholders_zero_hardcode_arbitrary_variable():
    custom_html = "<p>{{tanggal_lomba}} - {{ TANGGAL_LOMBA }} - {{kode_pos}}</p>"
    subject = "Undangan {{nama_acara}} tanggal {{tanggal_lomba}}"
    assert extract_placeholders(custom_html, subject) == [
        "TANGGAL_LOMBA",
        "KODE_POS",
        "NAMA_ACARA",
    ]


def test_excel_generation_and_loading_case_insensitive(tmp_path: Path):
    xlsx_path = tmp_path / "dynamic.xlsx"
    generate_excel_file(
        ["TANGGAL_LOMBA", "NAMA_PESERTA"],
        xlsx_path,
        sample_rows=[
            {
                "email": "peserta@example.com",
                "tanggal_lomba": "2026-12-20",
                "nama_peserta": "Andi Wijaya",
            }
        ],
    )
    wb = load_workbook(xlsx_path)
    assert [c.value for c in wb.active[1]] == ["email", "TANGGAL_LOMBA", "NAMA_PESERTA"]
    wb.close()

    dataset = load_excel_data(xlsx_path)
    assert len(dataset.rows) == 1
    assert dataset.rows[0].email == "peserta@example.com"
    assert dataset.rows[0].values["TANGGAL_LOMBA"] == "2026-12-20"
    assert dataset.rows[0].values["NAMA_PESERTA"] == "Andi Wijaya"


def test_validation_detects_missing_email_missing_column_and_empty_cells(tmp_path: Path):
    from openpyxl import Workbook

    tpl = "<p>{{NAMA}} - {{KOTA}}</p>"

    # Missing email column & missing KOTA column
    wb1 = Workbook()
    wb1.active.append(["nama"])
    wb1.active.append(["Budi"])
    p1 = tmp_path / "bad.xlsx"
    wb1.save(p1)
    report1 = validate_dataset(load_excel_data(p1), tpl)
    assert report1.has_blocking_errors is True
    assert report1.has_email_column is False
    assert report1.missing_columns == ["KOTA"]

    # Valid headers, 1 ready, 1 warning (empty cell), 1 invalid email
    wb2 = Workbook()
    ws = wb2.active
    ws.append(["email", "nama", "kota"])
    ws.append(["ok@example.com", "Budi", "Surabaya"])
    ws.append(["warn@example.com", "Ani", ""])
    ws.append(["bukan-email", "Cici", "Malang"])
    ws.append([None, None, None])  # blank row should be ignored
    p2 = tmp_path / "mixed.xlsx"
    wb2.save(p2)

    ds2 = load_excel_data(p2)
    assert len(ds2.rows) == 3
    report2 = validate_dataset(ds2, tpl)
    assert report2.has_blocking_errors is False
    assert report2.ready_count == 1
    assert report2.warning_count == 1
    assert report2.invalid_count == 1
    assert report2.row_results[1].empty_fields == ["KOTA"]


def test_render_template_string_escapes_html_and_preserves_css():
    tpl = "<style>body { color: #000; }</style><p>{{NAMA}}</p><a href=\"{{LINK}}\">x</a>"
    values = {"NAMA": "A & B <C>", "LINK": "https://example.com/?a=1&b=2"}
    rendered_html = render_template_string(tpl, values, escape_html=True)
    assert "body { color: #000; }" in rendered_html
    assert "A &amp; B &lt;C&gt;" in rendered_html
    assert "https://example.com/?a=1&amp;b=2" in rendered_html

    rendered_subject = render_template_string("Halo {{NAMA}}!", values, escape_html=False)
    assert rendered_subject == "Halo A & B <C>!"


def test_asset_rewriting_and_inline_cid_and_traversal_block(tmp_path: Path):
    img_dir = tmp_path / "images"
    img_dir.mkdir()
    logo = img_dir / "logo.png"
    logo.write_bytes(b"\x89PNG\r\n\x1a\nfake")
    bg = img_dir / "bg.png"
    bg.write_bytes(b"\x89PNG\r\n\x1a\nbg")

    html_src = (
        '<div style="background-image: url(\'images/bg.png\');">'
        '<img src="images/logo.png">'
        '<img src="../secret.txt">'
        '<img src="https://cdn.example.com/ext.png">'
        "</div>"
    )
    (tmp_path / "secret.txt").write_text("no", encoding="utf-8")

    # Preview relative rewrite
    preview_dir = tmp_path / "output_preview"
    preview_html = rewrite_asset_paths_for_preview(html_src, tmp_path, preview_dir)
    assert "url('../images/bg.png')" in preview_html
    assert 'src="../images/logo.png"' in preview_html
    assert 'src="../secret.txt"' in preview_html  # untouched (blocked)
    assert 'src="https://cdn.example.com/ext.png"' in preview_html

    # Web route rewrite
    web_html = rewrite_asset_paths_for_web(html_src, tmp_path, "/assets/default")
    assert "url('/assets/default/images/bg.png')" in web_html
    assert 'src="/assets/default/images/logo.png"' in web_html

    # Inline CID mode (default 'embed' embeds both local files and remote URLs)
    cid_html, inline_assets = prepare_html_and_inline_assets(
        html_src,
        tmp_path,
        "",
        image_fetcher=lambda url: (b"\x89PNG\r\n\x1a\next", "image", "png", "ext.png"),
    )
    assert "cid:img0@local.mailer" in cid_html
    assert "cid:img1@local.mailer" in cid_html
    assert "cid:img2@local.mailer" in cid_html
    assert len(inline_assets) == 3

    # Public base URL mode (only applies to local assets in 'url' mode)
    url_html, no_inline = prepare_html_and_inline_assets(
        html_src, tmp_path, "https://assets.example.com/email", image_mode="url"
    )
    assert 'src="https://assets.example.com/email/images/logo.png"' in url_html
    assert "url('https://assets.example.com/email/images/bg.png')" in url_html
    assert no_inline == []


def test_prepare_html_image_modes_remote_embed_and_url(tmp_path: Path):
    fetched_urls: list[str] = []

    def fake_fetcher(url: str):
        fetched_urls.append(url)
        return (b"\x89PNG\r\n\x1a\nremote", "image", "png", "photo.png")

    html_src = (
        '<img src="https://cdn.example.com/photo.png?a=1&amp;b=2">'
        '<div style="background-image: url(\'https://cdn.example.com/photo.png?a=1&amp;b=2\');"></div>'
    )

    # Embed mode downloads once, unescapes &amp;, and rewrites both occurrences to CID
    embedded_html, assets = prepare_html_and_inline_assets(
        html_src, tmp_path, image_mode="embed", image_fetcher=fake_fetcher
    )
    assert fetched_urls == ["https://cdn.example.com/photo.png?a=1&b=2"]
    assert "cid:img0@local.mailer" in embedded_html
    assert "https://cdn.example.com" not in embedded_html
    assert len(assets) == 1
    assert assets[0].maintype == "image"
    assert assets[0].subtype == "png"

    # URL mode leaves remote URLs untouched and never calls image_fetcher
    fetched_urls.clear()
    direct_html, no_assets = prepare_html_and_inline_assets(
        html_src, tmp_path, image_mode="url", image_fetcher=fake_fetcher
    )
    assert fetched_urls == []
    assert "https://cdn.example.com/photo.png?a=1&amp;b=2" in direct_html
    assert no_assets == []


def test_send_emails_batch_embed_cache_and_failure_marks_failed(tmp_path: Path):
    xlsx = tmp_path / "r.xlsx"
    generate_excel_file(
        ["NAMA", "FOTO"],
        xlsx,
        sample_rows=[
            {"email": "one@example.com", "NAMA": "Satu", "FOTO": "https://img.example.com/shared.jpg"},
            {"email": "two@example.com", "NAMA": "Dua", "FOTO": "https://img.example.com/shared.jpg"},
            {"email": "bad@example.com", "NAMA": "Tiga", "FOTO": "https://img.example.com/missing.jpg"},
        ],
    )
    dataset = load_excel_data(xlsx)
    cfg = SMTPConfig(
        gmail_user="sender@gmail.com",
        gmail_app_password="secretapppassword",
        sender_name="UC Sender",
        email_subject="Halo {{NAMA}}!",
        send_delay_seconds=0,
        image_mode="embed",
    )
    calls: list[str] = []

    def fake_fetcher(url: str):
        calls.append(url)
        if "missing.jpg" in url:
            raise RuntimeError("HTTP 404 Not Found")
        return (b"\xff\xd8\xff\xe0jpeg", "image", "jpeg", "shared.jpg")

    created_servers: list[FakeSMTP] = []

    def _factory(host, port, context=None):
        srv = FakeSMTP(host, port, context=context)
        created_servers.append(srv)
        return srv

    log_path = tmp_path / "send_log.csv"
    results = send_emails_batch(
        rows=dataset.rows,
        template_html='<p>{{NAMA}}</p><img src="{{FOTO}}">',
        asset_root=tmp_path,
        config=cfg,
        log_path=log_path,
        smtp_factory=_factory,
        sleep_fn=lambda _: None,
        image_fetcher=fake_fetcher,
    )

    # shared.jpg downloaded only once via batch cache, missing.jpg failed row without aborting batch
    assert calls == [
        "https://img.example.com/shared.jpg",
        "https://img.example.com/missing.jpg",
    ]
    assert [r.status for r in results] == ["OK", "OK", "FAILED"]
    assert "missing.jpg" in results[2].error
    assert "404" in results[2].error
    assert len(created_servers[0].sent_messages) == 2

    logs = read_send_log(log_path)
    assert len(logs) == 3
    bad_log = next(l for l in logs if l["email"] == "bad@example.com")
    assert bad_log["status"] == "FAILED"


def test_render_previews_creates_numbered_files(tmp_path: Path):
    xlsx = tmp_path / "data.xlsx"
    generate_excel_file(
        ["NAMA_LENGKAP"],
        xlsx,
        sample_rows=[
            {"email": "a@example.com", "NAMA_LENGKAP": "Stefanie Aurelia"},
            {"email": "b@example.com", "NAMA_LENGKAP": "Budi Santoso"},
        ],
    )
    dataset = load_excel_data(xlsx)
    out = render_previews(
        dataset=dataset,
        template_html="<title></title><p>Halo {{NAMA_LENGKAP}}</p>",
        asset_root=tmp_path,
        output_dir=tmp_path / "out",
        subject_template="Selamat {{NAMA_LENGKAP}}",
    )
    assert [p.name for p in out] == ["01_stefanie_aurelia.html", "02_budi_santoso.html"]
    text = out[0].read_text(encoding="utf-8")
    assert "<title>Selamat Stefanie Aurelia</title>" in text
    assert "Halo Stefanie Aurelia" in text


def test_send_emails_batch_mocked_smtp_and_csv_log(tmp_path: Path):
    img_dir = tmp_path / "images"
    img_dir.mkdir()
    (img_dir / "pic.png").write_bytes(b"\x89PNG\r\n\x1a\ntest")

    xlsx = tmp_path / "r.xlsx"
    generate_excel_file(
        ["NAMA"],
        xlsx,
        sample_rows=[
            {"email": "ok@example.com", "NAMA": "Satu"},
            {"email": "fail@example.com", "NAMA": "Dua"},
        ],
    )
    dataset = load_excel_data(xlsx)
    cfg = SMTPConfig(
        gmail_user="sender@gmail.com",
        gmail_app_password="secretapppassword",
        sender_name="UC Sender",
        email_subject="Halo {{NAMA}}!",
        send_delay_seconds=1.5,
    )
    log_path = tmp_path / "send_log.csv"
    sleeps: list[float] = []
    created_servers: list[FakeSMTP] = []

    def _factory(host, port, context=None):
        srv = FakeSMTP(host, port, context=context, fail_on={"fail@example.com"})
        created_servers.append(srv)
        return srv

    results = send_emails_batch(
        rows=dataset.rows,
        template_html='<p>Hai {{NAMA}}</p><img src="images/pic.png">',
        asset_root=tmp_path,
        config=cfg,
        log_path=log_path,
        smtp_factory=_factory,
        sleep_fn=sleeps.append,
    )

    assert len(created_servers) == 1
    srv = created_servers[0]
    assert srv.logged_in_as == ("sender@gmail.com", "secretapppassword")
    assert srv.closed is True
    assert sleeps == [1.5]
    assert [r.status for r in results] == ["OK", "FAILED"]

    msg = srv.sent_messages[0]
    assert msg["To"] == "ok@example.com"
    assert msg["Subject"] == "Halo Satu!"
    assert "UC Sender" in msg["From"]

    logs = read_send_log(log_path)
    assert len(logs) == 2
    assert {l["status"] for l in logs} == {"OK", "FAILED"}


def test_flask_web_ui_endpoints(tmp_path: Path):
    # Prepare isolated workspace copy with template.html and images/
    (tmp_path / "template.html").write_text(
        '<p>{{NAMA}} - {{TANGGAL}}</p><img src="images/test.png">',
        encoding="utf-8",
    )
    img_dir = tmp_path / "images"
    img_dir.mkdir()
    (img_dir / "test.png").write_bytes(b"\x89PNG\r\n\x1a\nimg")

    env_file = tmp_path / ".env"
    env_file.write_text(
        "GMAIL_USER=test@gmail.com\n"
        "GMAIL_APP_PASSWORD=abcd efgh ijkl mnop\n"
        "SENDER_NAME=Tester\n"
        "EMAIL_SUBJECT=Hai {{NAMA}}\n"
        "SEND_DELAY_SECONDS=0\n",
        encoding="utf-8",
    )

    created_servers: list[FakeSMTP] = []

    def _factory(host, port, context=None):
        srv = FakeSMTP(host, port, context=context)
        created_servers.append(srv)
        return srv

    flask_app = create_app(
        base_dir=tmp_path,
        env_path=env_file,
        log_path=tmp_path / "send_log.csv",
        smtp_factory=_factory,
        sleep_fn=lambda _: None,
        image_fetcher=lambda url: (b"\x89PNG\r\n\x1a\nrem", "image", "png", "rem.png"),
    )
    client = flask_app.test_client()

    assert client.get("/").status_code == 200
    assert client.get("/static/app.js").status_code == 200
    assert client.get("/assets/default/images/test.png").status_code == 200
    assert client.get("/assets/default/../.env").status_code in {400, 404}

    cfg = client.get("/api/config").get_json()
    assert cfg["smtp_configured"] is True
    assert cfg["image_mode"] == "embed"
    assert "gmail_app_password" not in cfg

    tpls = client.get("/api/templates").get_json()["templates"]
    assert len(tpls) == 1
    assert tpls[0]["id"] == "default"
    assert tpls[0]["placeholders"] == ["NAMA", "TANGGAL"]

    # Add new template via JSON paste
    res_add = client.post(
        "/api/templates",
        json={"name": "Promo Baru", "html": "<h1>Halo {{PESERTA}}</h1>"},
    )
    assert res_add.status_code == 201
    new_id = res_add.get_json()["template"]["id"]
    assert res_add.get_json()["template"]["placeholders"] == ["PESERTA"]

    # Add new template via ZIP bundle
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w") as zf:
        zf.writestr("export/index.html", '<p>{{ACARA}}</p><img src="images/b.png">')
        zf.writestr("export/images/b.png", b"\x89PNG\r\n\x1a\nb")
    zip_buf.seek(0)
    res_zip = client.post(
        "/api/templates",
        data={"name": "Zip Bundle", "file": (zip_buf, "bundle.zip")},
        content_type="multipart/form-data",
    )
    assert res_zip.status_code == 201
    zip_id = res_zip.get_json()["template"]["id"]
    assert client.get(f"/assets/{zip_id}/images/b.png").status_code == 200

    # Reject zip slip
    bad_zip = io.BytesIO()
    with zipfile.ZipFile(bad_zip, "w") as zf:
        zf.writestr("../evil.html", "<p>bad</p>")
    bad_zip.seek(0)
    assert (
        client.post(
            "/api/templates",
            data={"name": "Bad Zip", "file": (bad_zip, "bad.zip")},
            content_type="multipart/form-data",
        ).status_code
        == 400
    )

    # Download Excel template
    dl = client.get("/api/templates/default/excel-template")
    assert dl.status_code == 200
    assert dl.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    # Upload Excel file
    xlsx_bytes = generate_excel_bytes(["NAMA", "TANGGAL"])
    xlsx_path = tmp_path / "u.xlsx"
    generate_excel_file(
        ["NAMA", "TANGGAL"],
        xlsx_path,
        sample_rows=[{"email": "user@example.com", "NAMA": "Rina", "TANGGAL": "2026-12-21"}],
    )
    res_up = client.post(
        "/api/excel/upload",
        data={
            "template_id": "default",
            "subject": "Hai {{NAMA}}",
            "file": (io.BytesIO(xlsx_path.read_bytes()), "u.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert res_up.status_code == 200
    up_data = res_up.get_json()
    assert up_data["validation"]["has_blocking_errors"] is False
    assert up_data["validation"]["ready_count"] == 1
    assert xlsx_bytes  # sanity

    # Preview
    prev = client.post(
        "/api/preview",
        json={
            "template_id": "default",
            "subject": "Hai {{NAMA}}",
            "values": {"NAMA": "Rina", "TANGGAL": "2026-12-21"},
        },
    )
    assert prev.status_code == 200
    assert prev.get_json()["rendered_subject"] == "Hai Rina"
    assert "/assets/default/images/test.png" in prev.get_json()["rendered_html"]

    # Reject invalid image_mode
    assert (
        client.post(
            "/api/send",
            json={
                "template_id": "default",
                "subject": "Hai {{NAMA}}",
                "image_mode": "invalid",
                "rows": [
                    {
                        "row_number": 2,
                        "email": "user@example.com",
                        "values": {"NAMA": "Rina", "TANGGAL": "2026-12-21"},
                    }
                ],
            },
        ).status_code
        == 400
    )

    # Send via mocked background job
    send_res = client.post(
        "/api/send",
        json={
            "template_id": "default",
            "subject": "Hai {{NAMA}}",
            "delay_seconds": 0,
            "image_mode": "url",
            "rows": [
                {
                    "row_number": 2,
                    "email": "user@example.com",
                    "values": {"NAMA": "Rina", "TANGGAL": "2026-12-21"},
                }
            ],
        },
    )
    assert send_res.status_code == 202
    job_id = send_res.get_json()["job_id"]

    job = None
    for _ in range(50):
        job = client.get(f"/api/send/{job_id}").get_json()
        if job["status"] in {"done", "error"}:
            break
        time.sleep(0.05)

    assert job is not None and job["status"] == "done"
    assert job["ok_count"] == 1
    assert len(created_servers) == 1
    assert created_servers[0].sent_messages[0]["To"] == "user@example.com"

    # Delete custom template & refuse deleting default
    assert client.delete("/api/templates/default").status_code == 400
    assert client.delete(f"/api/templates/{new_id}").status_code == 200
    assert client.delete(f"/api/templates/{zip_id}").status_code == 200


def test_extract_image_placeholders_and_static_images_default_template():
    content = (ROOT_DIR / "template.html").read_text(encoding="utf-8")
    img_vars = extract_image_placeholders(content)
    assert img_vars == ["WINNER_PHOTO_URL", "MONTHLY_PHOTO_URL"]

    custom = (
        '<a href="{{LINK_ONLY}}"><img src="{{HERO_IMG}}"></a>'
        '<div style="background-image: url(\'{{BG_IMG}}\');"></div>'
    )
    assert extract_image_placeholders(custom) == ["HERO_IMG", "BG_IMG"]

    static_imgs = extract_static_images(content, ROOT_DIR)
    assert len(static_imgs) == 12
    by_path = {s.path: s for s in static_imgs}
    assert by_path["images/3_SA_Logo.png"].default_url.endswith("/SA%20Logo.png")
    assert by_path["images/4_CONGRATULIATIONS_2.png"].default_url.endswith(
        "/CONGRATULIATIONS%20%282%29.png"
    )
    assert by_path["images/1_COnratulations2.png"].kind == "background"
    assert by_path["images/6_Header-bg.png"].kind == "background"
    assert all(s.default_url.startswith("https://") for s in static_imgs)


def test_prepare_email_html_and_assets_per_variable_and_static_modes(tmp_path: Path):
    img_dir = tmp_path / "images"
    img_dir.mkdir()
    (img_dir / "a.png").write_bytes(b"\x89PNG\r\n\x1a\na")
    (img_dir / "b.png").write_bytes(b"\x89PNG\r\n\x1a\nb")

    tpl = (
        '<img src="images/a.png">'
        '<img src="images/b.png">'
        '<img src="{{VAR_EMBED}}">'
        '<img src="{{VAR_URL}}">'
        "<p>{{TEXT}}</p>"
    )
    shared_url = "https://cdn.example.com/pic.jpg?x=1&y=2"
    fetched: list[str] = []

    def fake_fetcher(url: str):
        fetched.append(url)
        return (b"\xff\xd8\xff\xe0jpeg", "image", "jpeg", "pic.jpg")

    rendered, assets = prepare_email_html_and_assets(
        tpl,
        values={"VAR_EMBED": shared_url, "VAR_URL": shared_url, "TEXT": "A & B"},
        asset_root=tmp_path,
        image_modes={"VAR_EMBED": "embed", "VAR_URL": "url"},
        static_image_settings={
            "images/a.png": {"mode": "url", "url": "https://static.example.com/a.png"},
            "images/b.png": {"mode": "local", "url": ""},
        },
        image_fetcher=fake_fetcher,
    )

    assert 'src="https://static.example.com/a.png"' in rendered
    assert 'src="cid:img0@local.mailer"' in rendered  # images/b.png
    assert 'src="cid:img1@local.mailer"' in rendered  # VAR_EMBED
    assert 'src="https://cdn.example.com/pic.jpg?x=1&amp;y=2"' in rendered  # VAR_URL untouched
    assert "<p>A &amp; B</p>" in rendered
    assert fetched == [shared_url]
    assert len(assets) == 2


def test_preferences_persistence_and_load_last_excel(tmp_path: Path):
    prefs_file = tmp_path / "user_preferences.json"
    state_dir = tmp_path / ".postic_state"

    save_user_preferences(
        prefs_file,
        {
            "active_template_id": "custom-1",
            "viewport_mode": "mobile",
            "image_modes_by_template": {"default": {"PHOTO_A": "url"}},
        },
    )
    loaded = load_user_preferences(prefs_file)
    assert loaded["active_template_id"] == "custom-1"
    assert loaded["viewport_mode"] == "mobile"
    assert loaded["image_modes_by_template"] == {"default": {"PHOTO_A": "url"}}

    (tmp_path / "template.html").write_text(
        '<p>{{NAMA}}</p><img src="images/s.png"><img src="{{FOTO}}">',
        encoding="utf-8",
    )
    img_dir = tmp_path / "images"
    img_dir.mkdir()
    (img_dir / "s.png").write_bytes(b"\x89PNG\r\n\x1a\ns")

    env_file = tmp_path / ".env"
    env_file.write_text(
        "GMAIL_USER=test@gmail.com\n"
        "GMAIL_APP_PASSWORD=abcd efgh ijkl mnop\n"
        "EMAIL_SUBJECT=Hai {{NAMA}}\n"
        "SEND_DELAY_SECONDS=0\n",
        encoding="utf-8",
    )

    flask_app = create_app(
        base_dir=tmp_path,
        env_path=env_file,
        log_path=tmp_path / "send_log.csv",
        prefs_path=prefs_file,
        state_dir=state_dir,
        smtp_factory=lambda h, p, context=None: FakeSMTP(h, p, context=context),
        sleep_fn=lambda _: None,
        image_fetcher=lambda url: (b"\x89PNG\r\n\x1a\nr", "image", "png", "r.png"),
    )
    client = flask_app.test_client()

    # Before upload, load-last returns loaded=False cleanly
    assert client.post("/api/excel/load-last", json={}).get_json()["loaded"] is False

    # PUT/GET preferences
    put_res = client.put(
        "/api/preferences",
        json={
            "active_template_id": "default",
            "image_modes_by_template": {"default": {"FOTO": "url"}},
            "static_images_by_template": {
                "default": {
                    "images/s.png": {"mode": "url", "url": "https://cdn.example.com/s.png"}
                }
            },
        },
    )
    assert put_res.status_code == 200
    assert client.get("/api/preferences").get_json()["image_modes_by_template"] == {
        "default": {"FOTO": "url"}
    }

    # Upload Excel -> auto-saved as last_upload.xlsx and reloaded by /api/excel/load-last
    xlsx_path = tmp_path / "saved.xlsx"
    generate_excel_file(
        ["NAMA", "FOTO"],
        xlsx_path,
        sample_rows=[
            {"email": "a@example.com", "NAMA": "Dina", "FOTO": "https://cdn.example.com/f.png"}
        ],
    )
    up = client.post(
        "/api/excel/upload",
        data={
            "template_id": "default",
            "subject": "Hai {{NAMA}}",
            "file": (io.BytesIO(xlsx_path.read_bytes()), "saved.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert up.status_code == 200

    reloaded = client.post("/api/excel/load-last", json={"template_id": "default"}).get_json()
    assert reloaded["loaded"] is True
    assert reloaded["filename"] == "saved.xlsx"
    assert len(reloaded["rows"]) == 1

    # Preview respects static image Direct URL override
    prev = client.post(
        "/api/preview",
        json={
            "template_id": "default",
            "subject": "Hai {{NAMA}}",
            "values": {"NAMA": "Dina", "FOTO": "https://cdn.example.com/f.png"},
            "static_image_settings": {
                "images/s.png": {"mode": "url", "url": "https://cdn.example.com/s.png"}
            },
        },
    ).get_json()
    assert 'src="https://cdn.example.com/s.png"' in prev["rendered_html"]

    # Reject invalid image_modes or static_image_settings mode
    assert (
        client.post(
            "/api/send",
            json={
                "template_id": "default",
                "subject": "Hai {{NAMA}}",
                "image_modes": {"FOTO": "bogus"},
                "rows": [{"row_number": 2, "email": "a@example.com", "values": {}}],
            },
        ).status_code
        == 400
    )
    assert (
        client.post(
            "/api/send",
            json={
                "template_id": "default",
                "subject": "Hai {{NAMA}}",
                "static_image_settings": {"images/s.png": {"mode": "bogus", "url": ""}},
                "rows": [{"row_number": 2, "email": "a@example.com", "values": {}}],
            },
        ).status_code
        == 400
    )
