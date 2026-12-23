"""Local Flask Web UI server for Dynamic HTML Email Automation."""

from __future__ import annotations

import io
import threading
import uuid
from dataclasses import asdict
from pathlib import Path
from typing import Any

from flask import Flask, Response, jsonify, request, send_file, send_from_directory

from email_engine import (
    ExcelDataset,
    RecipientRow,
    VALID_IMAGE_MODES,
    VALID_STATIC_IMAGE_MODES,
    SMTPConfig,
    TemplateInfo,
    apply_static_images_for_web_preview,
    delete_template,
    extract_placeholders,
    generate_excel_bytes,
    get_template,
    list_templates,
    load_excel_data,
    load_smtp_config,
    load_user_preferences,
    read_send_log,
    render_template_string,
    rewrite_asset_paths_for_web,
    save_uploaded_template,
    save_user_preferences,
    send_emails_batch,
    validate_dataset,
)
from excel_generator import (
    CarouselSlide,
    InstagramScrapeError,
    analyze_and_match_slide,
    build_generated_excel_bytes,
    is_playwright_available,
    load_gemini_config,
    load_trusted_source_excel,
    parse_instagram_shortcode,
    run_generate_excel_pipeline,
)


def _serialize_template(info: TemplateInfo) -> dict[str, Any]:
    return {
        "id": info.id,
        "name": info.name,
        "is_default": info.is_default,
        "placeholders": info.placeholders,
        "image_placeholders": info.image_placeholders,
        "static_images": [asdict(s) for s in info.static_images],
    }


def _serialize_dataset_response(
    filename: str,
    dataset: ExcelDataset,
    template_html: str,
    subject_template: str,
) -> dict[str, Any]:
    report = validate_dataset(dataset, template_html, subject_template)
    rows_payload = []
    for row, rv in zip(dataset.rows, report.row_results):
        rows_payload.append(
            {
                "row_number": row.row_number,
                "email": row.email,
                "values": row.values,
                "raw_values": row.raw_values,
                "validation": {
                    "status": rv.status,
                    "empty_fields": rv.empty_fields,
                    "error": rv.error,
                },
            }
        )

    return {
        "filename": filename,
        "headers": dataset.headers,
        "placeholders": report.placeholders,
        "validation": {
            "has_email_column": report.has_email_column,
            "missing_columns": report.missing_columns,
            "extra_columns": report.extra_columns,
            "has_blocking_errors": report.has_blocking_errors,
            "ready_count": report.ready_count,
            "warning_count": report.warning_count,
            "invalid_count": report.invalid_count,
        },
        "rows": rows_payload,
    }


def create_app(
    base_dir: Path | None = None,
    env_path: Path | None = None,
    log_path: Path | None = None,
    smtp_factory: Any = None,
    sleep_fn: Any = None,
    image_fetcher: Any = None,
    prefs_path: Path | None = None,
    state_dir: Path | None = None,
    carousel_extractor: Any = None,
    gemini_caller: Any = None,
    slide_image_downloader: Any = None,
) -> Flask:
    """Create and configure the Flask application for local use."""
    root = (base_dir or Path(__file__).resolve().parent).resolve()
    web_dir = (Path(__file__).resolve().parent / "web").resolve()
    resolved_env = env_path if env_path is not None else (root / ".env")
    resolved_log = log_path if log_path is not None else (root / "send_log.csv")
    resolved_prefs = prefs_path if prefs_path is not None else (root / "user_preferences.json")
    resolved_state = state_dir if state_dir is not None else (root / ".postic_state")
    last_upload_path = resolved_state / "last_upload.xlsx"

    app = Flask(__name__, static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB for zipped email templates

    jobs: dict[str, dict[str, Any]] = {}
    jobs_lock = threading.Lock()
    gen_jobs: dict[str, dict[str, Any]] = {}
    gen_job_contexts: dict[str, dict[str, Any]] = {}
    gen_jobs_lock = threading.Lock()

    def _get_config() -> SMTPConfig:
        return load_smtp_config(resolved_env)

    @app.get("/")
    def index():
        return send_from_directory(web_dir, "index.html")

    @app.get("/generateExcel")
    def generate_excel_page():
        return send_from_directory(web_dir, "generate_excel.html")

    @app.get("/static/<path:filename>")
    def static_files(filename: str):
        return send_from_directory(web_dir, filename)

    @app.get("/assets/<template_id>/<path:asset_path>")
    def template_asset(template_id: str, asset_path: str):
        try:
            tpl = get_template(root, template_id)
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 404

        asset_root = tpl.asset_root.resolve()
        candidate = (asset_root / asset_path).resolve()
        try:
            candidate.relative_to(asset_root)
        except ValueError:
            return jsonify({"error": "Path aset tidak valid."}), 400

        if not candidate.is_file():
            return jsonify({"error": "Aset tidak ditemukan."}), 404
        return send_file(candidate)

    @app.get("/api/config")
    def api_config():
        cfg = _get_config()
        return jsonify(
            {
                "smtp_configured": cfg.is_configured,
                "gmail_user": cfg.gmail_user,
                "sender_name": cfg.sender_name,
                "email_subject": cfg.email_subject,
                "send_delay_seconds": cfg.send_delay_seconds,
                "asset_base_url": cfg.asset_base_url,
                "image_mode": cfg.image_mode,
                "has_default_excel": (root / "data.xlsx").is_file(),
            }
        )

    @app.get("/api/preferences")
    def api_get_preferences():
        return jsonify(load_user_preferences(resolved_prefs))

    @app.put("/api/preferences")
    def api_update_preferences():
        data = request.get_json(silent=True)
        if not isinstance(data, dict):
            return jsonify({"error": "Body JSON tidak valid."}), 400
        saved = save_user_preferences(resolved_prefs, data)
        return jsonify(saved)

    @app.get("/api/templates")
    def api_list_templates():
        templates = [_serialize_template(t) for t in list_templates(root)]
        return jsonify({"templates": templates})

    @app.post("/api/templates")
    def api_create_template():
        try:
            if request.is_json:
                data = request.get_json(silent=True) or {}
                name = str(data.get("name", ""))
                html_content = str(data.get("html", ""))
                info = save_uploaded_template(root, name=name, html_content=html_content)
            else:
                name = request.form.get("name", "")
                bundle = request.files.get("file")
                html_text = request.form.get("html", "")
                extra_files = request.files.getlist("images")

                extra_images: list[tuple[str, bytes]] = []
                for f in extra_files:
                    if f and f.filename:
                        extra_images.append((f.filename, f.read()))

                if bundle and bundle.filename:
                    lower_name = bundle.filename.lower()
                    if lower_name.endswith(".zip"):
                        info = save_uploaded_template(root, name=name, zip_bytes=bundle.read())
                    elif lower_name.endswith((".html", ".htm")):
                        decoded = bundle.read().decode("utf-8", errors="replace")
                        info = save_uploaded_template(
                            root,
                            name=name,
                            html_content=decoded,
                            extra_images=extra_images or None,
                        )
                    else:
                        return (
                            jsonify({"error": "Format file harus .html, .htm, atau .zip."}),
                            400,
                        )
                elif html_text.strip():
                    info = save_uploaded_template(
                        root,
                        name=name,
                        html_content=html_text,
                        extra_images=extra_images or None,
                    )
                else:
                    return (
                        jsonify({"error": "Upload file HTML/ZIP atau tempel kode HTML."}),
                        400,
                    )
        except ValueError as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:
            return jsonify({"error": f"Gagal menyimpan template: {exc}"}), 500

        return jsonify({"template": _serialize_template(info)}), 201

    @app.delete("/api/templates/<template_id>")
    def api_delete_template(template_id: str):
        try:
            delete_template(root, template_id)
        except ValueError as exc:
            return jsonify({"error": str(exc)}), 400
        except FileNotFoundError as exc:
            return jsonify({"error": str(exc)}), 404
        return jsonify({"deleted": template_id})

    @app.get("/api/templates/<template_id>/excel-template")
    def api_download_excel_template(template_id: str):
        try:
            tpl = get_template(root, template_id)
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 404

        subject = request.args.get("subject", _get_config().email_subject)
        html_text = tpl.path.read_text(encoding="utf-8")
        placeholders = extract_placeholders(html_text, subject)
        xlsx_bytes = generate_excel_bytes(placeholders)
        filename = f"template_{tpl.id}.xlsx"
        return Response(
            xlsx_bytes,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )

    @app.post("/api/excel/upload")
    def api_upload_excel():
        file = request.files.get("file")
        if not file or not file.filename:
            return jsonify({"error": "File Excel (.xlsx) wajib dipilih."}), 400
        if not file.filename.lower().endswith(".xlsx"):
            return jsonify({"error": "Format file harus .xlsx."}), 400

        template_id = request.form.get("template_id", "default")
        subject = request.form.get("subject", _get_config().email_subject)

        try:
            raw_bytes = file.read()
            tpl = get_template(root, template_id)
            template_html = tpl.path.read_text(encoding="utf-8")
            dataset = load_excel_data(io.BytesIO(raw_bytes))
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:
            return jsonify({"error": f"Gagal membaca file Excel: {exc}"}), 400

        try:
            resolved_state.mkdir(parents=True, exist_ok=True)
            last_upload_path.write_bytes(raw_bytes)
            save_user_preferences(
                resolved_prefs,
                {
                    "last_excel_filename": file.filename,
                    "last_excel_source": "upload",
                },
            )
        except OSError:
            pass

        return jsonify(
            _serialize_dataset_response(file.filename, dataset, template_html, subject)
        )

    @app.post("/api/excel/load-default")
    def api_load_default_excel():
        default_excel = root / "data.xlsx"
        if not default_excel.is_file():
            return jsonify({"error": "File data.xlsx belum ditemukan di folder proyek."}), 404

        data = request.get_json(silent=True) or {}
        template_id = str(data.get("template_id", "default"))
        subject = str(data.get("subject", _get_config().email_subject))

        try:
            tpl = get_template(root, template_id)
            template_html = tpl.path.read_text(encoding="utf-8")
            dataset = load_excel_data(default_excel)
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:
            return jsonify({"error": f"Gagal membaca data.xlsx: {exc}"}), 400

        try:
            save_user_preferences(
                resolved_prefs,
                {
                    "last_excel_filename": "data.xlsx",
                    "last_excel_source": "default",
                },
            )
        except OSError:
            pass

        return jsonify(
            _serialize_dataset_response("data.xlsx", dataset, template_html, subject)
        )

    @app.post("/api/excel/load-last")
    def api_load_last_excel():
        prefs = load_user_preferences(resolved_prefs)
        source = prefs.get("last_excel_source", "")
        saved_name = prefs.get("last_excel_filename", "")

        data = request.get_json(silent=True) or {}
        template_id = str(data.get("template_id", prefs.get("active_template_id", "default")))
        subject = str(data.get("subject", _get_config().email_subject))

        target_path: Path | None = None
        display_name = ""
        if source == "upload" and last_upload_path.is_file():
            target_path = last_upload_path
            display_name = saved_name or "last_upload.xlsx"
        elif source == "default" and (root / "data.xlsx").is_file():
            target_path = root / "data.xlsx"
            display_name = "data.xlsx"

        if target_path is None:
            return jsonify({"loaded": False})

        try:
            tpl = get_template(root, template_id)
            template_html = tpl.path.read_text(encoding="utf-8")
            dataset = load_excel_data(target_path)
        except Exception:
            return jsonify({"loaded": False})

        payload = _serialize_dataset_response(display_name, dataset, template_html, subject)
        payload["loaded"] = True
        return jsonify(payload)

    @app.post("/api/excel/revalidate")
    def api_revalidate_excel():
        data = request.get_json(silent=True) or {}
        template_id = str(data.get("template_id", "default"))
        subject = str(data.get("subject", ""))
        headers = [str(h) for h in data.get("headers", [])]
        raw_rows = data.get("rows", [])

        try:
            tpl = get_template(root, template_id)
            template_html = tpl.path.read_text(encoding="utf-8")
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 404

        header_map: dict[str, str] = {}
        for h in headers:
            upper = h.upper()
            if upper not in header_map:
                header_map[upper] = h

        rows: list[RecipientRow] = []
        for idx, item in enumerate(raw_rows, start=2):
            row_num = int(item.get("row_number", idx))
            raw_vals = {str(k): "" if v is None else str(v) for k, v in (item.get("raw_values") or {}).items()}
            upper_vals = {str(k).strip().upper(): "" if v is None else str(v) for k, v in (item.get("values") or raw_vals).items()}
            email = str(item.get("email", upper_vals.get("EMAIL", "")))
            rows.append(
                RecipientRow(
                    row_number=row_num,
                    email=email,
                    values=upper_vals,
                    raw_values=raw_vals,
                )
            )

        dataset = ExcelDataset(headers=headers, header_map=header_map, rows=rows)
        filename = str(data.get("filename", "data.xlsx"))
        return jsonify(
            _serialize_dataset_response(filename, dataset, template_html, subject)
        )

    @app.post("/api/preview")
    def api_preview():
        data = request.get_json(silent=True) or {}
        template_id = str(data.get("template_id", "default"))
        subject_tpl = str(data.get("subject", ""))
        values = data.get("values") or {}
        static_image_settings = data.get("static_image_settings")
        if not isinstance(static_image_settings, dict):
            static_image_settings = None

        try:
            tpl = get_template(root, template_id)
            template_html = tpl.path.read_text(encoding="utf-8")
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 404

        prepared_template = apply_static_images_for_web_preview(
            template_html,
            asset_root=tpl.asset_root,
            url_prefix=f"/assets/{tpl.id}",
            static_image_settings=static_image_settings,
        )
        rendered_html = render_template_string(prepared_template, values, escape_html=True)
        rendered_html = rewrite_asset_paths_for_web(
            rendered_html,
            asset_root=tpl.asset_root,
            url_prefix=f"/assets/{tpl.id}",
        )
        rendered_subject = (
            render_template_string(subject_tpl, values, escape_html=False)
            if subject_tpl
            else ""
        )
        return jsonify(
            {
                "rendered_subject": rendered_subject,
                "rendered_html": rendered_html,
            }
        )

    @app.post("/api/send")
    def api_send():
        data = request.get_json(silent=True) or {}
        template_id = str(data.get("template_id", "default"))
        subject_tpl = str(data.get("subject", "")).strip()
        raw_rows = data.get("rows") or []

        if not raw_rows:
            return jsonify({"error": "Pilih minimal satu penerima sebelum mengirim."}), 400

        cfg = _get_config()
        if not cfg.is_configured:
            return (
                jsonify(
                    {
                        "error": (
                            "Kredensial Gmail SMTP belum lengkap di file .env. "
                            "Isi GMAIL_USER dan GMAIL_APP_PASSWORD terlebih dahulu."
                        )
                    }
                ),
                400,
            )

        try:
            tpl = get_template(root, template_id)
            template_html = tpl.path.read_text(encoding="utf-8")
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 404

        if subject_tpl:
            cfg.email_subject = subject_tpl
        if "delay_seconds" in data and data["delay_seconds"] is not None:
            try:
                cfg.send_delay_seconds = max(0.0, float(data["delay_seconds"]))
            except (TypeError, ValueError):
                pass
        if "image_mode" in data and data["image_mode"] is not None:
            requested_mode = str(data["image_mode"]).strip().lower()
            if requested_mode not in VALID_IMAGE_MODES:
                return (
                    jsonify({"error": "Mode gambar tidak valid (pilih 'embed' atau 'url')."}),
                    400,
                )
            cfg.image_mode = requested_mode

        image_modes_payload: dict[str, str] | None = None
        if "image_modes" in data and data["image_modes"] is not None:
            if not isinstance(data["image_modes"], dict):
                return jsonify({"error": "Format image_modes tidak valid."}), 400
            image_modes_payload = {}
            for k, v in data["image_modes"].items():
                norm_k = str(k).strip().upper()
                norm_v = str(v).strip().lower()
                if norm_v not in VALID_IMAGE_MODES:
                    return (
                        jsonify({"error": f"Mode gambar tidak valid untuk '{norm_k}'."}),
                        400,
                    )
                image_modes_payload[norm_k] = norm_v

        static_settings_payload: dict[str, dict[str, Any]] | None = None
        if "static_image_settings" in data and data["static_image_settings"] is not None:
            if not isinstance(data["static_image_settings"], dict):
                return jsonify({"error": "Format static_image_settings tidak valid."}), 400
            static_settings_payload = {}
            for path_key, entry in data["static_image_settings"].items():
                if not isinstance(entry, dict):
                    continue
                s_mode = str(entry.get("mode", "local")).strip().lower()
                if s_mode not in VALID_STATIC_IMAGE_MODES:
                    return (
                        jsonify({"error": f"Mode gambar statis tidak valid untuk '{path_key}'."}),
                        400,
                    )
                static_settings_payload[str(path_key)] = {
                    "mode": s_mode,
                    "url": str(entry.get("url", "")).strip(),
                }

        rows: list[RecipientRow] = []
        for idx, item in enumerate(raw_rows, start=1):
            upper_vals = {
                str(k).strip().upper(): "" if v is None else str(v)
                for k, v in (item.get("values") or {}).items()
            }
            email = str(item.get("email", upper_vals.get("EMAIL", ""))).strip()
            row_num = int(item.get("row_number", idx))
            rows.append(RecipientRow(row_number=row_num, email=email, values=upper_vals))

        job_id = uuid.uuid4().hex[:12]
        with jobs_lock:
            jobs[job_id] = {
                "job_id": job_id,
                "status": "running",
                "total": len(rows),
                "completed": 0,
                "ok_count": 0,
                "failed_count": 0,
                "results": [],
                "error": "",
            }

        def _worker() -> None:
            def _on_progress(current: int, total: int, result) -> None:
                with jobs_lock:
                    job = jobs[job_id]
                    job["completed"] = current
                    if result.status == "OK":
                        job["ok_count"] += 1
                    else:
                        job["failed_count"] += 1
                    job["results"].append(asdict(result))

            try:
                kwargs: dict[str, Any] = {
                    "rows": rows,
                    "template_html": template_html,
                    "asset_root": tpl.asset_root,
                    "config": cfg,
                    "log_path": resolved_log,
                    "on_progress": _on_progress,
                }
                if smtp_factory is not None:
                    kwargs["smtp_factory"] = smtp_factory
                if sleep_fn is not None:
                    kwargs["sleep_fn"] = sleep_fn
                if image_fetcher is not None:
                    kwargs["image_fetcher"] = image_fetcher
                if image_modes_payload is not None:
                    kwargs["image_modes"] = image_modes_payload
                if static_settings_payload is not None:
                    kwargs["static_image_settings"] = static_settings_payload
                send_emails_batch(**kwargs)
                with jobs_lock:
                    jobs[job_id]["status"] = "done"
            except Exception as exc:
                with jobs_lock:
                    jobs[job_id]["status"] = "error"
                    jobs[job_id]["error"] = str(exc)

        thread = threading.Thread(target=_worker, daemon=True)
        thread.start()
        return jsonify({"job_id": job_id, "total": len(rows)}), 202

    @app.get("/api/send/<job_id>")
    def api_send_status(job_id: str):
        with jobs_lock:
            job = jobs.get(job_id)
            if job is None:
                return jsonify({"error": "Job tidak ditemukan."}), 404
            return jsonify(dict(job))

    @app.get("/api/logs")
    def api_logs():
        limit = request.args.get("limit", 200, type=int)
        return jsonify({"logs": read_send_log(resolved_log, limit=max(1, min(limit, 1000)))})

    # --- /generateExcel endpoints ---

    @app.get("/api/generate-excel/config")
    def api_gen_excel_config():
        gcfg = load_gemini_config(resolved_env)
        return jsonify(
            {
                "gemini_configured": gcfg.is_configured,
                "gemini_model": gcfg.model,
                "playwright_available": is_playwright_available(),
            }
        )

    @app.post("/api/generate-excel/start")
    def api_gen_excel_start():
        monthly_ig_url = request.form.get("monthly_ig_url", "").strip()
        if not monthly_ig_url:
            return jsonify({"error": "Monthly IG URL wajib diisi."}), 400
        try:
            parse_instagram_shortcode(monthly_ig_url)
        except ValueError as exc:
            return jsonify({"error": str(exc)}), 400

        gcfg = load_gemini_config(resolved_env)
        if not gcfg.is_configured:
            return (
                jsonify(
                    {
                        "error": (
                            "GEMINI_API_KEY belum diisi di file .env. "
                            "Tambahkan API key dari Google AI Studio terlebih dahulu."
                        )
                    }
                ),
                400,
            )

        trusted_file = request.files.get("trusted_excel")
        if not trusted_file or not trusted_file.filename:
            return jsonify({"error": "File Excel sumber terpercaya (.xlsx) wajib diunggah."}), 400
        if not trusted_file.filename.lower().endswith(".xlsx"):
            return jsonify({"error": "Format Excel sumber harus .xlsx."}), 400

        try:
            trusted_records = load_trusted_source_excel(io.BytesIO(trusted_file.read()))
        except ValueError as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:
            return jsonify({"error": f"Gagal membaca Excel sumber: {exc}"}), 400

        if not trusted_records:
            return jsonify({"error": "Tidak ada baris data yang valid di Excel sumber."}), 400

        raw_manual_urls = request.form.get("manual_slide_urls", "")
        manual_slide_urls = [line.strip() for line in raw_manual_urls.splitlines() if line.strip()] or None

        manual_files = request.files.getlist("manual_slide_images")
        manual_slide_images: list[tuple[str, bytes, str]] = []
        for mf in manual_files:
            if mf and mf.filename:
                manual_slide_images.append(
                    (mf.filename, mf.read(), mf.mimetype or "image/jpeg")
                )

        job_id = uuid.uuid4().hex[:12]
        with gen_jobs_lock:
            gen_jobs[job_id] = {
                "job_id": job_id,
                "status": "running",
                "completed_slides": 0,
                "total_slides": 0,
                "current_slide_url": "",
                "monthly_ig_url": monthly_ig_url,
                "monthly_photo_url": "",
                "slides": [],
                "rows": [],
                "summary": {"total": 0, "ok": 0, "warning": 0, "failed": 0, "slides_count": 0},
                "error": "",
                "diagnostics": [],
                "trusted_count": len(trusted_records),
            }
            gen_job_contexts[job_id] = {
                "trusted_records": trusted_records,
                "manual_slides_by_index": {
                    idx: (data, mime)
                    for idx, (_, data, mime) in enumerate(manual_slide_images, start=1)
                },
            }

        def _worker() -> None:
            def _on_progress(current: int, total: int, slide_url: str, slide_rows: list[dict[str, Any]]) -> None:
                with gen_jobs_lock:
                    job = gen_jobs[job_id]
                    job["completed_slides"] = current
                    job["total_slides"] = total
                    job["current_slide_url"] = slide_url
                    job["rows"].extend(slide_rows)
                    job["summary"]["total"] = len(job["rows"])
                    job["summary"]["ok"] = sum(1 for r in job["rows"] if r["status"] == "ok")
                    job["summary"]["warning"] = sum(1 for r in job["rows"] if r["status"] == "warning")
                    job["summary"]["failed"] = sum(1 for r in job["rows"] if r["status"] == "failed")

            try:
                result = run_generate_excel_pipeline(
                    monthly_ig_url=monthly_ig_url,
                    trusted_records=trusted_records,
                    gemini_config=gcfg,
                    manual_slide_urls=manual_slide_urls,
                    manual_slide_images=manual_slide_images or None,
                    on_progress=_on_progress,
                    carousel_extractor=carousel_extractor,
                    image_downloader=slide_image_downloader,
                    gemini_caller=gemini_caller,
                )
                with gen_jobs_lock:
                    job = gen_jobs[job_id]
                    job["status"] = "done"
                    job["monthly_ig_url"] = result["monthly_ig_url"]
                    job["monthly_photo_url"] = result["monthly_photo_url"]
                    job["slides"] = result["slides"]
                    job["rows"] = result["rows"]
                    job["summary"] = result["summary"]
            except Exception as exc:
                with gen_jobs_lock:
                    gen_jobs[job_id]["status"] = "error"
                    gen_jobs[job_id]["error"] = str(exc)
                    if isinstance(exc, InstagramScrapeError):
                        gen_jobs[job_id]["diagnostics"] = list(exc.diagnostics)

        threading.Thread(target=_worker, daemon=True).start()
        return jsonify({"job_id": job_id, "trusted_count": len(trusted_records)}), 202

    @app.get("/api/generate-excel/<job_id>")
    def api_gen_excel_status(job_id: str):
        with gen_jobs_lock:
            job = gen_jobs.get(job_id)
            if job is None:
                return jsonify({"error": "Job tidak ditemukan."}), 404
            return jsonify(
                {
                    **job,
                    "rows": list(job["rows"]),
                    "slides": list(job["slides"]),
                    "diagnostics": list(job["diagnostics"]),
                    "summary": dict(job["summary"]),
                }
            )

    @app.post("/api/generate-excel/retry-row")
    def api_gen_excel_retry_row():
        data = request.get_json(silent=True) or {}
        job_id = str(data.get("job_id", "") or "").strip()
        with gen_jobs_lock:
            ctx = gen_job_contexts.get(job_id)
        if ctx is None:
            return jsonify({"error": "Sesi generate tidak ditemukan. Jalankan Generate Excel ulang."}), 404

        gcfg = load_gemini_config(resolved_env)
        if not gcfg.is_configured:
            return jsonify({"error": "GEMINI_API_KEY belum diisi di file .env."}), 400

        raw_slide_idx = data.get("slide_index")
        try:
            slide_index = int(raw_slide_idx)
        except (TypeError, ValueError):
            slide_index = 0

        winner_ig_url = str(data.get("winner_ig_url", "") or "").strip()
        winner_photo_url = str(data.get("winner_photo_url", "") or "").strip()
        monthly_ig_url = str(data.get("monthly_ig_url", "") or "").strip()
        monthly_photo_url = str(data.get("monthly_photo_url", "") or "").strip()

        manual_entry = ctx["manual_slides_by_index"].get(slide_index)
        has_http_url = winner_photo_url.lower().startswith(("http://", "https://"))
        if not has_http_url and manual_entry is None:
            return jsonify({"error": "URL foto slide tidak tersedia untuk diulang."}), 400

        slide = CarouselSlide(
            index=slide_index,
            ig_url=winner_ig_url,
            photo_url=winner_photo_url,
            image_bytes=manual_entry[0] if manual_entry else None,
            mime_type=manual_entry[1] if manual_entry else "",
        )
        monthly_slide = CarouselSlide(
            index=1,
            ig_url=monthly_ig_url,
            photo_url=monthly_photo_url,
        )
        generated_rows = analyze_and_match_slide(
            slide,
            monthly_slide,
            ctx["trusted_records"],
            gcfg,
            image_downloader=slide_image_downloader,
            gemini_caller=gemini_caller,
        )
        rows_out = [r.to_dict() for r in generated_rows]
        if rows_out and all(r["status"] == "failed" for r in rows_out):
            agg_status = "failed"
        elif any(r["status"] in ("warning", "failed") for r in rows_out):
            agg_status = "warning"
        else:
            agg_status = "ok"

        return jsonify({"rows": rows_out, "status": agg_status})

    @app.post("/api/generate-excel/export")
    def api_gen_excel_export():
        data = request.get_json(silent=True) or {}
        rows = data.get("rows")
        if not isinstance(rows, list):
            return jsonify({"error": "Data baris tidak valid."}), 400
        xlsx_bytes = build_generated_excel_bytes(rows)
        return Response(
            xlsx_bytes,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": 'attachment; filename="generated_recipients.xlsx"'},
        )

    @app.post("/api/generate-excel/send-to-postic")
    def api_gen_excel_send_to_postic():
        data = request.get_json(silent=True) or {}
        rows = data.get("rows")
        if not isinstance(rows, list) or not rows:
            return jsonify({"error": "Tidak ada baris data untuk dikirim ke Postic."}), 400
        filename = str(data.get("filename") or "generated_recipients.xlsx").strip()
        if not filename.lower().endswith(".xlsx"):
            filename = f"{filename}.xlsx"
        xlsx_bytes = build_generated_excel_bytes(rows)
        resolved_state.mkdir(parents=True, exist_ok=True)
        last_upload_path.write_bytes(xlsx_bytes)
        save_user_preferences(
            resolved_prefs,
            {
                "last_excel_filename": filename,
                "last_excel_source": "upload",
            },
        )
        return jsonify({"ok": True, "filename": filename})

    return app


if __name__ == "__main__":
    create_app().run(host="127.0.0.1", port=5000, debug=False, threaded=True)
