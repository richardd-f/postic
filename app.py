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
    SMTPConfig,
    TemplateInfo,
    delete_template,
    extract_placeholders,
    generate_excel_bytes,
    get_template,
    list_templates,
    load_excel_data,
    load_smtp_config,
    read_send_log,
    render_template_string,
    rewrite_asset_paths_for_web,
    save_uploaded_template,
    send_emails_batch,
    validate_dataset,
)


def _serialize_template(info: TemplateInfo) -> dict[str, Any]:
    return {
        "id": info.id,
        "name": info.name,
        "is_default": info.is_default,
        "placeholders": info.placeholders,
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
) -> Flask:
    """Create and configure the Flask application for local use."""
    root = (base_dir or Path(__file__).resolve().parent).resolve()
    web_dir = (Path(__file__).resolve().parent / "web").resolve()
    resolved_env = env_path if env_path is not None else (root / ".env")
    resolved_log = log_path if log_path is not None else (root / "send_log.csv")

    app = Flask(__name__, static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB for zipped email templates

    jobs: dict[str, dict[str, Any]] = {}
    jobs_lock = threading.Lock()

    def _get_config() -> SMTPConfig:
        return load_smtp_config(resolved_env)

    @app.get("/")
    def index():
        return send_from_directory(web_dir, "index.html")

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
            tpl = get_template(root, template_id)
            template_html = tpl.path.read_text(encoding="utf-8")
            dataset = load_excel_data(io.BytesIO(file.read()))
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:
            return jsonify({"error": f"Gagal membaca file Excel: {exc}"}), 400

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

        return jsonify(
            _serialize_dataset_response("data.xlsx", dataset, template_html, subject)
        )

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

        try:
            tpl = get_template(root, template_id)
            template_html = tpl.path.read_text(encoding="utf-8")
        except (FileNotFoundError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 404

        rendered_html = render_template_string(template_html, values, escape_html=True)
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

    return app


if __name__ == "__main__":
    create_app().run(host="127.0.0.1", port=5000, debug=False, threaded=True)
