"""CLI entry point for Dynamic HTML Email Automation Sender (Excel to Gmail SMTP)."""

from __future__ import annotations

import argparse
import sys
import threading
import webbrowser
from pathlib import Path

from email_engine import (
    ValidationReport,
    extract_placeholders,
    generate_excel_file,
    load_excel_data,
    load_smtp_config,
    render_previews,
    send_emails_batch,
    validate_dataset,
)


def _print_validation_summary(report: ValidationReport) -> None:
    print("\n=== Pre-flight Check ===")
    print(
        f"Placeholder terdeteksi ({len(report.placeholders)}): "
        + (", ".join(report.placeholders) if report.placeholders else "(tidak ada)")
    )

    if not report.has_email_column:
        print("[ERROR] Kolom wajib 'email' tidak ditemukan di file Excel.")

    if report.missing_columns:
        print(
            "[ERROR] Kolom Excel belum tersedia untuk placeholder berikut: "
            + ", ".join(report.missing_columns)
        )

    if report.extra_columns:
        print(
            "[INFO] Kolom tambahan di Excel (tidak dipakai di template): "
            + ", ".join(report.extra_columns)
        )

    for row_val in report.row_results:
        if row_val.status == "invalid":
            print(f"[ERROR] Baris {row_val.row_number}: {row_val.error}")
        elif row_val.status == "warning":
            fields = ", ".join(row_val.empty_fields)
            print(
                f"[WARN] Baris {row_val.row_number} ({row_val.email}): "
                f"sel kosong pada kolom -> {fields}"
            )

    print(
        f"Ringkasan baris: {report.ready_count} siap, "
        f"{report.warning_count} peringatan, {report.invalid_count} invalid."
    )


def _cmd_init_excel(args: argparse.Namespace) -> int:
    template_path = Path(args.template)
    excel_path = Path(args.excel)
    env_path = Path(args.env_file)

    if not template_path.is_file():
        print(f"[ERROR] File template tidak ditemukan: {template_path}")
        return 1

    if excel_path.exists() and not args.force:
        print(
            f"[ERROR] File '{excel_path}' sudah ada. "
            "Gunakan flag --force jika ingin menimpa file yang sudah ada."
        )
        return 1

    config = load_smtp_config(env_path)
    template_html = template_path.read_text(encoding="utf-8")
    placeholders = extract_placeholders(template_html, config.email_subject)

    generate_excel_file(placeholders, excel_path)
    headers = ["email"] + [p for p in placeholders if p.upper() != "EMAIL"]
    print(f"[OK] Berhasil membuat '{excel_path}' dengan {len(headers)} kolom:")
    print("     " + ", ".join(headers))
    return 0


def _cmd_preview(args: argparse.Namespace) -> int:
    template_path = Path(args.template)
    excel_path = Path(args.excel)
    output_dir = Path(args.output_dir)
    env_path = Path(args.env_file)

    if not template_path.is_file():
        print(f"[ERROR] File template tidak ditemukan: {template_path}")
        return 1
    if not excel_path.is_file():
        print(
            f"[ERROR] File Excel tidak ditemukan: {excel_path}\n"
            "        Jalankan 'python main.py --init-excel' terlebih dahulu."
        )
        return 1

    config = load_smtp_config(env_path)
    template_html = template_path.read_text(encoding="utf-8")
    dataset = load_excel_data(excel_path)

    if not dataset.rows:
        print(f"[WARN] Tidak ada baris data di '{excel_path}'.")
        return 1

    report = validate_dataset(dataset, template_html, config.email_subject)
    _print_validation_summary(report)

    if report.has_blocking_errors:
        print("\n[ABORT] Perbaiki error kolom di atas sebelum menjalankan preview.")
        return 1

    generated = render_previews(
        dataset=dataset,
        template_html=template_html,
        asset_root=template_path.resolve().parent,
        output_dir=output_dir,
        subject_template=config.email_subject,
    )
    print(f"\n[OK] {len(generated)} file preview berhasil dibuat di '{output_dir}/':")
    for path in generated:
        print(f"     - {path}")
    return 0


def _cmd_send(args: argparse.Namespace) -> int:
    template_path = Path(args.template)
    excel_path = Path(args.excel)
    log_path = Path(args.log_file)
    env_path = Path(args.env_file)

    if not template_path.is_file():
        print(f"[ERROR] File template tidak ditemukan: {template_path}")
        return 1
    if not excel_path.is_file():
        print(f"[ERROR] File Excel tidak ditemukan: {excel_path}")
        return 1

    config = load_smtp_config(env_path)
    if not config.is_configured:
        print(
            f"[ERROR] Kredensial Gmail SMTP belum lengkap di '{env_path}'.\n"
            "        Salin .env.example menjadi .env lalu isi GMAIL_USER dan GMAIL_APP_PASSWORD."
        )
        return 1

    template_html = template_path.read_text(encoding="utf-8")
    dataset = load_excel_data(excel_path)
    if not dataset.rows:
        print(f"[WARN] Tidak ada baris data di '{excel_path}'.")
        return 1

    report = validate_dataset(dataset, template_html, config.email_subject)
    _print_validation_summary(report)

    if report.has_blocking_errors:
        print("\n[ABORT] Perbaiki error kolom di atas sebelum mengirim email.")
        return 1

    sendable_rows = [
        row
        for row, rv in zip(dataset.rows, report.row_results)
        if rv.status in {"ready", "warning"}
    ]
    if not sendable_rows:
        print("\n[ABORT] Tidak ada penerima dengan alamat email valid.")
        return 1

    if args.image_mode:
        config.image_mode = args.image_mode

    print("\n=== Ringkasan Pengiriman ===")
    print(f"Pengirim : {config.sender_name} <{config.gmail_user}>")
    print(f"Subject  : {config.email_subject or '(default)'}")
    print(f"Delay    : {config.send_delay_seconds} detik per email")
    if config.image_mode == "embed":
        image_desc = "Embed ke email (CID — gambar lokal & URL eksternal diunduh otomatis)"
    elif config.asset_base_url:
        image_desc = f"URL langsung (aset lokal via {config.asset_base_url})"
    else:
        image_desc = "URL langsung (aset lokal tetap di-embed via CID)"
    print(f"Gambar   : {image_desc}")
    print(f"Target   : {len(sendable_rows)} penerima")
    for idx, row in enumerate(sendable_rows, start=1):
        print(f"  {idx:02d}. {row.email}")

    if not args.yes:
        answer = input("\nLanjutkan pengiriman email? (ketik 'ya' untuk kirim): ").strip().lower()
        if answer not in {"ya", "y", "yes"}:
            print("[BATAL] Pengiriman dibatalkan.")
            return 0

    print("\n=== Memulai Pengiriman ===")

    def _on_progress(current: int, total: int, result) -> None:
        if result.status == "OK":
            print(f"[{current}/{total}] [OK] {result.email} | {result.subject}")
        else:
            print(f"[{current}/{total}] [FAILED] {result.email} | {result.error}")

    results = send_emails_batch(
        rows=sendable_rows,
        template_html=template_html,
        asset_root=template_path.resolve().parent,
        config=config,
        log_path=log_path,
        on_progress=_on_progress,
    )
    ok_count = sum(1 for r in results if r.status == "OK")
    fail_count = len(results) - ok_count
    print(
        f"\nSelesai: {ok_count} terkirim, {fail_count} gagal. "
        f"Log disimpan ke '{log_path}'."
    )
    return 0 if fail_count == 0 else 1


def _cmd_ui(args: argparse.Namespace) -> int:
    from app import create_app

    host = args.host
    port = args.port
    url = f"http://{host}:{port}"
    print(f"Membuka MailForge UI di {url} (tekan Ctrl+C untuk berhenti)")

    if not args.no_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()

    flask_app = create_app(base_dir=Path.cwd())
    flask_app.run(host=host, port=port, debug=False, threaded=True)
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="MailForge — Dynamic HTML Email Automation Sender (Excel ke Gmail SMTP)."
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument(
        "--init-excel",
        action="store_true",
        help="Scan template.html lalu buat file data.xlsx dengan kolom dinamis.",
    )
    mode.add_argument(
        "--preview",
        action="store_true",
        help="Render semua baris Excel ke folder output_preview/ tanpa mengirim email (default).",
    )
    mode.add_argument(
        "--send",
        action="store_true",
        help="Kirim email sungguhan melalui Gmail SMTP sesuai konfigurasi .env.",
    )
    mode.add_argument(
        "--ui",
        action="store_true",
        help="Jalankan antarmuka web lokal (drag-and-drop Excel, preview, manajemen template).",
    )

    parser.add_argument("--template", default="template.html", help="Path file template HTML.")
    parser.add_argument("--excel", default="data.xlsx", help="Path file Excel penerima (.xlsx).")
    parser.add_argument(
        "--output-dir", default="output_preview", help="Folder output hasil render preview."
    )
    parser.add_argument("--log-file", default="send_log.csv", help="File CSV log pengiriman.")
    parser.add_argument("--env-file", default=".env", help="Path file konfigurasi .env.")
    parser.add_argument(
        "--force", action="store_true", help="Izinkan --init-excel menimpa file Excel yang sudah ada."
    )
    parser.add_argument(
        "--yes", action="store_true", help="Lewati konfirmasi interaktif saat --send."
    )
    parser.add_argument(
        "--image-mode",
        choices=["embed", "url"],
        default=None,
        help="Mode gambar saat --send: 'embed' (default, CID) atau 'url' (URL eksternal langsung).",
    )
    parser.add_argument("--host", default="127.0.0.1", help="Host untuk --ui (default 127.0.0.1).")
    parser.add_argument("--port", type=int, default=5000, help="Port untuk --ui (default 5000).")
    parser.add_argument(
        "--no-browser", action="store_true", help="Jangan buka browser otomatis saat --ui."
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.init_excel:
        return _cmd_init_excel(args)
    if args.send:
        return _cmd_send(args)
    if args.ui:
        return _cmd_ui(args)
    return _cmd_preview(args)


if __name__ == "__main__":
    sys.exit(main())
