"""Core engine for dynamic HTML email templating, Excel parsing, validation, and SMTP delivery.

This module contains zero hardcoded business placeholder names. Every placeholder
matching ``{{VARIABLE_NAME}}`` is discovered dynamically from HTML templates and
subject lines at runtime.
"""

from __future__ import annotations

import csv
import html
import io
import json
import mimetypes
import os
import posixpath
import re
import shutil
import smtplib
import ssl
import time
import unicodedata
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from email.message import EmailMessage
from email.utils import formataddr
from pathlib import Path
from typing import Any, BinaryIO, Callable
from urllib.parse import quote, unquote, urlparse
from urllib.request import Request, urlopen

from dotenv import dotenv_values
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PLACEHOLDER_RE = re.compile(r"\{\{\s*([A-Za-z0-9_]+)\s*\}\}")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
LOCAL_SRC_RE = re.compile(
    r"""(\bsrc\s*=\s*)(["'])(?!https?://|cid:|data:|mailto:|#|//)([^"']+)(\2)""",
    re.IGNORECASE,
)
LOCAL_BG_URL_RE = re.compile(
    r"""(\burl\(\s*)(["']?)(?!https?://|cid:|data:|//)([^'")]+)(\2\s*\))""",
    re.IGNORECASE,
)
REMOTE_SRC_RE = re.compile(
    r"""(\bsrc\s*=\s*)(["'])(https?://[^"']+)(\2)""",
    re.IGNORECASE,
)
REMOTE_BG_URL_RE = re.compile(
    r"""(\burl\(\s*)(["']?)(https?://[^'")]+)(\2\s*\))""",
    re.IGNORECASE,
)
IMG_SRC_PLACEHOLDER_RE = re.compile(
    r"""\bsrc\s*=\s*(["'])[^"']*\{\{\s*([A-Za-z0-9_]+)\s*\}\}[^"']*\1""",
    re.IGNORECASE,
)
BG_URL_PLACEHOLDER_RE = re.compile(
    r"""\burl\(\s*["']?[^'")\s]*\{\{\s*([A-Za-z0-9_]+)\s*\}\}[^'")\s]*["']?\s*\)""",
    re.IGNORECASE,
)
NON_SLUG_RE = re.compile(r"[^a-z0-9]+")
TEMPLATE_ID_RE = re.compile(r"^[a-z0-9][a-z0-9_-]*$")

VALID_IMAGE_MODES = {"embed", "url"}
VALID_STATIC_IMAGE_MODES = {"local", "url"}
MAX_REMOTE_IMAGE_BYTES = 10 * 1024 * 1024

LOG_HEADERS = ["timestamp", "email", "subject", "status", "error"]


@dataclass
class InlineAsset:
    cid: str
    data: bytes
    maintype: str
    subtype: str
    filename: str


@dataclass
class SMTPConfig:
    gmail_user: str = ""
    gmail_app_password: str = ""
    sender_name: str = ""
    email_subject: str = ""
    send_delay_seconds: float = 2.5
    asset_base_url: str = ""
    image_mode: str = "embed"
    smtp_host: str = "smtp.gmail.com"
    smtp_port: int = 465

    @property
    def is_configured(self) -> bool:
        user = self.gmail_user.strip()
        pw = self.gmail_app_password.strip()
        return bool(user and pw and "your.email@" not in user and "xxxx" not in pw.lower())


@dataclass
class RecipientRow:
    row_number: int
    email: str
    values: dict[str, str] = field(default_factory=dict)
    raw_values: dict[str, str] = field(default_factory=dict)


@dataclass
class ExcelDataset:
    headers: list[str]
    header_map: dict[str, str]
    rows: list[RecipientRow]


@dataclass
class RowValidation:
    row_number: int
    email: str
    status: str  # "ready" | "warning" | "invalid"
    empty_fields: list[str] = field(default_factory=list)
    error: str | None = None


@dataclass
class ValidationReport:
    placeholders: list[str]
    has_email_column: bool
    missing_columns: list[str]
    extra_columns: list[str]
    row_results: list[RowValidation]
    has_blocking_errors: bool

    @property
    def ready_count(self) -> int:
        return sum(1 for r in self.row_results if r.status == "ready")

    @property
    def warning_count(self) -> int:
        return sum(1 for r in self.row_results if r.status == "warning")

    @property
    def invalid_count(self) -> int:
        return sum(1 for r in self.row_results if r.status == "invalid")


@dataclass
class SendResult:
    timestamp: str
    row_number: int
    email: str
    subject: str
    status: str  # "OK" | "FAILED"
    error: str = ""


@dataclass
class StaticImageInfo:
    path: str
    filename: str
    kind: str  # "img" | "background"
    default_url: str = ""


@dataclass
class TemplateInfo:
    id: str
    name: str
    path: Path
    asset_root: Path
    placeholders: list[str]
    is_default: bool = False
    image_placeholders: list[str] = field(default_factory=list)
    static_images: list[StaticImageInfo] = field(default_factory=list)


def load_smtp_config(env_path: Path | None = None) -> SMTPConfig:
    """Load SMTP and email settings from a .env file (without mutating os.environ)."""
    values: dict[str, str] = {}
    target = env_path if env_path is not None else Path(".env")
    if target.exists():
        raw = dotenv_values(target)
        for k, v in raw.items():
            if k and v is not None:
                values[k] = str(v).strip()

    def get(key: str, default: str = "") -> str:
        return values.get(key, os.environ.get(key, default)).strip()

    raw_delay = get("SEND_DELAY_SECONDS", "2.5")
    try:
        delay = max(0.0, float(raw_delay))
    except ValueError:
        delay = 2.5

    raw_port = get("SMTP_PORT", "465")
    try:
        port = int(raw_port)
    except ValueError:
        port = 465

    raw_image_mode = get("IMAGE_MODE", "embed").lower()
    image_mode = raw_image_mode if raw_image_mode in VALID_IMAGE_MODES else "embed"

    return SMTPConfig(
        gmail_user=get("GMAIL_USER"),
        gmail_app_password=get("GMAIL_APP_PASSWORD").replace(" ", ""),
        sender_name=get("SENDER_NAME"),
        email_subject=get("EMAIL_SUBJECT"),
        send_delay_seconds=delay,
        asset_base_url=get("ASSET_BASE_URL").rstrip("/"),
        image_mode=image_mode,
        smtp_host=get("SMTP_HOST", "smtp.gmail.com") or "smtp.gmail.com",
        smtp_port=port,
    )


def extract_placeholders(*texts: str) -> list[str]:
    """Extract unique ``{{VARIABLE}}`` placeholders in order of first appearance (UPPERCASE)."""
    seen: set[str] = set()
    ordered: list[str] = []
    for text in texts:
        if not text:
            continue
        for match in PLACEHOLDER_RE.finditer(text):
            name = match.group(1).upper()
            if name not in seen:
                seen.add(name)
                ordered.append(name)
    return ordered


def _format_cell_value(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value)
    if isinstance(value, datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M:%S")
    return str(value).strip()


def build_excel_workbook(
    placeholders: list[str],
    sample_rows: list[dict[str, str]] | None = None,
) -> Workbook:
    """Create a formatted Excel workbook with ``email`` followed by dynamic placeholders."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Recipients"

    headers = ["email"]
    seen = {"EMAIL"}
    for ph in placeholders:
        norm = ph.strip().upper()
        if norm and norm not in seen:
            seen.add(norm)
            headers.append(norm)

    header_fill = PatternFill(start_color="EEF2F7", end_color="EEF2F7", fill_type="solid")
    header_font = Font(bold=True, color="1E293B")
    header_alignment = Alignment(vertical="center")

    ws.append(headers)
    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment

    if sample_rows:
        for row_dict in sample_rows:
            upper_map = {str(k).strip().upper(): v for k, v in row_dict.items()}
            ws.append([upper_map.get(h.upper(), "") for h in headers])

    ws.freeze_panes = "A2"

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(header)
        for row_idx in range(2, ws.max_row + 1):
            val = _format_cell_value(ws.cell(row=row_idx, column=col_idx).value)
            if len(val) > max_len:
                max_len = len(val)
        width = min(max(max_len + 4, 16), 48)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    return wb


def generate_excel_file(
    placeholders: list[str],
    output_path: Path,
    sample_rows: list[dict[str, str]] | None = None,
) -> Path:
    """Write a generated Excel template file to disk."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = build_excel_workbook(placeholders, sample_rows=sample_rows)
    wb.save(output_path)
    return output_path


def generate_excel_bytes(placeholders: list[str]) -> bytes:
    """Return a generated Excel template workbook as raw bytes."""
    buf = io.BytesIO()
    wb = build_excel_workbook(placeholders)
    wb.save(buf)
    return buf.getvalue()


def load_excel_data(source: Path | BinaryIO) -> ExcelDataset:
    """Read the active sheet of an ``.xlsx`` file into an ``ExcelDataset``."""
    wb = load_workbook(source, data_only=True, read_only=True)
    try:
        ws = wb.active
        row_iter = ws.iter_rows(values_only=True)
        try:
            raw_headers = next(row_iter)
        except StopIteration:
            return ExcelDataset(headers=[], header_map={}, rows=[])

        headers: list[str] = []
        header_map: dict[str, str] = {}
        active_indices: list[tuple[int, str]] = []

        for idx, cell_val in enumerate(raw_headers):
            header = _format_cell_value(cell_val)
            if not header:
                continue
            headers.append(header)
            upper = header.upper()
            if upper not in header_map:
                header_map[upper] = header
            active_indices.append((idx, header))

        rows: list[RecipientRow] = []
        for excel_row_num, row_tuple in enumerate(row_iter, start=2):
            raw_values: dict[str, str] = {}
            upper_values: dict[str, str] = {}
            has_any_content = False

            for idx, header in active_indices:
                cell_val = row_tuple[idx] if idx < len(row_tuple) else None
                formatted = _format_cell_value(cell_val)
                if formatted:
                    has_any_content = True
                raw_values[header] = formatted
                upper_key = header.upper()
                if upper_key not in upper_values:
                    upper_values[upper_key] = formatted

            if not has_any_content:
                continue

            email_val = upper_values.get("EMAIL", "")
            rows.append(
                RecipientRow(
                    row_number=excel_row_num,
                    email=email_val,
                    values=upper_values,
                    raw_values=raw_values,
                )
            )

        return ExcelDataset(headers=headers, header_map=header_map, rows=rows)
    finally:
        wb.close()


def validate_dataset(
    dataset: ExcelDataset,
    template_html: str,
    subject_template: str = "",
) -> ValidationReport:
    """Validate Excel columns and row data against placeholders found in HTML and subject."""
    placeholders = extract_placeholders(template_html, subject_template)
    header_keys = set(dataset.header_map.keys())
    has_email_column = "EMAIL" in header_keys

    missing_columns = [ph for ph in placeholders if ph not in header_keys]
    used_keys = set(placeholders) | {"EMAIL"}
    extra_columns = [h for h in dataset.headers if h.upper() not in used_keys]

    row_results: list[RowValidation] = []
    for row in dataset.rows:
        email = row.email.strip()
        empty_fields: list[str] = []
        for ph in placeholders:
            if ph in header_keys and not row.values.get(ph, "").strip():
                empty_fields.append(ph)

        if not has_email_column:
            row_results.append(
                RowValidation(
                    row_number=row.row_number,
                    email="",
                    status="invalid",
                    empty_fields=empty_fields,
                    error="Kolom 'email' tidak ditemukan di file Excel.",
                )
            )
        elif not email:
            row_results.append(
                RowValidation(
                    row_number=row.row_number,
                    email="",
                    status="invalid",
                    empty_fields=empty_fields,
                    error="Alamat email kosong.",
                )
            )
        elif not EMAIL_RE.match(email):
            row_results.append(
                RowValidation(
                    row_number=row.row_number,
                    email=email,
                    status="invalid",
                    empty_fields=empty_fields,
                    error=f"Format email tidak valid: '{email}'.",
                )
            )
        elif empty_fields:
            row_results.append(
                RowValidation(
                    row_number=row.row_number,
                    email=email,
                    status="warning",
                    empty_fields=empty_fields,
                    error=None,
                )
            )
        else:
            row_results.append(
                RowValidation(
                    row_number=row.row_number,
                    email=email,
                    status="ready",
                    empty_fields=[],
                    error=None,
                )
            )

    has_blocking_errors = (not has_email_column) or bool(missing_columns)
    return ValidationReport(
        placeholders=placeholders,
        has_email_column=has_email_column,
        missing_columns=missing_columns,
        extra_columns=extra_columns,
        row_results=row_results,
        has_blocking_errors=has_blocking_errors,
    )


def render_template_string(
    template_str: str,
    values: dict[str, str],
    *,
    escape_html: bool = False,
) -> str:
    """Replace all ``{{PLACEHOLDER}}`` tokens using case-insensitive lookup."""
    upper_values = {str(k).strip().upper(): "" if v is None else str(v) for k, v in values.items()}

    def _replace(match: re.Match[str]) -> str:
        key = match.group(1).upper()
        if key not in upper_values:
            return match.group(0)
        val = upper_values[key]
        return html.escape(val, quote=True) if escape_html else val

    return PLACEHOLDER_RE.sub(_replace, template_str)


def _resolve_local_asset(raw_path: str, asset_root: Path) -> tuple[Path, str] | None:
    """Resolve a local relative asset path strictly inside ``asset_root``."""
    cleaned = unquote(raw_path.strip())
    if not cleaned:
        return None
    # Strip query string or fragment if any
    cleaned = cleaned.split("?", 1)[0].split("#", 1)[0]
    if not cleaned or cleaned.startswith("/") or cleaned.startswith("\\"):
        return None

    # Reject Windows drive letters or scheme-like paths
    if re.match(r"^[A-Za-z]:", cleaned):
        return None

    root_resolved = asset_root.resolve()
    candidate = (root_resolved / cleaned).resolve()
    try:
        rel = candidate.relative_to(root_resolved)
    except ValueError:
        return None

    if not candidate.is_file():
        return None

    return candidate, rel.as_posix()


def rewrite_asset_paths_for_preview(
    html_content: str,
    asset_root: Path,
    preview_dir: Path,
) -> str:
    """Rewrite local asset paths so previews rendered inside ``preview_dir`` display images."""
    preview_resolved = preview_dir.resolve()

    def _to_rel(raw_path: str) -> str | None:
        resolved = _resolve_local_asset(raw_path, asset_root)
        if resolved is None:
            return None
        file_path, _ = resolved
        rel_path = os.path.relpath(file_path, preview_resolved)
        return rel_path.replace("\\", "/")

    def _replace_src(match: re.Match[str]) -> str:
        new_path = _to_rel(match.group(3))
        if new_path is None:
            return match.group(0)
        return f"{match.group(1)}{match.group(2)}{new_path}{match.group(4)}"

    def _replace_url(match: re.Match[str]) -> str:
        new_path = _to_rel(match.group(3))
        if new_path is None:
            return match.group(0)
        return f"{match.group(1)}{match.group(2)}{new_path}{match.group(4)}"

    updated = LOCAL_SRC_RE.sub(_replace_src, html_content)
    updated = LOCAL_BG_URL_RE.sub(_replace_url, updated)
    return updated


def rewrite_asset_paths_for_web(
    html_content: str,
    asset_root: Path,
    url_prefix: str,
) -> str:
    """Rewrite local asset paths to a web route prefix like ``/assets/default``."""
    prefix = url_prefix.rstrip("/")

    def _to_web(raw_path: str) -> str | None:
        resolved = _resolve_local_asset(raw_path, asset_root)
        if resolved is None:
            return None
        _, rel_posix = resolved
        encoded = "/".join(quote(part) for part in rel_posix.split("/"))
        return f"{prefix}/{encoded}"

    def _replace_src(match: re.Match[str]) -> str:
        new_url = _to_web(match.group(3))
        if new_url is None:
            return match.group(0)
        return f"{match.group(1)}{match.group(2)}{new_url}{match.group(4)}"

    def _replace_url(match: re.Match[str]) -> str:
        new_url = _to_web(match.group(3))
        if new_url is None:
            return match.group(0)
        return f"{match.group(1)}{match.group(2)}{new_url}{match.group(4)}"

    updated = LOCAL_SRC_RE.sub(_replace_src, html_content)
    updated = LOCAL_BG_URL_RE.sub(_replace_url, updated)
    return updated


def fetch_remote_image(
    url: str,
    timeout: float = 15.0,
    max_bytes: int = MAX_REMOTE_IMAGE_BYTES,
) -> tuple[bytes, str, str, str]:
    """Download a remote image URL and validate that it is an ``image/*`` payload."""
    req = Request(url, headers={"User-Agent": "Postic/1.0"})
    with urlopen(req, timeout=timeout) as resp:
        data = resp.read(max_bytes + 1)
        if len(data) > max_bytes:
            limit_mb = max_bytes // (1024 * 1024)
            raise ValueError(f"Ukuran gambar melebihi batas {limit_mb} MB: {url}")

        raw_ct = resp.headers.get("Content-Type", "")
        content_type = raw_ct.split(";", 1)[0].strip().lower()

    url_path = unquote(urlparse(url).path)
    guessed_name = Path(url_path).name

    if not content_type or content_type == "application/octet-stream":
        guessed_type, _ = mimetypes.guess_type(guessed_name)
        if guessed_type:
            content_type = guessed_type.lower()

    if not content_type.startswith("image/") or "/" not in content_type:
        raise ValueError(
            f"URL bukan file gambar (Content-Type: {content_type or 'tidak diketahui'}): {url}"
        )

    maintype, subtype = content_type.split("/", 1)
    if subtype == "jpg":
        subtype = "jpeg"
    filename = guessed_name if (guessed_name and "." in guessed_name) else f"image.{subtype}"
    return data, maintype, subtype, filename


def prepare_html_and_inline_assets(
    html_content: str,
    asset_root: Path,
    asset_base_url: str = "",
    image_mode: str = "embed",
    remote_cache: dict[str, tuple[bytes, str, str, str]] | None = None,
    image_fetcher: Callable[[str], tuple[bytes, str, str, str]] | None = None,
) -> tuple[str, list[InlineAsset]]:
    """Prepare HTML for SMTP delivery according to ``image_mode`` (``embed`` or ``url``)."""
    mode = (image_mode or "embed").strip().lower()
    if mode not in VALID_IMAGE_MODES:
        raise ValueError(f"Mode gambar tidak valid: '{image_mode}' (pilih 'embed' atau 'url').")

    base_url = asset_base_url.strip().rstrip("/")
    updated = html_content
    inline_assets: list[InlineAsset] = []

    # 1. Handle local relative asset paths
    if mode == "url" and base_url:
        updated = rewrite_asset_paths_for_web(updated, asset_root, base_url)
    else:
        path_to_cid: dict[Path, str] = {}

        def _to_local_cid(raw_path: str) -> str | None:
            resolved = _resolve_local_asset(raw_path, asset_root)
            if resolved is None:
                return None
            file_path, _ = resolved
            if file_path not in path_to_cid:
                cid = f"img{len(inline_assets)}@local.mailer"
                mime_type, _ = mimetypes.guess_type(file_path.name)
                if mime_type and "/" in mime_type:
                    maintype, subtype = mime_type.split("/", 1)
                else:
                    maintype, subtype = "application", "octet-stream"
                path_to_cid[file_path] = cid
                inline_assets.append(
                    InlineAsset(
                        cid=cid,
                        data=file_path.read_bytes(),
                        maintype=maintype,
                        subtype=subtype,
                        filename=file_path.name,
                    )
                )
            return f"cid:{path_to_cid[file_path]}"

        def _replace_local_src(match: re.Match[str]) -> str:
            cid_url = _to_local_cid(match.group(3))
            if cid_url is None:
                return match.group(0)
            return f"{match.group(1)}{match.group(2)}{cid_url}{match.group(4)}"

        def _replace_local_url(match: re.Match[str]) -> str:
            cid_url = _to_local_cid(match.group(3))
            if cid_url is None:
                return match.group(0)
            return f"{match.group(1)}{match.group(2)}{cid_url}{match.group(4)}"

        updated = LOCAL_SRC_RE.sub(_replace_local_src, updated)
        updated = LOCAL_BG_URL_RE.sub(_replace_local_url, updated)

    # 2. Handle remote http/https image URLs when mode is 'embed'
    if mode == "embed":
        fetcher = image_fetcher or fetch_remote_image
        cache = remote_cache if remote_cache is not None else {}
        url_to_cid: dict[str, str] = {}

        def _to_remote_cid(raw_url: str) -> str:
            clean_url = html.unescape(raw_url.strip())
            if clean_url not in url_to_cid:
                if clean_url in cache:
                    data, maintype, subtype, filename = cache[clean_url]
                else:
                    try:
                        data, maintype, subtype, filename = fetcher(clean_url)
                    except Exception as exc:
                        raise ValueError(f"Gagal mengunduh gambar '{clean_url}': {exc}") from exc
                    cache[clean_url] = (data, maintype, subtype, filename)
                cid = f"img{len(inline_assets)}@local.mailer"
                url_to_cid[clean_url] = cid
                inline_assets.append(
                    InlineAsset(
                        cid=cid,
                        data=data,
                        maintype=maintype,
                        subtype=subtype,
                        filename=filename,
                    )
                )
            return f"cid:{url_to_cid[clean_url]}"

        def _replace_remote_src(match: re.Match[str]) -> str:
            cid_url = _to_remote_cid(match.group(3))
            return f"{match.group(1)}{match.group(2)}{cid_url}{match.group(4)}"

        def _replace_remote_url(match: re.Match[str]) -> str:
            cid_url = _to_remote_cid(match.group(3))
            return f"{match.group(1)}{match.group(2)}{cid_url}{match.group(4)}"

        updated = REMOTE_SRC_RE.sub(_replace_remote_src, updated)
        updated = REMOTE_BG_URL_RE.sub(_replace_remote_url, updated)

    return updated, inline_assets


def extract_image_placeholders(template_html: str) -> list[str]:
    """Extract unique ``{{VAR}}`` placeholders used inside ``src`` or CSS ``url(...)``."""
    if not template_html:
        return []
    hits: list[tuple[int, str]] = []
    for match in IMG_SRC_PLACEHOLDER_RE.finditer(template_html):
        hits.append((match.start(), match.group(2).upper()))
    for match in BG_URL_PLACEHOLDER_RE.finditer(template_html):
        hits.append((match.start(), match.group(1).upper()))
    hits.sort(key=lambda item: item[0])

    seen: set[str] = set()
    ordered: list[str] = []
    for _, name in hits:
        if name not in seen:
            seen.add(name)
            ordered.append(name)
    return ordered


def load_template_asset_defaults(asset_root: Path) -> dict[str, str]:
    """Load optional default URLs for static images from ``template_assets.json``."""
    meta_path = asset_root / "template_assets.json"
    if not meta_path.is_file():
        return {}
    try:
        raw = json.loads(meta_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    if not isinstance(raw, dict):
        return {}
    result: dict[str, str] = {}
    for k, v in raw.items():
        if isinstance(k, str) and isinstance(v, str) and k.strip() and v.strip():
            norm_key = k.strip().replace("\\", "/")
            result[norm_key] = v.strip()
    return result


def extract_static_images(template_html: str, asset_root: Path) -> list[StaticImageInfo]:
    """Extract unique non-variable local ``src`` and CSS ``url(...)`` image references."""
    if not template_html:
        return []
    defaults = load_template_asset_defaults(asset_root)
    hits: list[tuple[int, str, str]] = []
    for match in LOCAL_SRC_RE.finditer(template_html):
        raw = match.group(3).strip()
        if "{{" in raw or "}}" in raw:
            continue
        hits.append((match.start(), raw, "img"))
    for match in LOCAL_BG_URL_RE.finditer(template_html):
        raw = match.group(3).strip()
        if "{{" in raw or "}}" in raw:
            continue
        hits.append((match.start(), raw, "background"))
    hits.sort(key=lambda item: item[0])

    seen: set[str] = set()
    items: list[StaticImageInfo] = []
    for _, raw, kind in hits:
        norm = raw.replace("\\", "/")
        if norm in seen:
            continue
        seen.add(norm)
        resolved = _resolve_local_asset(raw, asset_root)
        if resolved is None:
            continue
        _, rel_posix = resolved
        default_url = defaults.get(norm) or defaults.get(rel_posix) or ""
        items.append(
            StaticImageInfo(
                path=rel_posix,
                filename=Path(rel_posix).name,
                kind=kind,
                default_url=default_url,
            )
        )
    return items


def _lookup_static_setting(
    raw_path: str,
    rel_posix: str,
    static_cfg: dict[str, dict[str, Any]],
    default_urls: dict[str, str],
) -> tuple[str, str]:
    norm = raw_path.strip().replace("\\", "/")
    entry = static_cfg.get(rel_posix) or static_cfg.get(norm) or {}
    if not isinstance(entry, dict):
        entry = {}
    mode = str(entry.get("mode", "local")).strip().lower()
    if mode not in VALID_STATIC_IMAGE_MODES:
        raise ValueError(f"Mode gambar statis tidak valid untuk '{rel_posix}': '{mode}'.")
    saved_url = str(entry.get("url", "")).strip()
    default_url = default_urls.get(rel_posix) or default_urls.get(norm) or ""
    effective_url = saved_url if saved_url else default_url
    return mode, effective_url


def apply_static_images_for_web_preview(
    template_html: str,
    asset_root: Path,
    url_prefix: str,
    static_image_settings: dict[str, dict[str, Any]] | None = None,
) -> str:
    """Rewrite static images in template HTML for Web UI preview (respecting Direct URL overrides)."""
    prefix = url_prefix.rstrip("/")
    static_cfg = static_image_settings or {}
    default_urls = load_template_asset_defaults(asset_root)

    def _to_preview_url(raw_path: str) -> str | None:
        if "{{" in raw_path or "}}" in raw_path:
            return None
        resolved = _resolve_local_asset(raw_path, asset_root)
        if resolved is None:
            return None
        _, rel_posix = resolved
        mode, effective_url = _lookup_static_setting(raw_path, rel_posix, static_cfg, default_urls)
        if mode == "url" and effective_url.startswith(("http://", "https://")):
            return html.escape(effective_url, quote=True)
        encoded = "/".join(quote(part) for part in rel_posix.split("/"))
        return f"{prefix}/{encoded}"

    def _replace_src(match: re.Match[str]) -> str:
        new_url = _to_preview_url(match.group(3))
        if new_url is None:
            return match.group(0)
        return f"{match.group(1)}{match.group(2)}{new_url}{match.group(4)}"

    def _replace_url(match: re.Match[str]) -> str:
        new_url = _to_preview_url(match.group(3))
        if new_url is None:
            return match.group(0)
        return f"{match.group(1)}{match.group(2)}{new_url}{match.group(4)}"

    updated = LOCAL_SRC_RE.sub(_replace_src, template_html)
    updated = LOCAL_BG_URL_RE.sub(_replace_url, updated)
    return updated


def prepare_email_html_and_assets(
    template_html: str,
    values: dict[str, str],
    asset_root: Path,
    *,
    asset_base_url: str = "",
    default_image_mode: str = "embed",
    image_modes: dict[str, str] | None = None,
    static_image_settings: dict[str, dict[str, Any]] | None = None,
    remote_cache: dict[str, tuple[bytes, str, str, str]] | None = None,
    image_fetcher: Callable[[str], tuple[bytes, str, str, str]] | None = None,
) -> tuple[str, list[InlineAsset]]:
    """Render HTML with independent per-variable and per-static-image delivery modes."""
    fallback_mode = (default_image_mode or "embed").strip().lower()
    if fallback_mode not in VALID_IMAGE_MODES:
        raise ValueError(f"Mode gambar tidak valid: '{default_image_mode}' (pilih 'embed' atau 'url').")

    var_modes: dict[str, str] = {}
    for k, v in (image_modes or {}).items():
        norm_k = str(k).strip().upper()
        norm_v = str(v).strip().lower()
        if norm_v not in VALID_IMAGE_MODES:
            raise ValueError(f"Mode gambar tidak valid untuk '{norm_k}': '{v}'.")
        var_modes[norm_k] = norm_v

    base_url = asset_base_url.strip().rstrip("/")
    static_cfg = static_image_settings or {}
    default_urls = load_template_asset_defaults(asset_root)
    image_vars = set(extract_image_placeholders(template_html))

    inline_assets: list[InlineAsset] = []
    local_path_to_cid: dict[Path, str] = {}
    remote_url_to_cid: dict[str, str] = {}
    cache = remote_cache if remote_cache is not None else {}
    fetcher = image_fetcher or fetch_remote_image

    def _embed_local_file(file_path: Path) -> str:
        if file_path not in local_path_to_cid:
            cid = f"img{len(inline_assets)}@local.mailer"
            mime_type, _ = mimetypes.guess_type(file_path.name)
            if mime_type and "/" in mime_type:
                maintype, subtype = mime_type.split("/", 1)
            else:
                maintype, subtype = "application", "octet-stream"
            local_path_to_cid[file_path] = cid
            inline_assets.append(
                InlineAsset(
                    cid=cid,
                    data=file_path.read_bytes(),
                    maintype=maintype,
                    subtype=subtype,
                    filename=file_path.name,
                )
            )
        return f"cid:{local_path_to_cid[file_path]}"

    def _embed_remote_url(raw_url: str) -> str:
        clean_url = html.unescape(raw_url.strip())
        if clean_url not in remote_url_to_cid:
            if clean_url in cache:
                data, maintype, subtype, filename = cache[clean_url]
            else:
                try:
                    data, maintype, subtype, filename = fetcher(clean_url)
                except Exception as exc:
                    raise ValueError(f"Gagal mengunduh gambar '{clean_url}': {exc}") from exc
                cache[clean_url] = (data, maintype, subtype, filename)
            cid = f"img{len(inline_assets)}@local.mailer"
            remote_url_to_cid[clean_url] = cid
            inline_assets.append(
                InlineAsset(
                    cid=cid,
                    data=data,
                    maintype=maintype,
                    subtype=subtype,
                    filename=filename,
                )
            )
        return f"cid:{remote_url_to_cid[clean_url]}"

    # Phase 1: Resolve static images in template_html before substituting placeholders
    def _resolve_static(raw_path: str) -> str | None:
        if "{{" in raw_path or "}}" in raw_path:
            return None
        resolved = _resolve_local_asset(raw_path, asset_root)
        if resolved is None:
            return None
        file_path, rel_posix = resolved
        s_mode, s_url = _lookup_static_setting(raw_path, rel_posix, static_cfg, default_urls)
        if s_mode == "url" and s_url.startswith(("http://", "https://")):
            return html.escape(s_url, quote=True)
        if s_mode == "url" and base_url:
            encoded = "/".join(quote(part) for part in rel_posix.split("/"))
            return f"{base_url}/{encoded}"
        return _embed_local_file(file_path)

    def _replace_static_src(match: re.Match[str]) -> str:
        replacement = _resolve_static(match.group(3))
        if replacement is None:
            return match.group(0)
        return f"{match.group(1)}{match.group(2)}{replacement}{match.group(4)}"

    def _replace_static_url(match: re.Match[str]) -> str:
        replacement = _resolve_static(match.group(3))
        if replacement is None:
            return match.group(0)
        return f"{match.group(1)}{match.group(2)}{replacement}{match.group(4)}"

    updated = LOCAL_SRC_RE.sub(_replace_static_src, template_html)
    updated = LOCAL_BG_URL_RE.sub(_replace_static_url, updated)

    # Phase 2: Substitute placeholders with per-variable image delivery mode
    upper_values = {str(k).strip().upper(): "" if v is None else str(v) for k, v in values.items()}

    def _replace_placeholder(match: re.Match[str]) -> str:
        key = match.group(1).upper()
        if key not in upper_values:
            return match.group(0)
        val = upper_values[key]
        if key not in image_vars or not val.strip():
            return html.escape(val, quote=True)

        stripped = val.strip()
        v_mode = var_modes.get(key, fallback_mode)
        is_remote = stripped.lower().startswith(("http://", "https://"))

        if v_mode == "embed":
            if is_remote:
                return _embed_remote_url(stripped)
            resolved = _resolve_local_asset(stripped, asset_root)
            if resolved is not None:
                return _embed_local_file(resolved[0])
            return html.escape(val, quote=True)

        # v_mode == "url"
        if is_remote:
            return html.escape(stripped, quote=True)
        resolved = _resolve_local_asset(stripped, asset_root)
        if resolved is not None:
            file_path, rel_posix = resolved
            if base_url:
                encoded = "/".join(quote(part) for part in rel_posix.split("/"))
                return f"{base_url}/{encoded}"
            return _embed_local_file(file_path)
        return html.escape(val, quote=True)

    updated = PLACEHOLDER_RE.sub(_replace_placeholder, updated)
    return updated, inline_assets


def _slugify(text: str, max_len: int = 40) -> str:
    normalized = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    slug = NON_SLUG_RE.sub("_", normalized.lower()).strip("_")
    if len(slug) > max_len:
        slug = slug[:max_len].strip("_")
    return slug or "recipient"


def make_preview_filename(index: int, total: int, row: RecipientRow) -> str:
    """Build a deterministic preview filename like ``01_stefanie_aurelia.html`` without hardcoding fields."""
    width = max(2, len(str(total)))
    label = ""

    # Prefer columns indicating a person name, excluding parent/guardian labels if more specific exists
    name_candidates = [k for k in row.values.keys() if ("NAME" in k or "NAMA" in k)]
    preferred = [k for k in name_candidates if "PARENT" not in k and "ORANGTUA" not in k and "ORANG_TUA" not in k]
    for key in preferred + name_candidates:
        val = row.values.get(key, "").strip()
        if val:
            label = val
            break

    if not label and row.email:
        label = row.email.split("@", 1)[0]

    slug = _slugify(label)
    return f"{index:0{width}d}_{slug}.html"


def render_previews(
    dataset: ExcelDataset,
    template_html: str,
    asset_root: Path,
    output_dir: Path,
    subject_template: str = "",
) -> list[Path]:
    """Render every row in ``dataset`` as an HTML preview file in ``output_dir``."""
    output_dir.mkdir(parents=True, exist_ok=True)
    generated: list[Path] = []
    total = len(dataset.rows)

    for idx, row in enumerate(dataset.rows, start=1):
        rendered_html = render_template_string(template_html, row.values, escape_html=True)
        rendered_html = rewrite_asset_paths_for_preview(rendered_html, asset_root, output_dir)

        if subject_template:
            rendered_subject = render_template_string(subject_template, row.values, escape_html=False)
            if re.search(r"<title>\s*</title>", rendered_html, flags=re.IGNORECASE):
                rendered_html = re.sub(
                    r"<title>\s*</title>",
                    f"<title>{html.escape(rendered_subject)}</title>",
                    rendered_html,
                    count=1,
                    flags=re.IGNORECASE,
                )

        filename = make_preview_filename(idx, total, row)
        out_path = output_dir / filename
        out_path.write_text(rendered_html, encoding="utf-8")
        generated.append(out_path)

    return generated


def build_email_message(
    config: SMTPConfig,
    to_email: str,
    subject: str,
    html_body: str,
    inline_assets: list[InlineAsset | tuple[str, Path]],
) -> EmailMessage:
    """Construct a MIME email with plain-text fallback, HTML body, and inline CID images."""
    msg = EmailMessage()
    msg["From"] = (
        formataddr((config.sender_name, config.gmail_user))
        if config.sender_name
        else config.gmail_user
    )
    msg["To"] = to_email
    msg["Subject"] = subject

    fallback_text = (
        f"{subject}\n\n"
        "Email ini dikirim dalam format HTML. Mohon buka menggunakan aplikasi email yang mendukung HTML."
    )
    msg.set_content(fallback_text)
    msg.add_alternative(html_body, subtype="html")

    if inline_assets:
        html_part = msg.get_payload()[1]
        for asset in inline_assets:
            if isinstance(asset, InlineAsset):
                html_part.add_related(
                    asset.data,
                    maintype=asset.maintype,
                    subtype=asset.subtype,
                    cid=f"<{asset.cid}>",
                    filename=asset.filename,
                )
            else:
                cid, file_path = asset
                mime_type, _ = mimetypes.guess_type(file_path.name)
                if mime_type and "/" in mime_type:
                    maintype, subtype = mime_type.split("/", 1)
                else:
                    maintype, subtype = "application", "octet-stream"
                html_part.add_related(
                    file_path.read_bytes(),
                    maintype=maintype,
                    subtype=subtype,
                    cid=f"<{cid}>",
                    filename=file_path.name,
                )

    return msg


def append_send_log(log_path: Path, result: SendResult) -> None:
    """Append a single delivery result to ``send_log.csv``."""
    log_path.parent.mkdir(parents=True, exist_ok=True)
    write_header = not log_path.exists() or log_path.stat().st_size == 0
    with log_path.open("a", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=LOG_HEADERS)
        if write_header:
            writer.writeheader()
        writer.writerow(
            {
                "timestamp": result.timestamp,
                "email": result.email,
                "subject": result.subject,
                "status": result.status,
                "error": result.error,
            }
        )


def read_send_log(log_path: Path, limit: int = 200) -> list[dict[str, str]]:
    """Read the most recent entries from ``send_log.csv`` (newest first)."""
    if not log_path.exists():
        return []
    with log_path.open("r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        rows = list(reader)
    rows.reverse()
    return rows[:limit]


def send_emails_batch(
    rows: list[RecipientRow],
    template_html: str,
    asset_root: Path,
    config: SMTPConfig,
    log_path: Path,
    on_progress: Callable[[int, int, SendResult], None] | None = None,
    smtp_factory: Callable[..., smtplib.SMTP_SSL] | None = None,
    sleep_fn: Callable[[float], None] = time.sleep,
    image_fetcher: Callable[[str], tuple[bytes, str, str, str]] | None = None,
    image_modes: dict[str, str] | None = None,
    static_image_settings: dict[str, dict[str, Any]] | None = None,
) -> list[SendResult]:
    """Send personalized HTML emails sequentially over a reused Gmail SMTP SSL session."""
    if not config.gmail_user or not config.gmail_app_password:
        raise ValueError(
            "Kredensial SMTP belum lengkap. Isi GMAIL_USER dan GMAIL_APP_PASSWORD di file .env."
        )

    factory = smtp_factory or smtplib.SMTP_SSL
    context = ssl.create_default_context()
    results: list[SendResult] = []
    remote_cache: dict[str, tuple[bytes, str, str, str]] = {}
    total = len(rows)

    def _connect() -> smtplib.SMTP_SSL:
        server = factory(config.smtp_host, config.smtp_port, context=context)
        server.login(config.gmail_user, config.gmail_app_password)
        return server

    server: smtplib.SMTP_SSL | None = None
    try:
        server = _connect()
        for idx, row in enumerate(rows, start=1):
            subject = (
                render_template_string(config.email_subject, row.values, escape_html=False)
                if config.email_subject
                else "Notifikasi"
            )
            to_email = row.email.strip()
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            try:
                if not EMAIL_RE.match(to_email):
                    raise ValueError(f"Format email tidak valid: '{to_email}'")

                prepared_html, inline_assets = prepare_email_html_and_assets(
                    template_html,
                    row.values,
                    asset_root=asset_root,
                    asset_base_url=config.asset_base_url,
                    default_image_mode=config.image_mode,
                    image_modes=image_modes,
                    static_image_settings=static_image_settings,
                    remote_cache=remote_cache,
                    image_fetcher=image_fetcher,
                )
                msg = build_email_message(config, to_email, subject, prepared_html, inline_assets)

                try:
                    server.send_message(msg)
                except smtplib.SMTPServerDisconnected:
                    server = _connect()
                    server.send_message(msg)

                result = SendResult(
                    timestamp=timestamp,
                    row_number=row.row_number,
                    email=to_email,
                    subject=subject,
                    status="OK",
                    error="",
                )
            except Exception as exc:
                result = SendResult(
                    timestamp=timestamp,
                    row_number=row.row_number,
                    email=to_email,
                    subject=subject,
                    status="FAILED",
                    error=str(exc),
                )

            append_send_log(log_path, result)
            results.append(result)
            if on_progress is not None:
                on_progress(idx, total, result)

            if idx < total and config.send_delay_seconds > 0:
                sleep_fn(config.send_delay_seconds)
    finally:
        if server is not None:
            try:
                server.quit()
            except Exception:
                pass

    return results


# --- Template Store helpers for Web UI & multi-template workflows ---


def _slugify_template_id(name: str) -> str:
    normalized = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode("ascii")
    slug = re.sub(r"[^a-z0-9_-]+", "-", normalized.lower()).strip("-_")
    if not slug:
        raise ValueError("Nama template harus mengandung huruf atau angka.")
    if slug == "default":
        raise ValueError("Nama 'default' dicadangkan untuk template utama.")
    if not TEMPLATE_ID_RE.match(slug):
        slug = f"t-{slug}"
    return slug[:60]


def list_templates(base_dir: Path) -> list[TemplateInfo]:
    """List the root default ``template.html`` and all custom templates in ``templates/``."""
    items: list[TemplateInfo] = []
    default_path = base_dir / "template.html"
    if default_path.is_file():
        content = default_path.read_text(encoding="utf-8")
        items.append(
            TemplateInfo(
                id="default",
                name="Default (template.html)",
                path=default_path,
                asset_root=base_dir,
                placeholders=extract_placeholders(content),
                is_default=True,
                image_placeholders=extract_image_placeholders(content),
                static_images=extract_static_images(content, base_dir),
            )
        )

    templates_dir = base_dir / "templates"
    if templates_dir.is_dir():
        for entry in sorted(templates_dir.iterdir(), key=lambda p: p.name.lower()):
            if not entry.is_dir() or not TEMPLATE_ID_RE.match(entry.name):
                continue
            tpl_file = entry / "template.html"
            if not tpl_file.is_file():
                continue
            meta_name_file = entry / ".name"
            display_name = (
                meta_name_file.read_text(encoding="utf-8").strip()
                if meta_name_file.is_file()
                else entry.name.replace("-", " ").replace("_", " ").title()
            )
            content = tpl_file.read_text(encoding="utf-8")
            items.append(
                TemplateInfo(
                    id=entry.name,
                    name=display_name or entry.name,
                    path=tpl_file,
                    asset_root=entry,
                    placeholders=extract_placeholders(content),
                    is_default=False,
                    image_placeholders=extract_image_placeholders(content),
                    static_images=extract_static_images(content, entry),
                )
            )
    return items


def get_template(base_dir: Path, template_id: str) -> TemplateInfo:
    """Fetch a single template by ID or raise ``FileNotFoundError``."""
    if template_id == "default":
        default_path = base_dir / "template.html"
        if not default_path.is_file():
            raise FileNotFoundError("File template.html tidak ditemukan.")
        content = default_path.read_text(encoding="utf-8")
        return TemplateInfo(
            id="default",
            name="Default (template.html)",
            path=default_path,
            asset_root=base_dir,
            placeholders=extract_placeholders(content),
            is_default=True,
            image_placeholders=extract_image_placeholders(content),
            static_images=extract_static_images(content, base_dir),
        )

    if not TEMPLATE_ID_RE.match(template_id):
        raise ValueError(f"ID template tidak valid: '{template_id}'")

    tpl_dir = (base_dir / "templates" / template_id).resolve()
    templates_root = (base_dir / "templates").resolve()
    try:
        tpl_dir.relative_to(templates_root)
    except ValueError as exc:
        raise ValueError(f"ID template tidak valid: '{template_id}'") from exc

    tpl_file = tpl_dir / "template.html"
    if not tpl_file.is_file():
        raise FileNotFoundError(f"Template '{template_id}' tidak ditemukan.")

    meta_name_file = tpl_dir / ".name"
    display_name = (
        meta_name_file.read_text(encoding="utf-8").strip()
        if meta_name_file.is_file()
        else template_id.replace("-", " ").replace("_", " ").title()
    )
    content = tpl_file.read_text(encoding="utf-8")
    return TemplateInfo(
        id=template_id,
        name=display_name or template_id,
        path=tpl_file,
        asset_root=tpl_dir,
        placeholders=extract_placeholders(content),
        is_default=False,
        image_placeholders=extract_image_placeholders(content),
        static_images=extract_static_images(content, tpl_dir),
    )


def _safe_extract_zip(zip_bytes: bytes, dest_dir: Path) -> Path:
    """Safely extract a template ZIP bundle, returning the main HTML file path."""
    dest_resolved = dest_dir.resolve()
    html_candidates: list[Path] = []

    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        infos = [i for i in zf.infolist() if not i.is_dir()]
        if not infos:
            raise ValueError("Arsip ZIP kosong.")

        # Detect single common top-level directory so assets stay aligned with template.html
        split_parts = []
        for info in infos:
            norm = posixpath.normpath(info.filename.replace("\\", "/"))
            if norm.startswith("/") or norm.startswith("..") or "/../" in f"/{norm}/":
                raise ValueError(f"Path tidak aman di dalam ZIP: {info.filename}")
            parts = [p for p in norm.split("/") if p and p != "."]
            if not parts or parts[0].startswith("__MACOSX"):
                continue
            split_parts.append((info, parts))

        if not split_parts:
            raise ValueError("Tidak ada file valid di dalam ZIP.")

        common_prefix = ""
        first_dirs = {parts[0] for _, parts in split_parts if len(parts) > 1}
        all_under_single_dir = len(first_dirs) == 1 and all(len(parts) > 1 for _, parts in split_parts)
        if all_under_single_dir:
            common_prefix = next(iter(first_dirs))

        for info, parts in split_parts:
            rel_parts = parts[1:] if common_prefix else parts
            if not rel_parts:
                continue
            target = (dest_resolved / Path(*rel_parts)).resolve()
            try:
                target.relative_to(dest_resolved)
            except ValueError as exc:
                raise ValueError(f"Path tidak aman di dalam ZIP: {info.filename}") from exc
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info) as src, target.open("wb") as dst:
                shutil.copyfileobj(src, dst)
            if target.suffix.lower() in {".html", ".htm"}:
                html_candidates.append(target)

    if not html_candidates:
        raise ValueError("Tidak ditemukan file .html di dalam arsip ZIP.")

    # Prefer root-level template.html or index.html, otherwise shortest path
    def _rank(p: Path) -> tuple[int, int, str]:
        depth = len(p.relative_to(dest_resolved).parts)
        lname = p.name.lower()
        name_score = 0 if lname == "template.html" else (1 if lname == "index.html" else 2)
        return (depth, name_score, lname)

    html_candidates.sort(key=_rank)
    return html_candidates[0]


def save_uploaded_template(
    base_dir: Path,
    name: str,
    html_content: str | None = None,
    zip_bytes: bytes | None = None,
    extra_images: list[tuple[str, bytes]] | None = None,
) -> TemplateInfo:
    """Save a new HTML template (with optional companion images or ZIP bundle)."""
    clean_name = (name or "").strip()
    if not clean_name:
        raise ValueError("Nama template wajib diisi.")

    template_id = _slugify_template_id(clean_name)
    templates_root = base_dir / "templates"
    templates_root.mkdir(parents=True, exist_ok=True)
    target_dir = templates_root / template_id

    if target_dir.exists():
        # Ensure uniqueness without silently clobbering an existing template
        counter = 2
        while (templates_root / f"{template_id}-{counter}").exists():
            counter += 1
        template_id = f"{template_id}-{counter}"
        target_dir = templates_root / template_id

    target_dir.mkdir(parents=True, exist_ok=True)
    try:
        if zip_bytes is not None:
            main_html_path = _safe_extract_zip(zip_bytes, target_dir)
            content = main_html_path.read_text(encoding="utf-8", errors="replace")
            (target_dir / "template.html").write_text(content, encoding="utf-8")
            if main_html_path.resolve() != (target_dir / "template.html").resolve():
                main_html_path.unlink(missing_ok=True)
        else:
            if html_content is None or not html_content.strip():
                raise ValueError("Konten HTML template tidak boleh kosong.")
            (target_dir / "template.html").write_text(html_content, encoding="utf-8")

            if extra_images:
                img_dir = target_dir / "images"
                img_dir.mkdir(parents=True, exist_ok=True)
                for filename, data in extra_images:
                    safe_name = Path(filename.replace("\\", "/")).name
                    if not safe_name or safe_name.startswith("."):
                        continue
                    (img_dir / safe_name).write_bytes(data)

        (target_dir / ".name").write_text(clean_name, encoding="utf-8")
    except Exception:
        shutil.rmtree(target_dir, ignore_errors=True)
        raise

    return get_template(base_dir, template_id)


def delete_template(base_dir: Path, template_id: str) -> None:
    """Delete a custom template directory. Refuses to delete ``default``."""
    if template_id == "default":
        raise ValueError("Template default tidak dapat dihapus.")
    info = get_template(base_dir, template_id)
    shutil.rmtree(info.asset_root)


# --- Local User Preferences (auto-saved, non-sensitive UI state) ---


def _default_user_preferences() -> dict[str, Any]:
    return {
        "active_template_id": "default",
        "viewport_mode": "desktop",
        "subjects_by_template": {},
        "image_modes_by_template": {},
        "static_images_by_template": {},
        "last_excel_filename": "",
        "last_excel_source": "",  # "upload" | "default" | ""
    }


def load_user_preferences(prefs_path: Path) -> dict[str, Any]:
    """Load saved non-sensitive UI preferences from JSON, falling back to defaults."""
    base = _default_user_preferences()
    if not prefs_path.is_file():
        return base
    try:
        raw = json.loads(prefs_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return base
    if not isinstance(raw, dict):
        return base

    for key in base:
        if key in raw and isinstance(raw[key], type(base[key])):
            base[key] = raw[key]
    if base["viewport_mode"] not in {"desktop", "mobile"}:
        base["viewport_mode"] = "desktop"
    return base


def save_user_preferences(prefs_path: Path, data: dict[str, Any]) -> dict[str, Any]:
    """Atomically save merged non-sensitive UI preferences to disk."""
    current = load_user_preferences(prefs_path)
    allowed_keys = set(current.keys())
    for key, val in data.items():
        if key not in allowed_keys:
            continue
        if isinstance(val, type(current[key])):
            current[key] = val

    if current["viewport_mode"] not in {"desktop", "mobile"}:
        current["viewport_mode"] = "desktop"

    prefs_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = prefs_path.with_suffix(".tmp")
    tmp_path.write_text(json.dumps(current, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp_path.replace(prefs_path)
    return current
