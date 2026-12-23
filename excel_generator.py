"""Generate Postic recipient Excel sheets from Instagram carousel posts + trusted Excel + Gemini Vision."""

from __future__ import annotations

import base64
import difflib
import html as html_lib
import importlib.util
import io
import json
import mimetypes
import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, BinaryIO, Callable
from urllib.parse import unquote, urlparse

import requests
from dotenv import dotenv_values
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

OUTPUT_COLUMNS = [
    "email",
    "WINNER_IG_URL",
    "WINNER_PHOTO_URL",
    "PARENT_NAME",
    "WINNER_NAME",
    "STUDENT_PROGRAM",
    "ACHIEVEMENT",
    "MONTHLY_IG_URL",
    "MONTHLY_PHOTO_URL",
    "WARNING",
]

IG_SHORTCODE_RE = re.compile(r"instagram\.com/(?:p|reel|tv)/([A-Za-z0-9_-]+)", re.IGNORECASE)
YEAR_4_RE = re.compile(r"\b(20\d{2})\b")
YEAR_2_RE = re.compile(r"(?:^|[\s'\u2019\-/])(\d{2})(?:\s*$|\b)")
TOKEN_RE = re.compile(r"[a-z0-9]+")
CODE_FENCE_RE = re.compile(r"^```(?:json)?\s*(.*?)\s*```$", re.DOTALL | re.IGNORECASE)

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)
IG_WEB_APP_ID = "936619743392459"

WARNING_NOT_IN_EXCEL = "WARNING: Mahasiswa terdeteksi di gambar tetapi tidak ditemukan di Excel sumber"

_PRODI_GUIDE_TEXT = """
Gunakan pemetaan singkatan prodi berikut (format akhir WAJIB "{PRODI} - {YYYY}"):
- International Business Management (Regular/Reguler Class / RC) = IBM RC
- International Business Management (International Class / IC) = IBM IC
- Medical / Medicine / Kedokteran (National/Regular) = MED
- Medical / Medicine / Kedokteran (International Class / IC) = MED IC
- Dental Medicine / Kedokteran Gigi / FKG = DEM
- Informatics / Informatika / Information Multimedia Technology & Communication = IMT
- Communication / Communications / Communication Science / Communication Business and Media / FIKOM = COM
- Hotel & Tourism Business / Hotel Tourism and Event Business = HTEB
- Food Technology = FTP
- Psychology / Psikologi = PSY
- School of Creative Industry = SCI
- Singkatan UC lain bila relevan: ACC (Accounting), ISB (Information System for Business), VCD (Visual Communication Design), FDB (Fashion Design and Business), INA (Interior Architecture), ARS (Architecture), CBZ (Culinary Business).
""".strip()


class InstagramScrapeError(RuntimeError):
    """Raised when carousel slide images cannot be extracted from Instagram."""

    def __init__(self, message: str, diagnostics: list[str] | None = None):
        super().__init__(message)
        self.diagnostics = list(diagnostics or [])


@dataclass
class GeminiConfig:
    api_key: str = ""
    model: str = "gemini-2.5-flash"

    @property
    def is_configured(self) -> bool:
        key = self.api_key.strip()
        return bool(key and "your_" not in key.lower() and "xxx" not in key.lower())


@dataclass
class TrustedRecord:
    row_number: int
    prestasi: str
    nama_acara: str
    achievement: str
    students_text: str


@dataclass
class CarouselSlide:
    index: int
    ig_url: str
    photo_url: str
    image_bytes: bytes | None = None
    mime_type: str = ""


@dataclass
class GeneratedRow:
    slide_index: int
    winner_ig_url: str
    winner_photo_url: str
    winner_name: str
    student_program: str
    achievement: str
    monthly_ig_url: str
    monthly_photo_url: str
    status: str  # "ok" | "warning" | "failed"
    warning: str = ""
    source_excel_row: int | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "slide_index": self.slide_index,
            "email": "",
            "WINNER_IG_URL": self.winner_ig_url,
            "WINNER_PHOTO_URL": self.winner_photo_url,
            "PARENT_NAME": "",
            "WINNER_NAME": self.winner_name,
            "STUDENT_PROGRAM": self.student_program,
            "ACHIEVEMENT": self.achievement,
            "MONTHLY_IG_URL": self.monthly_ig_url,
            "MONTHLY_PHOTO_URL": self.monthly_photo_url,
            "WARNING": self.warning,
            "status": self.status,
            "source_excel_row": self.source_excel_row,
        }


def is_playwright_available() -> bool:
    return importlib.util.find_spec("playwright") is not None


def load_gemini_config(env_path: Path | None = None) -> GeminiConfig:
    """Load GEMINI_API_KEY and GEMINI_MODEL from .env without mutating os.environ."""
    values: dict[str, str] = {}
    target = env_path if env_path is not None else Path(".env")
    if target.exists():
        raw = dotenv_values(target)
        for k, v in raw.items():
            if k and v is not None:
                values[k] = str(v).strip()

    def get(key: str, default: str = "") -> str:
        return values.get(key, os.environ.get(key, default)).strip()

    return GeminiConfig(
        api_key=get("GEMINI_API_KEY"),
        model=get("GEMINI_MODEL", "gemini-2.5-flash") or "gemini-2.5-flash",
    )


def _collapse_ws(text: object) -> str:
    if text is None:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()


def concat_achievement(prestasi: str, nama_acara: str) -> str:
    """Concatenate Prestasi and Nama Acara into a clean single-line achievement title."""
    p = _collapse_ws(prestasi)
    a = _collapse_ws(nama_acara)
    if p and a:
        return f"{p} {a}"
    return p or a


def _extract_year(raw: str) -> str:
    text = _collapse_ws(raw)
    if not text:
        return ""
    m4 = YEAR_4_RE.search(text)
    if m4:
        return m4.group(1)
    m2 = YEAR_2_RE.search(text)
    if m2:
        yy = int(m2.group(1))
        return f"20{yy:02d}" if yy < 50 else f"19{yy:02d}"
    return ""


def _map_prodi_code(prodi_raw: str) -> str:
    cleaned = _collapse_ws(prodi_raw)
    if not cleaned:
        return ""

    # Strip embedded years so patterns match cleanly
    no_year = re.sub(r"[\s'\u2019\-/]*(?:20\d{2}|\d{2})\b", " ", cleaned).strip(" -/,()")
    low = re.sub(r"\s+", " ", no_year.lower()).strip()
    compact = re.sub(r"[^a-z0-9]+", " ", low).strip()
    tokens = set(compact.split())

    # Strip "international business management" before checking IC/RC modifiers so
    # the word "international" in the degree name does not falsely trigger IBM IC.
    modifier_text = compact.replace("international business management", "ibm")
    has_ic = bool(
        re.search(r"\b(ic|international class|internasional class|international|internasional)\b", modifier_text)
    )
    has_rc = bool(
        re.search(r"\b(rc|reguler|regular|reguler class|regular class|national)\b", modifier_text)
    )

    # Dental Medicine BEFORE Medical so "Kedokteran Gigi" never maps to MED
    if (
        "dental" in compact
        or "kedokteran gigi" in compact
        or "fkg" in tokens
        or "dem" in tokens
    ):
        return "DEM"

    # Visual Communication Design BEFORE Communication so it never maps to COM
    if (
        "visual communication" in compact
        or "desain komunikasi visual" in compact
        or "vcd" in tokens
        or "dkv" in tokens
    ):
        return "VCD"

    # International Business Management (RC / IC)
    if "international business management" in compact or "ibm" in tokens or "bmi" in tokens:
        if has_rc and not re.search(r"\b(ic|international class)\b", modifier_text):
            return "IBM RC"
        if has_ic:
            return "IBM IC"
        return "IBM"

    # Medical / Kedokteran (National vs International)
    if (
        "medical" in compact
        or "medicine" in compact
        or "kedokteran" in compact
        or "med" in tokens
        or "fk" in tokens
    ):
        if has_ic:
            return "MED IC"
        return "MED"

    # Informatics / Information Multimedia Technology & Communication
    if (
        "informatics" in compact
        or "informatika" in compact
        or "information multimedia" in compact
        or "multimedia technology" in compact
        or "imt" in tokens
    ):
        return "IMT"

    # Communication
    if (
        "communication" in compact
        or "communications" in compact
        or "komunikasi" in compact
        or "fikom" in tokens
        or "com" in tokens
    ):
        return "COM"

    # Hotel & Tourism Business
    if (
        "hotel" in compact
        or "tourism" in compact
        or "hteb" in tokens
        or "htb" in tokens
    ):
        return "HTEB"

    # Food Technology
    if "food tech" in compact or "teknologi pangan" in compact or "ftp" in tokens:
        return "FTP"

    # Psychology
    if "psycholog" in compact or "psikologi" in compact or "psy" in tokens:
        return "PSY"

    # School of Creative Industry
    if "school of creative" in compact or "creative industry" in compact or "sci" in tokens:
        return "SCI"

    # Additional UC program codes commonly present in Prestasi UCS
    if "information system" in compact or "isb" in tokens:
        return "ISB"
    if "accounting" in compact or "akuntansi" in compact or "acc" in tokens:
        return "ACC"
    if "fashion" in compact or "fdb" in tokens:
        return "FDB"
    if "interior" in compact or "ina" in tokens:
        return "INA"
    if "architecture" in compact or "arsitektur" in compact or "ars" in tokens:
        return "ARS"
    if "culinary" in compact or "cbz" in tokens or "kuliner" in compact:
        return "CBZ"

    return no_year.upper()


def normalize_student_program(prodi_raw: str, year_raw: str = "") -> str:
    """Format student program strictly as ``{PRODI} - {YYYY}`` using Postic UC mappings."""
    code = _map_prodi_code(prodi_raw)
    year = _extract_year(year_raw) or _extract_year(prodi_raw)
    if code and year:
        return f"{code} - {year}"
    return code or year


def _strip_comment_boilerplate(text: str) -> str:
    if not text:
        return ""
    if "Comment:" in text:
        text = text.split("Comment:", 1)[1]
    return text.strip()


def load_trusted_source_excel(source: Path | BinaryIO) -> list[TrustedRecord]:
    """Load the trusted Prestasi UCS workbook, propagating merged cells and reading comments."""
    wb = load_workbook(source, data_only=True)
    try:
        # Prefer sheet named containing "prestasi", otherwise active sheet
        ws = wb.active
        for name in wb.sheetnames:
            if "prestasi" in name.lower():
                ws = wb[name]
                break

        # Build merged cell lookup without mutating structure
        merged_values: dict[tuple[int, int], Any] = {}
        for mrange in ws.merged_cells.ranges:
            top_left = ws.cell(row=mrange.min_row, column=mrange.min_col).value
            for r in range(mrange.min_row, mrange.max_row + 1):
                for c in range(mrange.min_col, mrange.max_col + 1):
                    merged_values[(r, c)] = top_left

        def cell_val(r: int, c: int) -> Any:
            val = ws.cell(row=r, column=c).value
            if val is None and (r, c) in merged_values:
                return merged_values[(r, c)]
            return val

        def cell_comment(r: int, c: int) -> str:
            cmt = ws.cell(row=r, column=c).comment
            if cmt and cmt.text:
                return _strip_comment_boilerplate(cmt.text)
            return ""

        # Locate header row within the first 10 rows
        header_row = None
        col_map: dict[str, int] = {}
        max_scan = min(10, ws.max_row or 0)
        for r in range(1, max_scan + 1):
            candidate: dict[str, int] = {}
            for c in range(1, (ws.max_column or 0) + 1):
                hv = _collapse_ws(cell_val(r, c)).lower()
                if not hv:
                    continue
                if hv == "prestasi":
                    candidate["prestasi"] = c
                elif "nama acara" in hv:
                    candidate["nama_acara"] = c
                elif "nama mahasiswa" in hv:
                    candidate["nama_mahasiswa"] = c
            if "prestasi" in candidate and "nama_acara" in candidate and "nama_mahasiswa" in candidate:
                header_row = r
                col_map = candidate
                break

        if header_row is None:
            raise ValueError(
                "Excel sumber harus memiliki kolom 'Prestasi', 'Nama Acara', dan 'Nama Mahasiswa'."
            )

        records: list[TrustedRecord] = []
        p_col = col_map["prestasi"]
        a_col = col_map["nama_acara"]
        s_col = col_map["nama_mahasiswa"]

        for r in range(header_row + 1, (ws.max_row or 0) + 1):
            prestasi = _collapse_ws(cell_val(r, p_col))
            nama_acara = _collapse_ws(cell_val(r, a_col))
            students = str(cell_val(r, s_col) or "").strip()

            # Some rows keep student lists inside Excel threaded comments
            if not students:
                comment_parts = [cell_comment(r, s_col), cell_comment(r, p_col)]
                students = "\n".join(part for part in comment_parts if part).strip()

            achievement = concat_achievement(prestasi, nama_acara)
            if not achievement and not students:
                continue

            records.append(
                TrustedRecord(
                    row_number=r,
                    prestasi=prestasi,
                    nama_acara=nama_acara,
                    achievement=achievement,
                    students_text=students,
                )
            )
        return records
    finally:
        wb.close()


def parse_instagram_shortcode(url: str) -> str:
    """Extract post shortcode from an Instagram post URL."""
    cleaned = (url or "").strip()
    match = IG_SHORTCODE_RE.search(cleaned)
    if not match:
        raise ValueError(
            "URL Instagram tidak valid. Gunakan format seperti https://www.instagram.com/p/SHORTCODE/?img_index=1"
        )
    return match.group(1)


def build_slide_ig_url(shortcode: str, index: int) -> str:
    return f"https://www.instagram.com/p/{shortcode}/?img_index={index}"


def _best_image_url_from_node(node: dict[str, Any]) -> str:
    # Classic GraphQL schema
    if isinstance(node.get("display_url"), str) and node["display_url"].startswith("http"):
        return node["display_url"]
    resources = node.get("display_resources")
    if isinstance(resources, list) and resources:
        best = max(
            (r for r in resources if isinstance(r, dict) and str(r.get("src", "")).startswith("http")),
            key=lambda r: int(r.get("config_width", 0)) * int(r.get("config_height", 0)),
            default=None,
        )
        if best:
            return best["src"]
    # Newer carousel_media schema
    iv2 = node.get("image_versions2")
    if isinstance(iv2, dict):
        candidates = iv2.get("candidates")
        if isinstance(candidates, list) and candidates:
            best = max(
                (c for c in candidates if isinstance(c, dict) and str(c.get("url", "")).startswith("http")),
                key=lambda c: int(c.get("width", 0)) * int(c.get("height", 0)),
                default=None,
            )
            if best:
                return best["url"]
    return ""


def _extract_urls_from_media_dict(obj: dict[str, Any]) -> list[str]:
    """Extract ordered carousel image URLs directly from a single Instagram media dict."""
    # 1. Classic GraphQL sidecar
    sidecar = obj.get("edge_sidecar_to_children")
    if isinstance(sidecar, dict) and isinstance(sidecar.get("edges"), list):
        urls = []
        for edge in sidecar["edges"]:
            node = edge.get("node") if isinstance(edge, dict) else None
            if isinstance(node, dict):
                img_url = _best_image_url_from_node(node)
                if img_url:
                    urls.append(img_url)
        if urls:
            return urls

    # 2. Private/web API carousel_media
    cm = obj.get("carousel_media")
    if isinstance(cm, list) and cm:
        urls = []
        for item in cm:
            if isinstance(item, dict):
                img_url = _best_image_url_from_node(item)
                if img_url:
                    urls.append(img_url)
        if urls:
            return urls

    return []


def _extract_urls_from_json_obj(obj: Any, *, shortcode: str | None = None) -> list[str]:
    """Recursively locate Instagram sidecar / carousel media image URLs in exact order."""
    if shortcode is not None:
        best: list[str] = []

        def _walk(node: Any) -> None:
            nonlocal best
            if isinstance(node, dict):
                if node.get("code") == shortcode or node.get("shortcode") == shortcode:
                    found = _extract_urls_from_media_dict(node)
                    if len(found) > len(best):
                        best = found
                for val in node.values():
                    _walk(val)
            elif isinstance(node, list):
                for item in node:
                    _walk(item)

        _walk(obj)
        return best

    if isinstance(obj, dict):
        direct = _extract_urls_from_media_dict(obj)
        if direct:
            return direct

        for val in obj.values():
            found = _extract_urls_from_json_obj(val)
            if found:
                return found
    elif isinstance(obj, list):
        for item in obj:
            found = _extract_urls_from_json_obj(item)
            if found:
                return found
    return []


def _extract_urls_from_embed_html(embed_html: str) -> tuple[list[str], str]:
    """Parse slide image URLs from Instagram public embed or post HTML, returning ``(urls, note)``."""
    # 1. Properly decode JSON-escaped "contextJSON":"{...}" strings
    for match in re.finditer(r'"contextJSON"\s*:\s*"((?:[^"\\]|\\.)*)"', embed_html, re.DOTALL):
        try:
            inner_str = json.loads('"' + match.group(1) + '"')
            parsed = json.loads(inner_str)
            urls = _extract_urls_from_json_obj(parsed)
            if urls:
                return urls, f"contextJSON: {len(urls)} slide"
        except Exception:
            pass

    # 2. Parse <script type="application/json"> blocks (modern Instagram data-sjs payloads)
    script_blocks = re.findall(
        r'<script[^>]+type=["\']application/json["\'][^>]*>(.*?)</script>',
        embed_html,
        re.DOTALL | re.IGNORECASE,
    )
    for block in script_blocks:
        if "edge_sidecar_to_children" not in block and "carousel_media" not in block:
            continue
        try:
            parsed = json.loads(block)
            urls = _extract_urls_from_json_obj(parsed)
            if urls:
                return urls, f"script[application/json]: {len(urls)} slide"
        except Exception:
            pass

    # 3. Direct JS-object fallback
    for match in re.finditer(r"(\{\s*\"(?:gql_data|shortcode_media|items)\".*?\})\s*[;<]", embed_html, re.DOTALL):
        try:
            parsed = json.loads(match.group(1))
            urls = _extract_urls_from_json_obj(parsed)
            if urls:
                return urls, f"inline JSON: {len(urls)} slide"
        except Exception:
            pass

    # 4. Fallback: scan CDN <img> tags inside embed HTML in document order, deduplicating
    seen: set[str] = set()
    urls: list[str] = []
    for match in re.finditer(r'<img[^>]+src="([^"]+)"', embed_html, re.IGNORECASE):
        src = html_lib.unescape(match.group(1).strip())
        if not src.startswith("http"):
            continue
        if "cdninstagram.com" not in src and "fbcdn.net" not in src:
            continue
        if "s150x150" in src or "p150x150" in src or "s320x320" in src:
            continue
        if src not in seen:
            seen.add(src)
            urls.append(src)

    if urls:
        return urls, f"tag <img> saja: {len(urls)} gambar"

    if "/accounts/login" in embed_html.lower() or "loginform" in embed_html.lower():
        return [], "halaman meminta login / tidak memuat data carousel"
    return [], f"tidak ada data carousel ditemukan ({len(script_blocks)} script JSON dicek)"


def _summarize_resp_meta(resp: Any, expected_url: str) -> str:
    parts = [f"HTTP {getattr(resp, 'status_code', '?')}"]
    ctype = str((getattr(resp, "headers", None) or {}).get("Content-Type", "")).split(";", 1)[0].strip()
    if ctype:
        parts.append(ctype)
    final_url = str(getattr(resp, "url", "") or "")
    if final_url and final_url.rstrip("/") != expected_url.rstrip("/"):
        if "accounts/login" in final_url.lower():
            parts.append("redirect ke login")
        else:
            parts.append(f"redirect -> {final_url[:80]}")
    return ", ".join(parts)


def _scrape_via_http(shortcode: str, http_get: Callable[..., Any]) -> tuple[list[str], list[str]]:
    headers = {
        "User-Agent": USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9,id;q=0.8",
    }
    diagnostics: list[str] = []
    best_urls: list[str] = []

    json_endpoints = [
        (
            "api/web_info",
            f"https://www.instagram.com/api/v1/media/web_info/?shortcode={shortcode}",
            {**headers, "X-IG-App-ID": IG_WEB_APP_ID, "Accept": "application/json"},
        ),
        (
            "post ?__a=1",
            f"https://www.instagram.com/p/{shortcode}/?__a=1&__d=dis",
            {**headers, "X-IG-App-ID": IG_WEB_APP_ID, "Accept": "application/json"},
        ),
    ]
    for label, url, req_headers in json_endpoints:
        try:
            resp = http_get(url, headers=req_headers, timeout=15)
            meta = _summarize_resp_meta(resp, url)
            ctype = str((getattr(resp, "headers", None) or {}).get("Content-Type", "")).lower()
            if resp.status_code == 200 and "json" in ctype:
                urls = _extract_urls_from_json_obj(resp.json())
                diagnostics.append(f"{label}: {meta} -> {len(urls)} slide")
                if len(urls) > len(best_urls):
                    best_urls = urls
                if len(best_urls) >= 2:
                    return best_urls, diagnostics
            else:
                snippet = _collapse_ws(getattr(resp, "text", "") or "")[:100]
                extra = f" | '{snippet}'" if snippet and "html" not in ctype else ""
                diagnostics.append(f"{label}: {meta}{extra}")
        except Exception as exc:
            diagnostics.append(f"{label}: error ({type(exc).__name__}: {exc})")

    html_endpoints = [
        ("embed/captioned", f"https://www.instagram.com/p/{shortcode}/embed/captioned/"),
        ("embed", f"https://www.instagram.com/p/{shortcode}/embed/"),
        ("post HTML", f"https://www.instagram.com/p/{shortcode}/"),
    ]
    for label, url in html_endpoints:
        try:
            resp = http_get(url, headers=headers, timeout=15)
            meta = _summarize_resp_meta(resp, url)
            body = getattr(resp, "text", "") or ""
            if resp.status_code == 200 and body:
                urls, note = _extract_urls_from_embed_html(body)
                diagnostics.append(f"{label}: {meta}, {len(body)} bytes -> {note}")
                if len(urls) > len(best_urls):
                    best_urls = urls
                if len(best_urls) >= 2:
                    return best_urls, diagnostics
            else:
                diagnostics.append(f"{label}: {meta}, {len(body)} bytes")
        except Exception as exc:
            diagnostics.append(f"{label}: error ({type(exc).__name__}: {exc})")

    return best_urls, diagnostics


def _launch_playwright_browser(p: Any, diagnostics: list[str] | None = None):
    """Launch headless Chromium, falling back to system Edge/Chrome if bundled browser is absent."""
    errors = []
    for channel in (None, "msedge", "chrome"):
        try:
            kwargs: dict[str, Any] = {"headless": True}
            if channel:
                kwargs["channel"] = channel
            browser = p.chromium.launch(**kwargs)
            if diagnostics is not None:
                diagnostics.append(f"Playwright: memakai browser '{channel or 'chromium'}'")
            return browser
        except Exception as exc:
            errors.append(f"{channel or 'chromium'}: {exc}")
    raise RuntimeError(" | ".join(errors))


def _sort_dom_carousel_slides(entries: list[tuple[int, str]]) -> list[str]:
    """Sort virtualized Instagram carousel slides by translateX offset, deduplicating and filtering avatars."""
    sorted_entries = sorted(entries, key=lambda item: item[0])
    seen_x: set[int] = set()
    seen_src: set[str] = set()
    urls: list[str] = []
    for x, raw_src in sorted_entries:
        src = (raw_src or "").strip()
        if not src.startswith("http"):
            continue
        if "s150x150" in src or "p150x150" in src or "s320x320" in src:
            continue
        if x in seen_x or src in seen_src:
            continue
        seen_x.add(x)
        seen_src.add(src)
        urls.append(src)
    return urls


def _scrape_via_playwright(shortcode: str, diagnostics: list[str] | None = None) -> list[str]:
    """Headless browser scraper for Instagram's virtualized carousel using semantic selectors."""
    from playwright.sync_api import sync_playwright  # type: ignore

    post_url = f"https://www.instagram.com/p/{shortcode}/?img_index=1"
    captured_urls: list[str] = []

    def _dismiss_dialog(page: Any) -> None:
        dialog = page.locator('[role="dialog"]').first
        try:
            if not dialog.is_visible(timeout=400):
                return
        except Exception:
            return

        dismiss_selectors = (
            '[role="dialog"] [role="button"]:has(svg[aria-label="Close"])',
            '[role="dialog"] [role="button"]:has(svg[aria-label="Tutup"])',
            '[role="dialog"] svg[aria-label="Close"]',
            '[role="dialog"] svg[aria-label="Tutup"]',
            '[role="dialog"] button[aria-label="Close"]',
            '[role="dialog"] button[aria-label="Tutup"]',
        )
        for close_sel in dismiss_selectors:
            try:
                el = page.locator(close_sel).first
                if el.is_visible(timeout=600):
                    el.click(timeout=1500)
                    page.wait_for_timeout(250)
                    break
            except Exception:
                pass

        try:
            if dialog.is_visible(timeout=300):
                page.evaluate(
                    """() => {
                        const svg = document.querySelector(
                            '[role="dialog"] svg[aria-label="Close"], [role="dialog"] svg[aria-label="Tutup"]'
                        );
                        if (!svg) return;
                        const btn = svg.closest('[role="button"], button') || svg;
                        btn.click();
                    }"""
                )
                page.wait_for_timeout(250)
        except Exception:
            pass

        try:
            if dialog.is_visible(timeout=300):
                page.keyboard.press("Escape")
                page.wait_for_timeout(250)
        except Exception:
            pass

    def _find_next_btn(page: Any) -> Any | None:
        for sel in (
            'main button[aria-label="Next"]',
            'main button[aria-label="Berikutnya"]',
            'main button:has(div._9zm2)',
        ):
            try:
                btn = page.locator(sel).first
                if btn.is_visible(timeout=800):
                    return btn
            except Exception:
                pass
        return None

    with sync_playwright() as p:
        browser = _launch_playwright_browser(p, diagnostics=diagnostics)
        try:
            context = browser.new_context(
                user_agent=USER_AGENT,
                viewport={"width": 1280, "height": 900},
                locale="en-US",
                extra_http_headers={"Accept-Language": "en-US,en;q=0.9"},
            )
            page = context.new_page()

            def _on_response(response):
                try:
                    url = response.url
                    if "graphql" not in url and "/api/v1/" not in url:
                        return
                    ctype = response.headers.get("content-type", "").lower()
                    if not ("json" in ctype or "javascript" in ctype or "text/plain" in ctype):
                        return
                    text = response.text()
                    if text.startswith("for (;;);"):
                        text = text[len("for (;;);"):]
                    data = json.loads(text)
                    found = _extract_urls_from_json_obj(data, shortcode=shortcode)
                    if len(found) > len(captured_urls):
                        captured_urls[:] = found
                except Exception:
                    pass

            page.on("response", _on_response)
            page.goto(post_url, wait_until="domcontentloaded", timeout=30000)

            try:
                page.wait_for_selector('main ul li[style*="translateX"] img', timeout=15000)
            except Exception:
                try:
                    page.wait_for_selector('main ul li img', timeout=5000)
                except Exception:
                    pass

            page.wait_for_timeout(600)
            _dismiss_dialog(page)

            extract_js = r"""() => {
                const main = document.querySelector('main');
                if (!main) return { expected: 0, slides: [] };
                const dots = main.querySelectorAll('div._acnb');
                const expected = dots.length;
                const uls = Array.from(main.querySelectorAll('ul'));
                const carouselUl = uls.find(
                    ul => ul.querySelector('li[style*="translateX"]') && ul.querySelector('img[src*="http"]')
                );
                if (!carouselUl) return { expected, slides: [] };
                const items = Array.from(carouselUl.querySelectorAll(':scope > li'));
                const slides = [];
                for (const li of items) {
                    const img = li.querySelector('div._aagv img') || li.querySelector('img');
                    if (!img) continue;
                    const src = img.getAttribute('src') || img.src || '';
                    if (!src.startsWith('http')) continue;
                    if (src.includes('s150x150') || src.includes('p150x150') || src.includes('s320x320')) continue;
                    const style = li.getAttribute('style') || '';
                    const match = style.match(/translateX\(\s*(-?\d+(?:\.\d+)?)px\s*\)/i);
                    if (!match) continue;
                    const x = Math.round(parseFloat(match[1]));
                    slides.push([x, src]);
                }
                return { expected, slides };
            }"""

            slides_by_x: dict[int, str] = {}
            expected_count = 0

            def _collect_dom_slides() -> None:
                nonlocal expected_count
                data = page.evaluate(extract_js)
                if not isinstance(data, dict):
                    return
                exp = int(data.get("expected") or 0)
                if exp > expected_count:
                    expected_count = exp
                for entry in data.get("slides") or []:
                    if not isinstance(entry, list) or len(entry) != 2:
                        continue
                    x_val = int(entry[0])
                    src_val = str(entry[1])
                    if x_val not in slides_by_x:
                        slides_by_x[x_val] = src_val

            _collect_dom_slides()

            if expected_count > 0 and len(captured_urls) >= expected_count:
                if diagnostics is not None:
                    diagnostics.append(
                        f"Playwright GraphQL lengkap: expected_dots={expected_count}, GraphQL={len(captured_urls)}"
                    )
                return captured_urls

            max_steps = max(expected_count + 4, 30)
            stagnant_clicks = 0
            for _ in range(max_steps):
                if expected_count > 0 and len(slides_by_x) >= expected_count:
                    break
                _dismiss_dialog(page)
                next_btn = _find_next_btn(page)
                if next_btn is None:
                    break

                prev_count = len(slides_by_x)
                clicked = False
                click_errors: list[str] = []

                try:
                    next_btn.click(timeout=2500)
                    clicked = True
                except Exception as exc:
                    click_errors.append(f"click: {type(exc).__name__}")

                if not clicked:
                    _dismiss_dialog(page)
                    try:
                        next_btn.click(timeout=2000, force=True)
                        clicked = True
                    except Exception as exc:
                        click_errors.append(f"force: {type(exc).__name__}")

                if not clicked:
                    try:
                        next_btn.evaluate("el => el.click()")
                        clicked = True
                    except Exception as exc:
                        click_errors.append(f"js: {type(exc).__name__}")

                if not clicked:
                    if diagnostics is not None:
                        diagnostics.append(
                            f"Playwright gagal klik Next ({', '.join(click_errors)}) pada {prev_count} slide"
                        )
                    break

                for _ in range(6):
                    page.wait_for_timeout(250)
                    _collect_dom_slides()
                    if len(slides_by_x) > prev_count:
                        break

                if len(slides_by_x) > prev_count:
                    stagnant_clicks = 0
                else:
                    stagnant_clicks += 1
                    if stagnant_clicks >= 3:
                        break

            # Direct ?img_index=k fallback if virtualized Next clicking missed any slides
            if expected_count > 0 and len(slides_by_x) < expected_count:
                jump_indices = list(range(3, expected_count + 1, 2))
                if expected_count not in jump_indices:
                    jump_indices.append(expected_count)
                for idx in jump_indices:
                    if len(slides_by_x) >= expected_count:
                        break
                    try:
                        page.goto(
                            f"https://www.instagram.com/p/{shortcode}/?img_index={idx}",
                            wait_until="domcontentloaded",
                            timeout=20000,
                        )
                        try:
                            page.wait_for_selector('main ul li[style*="translateX"] img', timeout=8000)
                        except Exception:
                            pass
                        _dismiss_dialog(page)
                        _collect_dom_slides()
                    except Exception:
                        pass
                if diagnostics is not None:
                    diagnostics.append(
                        f"Playwright fallback ?img_index selesai: terkumpul {len(slides_by_x)}/{expected_count} slide"
                    )

            dom_urls = _sort_dom_carousel_slides(list(slides_by_x.items()))
            result = dom_urls if len(dom_urls) >= len(captured_urls) else captured_urls
            if diagnostics is not None:
                title = ""
                try:
                    title = page.title()
                except Exception:
                    pass
                diagnostics.append(
                    f"Playwright selesai: url={page.url[:80]}, title='{title[:40]}', "
                    f"expected_dots={expected_count}, GraphQL={len(captured_urls)}, DOM={len(dom_urls)}"
                )
            return result
        finally:
            browser.close()


def extract_instagram_carousel(
    monthly_ig_url: str,
    *,
    manual_slide_urls: list[str] | None = None,
    manual_slide_images: list[tuple[str, bytes, str]] | None = None,
    http_get: Callable[..., Any] | None = None,
    playwright_fetcher: Callable[[str], list[str]] | None = None,
) -> list[CarouselSlide]:
    """Extract ordered carousel slides (index 1 = monthly cover, 2..N = winner slides)."""
    shortcode = parse_instagram_shortcode(monthly_ig_url)

    # Manual uploaded slide images override
    if manual_slide_images:
        slides: list[CarouselSlide] = []
        for idx, (label, data, mime_type) in enumerate(manual_slide_images, start=1):
            slides.append(
                CarouselSlide(
                    index=idx,
                    ig_url=build_slide_ig_url(shortcode, idx),
                    photo_url=label,
                    image_bytes=data,
                    mime_type=mime_type or "image/jpeg",
                )
            )
        return slides

    # Manual slide image URLs override
    clean_manual = [u.strip() for u in (manual_slide_urls or []) if u and u.strip()]
    if clean_manual:
        return [
            CarouselSlide(index=idx, ig_url=build_slide_ig_url(shortcode, idx), photo_url=url)
            for idx, url in enumerate(clean_manual, start=1)
        ]

    urls: list[str] = []
    diagnostics: list[str] = []

    # In live usage (no injected mocks), prefer Playwright because Instagram serves a JS-only SPA shell over HTTP.
    if http_get is None and playwright_fetcher is None and is_playwright_available():
        try:
            pw_urls = _scrape_via_playwright(shortcode, diagnostics=diagnostics)
            if len(pw_urls) >= 2:
                return [
                    CarouselSlide(index=idx, ig_url=build_slide_ig_url(shortcode, idx), photo_url=url)
                    for idx, url in enumerate(pw_urls, start=1)
                ]
            urls = pw_urls
        except Exception as exc:
            diagnostics.append(f"Playwright: error ({type(exc).__name__}: {exc})")

        http_urls, http_diagnostics = _scrape_via_http(shortcode, requests.get)
        diagnostics.extend(http_diagnostics)
        if len(http_urls) > len(urls):
            urls = http_urls
    else:
        getter = http_get or requests.get
        urls, http_diagnostics = _scrape_via_http(shortcode, getter)
        diagnostics.extend(http_diagnostics)

        # If HTTP yielded fewer than 2 slides (possibly virtualized/blocked), try Playwright fallback
        if len(urls) < 2:
            if playwright_fetcher is not None:
                try:
                    pw_urls = playwright_fetcher(shortcode)
                    diagnostics.append(f"Playwright: {len(pw_urls)} slide")
                    if len(pw_urls) > len(urls):
                        urls = pw_urls
                except Exception as exc:
                    diagnostics.append(f"Playwright: error ({type(exc).__name__}: {exc})")
            elif is_playwright_available():
                try:
                    pw_urls = _scrape_via_playwright(shortcode, diagnostics=diagnostics)
                    if len(pw_urls) > len(urls):
                        urls = pw_urls
                except Exception as exc:
                    diagnostics.append(f"Playwright: error ({type(exc).__name__}: {exc})")
            else:
                diagnostics.append(
                    "Playwright: tidak terinstal (opsional: pip install playwright)"
                )

    if not urls:
        raise InstagramScrapeError(
            "Gagal mengambil gambar carousel dari Instagram.",
            diagnostics=diagnostics,
        )

    if len(urls) == 1:
        raise InstagramScrapeError(
            "Hanya 1 gambar (cover) yang berhasil diambil dari Instagram; slide pemenang (img_index=2..N) tidak terbaca.",
            diagnostics=diagnostics,
        )

    return [
        CarouselSlide(index=idx, ig_url=build_slide_ig_url(shortcode, idx), photo_url=url)
        for idx, url in enumerate(urls, start=1)
    ]


def download_slide_image(url: str, *, http_get: Callable[..., Any] | None = None) -> tuple[bytes, str]:
    """Download a slide image and return ``(bytes, mime_type)``."""
    getter = http_get or requests.get
    resp = getter(url, headers={"User-Agent": USER_AGENT}, timeout=20)
    resp.raise_for_status()
    raw_ct = resp.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
    if not raw_ct.startswith("image/"):
        guessed, _ = mimetypes.guess_type(Path(unquote(urlparse(url).path)).name)
        raw_ct = guessed or "image/jpeg"
    if raw_ct == "image/jpg":
        raw_ct = "image/jpeg"
    return resp.content, raw_ct


def _tokens(text: str) -> set[str]:
    return {t for t in TOKEN_RE.findall(text.lower()) if len(t) >= 2}


def rank_trusted_candidates(
    slide_title: str,
    detected_names: list[str],
    records: list[TrustedRecord],
    top_k: int = 8,
) -> list[TrustedRecord]:
    """Rank trusted Excel rows most likely matching the poster's title and detected students."""
    if not records:
        return []

    title_low = _collapse_ws(slide_title).lower()
    title_toks = _tokens(title_low)
    name_toks_list = [_tokens(n) for n in detected_names if _collapse_ws(n)]

    scored: list[tuple[float, TrustedRecord]] = []
    for rec in records:
        ach_low = rec.achievement.lower()
        ach_toks = _tokens(ach_low)
        stu_low = rec.students_text.lower()
        stu_toks = _tokens(stu_low)

        score = 0.0
        if title_toks and ach_toks:
            overlap = len(title_toks & ach_toks) / max(len(title_toks), 1)
            seq = difflib.SequenceMatcher(None, title_low[:120], ach_low[:120]).ratio()
            score += overlap * 4.0 + seq * 2.5

        if name_toks_list:
            matched_students = 0
            for n_toks in name_toks_list:
                if not n_toks:
                    continue
                hit = len(n_toks & stu_toks) / len(n_toks)
                if hit >= 0.5:
                    matched_students += hit
            score += (matched_students / len(name_toks_list)) * 6.0

        if score > 0.25:
            scored.append((score, rec))

    scored.sort(key=lambda item: item[0], reverse=True)
    return [rec for _, rec in scored[:top_k]]


def _parse_json_response_text(text: str) -> dict[str, Any]:
    cleaned = (text or "").strip()
    fence = CODE_FENCE_RE.match(cleaned)
    if fence:
        cleaned = fence.group(1).strip()
    parsed = json.loads(cleaned)
    if not isinstance(parsed, dict):
        raise ValueError("Respons JSON Gemini bukan objek.")
    return parsed


def call_gemini_json(
    config: GeminiConfig,
    parts: list[dict[str, Any]],
    *,
    http_post: Callable[..., Any] | None = None,
) -> dict[str, Any]:
    """Call Gemini REST ``generateContent`` expecting a JSON object response."""
    if not config.is_configured:
        raise ValueError("GEMINI_API_KEY belum diisi di file .env.")

    poster = http_post or requests.post
    endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/{config.model}:generateContent"
    payload = {
        "contents": [{"parts": parts}],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json",
        },
    }
    resp = poster(
        endpoint,
        params={"key": config.api_key},
        json=payload,
        timeout=60,
    )
    if resp.status_code >= 400:
        raise RuntimeError(f"Gemini API error ({resp.status_code}): {resp.text[:300]}")

    data = resp.json()
    candidates = data.get("candidates") or []
    if not candidates:
        raise RuntimeError("Gemini API tidak mengembalikan respons kandidat.")
    resp_parts = (candidates[0].get("content") or {}).get("parts") or []
    text = "".join(str(p.get("text", "")) for p in resp_parts if isinstance(p, dict))
    return _parse_json_response_text(text)


def _vision_extract_prompt() -> str:
    return (
        "Anda adalah asisten ekstraksi data poster prestasi mahasiswa Universitas Ciputra.\n"
        "Baca gambar poster ini dengan teliti, lalu kembalikan JSON dengan skema PERSIS:\n"
        "{\n"
        '  "detection_ok": true,\n'
        '  "failure_reason": "",\n'
        '  "partial_warning": "",\n'
        '  "achievement_title": "string judul lengkap prestasi + nama acara yang tertulis di poster",\n'
        '  "students": [\n'
        '    {"name": "Nama Lengkap Mahasiswa", "program_raw": "Prodi tertulis", "year_raw": "2024"}\n'
        "  ]\n"
        "}\n"
        "Aturan penting:\n"
        "1. HANYA masukkan MAHASISWA/PEMENANG yang namanya TERTULIS sebagai teks di poster. JANGAN masukkan Dosen Pembimbing, Pembina, Pelatih, Coach, atau nama juri.\n"
        "2. Jika satu poster menampilkan banyak mahasiswa (misal 3, 5, atau 10 nama tertulis), masukkan SEMUANYA ke array students.\n"
        "3. Jika jumlah orang di foto lebih banyak daripada nama mahasiswa yang tertulis di poster (misal foto berisi 5 orang tetapi hanya 3 nama tertulis), TETAP set detection_ok=true, masukkan semua nama mahasiswa yang tertulis ke array students, abaikan orang lain yang tidak tercantum namanya, dan tulis catatan singkat di partial_warning (contoh: 'Foto menampilkan 5 orang, hanya 3 nama tercantum di poster').\n"
        "4. Set detection_ok=false HANYA jika TIDAK ADA SATU PUN nama mahasiswa yang bisa dibaca ATAU judul prestasi tidak ditemukan sama sekali di gambar, lalu tulis alasannya di failure_reason.\n"
        "5. Kembalikan JSON valid saja tanpa teks tambahan."
    )


def _matching_prompt(
    slide_title: str,
    detected_students: list[dict[str, Any]],
    candidates: list[TrustedRecord],
) -> str:
    candidate_blocks = []
    for rec in candidates:
        candidate_blocks.append(
            f"[ROW {rec.row_number}]\n"
            f"ACHIEVEMENT (Prestasi + Nama Acara): {rec.achievement}\n"
            f"NAMA MAHASISWA:\n{rec.students_text[:2500]}"
        )
    return (
        "Cocokkan mahasiswa yang terdeteksi dari poster dengan data Excel sumber terpercaya di bawah ini.\n\n"
        f"Judul di poster: {slide_title}\n"
        f"Mahasiswa terdeteksi di poster (JSON):\n{json.dumps(detected_students, ensure_ascii=False)}\n\n"
        "Kandidat baris dari Excel sumber terpercaya:\n"
        + "\n\n---\n\n".join(candidate_blocks)
        + "\n\n"
        + _PRODI_GUIDE_TEXT
        + "\n\n"
        "Kembalikan JSON dengan skema PERSIS:\n"
        "{\n"
        '  "results": [\n'
        "    {\n"
        '      "detected_name": "nama dari poster",\n'
        '      "matched": true,\n'
        '      "source_row": 90,\n'
        '      "winner_name": "nama lengkap persis sesuai Excel sumber jika matched=true, atau nama dari poster jika false",\n'
        '      "prodi_raw": "prodi dari Excel sumber jika matched=true, atau dari poster jika false",\n'
        '      "year_raw": "tahun angkatan 4 digit",\n'
        '      "achievement": "kosongkan atau isi judul dari poster bila unmatched"\n'
        "    }\n"
        "  ]\n"
        "}\n"
        "Aturan:\n"
        "1. Kembalikan tepat 1 objek untuk setiap mahasiswa di daftar 'Mahasiswa terdeteksi di poster'.\n"
        "2. Cocokkan nama secara toleran terhadap perbedaan ejaan kecil/spasi/huruf besar-kecil, tetapi pastikan prestasinya relevan dengan kandidat ROW.\n"
        "3. Jika mahasiswa TIDAK ditemukan pada kandidat ROW mana pun, set matched=false dan source_row=null.\n"
        "4. JANGAN memasukkan Dosen Pembimbing, Pembina, atau Pelatih."
    )


def analyze_and_match_slide(
    slide: CarouselSlide,
    monthly_slide: CarouselSlide,
    records: list[TrustedRecord],
    config: GeminiConfig,
    *,
    image_downloader: Callable[[str], tuple[bytes, str]] | None = None,
    gemini_caller: Callable[[GeminiConfig, list[dict[str, Any]]], dict[str, Any]] | None = None,
) -> list[GeneratedRow]:
    """Run Gemini Vision extraction + trusted Excel matching for a single winner slide."""
    downloader = image_downloader or download_slide_image
    caller = gemini_caller or call_gemini_json

    try:
        if slide.image_bytes is not None:
            img_bytes, mime_type = slide.image_bytes, slide.mime_type or "image/jpeg"
        else:
            img_bytes, mime_type = downloader(slide.photo_url)
    except Exception as exc:
        return [
            GeneratedRow(
                slide_index=slide.index,
                winner_ig_url=slide.ig_url,
                winner_photo_url=slide.photo_url,
                winner_name="",
                student_program="",
                achievement="",
                monthly_ig_url=monthly_slide.ig_url,
                monthly_photo_url=monthly_slide.photo_url,
                status="failed",
                warning=f"FAILED: Gagal mengunduh gambar slide ({exc})",
            )
        ]

    # Pass 1: Vision OCR & detection
    b64_img = base64.b64encode(img_bytes).decode("ascii")
    try:
        vision_data = caller(
            config,
            [
                {"text": _vision_extract_prompt()},
                {"inlineData": {"mimeType": mime_type, "data": b64_img}},
            ],
        )
    except Exception as exc:
        return [
            GeneratedRow(
                slide_index=slide.index,
                winner_ig_url=slide.ig_url,
                winner_photo_url=slide.photo_url,
                winner_name="",
                student_program="",
                achievement="",
                monthly_ig_url=monthly_slide.ig_url,
                monthly_photo_url=monthly_slide.photo_url,
                status="failed",
                warning=f"FAILED: Gagal memproses gambar dengan Gemini ({exc})",
            )
        ]

    detection_ok = bool(vision_data.get("detection_ok", False))
    failure_reason = _collapse_ws(vision_data.get("failure_reason", ""))
    partial_warning = _collapse_ws(vision_data.get("partial_warning", ""))
    slide_title = _collapse_ws(vision_data.get("achievement_title", ""))
    raw_students = vision_data.get("students") if isinstance(vision_data.get("students"), list) else []
    detected_students = [
        {
            "name": _collapse_ws(s.get("name", "")),
            "program_raw": _collapse_ws(s.get("program_raw", "")),
            "year_raw": _collapse_ws(s.get("year_raw", "")),
        }
        for s in raw_students
        if isinstance(s, dict) and _collapse_ws(s.get("name", ""))
    ]

    if not slide_title or not detected_students:
        reason = failure_reason or (
            "Judul prestasi tidak terdeteksi" if not slide_title else "Nama mahasiswa tidak terdeteksi"
        )
        return [
            GeneratedRow(
                slide_index=slide.index,
                winner_ig_url=slide.ig_url,
                winner_photo_url=slide.photo_url,
                winner_name="",
                student_program="",
                achievement=slide_title,
                monthly_ig_url=monthly_slide.ig_url,
                monthly_photo_url=monthly_slide.photo_url,
                status="failed",
                warning=f"FAILED: {reason}",
            )
        ]

    # If Gemini flagged detection_ok=false (e.g. photo has more people than listed names)
    # but still returned a title and written student names, proceed and emit orange WARNING.
    if not detection_ok and not partial_warning and failure_reason:
        partial_warning = failure_reason

    def _compose_warning(base_warning: str) -> str:
        if base_warning and partial_warning:
            return f"{base_warning}; {partial_warning}"
        if base_warning:
            return base_warning
        if partial_warning:
            if partial_warning.upper().startswith("WARNING:"):
                return partial_warning
            return f"WARNING: {partial_warning}"
        return ""

    # Pass 2: Match detected students & title against trusted Excel candidates
    detected_names = [s["name"] for s in detected_students]
    candidates = rank_trusted_candidates(slide_title, detected_names, records)
    by_row = {rec.row_number: rec for rec in candidates}

    if not candidates:
        return [
            GeneratedRow(
                slide_index=slide.index,
                winner_ig_url=slide.ig_url,
                winner_photo_url=slide.photo_url,
                winner_name=s["name"],
                student_program=normalize_student_program(s["program_raw"], s["year_raw"]),
                achievement=slide_title,
                monthly_ig_url=monthly_slide.ig_url,
                monthly_photo_url=monthly_slide.photo_url,
                status="warning",
                warning=_compose_warning(WARNING_NOT_IN_EXCEL),
            )
            for s in detected_students
        ]

    try:
        match_data = caller(
            config,
            [{"text": _matching_prompt(slide_title, detected_students, candidates)}],
        )
        match_results = match_data.get("results") if isinstance(match_data.get("results"), list) else []
    except Exception:
        match_results = []

    if not match_results:
        return [
            GeneratedRow(
                slide_index=slide.index,
                winner_ig_url=slide.ig_url,
                winner_photo_url=slide.photo_url,
                winner_name=s["name"],
                student_program=normalize_student_program(s["program_raw"], s["year_raw"]),
                achievement=slide_title,
                monthly_ig_url=monthly_slide.ig_url,
                monthly_photo_url=monthly_slide.photo_url,
                status="warning",
                warning=_compose_warning(WARNING_NOT_IN_EXCEL),
            )
            for s in detected_students
        ]

    rows: list[GeneratedRow] = []
    for item in match_results:
        if not isinstance(item, dict):
            continue
        matched = bool(item.get("matched", False))
        src_row_raw = item.get("source_row")
        try:
            src_row = int(src_row_raw) if src_row_raw is not None else None
        except (TypeError, ValueError):
            src_row = None

        winner_name = _collapse_ws(item.get("winner_name") or item.get("detected_name") or "")
        program = normalize_student_program(
            str(item.get("prodi_raw", "")),
            str(item.get("year_raw", "")),
        )

        if matched and src_row is not None and src_row in by_row:
            trusted_rec = by_row[src_row]
            rows.append(
                GeneratedRow(
                    slide_index=slide.index,
                    winner_ig_url=slide.ig_url,
                    winner_photo_url=slide.photo_url,
                    winner_name=winner_name,
                    student_program=program,
                    achievement=trusted_rec.achievement,
                    monthly_ig_url=monthly_slide.ig_url,
                    monthly_photo_url=monthly_slide.photo_url,
                    status="warning" if partial_warning else "ok",
                    warning=_compose_warning(""),
                    source_excel_row=src_row,
                )
            )
        else:
            rows.append(
                GeneratedRow(
                    slide_index=slide.index,
                    winner_ig_url=slide.ig_url,
                    winner_photo_url=slide.photo_url,
                    winner_name=winner_name,
                    student_program=program,
                    achievement=slide_title or _collapse_ws(item.get("achievement", "")),
                    monthly_ig_url=monthly_slide.ig_url,
                    monthly_photo_url=monthly_slide.photo_url,
                    status="warning",
                    warning=_compose_warning(WARNING_NOT_IN_EXCEL),
                    source_excel_row=None,
                )
            )

    if not rows:
        return [
            GeneratedRow(
                slide_index=slide.index,
                winner_ig_url=slide.ig_url,
                winner_photo_url=slide.photo_url,
                winner_name="",
                student_program="",
                achievement=slide_title,
                monthly_ig_url=monthly_slide.ig_url,
                monthly_photo_url=monthly_slide.photo_url,
                status="failed",
                warning="FAILED: Tidak ada hasil pencocokan mahasiswa dari Gemini",
            )
        ]

    return rows


def run_generate_excel_pipeline(
    monthly_ig_url: str,
    trusted_records: list[TrustedRecord],
    gemini_config: GeminiConfig,
    *,
    manual_slide_urls: list[str] | None = None,
    manual_slide_images: list[tuple[str, bytes, str]] | None = None,
    on_progress: Callable[[int, int, str, list[dict[str, Any]]], None] | None = None,
    carousel_extractor: Callable[..., list[CarouselSlide]] | None = None,
    image_downloader: Callable[[str], tuple[bytes, str]] | None = None,
    gemini_caller: Callable[[GeminiConfig, list[dict[str, Any]]], dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Run the full carousel -> Gemini Vision -> trusted Excel matching pipeline."""
    if not gemini_config.is_configured:
        raise ValueError("GEMINI_API_KEY belum diisi di file .env.")

    extractor = carousel_extractor or extract_instagram_carousel
    slides = extractor(
        monthly_ig_url,
        manual_slide_urls=manual_slide_urls,
        manual_slide_images=manual_slide_images,
    )
    if not slides:
        raise InstagramScrapeError("Tidak ada slide gambar ditemukan pada postingan tersebut.")

    monthly_slide = slides[0]
    winner_slides = slides[1:]
    all_rows: list[dict[str, Any]] = []
    total_winner_slides = len(winner_slides)

    for pos, slide in enumerate(winner_slides, start=1):
        slide_rows = analyze_and_match_slide(
            slide,
            monthly_slide,
            trusted_records,
            gemini_config,
            image_downloader=image_downloader,
            gemini_caller=gemini_caller,
        )
        serialized = [r.to_dict() for r in slide_rows]
        all_rows.extend(serialized)
        if on_progress is not None:
            on_progress(pos, total_winner_slides, slide.ig_url, serialized)

    summary = {
        "total": len(all_rows),
        "ok": sum(1 for r in all_rows if r["status"] == "ok"),
        "warning": sum(1 for r in all_rows if r["status"] == "warning"),
        "failed": sum(1 for r in all_rows if r["status"] == "failed"),
        "slides_count": len(slides),
    }
    return {
        "monthly_ig_url": monthly_slide.ig_url,
        "monthly_photo_url": monthly_slide.photo_url,
        "slides": [
            {"index": s.index, "ig_url": s.ig_url, "photo_url": s.photo_url}
            for s in slides
        ],
        "rows": all_rows,
        "summary": summary,
    }


def build_generated_excel_bytes(rows: list[dict[str, Any]]) -> bytes:
    """Build the 10-column Postic Excel workbook with styled WARNING column on the far right."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Recipients"

    header_fill = PatternFill(start_color="EEF2F7", end_color="EEF2F7", fill_type="solid")
    header_font = Font(bold=True, color="1E293B")
    header_alignment = Alignment(vertical="center")

    warn_fill = PatternFill(start_color="FFEDD5", end_color="FFEDD5", fill_type="solid")
    warn_font = Font(bold=True, color="9A3412")

    fail_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fail_font = Font(bold=True, color="991B1B")

    ws.append(OUTPUT_COLUMNS)
    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(OUTPUT_COLUMNS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment

    warn_col_idx = len(OUTPUT_COLUMNS)

    for row_idx, item in enumerate(rows, start=2):
        warning_text = str(item.get("WARNING", "") or "").strip()
        status = str(item.get("status", "") or "").strip().lower()

        values = [
            "",  # email intentionally left empty
            str(item.get("WINNER_IG_URL", "") or ""),
            str(item.get("WINNER_PHOTO_URL", "") or ""),
            "",  # PARENT_NAME intentionally left empty
            str(item.get("WINNER_NAME", "") or ""),
            str(item.get("STUDENT_PROGRAM", "") or ""),
            str(item.get("ACHIEVEMENT", "") or ""),
            str(item.get("MONTHLY_IG_URL", "") or ""),
            str(item.get("MONTHLY_PHOTO_URL", "") or ""),
            warning_text,
        ]
        ws.append(values)

        w_cell = ws.cell(row=row_idx, column=warn_col_idx)
        if status == "failed" or warning_text.upper().startswith("FAILED"):
            w_cell.fill = fail_fill
            w_cell.font = fail_font
        elif status == "warning" or warning_text.upper().startswith("WARNING"):
            w_cell.fill = warn_fill
            w_cell.font = warn_font

    ws.freeze_panes = "A2"
    for col_idx, header in enumerate(OUTPUT_COLUMNS, start=1):
        max_len = len(header)
        for row_idx in range(2, ws.max_row + 1):
            val = str(ws.cell(row=row_idx, column=col_idx).value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 16), 52)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
