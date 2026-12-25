"""ZIP tools ported from the インサイトスライド branch (local use only; main.py mounts them when ZIP_TOOLS_ENABLED=1).

- Shared付きスライド (/pdf-slide-tool): each PDF page becomes one slide ZIP (css/style.css, images/bg.jpg,
  index.html, js/script.js, poster.png, thumb.png) named "<Presentation ID>_<page>.zip".
- PDFスライド (/pdf-document-zip-tool): each PDF becomes one ZIP of pdf.pdf, poster.png and thumb.png.
- フォルダZIP生成 (/folder-zip-tool): each dropped folder becomes one ZIP, with or without the folder itself
  (a "*-thumb.jpg" inside means the folder is kept, otherwise only its contents are zipped).
- Shared付き動画スライド (/video-slide-tool, added locally; not in the branch): each MP4 is put in as video/movie01.mp4 untouched,
  and the frame picked in the browser becomes images/movie01-poster.png, poster.png and thumb.png.
"""
from __future__ import annotations

import asyncio
import io
import json
import logging
import os
import posixpath
import re
import shutil
import time
import uuid
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, BinaryIO, List
from urllib.parse import quote

import fitz
from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from PIL import Image, ImageOps

logger = logging.getLogger(__name__)

TEMPLATE_DIR = Path(__file__).resolve().parent / "fragment_slide_template"
BG_SIZE = (2048, 1125)
POSTER_SIZE = (1024, 768)
THUMB_SIZE = (200, 150)
JPEG_QUALITY = int(os.getenv("FRAGMENT_SLIDE_JPEG_QUALITY", "90"))
MAX_PAGES = max(1, int(os.getenv("FRAGMENT_SLIDE_MAX_PAGES", "300")))
MAX_PDF_BYTES = max(1, int(os.getenv("FRAGMENT_SLIDE_MAX_PDF_BYTES", str(250 * 1024 * 1024))))
MAX_BATCH_FILES = max(1, int(os.getenv("FRAGMENT_SLIDE_MAX_BATCH_FILES", "20")))
MAX_BATCH_PAGES = max(1, int(os.getenv("FRAGMENT_SLIDE_MAX_BATCH_PAGES", "1000")))
RESULT_TTL_SEC = max(3600, int(os.getenv("FRAGMENT_SLIDE_RESULT_TTL_SEC", str(24 * 60 * 60))))
# The multipart parser stops at 1000 files per request anyway.
FOLDER_ZIP_MAX_FILES = max(1, int(os.getenv("FOLDER_ZIP_MAX_FILES", "3000")))
FOLDER_ZIP_MAX_TOTAL_BYTES = max(1, int(os.getenv("FOLDER_ZIP_MAX_TOTAL_BYTES", str(1024 * 1024 * 1024))))
FOLDER_ZIP_MODES = {"auto", "include_root", "contents_only"}
VIDEO_TEMPLATE_DIR = Path(__file__).resolve().parent / "fragment_video_template"
VIDEO_TEMPLATE_FILES = ("css/style.css", "images/icon_play.svg", "index.html", "js/script.js")
VIDEO_POSTER_MAX_WIDTH = 2048
VIDEO_MAX_BYTES = max(1, int(os.getenv("VIDEO_SLIDE_MAX_VIDEO_BYTES", str(2 * 1024 * 1024 * 1024))))
VIDEO_MAX_SLIDE_NUMBER = 999


def normalize_space(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").replace("\u3000", " ")).strip()


def safe_presentation_id(value: str) -> str:
    raw = re.sub(r"\.zip$", "", normalize_space(value), flags=re.IGNORECASE)
    safe = re.sub(r"[^A-Za-z0-9._-]+", "_", raw).strip("._-")
    if not safe:
        raise ValueError("Presentation IDを入力してください。")
    return safe


def template_files() -> dict[str, bytes]:
    paths = {
        "css/style.css": TEMPLATE_DIR / "css" / "style.css",
        "index.html": TEMPLATE_DIR / "index.html",
        "js/script.js": TEMPLATE_DIR / "js" / "script.js",
    }
    missing = [str(path) for path in paths.values() if not path.exists()]
    if missing:
        raise RuntimeError(f"Fragment ZIPテンプレートが見つかりません: {', '.join(missing)}")
    return {arcname: path.read_bytes().removesuffix(b"\n") for arcname, path in paths.items()}


def image_bytes(image: Image.Image, *, image_format: str, **save_options) -> bytes:
    output = io.BytesIO()
    image.save(output, format=image_format, **save_options)
    return output.getvalue()


def poster_and_thumb(image: Image.Image) -> tuple[bytes, bytes]:
    """poster.png (the image fitted into 1024x768 on black) and thumb.png (that poster at 200x150)."""
    poster = Image.new("RGB", POSTER_SIZE, "black")
    fitted = ImageOps.contain(image, POSTER_SIZE, Image.Resampling.LANCZOS)
    poster.paste(fitted, ((POSTER_SIZE[0] - fitted.width) // 2, (POSTER_SIZE[1] - fitted.height) // 2))
    thumb = poster.resize(THUMB_SIZE, Image.Resampling.LANCZOS)
    return image_bytes(poster, image_format="PNG", optimize=True), image_bytes(thumb, image_format="PNG", optimize=True)


def extract_page_title(page, page_number: int) -> str:
    lines: list[dict[str, Any]] = []
    for block in page.get_text("dict").get("blocks", []):
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            text = normalize_space("".join(str(span.get("text") or "") for span in spans))
            if not text or not spans:
                continue
            bbox = line.get("bbox") or (0, 0, 0, 0)
            lines.append(
                {
                    "text": text,
                    "bbox": tuple(float(value) for value in bbox),
                    "size": max(float(span.get("size") or 0) for span in spans),
                }
            )

    if not lines:
        return ""

    if page_number == 1:
        return "表紙"

    centered_large_lines = [
        line
        for line in lines
        if line["size"] >= 32
        and page.rect.height * 0.2 <= (line["bbox"][1] + line["bbox"][3]) / 2 <= page.rect.height * 0.75
        and line["bbox"][0] <= page.rect.width * 0.75
        and line["bbox"][2] >= page.rect.width * 0.25
    ]
    if centered_large_lines:
        max_centered_size = max(line["size"] for line in centered_large_lines)
        title_lines = sorted(
            (line for line in centered_large_lines if line["size"] >= max_centered_size - 0.5),
            key=lambda line: (line["bbox"][1], line["bbox"][0]),
        )
        return " ".join(dict.fromkeys(line["text"] for line in title_lines))

    top_lines = [
        line
        for line in lines
        if line["bbox"][1] <= page.rect.height * 0.16
        and line["bbox"][0] <= page.rect.width * 0.82
    ]
    title_pool = top_lines or lines
    max_size = max(line["size"] for line in title_pool)
    title_size_threshold = max(16, max_size * 0.68)
    main_title_top = min(
        line["bbox"][1]
        for line in title_pool
        if line["size"] >= max_size - 0.5
    )
    title_lines = sorted(
        (
            line
            for line in title_pool
            if line["size"] >= max_size - 0.5
            or (
                line["size"] >= title_size_threshold
                and line["bbox"][1] <= main_title_top
            )
        ),
        key=lambda line: (line["bbox"][1], line["bbox"][0]),
    )

    # A slightly smaller line touching the title from below, e.g. "（データカットオフ日：2024年2月23日）",
    # belongs to it; the lead text ("◼...") starts after a gap.
    title_bottom = max(line["bbox"][3] for line in title_lines)
    for line in sorted(title_pool, key=lambda line: line["bbox"][1]):
        if line in title_lines or line["bbox"][1] <= main_title_top or line["size"] < title_size_threshold:
            continue
        if line["bbox"][1] - title_bottom > line["size"] * 0.25 or line["text"][:1] in "◼■□●・•":
            break
        title_lines.append(line)
        title_bottom = max(title_bottom, line["bbox"][3])
    return " ".join(dict.fromkeys(line["text"] for line in title_lines))


def extract_titles(pdf_bytes: bytes) -> list[dict[str, Any]]:
    document = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        page_count = document.page_count
        if page_count < 1:
            raise ValueError("PDFにページがありません。")
        if page_count > MAX_PAGES:
            raise ValueError(f"PDFは最大{MAX_PAGES}ページまでです。")
        return [
            {"page": index + 1, "title": extract_page_title(document[index], index + 1)}
            for index in range(page_count)
        ]
    finally:
        document.close()


def render_page(page) -> tuple[bytes, bytes, bytes]:
    width, height = BG_SIZE
    rect = page.rect
    if not rect.width or not rect.height:
        raise RuntimeError("PDFページサイズを取得できません。")

    pix = page.get_pixmap(
        matrix=fitz.Matrix(width / rect.width, height / rect.height),
        colorspace=fitz.csRGB,
        alpha=False,
    )
    bg = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    if bg.size != BG_SIZE:
        bg = bg.resize(BG_SIZE, Image.Resampling.LANCZOS)

    bg_bytes = image_bytes(
        bg,
        image_format="JPEG",
        quality=JPEG_QUALITY,
        optimize=True,
        subsampling=0,
        dpi=(150, 150),
    )

    return (bg_bytes, *poster_and_thumb(bg))


def slide_zip_bytes(*, templates: dict[str, bytes], bg: bytes, poster: bytes, thumb: bytes) -> bytes:
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("css/", b"")
        archive.writestr("css/style.css", templates["css/style.css"])
        archive.writestr("images/", b"")
        archive.writestr("images/bg.jpg", bg)
        archive.writestr("index.html", templates["index.html"])
        archive.writestr("js/", b"")
        archive.writestr("js/script.js", templates["js/script.js"])
        archive.writestr("poster.png", poster)
        archive.writestr("thumb.png", thumb)
    return output.getvalue()


def result_url(tool: str, session_id: str, filename: str) -> str:
    return f"/{tool}/results/{session_id}/{quote(filename)}?download=1"


def cleanup_old_results(output_dir: Path) -> None:
    cutoff = time.time() - RESULT_TTL_SEC
    for path in output_dir.iterdir():
        try:
            if path.is_dir() and path.stat().st_mtime < cutoff:
                shutil.rmtree(path)
        except Exception:
            logger.warning("Failed to clean ZIP tool result: %s", path, exc_info=True)


def new_result_dir(output_dir: Path) -> tuple[str, Path]:
    cleanup_old_results(output_dir)
    session_id = uuid.uuid4().hex
    result_dir = output_dir / session_id
    result_dir.mkdir(parents=True, exist_ok=False)
    return session_id, result_dir


def reject_duplicates(names: list[str], message: str) -> None:
    counts = Counter(name.casefold() for name in names)
    duplicates = sorted({name for name in names if counts[name.casefold()] > 1})
    if duplicates:
        raise ValueError(f"{message}: {', '.join(duplicates)}")


def generate_batch_artifacts(output_dir: Path, items: list[tuple[bytes, str]]) -> dict[str, Any]:
    if not items:
        raise ValueError("PDFを1件以上アップロードしてください。")
    if len(items) > MAX_BATCH_FILES:
        raise ValueError(f"PDFは一度に最大{MAX_BATCH_FILES}件までです。")

    safe_ids = [safe_presentation_id(presentation_id) for _, presentation_id in items]
    reject_duplicates(safe_ids, "Presentation IDが重複しています")

    templates = template_files()
    documents = []
    try:
        for pdf_bytes, _ in items:
            documents.append(fitz.open(stream=pdf_bytes, filetype="pdf"))

        page_counts = [document.page_count for document in documents]
        for index, page_count in enumerate(page_counts):
            if page_count < 1:
                raise ValueError(f"{index + 1}件目のPDFにページがありません。")
            if page_count > MAX_PAGES:
                raise ValueError(f"PDFは1件あたり最大{MAX_PAGES}ページまでです。")

        total_pages = sum(page_counts)
        if total_pages > MAX_BATCH_PAGES:
            raise ValueError(f"一度に生成できる合計ページ数は最大{MAX_BATCH_PAGES}ページまでです。")

        session_id, result_dir = new_result_dir(output_dir)
        batch_filename = "presentation-slide-packages.zip"
        batch_path = result_dir / batch_filename
        individual_paths = {safe_id: result_dir / f"{safe_id}.zip" for safe_id in safe_ids}

        try:
            with zipfile.ZipFile(batch_path, "w", compression=zipfile.ZIP_STORED) as batch_bundle:
                for document, safe_id, page_count in zip(documents, safe_ids, page_counts):
                    digits = max(3, len(str(page_count)))
                    with zipfile.ZipFile(individual_paths[safe_id], "w", compression=zipfile.ZIP_STORED) as individual:
                        for index in range(page_count):
                            bg, poster, thumb = render_page(document[index])
                            slide_zip = slide_zip_bytes(templates=templates, bg=bg, poster=poster, thumb=thumb)
                            slide_name = f"{safe_id}_{index + 1:0{digits}d}.zip"
                            individual.writestr(slide_name, slide_zip)
                            batch_bundle.writestr(f"{safe_id}/{slide_name}", slide_zip)

            return {
                "ok": True,
                "sessionId": session_id,
                "pdfCount": len(documents),
                "pageCount": total_pages,
                "batch": {
                    "filename": batch_filename,
                    "size": batch_path.stat().st_size,
                    "downloadUrl": result_url("pdf-slide-tool", session_id, batch_filename),
                },
                "results": [
                    {
                        "presentationId": safe_id,
                        "filename": individual_paths[safe_id].name,
                        "pageCount": page_count,
                        "size": individual_paths[safe_id].stat().st_size,
                        "downloadUrl": result_url("pdf-slide-tool", session_id, individual_paths[safe_id].name),
                    }
                    for safe_id, page_count in zip(safe_ids, page_counts)
                ],
            }
        except Exception:
            shutil.rmtree(result_dir, ignore_errors=True)
            raise
    finally:
        for document in documents:
            document.close()


# ---------------- PDFスライド (pdf.pdf + poster.png + thumb.png) ----------------

def safe_zip_filename(value: str) -> str:
    raw = re.sub(r"\.zip$", "", normalize_space(value), flags=re.IGNORECASE)
    safe = re.sub(r"[\x00-\x1f<>:\"/\\|?*]+", "_", raw).strip(" ._")
    if not safe or safe in {".", ".."}:
        raise ValueError("ZIPファイル名を入力してください。")
    return safe


def pdf_document_preview_images(pdf_bytes: bytes) -> tuple[bytes, bytes, int]:
    document = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        page_count = document.page_count
        if page_count < 1:
            raise ValueError("PDFにページがありません。")

        page = document[0]
        rect = page.rect
        if not rect.width or not rect.height:
            raise RuntimeError("PDFページサイズを取得できません。")

        scale = min(POSTER_SIZE[0] / rect.width, POSTER_SIZE[1] / rect.height) * 2
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csRGB, alpha=False)
        rendered = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        return (*poster_and_thumb(rendered), page_count)
    finally:
        document.close()


def pdf_document_zip_bytes(pdf_bytes: bytes) -> tuple[bytes, int]:
    poster_bytes, thumb_bytes, page_count = pdf_document_preview_images(pdf_bytes)
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w") as archive:
        archive.writestr("pdf.pdf", pdf_bytes, compress_type=zipfile.ZIP_DEFLATED)
        archive.writestr("poster.png", poster_bytes, compress_type=zipfile.ZIP_DEFLATED)
        archive.writestr("thumb.png", thumb_bytes, compress_type=zipfile.ZIP_STORED)
    return output.getvalue(), page_count


def pdf_document_batch_artifacts(output_dir: Path, items: list[tuple[bytes, str]]) -> dict[str, Any]:
    if not items:
        raise ValueError("PDFを1件以上アップロードしてください。")
    if len(items) > MAX_BATCH_FILES:
        raise ValueError(f"PDFは一度に最大{MAX_BATCH_FILES}件までです。")

    safe_filenames = [safe_zip_filename(zip_filename) for _, zip_filename in items]
    reject_duplicates(safe_filenames, "ZIPファイル名が重複しています")

    session_id, result_dir = new_result_dir(output_dir)
    individual_filenames = [f"{safe_filename}.zip" for safe_filename in safe_filenames]
    taken = {filename.casefold() for filename in individual_filenames}
    batch_filename, suffix = "pdf-document-packages.zip", 2
    while batch_filename.casefold() in taken:
        batch_filename = f"pdf-document-packages_{suffix}.zip"
        suffix += 1
    batch_path = result_dir / batch_filename

    try:
        results = []
        total_pages = 0
        with zipfile.ZipFile(batch_path, "w", compression=zipfile.ZIP_STORED) as batch_bundle:
            for (pdf_bytes, _), safe_filename, individual_filename in zip(items, safe_filenames, individual_filenames):
                zip_bytes, page_count = pdf_document_zip_bytes(pdf_bytes)
                total_pages += page_count
                individual_path = result_dir / individual_filename
                individual_path.write_bytes(zip_bytes)
                batch_bundle.writestr(individual_filename, zip_bytes)
                results.append(
                    {
                        "zipName": safe_filename,
                        "filename": individual_filename,
                        "pageCount": page_count,
                        "size": individual_path.stat().st_size,
                        "downloadUrl": result_url("pdf-document-zip-tool", session_id, individual_filename),
                    }
                )

        return {
            "ok": True,
            "sessionId": session_id,
            "pdfCount": len(items),
            "pageCount": total_pages,
            "batch": {
                "filename": batch_filename,
                "size": batch_path.stat().st_size,
                "downloadUrl": result_url("pdf-document-zip-tool", session_id, batch_filename),
            },
            "results": results,
        }
    except Exception:
        shutil.rmtree(result_dir, ignore_errors=True)
        raise


# ---------------- フォルダZIP生成 ----------------

def clean_relative_path(value: str) -> str:
    text = re.sub(r"/+", "/", str(value or "").replace("\\", "/").strip()).lstrip("/")
    normalized = posixpath.normpath(text)
    if normalized in {"", ".", ".."} or normalized.startswith("../"):
        raise ValueError("フォルダ内のファイルパスが不正です。")
    return normalized


IGNORED_DIRS = {"__macosx", ".appledouble", ".fseventsd", ".spotlight-v100", ".temporaryitems", ".trashes"}
IGNORED_FILES = {".ds_store", ".localized", "desktop.ini", "icon\r", "thumbs.db"}


def is_ignored(path: str) -> bool:
    parts = [part for part in path.split("/") if part]
    if not parts or any(part.lower() in IGNORED_DIRS for part in parts):
        return True
    return parts[-1].lower() in IGNORED_FILES or parts[-1].startswith("._")


def common_root(paths: list[str]) -> str:
    if not paths or len(paths[0].split("/")) <= 1:
        return ""
    root = paths[0].split("/")[0]
    if all(path.split("/")[0] == root and len(path.split("/")) > 1 for path in paths):
        return root
    return ""


def detect_mode(paths: list[str]) -> str:
    # Legacy packages carry "<name>-thumb.jpg" and keep the folder; modern ones carry thumb.png at the top.
    names = [path.rsplit("/", 1)[-1].lower() for path in paths]
    if any(re.search(r"-thumb\.jpe?g$", name) for name in names):
        return "include_root"
    return "contents_only"


def folder_zip_artifact(items: list[tuple[str, bytes]], *, target: Path, mode: str, root_name: str) -> tuple[str, int]:
    if mode not in FOLDER_ZIP_MODES:
        raise ValueError("ZIP方法が不正です。")

    cleaned = [(clean_relative_path(path), data) for path, data in items if data]
    cleaned = [(path, data) for path, data in cleaned if not is_ignored(path)]
    if not cleaned:
        raise ValueError("ZIP化できるファイルがありません。")
    if len(cleaned) > FOLDER_ZIP_MAX_FILES:
        raise ValueError(f"ファイル数は最大{FOLDER_ZIP_MAX_FILES}件までです。")
    if sum(len(data) for _, data in cleaned) > FOLDER_ZIP_MAX_TOTAL_BYTES:
        raise ValueError(f"合計サイズは最大{FOLDER_ZIP_MAX_TOTAL_BYTES // (1024 * 1024)}MBまでです。")

    paths = [path for path, _ in cleaned]
    root = common_root(paths)
    resolved_mode = detect_mode(paths) if mode == "auto" else mode
    fallback_root = safe_zip_filename(root_name or root or target.stem)

    used: set[str] = set()
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path, data in cleaned:
            arcname = path
            if resolved_mode == "contents_only" and root:
                arcname = path[len(root) + 1:]
            elif resolved_mode == "include_root" and not root:
                arcname = f"{fallback_root}/{path}"
            arcname = clean_relative_path(arcname)
            if arcname.casefold() in used:
                raise ValueError(f"ZIP内のパスが重複しています: {arcname}")
            used.add(arcname.casefold())
            archive.writestr(arcname, data)
    return resolved_mode, len(cleaned)


def folder_zip_batch_artifacts(
    output_dir: Path,
    items: list[tuple[str, bytes]],
    *,
    mode: str,
    folder_modes: dict[str, str],
) -> dict[str, Any]:
    if mode not in FOLDER_ZIP_MODES:
        raise ValueError("ZIP方法が不正です。")
    if any(value not in FOLDER_ZIP_MODES for value in folder_modes.values()):
        raise ValueError("フォルダごとのZIP方法が不正です。")

    grouped: dict[str, list[tuple[str, bytes]]] = {}
    for relative_path, data in items:
        cleaned_path = clean_relative_path(relative_path)
        parts = cleaned_path.split("/")
        if len(parts) <= 1:
            raise ValueError("フォルダごと追加してください。")
        grouped.setdefault(parts[0], []).append((cleaned_path, data))
    if not grouped:
        raise ValueError("ZIP化できるフォルダがありません。")
    safe_filenames = {root_name: safe_zip_filename(root_name) for root_name in grouped}
    reject_duplicates(list(safe_filenames.values()), "フォルダ名から作るZIPファイル名が重複しています")

    session_id, result_dir = new_result_dir(output_dir)
    results: list[dict[str, Any]] = []
    batch_filename = "folder-zip-packages.zip"
    batch_path = result_dir / batch_filename
    try:
        with zipfile.ZipFile(batch_path, "w", compression=zipfile.ZIP_STORED) as batch_archive:
            for root_name, root_items in grouped.items():
                target = result_dir / f"{safe_filenames[root_name]}.zip"
                resolved_mode, file_count = folder_zip_artifact(
                    root_items, target=target, mode=folder_modes.get(root_name, mode), root_name=root_name,
                )
                batch_archive.write(target, target.name)
                results.append({
                    "rootName": root_name,
                    "filename": target.name,
                    "size": target.stat().st_size,
                    "fileCount": file_count,
                    "mode": resolved_mode,
                    "downloadUrl": result_url("folder-zip-tool", session_id, target.name),
                })

        return {
            "ok": True,
            "sessionId": session_id,
            "folderCount": len(results),
            "fileCount": sum(item["fileCount"] for item in results),
            "batch": {
                "filename": batch_filename,
                "size": batch_path.stat().st_size,
                "downloadUrl": result_url("folder-zip-tool", session_id, batch_filename),
            },
            "results": results,
        }
    except Exception:
        shutil.rmtree(result_dir, ignore_errors=True)
        raise


# ---------------- Shared付き動画スライド ----------------

def video_template_files() -> dict[str, bytes]:
    missing = [name for name in VIDEO_TEMPLATE_FILES if not (VIDEO_TEMPLATE_DIR / name).is_file()]
    if missing:
        raise RuntimeError(f"動画スライドのテンプレートが見つかりません: {', '.join(missing)}")
    # Byte for byte, so everything but the video and the three images matches the template.
    return {name: (VIDEO_TEMPLATE_DIR / name).read_bytes() for name in VIDEO_TEMPLATE_FILES}


def video_frame_images(frame_bytes: bytes) -> tuple[bytes, bytes, bytes, tuple[int, int]]:
    """The picked frame -> movie01-poster.png (no bars, full size up to 2048 wide), poster.png, thumb.png."""
    try:
        with Image.open(io.BytesIO(frame_bytes)) as source:
            frame = source.convert("RGB")
    except Exception as exc:
        raise ValueError("サムネイル用のコマを読み込めませんでした。") from exc
    movie_poster = frame
    if frame.width > VIDEO_POSTER_MAX_WIDTH:
        height = max(1, round(frame.height * VIDEO_POSTER_MAX_WIDTH / frame.width))
        movie_poster = frame.resize((VIDEO_POSTER_MAX_WIDTH, height), Image.Resampling.LANCZOS)
    movie_poster_bytes = image_bytes(movie_poster, image_format="PNG", optimize=True)
    return (movie_poster_bytes, *poster_and_thumb(frame), movie_poster.size)


def write_video_slide_zip(
    target: Path, *, templates: dict[str, bytes], video: BinaryIO, video_size: int, images: tuple[bytes, bytes, bytes],
) -> None:
    movie_poster, poster, thumb = images
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("css/", b"")
        archive.writestr("css/style.css", templates["css/style.css"])
        archive.writestr("images/", b"")
        archive.writestr("images/icon_play.svg", templates["images/icon_play.svg"])
        archive.writestr("images/movie01-poster.png", movie_poster)
        archive.writestr("index.html", templates["index.html"])
        archive.writestr("js/", b"")
        archive.writestr("js/script.js", templates["js/script.js"])
        archive.writestr("poster.png", poster)
        archive.writestr("thumb.png", thumb)
        archive.writestr("video/", b"")
        # The video goes in as uploaded (already encoded), stored without compression.
        info = zipfile.ZipInfo("video/movie01.mp4", date_time=time.localtime()[:6])
        info.compress_type = zipfile.ZIP_STORED
        info.file_size = video_size  # lets zipfile switch to ZIP64 for very large videos
        video.seek(0)
        with archive.open(info, "w") as destination:
            shutil.copyfileobj(video, destination, 1024 * 1024)


def video_slide_batch_artifacts(
    output_dir: Path, items: list[tuple[BinaryIO, int, bytes, str, int]],
) -> dict[str, Any]:
    """items: (video file, video size, frame image, Presentation ID, slide number) per video."""
    if not items:
        raise ValueError("動画を1件以上アップロードしてください。")
    if len(items) > MAX_BATCH_FILES:
        raise ValueError(f"動画は一度に最大{MAX_BATCH_FILES}件までです。")

    ids = [safe_presentation_id(presentation_id) for _, _, _, presentation_id, _ in items]
    names = [f"{safe_id}_{slide:03d}" for safe_id, (*_, slide) in zip(ids, items)]
    reject_duplicates(names, "スライドZIP名が重複しています")
    templates = video_template_files()
    images = [video_frame_images(frame) for _, _, frame, _, _ in items]

    session_id, result_dir = new_result_dir(output_dir)
    batch_filename = "video-slide-packages.zip"
    batch_path = result_dir / batch_filename
    try:
        results = []
        for (video, video_size, *_), safe_id, name, (*frame_images, poster_size) in zip(items, ids, names, images):
            target = result_dir / f"{name}.zip"
            write_video_slide_zip(target, templates=templates, video=video, video_size=video_size, images=frame_images)
            results.append({
                "presentationId": safe_id,
                "slideName": name,
                "filename": target.name,
                "size": target.stat().st_size,
                "posterSize": list(poster_size),
                "downloadUrl": result_url("video-slide-tool", session_id, target.name),
            })
        with zipfile.ZipFile(batch_path, "w", compression=zipfile.ZIP_STORED) as batch_bundle:
            for item in results:
                batch_bundle.write(result_dir / item["filename"], f"{item['presentationId']}/{item['filename']}")
        return {
            "ok": True,
            "sessionId": session_id,
            "videoCount": len(results),
            "batch": {
                "filename": batch_filename,
                "size": batch_path.stat().st_size,
                "downloadUrl": result_url("video-slide-tool", session_id, batch_filename),
            },
            "results": results,
        }
    except Exception:
        shutil.rmtree(result_dir, ignore_errors=True)
        raise


# ---------------- API ----------------

def parse_string_list(value: str, message: str) -> list[str]:
    try:
        parsed = json.loads(value)
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=message) from exc
    if not isinstance(parsed, list) or any(not isinstance(item, str) for item in parsed):
        raise HTTPException(status_code=400, detail=message)
    return parsed


async def read_pdfs(pdfs: List[UploadFile], names: list[str], label: str) -> list[tuple[bytes, str]]:
    if len(pdfs) != len(names):
        raise HTTPException(status_code=400, detail=f"PDFと{label}の件数が一致しません。")
    if len(pdfs) > MAX_BATCH_FILES:
        raise HTTPException(status_code=400, detail=f"PDFは一度に最大{MAX_BATCH_FILES}件までです。")
    items: list[tuple[bytes, str]] = []
    for index, (pdf, name) in enumerate(zip(pdfs, names)):
        data = await pdf.read()
        if not data:
            raise HTTPException(status_code=400, detail=f"{index + 1}件目のPDFが空です。")
        if len(data) > MAX_PDF_BYTES:
            raise HTTPException(
                status_code=400,
                detail=f"{index + 1}件目のPDFサイズは最大{MAX_PDF_BYTES // (1024 * 1024)}MBまでです。",
            )
        items.append((data, name))
    return items


async def run_batch(what: str, func, *args, **kwargs) -> JSONResponse:
    try:
        return JSONResponse(await asyncio.to_thread(func, *args, **kwargs))
    except (ValueError, fitz.FileDataError) as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        logger.exception("%s failed", what)
        raise HTTPException(status_code=500, detail=f"ZIP生成に失敗しました: {exc}") from exc


def create_router(data_dir: Path) -> APIRouter:
    output_dir = data_dir / "fragment_slide_results"
    output_dir.mkdir(parents=True, exist_ok=True)
    router = APIRouter()

    @router.post("/pdf-slide-tool/analyze")
    async def pdf_slide_tool_analyze(pdf: UploadFile = File(...)):
        data = await pdf.read()
        if not data:
            raise HTTPException(status_code=400, detail="PDFをアップロードしてください。")
        if len(data) > MAX_PDF_BYTES:
            raise HTTPException(status_code=400, detail=f"PDFサイズは最大{MAX_PDF_BYTES // (1024 * 1024)}MBまでです。")
        try:
            titles = await asyncio.to_thread(extract_titles, data)
        except (ValueError, fitz.FileDataError) as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        except Exception as exc:
            logger.exception("PDF slide title extraction failed")
            raise HTTPException(status_code=500, detail=f"タイトル抽出に失敗しました: {exc}") from exc
        return {"ok": True, "pageCount": len(titles), "titles": titles}

    @router.post("/pdf-slide-tool/generate-batch")
    async def pdf_slide_tool_generate_batch(
        pdfs: List[UploadFile] = File(...),
        presentationIds: str = Form(...),
    ):
        ids = parse_string_list(presentationIds, "Presentation IDの形式が不正です。")
        items = await read_pdfs(pdfs, ids, "Presentation ID")
        return await run_batch("PDF slide batch ZIP generation", generate_batch_artifacts, output_dir, items)

    @router.post("/pdf-document-zip-tool/generate-batch")
    async def pdf_document_zip_tool_generate_batch(
        pdfs: List[UploadFile] = File(...),
        zipFilenames: str = Form(...),
    ):
        names = parse_string_list(zipFilenames, "ZIPファイル名の形式が不正です。")
        items = await read_pdfs(pdfs, names, "ZIPファイル名")
        return await run_batch("PDF document batch ZIP generation", pdf_document_batch_artifacts, output_dir, items)

    @router.post("/folder-zip-tool/generate-batch")
    async def folder_zip_tool_generate_batch(
        files: List[UploadFile] = File(...),
        relativePaths: str = Form(...),
        mode: str = Form("auto"),
        folderModes: str = Form("{}"),
    ):
        paths = parse_string_list(relativePaths, "ファイルパスの形式が不正です。")
        try:
            folder_modes = json.loads(folderModes or "{}")
        except json.JSONDecodeError as exc:
            raise HTTPException(status_code=400, detail="フォルダごとのZIP方法の形式が不正です。") from exc
        if not isinstance(folder_modes, dict) or any(
            not isinstance(key, str) or not isinstance(value, str) for key, value in folder_modes.items()
        ):
            raise HTTPException(status_code=400, detail="フォルダごとのZIP方法の形式が不正です。")
        if len(files) != len(paths):
            raise HTTPException(status_code=400, detail="ファイルとパスの件数が一致しません。")
        if len(files) > FOLDER_ZIP_MAX_FILES:
            raise HTTPException(status_code=400, detail=f"ファイル数は最大{FOLDER_ZIP_MAX_FILES}件までです。")

        items: list[tuple[str, bytes]] = []
        total_bytes = 0
        for index, (upload, relative_path) in enumerate(zip(files, paths)):
            data = await upload.read()
            total_bytes += len(data)
            if total_bytes > FOLDER_ZIP_MAX_TOTAL_BYTES:
                raise HTTPException(
                    status_code=400,
                    detail=f"合計サイズは最大{FOLDER_ZIP_MAX_TOTAL_BYTES // (1024 * 1024)}MBまでです。",
                )
            if not data:
                continue
            try:
                items.append((clean_relative_path(relative_path or upload.filename or f"file-{index + 1}"), data))
            except ValueError as exc:
                raise HTTPException(status_code=400, detail=str(exc)) from exc

        return await run_batch(
            "Folder batch ZIP generation", folder_zip_batch_artifacts, output_dir, items,
            mode=mode, folder_modes=folder_modes,
        )

    @router.post("/video-slide-tool/generate-batch")
    async def video_slide_tool_generate_batch(
        videos: List[UploadFile] = File(...),
        frames: List[UploadFile] = File(...),
        slides: str = Form(...),
    ):
        invalid = HTTPException(status_code=400, detail="スライド設定の形式が不正です。")
        try:
            parsed = json.loads(slides)
        except json.JSONDecodeError as exc:
            raise invalid from exc
        if not isinstance(parsed, list) or not all(
            isinstance(item, dict) and isinstance(item.get("presentationId"), str) and type(item.get("slide")) is int
            for item in parsed
        ):
            raise invalid
        if len(videos) != len(parsed) or len(frames) != len(parsed):
            raise HTTPException(status_code=400, detail="動画・サムネイル・スライド設定の件数が一致しません。")

        items: list[tuple[BinaryIO, int, bytes, str, int]] = []
        for index, (video, frame, setting) in enumerate(zip(videos, frames, parsed)):
            label = f"{index + 1}件目"
            if not (video.filename or "").lower().endswith(".mp4"):
                raise HTTPException(status_code=400, detail=f"{label}の動画がMP4ではありません。")
            video.file.seek(0, os.SEEK_END)
            size = video.file.tell()
            video.file.seek(0)
            if not size:
                raise HTTPException(status_code=400, detail=f"{label}の動画が空です。")
            if size > VIDEO_MAX_BYTES:
                raise HTTPException(
                    status_code=400, detail=f"{label}の動画サイズは最大{VIDEO_MAX_BYTES // (1024 * 1024)}MBまでです。",
                )
            if not 1 <= setting["slide"] <= VIDEO_MAX_SLIDE_NUMBER:
                raise HTTPException(
                    status_code=400, detail=f"{label}のスライド番号は1〜{VIDEO_MAX_SLIDE_NUMBER}で指定してください。",
                )
            frame_bytes = await frame.read()
            if not frame_bytes:
                raise HTTPException(status_code=400, detail=f"{label}のサムネイル用のコマが空です。")
            items.append((video.file, size, frame_bytes, setting["presentationId"], setting["slide"]))

        return await run_batch("Video slide batch ZIP generation", video_slide_batch_artifacts, output_dir, items)

    async def result_file(session_id: str, filename: str):
        if not re.fullmatch(r"[a-f0-9]{32}", session_id or ""):
            raise HTTPException(status_code=400, detail="結果IDが不正です。")
        result_dir = (output_dir / session_id).resolve()
        target = (result_dir / filename).resolve()
        if target.parent != result_dir or not target.is_file():
            raise HTTPException(status_code=404, detail="結果ファイルが見つかりません。")
        return FileResponse(
            target,
            media_type="application/zip",
            filename=target.name,
            content_disposition_type="attachment",
        )

    for tool in ("pdf-slide-tool", "pdf-document-zip-tool", "folder-zip-tool", "video-slide-tool"):
        router.add_api_route(f"/{tool}/results/{{session_id}}/{{filename}}", result_file, methods=["GET"])

    return router
