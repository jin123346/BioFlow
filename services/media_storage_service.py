"""Copy media under its database identifier without modifying source media.

Source files are immutable inputs.  This service may only read them and create a
separate destination file; conversion or metadata writes must never target the
source path.
"""

import filecmp
import csv
import os
from pathlib import Path
import shutil
import subprocess
import sys
import re

from utils.text_utils import normalize_text

VIDEO_EXTENSIONS = frozenset({".mp4", ".mov", ".avi", ".mkv", ".wmv", ".mpeg", ".mpg"})
UPLOAD_VIDEO_WIDTH = 1280
UPLOAD_VIDEO_FPS = 24
UPLOAD_VIDEO_CRF = 28
UPLOAD_VIDEO_AUDIO_BITRATE = "128k"
UPLOAD_VIDEO_PRESET = "fast"
UPLOAD_THUMBNAIL_TIME = "00:00:00.5"


def media_destination(root, record):
    root = Path(root)
    if normalize_text(record.get("미디어타입")) != "동영상":
        return root
    species_id = normalize_text(record.get("종고유ID"))
    if not species_id or species_id == "0":
        raise ValueError("동영상 저장에 필요한 종고유ID가 없습니다. 국명·학명 조회로 종정보를 먼저 지정해 주세요.")
    if species_id in (".", "..") or species_id.endswith(".") or re.search(r'[\\/:*?"<>|]', species_id):
        raise ValueError("종고유ID에 폴더명으로 사용할 수 없는 문자가 있습니다.")
    return root / species_id


def find_media_tool(name):
    bundled = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1])) / "media_tools" / f"{name}.exe"
    return str(bundled) if bundled.is_file() else shutil.which(name)


def copy_database_media(source, target_dir, stem):
    """Copy *source* to a database-named destination without altering *source*."""
    source, target_dir = Path(source), Path(target_dir)
    target = target_dir / f"{stem}{source.suffix.lower()}"
    if source.resolve() == target.resolve():
        return source
    target_dir.mkdir(parents=True, exist_ok=True)
    if target.exists():
        if filecmp.cmp(source, target, shallow=False):
            return target
        raise FileExistsError(f"같은 DB 번호의 다른 파일이 이미 있습니다: {target}\nDB 번호 또는 저장 위치를 확인해 주세요.")
    shutil.copy2(source, target)
    return target


def _valid_path_component(value):
    value = normalize_text(value)
    return bool(value and value not in {".", ".."} and not value.endswith(".")
                and not re.search(r'[\\/:*?"<>|]', value))


def build_video_file_map(source_dir):
    """Index top-level videos by filename stem without changing the source folder."""
    matches = {}
    for path in Path(source_dir).iterdir():
        if path.is_file() and path.suffix.lower() in VIDEO_EXTENSIONS:
            matches.setdefault(path.stem.casefold(), []).append(path)
    return matches


def _run_media_command(command):
    return subprocess.run(
        [str(value) for value in command],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )


def compress_video_for_upload(ffmpeg_path, source_path, output_path):
    return _run_media_command([
        ffmpeg_path, "-y", "-i", source_path,
        "-vf", f"scale={UPLOAD_VIDEO_WIDTH}:-2",
        "-r", UPLOAD_VIDEO_FPS,
        "-c:v", "libx264", "-crf", UPLOAD_VIDEO_CRF,
        "-preset", UPLOAD_VIDEO_PRESET,
        "-profile:v", "main", "-pix_fmt", "yuv420p",
        "-movflags", "+faststart",
        "-c:a", "aac", "-b:a", UPLOAD_VIDEO_AUDIO_BITRATE,
        output_path,
    ])


def create_upload_thumbnail(ffmpeg_path, video_path, output_path):
    return _run_media_command([
        ffmpeg_path, "-y", "-ss", UPLOAD_THUMBNAIL_TIME,
        "-i", video_path, "-frames:v", "1", "-q:v", "2", output_path,
    ])


def store_unmapped_videos(records, source_dir, output_dir, ffmpeg_path, progress=None):
    """Match DB-numbered source videos and create upload copies under species folders.

    Source videos are immutable inputs. Output video/thumbnail pairs are produced via
    temporary files and committed only after both ffmpeg operations succeed.
    """
    source_dir = Path(source_dir)
    output_dir = Path(output_dir)
    video_map = build_video_file_map(source_dir)
    results = []

    for index, record in enumerate(records):
        if progress is not None and progress(index, len(records), record) is False:
            break
        species_id = normalize_text(record.get("종고유ID"))
        db_number = normalize_text(record.get("데이터베이스번호"))
        result = {
            "row_index": record.get("_row_index", index),
            "species_id": species_id,
            "database_number": db_number,
            "status": "",
            "source_video": "",
            "compressed_video": "",
            "thumbnail": "",
            "source_bytes": 0,
            "compressed_bytes": 0,
            "error": "",
        }
        results.append(result)

        if not _valid_path_component(species_id) or species_id == "0":
            result["status"] = "MISSING_SPECIES_ID"
            continue
        if not _valid_path_component(db_number):
            result["status"] = "INVALID_DATABASE_NUMBER"
            continue

        sources = video_map.get(db_number.casefold(), [])
        if not sources:
            result["status"] = "MISSING_VIDEO"
            continue
        if len(sources) > 1:
            result["status"] = "DUPLICATE_SOURCE"
            result["error"] = "같은 데이터베이스번호의 원본 동영상이 여러 개 있습니다."
            continue

        source = sources[0]
        target_dir = output_dir / species_id
        target_video = target_dir / f"{db_number}.mp4"
        target_thumbnail = target_dir / f"{db_number}.jpg"
        result["source_video"] = str(source)
        result["compressed_video"] = str(target_video)
        result["thumbnail"] = str(target_thumbnail)
        result["source_bytes"] = source.stat().st_size

        if source.resolve() in {target_video.resolve(), target_thumbnail.resolve()}:
            result["status"] = "SOURCE_DESTINATION_CONFLICT"
            result["error"] = "원본과 결과 파일 경로가 같습니다."
            continue
        if target_video.is_file() and target_thumbnail.is_file():
            result["status"] = "SKIPPED_ALREADY_EXISTS"
            result["compressed_bytes"] = target_video.stat().st_size
            continue

        target_dir.mkdir(parents=True, exist_ok=True)
        temporary_video = target_dir / f".{db_number}.uploading.mp4"
        temporary_thumbnail = target_dir / f".{db_number}.uploading.jpg"
        temporary_video.unlink(missing_ok=True)
        temporary_thumbnail.unlink(missing_ok=True)
        try:
            compressed = compress_video_for_upload(ffmpeg_path, source, temporary_video)
            if compressed.returncode != 0 or not temporary_video.is_file() or temporary_video.stat().st_size == 0:
                result["status"] = "COMPRESS_FAIL"
                result["error"] = compressed.stderr[-1000:]
                continue
            thumbnail = create_upload_thumbnail(ffmpeg_path, temporary_video, temporary_thumbnail)
            if thumbnail.returncode != 0 or not temporary_thumbnail.is_file() or temporary_thumbnail.stat().st_size == 0:
                result["status"] = "THUMBNAIL_FAIL"
                result["error"] = thumbnail.stderr[-1000:]
                continue
            os.replace(temporary_video, target_video)
            os.replace(temporary_thumbnail, target_thumbnail)
            result["status"] = "OK"
            result["compressed_bytes"] = target_video.stat().st_size
        except OSError as exc:
            result["status"] = "WRITE_FAIL"
            result["error"] = str(exc)
        finally:
            temporary_video.unlink(missing_ok=True)
            temporary_thumbnail.unlink(missing_ok=True)

    return results


def write_video_process_report(report_path, results):
    fields = [
        "row_index", "species_id", "database_number", "status", "source_video",
        "compressed_video", "thumbnail", "source_mb", "compressed_mb",
        "reduction_percent", "error",
    ]
    report_path = Path(report_path)
    report_path.parent.mkdir(parents=True, exist_ok=True)
    with report_path.open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.DictWriter(stream, fieldnames=fields)
        writer.writeheader()
        for result in results:
            source_bytes = result.get("source_bytes", 0)
            compressed_bytes = result.get("compressed_bytes", 0)
            reduction = (
                round((1 - compressed_bytes / source_bytes) * 100, 2)
                if source_bytes and compressed_bytes else ""
            )
            writer.writerow({
                **{field: result.get(field, "") for field in fields},
                "source_mb": round(source_bytes / (1024 * 1024), 2) if source_bytes else "",
                "compressed_mb": round(compressed_bytes / (1024 * 1024), 2) if compressed_bytes else "",
                "reduction_percent": reduction,
            })
    return report_path
