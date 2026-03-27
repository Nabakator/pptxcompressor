"""Core PPTX compression logic."""

from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
import shutil
import subprocess
import tempfile
import zipfile

from PIL import Image, UnidentifiedImageError

SUPPORTED_IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png"}
SUPPORTED_VIDEO_SUFFIXES = {".mp4", ".m4v", ".mov"}
RESAMPLE_LANCZOS = Image.Resampling.LANCZOS if hasattr(Image, "Resampling") else Image.LANCZOS
ADAPTIVE_PALETTE = getattr(Image, "ADAPTIVE", Image.Palette.ADAPTIVE)
FAST_OCTREE = getattr(getattr(Image, "Quantize", object()), "FASTOCTREE", 2)


class CompressionError(RuntimeError):
    """Raised when the compressor cannot process a PPTX archive."""


@dataclass(slots=True)
class MediaReportEntry:
    """Per-file report item for an embedded media asset."""

    path: str
    media_kind: str
    original_size: int
    compressed_size: int
    status: str

    @property
    def changed(self) -> bool:
        """Return whether the file bytes changed."""
        return self.compressed_size < self.original_size

    @property
    def bytes_saved(self) -> int:
        """Return the number of bytes saved for this file."""
        return max(self.original_size - self.compressed_size, 0)

    @property
    def reduction_ratio(self) -> float:
        """Return the percentage reduction as a 0-1 ratio."""
        if self.original_size == 0:
            return 0.0
        return self.bytes_saved / self.original_size


@dataclass(slots=True)
class MediaCompressionStats:
    """Counters collected while processing embedded media files."""

    media_files_seen: int = 0
    image_files_seen: int = 0
    image_files_changed: int = 0
    video_files_seen: int = 0
    video_files_changed: int = 0
    report_entries: list[MediaReportEntry] = field(default_factory=list)

    @property
    def media_files_changed(self) -> int:
        """Return the total number of changed media files."""
        return self.image_files_changed + self.video_files_changed


@dataclass(slots=True)
class CompressionResult:
    """Summary of a compression run."""

    input_path: Path
    output_path: Path
    original_size: int
    compressed_size: int
    media_files_seen: int
    image_files_seen: int
    image_files_changed: int
    video_files_seen: int
    video_files_changed: int
    media_report: list[MediaReportEntry] = field(default_factory=list)
    used_original: bool = False

    @property
    def bytes_saved(self) -> int:
        """Return the number of bytes saved."""
        return max(self.original_size - self.compressed_size, 0)

    @property
    def media_files_changed(self) -> int:
        """Return the total number of changed media files."""
        return self.image_files_changed + self.video_files_changed

    @property
    def reduction_ratio(self) -> float:
        """Return the percentage reduction as a 0-1 ratio."""
        if self.original_size == 0:
            return 0.0
        return self.bytes_saved / self.original_size


def compress_pptx(
    input_path: Path,
    output_path: Path,
    *,
    max_dimension: int = 1920,
    jpeg_quality: int = 82,
    png_colors: int = 256,
    video_max_dimension: int = 1280,
    video_crf: int = 28,
    skip_video: bool = False,
    overwrite: bool = False,
) -> CompressionResult:
    """Compress a PPTX archive and return size statistics."""

    source = Path(input_path)
    destination = Path(output_path)

    _validate_inputs(
        input_path=source,
        output_path=destination,
        max_dimension=max_dimension,
        jpeg_quality=jpeg_quality,
        png_colors=png_colors,
        video_max_dimension=video_max_dimension,
        video_crf=video_crf,
        overwrite=overwrite,
    )

    original_size = source.stat().st_size
    same_path = _paths_match(source, destination)

    with tempfile.TemporaryDirectory(prefix="pptxcompressor-") as temp_dir_name:
        temp_dir = Path(temp_dir_name)
        extracted_dir = temp_dir / "extracted"
        extracted_dir.mkdir(parents=True, exist_ok=True)

        try:
            with zipfile.ZipFile(source, "r") as archive:
                archive.extractall(extracted_dir)
        except zipfile.BadZipFile as exc:
            raise CompressionError(f"Invalid PPTX archive: {source}") from exc

        media_stats = _compress_media_directory(
            extracted_dir / "ppt" / "media",
            max_dimension=max_dimension,
            jpeg_quality=jpeg_quality,
            png_colors=png_colors,
            video_max_dimension=video_max_dimension,
            video_crf=video_crf,
            skip_video=skip_video,
        )

        candidate_output = temp_dir / "candidate.pptx"
        _write_archive(extracted_dir, candidate_output)

        candidate_size = candidate_output.stat().st_size
        used_original = candidate_size >= original_size
        final_source = source if used_original else candidate_output
        final_size = original_size if used_original else candidate_size

        if same_path:
            if not used_original:
                shutil.copy2(candidate_output, destination)
        else:
            destination.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(final_source, destination)

    return CompressionResult(
        input_path=source,
        output_path=destination,
        original_size=original_size,
        compressed_size=final_size,
        media_files_seen=media_stats.media_files_seen,
        image_files_seen=media_stats.image_files_seen,
        image_files_changed=media_stats.image_files_changed,
        video_files_seen=media_stats.video_files_seen,
        video_files_changed=media_stats.video_files_changed,
        media_report=media_stats.report_entries,
        used_original=used_original,
    )


def format_bytes(value: int) -> str:
    """Format a byte count for terminal output."""

    units = ["B", "KB", "MB", "GB", "TB"]
    size = float(value)
    for unit in units:
        if size < 1024 or unit == units[-1]:
            return f"{size:.1f} {unit}" if unit != "B" else f"{int(size)} B"
        size /= 1024
    return f"{value} B"


def _validate_inputs(
    *,
    input_path: Path,
    output_path: Path,
    max_dimension: int,
    jpeg_quality: int,
    png_colors: int,
    video_max_dimension: int,
    video_crf: int,
    overwrite: bool,
) -> None:
    if not input_path.exists():
        raise CompressionError(f"Input file not found: {input_path}")
    if not input_path.is_file():
        raise CompressionError(f"Input path is not a file: {input_path}")
    if input_path.suffix.lower() != ".pptx":
        raise CompressionError("Input file must have a .pptx extension")
    if max_dimension < 256:
        raise CompressionError("max_dimension must be at least 256")
    if not 40 <= jpeg_quality <= 95:
        raise CompressionError("jpeg_quality must be between 40 and 95")
    if not 16 <= png_colors <= 256:
        raise CompressionError("png_colors must be between 16 and 256")
    if video_max_dimension < 144:
        raise CompressionError("video_max_dimension must be at least 144")
    if not 0 <= video_crf <= 51:
        raise CompressionError("video_crf must be between 0 and 51")

    if output_path.exists() and not overwrite:
        raise CompressionError(f"Output file already exists: {output_path}")


def _compress_media_directory(
    media_dir: Path,
    *,
    max_dimension: int,
    jpeg_quality: int,
    png_colors: int,
    video_max_dimension: int,
    video_crf: int,
    skip_video: bool,
) -> MediaCompressionStats:
    stats = MediaCompressionStats()
    if not media_dir.exists():
        return stats

    ffmpeg_path: str | None = None
    for media_path in sorted(_iter_files(media_dir), key=lambda path: path.relative_to(media_dir).as_posix()):
        stats.media_files_seen += 1
        suffix = media_path.suffix.lower()
        archive_path = _archive_media_path(media_path, media_dir)

        if suffix in SUPPORTED_IMAGE_SUFFIXES:
            stats.image_files_seen += 1
            entry = _compress_image_file(
                media_path,
                archive_path=archive_path,
                max_dimension=max_dimension,
                jpeg_quality=jpeg_quality,
                png_colors=png_colors,
            )
            stats.report_entries.append(entry)
            if entry.changed:
                stats.image_files_changed += 1
            continue

        if suffix in SUPPORTED_VIDEO_SUFFIXES:
            stats.video_files_seen += 1
            if skip_video:
                stats.report_entries.append(
                    MediaReportEntry(
                        path=archive_path,
                        media_kind="video",
                        original_size=media_path.stat().st_size,
                        compressed_size=media_path.stat().st_size,
                        status="skipped",
                    )
                )
                continue

            if ffmpeg_path is None:
                ffmpeg_path = shutil.which("ffmpeg")
            if ffmpeg_path is None:
                raise CompressionError(
                    "Embedded video compression requires ffmpeg in PATH. "
                    "Install ffmpeg or rerun with --skip-video."
                )

            entry = _compress_video_file(
                media_path,
                archive_path=archive_path,
                ffmpeg_path=ffmpeg_path,
                video_max_dimension=video_max_dimension,
                video_crf=video_crf,
            )
            stats.report_entries.append(entry)
            if entry.changed:
                stats.video_files_changed += 1
            continue

        original_size = media_path.stat().st_size
        stats.report_entries.append(
            MediaReportEntry(
                path=archive_path,
                media_kind="other",
                original_size=original_size,
                compressed_size=original_size,
                status="unsupported",
            )
        )

    return stats


def _iter_files(root: Path) -> list[Path]:
    return [path for path in root.rglob("*") if path.is_file()]


def _compress_image_file(
    media_path: Path,
    *,
    archive_path: str,
    max_dimension: int,
    jpeg_quality: int,
    png_colors: int,
) -> MediaReportEntry:
    original_bytes = media_path.read_bytes()

    try:
        with Image.open(BytesIO(original_bytes)) as source_image:
            working_image = source_image.copy()
    except (UnidentifiedImageError, OSError):
        return MediaReportEntry(
            path=archive_path,
            media_kind="image",
            original_size=len(original_bytes),
            compressed_size=len(original_bytes),
            status="unreadable",
        )

    suffix = media_path.suffix.lower()
    if suffix in {".jpg", ".jpeg"}:
        candidate_bytes = _compress_jpeg(working_image, max_dimension=max_dimension, jpeg_quality=jpeg_quality)
    elif suffix == ".png":
        candidate_bytes = _compress_png(working_image, max_dimension=max_dimension, png_colors=png_colors)
    else:
        return MediaReportEntry(
            path=archive_path,
            media_kind="image",
            original_size=len(original_bytes),
            compressed_size=len(original_bytes),
            status="unsupported",
        )

    if len(candidate_bytes) >= len(original_bytes):
        return MediaReportEntry(
            path=archive_path,
            media_kind="image",
            original_size=len(original_bytes),
            compressed_size=len(original_bytes),
            status="unchanged",
        )

    media_path.write_bytes(candidate_bytes)
    return MediaReportEntry(
        path=archive_path,
        media_kind="image",
        original_size=len(original_bytes),
        compressed_size=len(candidate_bytes),
        status="compressed",
    )


def _compress_video_file(
    media_path: Path,
    *,
    archive_path: str,
    ffmpeg_path: str,
    video_max_dimension: int,
    video_crf: int,
) -> MediaReportEntry:
    original_size = media_path.stat().st_size

    with tempfile.TemporaryDirectory(prefix="pptxcompressor-video-") as temp_dir_name:
        candidate_path = Path(temp_dir_name) / media_path.name
        command = [
            ffmpeg_path,
            "-y",
            "-i",
            str(media_path),
            "-map",
            "0:v:0",
            "-map",
            "0:a?",
            "-c:v",
            "libx264",
            "-preset",
            "medium",
            "-crf",
            str(video_crf),
            "-vf",
            (
                f"scale=w={video_max_dimension}:h={video_max_dimension}:"
                "force_original_aspect_ratio=decrease:force_divisible_by=2"
            ),
            "-pix_fmt",
            "yuv420p",
            "-c:a",
            "aac",
            "-b:a",
            "128k",
            "-movflags",
            "+faststart",
            str(candidate_path),
        ]

        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            check=False,
        )
        if result.returncode != 0:
            details = (result.stderr or result.stdout or "").strip() or "unknown error"
            raise CompressionError(f"ffmpeg failed while compressing {media_path.name}: {details}")
        if not candidate_path.exists():
            raise CompressionError(f"ffmpeg did not produce an output file for {media_path.name}")

        candidate_size = candidate_path.stat().st_size
        if candidate_size >= original_size:
            return MediaReportEntry(
                path=archive_path,
                media_kind="video",
                original_size=original_size,
                compressed_size=original_size,
                status="unchanged",
            )

        shutil.copy2(candidate_path, media_path)
        return MediaReportEntry(
            path=archive_path,
            media_kind="video",
            original_size=original_size,
            compressed_size=candidate_size,
            status="compressed",
        )


def _compress_jpeg(image: Image.Image, *, max_dimension: int, jpeg_quality: int) -> bytes:
    working = _resize_image(image, max_dimension)

    if working.mode not in {"RGB", "L"}:
        if "A" in working.getbands():
            flattened = Image.new("RGB", working.size, (255, 255, 255))
            flattened.paste(working, mask=working.getchannel("A"))
            working = flattened
        else:
            working = working.convert("RGB")

    buffer = BytesIO()
    working.save(
        buffer,
        format="JPEG",
        quality=jpeg_quality,
        optimize=True,
        progressive=True,
    )
    return buffer.getvalue()


def _compress_png(image: Image.Image, *, max_dimension: int, png_colors: int) -> bytes:
    working = _resize_image(image, max_dimension)

    if _has_alpha(working):
        try:
            working = working.quantize(colors=png_colors, method=FAST_OCTREE)
        except (ValueError, OSError):
            pass
    elif working.mode not in {"P", "1"}:
        working = working.convert("P", palette=ADAPTIVE_PALETTE, colors=png_colors)

    buffer = BytesIO()
    working.save(buffer, format="PNG", optimize=True)
    return buffer.getvalue()


def _resize_image(image: Image.Image, max_dimension: int) -> Image.Image:
    width, height = image.size
    current_max = max(width, height)
    if current_max <= max_dimension:
        return image.copy()

    scale = max_dimension / current_max
    new_size = (
        max(1, round(width * scale)),
        max(1, round(height * scale)),
    )
    return image.resize(new_size, RESAMPLE_LANCZOS)


def _has_alpha(image: Image.Image) -> bool:
    return "A" in image.getbands() or "transparency" in image.info


def _write_archive(source_dir: Path, output_path: Path) -> None:
    with zipfile.ZipFile(
        output_path,
        "w",
        compression=zipfile.ZIP_DEFLATED,
        compresslevel=9,
    ) as archive:
        for file_path in sorted(_iter_files(source_dir), key=lambda path: path.relative_to(source_dir).as_posix()):
            archive.write(file_path, arcname=file_path.relative_to(source_dir).as_posix())


def _archive_media_path(media_path: Path, media_dir: Path) -> str:
    return media_path.relative_to(media_dir.parent.parent).as_posix()


def _paths_match(left: Path, right: Path) -> bool:
    try:
        return left.resolve() == right.resolve()
    except OSError:
        return left.absolute() == right.absolute()
