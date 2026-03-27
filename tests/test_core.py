"""Tests for PPTX compression."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from unittest.mock import MagicMock, patch
import zipfile

from PIL import Image, ImageDraw
import pytest
from typer.testing import CliRunner

from pptxcompressor.cli import app
from pptxcompressor.core import CompressionError, CompressionResult, MediaReportEntry, compress_pptx

runner = CliRunner()


def test_compress_pptx_reduces_archive_size(tmp_path: Path) -> None:
    """A deck with oversized images should shrink after compression."""

    input_path = tmp_path / "deck.pptx"
    output_path = tmp_path / "deck_compressed.pptx"
    _write_fixture_pptx(input_path)

    result = compress_pptx(
        input_path=input_path,
        output_path=output_path,
        max_dimension=1200,
        jpeg_quality=72,
        png_colors=96,
    )

    assert output_path.exists()
    assert result.media_files_seen == 2
    assert result.image_files_seen == 2
    assert result.video_files_seen == 0
    assert result.media_files_changed >= 1
    assert len(result.media_report) == 2
    assert {entry.path for entry in result.media_report} == {
        "ppt/media/image1.jpg",
        "ppt/media/image2.png",
    }
    assert result.compressed_size < result.original_size
    assert result.bytes_saved > 0

    with zipfile.ZipFile(output_path, "r") as archive:
        assert "ppt/media/image1.jpg" in archive.namelist()
        assert "ppt/media/image2.png" in archive.namelist()

        with archive.open("ppt/media/image1.jpg") as image_file:
            with Image.open(BytesIO(image_file.read())) as image:
                assert max(image.size) <= 1200


def test_compress_pptx_rejects_missing_input(tmp_path: Path) -> None:
    """Missing input should fail with a helpful error."""

    with pytest.raises(CompressionError, match="Input file not found"):
        compress_pptx(tmp_path / "missing.pptx", tmp_path / "out.pptx")


def test_compress_pptx_requires_force_for_existing_output(tmp_path: Path) -> None:
    """Existing output files should not be overwritten implicitly."""

    input_path = tmp_path / "deck.pptx"
    output_path = tmp_path / "deck_compressed.pptx"
    _write_fixture_pptx(input_path)
    output_path.write_bytes(b"existing")

    with pytest.raises(CompressionError, match="Output file already exists"):
        compress_pptx(input_path, output_path)


def test_compress_pptx_requires_force_for_in_place_output(tmp_path: Path) -> None:
    """Using the same path for input and output should also require overwrite=True."""

    input_path = tmp_path / "deck.pptx"
    _write_fixture_pptx(input_path)

    with pytest.raises(CompressionError, match="Output file already exists"):
        compress_pptx(input_path, input_path)


@patch("pptxcompressor.core.subprocess.run")
@patch("pptxcompressor.core.shutil.which")
def test_compress_pptx_compresses_supported_videos(
    mock_which: MagicMock,
    mock_subprocess: MagicMock,
    tmp_path: Path,
) -> None:
    """Supported embedded videos should be re-encoded through ffmpeg."""

    input_path = tmp_path / "deck-video.pptx"
    output_path = tmp_path / "deck-video_compressed.pptx"
    _write_fixture_pptx(input_path, include_images=False, include_video=True)
    mock_which.return_value = "/usr/bin/ffmpeg"

    def fake_run(command: list[str], capture_output: bool, text: bool, check: bool) -> MagicMock:
        del capture_output, text, check
        Path(command[-1]).write_bytes(b"compressed-video")
        result = MagicMock()
        result.returncode = 0
        result.stdout = ""
        result.stderr = ""
        return result

    mock_subprocess.side_effect = fake_run

    result = compress_pptx(input_path=input_path, output_path=output_path)

    assert output_path.exists()
    assert result.media_files_seen == 1
    assert result.video_files_seen == 1
    assert result.video_files_changed == 1
    assert result.image_files_seen == 0

    with zipfile.ZipFile(output_path, "r") as archive:
        assert archive.read("ppt/media/video1.mp4") == b"compressed-video"


@patch("pptxcompressor.core.shutil.which", return_value=None)
def test_compress_pptx_requires_ffmpeg_for_supported_videos(
    mock_which: MagicMock,
    tmp_path: Path,
) -> None:
    """Video compression should fail clearly when ffmpeg is unavailable."""

    del mock_which
    input_path = tmp_path / "deck-video.pptx"
    output_path = tmp_path / "deck-video_compressed.pptx"
    _write_fixture_pptx(input_path, include_images=False, include_video=True)

    with pytest.raises(CompressionError, match="ffmpeg"):
        compress_pptx(input_path=input_path, output_path=output_path)


@patch("pptxcompressor.core.shutil.which", return_value=None)
def test_compress_pptx_can_skip_supported_videos(
    mock_which: MagicMock,
    tmp_path: Path,
) -> None:
    """Skipping video compression should keep the tool usable without ffmpeg."""

    del mock_which
    input_path = tmp_path / "deck-video.pptx"
    output_path = tmp_path / "deck-video_compressed.pptx"
    _write_fixture_pptx(input_path, include_images=False, include_video=True)

    result = compress_pptx(
        input_path=input_path,
        output_path=output_path,
        skip_video=True,
    )

    assert output_path.exists()
    assert result.video_files_seen == 1
    assert result.video_files_changed == 0
    assert result.media_files_changed == 0
    assert result.media_report[0].status == "skipped"
    assert result.media_report[0].path == "ppt/media/video1.mp4"


def test_compress_pptx_report_includes_unsupported_media(tmp_path: Path) -> None:
    """Other embedded media should still appear in the report."""

    input_path = tmp_path / "deck-audio.pptx"
    output_path = tmp_path / "deck-audio_compressed.pptx"
    _write_fixture_pptx(input_path, include_images=False, include_audio=True)

    result = compress_pptx(input_path=input_path, output_path=output_path)

    assert output_path.exists()
    assert result.media_files_seen == 1
    assert len(result.media_report) == 1
    assert result.media_report[0].path == "ppt/media/audio1.mp3"
    assert result.media_report[0].media_kind == "other"
    assert result.media_report[0].status == "unsupported"


def test_cli_report_prints_top_media(tmp_path: Path) -> None:
    """The CLI should print the report table when requested."""

    input_path = tmp_path / "deck.pptx"
    input_path.write_bytes(b"deck")

    fake_result = CompressionResult(
        input_path=input_path,
        output_path=tmp_path / "deck_compressed.pptx",
        original_size=1_000_000,
        compressed_size=300_000,
        media_files_seen=3,
        image_files_seen=1,
        image_files_changed=1,
        video_files_seen=1,
        video_files_changed=1,
        media_report=[
            MediaReportEntry(
                path="ppt/media/video1.mp4",
                media_kind="video",
                original_size=800_000,
                compressed_size=120_000,
                status="compressed",
            ),
            MediaReportEntry(
                path="ppt/media/audio1.mp3",
                media_kind="other",
                original_size=150_000,
                compressed_size=150_000,
                status="unsupported",
            ),
        ],
    )

    with patch("pptxcompressor.cli.compress_pptx", return_value=fake_result):
        result = runner.invoke(app, [str(input_path), "--report", "--report-limit", "1"])

    assert result.exit_code == 0
    assert "Top embedded media (1/2):" in result.stdout
    assert "ppt/media/video1.mp4 [video]" in result.stdout
    assert "ppt/media/audio1.mp3" not in result.stdout


def _write_fixture_pptx(
    path: Path,
    *,
    include_images: bool = True,
    include_video: bool = False,
    include_audio: bool = False,
) -> None:
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
        archive.writestr(
            "[Content_Types].xml",
            _content_types_xml(include_video=include_video, include_audio=include_audio),
        )
        archive.writestr("ppt/presentation.xml", "<presentation/>")
        archive.writestr("ppt/slides/slide1.xml", "<slide/>")
        if include_images:
            archive.writestr("ppt/media/image1.jpg", _build_large_jpeg())
            archive.writestr("ppt/media/image2.png", _build_large_png())
        if include_video:
            archive.writestr("ppt/media/video1.mp4", _build_fake_video())
        if include_audio:
            archive.writestr("ppt/media/audio1.mp3", _build_fake_audio())


def _content_types_xml(*, include_video: bool = False, include_audio: bool = False) -> str:
    video_type = '  <Default Extension="mp4" ContentType="video/mp4"/>\n' if include_video else ""
    audio_type = '  <Default Extension="mp3" ContentType="audio/mpeg"/>\n' if include_audio else ""
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
{video_type}{audio_type}  <Default Extension="xml" ContentType="application/xml"/>
</Types>
"""


def _build_large_jpeg() -> bytes:
    image = Image.effect_noise((2600, 1800), 96).convert("RGB")
    buffer = BytesIO()
    image.save(buffer, format="JPEG", quality=96, optimize=False)
    return buffer.getvalue()


def _build_large_png() -> bytes:
    image = Image.new("RGB", (2200, 1400), "white")
    draw = ImageDraw.Draw(image)

    colors = [
        (0, 93, 130),
        (36, 123, 160),
        (255, 193, 7),
        (239, 71, 111),
        (6, 214, 160),
    ]

    for index, x in enumerate(range(0, 2200, 110)):
        draw.rectangle((x, 0, min(x + 54, 2199), 1399), fill=colors[index % len(colors)])

    for y in range(0, 1400, 140):
        draw.text((60, y + 40), f"Section {y // 140 + 1}", fill=(20, 20, 20))

    buffer = BytesIO()
    image.save(buffer, format="PNG", optimize=False)
    return buffer.getvalue()


def _build_fake_video() -> bytes:
    return (b"FAKE-MP4-DATA" * 1024)[:8192]


def _build_fake_audio() -> bytes:
    return (b"FAKE-MP3-DATA" * 1024)[:8192]
