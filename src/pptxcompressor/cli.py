"""CLI entrypoint for pptxcompressor."""

from __future__ import annotations

from pathlib import Path

import typer

from pptxcompressor.core import CompressionError, CompressionResult, MediaReportEntry, compress_pptx, format_bytes

app = typer.Typer(
    name="pptxcompressor",
    help="Compress .pptx files by shrinking oversized embedded images and supported videos.",
    add_completion=False,
)


@app.command()
def main(
    input_path: Path = typer.Argument(
        ...,
        exists=True,
        dir_okay=False,
        readable=True,
        help="Path to the input .pptx file",
    ),
    output_path: Path | None = typer.Argument(
        None,
        help="Optional output .pptx path. Defaults to INPUT_compressed.pptx",
    ),
    max_dimension: int = typer.Option(
        1920,
        "--max-dimension",
        min=256,
        help="Maximum size of the longest side for embedded raster images",
    ),
    jpeg_quality: int = typer.Option(
        82,
        "--jpeg-quality",
        min=40,
        max=95,
        help="JPEG export quality",
    ),
    png_colors: int = typer.Option(
        256,
        "--png-colors",
        min=16,
        max=256,
        help="Palette size used when quantizing PNG images",
    ),
    video_max_dimension: int = typer.Option(
        1280,
        "--video-max-dimension",
        min=144,
        help="Maximum size of the longest side for supported embedded videos",
    ),
    video_crf: int = typer.Option(
        28,
        "--video-crf",
        min=0,
        max=51,
        help="ffmpeg CRF value for supported embedded videos; higher means smaller and lower quality",
    ),
    skip_video: bool = typer.Option(
        False,
        "--skip-video",
        help="Skip embedded video compression even if supported video files are present",
    ),
    report: bool = typer.Option(
        False,
        "--report",
        help="Print a per-file report for the largest embedded media assets",
    ),
    report_limit: int = typer.Option(
        10,
        "--report-limit",
        min=1,
        help="Maximum number of report rows to print",
    ),
    force: bool = typer.Option(
        False,
        "--force",
        "-f",
        help="Overwrite the output file if it already exists",
    ),
) -> None:
    """Compress a PowerPoint deck in place or to a new file."""

    destination = output_path or input_path.with_name(f"{input_path.stem}_compressed{input_path.suffix}")

    try:
        result = compress_pptx(
            input_path=input_path,
            output_path=destination,
            max_dimension=max_dimension,
            jpeg_quality=jpeg_quality,
            png_colors=png_colors,
            video_max_dimension=video_max_dimension,
            video_crf=video_crf,
            skip_video=skip_video,
            overwrite=force,
        )
    except CompressionError as exc:
        typer.echo(f"Error: {exc}", err=True)
        raise typer.Exit(code=1) from exc

    status = (
        "kept original archive because the optimized output was larger"
        if result.used_original
        else "compressed"
    )

    typer.echo(
        f"{status}: {result.input_path.name} -> {result.output_path.name} | "
        f"{format_bytes(result.original_size)} -> {format_bytes(result.compressed_size)} | "
        f"saved {format_bytes(result.bytes_saved)} ({result.reduction_ratio:.1%}) | "
        f"updated {result.media_files_changed}/{result.media_files_seen} media files "
        f"(images {result.image_files_changed}/{result.image_files_seen}, "
        f"videos {result.video_files_changed}/{result.video_files_seen})"
    )

    if report:
        _print_report(result, limit=report_limit)


def _print_report(result: CompressionResult, *, limit: int) -> None:
    entries = sorted(
        result.media_report,
        key=lambda entry: (entry.bytes_saved, entry.original_size, entry.path),
        reverse=True,
    )

    typer.echo("")
    typer.echo(f"Top embedded media ({min(limit, len(entries))}/{len(entries)}):")

    if not entries:
        typer.echo("  no embedded media found under ppt/media")
        return

    if result.used_original:
        typer.echo("  note: the original archive was kept, so these are attempted per-file reductions")

    for entry in entries[:limit]:
        typer.echo(f"  {_format_report_entry(entry)}")


def _format_report_entry(entry: MediaReportEntry) -> str:
    summary = (
        f"{entry.path} [{entry.media_kind}] | "
        f"{format_bytes(entry.original_size)} -> {format_bytes(entry.compressed_size)} | "
        f"saved {format_bytes(entry.bytes_saved)} ({entry.reduction_ratio:.1%})"
    )

    status_suffix = {
        "compressed": "compressed",
        "unchanged": "no smaller result",
        "skipped": "skipped",
        "unsupported": "unsupported",
        "unreadable": "unreadable",
    }.get(entry.status, entry.status)

    return f"{summary} | {status_suffix}"
