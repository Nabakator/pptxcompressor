"""pptxcompressor: A minimal CLI tool for shrinking PPTX files and embedded media."""

from __future__ import annotations

from pptxcompressor.core import CompressionError, CompressionResult, MediaReportEntry, compress_pptx

__version__ = "0.1.0"
__all__ = ["CompressionError", "CompressionResult", "MediaReportEntry", "compress_pptx"]
