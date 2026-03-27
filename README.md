# pptxcompressor

A minimal CLI tool that compresses `.pptx` files by:

- shrinking oversized raster images in `ppt/media`
- re-encoding supported embedded videos in `ppt/media`
- recompressing JPEG and PNG assets
- rebuilding the PowerPoint archive with maximum ZIP compression

It is intentionally simple: it handles image assets directly and uses `ffmpeg` for supported embedded videos. It does not rewrite slide XML or touch vector assets.

## Installation

```bash
cd pptxcompressor

python3 -m venv .venv
source .venv/bin/activate

python3 -m pip install --upgrade pip
python3 -m pip install .
```

If your decks contain embedded videos, install `ffmpeg` as well:

```bash
brew install ffmpeg
```

## Usage

```bash
# Default output: ./deck_compressed.pptx
pptxcompressor deck.pptx

# Explicit output path
pptxcompressor deck.pptx slim-deck.pptx

# More aggressive compression
pptxcompressor deck.pptx --max-dimension 1600 --jpeg-quality 76 --png-colors 128

# Also tune embedded video compression
pptxcompressor deck.pptx --video-max-dimension 960 --video-crf 30

# Overwrite an existing output file
pptxcompressor deck.pptx slim-deck.pptx --force

# Skip embedded video compression if ffmpeg is not installed
pptxcompressor deck.pptx --skip-video

# Show the biggest embedded media files and what happened to each
pptxcompressor deck.pptx --report
```

## Options

- `--max-dimension`: Longest side allowed for embedded raster images. Default: `1920`
- `--jpeg-quality`: JPEG export quality. Default: `82`
- `--png-colors`: Palette size used when quantizing PNGs. Default: `256`
- `--video-max-dimension`: Longest side allowed for supported embedded videos. Default: `1280`
- `--video-crf`: ffmpeg CRF for supported embedded videos. Default: `28`
- `--skip-video`: Skip embedded video compression
- `--report`: Print a per-file report for the largest embedded media assets
- `--report-limit`: Maximum number of report rows to print. Default: `10`
- `--force`, `-f`: Overwrite the output file if it already exists

If the optimized archive ends up larger than the original, the tool keeps the original bytes instead of making the file bigger.

## Notes

- Best results come from decks that contain large photos or screenshots.
- Supported video formats for in-place compression are `mp4`, `m4v`, and `mov`.
- Embedded video compression requires `ffmpeg` in `PATH` unless you pass `--skip-video`.
- `--report` lists embedded files under `ppt/media`, including unsupported ones, so you can see what still dominates size.
- Other audio, video, and vector assets are left untouched.
- The output remains a normal `.pptx` file.

## Development

```bash
python3 -m pip install -e '.[dev]'
pytest
```
