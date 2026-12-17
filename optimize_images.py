#!/usr/bin/env python3
"""
Self-hosted image optimizer for perfume-catalog:
1. Generates ultra-light 320x320 WebP thumbnails (~8-18 KB) in ./images/thumbs/ for instant grid display.
2. Compresses oversized full-res images in ./images/ (>900px or >120KB) for fast modal zoom.
3. Automatically enables USE_LOCAL_THUMBS = true in index.html once thumbnails are ready.
"""
from io import BytesIO
from pathlib import Path
import re
from PIL import Image

IMAGES_DIR = Path("images")
THUMBS_DIR = IMAGES_DIR / "thumbs"
INDEX_HTML = Path("index.html")

THUMB_MAX_PX = 320
THUMB_QUALITY = 72
MAIN_MAX_PX = 900
MAIN_QUALITY = 80
MAIN_SIZE_THRESHOLD_BYTES = 120 * 1024
SPEC_VERSION = f"{THUMB_MAX_PX}_q{THUMB_QUALITY}"


def normalize_rgb(img: Image.Image) -> Image.Image:
    if img.mode in ("RGBA", "LA", "P"):
        bg = Image.new("RGB", img.size, (255, 255, 255))
        if img.mode == "P":
            img = img.convert("RGBA")
        bg.paste(img, mask=img.split()[-1])
        return bg
    if img.mode != "RGB":
        return img.convert("RGB")
    return img


def encode_webp_bytes(img: Image.Image, quality: int) -> bytes:
    buf = BytesIO()
    img.save(buf, format="WEBP", quality=quality, method=6)
    return buf.getvalue()


def optimize_repository_images(
    images_dir: Path = IMAGES_DIR,
    thumbs_dir: Path = THUMBS_DIR,
    index_html: Path = INDEX_HTML,
) -> dict:
    if not images_dir.exists():
        raise FileNotFoundError(f"Images directory not found: {images_dir}")

    thumbs_dir.mkdir(parents=True, exist_ok=True)
    spec_file = thumbs_dir / ".spec"
    force_rebuild_thumbs = (
        not spec_file.exists() or spec_file.read_text(encoding="utf-8").strip() != SPEC_VERSION
    )

    source_files = sorted(
        p for p in images_dir.iterdir()
        if p.is_file() and p.suffix.lower() == ".webp"
    )

    stats = {
        "scanned": len(source_files),
        "main_compressed": 0,
        "main_bytes_saved": 0,
        "thumbs_generated": 0,
        "thumbs_skipped": 0,
        "errors": 0,
    }

    for src in source_files:
        thumb_path = thumbs_dir / src.name
        try:
            orig_size = src.stat().st_size
            with Image.open(src) as im:
                w, h = im.size
                needs_main_opt = (
                    max(w, h) > MAIN_MAX_PX or orig_size > MAIN_SIZE_THRESHOLD_BYTES
                )
                needs_thumb = (
                    force_rebuild_thumbs
                    or not thumb_path.exists()
                    or thumb_path.stat().st_mtime < src.stat().st_mtime
                )

                if not needs_main_opt and not needs_thumb:
                    stats["thumbs_skipped"] += 1
                    continue

                rgb = normalize_rgb(im)

                if needs_main_opt:
                    main_copy = rgb.copy()
                    if max(main_copy.size) > MAIN_MAX_PX:
                        main_copy.thumbnail((MAIN_MAX_PX, MAIN_MAX_PX), Image.Resampling.LANCZOS)
                    new_bytes = encode_webp_bytes(main_copy, MAIN_QUALITY)
                    if len(new_bytes) < orig_size:
                        src.write_bytes(new_bytes)
                        stats["main_compressed"] += 1
                        stats["main_bytes_saved"] += orig_size - len(new_bytes)
                        needs_thumb = True

                if needs_thumb:
                    thumb_copy = rgb.copy()
                    thumb_copy.thumbnail((THUMB_MAX_PX, THUMB_MAX_PX), Image.Resampling.LANCZOS)
                    thumb_bytes = encode_webp_bytes(thumb_copy, THUMB_QUALITY)
                    thumb_path.write_bytes(thumb_bytes)
                    stats["thumbs_generated"] += 1
                else:
                    stats["thumbs_skipped"] += 1
        except Exception as exc:
            stats["errors"] += 1
            print(f"[WARN] Failed to process {src.name}: {exc}")

    if stats["scanned"] > 0:
        spec_file.write_text(SPEC_VERSION + "\n", encoding="utf-8")
        if index_html.exists():
            html = index_html.read_text(encoding="utf-8")
            updated = re.sub(
                r"const USE_LOCAL_THUMBS\s*=\s*false\s*;",
                "const USE_LOCAL_THUMBS = true;",
                html,
                count=1,
            )
            if updated != html:
                index_html.write_text(updated, encoding="utf-8")
                print("[OK] Enabled USE_LOCAL_THUMBS = true in index.html")

    saved_mb = stats["main_bytes_saved"] / (1024 * 1024)
    print(
        f"[OK] Scanned={stats['scanned']} | "
        f"main_compressed={stats['main_compressed']} (saved {saved_mb:.2f} MB) | "
        f"thumbs_generated={stats['thumbs_generated']} | "
        f"thumbs_skipped={stats['thumbs_skipped']} | "
        f"errors={stats['errors']}"
    )
    return stats


if __name__ == "__main__":
    optimize_repository_images()
