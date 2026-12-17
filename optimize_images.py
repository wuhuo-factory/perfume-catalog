#!/usr/bin/env python3
"""
Self-hosted image optimizer for perfume-catalog (SHA-256 fingerprint tracking):
1. Tracks SHA-256 fingerprints of every ./images/*.webp in ./images/thumbs/.manifest.json,
   so replacing an existing image with the same filename is detected even in CI checkouts
   where file modification timestamps are reset.
2. Compresses oversized full-res images in ./images/ (>900px or >120KB) while keeping detail.
3. Generates ultra-light 320x320 WebP thumbnails in ./images/thumbs/ and cleans up orphans.
4. Automatically enables USE_LOCAL_THUMBS = true in index.html once thumbnails are ready.
"""
import hashlib
from io import BytesIO
import json
from pathlib import Path
import re
from PIL import Image

IMAGES_DIR = Path("images")
THUMBS_DIR = IMAGES_DIR / "thumbs"
MANIFEST_FILENAME = ".manifest.json"
LEGACY_SPEC_FILENAME = ".spec"
INDEX_HTML = Path("index.html")

THUMB_MAX_PX = 320
THUMB_QUALITY = 72
MAIN_MAX_PX = 900
MAIN_QUALITY = 80
MAIN_SIZE_THRESHOLD_BYTES = 120 * 1024
SPEC_VERSION = f"{THUMB_MAX_PX}_q{THUMB_QUALITY}"


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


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


def load_manifest(manifest_path: Path) -> dict:
    if not manifest_path.exists():
        return {"spec": "", "files": {}}
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("files"), dict):
            return {
                "spec": str(data.get("spec", "")),
                "files": {str(k): str(v) for k, v in data["files"].items()},
            }
    except Exception:
        pass
    return {"spec": "", "files": {}}


def save_manifest_if_changed(manifest_path: Path, payload: dict) -> bool:
    serialized = json.dumps(payload, ensure_ascii=True, indent=2, sort_keys=True) + "\n"
    if manifest_path.exists():
        try:
            if manifest_path.read_text(encoding="utf-8") == serialized:
                return False
        except Exception:
            pass
    manifest_path.write_text(serialized, encoding="utf-8")
    return True


def optimize_repository_images(
    images_dir: Path = IMAGES_DIR,
    thumbs_dir: Path = THUMBS_DIR,
    index_html: Path = INDEX_HTML,
) -> dict:
    if not images_dir.exists():
        raise FileNotFoundError(f"Images directory not found: {images_dir}")

    thumbs_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = thumbs_dir / MANIFEST_FILENAME
    legacy_spec_path = thumbs_dir / LEGACY_SPEC_FILENAME

    prev_manifest = load_manifest(manifest_path)
    prev_files = prev_manifest["files"]
    force_rebuild_thumbs = prev_manifest["spec"] != SPEC_VERSION

    source_files = sorted(
        p for p in images_dir.iterdir()
        if p.is_file() and p.suffix.lower() == ".webp"
    )
    source_names = {p.name for p in source_files}
    next_files: dict[str, str] = {}

    stats = {
        "scanned": len(source_files),
        "main_compressed": 0,
        "main_bytes_saved": 0,
        "thumbs_new": 0,
        "thumbs_updated": 0,
        "thumbs_skipped": 0,
        "thumbs_removed": 0,
        "errors": 0,
    }

    for src in source_files:
        thumb_path = thumbs_dir / src.name
        try:
            raw_bytes = src.read_bytes()
            orig_size = len(raw_bytes)
            current_hash = sha256_bytes(raw_bytes)
            prev_hash = prev_files.get(src.name)

            hash_changed = prev_hash != current_hash
            thumb_missing = not thumb_path.exists()

            if not force_rebuild_thumbs and not hash_changed and not thumb_missing:
                next_files[src.name] = current_hash
                stats["thumbs_skipped"] += 1
                continue

            with Image.open(BytesIO(raw_bytes)) as im:
                w, h = im.size
                needs_main_opt = (
                    max(w, h) > MAIN_MAX_PX or orig_size > MAIN_SIZE_THRESHOLD_BYTES
                )
                rgb = normalize_rgb(im)

                if needs_main_opt:
                    main_copy = rgb.copy()
                    if max(main_copy.size) > MAIN_MAX_PX:
                        main_copy.thumbnail((MAIN_MAX_PX, MAIN_MAX_PX), Image.Resampling.LANCZOS)
                    new_bytes = encode_webp_bytes(main_copy, MAIN_QUALITY)
                    if len(new_bytes) < orig_size:
                        src.write_bytes(new_bytes)
                        current_hash = sha256_bytes(new_bytes)
                        stats["main_compressed"] += 1
                        stats["main_bytes_saved"] += orig_size - len(new_bytes)

                thumb_copy = rgb.copy()
                thumb_copy.thumbnail((THUMB_MAX_PX, THUMB_MAX_PX), Image.Resampling.LANCZOS)
                thumb_bytes = encode_webp_bytes(thumb_copy, THUMB_QUALITY)
                thumb_path.write_bytes(thumb_bytes)

            next_files[src.name] = current_hash
            if prev_hash is not None and hash_changed:
                stats["thumbs_updated"] += 1
            else:
                stats["thumbs_new"] += 1
        except Exception as exc:
            stats["errors"] += 1
            if src.name in prev_files:
                next_files[src.name] = prev_files[src.name]
            print(f"[WARN] Failed to process {src.name}: {exc}")

    # Remove orphaned thumbnails whose source image was deleted from ./images/
    for existing_thumb in sorted(thumbs_dir.iterdir()):
        if existing_thumb.is_file() and existing_thumb.suffix.lower() == ".webp":
            if existing_thumb.name not in source_names:
                existing_thumb.unlink(missing_ok=True)
                stats["thumbs_removed"] += 1

    # Clean up legacy .spec file now superseded by .manifest.json
    if legacy_spec_path.exists():
        legacy_spec_path.unlink(missing_ok=True)

    if stats["scanned"] > 0:
        save_manifest_if_changed(
            manifest_path,
            {"spec": SPEC_VERSION, "files": next_files},
        )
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
        f"thumbs_new={stats['thumbs_new']} | "
        f"thumbs_updated={stats['thumbs_updated']} | "
        f"thumbs_skipped={stats['thumbs_skipped']} | "
        f"thumbs_removed={stats['thumbs_removed']} | "
        f"errors={stats['errors']}"
    )
    return stats


if __name__ == "__main__":
    optimize_repository_images()
