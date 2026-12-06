"""Find the images pasted into a page, from OneNote for Mac's local cache. Everything happens on-device.

How the pieces connect (reverse-engineered 2026-12-05, OneNote for Mac 16.x):
  * Pasted images are stored as their own cache blobs (plain PNG/JPEG/GIF files named *.bin).
  * The cache's index file (cache/00000001.bin) has records  [16-byte id][ff ff ff ff][SHA-1 of the image].
  * A page's blob refers to each image as  [16-byte id][file extension in UTF-16, e.g. ".png"].
So: page blob -> ids before ".png"/".jpg"/... -> SHA-1 via the index -> image blob with that hash.
64x64 images are OneNote's file-attachment icons and are skipped.
"""

from __future__ import annotations

import hashlib
import io
import re
import threading
from dataclasses import dataclass
from pathlib import Path

import mmap
import uuid

from . import cache_ink
from .cache_ink import CACHE_DIR, _read_stable

IMAGE_MAGIC = (b"\x89PNG", b"\xff\xd8\xff", b"GIF8")
INDEX_FILES = ("00000001.bin", "00000000.bin", "00000002.bin")
_EXT = re.compile(
    b"|".join(re.escape(e.encode("utf-16-le")) for e in
              (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".heic"))
)
ICON_MAX_PX = 64

_lock = threading.Lock()
_hashes: dict[Path, tuple[tuple[int, int], bytes | None]] = {}  # path -> (sig, sha1 or None if not an image)
_id_map: tuple[tuple, dict[bytes, Path]] | None = None  # (state, image id -> image blob)


def _sig(p: Path) -> tuple[int, int] | None:
    try:
        st = p.stat()
        return (st.st_mtime_ns, st.st_size)
    except OSError:
        return None


def _image_hashes(cache_dir: Path) -> dict[bytes, Path]:
    out: dict[bytes, Path] = {}
    for f in cache_ink.cache_files(cache_dir):
        sig = _sig(f)
        if sig is None:
            continue
        cached = _hashes.get(f)
        if not cached or cached[0] != sig:
            try:
                with open(f, "rb") as fh:
                    head = fh.read(4)
                    digest = None
                    if head.startswith(IMAGE_MAGIC):
                        fh.seek(0)
                        digest = hashlib.sha1(fh.read()).digest()
            except OSError:
                continue
            cached = (sig, digest)
            _hashes[f] = cached
        if cached[1]:
            out[cached[1]] = f
    for gone in [p for p in _hashes if p.parent in (cache_dir, cache_dir / "tmp") and not p.exists()]:
        del _hashes[gone]
    return out


def _ids(cache_dir: Path) -> dict[bytes, Path]:
    global _id_map
    sha_to_file = _image_hashes(cache_dir)
    state = tuple(_sig(cache_dir / n) for n in INDEX_FILES) + (len(sha_to_file),)
    if _id_map and _id_map[0] == state:
        return _id_map[1]
    mapping: dict[bytes, Path] = {}
    for name in INDEX_FILES:
        try:
            blob = (cache_dir / name).read_bytes()
        except OSError:
            continue
        for digest, f in sha_to_file.items():
            i = blob.find(digest)
            while i != -1:
                if i >= 20 and blob[i - 4 : i] == b"\xff\xff\xff\xff":
                    mapping[blob[i - 20 : i - 4]] = f
                i = blob.find(digest, i + 1)
    _id_map = (state, mapping)
    return mapping


def warm_up(cache_dir: Path = CACHE_DIR) -> None:
    try:
        with _lock:
            _ids(cache_dir)
    except Exception:
        pass


def _page_blob_with_images(page_guid: str, title: str, cache_dir: Path) -> bytes | None:
    """Newest object blob with this page's id and title that refers to at least one image file.
    (Section page lists also contain page ids and titles, but never image references.)"""
    try:
        key = uuid.UUID(page_guid.strip("{}")).bytes_le
    except ValueError:
        return None
    title_key = title.strip().encode("utf-16-le") if title.strip() else None
    with cache_ink._lock:
        files = cache_ink._object_files(cache_dir, ("ink", "other"))
    any_match = False
    for f, _sig, _ in files:
        try:
            with open(f, "rb") as fh, mmap.mmap(fh.fileno(), 0, access=mmap.ACCESS_READ) as mm:
                if mm.find(key) == -1 or (title_key and mm.find(title_key) == -1):
                    continue
                any_match = True
                if not _EXT.search(mm):
                    continue
        except (OSError, ValueError):
            continue
        return _read_stable(f)
    return b"" if any_match else None


@dataclass
class PastedImage:
    path: Path
    width: int
    height: int


def page_images(page_guid: str, title: str = "", cache_dir: Path = CACHE_DIR) -> list[PastedImage] | None:
    """Images pasted on the page, in the order the page refers to them. None if the page's blob
    isn't in the cache."""
    from PIL import Image

    data = _page_blob_with_images(page_guid, title, cache_dir)
    if data is None:
        return None
    with _lock:
        ids = _ids(cache_dir)
    out: list[PastedImage] = []
    seen: set[Path] = set()
    for m in _EXT.finditer(data):
        f = ids.get(data[m.start() - 16 : m.start()])
        if f is None or f in seen:
            continue
        seen.add(f)
        try:
            with Image.open(f) as im:
                w, h = im.size
        except Exception:
            continue
        if w <= ICON_MAX_PX and h <= ICON_MAX_PX:
            continue  # attachment icon
        out.append(PastedImage(f, w, h))
    return out


def encode_for_agent(img: PastedImage, max_px: int = 1400) -> tuple[bytes, str]:
    """Downscale big images and keep payloads small: PNG if that's already compact (screenshots of
    text), otherwise JPEG on a white background. Returns (bytes, format)."""
    from PIL import Image

    with Image.open(img.path) as im:
        im.load()
        if max(im.size) > max_px:
            im.thumbnail((max_px, max_px))
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            rgba = im.convert("RGBA")
            flat = Image.new("RGB", rgba.size, "white")
            flat.paste(rgba, mask=rgba.getchannel("A"))
        else:
            flat = im.convert("RGB")
        png = io.BytesIO()
        flat.save(png, "PNG", optimize=True)
        if png.tell() <= 150_000:
            return png.getvalue(), "png"
        jpg = io.BytesIO()
        flat.save(jpg, "JPEG", quality=82, optimize=True)
        return jpg.getvalue(), "jpeg"
