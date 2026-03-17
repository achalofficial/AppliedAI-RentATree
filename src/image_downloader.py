"""
image_downloader.py
───────────────────
Downloads the first (primary) photo for each tree from the signed S3 URLs
returned by the RentATree API.  Already-downloaded images are skipped so
the script can be re-run safely.
"""

import time
import urllib.request
from pathlib import Path

from tqdm import tqdm


def download_images(
    trees: list[dict],
    images_dir: Path,
    delay: float = 0.1,
) -> None:
    """
    Download the primary image for every tree that doesn't already have one.

    Parameters
    ----------
    trees       : list of tree dicts from the API
    images_dir  : directory where images are saved as {treeCode}.{ext}
    delay       : seconds to wait between requests (be polite to the server)
    """
    images_dir.mkdir(parents=True, exist_ok=True)

    pending: list[tuple[str, str, Path]] = []
    for tree in trees:
        code = tree.get("treeCode", "")
        imgs = tree.get("images", [])
        if not imgs:
            continue

        url = imgs[0]
        ext = url.split("?")[0].rsplit(".", 1)[-1].lower()
        dest = images_dir / f"{code}.{ext}"

        if not dest.exists():
            pending.append((code, url, dest))

    if not pending:
        print(f"      All {len(trees)} images already present – nothing to download.")
        return

    print(f"      Downloading {len(pending)} new images …")
    failed: list[tuple[str, str]] = []

    for code, url, dest in tqdm(pending, desc="  Downloading", unit="img"):
        try:
            req = urllib.request.Request(
                url, headers={"User-Agent": "Mozilla/5.0"}
            )
            with urllib.request.urlopen(req, timeout=20) as resp:
                dest.write_bytes(resp.read())
            time.sleep(delay)
        except Exception as exc:
            failed.append((code, str(exc)))

    if failed:
        print(f"\n      WARNING – {len(failed)} images could not be downloaded:")
        for code, err in failed:
            print(f"        {code}: {err}")
    else:
        print(f"      Done – {len(pending)} images saved to {images_dir}")
