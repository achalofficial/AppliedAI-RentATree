"""
api_client.py
─────────────
Fetches all available mango tree listings from the RentATree public API.
"""

import json
import urllib.request

API_URL = "https://rentatree.in/api/trees"
HEADERS = {"User-Agent": "Mozilla/5.0 RentATree-Analyzer/1.0"}


def fetch_trees() -> list[dict]:
    """
    Fetch all available trees from the RentATree API.

    Returns
    -------
    list[dict]
        Each dict contains: treeCode, name, classification, priceGroup,
        images (list of signed S3 URLs), location, etc.
    """
    req = urllib.request.Request(API_URL, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as resp:
        payload = json.loads(resp.read())

    # API returns data under "data" or "trees" key
    trees = payload.get("data", payload.get("trees", []))
    return trees
