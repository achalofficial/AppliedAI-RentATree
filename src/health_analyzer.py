"""
health_analyzer.py
──────────────────
Sends each tree's photo to Claude claude-sonnet-4-6 (vision) and asks it to score
the tree on 7 agronomic health factors.  Results are returned as structured
JSON so they can be written directly to the Excel report.

Health factors scored (1–10, higher = healthier / better):
  1. Leaf color & tone
  2. Canopy density
  3. Disease signs  (anthracnose, powdery mildew, sooty mold …)
  4. Pest damage    (hoppers, borers, mealybugs …)
  5. Trunk / bark condition
  6. Branch structure
  7. Overall vigor

An overall_health_score (mean of the 7) and investment_rating
(HIGH ≥ 7.5 | MEDIUM ≥ 5.5 | LOW < 5.5) are also returned.
"""

import base64
import json
import time
from pathlib import Path

import anthropic
from tqdm import tqdm

# ── Claude model ──────────────────────────────────────────────────────────────
MODEL = "claude-sonnet-4-6"

# ── Vision prompt ─────────────────────────────────────────────────────────────
HEALTH_PROMPT = """You are an expert agricultural analyst specialising in mango tree health and investment potential.

Carefully examine the mango tree in this image and return a health assessment as **pure JSON only** (no markdown, no extra text).

Score each factor from 1 to 10 (10 = optimal):

| # | Factor               | 10 = …                                      | Low score signals …                                    |
|---|----------------------|---------------------------------------------|--------------------------------------------------------|
| 1 | leaf_color_score     | Deep, uniform, glossy green                 | Yellowing, pale/washed-out, mosaic patterns            |
| 2 | canopy_density_score | Full balanced dome; good light penetration  | Sparse / overcrowded / one-sided canopy                |
| 3 | disease_signs_score  | No lesions, coatings, or spots visible      | Anthracnose spots, powdery mildew, sooty mould         |
| 4 | pest_damage_score    | No damage visible                           | Hopper damage, borer holes, mealybug colonies          |
| 5 | trunk_bark_score     | Intact firm bark, no cracks or oozing       | Exit holes, gummy exudate, hollow areas                |
| 6 | branch_structure_score | 3-4 well-spaced balanced scaffold branches | Dead limbs, crossing branches, dieback from tips       |
| 7 | overall_vigor_score  | Active new-growth flushes, vigorous canopy  | Stressed, sparse, dormant                              |

Also assess:
- flowers_or_fruit_visible : true if any flower panicles or developing fruit are visible
- observations             : 1–2 sentences describing what you see

Calculate:
- overall_health_score : mean of the 7 numeric scores, rounded to 1 decimal
- investment_rating    : "HIGH" if overall_health_score >= 7.5 | "MEDIUM" if >= 5.5 | "LOW" otherwise

Return ONLY this JSON object (no wrapper, no explanation):
{
  "leaf_color_score": <int 1-10>,
  "canopy_density_score": <int 1-10>,
  "disease_signs_score": <int 1-10>,
  "pest_damage_score": <int 1-10>,
  "trunk_bark_score": <int 1-10>,
  "branch_structure_score": <int 1-10>,
  "overall_vigor_score": <int 1-10>,
  "flowers_or_fruit_visible": <true|false>,
  "observations": "<string>",
  "overall_health_score": <float>,
  "investment_rating": "<HIGH|MEDIUM|LOW>"
}"""


# ── Helpers ───────────────────────────────────────────────────────────────────

def _find_image(code: str, images_dir: Path) -> Path | None:
    """Return the image file path for a tree code, trying common extensions."""
    for ext in ("jpg", "jpeg", "JPG", "JPEG", "png", "PNG"):
        p = images_dir / f"{code}.{ext}"
        if p.exists():
            return p
    return None


def _encode_image(image_path: Path) -> tuple[str, str]:
    """Return (base64_data, media_type) for an image file."""
    ext = image_path.suffix.lower()
    media_map = {
        ".jpg":  "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png":  "image/png",
        ".gif":  "image/gif",
        ".webp": "image/webp",
    }
    media_type = media_map.get(ext, "image/jpeg")
    data = base64.standard_b64encode(image_path.read_bytes()).decode("utf-8")
    return data, media_type


def _strip_fences(text: str) -> str:
    """Remove markdown code fences if Claude wraps JSON in them."""
    text = text.strip()
    if text.startswith("```"):
        lines = text.split("\n")
        # drop first line (```json or ```) and last line (```)
        text = "\n".join(lines[1:-1]) if lines[-1].strip() == "```" else "\n".join(lines[1:])
    return text.strip()


# ── Core analysis function ────────────────────────────────────────────────────

def analyze_single_tree(
    tree: dict,
    images_dir: Path,
    client: anthropic.Anthropic,
    retries: int = 2,
) -> dict | None:
    """
    Analyze one tree's primary photo using Claude Vision.

    Returns a dict with all health scores, or None if analysis failed.
    """
    code = tree.get("treeCode", "")
    image_path = _find_image(code, images_dir)
    if image_path is None:
        return None

    for attempt in range(retries + 1):
        try:
            img_data, media_type = _encode_image(image_path)

            message = client.messages.create(
                model=MODEL,
                max_tokens=600,
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {
                                "type": "image",
                                "source": {
                                    "type": "base64",
                                    "media_type": media_type,
                                    "data": img_data,
                                },
                            },
                            {"type": "text", "text": HEALTH_PROMPT},
                        ],
                    }
                ],
            )

            raw = _strip_fences(message.content[0].text)
            result = json.loads(raw)
            result["tree_code"] = code
            return result

        except json.JSONDecodeError:
            if attempt < retries:
                time.sleep(2)
        except anthropic.RateLimitError:
            wait = 30 * (attempt + 1)
            print(f"\n  Rate limit – waiting {wait}s …")
            time.sleep(wait)
        except Exception as exc:
            if attempt == retries:
                print(f"\n  ERROR on {code}: {exc}")
            else:
                time.sleep(5)

    return None


def analyze_tree_health(
    trees: list[dict],
    images_dir: Path,
    api_key: str,
    delay: float = 1.0,
) -> list[dict]:
    """
    Analyze all trees and return a list of health assessment dicts.

    Parameters
    ----------
    trees       : list of tree dicts from the API
    images_dir  : directory containing downloaded images
    api_key     : Anthropic API key
    delay       : seconds to pause between API calls (rate-limit safety)
    """
    client = anthropic.Anthropic(api_key=api_key)
    results: list[dict] = []
    failed: list[str] = []

    for tree in tqdm(trees, desc="  Analyzing", unit="tree"):
        result = analyze_single_tree(tree, images_dir, client)
        if result:
            results.append(result)
        else:
            failed.append(tree.get("treeCode", "?"))
        time.sleep(delay)

    if failed:
        print(f"\n  Could not analyze {len(failed)} trees: {failed}")

    return results
