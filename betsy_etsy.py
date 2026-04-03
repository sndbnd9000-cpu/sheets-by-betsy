#!/usr/bin/env python3
"""betsy_etsy.py — Etsy API v3 integration for Betsy.

Loads ETSY_API_KEY and ETSY_SHOP_ID from ~/.env.
Default shop: SheetsByBetsy
"""

import os
import sys
from pathlib import Path

import requests

# ---------------------------------------------------------------------------
# Environment
# ---------------------------------------------------------------------------

_ENV_PATH = Path.home() / ".env"


def _load_dotenv(path: Path) -> None:
    if not path.exists():
        return
    with open(path) as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, _, value = line.partition("=")
            value = value.strip().strip('"').strip("'")
            os.environ.setdefault(key.strip(), value)


_load_dotenv(_ENV_PATH)

ETSY_API_KEY = os.environ.get("ETSY_API_KEY", "")
ETSY_SHOP_ID = os.environ.get("ETSY_SHOP_ID", "SheetsByBetsy")
ETSY_BASE    = "https://openapi.etsy.com/v3/application"

# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------


def _headers() -> dict:
    return {"x-api-key": ETSY_API_KEY, "Accept": "application/json"}


def _raise_for(resp: requests.Response, context: str) -> None:
    if not resp.ok:
        raise RuntimeError(
            f"Etsy API error during {context}: {resp.status_code} {resp.text[:400]}"
        )


# ---------------------------------------------------------------------------
# Public functions
# ---------------------------------------------------------------------------


def create_listing(
    title: str,
    description: str,
    price: float,
    tags: list[str],
    niche_key: str,
) -> int:
    """POST a draft digital listing. Returns the new listing_id."""
    url = f"{ETSY_BASE}/shops/{ETSY_SHOP_ID}/listings"
    payload = {
        "title":       title,
        "description": description,
        "price":       float(price),
        "quantity":    999,
        "is_digital":  True,
        "type":        "download",
        "taxonomy_id": 2078,
        "state":       "draft",
        "tags":        tags[:13],  # Etsy caps at 13
        "who_made":    "i_did",
        "when_made":   "made_to_order",
        "is_supply":   False,
    }
    resp = requests.post(url, json=payload, headers=_headers(), timeout=30)
    _raise_for(resp, "create_listing")
    return resp.json()["listing_id"]


def upload_digital_file(listing_id: int, file_path: str) -> None:
    """Attach the xlsx file to the listing as a digital download."""
    url = f"{ETSY_BASE}/shops/{ETSY_SHOP_ID}/listings/{listing_id}/files"
    path = Path(file_path)
    with open(path, "rb") as fh:
        resp = requests.post(
            url,
            headers={"x-api-key": ETSY_API_KEY},  # no Content-Type — let requests set multipart
            files={"file": (path.name, fh, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
            timeout=60,
        )
    _raise_for(resp, "upload_digital_file")


def activate_listing(listing_id: int) -> None:
    """Change a draft listing's state to active."""
    url = f"{ETSY_BASE}/shops/{ETSY_SHOP_ID}/listings/{listing_id}"
    resp = requests.put(
        url,
        json={"state": "active"},
        headers=_headers(),
        timeout=30,
    )
    _raise_for(resp, "activate_listing")


def post_product(niche_str: str) -> str:
    """Full pipeline: build → create listing → upload file → activate.

    Returns the live Etsy listing URL.
    """
    # Import here to avoid circular imports if betsy_etsy is itself imported
    sys.path.insert(0, str(Path.home() / "betsy_tools"))
    from betsy_builder import build  # noqa: PLC0415

    data = build(niche_str)

    listing_id = create_listing(
        title=data["title"],
        description=data["description"],
        price=data["price"],
        tags=data["tags"],
        niche_key=data["niche_key"],
    )

    upload_digital_file(listing_id, data["xlsx_path"])
    activate_listing(listing_id)

    return f"https://www.etsy.com/listing/{listing_id}"


# ---------------------------------------------------------------------------
# CLI shim
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    if not ETSY_API_KEY:
        print("ETSY_API_KEY not set in ~/.env — aborting.")
        sys.exit(1)
    niche = sys.argv[1] if len(sys.argv) > 1 else "budget"
    url = post_product(niche)
    print(f"Live listing: {url}")
