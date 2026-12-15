"""The author's logo files must stay exactly as they are in the brand kit."""

import hashlib
from pathlib import Path

import pytest

ASSETS = Path(__file__).resolve().parent.parent / "src" / "quote_comparison" / "assets"

# SHA-256 of the brand kit files these copies were taken from.
BRAND_KIT_SHA256 = {
    "mn-logo-dark.svg": "9cbcac25d030d0cb334daacc16664a6bb1467fab06d7cb9cb689fa0acdfb4435",
    "mn-logo-light.svg": "fa5ff74f30e107cecfc6fc2024e7a3fa6df9e745516c526e8b9881acb94c4882",
}


@pytest.mark.parametrize("name", sorted(BRAND_KIT_SHA256))
def test_logo_file_matches_brand_kit(name):
    digest = hashlib.sha256((ASSETS / name).read_bytes()).hexdigest()
    assert digest == BRAND_KIT_SHA256[name]
