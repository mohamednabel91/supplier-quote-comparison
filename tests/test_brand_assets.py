"""The author's logo files must stay exactly as they are in the brand kit."""

import hashlib
from pathlib import Path

import pytest

ASSETS = Path(__file__).resolve().parent.parent / "src" / "quote_comparison" / "assets"

# SHA-256 of the brand kit files these copies were taken from.
BRAND_KIT_SHA256 = {
    "mn-logo-dark.svg": "31396e7698bd9cba44420e9415a0487de9ee7d6ddabc41211b71ad546949401e",
    "mn-logo-light.svg": "422643dea87a23a6c941303ac3a6e12387bdb878844b34d459bc7f8e6af90df2",
}


@pytest.mark.parametrize("name", sorted(BRAND_KIT_SHA256))
def test_logo_file_matches_brand_kit(name):
    digest = hashlib.sha256((ASSETS / name).read_bytes()).hexdigest()
    assert digest == BRAND_KIT_SHA256[name]
