"""Public-copy placeholder.

The real denylist (salted hashes of client names) is kept only in the private
Brightday repositories, because its salt is public and the hashes could be
tested against a names dictionary. Add your own terms locally if you need the
pre-commit check; never commit real client names here.
"""
SALT = "public-placeholder"
MAX_WORDS = 3
FULL_NAMES = set()
FIRST_NAMES = set()
IDENTIFIERS = set()
ALL_DENYLIST_HASHES = FULL_NAMES | FIRST_NAMES | IDENTIFIERS
