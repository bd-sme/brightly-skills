#!/usr/bin/env python3
"""
extract_kyc_ip.py — inscalc Step 1 (KYC extraction)
Searches a KYC File Note (.docx) for the Income Protection benefit period
recommendation and prints it.

Usage:
    python3 extract_kyc_ip.py <path_to_kyc_note.docx>

Output (stdout): e.g. "To age 65" or "5 years" or "2 years"
"""

import sys
import re

try:
    from docx import Document
except ImportError:
    sys.exit("Missing dependency: pip3 install python-docx")


# Patterns to search for IP benefit period in the KYC document
BENEFIT_PERIOD_PATTERNS = [
    # "To age 65", "to age 60"
    r"to\s+age\s+(\d{2})",
    # "5 years", "2 years"
    r"(\d+)\s+year(?:s)?\s+(?:benefit\s+period|IP\s+benefit|income\s+protection\s+benefit)",
    # "benefit period: To age 65"
    r"benefit\s+period[:\s]+([Tt]o\s+age\s+\d{2}|\d+\s+years?)",
    # "IP benefit period of To age 65"
    r"IP\s+benefit\s+period\s+(?:of\s+)?([Tt]o\s+age\s+\d{2}|\d+\s+years?)",
    # standalone "benefit period" followed by value
    r"benefit\s+period\s+(?:is\s+)?([Tt]o\s+age\s+\d{2}|\d+\s+years?)",
]


def normalise(text):
    """Normalise a matched benefit period string."""
    text = text.strip()
    # "to age 65" → "To age 65"
    m = re.match(r"(?:to\s+age\s+)(\d{2})", text, re.IGNORECASE)
    if m:
        return f"To age {m.group(1)}"
    # "5 years" → "5 years"
    m = re.match(r"(\d+)\s+years?", text, re.IGNORECASE)
    if m:
        return f"{m.group(1)} years"
    return text


def search_text(text):
    """Search a block of text for an IP benefit period. Returns normalised string or None."""
    text_lower = text.lower()
    for pattern in BENEFIT_PERIOD_PATTERNS:
        m = re.search(pattern, text, re.IGNORECASE)
        if m:
            matched = m.group(1) if m.lastindex and m.lastindex >= 1 else m.group(0)
            return normalise(matched)
    # Looser: any "to age NN" near "IP" or "income protection" or "benefit"
    if any(kw in text_lower for kw in ("income protection", "ip benefit", "benefit period")):
        m = re.search(r"to\s+age\s+(\d{2})", text, re.IGNORECASE)
        if m:
            return f"To age {m.group(1)}"
        m = re.search(r"(\d+)\s+years?", text, re.IGNORECASE)
        if m:
            return f"{m.group(1)} years"
    return None


def main():
    if len(sys.argv) < 2:
        sys.exit("Usage: extract_kyc_ip.py <path_to_kyc_note.docx>")

    docx_path = sys.argv[1]
    doc = Document(docx_path)

    found = None

    # Search paragraphs
    for para in doc.paragraphs:
        result = search_text(para.text)
        if result:
            found = result
            break

    # Search tables
    if not found:
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    result = search_text(cell.text)
                    if result:
                        found = result
                        break
                if found:
                    break
            if found:
                break

    if found:
        print(found)
    else:
        # Default
        print("To age 65")
        print("WARNING: IP benefit period not found in KYC note — defaulting to 'To age 65'.", file=sys.stderr)


if __name__ == "__main__":
    main()
