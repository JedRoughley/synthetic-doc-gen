"""Reference data shared by the generator and the document checks."""
import re

# Preferred term -> synonyms the glossary check (T14) rejects.
GLOSSARY = {
    "customer": ["client", "end user"],
    "incident": ["outage ticket", "fault ticket"],
    "deployment": ["release push", "roll-out"],
    "employee": ["staff member", "worker"],
}

# Fictional names. Only PII = Y documents may contain these (T22).
SAMPLE_NAMES = [
    "Helen Marsh", "Daniel Okafor", "Priya Raman", "Tom Ashby", "Sofia Lindqvist",
    "Marcus Bell", "Aisha Karim", "Ben Whitcombe", "Grace Holloway", "Omar Haddad",
    "Clara Vance", "Jonah Pike", "Leah Brennan", "Samir Dutta", "Nadia Costa",
    "Oliver Strand", "Freya Lowe", "Kwame Asante", "Ruth Calloway", "Ivan Petrov",
    "Maya Sorensen", "Felix Harte", "Yasmin Qureshi", "Edwin Marlow",
]

RESERVED_EMAIL_DOMAINS = ("example.com", "example.org", "example.net")
RESERVED_EMAIL_SUFFIXES = (".test", ".invalid")

EMAIL = re.compile(r"[\w.+-]+@([\w-]+(?:\.[\w-]+)+)")
PHONE = re.compile(r"(?:\+44\s?|\b0)\d{2,4}[\s-]?\d{3,4}[\s-]?\d{3,4}\b")
NI_NUMBER = re.compile(r"\b[A-CEGHJ-PR-TW-Z]{2}\s?\d{2}\s?\d{2}\s?\d{2}\s?[A-D]\b")
FOREIGN_CURRENCY = re.compile(r"[$€]|\b(?:USD|EUR|GBP)\b")


def gbp(value):
    """Format a money amount in the company style, e.g. £1,234.56."""
    return f"£{value:,.2f}"


def is_reserved_email(address):
    domain = address.rsplit("@", 1)[-1].lower()
    return domain in RESERVED_EMAIL_DOMAINS or domain.endswith(RESERVED_EMAIL_SUFFIXES)


def syllables(word):
    groups = re.findall(r"[aeiouy]+", word.lower())
    count = len(groups)
    if word.lower().endswith("e") and count > 1:
        count -= 1
    return max(1, count)


def flesch(text):
    """Flesch Reading Ease of a passage of text."""
    words = re.findall(r"[A-Za-z][A-Za-z'-]*", text)
    sentences = [s for s in re.split(r"[.!?]+", text) if s.strip()]
    if not words or not sentences:
        return 100.0
    asl = len(words) / len(sentences)
    asw = sum(syllables(w) for w in words) / len(words)
    return 206.835 - 1.015 * asl - 84.6 * asw
