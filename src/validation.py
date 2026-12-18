import re
from urllib.parse import urlparse


def validate_contact_details(email="", phone="", linkedin="", portfolio="", github=""):
    """Validate optional contact fields without requiring users to provide every field."""
    errors = []
    email = str(email or "").strip()
    phone = str(phone or "").strip()

    if email and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", email):
        errors.append("Enter a valid email address, or leave the email field blank.")
    if phone:
        digits = re.sub(r"\D", "", phone)
        if len(digits) < 7 or len(digits) > 15:
            errors.append("Enter a phone number containing 7–15 digits, including country code when applicable.")

    for label, value in [("LinkedIn", linkedin), ("Portfolio", portfolio), ("GitHub", github)]:
        value = str(value or "").strip()
        if not value:
            continue
        candidate = value if "://" in value else "https://" + value
        parsed = urlparse(candidate)
        if parsed.scheme not in ("http", "https") or not parsed.netloc or "." not in parsed.netloc:
            errors.append(f"Enter a valid {label} web address, or leave the field blank.")

    return errors
