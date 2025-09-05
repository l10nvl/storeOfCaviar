import re
from typing import Optional, Tuple

# Accepts formats like +7 999 123-45-67 or 8(999)123-45-67
PHONE_RE = re.compile(r"^(?:\+7|8)\s*\(?\s*([1-9]\d{2})\s*\)?[-\s]*?(\d{3})[-\s]?(\d{2})[-\s]?(\d{2})$")


def validate_and_normalize_ru_phone(text: str) -> Optional[str]:
	if not text:
		return None
	m = PHONE_RE.match(text.strip())
	if not m:
		return None
	parts = m.groups()
	number = "+7" + "".join(parts)
	return number 