"""Who may see / use Bin Counter.

Allowlist for now: superadmin, Stephanie, Sunshine.
"""

from __future__ import annotations

from typing import Any

# Canonical usernames + email aliases (case-insensitive).
BIN_COUNTER_ALLOWED_USERS: dict[str, str] = {
    "superadmin": "superadmin",
    "stephanie": "stephanie",
    "stephanie@metroshoewarehouse.com": "stephanie",
    "sunshine": "sunshine",
    "sunshine@metroshoewarehouse.com": "sunshine",
}

DISPLAY_NAMES = {
    "superadmin": "Superadmin",
    "stephanie": "Stephanie",
    "sunshine": "Sunshine",
}


def normalize_identity(raw: str | None) -> str | None:
    """Return canonical username if `raw` is on the allowlist, else None."""
    if not raw:
        return None
    key = raw.strip().lower()
    return BIN_COUNTER_ALLOWED_USERS.get(key)


def can_access_bin_counter(identity: str | None) -> bool:
    return normalize_identity(identity) is not None


def resolve_password_map(secrets: Any) -> dict[str, str]:
    """
    Read passwords from Streamlit secrets.

    Expected:
        [bin_counter_passwords]
        superadmin = "..."
        stephanie = "..."
        sunshine = "..."
    """
    try:
        section = secrets["bin_counter_passwords"]
    except Exception:
        return {}
    out: dict[str, str] = {}
    for key in ("superadmin", "stephanie", "sunshine"):
        try:
            value = section[key]
        except Exception:
            continue
        if value is not None and str(value) != "":
            out[key] = str(value)
    return out


def verify_bin_counter_login(
    username: str,
    password: str,
    secrets: Any,
) -> tuple[str | None, str | None]:
    """
    Validate login.

    Returns (canonical_username, error_message).
    """
    canonical = normalize_identity(username)
    if canonical is None:
        return None, "That user is not allowed to use Bin Counter."

    passwords = resolve_password_map(secrets)
    if not passwords:
        return None, (
            "Bin Counter passwords are not configured. "
            "Add [bin_counter_passwords] to .streamlit/secrets.toml."
        )

    expected = passwords.get(canonical)
    if expected is None:
        return None, f"No password configured for {DISPLAY_NAMES.get(canonical, canonical)}."

    if password != expected:
        return None, "Incorrect password."

    return canonical, None
