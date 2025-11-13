"""Email type definitions and enums."""

from enum import Enum


class EmailType(Enum):
    """Enumeration of email types for classification."""
    OPERATIONAL = "OPERATIONAL"
    JOB_ERROR = "JOB_ERROR"
    UNKNOWN = "UNKNOWN"

