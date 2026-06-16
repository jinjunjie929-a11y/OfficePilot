class OfficePilotError(Exception):
    """Base exception for expected OfficePilot errors."""


class ConfigError(OfficePilotError):
    """Raised when configuration cannot be loaded or validated."""


class FileAutomationError(OfficePilotError):
    """Raised when file automation fails."""


class ExcelAnalysisError(OfficePilotError):
    """Raised when Excel analysis fails."""


class DocumentProcessingError(OfficePilotError):
    """Raised when Word/PDF document processing fails."""
