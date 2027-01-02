"""Security utilities for input validation."""
import os
from pathlib import PurePath


def safe_filename(filename: str) -> str:
    """
    Validate and sanitize a filename.
    Rejects path traversal attempts and returns the cleaned filename.

    Raises ValueError if the filename is malicious.
    """
    if not filename or not filename.strip():
        raise ValueError("Filename cannot be empty")

    if '..' in filename:
        raise ValueError("Filename contains path traversal characters")

    if filename.startswith('/') or filename.startswith('\\'):
        raise ValueError("Filename cannot be a path")

    path = PurePath(filename)
    basename = path.name

    if str(path) != basename:
        raise ValueError("Filename contains hidden path components")

    if not basename:
        raise ValueError("Filename is empty after normalization")

    return basename


def sanitize_path(base_dir: str, user_path: str) -> str:
    """
    Validate that user_path resolves inside base_dir.
    Prevents path traversal attacks.

    Raises ValueError if the resolved path escapes base_dir.
    """
    real_base = os.path.realpath(base_dir)
    resolved = os.path.realpath(os.path.join(base_dir, user_path))

    if not resolved.startswith(real_base + os.sep) and resolved != real_base:
        raise ValueError("Path traversal detected: path escapes base directory")

    return resolved


def validate_relative_path(path: str) -> str:
    """
    Validate a RELATIVE path that may contain nested subdirectories
    (e.g. 'Project/Program.cs'), as accepted by generate_and_archive.

    Every path segment is validated with safe_filename() (the whole path
    is NOT passed to safe_filename(), which would reject legitimate '/').
    Absolute paths, backslashes and empty / '.' / '..' segments are
    rejected. Returns the normalized relative path.

    Raises ValueError if the path is malicious.
    """
    if not path or not path.strip():
        raise ValueError("Path cannot be empty")

    if '\\' in path:
        raise ValueError("Path cannot contain backslashes")

    if path.startswith('/'):
        raise ValueError("Path cannot be absolute")

    for segment in path.split('/'):
        if segment == '' or segment == '.' or segment == '..':
            raise ValueError("Path contains invalid segments (empty, '.' or '..')")
        safe_filename(segment)

    return os.path.normpath(path)