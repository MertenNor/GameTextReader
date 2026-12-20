"""How a file size is shown to the user: in MB, or in GB from 1 GB up, so 1216.6 MB reads as 1.2 GB."""

_MB = 1024 * 1024
_GB = 1024 * _MB


def format_size(size: int, decimals: int = 1) -> str:
    if size >= _GB:
        return f"{size / _GB:.1f} GB"
    return f"{size / _MB:.{decimals}f} MB"
