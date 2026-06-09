"""Outlook Mail Claude Search System"""

from importlib.metadata import version, PackageNotFoundError
try:
    __version__ = version("outlook-claude-search")
except PackageNotFoundError:
    __version__ = "0.1.0"
