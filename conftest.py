"""Pytest configuration and fixtures"""
import pytest
import sys
from pathlib import Path

# Add src to path for imports
sys.path.insert(0, str(Path(__file__).parent.parent))


@pytest.fixture(autouse=True)
def mock_win32com(monkeypatch):
    """Auto-mock win32com for all tests since it's Windows-only"""
    import sys
    from unittest.mock import MagicMock

    # Mock win32com before importing mail_service
    sys.modules['win32com'] = MagicMock()
    sys.modules['win32com.client'] = MagicMock()
