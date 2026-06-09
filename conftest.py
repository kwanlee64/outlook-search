"""Pytest configuration and fixtures"""
import sys
from pathlib import Path
from unittest.mock import MagicMock

# Mock win32com BEFORE any imports
sys.modules['win32com'] = MagicMock()
sys.modules['win32com.client'] = MagicMock()

# Add src to path for imports
sys.path.insert(0, str(Path(__file__).parent))
