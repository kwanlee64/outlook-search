"""Tests for claude_client module"""
import pytest
from unittest.mock import Mock, patch, MagicMock
from src.claude_client import ClaudeClient


@pytest.fixture
def mock_anthropic():
    """Create mock Anthropic client"""
    mock = MagicMock()
    return mock


@pytest.fixture
def claude_client(mock_anthropic):
    """Create ClaudeClient with mocked Anthropic"""
    with patch('src.claude_client.Anthropic', return_value=mock_anthropic):
        client = ClaudeClient("test-api-key")
        client.client = mock_anthropic
        return client


class TestClaudeClient:
    """Test ClaudeClient class"""

    def test_summarize_mail_success(self, claude_client):
        """Test successful mail summarization"""
        mock_response = Mock()
        mock_response.content = [Mock(text="This is a summary")]
        claude_client.client.messages.create.return_value = mock_response

        result = claude_client.summarize_mail("Sample email content")

        assert result == "This is a summary"
        claude_client.client.messages.create.assert_called_once()

    def test_summarize_mail_error(self, claude_client):
        """Test mail summarization with error"""
        claude_client.client.messages.create.side_effect = Exception("API Error")

        result = claude_client.summarize_mail("Sample email content")

        assert "Error" in result

    def test_summarize_mails_success(self, claude_client):
        """Test successful summarization of multiple mails"""
        mails = [
            {
                "subject": "Meeting Notes",
                "from": "John",
                "date": "2024-01-01",
                "body": "We discussed the project roadmap"
            },
            {
                "subject": "Follow-up",
                "from": "Jane",
                "date": "2024-01-02",
                "body": "Please review the document"
            }
        ]

        mock_response = Mock()
        mock_response.content = [Mock(text="Summary of 2 emails")]
        claude_client.client.messages.create.return_value = mock_response

        result = claude_client.summarize_mails(mails)

        assert result == "Summary of 2 emails"

    def test_ask_success(self, claude_client):
        """Test successful ask query"""
        mails = [
            {
                "subject": "Project Update",
                "from": "Manager",
                "date": "2024-01-01",
                "body": "The project is on track"
            }
        ]

        mock_response = Mock()
        mock_response.content = [Mock(text="The project is progressing well")]
        claude_client.client.messages.create.return_value = mock_response

        result = claude_client.ask("How is the project?", mails)

        assert "project" in result.lower()

    def test_ask_error(self, claude_client):
        """Test ask query with error"""
        claude_client.client.messages.create.side_effect = Exception("API Error")

        result = claude_client.ask("test query", [])

        assert "Error" in result

    def test_extract_info_success(self, claude_client):
        """Test successful information extraction"""
        mock_response = Mock()
        mock_response.content = [Mock(text='{"action_items": ["Task 1"], "priority": "high"}')]
        claude_client.client.messages.create.return_value = mock_response

        result = claude_client.extract_info("Sample email")

        assert "extraction" in result

    def test_extract_info_error(self, claude_client):
        """Test information extraction with error"""
        claude_client.client.messages.create.side_effect = Exception("API Error")

        result = claude_client.extract_info("Sample email")

        assert "error" in result

    def test_claude_client_initialization(self):
        """Test ClaudeClient initialization"""
        with patch('src.claude_client.Anthropic') as mock_anthropic_class:
            client = ClaudeClient("test-key")

            mock_anthropic_class.assert_called_once_with(api_key="test-key")
            assert client.model == "claude-3-5-sonnet-20241022"
