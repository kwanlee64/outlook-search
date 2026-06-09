"""Tests for mail_service module"""
import pytest
from unittest.mock import Mock, patch, MagicMock, PropertyMock
from src.mail_service import OutlookMailService


@pytest.fixture
def mock_outlook():
    """Create mock Outlook object"""
    mock = MagicMock()
    return mock


@pytest.fixture
def mail_service(mock_outlook):
    """Create mail service with mocked Outlook"""
    with patch('win32com.client.GetObject', return_value=mock_outlook):
        service = OutlookMailService()
        service.outlook = mock_outlook
        return service


class TestOutlookMailService:
    """Test OutlookMailService class"""

    def test_parse_mail_success(self, mail_service):
        """Test successful mail parsing"""
        mock_mail = Mock()
        mock_mail.Subject = "Test Subject"
        mock_mail.SenderName = "John Doe"
        mock_mail.To = "test@example.com"
        mock_mail.ReceivedTime = "2024-01-01"
        mock_mail.Body = "Test body"
        mock_mail.Categories = "Work"

        result = mail_service.parse_mail(mock_mail)

        assert result["subject"] == "Test Subject"
        assert result["from"] == "John Doe"
        assert result["to"] == "test@example.com"
        assert result["body"] == "Test body"

    def test_parse_mail_with_error(self, mail_service):
        """Test mail parsing with error"""
        mock_mail = Mock()
        type(mock_mail).Subject = PropertyMock(side_effect=Exception("Parsing error"))

        result = mail_service.parse_mail(mock_mail)

        assert result is None

    def test_search_mails_empty_result(self, mail_service):
        """Test search with no results"""
        mapi = MagicMock()
        folder = MagicMock()
        folder.Items = []

        mapi.Folders.return_value = folder
        mail_service.outlook.GetNamespace.return_value = mapi

        result = mail_service.search_mails("nonexistent")

        assert result == []

    def test_search_mails_with_results(self, mail_service):
        """Test search with results"""
        mock_mail1 = Mock()
        mock_mail1.Subject = "Meeting Notes"
        mock_mail1.SenderName = "Alice"
        mock_mail1.To = "bob@example.com"
        mock_mail1.ReceivedTime = "2024-01-01"
        mock_mail1.Body = "Discussion about project"
        mock_mail1.Categories = ""

        mock_mail2 = Mock()
        mock_mail2.Subject = "Other Email"
        mock_mail2.SenderName = "Charlie"
        mock_mail2.To = "bob@example.com"
        mock_mail2.ReceivedTime = "2024-01-02"
        mock_mail2.Body = "Random content"
        mock_mail2.Categories = ""

        items = MagicMock()
        items.Count = 2
        items.__getitem__ = Mock(side_effect=lambda i: [mock_mail1, mock_mail2][i - 1])

        inbox = MagicMock()
        inbox.Name = "Inbox"
        inbox.Folders = []
        inbox.Items = items

        root = MagicMock()
        root.Name = "Root"
        root.Folders = [inbox]

        mock_store = MagicMock()
        mock_store.GetRootFolder.return_value = root

        mapi = MagicMock()
        mapi.Stores = [mock_store]
        mail_service.outlook.GetNamespace.return_value = mapi

        result = mail_service.search_mails("project")

        assert len(result) == 1
        assert result[0]["subject"] == "Meeting Notes"

    def test_get_folders(self, mail_service):
        """Test getting folder list"""
        mock_folder1 = MagicMock()
        mock_folder1.Name = "Inbox"
        mock_folder1.Folders = []

        mock_folder2 = MagicMock()
        mock_folder2.Name = "Sent"
        mock_folder2.Folders = []

        root = MagicMock()
        root.Folders = [mock_folder1, mock_folder2]

        mock_store = MagicMock()
        mock_store.GetRootFolder.return_value = root

        mapi = MagicMock()
        mapi.Stores = [mock_store]
        mail_service.outlook.GetNamespace.return_value = mapi

        result = mail_service.get_folders()

        assert len(result) == 2
        assert "Inbox" in result
        assert "Sent" in result

    def test_get_mails(self, mail_service):
        """Test getting mails from folder"""
        mock_mail = Mock()
        mock_mail.Subject = "Test"
        mock_mail.SenderName = "User"
        mock_mail.To = "test@example.com"
        mock_mail.ReceivedTime = "2024-01-01"
        mock_mail.Body = "Body"
        mock_mail.Categories = ""

        items = MagicMock()
        items.Count = 1
        items.__getitem__ = Mock(return_value=mock_mail)

        inbox = MagicMock()
        inbox.Name = "Inbox"
        inbox.Folders = []
        inbox.Items = items

        root = MagicMock()
        root.Name = "Root"
        root.Folders = [inbox]

        mock_store = MagicMock()
        mock_store.GetRootFolder.return_value = root

        mapi = MagicMock()
        mapi.Stores = [mock_store]
        mail_service.outlook.GetNamespace.return_value = mapi

        result = mail_service.get_mails("Inbox", limit=10)

        assert len(result) == 1
        assert result[0]["subject"] == "Test"

    def test_get_mails_respects_limit(self, mail_service):
        """Test that get_mails respects limit parameter"""
        mock_mails = []
        for i in range(10):
            mock_mail = Mock()
            mock_mail.Subject = f"Email {i}"
            mock_mail.SenderName = "User"
            mock_mail.To = "test@example.com"
            mock_mail.ReceivedTime = "2024-01-01"
            mock_mail.Body = "Body"
            mock_mail.Categories = ""
            mock_mails.append(mock_mail)

        items = MagicMock()
        items.Count = 10
        items.__getitem__ = Mock(side_effect=lambda i: mock_mails[i - 1])

        inbox = MagicMock()
        inbox.Name = "Inbox"
        inbox.Folders = []
        inbox.Items = items

        root = MagicMock()
        root.Name = "Root"
        root.Folders = [inbox]

        mock_store = MagicMock()
        mock_store.GetRootFolder.return_value = root

        mapi = MagicMock()
        mapi.Stores = [mock_store]
        mail_service.outlook.GetNamespace.return_value = mapi

        result = mail_service.get_mails("Inbox", limit=5)

        assert len(result) == 5
