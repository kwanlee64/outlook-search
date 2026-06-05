"""Outlook Mail Service Module"""
from typing import List, Dict
import logging

logger = logging.getLogger(__name__)


class OutlookMailService:
    """Service for accessing and searching Outlook emails"""

    def __init__(self):
        """Initialize Outlook COM connection"""
        self.outlook = None
        self._connect()

    def _connect(self):
        """Connect to Outlook application via COM"""
        try:
            import win32com.client
            self.outlook = win32com.client.GetObject("", "Outlook.Application")
            logger.info("Connected to Outlook")
        except Exception as e:
            logger.error(f"Failed to connect to Outlook: {e}")
            raise

    def get_folders(self) -> List[str]:
        """Get list of all mail folders"""
        try:
            folders = []
            mapi = self.outlook.GetNamespace("MAPI")
            for folder in mapi.Folders:
                folders.append(folder.Name)
            return folders
        except Exception as e:
            logger.error(f"Error getting folders: {e}")
            return []

    def get_mails(self, folder_name: str = "Inbox", limit: int = 100) -> List[Dict]:
        """Get emails from specified folder"""
        try:
            mapi = self.outlook.GetNamespace("MAPI")
            folder = mapi.Folders(folder_name)
            mails = []

            for i, mail_item in enumerate(folder.Items):
                if i >= limit:
                    break
                parsed = self.parse_mail(mail_item)
                if parsed:
                    mails.append(parsed)

            return mails
        except Exception as e:
            logger.error(f"Error getting mails: {e}")
            return []

    def search_mails(self, keyword: str, folder_name: str = "Inbox") -> List[Dict]:
        """Search emails by keyword"""
        try:
            mails = self.get_mails(folder_name, limit=500)
            results = []

            keyword_lower = keyword.lower()
            for mail in mails:
                if (keyword_lower in mail.get("subject", "").lower() or
                    keyword_lower in mail.get("body", "").lower() or
                    keyword_lower in mail.get("from", "").lower()):
                    results.append(mail)

            return results
        except Exception as e:
            logger.error(f"Error searching mails: {e}")
            return []

    def parse_mail(self, mail_item) -> Dict:
        """Parse mail item into dictionary"""
        try:
            return {
                "subject": mail_item.Subject,
                "from": mail_item.SenderName,
                "to": mail_item.To,
                "date": str(mail_item.ReceivedTime),
                "body": mail_item.Body,
                "categories": mail_item.Categories
            }
        except Exception as e:
            logger.error(f"Error parsing mail: {e}")
            return None
