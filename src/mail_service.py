"""Outlook Mail Service Module"""
from typing import List, Dict, Optional
from datetime import datetime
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
            try:
                self.outlook = win32com.client.GetActiveObject("Outlook.Application")
                logger.info("Connected to active Outlook instance")
            except Exception:
                self.outlook = win32com.client.Dispatch("Outlook.Application")
                logger.info("Created new Outlook instance")
        except Exception as e:
            logger.error(f"Failed to connect to Outlook: {e}")
            raise

    def get_folders(self) -> List[str]:
        """Get list of all mail folders"""
        try:
            folders = []
            mapi = self.outlook.GetNamespace("MAPI")

            # Get mail stores (accounts)
            for store in mapi.Stores:
                for folder in store.GetRootFolder().Folders:
                    folders.append(folder.Name)
                    # Add subfolders
                    self._add_subfolders(folder, folders, prefix="  ")

            return folders
        except Exception as e:
            logger.error(f"Error getting folders: {e}")
            return []

    def _add_subfolders(self, folder, folder_list: List[str], prefix: str = ""):
        """Recursively add subfolders"""
        try:
            for subfolder in folder.Folders:
                folder_list.append(f"{prefix}{subfolder.Name}")
                self._add_subfolders(subfolder, folder_list, prefix + "  ")
        except Exception:
            pass

    def get_mails(self, folder_name: str = "Inbox", limit: int = 100) -> List[Dict]:
        """Get emails from specified folder, sorted by ReceivedTime descending (newest first)"""
        try:
            mapi = self.outlook.GetNamespace("MAPI")

            # Find folder by name (handles any language and nested folders)
            folder = self._find_folder(mapi, folder_name.strip())

            if not folder:
                logger.warning(f"Folder '{folder_name}' not found")
                return []

            items = folder.Items
            items.Sort("[ReceivedTime]", True)  # 최신순 정렬

            mails = []
            for i in range(min(limit, items.Count)):
                parsed = self.parse_mail(items[i + 1])
                if parsed:
                    mails.append(parsed)

            return mails
        except Exception as e:
            logger.error(f"Error getting mails: {e}")
            return []

    def get_mails_by_date(
        self,
        folder_name: str = "받은 편지함",
        start: Optional[datetime] = None,
        end: Optional[datetime] = None,
        limit: int = 200,
    ) -> List[Dict]:
        """Get emails filtered by date range (start inclusive, end exclusive).

        Args:
            folder_name: 폴더 이름
            start: 시작 날짜 (None이면 제한 없음)
            end: 종료 날짜 (None이면 제한 없음)
            limit: 최대 반환 건수
        """
        try:
            mapi = self.outlook.GetNamespace("MAPI")
            folder = self._find_folder(mapi, folder_name.strip())
            if not folder:
                logger.warning(f"Folder '{folder_name}' not found")
                return []

            items = folder.Items
            items.Sort("[ReceivedTime]", True)  # 최신순 정렬

            # Outlook Restrict 필터 문자열 구성
            filters = []
            if start:
                filters.append(f"[ReceivedTime] >= '{start.strftime('%m/%d/%Y %H:%M %p')}'")
            if end:
                filters.append(f"[ReceivedTime] < '{end.strftime('%m/%d/%Y %H:%M %p')}'")

            if filters:
                restrict_str = " AND ".join(filters)
                items = items.Restrict(restrict_str)
                items.Sort("[ReceivedTime]", True)

            mails = []
            count = 0
            for item in items:
                if count >= limit:
                    break
                parsed = self.parse_mail(item)
                if parsed:
                    mails.append(parsed)
                    count += 1

            return mails
        except Exception as e:
            logger.error(f"Error getting mails by date: {e}")
            return []

    def _find_folder(self, mapi, folder_name: str):
        """Recursively find folder by name"""
        try:
            for store in mapi.Stores:
                root = store.GetRootFolder()
                found = self._search_folder(root, folder_name)
                if found:
                    return found
        except Exception:
            pass
        return None

    def _search_folder(self, folder, target_name: str):
        """Recursively search for folder"""
        try:
            if folder.Name == target_name:
                return folder

            for subfolder in folder.Folders:
                found = self._search_folder(subfolder, target_name)
                if found:
                    return found
        except Exception:
            pass
        return None

    def search_mails(
        self,
        keyword: str,
        folder_name: str = "Inbox",
        start: Optional[datetime] = None,
        end: Optional[datetime] = None,
    ) -> List[Dict]:
        """Search emails by keyword, with optional date range filter.

        Args:
            keyword: 검색어 (제목·본문·발신자 대상)
            folder_name: 검색할 폴더
            start: 검색 시작 날짜 (None이면 제한 없음)
            end: 검색 종료 날짜 (None이면 제한 없음)
        """
        try:
            # 날짜 범위가 있으면 date 필터 메서드 활용, 없으면 전체 가져오기
            if start or end:
                mails = self.get_mails_by_date(folder_name, start=start, end=end, limit=1000)
            else:
                mails = self.get_mails(folder_name, limit=1000)

            keyword_lower = keyword.lower()
            results = [
                mail for mail in mails
                if (keyword_lower in mail.get("subject", "").lower() or
                    keyword_lower in mail.get("body", "").lower() or
                    keyword_lower in mail.get("from", "").lower())
            ]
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
