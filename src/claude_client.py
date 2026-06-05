"""Claude AI Client Module"""
import logging
from typing import List, Dict
from anthropic import Anthropic

logger = logging.getLogger(__name__)


class ClaudeClient:
    """Client for interacting with Claude API"""

    def __init__(self, api_key: str):
        """Initialize Claude client with API key"""
        self.client = Anthropic(api_key=api_key)
        self.model = "claude-3-5-sonnet-20241022"

    def summarize_mail(self, mail_text: str) -> str:
        """Summarize a single email"""
        try:
            message = self.client.messages.create(
                model=self.model,
                max_tokens=500,
                messages=[
                    {
                        "role": "user",
                        "content": f"Please summarize this email in 2-3 sentences:\n\n{mail_text}"
                    }
                ]
            )
            return message.content[0].text
        except Exception as e:
            logger.error(f"Error summarizing mail: {e}")
            return "Error summarizing email"

    def summarize_mails(self, mails: List[Dict]) -> str:
        """Summarize multiple emails"""
        try:
            mail_content = "\n\n---\n\n".join([
                f"Subject: {m['subject']}\nFrom: {m['from']}\nDate: {m['date']}\n\n{m['body'][:500]}"
                for m in mails
            ])

            message = self.client.messages.create(
                model=self.model,
                max_tokens=1000,
                messages=[
                    {
                        "role": "user",
                        "content": f"Please summarize these {len(mails)} emails and identify key topics:\n\n{mail_content}"
                    }
                ]
            )
            return message.content[0].text
        except Exception as e:
            logger.error(f"Error summarizing mails: {e}")
            return "Error summarizing emails"

    def ask(self, query: str, mails: List[Dict]) -> str:
        """Ask Claude a question about emails"""
        try:
            mail_content = "\n\n---\n\n".join([
                f"Subject: {m['subject']}\nFrom: {m['from']}\nDate: {m['date']}\n\n{m['body']}"
                for m in mails
            ])

            message = self.client.messages.create(
                model=self.model,
                max_tokens=1000,
                messages=[
                    {
                        "role": "user",
                        "content": f"Based on these emails, please answer: {query}\n\n{mail_content}"
                    }
                ]
            )
            return message.content[0].text
        except Exception as e:
            logger.error(f"Error processing query: {e}")
            return "Error processing query"

    def extract_info(self, mail_text: str) -> Dict:
        """Extract structured information from email"""
        try:
            message = self.client.messages.create(
                model=self.model,
                max_tokens=500,
                messages=[
                    {
                        "role": "user",
                        "content": f"""Extract key information from this email and return as JSON:
- action_items: list of any tasks or action items
- sentiment: positive/neutral/negative
- priority: high/medium/low
- topics: list of main topics

Email:
{mail_text}"""
                    }
                ]
            )
            return {"extraction": message.content[0].text}
        except Exception as e:
            logger.error(f"Error extracting info: {e}")
            return {"error": str(e)}
