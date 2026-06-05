"""CLI Interface Module"""
import argparse
import logging
import sys
import os
from dotenv import load_dotenv

from src.mail_service import OutlookMailService
from src.claude_client import ClaudeClient

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

load_dotenv()


def main():
    """Main CLI entry point"""
    parser = argparse.ArgumentParser(
        description="Search and analyze Outlook emails with Claude AI"
    )

    subparsers = parser.add_subparsers(dest="command", help="Commands")

    # Search command
    search_parser = subparsers.add_parser("search", help="Search emails")
    search_parser.add_argument("keyword", help="Search keyword")
    search_parser.add_argument("--folder", default="Inbox", help="Folder to search")

    # Summary command
    summary_parser = subparsers.add_parser("summary", help="Summarize recent emails")
    summary_parser.add_argument("--folder", default="Inbox", help="Folder to read")
    summary_parser.add_argument("--limit", type=int, default=10, help="Number of emails to summarize")

    # Ask command
    ask_parser = subparsers.add_parser("ask", help="Ask Claude about emails")
    ask_parser.add_argument("query", help="Question to ask")
    ask_parser.add_argument("--folder", default="Inbox", help="Folder to search")
    ask_parser.add_argument("--limit", type=int, default=20, help="Number of emails to analyze")

    args = parser.parse_args()

    if not args.command:
        parser.print_help()
        return

    try:
        api_key = os.getenv("ANTHROPIC_API_KEY")
        if not api_key:
            logger.error("ANTHROPIC_API_KEY not found in environment variables")
            sys.exit(1)

        mail_service = OutlookMailService()
        claude_client = ClaudeClient(api_key)

        if args.command == "search":
            handle_search(mail_service, claude_client, args)
        elif args.command == "summary":
            handle_summary(mail_service, claude_client, args)
        elif args.command == "ask":
            handle_ask(mail_service, claude_client, args)

    except Exception as e:
        logger.error(f"Error: {e}", exc_info=True)
        sys.exit(1)


def handle_search(mail_service, claude_client, args):
    """Handle search command"""
    logger.info(f"Searching for '{args.keyword}' in {args.folder}")
    results = mail_service.search_mails(args.keyword, args.folder)

    if not results:
        print(f"No emails found for '{args.keyword}'")
        return

    print(f"\nFound {len(results)} email(s):\n")
    for i, mail in enumerate(results[:10], 1):
        print(f"{i}. {mail['subject']}")
        print(f"   From: {mail['from']}")
        print(f"   Date: {mail['date']}\n")


def handle_summary(mail_service, claude_client, args):
    """Handle summary command"""
    logger.info(f"Fetching {args.limit} emails from {args.folder}")
    mails = mail_service.get_mails(args.folder, args.limit)

    if not mails:
        print("No emails found")
        return

    print(f"Analyzing {len(mails)} email(s)...\n")
    summary = claude_client.summarize_mails(mails)
    print("Summary:")
    print(summary)


def handle_ask(mail_service, claude_client, args):
    """Handle ask command"""
    logger.info(f"Fetching {args.limit} emails from {args.folder}")
    mails = mail_service.get_mails(args.folder, args.limit)

    if not mails:
        print("No emails found")
        return

    print(f"Analyzing {len(mails)} email(s) to answer your question...\n")
    answer = claude_client.ask(args.query, mails)
    print("Claude's Answer:")
    print(answer)


if __name__ == "__main__":
    main()
