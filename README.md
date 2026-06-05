# Outlook Mail Claude Search System

A Python application that searches local Outlook mailboxes and analyzes emails using Claude AI.

## Features

- Search and retrieve emails from local Outlook
- Analyze and summarize emails using Claude API
- Natural language queries on email content
- CLI-based interface

## Installation

```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
pip install -r requirements.txt
```

## Setup

1. Create `.env` file in project root:
```
ANTHROPIC_API_KEY=your_api_key_here
```

2. Ensure Outlook is running on your Windows machine

## Usage

```bash
# Search emails
python -m src.cli search "keyword" --folder "Inbox"

# Summarize recent emails
python -m src.cli summary --limit 10

# Ask Claude about emails
python -m src.cli ask "What was the main topic of last week's emails?"
```

## Development

Run tests:
```bash
pytest tests/ -v
```

Run with coverage:
```bash
pytest tests/ --cov=src --cov-report=html
```

## Testing

This project uses TDD approach. All features are tested using pytest.

See [Testing Strategy](docs/testing-strategy.md) for details.
