# Testing Strategy

## Overview

This project uses **Test-Driven Development (TDD)** approach with pytest. All features are tested before deployment to GitHub.

## Test Structure

```
tests/
├── __init__.py
├── test_mail_service.py      # Tests for Outlook mail access
├── test_claude_client.py      # Tests for Claude API integration
└── test_cli.py               # Tests for CLI interface (TODO)
```

## Testing Approach

### Unit Tests
- **Mock external dependencies**: Outlook COM API, Anthropic SDK
- **Test core logic**: search, summarization, extraction
- **Error handling**: graceful failures

### Test Coverage Goals
- **mail_service.py**: 85%+
- **claude_client.py**: 80%+
- **cli.py**: 70%+

## Running Tests

```bash
# Run all tests
pytest tests/ -v

# Run specific test file
pytest tests/test_mail_service.py -v

# Run with coverage report
pytest tests/ --cov=src --cov-report=html

# Run specific test
pytest tests/test_mail_service.py::TestOutlookMailService::test_parse_mail_success -v
```

## Test Categories

### Mail Service Tests
- ✅ Parse mail objects
- ✅ Search functionality
- ✅ Get folders
- ✅ Get mails with limits
- ✅ Error handling

### Claude Client Tests
- ✅ Summarize single mail
- ✅ Summarize multiple mails
- ✅ Ask questions
- ✅ Extract information
- ✅ Error handling
- ✅ Initialization

### CLI Tests (TODO)
- [ ] Search command
- [ ] Summary command
- [ ] Ask command
- [ ] Help command
- [ ] Error cases

## Mocking Strategy

Since the application depends on:
1. **Windows COM API** (Outlook) - Always mocked in tests
2. **Anthropic API** - Always mocked in tests

This ensures tests:
- Run on any environment (not just Windows with Outlook)
- Don't consume API credits
- Run quickly and reliably
- Are deterministic

## Coverage Report

Generate HTML coverage report:

```bash
pytest tests/ --cov=src --cov-report=html
open htmlcov/index.html
```

## CI/CD Integration

Tests are automatically run via GitHub Actions on:
- Every push to main/develop
- Every pull request

See `.github/workflows/test-and-release.yml` for details.

## TDD Workflow

1. Write test first (RED)
2. Implement feature to pass test (GREEN)
3. Refactor for clarity (REFACTOR)
4. Repeat

## Continuous Integration

- All tests must pass before merging
- Coverage reports are generated automatically
- Release only happens after all tests pass
