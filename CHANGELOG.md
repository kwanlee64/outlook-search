# Changelog

모든 주요 변경사항을 이 파일에 기록합니다.
형식은 [Keep a Changelog](https://keepachangelog.com/ko/1.0.0/)를 따르며,
버전 관리는 [Semantic Versioning](https://semver.org/lang/ko/)을 따릅니다.

---

## [0.1.0] - 2026-06-09

### Added
- Outlook COM API 기반 로컬 메일 검색 (`OutlookMailService`)
  - 폴더 목록 조회, 날짜 범위 필터, 키워드 검색 (제목/본문/발신자)
  - 한글 폴더명 지원 (예: 받은 편지함)
- Claude AI 이메일 분석 (`ClaudeClient`)
  - 단일/다중 이메일 요약, 자연어 질의응답, 정보 추출 (액션 아이템, 감정, 우선순위)
- CLI 인터페이스 5개 명령 (`list`, `recent`, `search`, `summary`, `ask`)
- TDD 기반 테스트 스위트 (pytest, mock 기반 크로스플랫폼)
- GitHub Actions CI/CD 파이프라인 (Python 3.9/3.10/3.11 매트릭스)
