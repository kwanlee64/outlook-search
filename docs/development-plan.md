# Outlook 메일함 Claude 검색 시스템 - 개발 방안

## 1. 프로젝트 개요

**목표**: PC 로컬 Outlook 메일함에 접근하여 Claude AI와 연동해 메일을 검색하고 질의할 수 있는 시스템 구축

**사용 시나리오**:
- 로컬 Python 스크립트로 Outlook 메일 검색
- Claude API를 통해 메일 내용 분석 및 요약
- 터미널 또는 CLI 인터페이스로 사용

---

## 2. 기술 스택

| 항목 | 선택사항 | 사유 |
|------|--------|------|
| 언어 | Python 3.9+ | Windows COM API 지원, 빠른 개발 |
| Outlook 접근 | PyWin32 | Windows 기본 COM 자동화 API |
| Claude 연동 | Anthropic SDK | 공식 Python SDK, 최신 모델 지원 |
| 데이터 처리 | pandas | 메일 메타데이터 관리 및 검색 |
| 저장소 | SQLite | 메일 인덱싱 (선택사항, 성능 개선용) |

---

## 3. 시스템 아키텍처

```
┌─────────────────┐
│  Local Outlook  │  (COM API via PyWin32)
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  mail_service   │  (메일 읽기, 검색, 필터링)
│  - fetch_mails()│
│  - search()     │
│  - parse_mail() │
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  claude_client  │  (Claude API 연동)
│  - analyze()    │
│  - summarize()  │
│  - query()      │
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  CLI Interface  │  (사용자 입력/출력)
└─────────────────┘
```

---

## 4. 구현 계획

### Phase 1: 기초 설정 (1-2일)
- [ ] 프로젝트 구조 생성
- [ ] requirements.txt 작성
- [ ] 개발 환경 설정 (venv)
- [ ] Outlook COM API 테스트

### Phase 2: Outlook 메일 접근 (2-3일)
- [ ] Outlook 애플리케이션 연결
- [ ] 메일함 목록 조회
- [ ] 메일 읽기 기능 (제목, 본문, 발신자, 날짜)
- [ ] 기본 검색 기능 (텍스트 검색)

### Phase 3: Claude API 연동 (2-3일)
- [ ] Claude API 클라이언트 설정
- [ ] 메일 요약 기능
- [ ] 메일 분석 기능
- [ ] 자연어 쿼리 처리

### Phase 4: CLI 인터페이스 (1-2일)
- [ ] 명령어 기반 UI 구현
- [ ] 검색 결과 포맷팅
- [ ] 사용자 입력 처리

### Phase 5: 최적화 및 테스트 (1-2일)
- [ ] 성능 최적화 (큰 메일함 처리)
- [ ] 오류 처리 및 예외 관리
- [ ] 문서화

---

## 5. 핵심 모듈 설계

### 5.1 `mail_service.py`
```python
class OutlookMailService:
    def __init__(self):
        # Outlook COM 객체 초기화
        
    def get_folders(self) -> List[str]:
        # 모든 메일 폴더 조회
        
    def get_mails(self, folder: str, limit: int = 100) -> List[dict]:
        # 메일함에서 메일 목록 조회
        
    def search_mails(self, keyword: str) -> List[dict]:
        # 키워드로 메일 검색
        
    def parse_mail(self, mail_item) -> dict:
        # 메일을 파싱하여 딕셔너리로 변환
        # {subject, from, to, date, body, attachments}
```

### 5.2 `claude_client.py`
```python
class ClaudeClient:
    def __init__(self, api_key: str):
        # Anthropic SDK 초기화
        
    def summarize_mail(self, mail_text: str) -> str:
        # 메일 내용 요약
        
    def analyze_mails(self, mails: List[dict], query: str) -> str:
        # 여러 메일을 분석하고 질의에 답변
        
    def extract_info(self, mail_text: str) -> dict:
        # 메일에서 주요 정보 추출
```

### 5.3 `cli.py`
```python
def main():
    # 명령어 기반 인터페이스
    # search, summary, ask 등의 커맨드 처리
```

---

## 6. 필요한 의존성

```
PyWin32>=305
anthropic>=1.0.0
python-dotenv>=1.0.0
pandas>=2.0.0
```

---

## 7. 사용 예시

```bash
# 메일 검색
python cli.py search "프로젝트" --folder "받은편지함"

# 최근 메일 요약
python cli.py summary --limit 10

# 질의
python cli.py ask "지난주 회의 내용이 뭐야?"
```

---

## 8. 주의사항 및 고려사항

| 항목 | 고려사항 |
|------|---------|
| **보안** | API 키는 .env 파일에 저장, 민감 정보 마스킹 |
| **성능** | 대용량 메일함은 인덱싱 또는 페이징 처리 |
| **Outlook 상태** | Outlook이 실행 중이어야 COM API 작동 |
| **첨부파일** | 처음에는 제외, 나중에 추가 고려 |
| **API 비용** | Claude API 사용 시 토큰 기반 비용 발생 |

---

## 9. 향후 확장 (Optional)

- SQLite 인덱싱으로 검색 속도 개선
- VS Code 확장으로 발전
- 정기적 메일 백업 기능
- 메일 분류 및 자동 태깅
- Webhook을 통한 자동 알림

---

## 10. 개발 일정

**총 예상 기간**: 1-2주 (Phase 1-5)

```
Week 1:
  - 월-화: Phase 1-2 (기초 + Outlook 접근)
  - 수-목: Phase 3 (Claude 연동)
  - 금: Phase 4 (CLI 구현)

Week 2:
  - 월: Phase 5 (최적화 및 테스트)
  - 화-금: 개선 및 문서화
```

---

**다음 단계**: 프로젝트 구조 생성 및 기본 환경 설정 시작
