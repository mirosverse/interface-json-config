# 🧾 KHC-케어챗 인터페이스 자동 구성 프로그램

엑셀 파일(`config.xlsx`)에서 신규 인터페이스를 자동으로 탐지하고, 사용자가 선택한 항목만 새로운 JSON 파일로 생성하는 자동화 도구입니다.

## 🎯 주요 기능

### 💬 대화형 CLI 인터페이스
- ✅ 프로그램 시작 시 설명과 안내 제공
- ✅ 파일이 없을 경우 업로드 방법 안내
- ✅ 직관적인 명령어로 작업 수행 (add, delete, list, help, exit)
- ✅ 간편한 번호 선택 방식

### ➕ 추가 모드
- ✅ 엑셀 설계서에서 신규 H코드 자동 탐지
- ✅ **번호로 간편하게 선택** (예: 1,2,3 또는 1-5 또는 all)
- ✅ 엑셀 시트 자동 파싱 (Request/Response)
- ✅ 인터페이스목록 시트에서 URL 자동 추출
- ✅ alias는 영문명과 동일하게 설정
- ✅ List 타입의 attribute 구조 자동 생성

### 🗑️ 삭제 모드
- ✅ **기존 인터페이스 삭제**
- ✅ 번호 또는 이름으로 선택하여 삭제
- ✅ 삭제 확인 프롬프트 (실수 방지)
- ✅ request와 response에서 동시 삭제

### 📋 조회 기능
- ✅ 신규 인터페이스 목록 확인 (list)
- ✅ 전체 인터페이스 목록 확인 (list-all)

### 🛡️ 안전 기능
- ✅ **새 파일 생성** (기존 `config.json` 절대 수정 안 함)
- ✅ **강력한 에러 처리** (JSON 형식 오류, 엑셀 읽기 오류 등)
- ✅ 작업 이력 로그 자동 저장 (`update_log.json`)

## 📋 요구사항

- Python 3.10 이상
- pandas
- openpyxl

## 🚀 설치 방법

### 0. Python 3 설치 (macOS)

Python3가 설치되어 있지 않다면 Homebrew로 설치하세요:

```bash
# Homebrew가 없다면 먼저 설치
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"

# Python 3 설치
brew install python3

# 설치 확인
python3 --version
pip3 --version
```

### 1. 의존성 패키지 설치

#### 방법 1: requirements.txt 사용 (권장)

```bash
pip3 install -r requirements.txt
```

#### 방법 2: 개별 설치

```bash
pip3 install pandas openpyxl
```

### 2. 가상 환경 사용 (선택사항)

가상 환경을 사용하고 싶다면:

```bash
# 가상 환경 생성
python3 -m venv venv

# 가상 환경 활성화
source venv/bin/activate  # macOS/Linux
# venv\Scripts\activate  # Windows

# 패키지 설치
pip install -r requirements.txt

# 사용 후 비활성화
deactivate
```

## 💻 사용 방법

### 🌟 대화형 모드 (권장)

프로그램을 실행하면 대화형 인터페이스가 시작됩니다:

```bash
python3 sync_interface.py
```

#### 실행 화면:

```
============================================================
🚀 KHC-케어챗 인터페이스 자동 구성 프로그램 v1.0.0
============================================================

📖 프로그램 설명:
   이 프로그램은 엑셀 설계서의 인터페이스 정의를
   config.json 파일로 자동 변환합니다.

   • 추가: 엑셀에서 신규 인터페이스 추가
   • 삭제: 기존 인터페이스 삭제
   • 조회: 인터페이스 목록 확인

============================================================
💬 대화형 모드
============================================================

사용 가능한 명령어:
  add         - 신규 인터페이스 추가
  delete      - 기존 인터페이스 삭제
  list        - 신규 인터페이스 목록 보기
  list-all    - 전체 인터페이스 목록 보기
  help        - 도움말 보기
  exit        - 프로그램 종료

명령어 입력>
```

#### 파일이 없는 경우:

```
============================================================
📁 파일 준비
============================================================

❌ config.json 파일이 없습니다.

👉 다음 단계:
   1. 병원의 config.json 파일을 준비하세요
   2. 이 프로그램이 있는 폴더에 'config.json' 이름으로 저장하세요

❌ config.xlsx 파일이 없습니다.

👉 다음 단계:
   1. 인터페이스 설계서 엑셀 파일을 준비하세요
   2. 이 프로그램이 있는 폴더에 'config.xlsx' 이름으로 저장하세요

============================================================

💡 파일을 준비한 후 프로그램을 다시 실행하세요.
   python3 sync_interface.py
```

### 📝 대화형 모드 명령어

프로그램을 실행하면 명령어를 계속 입력할 수 있습니다. 매번 처음으로 돌아가지 않습니다!

#### 🚀 빠른 명령어

- **`a 1,2,3`** - 신규 인터페이스 1,2,3번 추가
- **`d H_100,H_103`** - H_100, H_103 삭제
- **`l`** - 신규 인터페이스 목록
- **`la`** - 전체 인터페이스 목록
- **`c`** - 백업 파일 일괄 삭제
- **`q`** - 종료

#### `add` / `a` - 신규 인터페이스 추가

**일반 사용:**
```
명령어> add
```

**빠른 선택:**
```
명령어> a 1,2,3          # 1,2,3번 인터페이스 추가
명령어> a 1-5            # 1~5번 추가
명령어> a all            # 전체 추가
```

**실행 예시:**
```
명령어> add

============================================================
➕ 인터페이스 추가 모드
============================================================

📋 신규 인터페이스 목록 (15개):
  [ 1] H-38
  [ 2] H-40
  [ 3] H-41
  [ 4] H-44
  [ 5] H-45
  [ 6] H-47
  [ 7] H-48
  [ 8] H-49
  [ 9] H-60
  [10] H-61
  [11] H-85
  [12] H-86
  [13] H-87
  [14] H-96
  [15] H-97

추가할 인터페이스를 선택하세요:
  • 번호 입력: 1,2,3 또는 1-5 또는 all
  • 종료: q

선택> 1,2,3

선택된 인터페이스:
  - H-38
  - H-40
  - H-41

💾 새 파일 생성 중: config_updated_20251020_120000.json

============================================================
🔄 인터페이스 추가 시작
============================================================
✅ H_38 추가 완료
✅ H_40 추가 완료
✅ H_41 추가 완료

💾 저장 완료: config_updated_20251020_120000.json

============================================================
📊 작업 완료 요약
============================================================

✅ 추가된 인터페이스: 3개
   - H_38
   - H_40
   - H_41

📁 생성된 파일: config_updated_20251020_120000.json
```

#### `delete` / `d` - 기존 인터페이스 삭제

**일반 사용:**
```
명령어> delete
```

**빠른 선택:**
```
명령어> d 80,83          # 80,83번 인터페이스 삭제
명령어> d H_100,H_103    # H_100, H_103 삭제
명령어> d 1-5            # 1~5번 삭제
```

**실행 예시:**
```
명령어> delete

============================================================
🗑️  인터페이스 삭제 모드
============================================================

현재 등록된 인터페이스: 83개

삭제할 인터페이스를 선택하세요:
  • 번호 입력: 1,2,3 또는 1-5
  • H코드 입력: H_99,H_100
  • 종료: q

선택> 1

선택된 인터페이스:
  - H_01

⚠️  다음 인터페이스를 삭제하시겠습니까? (y/N): y

💾 새 파일 생성 중: config_deleted_20251020_120100.json

============================================================
🗑️  인터페이스 삭제 시작
============================================================
✅ H_01 삭제 완료

💾 저장 완료: config_deleted_20251020_120100.json

============================================================
📊 작업 완료 요약
============================================================

✅ 삭제된 인터페이스: 1개
   - H_01

📁 생성된 파일: config_deleted_20251020_120100.json
```

#### `list` / `l` - 신규 인터페이스 목록 보기

```
명령어> list
# 또는
명령어> l

📋 신규 인터페이스 목록 (15개):
  [ 1] H-38
  [ 2] H-40
  [ 3] H-41
  ...
```

#### `list-all` / `la` - 전체 인터페이스 목록 보기

```
명령어> list-all
# 또는
명령어> la

📋 전체 인터페이스 목록 (83개):
  [  1] H_01
  [  2] H_02
  [  3] H_03
  ...
```

#### `clear` / `c` - 백업 파일 일괄 삭제

백업 파일(`config_backup_*.json`)이 쌓이면 이 명령어로 일괄 삭제할 수 있습니다.

```
명령어> clear
# 또는
명령어> c

🗑️  백업 파일 3개 발견:
  - config_backup_20251020_120000.json
  - config_backup_20251020_120100.json
  - config_backup_20251020_120200.json

모두 삭제하시겠습니까? (yes/no): yes
✅ 삭제: config_backup_20251020_120000.json
✅ 삭제: config_backup_20251020_120100.json
✅ 삭제: config_backup_20251020_120200.json

✅ 3개 파일이 삭제되었습니다.
```

#### `help` / `h` - 도움말 보기

```
명령어> help
# 또는
명령어> h

📖 명령어 도움말

  add         신규 인터페이스를 추가합니다
              엑셀에서 새로운 인터페이스를 파싱하여
              새 JSON 파일로 저장합니다

  delete      기존 인터페이스를 삭제합니다
              선택한 인터페이스를 제거한 새 파일을 생성합니다

  list        추가 가능한 신규 인터페이스 목록을 보여줍니다

  list-all    현재 등록된 모든 인터페이스 목록을 보여줍니다

  help        이 도움말을 표시합니다

  exit        프로그램을 종료합니다
```

#### `exit` / `q` - 프로그램 종료

```
명령어> exit
# 또는
명령어> q

👋 프로그램을 종료합니다.
```

---

## 💡 사용 팁

### 빠른 작업 플로우

```bash
# 프로그램 시작
python3 sync_interface.py

# 신규 목록 확인
명령어> l

# 빠르게 추가
명령어> a 1,2,3

# 전체 목록 확인
명령어> la

# 빠르게 삭제
명령어> d H_100,H_103

# 백업 파일 정리
명령어> c

# 종료
명령어> q
```

### 연속 작업 가능!

**이전 방식** (매번 리셋):
```
python3 sync_interface.py  # 실행
add 명령 실행
프로그램 종료  # 😡 다시 실행해야 함

python3 sync_interface.py  # 다시 실행
delete 명령 실행
...
```

**새로운 방식** (계속 사용):
```
python3 sync_interface.py  # 한 번만 실행
명령어> a 1,2,3            # 추가
명령어> d H_99             # 삭제
명령어> l                  # 목록 확인
명령어> c                  # 백업 정리
명령어> q                  # 종료
```

### 📟 명령줄 옵션 모드

고급 사용자를 위한 명령줄 옵션도 지원합니다:

#### 도움말 보기

```bash
python3 sync_interface.py -h
```

```
usage: sync_interface.py [-h] [-c CONFIG] [-e EXCEL] [-o OUTPUT] [--list] [--delete] [--list-all] [-v]

KHC-케어챗 인터페이스 자동 구성 프로그램

options:
  -h, --help            도움말 표시
  -c CONFIG, --config CONFIG
                        입력 config.json 파일 경로 (기본값: config.json)
  -e EXCEL, --excel EXCEL
                        엑셀 설계서 파일 경로 (기본값: config.xlsx)
  -o OUTPUT, --output OUTPUT
                        출력 파일명 (기본값: config_updated_YYYYMMDD_HHMMSS.json)
  --list                신규 인터페이스 목록만 출력하고 종료
  --delete              기존 인터페이스 삭제 모드
  --list-all            모든 인터페이스 목록 출력하고 종료
  -v, --version         프로그램 버전 표시
```

#### 신규 인터페이스 목록만 확인

```bash
python3 sync_interface.py --list
```

#### 전체 인터페이스 목록 확인

```bash
python3 sync_interface.py --list-all
```

#### 삭제 모드로 실행

```bash
python3 sync_interface.py --delete
```

#### 출력 파일명 지정

```bash
python3 sync_interface.py -o config_new.json
```

## 📂 파일 구조

```
.
├── sync_interface.py      # 메인 프로그램
├── requirements.txt       # 의존성 패키지 목록
├── README.md             # 이 문서
├── config.json           # 입력: 기존 config 파일 (병원별로 다름)
├── config.xlsx           # 입력: 인터페이스 설계서 엑셀
├── config_updated_*.json # 출력: 추가 후 생성된 파일
├── config_deleted_*.json # 출력: 삭제 후 생성된 파일
└── update_log.json       # 작업 이력 로그
```

## 🔍 작동 원리

### 1. 신규 인터페이스 탐지

- `config.xlsx`의 모든 시트 목록을 읽음
- `H-숫자` 형식의 시트만 필터링
- `config.json`의 `request` 섹션과 비교
- 없는 인터페이스를 신규로 탐지

### 2. 엑셀 시트 파싱

각 H-코드 시트에서:

#### Request 섹션
- "Request" 키워드를 찾아 시작점 탐지
- 파라미터 테이블 헤더 찾기 (순번, 구분, 파라미터명(한글), 파라미터명(영문), ...)
- 각 파라미터의 데이터 타입, alias(영문명) 추출
- "Header", "Body", "Param"은 제외
- List/Map 타입의 경우 attribute 구조 자동 생성

#### Response 섹션
- "Response" 키워드를 찾아 시작점 탐지
- 응답 필드 테이블 헤더 찾기
- 각 필드의 데이터 타입, alias(영문명) 추출
- List 타입의 경우 attribute 구조 자동 생성

#### URL 추출
- "인터페이스목록" 시트의 C열(탭ID)에서 H-코드 찾기
- 해당 로우의 E열(URL)을 subPath로 사용

### 3. JSON 구조 생성

```json
{
  "request": {
    "H_XX": {
      "methodType": "GET/POST",
      "subPath": "/api/dfd/v1/...",
      "parameter": {
        "param_name": {
          "dataType": "String/Date/List/...",
          "split": false,
          "alias": "param_name"
        }
      }
    }
  },
  "response": {
    "H_XX": {
      "success": { ... },
      "error": { ... },
      "data": {
        "attribute": {
          "field_name": {
            "dataType": "string/list/...",
            "split": false,
            "alias": "field_name"
          }
        }
      }
    }
  }
}
```

### 4. 파일 저장

- 원본 `config.json`은 절대 수정하지 않음
- 새로운 파일로 저장:
  - 추가: `config_updated_YYYYMMDD_HHMMSS.json`
  - 삭제: `config_deleted_YYYYMMDD_HHMMSS.json`
- 작업 이력을 `update_log.json`에 기록

## 🛡️ 에러 처리

### JSON 형식 오류

```
❌ config.json 파일 형식 오류:
   Expecting property name enclosed in double quotes: line 10 column 5
   파일이 올바른 JSON 형식인지 확인하세요.
```

### 엑셀 파일 읽기 오류

```
❌ 엑셀 파일 읽기 오류:
   [Errno 2] No such file or directory: 'config.xlsx'
   엑셀 파일이 올바른 형식인지 확인하세요.
```

### JSON 구조 오류

```
❌ config.json 구조 오류:
   필수 키가 없습니다: 'request'
   'request'와 'response' 키가 있는지 확인하세요.
```

## 📊 로그 파일 (`update_log.json`)

모든 작업은 자동으로 로그에 기록됩니다:

```json
[
  {
    "timestamp": "2025-10-20T16:11:17.123456",
    "operation": "add",
    "added_count": 3,
    "added_codes": ["H_38", "H_40", "H_41"],
    "failed_count": 0,
    "failed_codes": []
  },
  {
    "timestamp": "2025-10-20T16:25:30.654321",
    "operation": "delete",
    "deleted_count": 1,
    "deleted_codes": ["H_01"],
    "failed_count": 0,
    "failed_codes": []
  }
]
```

## 💡 팁

### 1. 전체 추가

신규 인터페이스를 모두 추가하려면:
```
선택> all
```

### 2. 범위 선택

여러 인터페이스를 선택하려면:
```
선택> 1-5          # 1번부터 5번까지
선택> 1,3,5        # 1, 3, 5번
선택> 1-3,7,9-11   # 조합 가능
```

### 3. 작업 전 백업

중요한 작업 전에는 `config.json`을 백업하세요:
```bash
cp config.json config.json.backup
```

### 4. 생성된 파일 확인

새로 생성된 파일을 확인한 후:
```bash
# 만족하면
mv config_updated_20251020_120000.json config.json

# 또는
cp config_updated_20251020_120000.json config.json
```

## ❓ FAQ

### Q1: 기존 `config.json`이 수정되나요?
**A:** 아니요. 이 프로그램은 **절대 기존 파일을 수정하지 않습니다**. 항상 새 파일을 생성합니다.

### Q2: 엑셀 파일의 구조가 다르면 어떻게 하나요?
**A:** 엑셀 시트는 다음 구조를 따라야 합니다:
- "Request" 및 "Response" 섹션 구분
- 파라미터 테이블에 영문명 컬럼 필요
- "인터페이스목록" 시트에 URL 정보

### Q3: 인터페이스를 잘못 추가했어요.
**A:** 삭제 모드를 사용하세요:
```
명령어 입력> delete
```

### Q4: 프로그램이 멈췄어요.
**A:** `Ctrl+C`를 눌러 안전하게 종료할 수 있습니다.

### Q5: 특정 파일 경로를 사용하고 싶어요.
**A:** 명령줄 옵션을 사용하세요:
```bash
python3 sync_interface.py -c /path/to/config.json -e /path/to/excel.xlsx
```

## 🐛 문제 해결

### Python 버전 확인
```bash
python3 --version  # 3.10 이상이어야 함
```

### 패키지 설치 확인
```bash
pip3 list | grep pandas
pip3 list | grep openpyxl
```

### 가상 환경 활성화 확인 (가상환경 사용 시)
```bash
which python  # venv 폴더 내의 python이어야 함
```

## 📝 변경 이력

### v1.0.0 (2025-10-20)
- ✅ 대화형 CLI 인터페이스 추가
- ✅ 파일 업로드 안내 기능
- ✅ 신규 인터페이스 자동 탐지
- ✅ 인터페이스 추가/삭제 기능
- ✅ 엑셀 시트 자동 파싱
- ✅ URL 자동 추출 (인터페이스목록 시트)
- ✅ 안전한 파일 생성 (원본 보존)
- ✅ 작업 이력 로그

## 📧 문의

문제가 발생하거나 개선 제안이 있으시면 개발팀에 문의하세요.

---

**Made with ❤️ for KHC-케어챗 프로젝트**
