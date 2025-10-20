# 🚀 빠른 설치 가이드 (macOS)

## 1단계: Homebrew 설치

터미널을 열고 다음 명령어를 실행하세요:

```bash
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
```

설치 후 Homebrew가 제대로 설치되었는지 확인:

```bash
brew --version
```

## 2단계: Python 3 설치

```bash
brew install python3
```

설치 확인:

```bash
python3 --version
pip3 --version
```

출력 예시:
```
Python 3.11.5
pip 23.2.1 from ...
```

## 3단계: 프로젝트 폴더로 이동

```bash
cd ~/workspace/json-config
```

## 4단계: 필요한 패키지 설치

```bash
pip3 install -r requirements.txt
```

또는 개별 설치:

```bash
pip3 install pandas openpyxl
```

설치 확인:

```bash
pip3 list | grep pandas
pip3 list | grep openpyxl
```

## 5단계: 프로그램 실행

```bash
python3 sync_interface.py
```

---

## 🎯 한 줄 명령어 (전체 설치)

이미 Homebrew가 설치되어 있다면:

```bash
brew install python3 && pip3 install pandas openpyxl
```

---

## ⚠️ 문제 해결

### "command not found: brew"

Homebrew가 설치되지 않았습니다. 1단계부터 다시 시작하세요.

### "command not found: python3"

```bash
brew install python3
```

### "No module named 'pandas'" 또는 "No module named 'openpyxl'"

```bash
pip3 install pandas openpyxl
```

### "Permission denied"

관리자 권한 없이 설치하려면:

```bash
pip3 install --user pandas openpyxl
```

---

## 💡 가상 환경 사용 (선택사항)

프로젝트별로 패키지를 분리하고 싶다면:

```bash
# 가상 환경 생성
python3 -m venv venv

# 가상 환경 활성화
source venv/bin/activate

# 패키지 설치
pip install pandas openpyxl

# 프로그램 실행
python sync_interface.py  # 가상환경에서는 python도 가능

# 사용 후 비활성화
deactivate
```

---

**설치 완료! 이제 `python3 sync_interface.py`로 프로그램을 실행할 수 있습니다.** 🎉

