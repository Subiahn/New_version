# 의존성 (v0.91)

| 구분 | 항목 | 확인한 버전 | 설치 |
|---|---|---:|---|
| Runtime | Python | 3.12 (3.13에서도 테스트) | 별도 설치 |
| Python | requests | 2.32.3 | `requirements.txt` 또는 `vendor/` |
| Python | urllib3 | 2.3.0 | `requirements.txt` 또는 `vendor/` |
| Python | openpyxl | 3.1.5 | `requirements.txt` 또는 `vendor/` |
| Python | PyYAML | 6.0.2 | `requirements.txt` 또는 `vendor/` |
| Python | certifi, charset-normalizer, idna | 2024.12.14, 3.4.1, 3.10 | requests와 함께 설치 / `vendor/` |
| 테스트 | pytest | 8 이상 | `requirements.txt` |
| 선택 | Docker Engine + Compose | 29.6.1 / 5.3.0에서 확인 | Hostname Lab에만 필요 |
| 선택 | netcat-openbsd | 배포판 버전 | Ubuntu 포트 점검용 |

## 설치 방식

- **인터넷 가능:** `python -m pip install -r requirements.txt` (가상환경 권장)
- **폐쇄망:** 설치 없이 실행하면 `vendor/`의 패키지를 씁니다. `vendor/`의 바이너리 확장(`.pyd`)은 Windows CPython 3.12 x64용이며, 다른 환경에서는 순수 Python 버전으로 동작합니다.
- 설치된 패키지와 `vendor/`가 둘 다 있으면 **설치된 패키지를 먼저** 씁니다(보안 패치 반영).

## 필요 없는 것

- Oracle Instant Client, SQL*Plus, Oracle XE Lab: v0.91에서 Oracle Hostname 조회 기능을 제거했습니다. Hostname은 사내 웹 조회 사이트로 조회합니다.
