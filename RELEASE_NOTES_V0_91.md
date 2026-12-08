# netscout-auto v0.91 릴리스 노트

v0.90(`Subiahn/netscout_auto` 커밋 `aedb800`) 기준입니다.
기존 단계별 명령, 설정 파일 형식, 출력 폴더 구조는 v0.90과 같아서 기존 사용법을 그대로 쓸 수 있습니다.

## 새 기능: `pipeline` 명령

Inventory 조회부터 Hostname Excel까지 사람 개입 없이 한 번에 실행합니다.

```bash
python3 -m netscout pipeline --config ./config/config.test.yaml --env ./config/.env.local
```

- 전체 Device/Interface를 자동으로 조회합니다. (`--device-filter`, `--interface-filter`로 줄일 수 있음)
- `pure_xlsx/`의 순수 Inventory와 방금 조회한 Inventory를 비교해 직접 등록한 Application을 찾고, Detail 조회에서 제외합니다.
  기존 `compare-inventory-apps` + `filter-detail-targets`와 같은 로직이며 `TCP_OTHER`/`UNKNOWN` 계열은 보호됩니다.
- Hostname은 사내 웹 조회 사이트(`config/hostname_lookup.yaml`)로 조회하고, 여러 Application에 같은 IP가 있으면 한 번만 조회합니다.
- 실행마다 `output/YYYYMMDD/pipeline_HHMMSS/` 아래에 기존과 같은 단계별 폴더(00_inventory ~ 05_hostname)로 저장합니다.
  같은 날 다른 실행 결과와 섞이지 않습니다.
- 순수 Inventory나 Hostname 설정이 없으면 API를 호출하기 전에 멈춥니다. `--dry-run`은 Data API를 호출하지 않습니다.
- 단계별 건수와 실패 목록을 `pipeline_summary.yaml`에 남깁니다.
- Application 등록은 포함하지 않습니다. 결과를 검토한 뒤 `tools/registration/`으로 진행합니다.

## 제거: Oracle Hostname 조회

- `tools/oracle_query_hostname.py`, Oracle 설정 예시(`config/oracle_hostname*.yaml`, `tnsnames*.ora`, `*.password.example`),
  Oracle XE 11g Docker Lab(`docker/oracle11g-lab/`)을 제거했습니다.
- Oracle Instant Client / SQL*Plus는 더 이상 필요하지 않습니다.
- v0.90 당시 기록 문서(v0.90 릴리스 노트, E2E 보고서, 설계 노트, v0.87→v0.90 업그레이드 가이드)에는 Oracle 내용이 남아 있습니다. 이 문서들은 v0.90 기준 기록입니다.

## Application 등록 도구 수정

실제 등록 경로(`netscout_sync.py` → `plan_sync`)에 빠져 있던 검사를 추가했습니다.
이 검사들은 `registration_rules.preflight`에만 있었는데, 이 함수는 테스트에서만 호출되고 있었습니다.

| 경우 | v0.90 | v0.91 |
|---|---|---|
| 같은 Excel 안의 두 Application이 같은 IP 사용 | 둘 다 `CREATE` | 뒤쪽이 `CONFLICT` |
| 부모 Application이 NETSCOUT에 없음 (CHILD 등) | `CREATE` → 적용 중 API 오류 | `CONFLICT` |
| URL이 다른 Application에서 이미 사용 중 | `CREATE` | `CONFLICT` |

`CONFLICT`가 하나라도 있으면 `--apply`는 아무것도 적용하지 않습니다(기존 동작과 같음).

적용 중 실패하면 그 자리에서 멈추고 `results.json`에 항목별 상태(`VERIFIED`, `FAILED`, `WRITTEN_NOT_VERIFIED`, `NOT_ATTEMPTED`)를 남깁니다.
이전에는 실패한 항목이 `UNKNOWN`으로 남고 나머지 항목은 기록되지 않았습니다.

## 버그 수정

### 1. Batch 실행 속도 개선 (`run-targets`, `run-detail-targets`)
- **이전:** 대상마다 Application / Device / Interface 전체 목록(Inventory)을 처음부터 다시 조회했습니다.
  Device가 20대이고 대상이 50개면 Config API 호출이 1,000번 이상 나갔습니다.
- **변경:** Batch 전체에서 Inventory를 한 번만 조회해 모든 대상이 같이 씁니다.
  `--dry-run`일 때는 Inventory를 조회하지 않습니다.
- 단일 명령(`top`, `detail`)은 이전과 똑같이 동작합니다.

### 2. Data API 인증 설정이 적용되지 않던 문제
- **이전:** config의 `auth_type` / `data_auth_type`과 상관없이 Data API(`/dbonequerydata`)에는 항상 Basic Auth를 보냈습니다.
- **변경:** `data_auth_type`(지정하지 않으면 `auth_type`)에 따라 Basic Auth 또는 NSSESSIONID cookie를 보냅니다.
  기본값은 `basic`이라서 기존 설정은 그대로 동작합니다.

### 3. NSSESSIONID 재발급 후에도 예전 토큰을 쓰던 문제
- **이전:** 새 토큰을 env 파일에 저장해도, 이미 환경변수에 들어 있던 예전 토큰이 계속 쓰였습니다.
  재발급할 때 config 옆에 임시 YAML 파일도 만들었습니다.
- **변경:** 새로 발급한 토큰이 바로 적용됩니다. 임시 파일은 만들지 않고, 토큰 파일 권한은 600(소유자만 읽기/쓰기, Linux/macOS)으로 설정합니다.

## 안정성 / 보안 개선

- **자동 재시도 + 연결 재사용:** 연결 실패나 HTTP 502/503/504가 나면 최대 3번까지 짧은 간격(backoff)으로 다시 시도합니다.
  같은 서버로 가는 연결은 재사용합니다. (`src/netscout_automation/http_session.py`)
- **Excel 수식 실행 방지:** hostname, application 이름처럼 외부에서 받아온 값이 `=`로 시작해도 Excel에서 수식으로 실행되지 않고 텍스트로 저장됩니다.
  셀 값 자체는 바뀌지 않으므로 다시 읽어도 원래 값이 그대로 나옵니다.
- **vendor 우선순위:** 이전에는 `vendor/` 폴더가 pip로 설치된 패키지보다 우선했습니다.
  이제는 설치된 패키지를 먼저 쓰고, 설치된 게 없을 때(폐쇄망 등)만 `vendor/`를 씁니다.

## CLI

- `--version` 추가: `python -m netscout --version` → `netscout-auto v0.91`
- `--debug`를 명령 앞뒤 어디에 붙여도 동작합니다. (예: `python -m netscout --top ... --debug`)
- `--debug --top ...`처럼 플래그형 명령이 맨 앞이 아니어도 인식합니다.
- `targets-yaml`에 `--output-dir` 추가: `--output`을 지정하지 않았을 때 `<output-dir>/YYYYMMDD/02_targets/targets.yaml`에 저장합니다. (기본값 `output`, 이전과 같음)
- 버전 표기를 `src/netscout_automation/__init__.py`의 `__version__` 한 곳에서 관리합니다. (이전: 코드는 `8.8`, 문서는 v0.90으로 서로 달랐음)

## 개발 환경

- 테스트 추가: 핵심 수정, CLI/Excel, pipeline(가짜 NETSCOUT·Hostname 서버로 처음부터 끝까지 실행), 등록 검사. 전체 72개, 네트워크 호출 없이 실행됩니다.
- GitHub Actions CI 추가: Ubuntu / Windows × Python 3.12 / 3.13에서 `ruff check`와 `pytest`를 실행합니다.
- 어디서도 참조하지 않는 `tools/hostname_lookup_old.py`를 `legacy/`로 옮겼습니다.

## 업그레이드

기존 v0.90 폴더에 덮어써도 됩니다. 설정 파일(`config/*.yaml`, `.env.local`)은 바꿀 필요가 없습니다.

```bash
python3 -m netscout --version
python3 -m pytest -q
```

## 이번 버전에서 하지 않은 것

- `src/netscout_automation/cli.py`와 이 파일에서만 쓰는 모듈(`unified_report`, `tcp_other`, `registration_candidates`, `data_probe`, `raw_inspection`)은
  `python -m netscout`에서 호출되지 않는 이전 CLI입니다. 지금은 그대로 두었고, 인증 수정(위 2번)만 같이 반영했습니다.
- 등록 도구(`tools/registration/`)는 안전을 위해 별도 클라이언트를 쓰는 구조를 그대로 유지했습니다.
