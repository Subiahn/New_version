# netscout-auto v0.91 릴리스 노트

v0.90(`Subiahn/netscout_auto` 커밋 `aedb800`) 기준입니다.
기존 단계별 명령, 설정 파일 형식, 출력 폴더 구조는 v0.90과 같아서 기존 사용법을 그대로 쓸 수 있습니다.

## 새 기능: `pipeline` 명령

조회 단계를 사람 개입 없이 한 번에 실행합니다.

```bash
python3 -m netscout pipeline --config ./config/config.test.yaml --env ./config/.env.local
python3 -m netscout pipeline --config ./config/config.test.yaml --env ./config/.env.local --device DEV1 --interface if1
```

```text
① Inventory ─▶ ② Top 50 (Interface별) ─▶ ③ 등록 상태 표시·제외 ─▶ ④ Detail (Top 50 − 수동등록) ─▶ ⑤ 후보 + Hostname (Application별)
```

- 전체 Device/Interface, 또는 `--device`/`--interface`로 고른 Interface 하나를 실행합니다. 하나로 정해지지 않으면 조회 전에 멈추고 후보를 보여줍니다.
- Top 50 직후 `pure_xlsx/`의 순수 Inventory와 비교해 각 행에 `수동등록`/`미등록`을 표시합니다(`top.xlsx`의 `Registration Status` 열, 행은 지우지 않음). Detail은 Top 50에서 수동등록을 뺀 나머지 전부를 조회합니다.
- 결과는 `output/YYYYMMDD/run_HHMMSS/<Device>__<Interface>/{top.xlsx, detail/<APP>.xlsx}`와 `_by_app/<APP>/{candidates.xlsx, candidates.yaml, hostname.xlsx}`로 저장됩니다. 실행마다 새 폴더라 다른 실행과 섞이지 않습니다.
- Hostname은 사내 웹 조회 사이트(`config/hostname_lookup.yaml`)로 조회하고, 여러 Application에 같은 IP가 있으면 한 번만 조회합니다.
- 순수 Inventory나 Hostname 설정이 없으면 API를 호출하기 전에 멈춥니다. `--dry-run`은 Data API를 호출하지 않습니다.
- 단계별 건수와 실패 목록을 `pipeline_summary.yaml`에 남깁니다.
- Application 등록은 포함하지 않습니다. 결과를 검토한 뒤 `tools/registration/`으로 진행합니다.
- 단계별 명령(`top`, `detail-targets-yaml`, `filter-detail-targets` 등)의 동작과 출력 구조는 바꾸지 않았습니다.

## 제거: Oracle Hostname 조회

- `tools/oracle_query_hostname.py`, Oracle 설정 예시(`config/oracle_hostname*.yaml`, `tnsnames*.ora`, `*.password.example`),
  Oracle XE 11g Docker Lab(`docker/oracle11g-lab/`)을 제거했습니다.
- Oracle Instant Client / SQL*Plus는 더 이상 필요하지 않습니다.
- Hostname 설정 예시에서 이 도구가 읽지 않던 `require_td_align_center` 키를 뺐습니다. (`hostname-lookup`은 표의 모든 `<td>`를 셉니다. 기존 설정은 그대로 동작합니다.)

## Application 등록 도구 수정

실제 등록 경로(`netscout_sync.py` → `plan_sync`)에 빠져 있던 검사를 추가했습니다.
이 검사들은 `registration_rules.preflight`에만 있었는데, 이 함수는 테스트에서만 호출되고 있었습니다.

| 경우 | v0.90 | v0.91 |
|---|---|---|
| 같은 Excel 안의 두 Application이 같은 IP 사용 | 둘 다 `CREATE` | 뒤쪽이 `CONFLICT` |
| 부모 Application이 NETSCOUT에 없음 (CHILD 등) | `CREATE` → 적용 중 API 오류 | `CONFLICT` |
| URL이 다른 Application에서 이미 사용 중 | `CREATE` | `CONFLICT` |
| CHILD의 부모가 Well Known App이 아님 (SBA·URL 앱) | `CREATE` → 적용 중 API 오류 가능 | `CONFLICT` |

`CONFLICT`가 하나라도 있으면 `--apply`는 아무것도 적용하지 않습니다(기존 동작과 같음).

`netscout_sync.py`가 `--config`(+ `--env`)로 조회와 같은 설정·계정 파일을 읽습니다. 등록 권한이 다른 계정은 `NETSCOUT_SYNC_USERNAME`/`NETSCOUT_SYNC_PASSWORD`로 구분합니다. 예전 옵션(`--base-url`, `--username`)도 그대로 쓸 수 있습니다.

적용 중 실패하면 그 자리에서 멈추고 `results.json`에 항목별 상태(`VERIFIED`, `FAILED`, `WRITTEN_NOT_VERIFIED`, `NOT_ATTEMPTED`)를 남깁니다.

`make_registration.py`에 `--run-dir`를 추가했습니다. `pipeline` run 폴더의 `_by_app/<APP>/` Hostname 결과(Application별 최신 파일)를 검토 Excel 하나로 모읍니다. 기존 `--input`(파일 하나)도 그대로 쓸 수 있습니다. `--output`을 생략하면 결과 이름에 Device·Interface·Application이 자동으로 붙습니다(예: `registration_review_DEV1_if1_HTTPS.xlsx`). 검토 Excel은 입력 칸을 앞에 모으고 선택·출처 칸을 접었으며, 같은 IP:Port를 한 행으로 합치고, `Review`에는 확인할 점만 적고, 빈 필수 칸을 빨간색으로 표시하며, `안내` 시트를 넣었습니다. Config API v6.3.4 가이드에 맞춰 `Protocol` 칸은 비워도 되게 했고(부모 값 사용), CHILD 부모는 run 폴더 Inventory의 Well Known App 목록(`부모 목록` 시트)에서 고를 수 있습니다. 하나로 모으면 Application 사이에 겹치는 IP도 계획 확인에서 `CONFLICT`로 잡힙니다.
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

## 안정성 / 보안 개선

- **자동 재시도 + 연결 재사용:** 연결 실패나 HTTP 502/503/504가 나면 최대 3번까지 짧은 간격(backoff)으로 다시 시도합니다.
  같은 서버로 가는 연결은 재사용합니다. (`src/netscout_automation/http_session.py`)
- **Excel 수식 실행 방지:** hostname, application 이름처럼 외부에서 받아온 값이 `=`로 시작해도 Excel에서 수식으로 실행되지 않고 텍스트로 저장됩니다.
  셀 값 자체는 바뀌지 않으므로 다시 읽어도 원래 값이 그대로 나옵니다.
- **vendor 우선순위:** 이전에는 `vendor/` 폴더가 pip로 설치된 패키지보다 우선했습니다.
  이제는 설치된 패키지를 먼저 쓰고, 설치된 게 없을 때(폐쇄망 등)만 `vendor/`를 씁니다.

## CLI

- `--env`를 생략하면 `config/.env.local`을 먼저 찾고, 없으면 루트의 `.env.local`을 찾습니다. (이전: 루트만 찾음. 문서는 `config/.env.local` 기준)
- `--version` 추가: `python -m netscout --version` → `netscout-auto v0.91`
- `--debug`를 명령 앞뒤 어디에 붙여도 동작합니다. (예: `python -m netscout --top ... --debug`)
- `--debug --top ...`처럼 플래그형 명령이 맨 앞이 아니어도 인식합니다.
- `targets-yaml`에 `--output-dir` 추가: `--output`을 지정하지 않았을 때 `<output-dir>/YYYYMMDD/02_targets/targets.yaml`에 저장합니다. (기본값 `output`, 이전과 같음)
- 버전 표기를 `src/netscout_automation/__init__.py`의 `__version__` 한 곳에서 관리합니다. (이전: 코드는 `8.8`, 문서는 v0.90으로 서로 달랐음)

## 개발 환경

- 테스트 추가: 핵심 수정, CLI/Excel, pipeline(가짜 NETSCOUT·Hostname 서버로 처음부터 끝까지 실행), 등록 검사. 전체 98개(+ subtests 4개), 네트워크 호출 없이 실행됩니다.
- GitHub Actions CI 추가: Ubuntu / Windows × Python 3.12 / 3.13에서 `ruff check`와 `pytest`를 실행합니다.

## 정리 (삭제한 파일)

어디서도 실행되지 않는 코드와, 새 운영 가이드로 대체된 문서를 지웠습니다. 필요하면 Git 기록에서 볼 수 있습니다.

- 코드: 예전 CLI `src/netscout_automation/cli.py`와 그것만 쓰던 모듈(`unified_report`, `tcp_other`, `registration_candidates`, `data_probe`, `raw_inspection`, `exporters`), 호출되지 않던 `token_manager.py`, 중복 Hostname 도구(`tools/lookup_hostname.py`, `tools/hostname_lookup_from_candidates.py`), `tools/hostname_lookup_old.py`, 빈 예약 폴더 `tools/nca/`
- 문서: v0.87·v0.88·v0.90 설계 노트, v0.90 수동 검증·E2E·파일명 테스트 가이드, v0.90 릴리스 노트·검증 결과, 예전 `V8/README.md`(결과 Excel 설명과 API 흐름은 운영 가이드 4장과 부록 B로 옮김)
- 이동·이름 변경: `.env.local.example` → `config/.env.local.example`, `DEPENDENCIES_V0_90.md` → `DEPENDENCIES.md`, `UPGRADE_GUIDE_V087_TO_V090.md` → `UPGRADE_GUIDE_V087_TO_V091.md`

## 문서

- [운영 가이드](OPERATIONS_GUIDE.md)를 전체 운영 기준 문서로 새로 썼습니다: 준비, `pipeline`, 단계별 실행(1~5단계), 등록, 재개, 오류 대응, 검증 체크리스트.
- README는 개요·빠른 시작·문서 안내로 줄이고, Ubuntu/Windows 가이드는 설치와 첫 실행 중심으로 정리했습니다.
- tools·등록 도구·Hostname Lab 문서를 실제 옵션과 결과 경로에 맞게 고쳤습니다.

## 업그레이드

새 폴더에 설치하고 설정 파일만 옮깁니다. 자세한 방법은 [v0.87 → v0.91 업그레이드 가이드](UPGRADE_GUIDE_V087_TO_V091.md)를 참고하십시오. 설정 파일 형식은 바뀌지 않았습니다.

```bash
python3 -m netscout --version
python3 -m pytest -q
```

## 이번 버전에서 하지 않은 것

- 등록 도구(`tools/registration/`)는 안전을 위해 별도 클라이언트를 쓰는 구조를 그대로 유지했습니다.
- IP/Port 후보에는 출발지와 목적지 IP가 모두 들어갑니다(기존 동작 유지).
