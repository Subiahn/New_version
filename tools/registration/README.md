# NETSCOUT Application 등록 도구

`pipeline`(또는 단계별 명령)의 Hostname 결과를 보고 NETSCOUT에 Application을 등록하는 독립 도구입니다.

- `python -m netscout`(조회 전용)과 분리된 도구입니다. 서버·계정은 조회와 같은 `config/config.test.yaml`, `config/.env.local`을 `--config`로 읽거나, 명령 옵션(`--base-url`, `--username`)으로 줍니다(3장).
- NETSCOUT에 쓰는 것은 `--apply`를 붙이고 `SYNC`를 입력했을 때뿐입니다. Application 삭제와 기존 IP/Port 제거는 하지 않습니다.
- 운영 절차 전체는 [운영 가이드 5장](../../OPERATIONS_GUIDE.md#5-application-등록)을 따르고, 이 문서는 입력 규칙과 판정 기준을 자세히 설명합니다.

```text
hostname.xlsx ─▶ ① make_registration.py ─▶ ② 사람이 입력 후 승인본 저장 ─▶ ③ netscout_sync.py (계획, GET만) ─▶ ④ netscout_sync.py --apply + SYNC ─▶ ⑤ ③ 재실행 → MATCHED
```

명령은 프로젝트 루트(`netscout.py`가 있는 폴더)에서 실행합니다. 예시는 bash 기준이며, Windows는 `python3` → `python`, `./` → `.\`로 바꿉니다.

## 구성

| 파일 | 역할 |
| ---- | ---- |
| `make_registration.py` | Hostname Excel(하나 또는 run 폴더 전체) → 검토용 등록 Excel. API 호출 없음 |
| `netscout_sync.py` | 현재 Application을 GET으로 조회해 계획을 만들고, `--apply`면 적용 |
| `registration_rules.py` | 입력값 검증, 같은 이름 행 합치기, XML 생성 |
| `sync_planner.py` | `CREATE` / `MATCHED` / `ADD_IP` / `ADD_PORT` / `CONFLICT` 판정 |
| `netscout_api.py` | 등록 도구 전용 Config API 클라이언트 |
| `tests/` | 등록 도구 자동 테스트 |

## 1. 등록 검토 Excel 만들기 (API 호출 없음)

```bash
# run 폴더의 모든 Application을 검토 Excel 하나로 (권장)
python3 ./tools/registration/make_registration.py --run-dir ./output/YYYYMMDD/run_HHMMSS

# Hostname 결과 파일 하나만
python3 ./tools/registration/make_registration.py --input ./output/YYYYMMDD/run_HHMMSS/_by_app/TCP_OTHER/hostname.xlsx
```

실행 예 (`--run-dir`). 행이 있는 Application만 한 줄씩 보여주고, Hostname을 하나도 못 찾은 Application은 개수로 줄여 보여줍니다:

```text
    1 rows  output/20261209/run_234118/_by_app/HTTPS/hostname.xlsx
    1 rows  output/20261209/run_234118/_by_app/TCP_OTHER/hostname_rerun.xlsx
    0 rows  64 apps (Hostname 없음)
Total 2 rows (Hostname found=2, same IP:Port merged; skipped_no_hostname=7) -> output/20261209/run_234118/registration_review_DEV1_if1_2apps.xlsx
```

| 옵션 | 설명 |
| ---- | ---- |
| `--run-dir` | run 폴더. `_by_app/<APP>/`마다 가장 최근 `hostname*.xlsx` 하나를 골라 모두 합침. 단계별 명령의 날짜 폴더(`output/YYYYMMDD`)를 주면 `05_hostname/<APP>/hostname_lookup*.xlsx`를 모음 |
| `--input` | Hostname 결과 Excel 하나. 1행에 `IP`, `Port`, `Hostname` 열이 있는 시트를 찾음. `--run-dir`와 둘 중 하나만 |
| `--output` | 결과 파일을 직접 지정. **이미 있으면 덮어쓰지 않고 멈춤**. 생략하면 아래 자동 이름 |
| `--sheet` | 위 조건을 만족하는 시트가 여러 개일 때 지정 (`--run-dir`면 모든 파일에 적용) |
| `--protocol TCP` / `UDP` | 옮겨지는 행이 **모두** 같은 프로토콜일 때만 `Protocol` 칸을 미리 채움 |

동작:

- `--run-dir`를 권합니다. 승인본·계획 확인·적용을 한 번씩만 하면 되고, 서로 다른 Application 사이에 겹치는 IP도 계획 확인에서 `CONFLICT`로 잡힙니다. 파일을 나누면 파일끼리는 비교하지 않습니다.
- 결과 파일 이름 (`--output` 생략 시): run 폴더(단계별은 날짜 폴더)에 `registration_review_<Device>_<Interface>_<Application>.xlsx`로 저장합니다.
  - Device/Interface는 Detail을 실제로 조회한 대상입니다. pipeline은 `detail_targets.yaml`, 단계별은 `02_targets/detail_targets*.yaml`에서 읽습니다.
  - 여러 개면 줄여 씁니다: Interface `MULTI_<N>if`, Application `<N>apps`. 예: `registration_review_DEV1_if1_HTTPS.xlsx`, `registration_review_DEV1_if1_12apps.xlsx`, `registration_review_MULTI_35if_120apps.xlsx`
  - 대상 YAML이 없으면 Device/Interface 없이 `registration_review_HTTPS.xlsx`처럼 만듭니다.
  - 같은 이름이 있으면 `_2`, `_3`을 붙여 기존 파일(사람이 고친 내용)을 덮어쓰지 않습니다.
  - `--input` 파일이 run 폴더 밖에 있으면 현재 폴더의 `registration.xlsx`에 저장합니다.
- Application 폴더에 Hostname을 다시 조회한 파일(예: `hostname_rerun.xlsx`)이 있으면 수정 시각이 가장 최근인 파일 하나만 씁니다.
- Hostname을 찾은 행만 `Registration` 시트로 옮깁니다. Hostname이 비었거나 `not found`, `-` 등인 행은 건너뜁니다. 행은 관측 Application, IP, Port 순으로 정렬됩니다.
- 모든 행은 `Register = N`으로 시작하고, `ApplicationName`, `RegistrationType`, `ParentApplication`은 비워 둡니다(자동으로 만들지 않음).
- 입력 Excel에 수식이 있으면 멈춥니다. 값으로 저장한 파일을 씁니다.

검토 Excel 구성:

| 위치 | 열 | 설명 |
| ---- | -- | ---- |
| 앞 (노란색) | `Register`, `ApplicationName`, `RegistrationType`, `ParentApplication`, `Protocol`, `IP`, `Port` | 직접 입력. `IP`, `Port`는 자동으로 채워짐. `Protocol`은 비워도 됨 |
| 가운데 | `Hostname`, `관측 Application`, `Review`, `Description` | 판단용 참고 정보와 확인할 점. `Description`만 선택 입력 |
| 뒤 (접힘) | `ApplicationGroup` ~ `Availability` | 선택 칸 (2.2) |
| 뒤 (접힘) | `Found`, `Site`, `Source URL`, `Error`, `Source` | 출처. `Source`는 `<APP>/<파일>:<시트>!<행>` |
| `부모 목록` 시트 | | `ParentApplication`으로 고를 수 있는 값 (아래 설명) |
| `안내` 시트 | | 유형별로 채울 칸, 입력 순서, 주의사항 |

- **같은 IP:Port는 한 행으로 합칩니다.** 여러 Application이나 조회 사이트에서 나온 같은 IP:Port는 한 행이 되고, `관측 Application`에 `HTTP, HTTPS`처럼 함께 적힙니다. IP만 같고 Port가 다르면 합치지 않습니다(IP × Port 조합 방지).
- **`Review`에는 확인할 점만 적힙니다:** Port 0 또는 비어 있음, Hostname이 여러 개, Protocol이 여러 개, Found 실패, 조회 Error. 비어 있으면 특이사항이 없는 행입니다.
- **선택 칸과 출처 칸**은 지우지 않고 접어 둡니다. 표 위쪽의 `+`를 누르면 펼쳐집니다.
- **입력 도움:** `Register`, `RegistrationType`, `Protocol`은 목록에서 고릅니다. `ParentApplication`은 목록에서 고르거나 직접 입력합니다. `Register=Y`인데 유형별 필수 칸(`ApplicationName`, `RegistrationType`, `ParentApplication`, SBA·CHILD의 `IP`, SBA·WKA의 `Port`, URL의 `URLAddress`)이 비어 있으면 그 칸이 빨간색, 선택한 행의 IP는 초록색으로 보입니다. 열 제목에 마우스를 올리면 설명이 나옵니다.
- **`부모 목록` 시트:** run 폴더의 `inventory.xlsx`(단계별은 `00_inventory/`의 최신 Inventory)에서 `ApplicationType`이 `Well Known Apps`인 앱을 모두 읽어 넣고, `ParentApplication` 목록이 이 시트를 씁니다. 맨 위는 기본 부모 `TCP`·`UDP`·`SCTP`(SBA·WKA)와 `HTTP`·`HTTPS`(URL·CHILD)입니다. Inventory를 찾지 못하면 시트 없이 기본 부모 5개만 목록에 넣고 실행 화면에 알려줍니다.
- **열을 지워도 됩니다.** 필수 칸(`Register` ~ `Port`)만 남겨도 등록 도구가 읽습니다. 다만 새 열을 만들어 값을 넣으면 `Unsupported option` 오류가 납니다.

## 2. Excel 입력 규칙

### 2.1 기본 칸

| 칸 | 입력 값 |
| -- | ------- |
| `Register` | `Y`면 등록 대상. `N`이나 빈 칸은 무시. 그 밖의 값은 오류 |
| `ApplicationName` | 최대 32자. `` ` ~ ! @ # $ % ^ & * + = \| \ " ' < > ? `` 문자 불가. 대소문자만 다른 이름은 같은 이름으로 봄 |
| `RegistrationType` | `SBA`(서버 IP+Port), `WKA`(Port만), `CHILD`(기존 앱 아래 Host), `URL` |
| `ParentApplication` | SBA/WKA: `TCP`·`UDP`·`SCTP` / CHILD: NETSCOUT에 있는 **Well Known App**(예: `HTTPS`, `FTP`. `TCP`·`UDP`·`SCTP`·`IP`, SBA·URL 앱은 불가) / URL: `HTTP`·`HTTPS` |
| `Protocol` | **비워도 됩니다.** NETSCOUT API에는 이 속성이 없고 프로토콜은 `ParentApplication`으로 정해집니다. SBA/WKA에 값을 넣으면 부모와 같아야 하고(대소문자 무관), CHILD/URL에서는 쓰지 않습니다 |
| `IP`, `Port` | 유형별로 2.2 표대로 입력 |
| `Description`, `ApplicationGroup`, `ApplicationTag` | 선택. URL 유형은 `Description`을 쓸 수 없음. `ApplicationTag`는 최대 1024자 |

값 형식:

- **IP**: 단일 IP 또는 CIDR(`10.1.1.0/24`). 여러 개는 쉼표로 구분합니다(SBA 최대 63개). CIDR은 네트워크 주소로 적습니다(`10.1.1.5/24`는 오류).
- **Port**: `443`, `8080-8090`, `443,8443`처럼 1~65535 범위로 적습니다. **Hostname 결과의 Port가 `0`(알 수 없음)이면 실제 포트로 고쳐야** 합니다. 그대로 두면 계획 단계에서 오류가 납니다.

### 2.2 유형별 입력

| 유형 | `IP` | `Port` | 추가로 쓸 수 있는 칸 |
| ---- | ---- | ------ | -------------------- |
| `SBA` | 필수 | 필수 | `ClientAddresses`(IPv4만, 최대 32개), `ClientPortRange`(`ClientAddresses`가 있을 때만) |
| `WKA` | 비워 둠 | 필수, 포트 1개 | `Logged`, `ResponseTime`, `Session`, `RecordingType`, `RecordingSize`, `Parameter`, `ErrorCodeFormat`, 응답시간 경계 5칸 |
| `CHILD` | 필수 (Host 주소) | 선택 (추가 포트) | WKA와 같음 |
| `URL` | 선택 (IPv4는 단일 IP만) | 비워 둠 | `URLAddress`(필수, `ParentApplication`과 같은 scheme. 예: `https://...`), `ExactMatch`(`true`/`false`), `ErrorCodeFormat` |

WKA/CHILD 추가 칸의 허용 값:

| 칸 | 값 |
| -- | -- |
| `Logged` | `Server`, `Client-Server`, `None`, `Reserved` |
| `ResponseTime`, `Session` | `Enabled`, `Disabled` |
| `RecordingType` | `Default`, `Full`, `None`, `Full Optimized`, `Custom` (`Custom`이면 `RecordingSize` 0~65535 필수) |
| `ErrorCodeFormat` | `ASCII`, `Decimal`, `Default`, `HEX` |
| `Fast`, `Expected`, `Degraded`, `ServiceLevel`, `Availability` | 응답시간 경계. 쓰려면 다섯 칸 모두 0 이상의 정수, 오름차순 |

유형에 없는 칸에 값을 넣으면 `Unsupported option` 오류로 멈춥니다.

### 2.3 같은 이름의 여러 행

같은 `ApplicationName`의 행들은 Application 하나로 합쳐집니다. 이때 **IP(CHILD는 Host 주소)만 합쳐지고, Port를 포함한 나머지 칸은 모든 행이 같아야** 합니다. Port가 다르면 `same name has different settings/ports` 오류가 납니다. 같은 서버에 포트가 여러 개면 한 행의 `Port`에 `443,8443`처럼 적습니다.

### 2.4 승인본 저장

검토본은 그대로 두고, 입력을 마친 파일을 새 이름으로 저장합니다. 예: `./validation_runs/registration_approved_YYYYMMDD.xlsx` (`validation_runs/` 폴더가 없으면 만듭니다). 수식 없이 값만 넣습니다. 이 도구는 `Registration` 시트(없으면 첫 시트)를 읽습니다.

## 3. 계획 확인 (NETSCOUT에 GET만)

설정 파일로 (조회와 같은 `config`·계정 파일 사용):

```bash
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xlsx --config ./config/config.test.yaml
```

```powershell
python .\tools\registration\netscout_sync.py --input .\validation_runs\registration_approved_YYYYMMDD.xlsx --config .\config\config.test.yaml
```

명령 옵션으로 (예전 방식, 그대로 됨):

```bash
read -s NETSCOUT_PASSWORD && export NETSCOUT_PASSWORD
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xlsx --base-url https://NETSCOUT_HOST:8443 --username DUMMY_ADMIN --ca-file ./internal-ca.pem
```

실행하면 맨 위에 어떤 서버·계정·인증서 설정을 쓰는지 한 줄로 보여줍니다(비밀번호는 출처만 표시).

```text
Server https://NETSCOUT_HOST:8443 | user DUMMY_ADMIN [config/.env.local (NETSCOUT_SYNC_USERNAME)] | password [config/.env.local (NETSCOUT_SYNC_PASSWORD)] | TLS ca-file ./internal-ca.pem
```

| 옵션 | 설명 |
| ---- | ---- |
| `--input` | (필수) 승인본 Excel |
| `--config` | 설정 YAML. `netscout.base_url`, `netscout.verify_ssl`, `netscout.ca_file`(등록 도구 전용, 선택)을 씀 |
| `--env` | 계정 파일. `--config`만 주면 `config/.env.local`(없으면 루트 `.env.local`) |
| `--base-url` | `https://호스트:포트`만. 경로·계정·쿼리를 넣으면 오류. `--config`보다 우선 |
| `--username` | 계정을 직접 지정. 이때 비밀번호는 환경변수 `NETSCOUT_PASSWORD` 또는 실행 중 입력만 씀 (계정 파일의 비밀번호는 안 씀) |
| `--ca-file` | 사내 CA 인증서 파일. `netscout.ca_file`보다 우선 |
| `--insecure` | 인증서 검증 끔. 자체 서명 인증서인 **테스트 서버에서만** |
| `--apply` | 4장. 없으면 계획만 |

값을 정하는 순서 (앞이 우선):

| 항목 | 순서 |
| ---- | ---- |
| 서버 | `--base-url` → config `netscout.base_url` |
| 인증서 | `--ca-file` / `--insecure` → config `netscout.ca_file` → config `verify_ssl: false`면 검증 끔 → 시스템 CA |
| 계정 | `--username` → 계정 파일 `NETSCOUT_SYNC_USERNAME` → 계정 파일 `NETSCOUT_USERNAME` |
| 비밀번호 | 환경변수 `NETSCOUT_PASSWORD` → 계정 파일에서 위 계정과 짝인 값(`NETSCOUT_SYNC_PASSWORD` 또는 `NETSCOUT_PASSWORD`) → 실행 중 입력 |

**등록 전용 계정:** 조회 계정(`NETSCOUT_USERNAME`)에 Application 등록 권한이 없으면, 계정 파일에 등록 권한이 있는 계정을 따로 넣습니다. 그러면 조회는 `NETSCOUT_USERNAME`, 등록은 `NETSCOUT_SYNC_USERNAME`을 씁니다. 파일에 비밀번호를 두고 싶지 않으면 `NETSCOUT_SYNC_PASSWORD` 줄을 빼면 실행할 때 입력받습니다.

```text
NETSCOUT_SYNC_USERNAME=등록권한계정
NETSCOUT_SYNC_PASSWORD=비밀번호
```

`auth_type: nssessionid`를 써도 등록 도구는 항상 계정·비밀번호(basic)로 접속합니다.

Excel 입력이 규칙에 맞지 않으면 NETSCOUT를 조회하기 전에 `ERROR: Row N: ...`으로 멈춥니다. 해당 행을 고치고 다시 실행합니다.

판정:

| 판정 | 의미 |
| ---- | ---- |
| `CREATE` | 같은 이름의 Application이 없어 새로 만듦 |
| `MATCHED` | 이미 같음. 아무것도 하지 않음 |
| `ADD_IP` | 기존 Application에 새 IP를 추가 (기존 IP 유지) |
| `ADD_PORT` | 기존 Application에 새 Port를 추가 (기존 Port 유지) |
| `CONFLICT` | 자동 적용하지 않음. 아래 중 하나 |

`CONFLICT`가 되는 경우:

- NETSCOUT에 있는 다른 Application과 서버/Host 주소가 겹침
- 같은 Excel 안의 앞쪽 Application과 서버/Host 주소가 겹침
- 새 Application의 `ParentApplication`이 NETSCOUT에 없음 (`TCP`·`UDP`·`SCTP`·`IP`는 예외)
- CHILD의 부모가 Well Known App이 아님 (예: SBA나 URL 앱 아래 CHILD). Config API v6.3.4는 Well Known App 아래의 CHILD만 지원합니다
- URL이 다른 Application에서 이미 쓰이거나 같은 Excel 안에 중복
- 기존 Application과 유형·부모 등 바꿀 수 없는 값이 다름

계획은 `results/sync_YYYYMMDD_HHMMSS_<마이크로초>/plan.json`에 저장됩니다. `CONFLICT`는 메시지를 보고 Excel을 고친 뒤 다시 계획을 확인합니다.

## 4. 적용 (`--apply`)

계획에 예상한 판정만 있고 `CONFLICT`가 없을 때, 같은 명령에 `--apply`를 붙입니다.

```bash
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xlsx --config ./config/config.test.yaml --apply
```

1. 계획을 다시 조회해 보여줍니다. `CONFLICT`가 하나라도 있으면 `ERROR: Conflicts exist; no changes applied`로 멈추고 아무것도 바꾸지 않습니다. 적용할 것이 없으면 `No changes required.`로 끝납니다.
2. `Type SYNC to apply the plan:`에 `SYNC`를 정확히 입력해야 적용합니다. 다른 값이면 `Cancelled; no writes performed.`
3. `CREATE`는 POST, `ADD_IP`/`ADD_PORT`는 `PUT /ng1api/ncm/applications/{name}`으로 보내고, 항목마다 다시 GET으로 확인합니다.
4. 끝나면 `Applied and verified N change(s)`가 나옵니다.

결과는 같은 `results/sync_*/` 폴더의 `plan.json`, `results.json`, 요청 XML(`0001_CREATE.xml` 등)에 남습니다. 요청이 HTTP 오류로 실패하면 응답이 `last_http_error.txt`에 저장됩니다.

| `results.json` 상태 | 의미 |
| ------------------- | ---- |
| `VERIFIED` | 적용 후 GET으로 확인 완료 |
| `FAILED` | POST/PUT 요청 실패 (반영 안 됨) |
| `WRITTEN_NOT_VERIFIED` | 요청은 성공했지만 재조회 확인 실패. NETSCOUT 화면에서 직접 확인 |
| `NOT_ATTEMPTED` | 앞 항목 실패로 시도하지 않음 |

- 하나라도 실패하면 그 자리에서 멈춥니다. 이미 적용한 앞 항목은 되돌리지 않습니다.
- `ADD_IP`/`ADD_PORT`의 PUT은 바뀐 칸만이 아니라 승인본의 칸 전체에 기존 값과 새 값의 합집합을 담아 보냅니다. nGeniusONE v6.3.4가 PUT에 `ApplicationType` 같은 식별 칸을 요구하기 때문입니다.

## 5. 적용 후 확인

1. 같은 승인본으로 3장을 다시 실행해 전부 `MATCHED`(`Plan only; 0 applicable change(s)`)인지 확인합니다.
2. 새로 등록한 Application은 다음 `pipeline`부터 `수동등록`으로 표시되어 Detail에서 빠집니다. 테스트로 만든 Application은 NETSCOUT 화면에서 정리합니다.

## 6. 자주 나는 오류

| 메시지 | 원인 | 조치 |
| ------ | ---- | ---- |
| `Output already exists; use a new path ...` | `--output`으로 준 파일이 이미 있음 | 새 `--output` 이름, 또는 `--output`을 빼고 자동 이름 사용 |
| `Specify --sheet; eligible sheets: ...` | `IP`/`Port`/`Hostname` 시트가 여러 개 | `--sheet` 지정 |
| `No hostname Excel under ...` / `Run folder not found` | `--run-dir` 경로 오류, 또는 `--skip-hostname`으로 실행한 run | run 폴더 경로 확인. Hostname 결과가 없으면 6.2(운영 가이드)대로 먼저 조회 |
| `Row N: Invalid ApplicationName ...` | 빈 이름, 32자 초과, 금지 문자 | 2.1대로 수정 |
| `Row N: Port must be 1-65535` / `Invalid port list/range` | Port `0` 또는 형식 오류 | 실제 포트로 수정 |
| `Row N: SBA ParentApplication must be TCP, UDP or SCTP, got HTTP ...` | SBA/WKA의 부모로 `HTTP` 같은 앱을 고름 | SBA/WKA는 `TCP`·`UDP`·`SCTP`. 기존 앱(HTTP 등) 아래로 넣으려면 `RegistrationType`을 `CHILD`로 |
| `Row N: Protocol ... does not match ParentApplication ...` | `Protocol`과 부모가 다름 | `Protocol`을 비우거나 부모와 같게 |
| 계획에 `CHILD parent must be a Well Known App: ...` | CHILD 부모가 SBA·URL 앱 | `부모 목록` 시트의 앱으로 바꾸거나, 그 서버를 SBA로 등록 |
| `Row N: same name has different settings/ports` | 같은 이름 행의 Port 등이 다름 | 2.3대로 한 행에 Port를 모음 |
| `Row N: WKA classifies by port only: clear IP (...)` | WKA 행에 IP가 남아 있음 (검토 Excel은 IP가 자동으로 채워짐) | WKA면 IP 칸을 비움. 서버 IP로 분류하려면 SBA 또는 CHILD |
| `Row N: Unsupported option for <유형>: <칸>` | 그 유형에 없는 칸에 값 | 해당 칸 비움 |
| `Use the new registration template ...` | `RegistrationType`/`ParentApplication` 열이 없는 예전 양식 | `make_registration.py`로 다시 만듦 |
| `--base-url must be https://host:port ...` | http, 경로 포함 등 (config의 `base_url`도 같음) | `https://호스트:포트`만 |
| `Server is not set` / `Username is not set` | 서버나 계정을 정하지 않음 | `--config`(+ 계정 파일) 또는 `--base-url`, `--username` |
| `Config file not found` / `Env file not found` | 경로 오류 | 경로 확인 |
| SSL 오류 | 사내 인증서 | `--ca-file` 지정, 테스트 서버만 `--insecure` |
| `Conflicts exist; no changes applied` | 계획에 `CONFLICT` | 3장 메시지 확인 후 Excel 수정 |

## 테스트

```bash
python3 -m pytest -q tools/registration          # 64 passed, 4 subtests passed
python3 -m compileall -q ./tools/registration
```
