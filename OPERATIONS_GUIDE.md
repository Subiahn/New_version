# netscout-auto 운영 가이드 (v0.91)

NETSCOUT에서 트래픽 상위 Application을 뽑고, 서버 IP/Port의 Hostname을 사내 조회 사이트에서 찾은 뒤, 필요한 Application을 NETSCOUT에 등록하기까지의 전체 운영 절차입니다. 설치와 OS별 준비는 [Ubuntu 가이드](README_UBUNTU.md), [Windows 가이드](README_WINDOWS.md)를 참고하십시오.

## 목차

1. [전체 흐름](#1-전체-흐름)
2. [처음 준비](#2-처음-준비)
3. [출력 폴더 구조](#3-출력-폴더-구조)
4. [방법 A: 한 번에 실행 (pipeline)](#4-방법-a-한-번에-실행-pipeline)
5. [방법 B: 단계별 실행](#5-방법-b-단계별-실행)
6. [Application 등록](#6-application-등록)
7. [운영 중 자주 하는 작업](#7-운영-중-자주-하는-작업)
8. [오류 대응](#8-오류-대응)
9. [새 환경·업그레이드 후 검증](#9-새-환경업그레이드-후-검증)
10. [안전 원칙과 보안](#10-안전-원칙과-보안)
11. [명령 한눈에 보기](#11-명령-한눈에-보기)
12. [결과 Excel 읽는 법](#12-결과-excel-읽는-법)

## 1. 전체 흐름

`pipeline` (한 번에 실행):

```text
 ① Inventory ─▶ ② Top 50 ─▶ ③ 등록 상태 표시·제외 ─▶ ④ Detail ─────────▶ ⑤ 후보 + Hostname ─▶ (검토·승인) ─▶ 등록
                (Interface별)  순수 Inventory와 비교      (Top 50 − 수동등록)    (Application별)                    tools/registration
```

단계별 명령 (대상을 골라가며 실행):

```text
 [1] Device/Interface 확인 ─▶ [2] Top 50 ─▶ [3] Application별 상세(IP/Port) ─▶ [4] IP/Port 후보 + Hostname ─▶ [5] 등록
     inventory                    top            detail                          postprocess --hostname-lookup     make_registration.py
     targets-yaml                 run-targets    detail-targets-yaml              extract-candidates                netscout_sync.py
                                                 (등록 앱 제외) run-detail-targets hostname-lookup                   netscout_sync.py --apply
```

- 조회 단계(`pipeline`, 단계별 1~4)는 `python -m netscout`으로 실행합니다. NETSCOUT에는 **조회만** 합니다.
- **등록**은 별도 도구 `tools/registration/`으로 실행합니다. 사람이 Excel을 검토하고 계획을 확인한 뒤, `--apply`와 `SYNC` 입력이 있을 때만 NETSCOUT에 씁니다.
- "수동등록"은 순수 Inventory(`pure_xlsx/`)에는 없고 현재 NETSCOUT에는 있는 Application, 즉 사람이 직접 등록한 Application입니다. 이미 등록했으니 다시 조사하지 않도록 Detail에서 뺍니다.

## 2. 처음 준비

모든 명령은 `netscout.py`가 있는 `netscout-auto` 폴더에서 실행합니다. Python 3.12를 기준으로 합니다.

### 2.1 설정 파일

| 파일 | 만드는 방법 | 내용 | Git |
|---|---|---|---|
| `config/config.test.yaml` | `config/config.example.yaml` 복사 | NETSCOUT 주소, 인증 방식, SSL, timeout, API 경로 | 올리지 않음 |
| `config/.env.local` | `config/.env.local.example` 복사 | NETSCOUT 계정 | 올리지 않음 |
| `config/hostname_lookup.yaml` | `config/hostname_lookup.example.yaml` 복사 | 사내 Hostname 조회 사이트 | 올리지 않음 |
| `pure_xlsx/pure_inventory.xlsx` | 직접 Inventory를 뽑아서 넣음 (아래 2.4) | 순수 Inventory (등록 앱 제외 기준) | 올리지 않음 |

Ubuntu:

```bash
cp ./config/config.example.yaml ./config/config.test.yaml
cp ./config/.env.local.example ./config/.env.local
cp ./config/hostname_lookup.example.yaml ./config/hostname_lookup.yaml
```

Windows PowerShell:

```powershell
Copy-Item .\config\config.example.yaml .\config\config.test.yaml
Copy-Item .\config\.env.local.example .\config\.env.local
Copy-Item .\config\hostname_lookup.example.yaml .\config\hostname_lookup.yaml
```

### 2.2 `config/config.test.yaml`

```yaml
netscout:
  base_url: "https://NETSCOUT_HOST:8443"   # 포트까지 적습니다
  auth_type: "basic"                       # basic 또는 nssessionid
  # data_auth_type: "basic"                # Data API만 다른 인증을 쓸 때. 생략하면 auth_type과 같음
  verify_ssl: true                         # 사내 인증서 검증이 안 되는 테스트 서버만 false
  timeout: 30                              # 초

api:
  config_applications_endpoint: "/ng1api/ncm/applications"
  devices_endpoint: "/ng1api/ncm/devices"
  device_interfaces_endpoint_template: "/ng1api/ncm/devices/{device_name}/interfaces"
  data_api_endpoint: "/dbonequerydata"

output:
  directory: "output"
```

API 경로는 보통 예시 그대로 씁니다. 연결 오류나 502/503/504 응답은 자동으로 최대 3번 다시 시도합니다.

### 2.3 `config/.env.local`

```text
NETSCOUT_USERNAME=조회용계정
NETSCOUT_PASSWORD=비밀번호
```

`auth_type: nssessionid`를 쓰면 `NETSCOUT_NSSESSIONID=토큰값`을 넣습니다.

모든 조회 명령에 `--env ./config/.env.local`을 붙입니다. 생략해도 `config/.env.local`을 먼저 찾고, 없으면 루트의 `.env.local`(v0.87 위치)을 찾습니다.

### 2.4 순수 Inventory (`pure_xlsx/`)

직접 등록한 Application을 Detail 조회에서 빼기 위한 기준 파일입니다. **아무 Application도 직접 등록하지 않은 상태의 NETSCOUT**에서 Inventory를 한 번 뽑아 넣어둡니다.

```bash
python3 -m netscout inventory --config ./config/config.test.yaml --env ./config/.env.local --output-dir ./output --output-file pure_inventory.xlsx
cp ./output/YYYYMMDD/00_inventory/pure_inventory.xlsx ./pure_xlsx/pure_inventory.xlsx
```

`pipeline`은 `pure_xlsx/` 폴더에 xlsx가 **딱 1개** 있을 때 자동으로 사용합니다. 여러 개면 `--pure-inventory`로 지정합니다.

### 2.5 `config/hostname_lookup.yaml`

```yaml
timeout: 10
sites:
  - name: site1
    type: table                 # HTML 표에서 읽기
    url: "http://HOSTNAME_SITE:5000/search"
    search_param_name: search   # 조회 URL: <url>?search=<IP>
    verify_ssl: true
    hostname_index: 2           # 각 <tr>의 <td>를 0부터 센 위치 (모든 <td>를 셉니다)
    ip_index: 7
  - name: site2
    type: input                 # 같은 <tr> 안의 <input name="IP">, <input name="HOSTNAME"> 값을 읽기
    url: "http://HOSTNAME_SITE:5002/search"
    search_param_name: search
    verify_ssl: true
```

- 사이트를 위에서부터 차례로 조회하고, 먼저 찾은 사이트의 결과를 씁니다.
- 조회 IP와 **완전히 같은** IP가 있는 행만 인정합니다.
- 실제 사이트에 붙이기 전에 [Docker Hostname Lab](docker/hostname-lab/README.md)으로 설정을 시험할 수 있습니다.

### 2.6 동작 확인

```bash
python3 -m netscout --version      # netscout-auto v0.91
python3 -m netscout --help
```

## 3. 출력 폴더 구조

`pipeline` (실행마다 새 폴더):

```text
output/YYYYMMDD/run_HHMMSS/
  inventory.xlsx                   # ① 현재 Inventory
  manual_registered_apps.csv/.yaml # ③ 수동등록 Application 목록
  targets.yaml                     # 조회한 Device/Interface (scope: ALL 또는 "DEV1 / if1")
  detail_targets.yaml              # ③ Top 행별 등록 상태와 Detail 여부·결과 파일
  <Device>__<Interface>/           # Interface마다 하나
    top.xlsx                       # ② Top 50 + Registration Status 열 (수동등록/미등록)
    detail/<APP>.xlsx              # ④ Detail (수동등록 Application은 없음)
  _by_app/<APP>/                   # Application마다 하나 (모든 Interface의 Detail을 합침)
    candidates.xlsx / .yaml        # ⑤ IP/Port 후보
    hostname.xlsx                  # ⑤ Hostname 조회 결과 → 등록 검토 Excel의 입력
  pipeline_summary.yaml            # 단계별 건수와 실패 목록
  run_summary.txt
```

단계별 명령 (실행 날짜별로 쌓임):

```text
output/YYYYMMDD/
  00_inventory/                    # Inventory Excel
  01_top/                          # <장비>_<Interface>_Top50_<기간>_<시각>.xlsx
  02_targets/                      # targets.yaml, detail_targets*.yaml, manual_registered_apps.*
  03_detail/<APP>/                 # Application별 Detail Excel
  04_candidates/<APP>/             # ip_port_candidates.xlsx / .yaml
  05_hostname/<APP>/               # hostname_lookup.xlsx
  run_summary.txt
```

등록 도구:

```text
results/sync_YYYYMMDD_HHMMSS_*/    # plan.json, results.json, 요청 XML
```

## 4. 방법 A: 한 번에 실행 (pipeline)

전체 Device/Interface 또는 Interface 하나를 대상으로 ①~⑤를 자동 실행합니다.

```bash
# 먼저 대상만 확인 (Inventory만 조회. Top/Detail/Hostname은 조회하지 않음)
python3 -m netscout pipeline --config ./config/config.test.yaml --env ./config/.env.local --dry-run

# 전체 Device/Interface
python3 -m netscout pipeline --config ./config/config.test.yaml --env ./config/.env.local

# Interface 하나만
python3 -m netscout pipeline --config ./config/config.test.yaml --env ./config/.env.local --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE"
```

| 단계 | 하는 일 | 결과 |
|---|---|---|
| ① | Inventory 조회 (한 번만) | `inventory.xlsx` |
| | 대상 Interface 결정, 순수 Inventory와 비교해 수동등록 목록 생성 (API 호출 없음) | `targets.yaml`, `manual_registered_apps.yaml` |
| ② | Interface별 Top 50 | `<Device>__<Interface>/top.xlsx` |
| ③ | Top 50 각 행에 등록 상태 표시 (`수동등록` / `미등록`). 행은 지우지 않음 | `top.xlsx`의 `Registration Status` 열, `detail_targets.yaml` |
| ④ | Top 50 − 수동등록 Application의 Detail | `<Device>__<Interface>/detail/<APP>.xlsx` |
| ⑤ | 같은 Application의 Detail을 Interface에 상관없이 합쳐 IP/Port 후보 추출 → Hostname 조회 (같은 IP는 한 번만) | `_by_app/<APP>/candidates.*`, `hostname.xlsx` |

Detail 대상은 **Top 50에서 수동등록을 뺀 나머지 전부**입니다. Top 50 중 15개가 수동등록이면 Detail은 35개입니다. `TCP_OTHER`, `UNKNOWN` 같은 기본 Application은 순수 Inventory에도 있으므로 수동등록으로 판정되지 않고 Detail 대상이 됩니다.

`--device`와 `--interface`는 **함께** 지정합니다.

- `--device`: 장비 이름, alias, 장비 IP 중 하나 (일부만 넣어도 하나로 특정되면 찾음)
- `--interface`: Interface 이름, 번호(`3`), `if3` 형식 중 하나
- 정확히 하나로 정해지지 않으면 Top/Detail을 조회하지 않고 멈추면서 그 장비의 Interface 후보를 보여줍니다. 이름이 겹치면 번호로 지정합니다.

옵션:

| 옵션 | 기본값 | 설명 |
|---|---|---|
| `--device`, `--interface` | 없음 (전체) | Interface 하나만 실행 |
| `--duration` | `LAST_7_DAYS` | Top/Detail 조회 기간 (`LAST_HOUR`, `LAST_24_HOURS`, `LAST_7_DAYS` 등) |
| `--top-n` | `50` | Interface별 Top N |
| `--detail-top-n` | `0` (전부) | Top N 중 앞에서 몇 개까지만 Detail 대상으로 볼지. 그 안에서도 수동등록은 제외 |
| `--limit` | `1000` | Detail 조회 최대 행 수 |
| `--dedup-ip` | | Detail Excel에 IP 중복 제거 시트 추가 |
| `--pure-inventory` | `pure_xlsx/`의 xlsx 1개 | 순수 Inventory 파일 지정 |
| `--skip-manual-filter` | | 등록 상태를 보지 않고 Top N 전체를 Detail 조회 (상태는 `확인 안 함`) |
| `--hostname-config` | `config/hostname_lookup.yaml` | Hostname 조회 사이트 설정 |
| `--skip-hostname` | | Hostname 조회 생략 |
| `--output-dir` | `output` | 출력 루트 |
| `--dry-run` | | Inventory, 대상 목록, 수동등록 목록만 만듦 |

- 결과는 실행마다 `output/YYYYMMDD/run_HHMMSS/`에 따로 저장되어 다른 실행과 섞이지 않습니다.
- 순수 Inventory나 Hostname 설정이 없거나, `--device`/`--interface`가 하나로 정해지지 않으면 Top/Detail을 조회하기 전에 멈춥니다.
- 일부 Interface나 Application이 실패해도 나머지는 계속 진행합니다. 실패가 있으면 종료 코드 1을 반환하고 `pipeline_summary.yaml`의 `failures`에 남깁니다. 실패한 Interface는 7.1처럼 그 Interface만 다시 실행합니다.
- 등록은 포함하지 않습니다. `_by_app/<APP>/hostname.xlsx`를 검토한 뒤 [6. Application 등록](#6-application-등록)으로 진행합니다.

## 5. 방법 B: 단계별 실행

특정 Device/Interface나 Application만 볼 때, 중간 결과를 확인하면서 진행할 때 씁니다. 각 단계는 "하나만 조회"와 "여러 개 한꺼번에" 방법이 있습니다.

| 단계 | 하나만 | 여러 개 | 결과 |
|---|---|---|---|
| 1. 대상 확인·선택 | `inventory` | `targets-yaml` | `00_inventory/`, `02_targets/targets.yaml` |
| 2. Top 50 | `top` | `run-targets` | `01_top/` |
| 3. Application별 상세 | `detail` | `detail-targets-yaml` → (등록 앱 제외) → `run-detail-targets` | `03_detail/<APP>/` |
| 4. 후보 + Hostname | `extract-candidates` → `hostname-lookup` | `postprocess --hostname-lookup` | `04_candidates/<APP>/`, `05_hostname/<APP>/` |

예시는 Ubuntu(bash) 기준이며, 반복되는 값을 변수로 먼저 정합니다.

```bash
CONF="--config ./config/config.test.yaml --env ./config/.env.local"
DAY=$(date +%Y%m%d)
```

Windows PowerShell에서는 아래처럼 정하고, 명령의 `python3`는 `python`, `$CONF`는 `@CONF`, `./`는 `.\`로 바꿉니다. (PowerShell은 `$CONF`를 문자열 하나로 넘기므로 배열과 `@CONF`를 써야 합니다.)

```powershell
$CONF = @("--config", ".\config\config.test.yaml", "--env", ".\config\.env.local")
$DAY = Get-Date -Format yyyyMMdd
python -m netscout inventory @CONF --output-dir .\output
```

### 5.1 1단계: 조회할 Device/Interface 확인 및 선택

```bash
python3 -m netscout inventory $CONF --output-dir ./output
```

`output/YYYYMMDD/00_inventory/Netscout_Inventory_*.xlsx`에서 이름을 확인합니다.

- `Device_List` 시트: `deviceName`, `deviceIPAddress`
- `Interface_List` 시트: `deviceName`, `interfaceName`, `interfaceNumber`

`--device`에는 장비 이름, alias, 장비 IP 중 하나를 넣습니다(일부만 넣어도 하나로 특정되면 찾습니다). `--interface`에는 Interface 이름, 번호(`3`), `if3` 형식 중 하나를 넣습니다.

여러 대상을 돌리려면 대상 YAML을 만들고, 원하지 않는 항목은 `enabled: false`로 바꿉니다.

```bash
python3 -m netscout targets-yaml $CONF --device-filter "DUMMY_DEVICE" --duration LAST_7_DAYS --top-n 50
```

결과: `output/YYYYMMDD/02_targets/targets.yaml` (`--output`이나 `--output-dir`로 바꿀 수 있음)

### 5.2 2단계: Top 50

하나만:

```bash
python3 -m netscout top $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE" --duration LAST_7_DAYS --top-n 50 --output-dir ./output
```

기간을 직접 지정하려면 `--duration` 대신 `--start-time 2026-10-07_00:00:00 --end-time 2026-10-14_00:00:00`을 씁니다.

여러 개 (먼저 `--dry-run`으로 대상 확인):

```bash
python3 -m netscout run-targets $CONF --targets ./output/$DAY/02_targets/targets.yaml --output-dir ./output --dry-run
python3 -m netscout run-targets $CONF --targets ./output/$DAY/02_targets/targets.yaml --output-dir ./output
```

결과: `output/YYYYMMDD/01_top/<장비>_<Interface>_Top50_<기간>_<시각>.xlsx` (`Application_BPS_TopN` 시트)

### 5.3 3단계: Application별 상세(IP/Port)

하나만 (Top Excel에서 본 Application 이름 그대로):

```bash
python3 -m netscout detail $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE" --application TCP_OTHER --duration LAST_7_DAYS --output-dir ./output
```

`--limit`(기본 1000행), `--dedup-ip`(IP 쌍 중복 제거 시트 추가)를 함께 쓸 수 있습니다.

여러 개는 아래 ①~③ 순서로 진행합니다.

① Top Excel을 Detail 대상 YAML로 바꿉니다 (API 호출 없음).

```bash
python3 -m netscout detail-targets-yaml --top-xlsx ./output/$DAY/01_top/<Top파일>.xlsx --detail-top-n 50 --limit 1000
```

결과: `output/YYYYMMDD/02_targets/detail_targets.yaml`

> Top Excel이 여러 개면 파일마다 실행하고 `--output ./output/$DAY/02_targets/detail_targets_<장비>_<Interface>.yaml`처럼 이름을 다르게 줍니다. 지정하지 않으면 같은 `detail_targets.yaml`을 덮어씁니다. (`pipeline`은 자동으로 합칩니다.)

② (선택) 이미 직접 등록한 Application을 뺍니다 (API 호출 없음).

```bash
python3 -m netscout compare-inventory-apps --pure-inventory ./pure_xlsx/pure_inventory.xlsx --current-inventory ./output/$DAY/00_inventory/<Inventory파일>.xlsx --output ./output/$DAY/02_targets/manual_registered_apps.csv --yaml-output ./output/$DAY/02_targets/manual_registered_apps.yaml

python3 -m netscout filter-detail-targets --top-yaml ./output/$DAY/02_targets/detail_targets.yaml --manual-apps-yaml ./output/$DAY/02_targets/manual_registered_apps.yaml --output ./output/$DAY/02_targets/detail_targets_filtered.yaml
```

- 비교 기준은 `Application_List` 시트의 `ApplicationTypeCode`입니다(`--sheet`, `--key-column`으로 변경).
- `manual_registered_apps.yaml`에서 `enabled: false`로 바꾼 Application은 제외하지 않습니다.
- `TCP_OTHER`, `UDP_OTHER`, `IP_OTHER`, `OTHER`, `UNKNOWN`, `IPV6` 계열은 보호되어 빠지지 않습니다(`--disable-protected`로 해제). `--dry-run`은 파일 없이 통계만 보여줍니다.

③ YAML을 열어 조회하지 않을 Application은 `enabled: false`로 바꾼 뒤 실행합니다.

```bash
python3 -m netscout run-detail-targets $CONF --targets ./output/$DAY/02_targets/detail_targets_filtered.yaml --output-dir ./output --default-duration LAST_7_DAYS --dry-run
python3 -m netscout run-detail-targets $CONF --targets ./output/$DAY/02_targets/detail_targets_filtered.yaml --output-dir ./output --default-duration LAST_7_DAYS
```

결과: `output/YYYYMMDD/03_detail/<APP>/<장비>_<Interface>_<APP>_Detail_<기간>_<시각>.xlsx`

### 5.4 4단계: IP/Port 후보 + Hostname

날짜 폴더의 Application 전체:

```bash
python3 -m netscout postprocess --date-root ./output/$DAY --targets-yaml ./output/$DAY/02_targets/detail_targets_filtered.yaml --hostname-lookup --hostname-config ./config/hostname_lookup.yaml
```

특정 Application만:

```bash
python3 -m netscout postprocess --date-root ./output/$DAY --applications HTTPS,TCP_OTHER --hostname-lookup --hostname-config ./config/hostname_lookup.yaml
```

- `--hostname-lookup`을 빼면 후보 추출만 합니다. `--dry-run`은 처리할 Application 목록만 보여줍니다.
- `--targets-yaml`을 주면 그 YAML에서 `enabled`인 Application만 처리합니다(`--include-disabled`로 전부).

Detail 폴더 하나만 (5.3의 "하나만"으로 조회한 경우):

```bash
python3 -m netscout extract-candidates --detail-root ./output/$DAY/03_detail/TCP_OTHER --output ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.xlsx --yaml-output ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.yaml

python3 -m netscout hostname-lookup --input ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.yaml --config ./config/hostname_lookup.yaml
```

`hostname-lookup`은 이미 만든 후보 YAML로 Hostname만 다시 조회할 때도 씁니다. `--output`을 생략하면 `05_hostname/<APP>/hostname_lookup.xlsx`에 저장합니다.

결과 파일:

| 파일 | 내용 |
|---|---|
| `04_candidates/<APP>/ip_port_candidates.xlsx` | `IP_Port_Candidates`(Application/방향/IP/Port별 집계), `Unknown_Port_Rows`(Port 확인 필요 행), `Unique_IPs`, `Unique_IP_Port`, `Run_Summary` |
| `04_candidates/<APP>/ip_port_candidates.yaml` | `unique_ip_ports` 목록 (Hostname 조회 입력) |
| `05_hostname/<APP>/hostname_lookup.xlsx` | `Hostname_Lookup` 시트: `IP`, `Port`, `Application`, `Found`, `Hostname`, `Site`, `Source URL`, `Error` / `Run_Summary` 시트 |

후보에는 출발지와 목적지 IP가 모두 들어갑니다. Port가 `0`이면 알 수 없는 포트로 보고, 양쪽 Port가 모두 `0`인 행은 `Unknown_Port_Rows`로 따로 모읍니다. Hostname 조회는 같은 IP를 한 번만 합니다.

## 6. Application 등록

Hostname 결과를 보고 NETSCOUT에 Application을 등록합니다. 등록은 `python -m netscout`과 분리된 별도 도구이며, 사람이 검토하고 승인한 행만 적용됩니다. 규칙 상세는 [`tools/registration/README.md`](tools/registration/README.md)를 참고하십시오.

### 6.1 등록 검토 Excel 만들기 (API 호출 없음)

```bash
python3 ./tools/registration/make_registration.py --input ./output/$DAY/05_hostname/TCP_OTHER/hostname_lookup.xlsx --output ./output/$DAY/05_hostname/TCP_OTHER/registration_review.xlsx
```

- Hostname을 찾은 행만 `Registration` 시트로 옮깁니다.
- 모든 행은 `Register = N`으로 시작하고, Application 이름은 자동으로 만들지 않습니다.
- 이미 있는 파일에는 덮어쓰지 않습니다(사람이 고친 내용을 보호). 새 이름을 주십시오.
- 선택된 행이 모두 같은 프로토콜이면 `--protocol TCP`로 미리 채울 수 있습니다. 입력 파일에 해당 시트가 여러 개면 `--sheet`로 지정합니다.

### 6.2 Excel 검토 후 직접 입력

등록할 행마다 아래 칸을 채웁니다. `Review` 칸에 확인할 내용이 적혀 있습니다.

| 칸 | 입력 값 |
|---|---|
| `Register` | 등록할 행은 `Y` (나머지는 `N`) |
| `ApplicationName` | 등록할 이름. 최대 32자, 특수문자 일부 불가, 기존 이름과 중복 금지 |
| `RegistrationType` | `SBA`(서버 IP+Port), `WKA`(Port만), `CHILD`(기존 앱 아래), `URL` |
| `ParentApplication` | SBA/WKA는 `TCP`·`UDP`·`SCTP`, CHILD는 기존 앱(예: `HTTPS`), URL은 `HTTP`·`HTTPS` |
| `Protocol` | `TCP` 또는 `UDP`. SBA/WKA는 `ParentApplication`과 같아야 함 |
| `IP`, `Port` | SBA는 IP(또는 CIDR)와 Port 둘 다, WKA는 Port만(IP 비움), CHILD는 IP 필수·Port 선택, URL은 `URLAddress` 입력·Port 비움 ([유형별 상세](tools/registration/README.md#1-등록-excel-만들기)) |

- 같은 `ApplicationName` 행들은 IP/Port가 하나의 Application으로 합쳐집니다.
- 원본을 남기기 위해 검토한 파일을 승인본으로 따로 저장합니다. 예: `./validation_runs/registration_approved_YYYYMMDD.xlsx`

### 6.3 계획만 확인 (NETSCOUT에 GET만)

```bash
read -s NETSCOUT_PASSWORD && export NETSCOUT_PASSWORD    # 생략하면 실행 중에 입력을 받습니다
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xlsx --base-url https://NETSCOUT_HOST:8443 --username DUMMY_ADMIN --ca-file ./internal-ca.pem
```

Windows: `$env:NETSCOUT_PASSWORD = Read-Host "NETSCOUT password"` 후 `python .\tools\registration\netscout_sync.py ...`

- 이 도구는 `config.test.yaml`과 `.env.local`을 읽지 않습니다. 서버는 `--base-url`(https만), 계정은 `--username`과 `NETSCOUT_PASSWORD`로 지정합니다.
- 사내 CA 파일이 있으면 `--ca-file`을 쓰고, 자체 서명 인증서의 테스트 서버에서만 `--insecure`를 씁니다.

| 판정 | 의미 |
|---|---|
| `CREATE` | 새로 만듦 |
| `MATCHED` | 이미 같음. 아무것도 하지 않음 |
| `ADD_IP` / `ADD_PORT` | 기존 Application에 IP나 Port를 추가 (기존 값은 유지) |
| `CONFLICT` | 자동 적용 불가: 다른 앱과 IP 겹침(같은 Excel 안 포함), 부모 Application 없음, URL 중복, 유형/부모 불일치 |

계획은 `results/sync_YYYYMMDD_HHMMSS_*/plan.json`에 저장됩니다.

### 6.4 승인 후 적용

계획에 `CONFLICT`가 없고, 계획과 Excel이 일치할 때만 진행합니다. `CONFLICT`가 하나라도 있으면 `--apply`는 아무것도 바꾸지 않습니다.

```bash
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xlsx --base-url https://NETSCOUT_HOST:8443 --username DUMMY_ADMIN --ca-file ./internal-ca.pem --apply
```

- 계획을 다시 보여준 뒤 `SYNC`를 정확히 입력해야 적용됩니다.
- 적용한 항목마다 GET으로 다시 조회해 확인합니다. 결과는 `results/sync_*/results.json`에 남습니다.

| 결과 상태 | 의미 |
|---|---|
| `VERIFIED` | 적용 후 확인 완료 |
| `FAILED` | 요청이 실패함 (반영 안 됨) |
| `WRITTEN_NOT_VERIFIED` | 요청은 성공했지만 재조회 확인 실패. NETSCOUT 화면에서 직접 확인 |
| `NOT_ATTEMPTED` | 앞 항목 실패로 시도하지 않음 |

- 중간에 실패하면 그 자리에서 멈추고, 이미 적용된 앞 항목은 되돌리지 않습니다.
- 이 도구는 Application 삭제나 기존 IP/Port 제거를 하지 않습니다. 삭제가 필요하면 NETSCOUT 화면이나 승인된 운영 절차로 처리합니다.

### 6.5 적용 후 확인

1. 같은 승인본으로 6.3을 다시 실행해 적용한 항목이 `MATCHED`, 변경 0건인지 확인합니다.
2. `inventory`를 다시 뽑아 등록한 Application이 보이는지 확인합니다.

## 7. 운영 중 자주 하는 작업

### 7.1 Detail 실행이 중간에 멈췄을 때 (재개)

기존 결과를 지우지 않고 남은 대상만 다시 실행합니다.

```bash
find ./output/$DAY/03_detail -mindepth 2 -name '*.xlsx' -printf '%h\n' | sort -u        # 완료된 Application 폴더
cp ./output/$DAY/02_targets/detail_targets_filtered.yaml ./output/$DAY/02_targets/detail_targets_resume.yaml
# detail_targets_resume.yaml에서 완료된 Application을 enabled: false로 바꾼 뒤
python3 -m netscout run-detail-targets $CONF --targets ./output/$DAY/02_targets/detail_targets_resume.yaml --output-dir ./output --default-duration LAST_7_DAYS
```

`pipeline`에서 일부 Interface가 실패했다면 `pipeline_summary.yaml`의 `failures`에서 Interface를 확인하고, 그 Interface만 다시 실행합니다. 새 `run_HHMMSS` 폴더에 결과가 생깁니다.

```bash
python3 -m netscout pipeline --config ./config/config.test.yaml --env ./config/.env.local --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE"
```

### 7.2 같은 날 다시 조회할 때

단계별 명령은 결과를 `output/YYYYMMDD/` 한 폴더에 쌓고, 4단계는 `03_detail/<APP>/` 안의 Excel을 **전부** 읽습니다. 같은 날 같은 Application을 두 번 조회하면 두 결과가 후보에 합쳐집니다.

- 새로 하려면 `--output-dir ./output/run2`처럼 다른 출력 폴더를 씁니다. 그 아래에 새 `YYYYMMDD` 폴더가 생깁니다.
- `pipeline`은 실행마다 `run_HHMMSS` 폴더를 따로 써서 이 문제가 없습니다.

### 7.3 Hostname만 다시 조회할 때

조회 사이트 설정을 고쳤거나 사이트가 잠시 안 됐을 때는 NETSCOUT를 다시 조회하지 않고 4단계의 `hostname-lookup`만 다시 실행합니다. 결과 파일 이름을 바꾸려면 `--output`을 씁니다.

### 7.4 순수 Inventory를 바꿀 때

NETSCOUT를 업그레이드했거나 기본 Application 목록이 바뀌었다면, 직접 등록한 앱이 없는 상태에서 다시 뽑아 `pure_xlsx/`의 파일을 교체합니다(2.4). 파일을 하나만 남깁니다.

## 8. 오류 대응

| 메시지·증상 | 원인 | 조치 |
|---|---|---|
| `No module named netscout` | 다른 폴더에서 실행 | `netscout.py`가 있는 폴더로 이동 |
| `ModuleNotFoundError` (requests, yaml, openpyxl) | 패키지 없음 | `python3 -m pip install -r requirements.txt` (폐쇄망은 `vendor/`가 자동으로 쓰임) |
| `Config file not found` | 경로 오류 | Ubuntu는 `./config/...`, Windows는 `.\config\...` |
| `Missing NETSCOUT_USERNAME or NETSCOUT_PASSWORD` | 계정 파일 없음·비어 있음 | `config/.env.local` 확인. 비밀번호를 화면에 출력해서 확인하지 않음 |
| `Missing NETSCOUT_NSSESSIONID` | `auth_type: nssessionid`인데 토큰 없음 | `.env.local`에 `NETSCOUT_NSSESSIONID` 추가 또는 `basic`으로 변경 |
| Config API connection failed / SSL error | 주소·포트·인증서 | `base_url`의 포트 확인, 네트워크 확인(`nc -vz HOST 8443` / `Test-NetConnection HOST -Port 8443`), 테스트 서버만 `verify_ssl: false` |
| Device/Interface를 못 찾음 | 이름 불일치 | Inventory Excel의 `Device_List`, `Interface_List`에서 이름 확인. 일부 이름이 여러 장비에 맞으면 전체 이름 입력 |
| `순수 Inventory Excel이 없습니다` (pipeline) | `pure_xlsx/`가 비었음 | 2.4대로 준비, 또는 `--skip-manual-filter` |
| `pure_xlsx 폴더에 Excel이 여러 개` (pipeline) | 파일 여러 개 | `--pure-inventory`로 지정하거나 하나만 남김 |
| `Hostname 조회 설정이 없습니다` (pipeline) | 설정 파일 없음 | 2.5대로 준비, 또는 `--skip-hostname` |
| `--device와 --interface는 함께 지정해야 합니다` (pipeline) | 하나만 지정 | 둘 다 지정하거나 둘 다 생략(전체) |
| `No matching interface ... Candidates: ...` (pipeline) | 이름·번호 불일치 | 메시지의 후보(`장비 / 이름 / 번호`) 중 하나로 다시 지정 |
| `More than one interface matches ...` (pipeline) | 같은 이름 Interface가 여러 개 | `--interface`에 번호 지정 |
| Hostname이 전부 `Found=False` | 조회 사이트 설정 불일치 | `Error` 칸 확인. URL·`search_param_name`·`hostname_index`·`ip_index` 확인, Lab으로 설정 시험 |
| `Permission denied` | Excel이 열려 있음, 폴더 권한 | 결과 Excel을 닫고 실행. 프로젝트 전체에 `chmod 777`은 쓰지 않음 |
| Detail 실행 시간 초과 | 대상이 많음 | 7.1대로 남은 대상만 재개 |
| 등록 계획에 `CONFLICT` | 겹치는 IP, 부모 없음 등 | 적용하지 않음. `plan.json`의 메시지 확인 후 Excel 수정 |
| `Output already exists` (make_registration) | 같은 이름 파일 있음 | 새 출력 파일 이름 지정 |

## 9. 새 환경·업그레이드 후 검증

### 9.1 코드 확인 (NETSCOUT 호출 없음)

```bash
python3 -m pip install pytest      # 처음 한 번
python3 -m pytest -q               # 75 passed, 4 subtests passed
python3 -m compileall -q netscout.py src V8 tools
python3 -m netscout --version      # netscout-auto v0.91
python3 ./tools/registration/netscout_sync.py --help
```

### 9.2 Hostname 조회 설정 시험 (Docker Hostname Lab)

```bash
docker compose -f ./docker/hostname-lab/docker-compose.yml up -d --build
python3 -m netscout hostname-lookup --input ./docker/hostname-lab/sample_ip_port_candidates.yaml --config ./config/hostname_lookup.lab.yaml --output ./output/hostname_lookup_lab_sample.xlsx
docker compose -f ./docker/hostname-lab/docker-compose.yml down
```

샘플 4건 중 3건 `Found=True`, 1건(`203.0.113.99`) `Found=False`이면 정상입니다.

### 9.3 조회 확인 (NETSCOUT 조회만)

1. `pipeline --dry-run`: Inventory와 대상 YAML이 만들어지는지
2. Device/Interface 하나로 `top` → `detail` → `extract-candidates` → `hostname-lookup` (5장)
3. 결과 폴더와 `run_summary.txt` 확인

### 9.4 등록 확인 (승인받은 테스트 서버에서만)

1. 겹치지 않는 테스트 IP/Port로 승인본 Excel 작성 (6.2)
2. 계획 확인: 예상한 `CREATE`만 있고 `CONFLICT` 없음 (6.3)
3. 적용: 결과가 전부 `VERIFIED` (6.4)
4. 재실행: `MATCHED`, 변경 0건 (6.5)
5. 테스트로 만든 Application은 NETSCOUT 화면에서 정리

### 9.5 결과 기록표

| 항목 | 결과 | 증적 위치 |
|---|---|---|
| pytest / compileall / CLI | PASS/FAIL | 콘솔 |
| Hostname Lab | PASS/FAIL | `output/hostname_lookup_lab_sample.xlsx` |
| Inventory | PASS/FAIL | `00_inventory/` |
| Top N | PASS/FAIL | `01_top/` |
| Detail 대상 / 등록 앱 제외 | PASS/FAIL | `02_targets/` |
| Detail | PASS/FAIL | `03_detail/` |
| 후보 추출 | PASS/FAIL | `04_candidates/` |
| Hostname | PASS/FAIL | `05_hostname/` |
| 등록 계획 | PASS/FAIL | `results/.../plan.json` |
| 등록 적용 | PASS/FAIL/SKIP | `results/.../results.json` |
| 재실행 MATCHED | PASS/FAIL/SKIP | `results/.../plan.json` |

## 10. 안전 원칙과 보안

- 운영 서버 호출 전에는 승인을 받습니다. 처음에는 `--dry-run`과 계획 확인으로 시작합니다.
- 1~4단계와 `pipeline`은 NETSCOUT를 조회만 합니다. NETSCOUT에 쓰는 것은 `netscout_sync.py --apply` + `SYNC` 입력뿐입니다.
- `CONFLICT`가 있으면 적용하지 않습니다. 등록 도구는 삭제와 기존 값 제거를 하지 않습니다.
- `config/.env.local`, `config/config.test.yaml`, `config/hostname_lookup.yaml`, `pure_xlsx/`, `output/`, `results/`는 Git·메일·문서에 넣지 않습니다.
- 비밀번호, token, cookie는 문서·로그·Excel에 남기지 않습니다. 등록용 비밀번호는 파일이 아니라 실행 시 입력합니다.
- 공개 저장소의 주소, IP, 계정, 장비명은 더미 값입니다([더미 데이터 가이드](DUMMY_DATA_GUIDE.md)).

## 11. 명령 한눈에 보기

`python -m netscout <명령> --help`(등록 도구는 `python tools/registration/<도구>.py --help`)로 전체 옵션을 볼 수 있습니다.

| 명령 | 단계 | NETSCOUT 호출 | 하는 일 |
|---|---|---|---|
| `pipeline` | ①~⑤ | 조회 | 전체 또는 Interface 하나 자동 실행 |
| `inventory` | 1 | 조회 (Config API) | Application/Device/Interface 목록 Excel |
| `targets-yaml` | 1 | 조회 (Config API) | 여러 Device/Interface 대상 YAML |
| `top` | 2 | 조회 | Device/Interface 하나의 Top N |
| `run-targets` | 2 | 조회 | 대상 YAML의 Top N 일괄 |
| `detail` | 3 | 조회 | Application 하나의 IP/Port 상세 |
| `detail-targets-yaml` | 3 | 없음 | Top Excel → Detail 대상 YAML |
| `compare-inventory-apps` | 3 | 없음 | 순수/현재 Inventory 비교 → 직접 등록한 앱 목록 |
| `filter-detail-targets` | 3 | 없음 | Detail 대상에서 직접 등록한 앱 제외 |
| `run-detail-targets` | 3 | 조회 | Detail 대상 YAML 일괄 |
| `extract-candidates` | 4 | 없음 | Detail 폴더 하나 → IP/Port 후보 |
| `postprocess` | 4 | 없음 (`--hostname-lookup` 시 조회 사이트) | 날짜 폴더의 Application별 후보 (+ Hostname) |
| `hostname-lookup` | 4 | 없음 (조회 사이트만) | 후보 YAML → Hostname Excel |
| `tools/registration/make_registration.py` | 5 | 없음 | Hostname Excel → 등록 검토 Excel |
| `tools/registration/netscout_sync.py` | 5 | 조회 (`--apply` 시 등록) | 계획 확인 / 승인 후 적용 |

`tools/` 폴더의 스크립트를 직접 실행하는 방법은 [`tools/README.md`](tools/README.md)를 참고하십시오.

## 12. 결과 Excel 읽는 법

### 12.1 시트와 주요 컬럼

| 파일 | 시트 | 주요 컬럼 |
|---|---|---|
| Inventory (`inventory.xlsx`, `00_inventory/`) | `Application_List`, `Device_List`, `Interface_List`, `Run_Summary` | Application: `ApplicationShortName`, `ApplicationTypeCode`, `ApplicationType`, `ParentApplication`, `ApplicationPort`, `ApplicationGroup`, `IsActive` |
| Top (`top.xlsx`, `01_top/`) | `Application_BPS_TopN` | `Rank`, `Application Name`, `Application Type Code`, `Application Type`, `Parent Application`, `App ID`, `Bit Rate`, `Bytes`, `Packets`, `Device Name`, `Device IP`, `Interface Name`, `Interface Number`, (`pipeline`만) `Registration Status` |
| Detail (`detail/<APP>.xlsx`, `03_detail/`) | `Application_Detail` (`--dedup-ip`면 중복 제거 시트 추가) | `Application Name`, `Source IP`, `Source Port`, `Destination IP`, `Destination Port`, `bitRate`, `bitRateIn`, `bitRateOut`, `Bytes`, `Packets`, Device·Interface 정보 |
| 후보 (`candidates.xlsx`, `04_candidates/`) | `IP_Port_Candidates`, `Unknown_Port_Rows`, `Unique_IPs`, `Unique_IP_Port`, `Run_Summary` | 5.4 참고 |
| Hostname (`hostname.xlsx`, `05_hostname/`) | `Hostname_Lookup`, `Run_Summary` | `IP`, `Port`, `Application`, `Found`, `Hostname`, `Site`, `Source URL`, `Error` |

### 12.2 자주 헷갈리는 점

- **Top의 `Application Name`:** Config API Application 목록의 Short Name을 먼저 보여주고, 없으면 Data API의 `appId_String`을 보여줍니다. Detail 대상을 정할 때는 `Application Type Code`를 먼저 씁니다.
- **`Bit Rate`:** Data API 응답의 `bitRate`를 Application 기준으로 합한 값입니다.
- **Top에 나온 Application:** 그 Interface에서 실제로 관측된 트래픽입니다. Top에 있다고 해서 미등록이라는 뜻은 아닙니다. 등록 여부는 `Registration Status` 열(`pipeline`) 또는 3단계 비교 결과로 봅니다.
- **`Source Port`가 0:** 나올 수 있습니다. `Destination Port`와 함께 봅니다. 양쪽이 모두 0인 행은 후보 Excel의 `Unknown_Port_Rows`로 모입니다.
- **Device/Interface와 Source/Destination IP:** Device/Interface는 트래픽을 관측한 지점이고, Source/Destination IP는 그 지점을 지나간 실제 통신 주소입니다.

### 12.3 NETSCOUT API 흐름 (참고)

| 단계 | 호출 |
|---|---|
| Inventory | `GET /ng1api/ncm/applications`, `GET /ng1api/ncm/devices`, `GET /ng1api/ncm/devices/{deviceName}/interfaces` |
| Top N / Detail | `POST /dbonequerydata` (`NetworkParameter=APPLICATION`. Top은 TopN 함수, Detail은 Application 필터) |
| 등록 (`netscout_sync.py`) | `GET /ng1api/ncm/applications`, `--apply` 시 `POST`(신규)·`PUT /ng1api/ncm/applications/{name}`(추가) |
