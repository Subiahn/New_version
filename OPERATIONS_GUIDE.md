# netscout-auto 운영 가이드 (v0.91)

NETSCOUT에서 Interface별 트래픽 상위 Application을 뽑고, 그 Application의 서버 IP/Port Hostname을 사내 조회 사이트에서 찾은 뒤, 필요한 Application을 NETSCOUT에 등록하는 절차입니다.

- 설치와 OS별 준비: [Ubuntu 가이드](README_UBUNTU.md), [Windows 가이드](README_WINDOWS.md)
- 평소에는 **3장 `pipeline`** 하나로 조회를 끝내고, **5장**으로 등록합니다. 10장의 단계별 명령은 일부 단계만 따로 돌릴 때만 씁니다.

## 목차

1. [전체 흐름](#1-전체-흐름)
2. [처음 준비](#2-처음-준비)
3. [조회 실행 (pipeline)](#3-조회-실행-pipeline)
4. [결과 확인](#4-결과-확인)
5. [Application 등록](#5-application-등록)
6. [운영 중 자주 하는 작업](#6-운영-중-자주-하는-작업)
7. [검증 순서 (새 환경·업그레이드 후)](#7-검증-순서-새-환경업그레이드-후)
8. [오류 대응](#8-오류-대응)
9. [안전 원칙과 보안](#9-안전-원칙과-보안)
10. [부록 A. 단계별 명령](#10-부록-a-단계별-명령)
11. [부록 B. 명령 목록과 API](#11-부록-b-명령-목록과-api)

## 1. 전체 흐름

```text
                     python -m netscout pipeline  (NETSCOUT 조회만)                         tools/registration  (사람 승인 후 쓰기)
 ┌───────────────────────────────────────────────────────────────────────────────────┐   ┌──────────────────────────────────────┐
 ① Inventory ─▶ ② Top 50 ─▶ ③ 등록 상태 표시 ─▶ ④ Detail ─▶ ⑤ IP/Port 후보 + Hostname ─▶ 검토 Excel ─▶ 계획 확인 ─▶ 적용(--apply)
                Interface별   수동등록 앱 구분      Top 50 − 수동등록   Application별
```

| 단계 | 하는 일 | NETSCOUT |
| ---- | ------- | -------- |
| ① Inventory | Application, Device, Interface 목록 조회 | 조회 |
| ② Top 50 | Interface마다 트래픽 상위 50개 Application | 조회 |
| ③ 등록 상태 | 순수 Inventory와 비교해 Top 50의 각 행을 `수동등록` / `미등록`으로 표시 | 없음 |
| ④ Detail | `수동등록`을 뺀 나머지 Application의 IP/Port 상세 | 조회 |
| ⑤ 후보 + Hostname | Application별로 IP/Port 후보를 모으고 사내 조회 사이트에서 Hostname 조회 | 없음 (조회 사이트만) |
| 등록 | 사람이 검토·승인한 행만 NETSCOUT에 등록 | `--apply` + `SYNC` 입력 시에만 쓰기 |

**수동등록 Application**: 순수 Inventory(`pure_xlsx/`, 아무것도 직접 등록하지 않았을 때의 목록)에는 없고 지금 NETSCOUT에는 있는 Application, 즉 사람이 이미 직접 등록한 Application입니다. 다시 조사할 필요가 없으므로 Detail에서 뺍니다. `TCP_OTHER`, `UNKNOWN` 같은 기본 Application은 순수 Inventory에도 있으므로 수동등록이 아니고 Detail 대상입니다.

## 2. 처음 준비

모든 명령은 `netscout.py`가 있는 폴더에서 Python 3.12로 실행합니다. 이 가이드의 예시는 Ubuntu(bash) 기준이며, Windows는 [2.6](#26-명령-줄여-쓰기와-windows)의 규칙대로 바꿉니다.

### 2.1 준비할 파일

| 파일 | 만드는 방법 | 내용 |
| ---- | ----------- | ---- |
| `config/config.test.yaml` | `config/config.example.yaml` 복사 | NETSCOUT 주소, 인증 방식, SSL, timeout |
| `config/.env.local` | `config/.env.local.example` 복사 | NETSCOUT 조회 계정 |
| `config/hostname_lookup.yaml` | `config/hostname_lookup.example.yaml` 복사 | 사내 Hostname 조회 사이트 |
| `pure_xlsx/pure_inventory.xlsx` | 2.4대로 직접 뽑음 | 순수 Inventory (수동등록 판정 기준) |

네 파일 모두 Git에 올리지 않습니다(`.gitignore`에 들어 있음). 운영 서버와 테스트 서버를 같이 쓰면 `config/config.prod.yaml`처럼 파일을 따로 만들고 `--config`만 바꿉니다.

```bash
cp ./config/config.example.yaml ./config/config.test.yaml
cp ./config/.env.local.example ./config/.env.local
cp ./config/hostname_lookup.example.yaml ./config/hostname_lookup.yaml
```

### 2.2 `config/config.test.yaml`

```yaml
netscout:
  base_url: "https://NETSCOUT_HOST:8443" # 포트까지 적습니다
  auth_type: "basic"                     # basic 또는 nssessionid
  # data_auth_type: "basic"              # Data API만 다른 인증을 쓸 때. 생략하면 auth_type과 같음
  verify_ssl: true                       # 사내 인증서 검증이 안 되는 테스트 서버만 false
  timeout: 30                            # 초

api:                                     # 보통 예시 그대로 둡니다
  config_applications_endpoint: "/ng1api/ncm/applications"
  devices_endpoint: "/ng1api/ncm/devices"
  device_interfaces_endpoint_template: "/ng1api/ncm/devices/{device_name}/interfaces"
  data_api_endpoint: "/dbonequerydata"

output:
  directory: "output"
```

연결 오류와 502/503/504 응답은 자동으로 최대 3번 다시 시도합니다.

### 2.3 `config/.env.local`

```text
NETSCOUT_USERNAME=조회용계정
NETSCOUT_PASSWORD=비밀번호
```

`auth_type: nssessionid`면 `NETSCOUT_NSSESSIONID=토큰값`을 넣습니다. `--env`를 생략하면 `config/.env.local`을 쓰고, 없으면 루트의 `.env.local`(v0.87 위치)을 씁니다.

### 2.4 순수 Inventory (`pure_xlsx/`)

**아무 Application도 직접 등록하지 않은 상태의 NETSCOUT**에서 Inventory를 한 번 뽑아 넣어둡니다. 이 파일과 현재 Inventory의 차이가 수동등록 Application이 되므로, 잘못된 파일을 넣으면 Detail에서 빠질 앱이 잘못 정해집니다.

```bash
python3 -m netscout inventory --config ./config/config.test.yaml --env ./config/.env.local --output-dir ./output --output-file pure_inventory.xlsx
cp ./output/$(date +%Y%m%d)/00_inventory/pure_inventory.xlsx ./pure_xlsx/pure_inventory.xlsx
```

`pipeline`은 `pure_xlsx/`에 xlsx가 **딱 1개** 있을 때 자동으로 씁니다. 여러 개면 멈추므로 하나만 남기거나 `--pure-inventory`로 지정합니다.

### 2.5 `config/hostname_lookup.yaml`

```yaml
timeout: 10
sites:
  - name: site1
    type: table                # HTML 표의 <td>에서 읽기
    url: "http://HOSTNAME_SITE:5000/search"
    search_param_name: search  # 조회 URL: <url>?search=<IP>
    verify_ssl: true
    hostname_index: 2          # 각 <tr>의 <td>를 0부터 센 위치 (모든 <td>를 셉니다)
    ip_index: 7
  - name: site2
    type: input                # 같은 <tr> 안의 <input name="IP">, <input name="HOSTNAME"> 값을 읽기
    url: "http://HOSTNAME_SITE:5002/search"
    search_param_name: search
    verify_ssl: true
```

- 위 사이트부터 차례로 조회하고, 먼저 찾은 사이트의 결과를 씁니다.
- 조회 IP와 **완전히 같은** IP가 있는 행만 인정합니다.
- 실제 사이트에 붙이기 전에 [Docker Hostname Lab](docker/hostname-lab/README.md)으로 설정을 시험할 수 있습니다(7장 2번).

### 2.6 명령 줄여 쓰기와 Windows

반복되는 설정 경로와 날짜를 변수로 정해두고 이후 모든 예시에서 씁니다.

```bash
CONF="--config ./config/config.test.yaml --env ./config/.env.local"
DAY=$(date +%Y%m%d)
```

Windows PowerShell에서는 아래처럼 정하고, 예시의 `python3` → `python`, `$CONF` → `@CONF`, `./` → `.\`로 바꿉니다. PowerShell은 `$CONF`를 문자열 하나로 넘기므로 반드시 배열과 `@CONF`를 씁니다. 그 밖의 명령 대응은 [Windows 가이드](README_WINDOWS.md)에 있습니다.

```powershell
$CONF = @("--config", ".\config\config.test.yaml", "--env", ".\config\.env.local")
$DAY  = Get-Date -Format yyyyMMdd
```

설치 확인:

```bash
python3 -m netscout --version      # netscout-auto v0.91
```

## 3. 조회 실행 (pipeline)

### 3.1 실행 명령

```bash
# 1) 대상만 확인: Inventory만 조회하고, 대상 목록과 수동등록 목록을 만듦 (Top/Detail/Hostname 조회 없음)
python3 -m netscout pipeline $CONF --dry-run

# 2) Interface 하나만
python3 -m netscout pipeline $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE"

# 3) 전체 Device/Interface
python3 -m netscout pipeline $CONF
```

처음이거나 설정을 바꿨으면 1) → 2) → 3) 순서로 넓혀 갑니다. 결과는 실행할 때마다 새 폴더 `output/YYYYMMDD/run_HHMMSS/`에 저장되어 다른 실행과 섞이지 않습니다(4장).

### 3.2 Interface 하나만 지정하기

`--device`와 `--interface`는 **함께** 지정합니다. 이름은 `inventory.xlsx`의 `Interface_List` 시트(`deviceName`, `interfaceName`, `interfaceNumber`)에서 확인합니다.

| 옵션 | 넣을 수 있는 값 |
| ---- | --------------- |
| `--device` | 장비 이름, alias, 장비 IP. 일부만 넣어도 하나로 특정되면 찾음 |
| `--interface` | Interface 이름, 번호(`3`), `if3` 형식 |

정확히 하나로 정해지지 않으면 Top/Detail을 조회하지 않고 멈추면서 그 장비의 Interface 후보(`장비 / 이름 / 번호`)를 보여줍니다. 이름이 겹치면 번호로 지정합니다.

### 3.3 옵션

| 옵션 | 기본값 | 설명 |
| ---- | ------ | ---- |
| `--config` | (필수) | NETSCOUT 설정 파일 |
| `--env` | `config/.env.local` | 계정 파일 |
| `--device`, `--interface` | 없음 (전체) | Interface 하나만 실행 |
| `--duration` | `LAST_7_DAYS` | Top/Detail 조회 기간 (`LAST_HOUR`, `LAST_24_HOURS`, `LAST_7_DAYS` 등) |
| `--top-n` | `50` | Interface별 Top N |
| `--detail-top-n` | `0` (전부) | Top N 중 앞에서 몇 개까지만 Detail 대상으로 볼지. 그 안에서도 수동등록은 제외 |
| `--limit` | `1000` | Application 하나의 Detail 최대 행 수 |
| `--dedup-ip` | | Detail Excel에 IP 쌍 중복 제거 시트 추가 |
| `--pure-inventory` | `pure_xlsx/`의 xlsx 1개 | 순수 Inventory 파일 지정 |
| `--skip-manual-filter` | | 수동등록을 확인하지 않고 Top N 전체를 Detail 조회 (상태는 `확인 안 함`) |
| `--hostname-config` | `config/hostname_lookup.yaml` | Hostname 조회 사이트 설정 |
| `--skip-hostname` | | Hostname 조회 생략 (후보까지만) |
| `--output-dir` | `output` | 출력 루트 |
| `--dry-run` | | 1)처럼 대상 확인만 |

### 3.4 동작 규칙

- **Detail 대상 = Top N − 수동등록.** Top 50 중 15개가 수동등록이면 Detail은 35개입니다. Top Excel의 행은 지우지 않고 `Registration Status` 열에 표시만 합니다.
- **⑤는 Application 기준으로 합칩니다.** 같은 Application이 여러 Interface의 Top에 나오면 그 Detail을 모두 합쳐 후보 하나(`_by_app/<APP>/`)를 만듭니다. Hostname은 같은 IP를 한 번만 조회합니다.
- **시작 전 확인:** 순수 Inventory나 Hostname 설정이 없거나, `--device`/`--interface`가 하나로 정해지지 않으면 Top/Detail을 조회하기 전에 멈춥니다. 이때는 결과 폴더도 만들지 않습니다.
- **일부 실패:** 일부 Interface나 Application이 실패해도 나머지는 계속합니다. 실패가 있으면 종료 코드 `1`을 반환하고 `pipeline_summary.yaml`의 `failures`에 남깁니다. 다시 실행하는 방법은 [6.1](#61-실패한-interface만-다시-실행).
- **등록은 하지 않습니다.** 결과를 확인한 뒤 5장으로 진행합니다.

## 4. 결과 확인

### 4.1 폴더 구조

```text
output/YYYYMMDD/run_HHMMSS/
  inventory.xlsx                    ① 현재 Inventory
  manual_registered_apps.csv/.yaml  ③ 수동등록 Application 목록
  targets.yaml                      조회한 Device/Interface (scope: ALL 또는 "DEV1 / if1")
  detail_targets.yaml               ③ Top 행별 등록 상태, Detail 여부, 결과 파일
  <Device>__<Interface>/            Interface마다 하나
    top.xlsx                        ② Top N + Registration Status 열
    detail/<APP>.xlsx               ④ Detail (수동등록 Application은 없음)
  _by_app/<APP>/                    Application마다 하나 (모든 Interface의 Detail을 합침)
    candidates.xlsx / .yaml         ⑤ IP/Port 후보
    hostname.xlsx                   ⑤ Hostname 결과 → 5장 등록 검토 Excel의 입력
  pipeline_summary.yaml             단계별 건수와 실패 목록
  run_summary.txt
```

`--dry-run`이면 `inventory.xlsx`, `manual_registered_apps.*`, `targets.yaml`, `pipeline_summary.yaml`까지만 생깁니다.

### 4.2 확인 순서

1. `pipeline_summary.yaml`: `failures: []`인지, `detail` 아래 건수가 맞는지 (실패가 없으면 `success` = `top_rows` − `excluded_manual_registered`)
2. `manual_registered_apps.csv`: 실제로 직접 등록한 Application 목록과 맞는지
3. `<Device>__<Interface>/top.xlsx`: `Registration Status`가 `수동등록`인 Application이 `detail/`에 없는지
4. `_by_app/<APP>/hostname.xlsx`: `Found`, `Hostname` 칸. 전부 `False`면 `Error` 칸을 보고 2.5 설정 확인

최근 실행 폴더를 변수로 잡아두면 편합니다.

```bash
RUN=$(ls -d ./output/$DAY/run_*/ | sort | tail -1)
cat $RUN/pipeline_summary.yaml
```

```powershell
$RUN = (Get-ChildItem .\output\$DAY -Directory -Filter run_* | Sort-Object Name | Select-Object -Last 1).FullName
Get-Content "$RUN\pipeline_summary.yaml"
```

### 4.3 Excel 시트와 주요 컬럼

| 파일 | 시트 | 주요 컬럼 |
| ---- | ---- | --------- |
| `inventory.xlsx` | `Application_List`, `Device_List`, `Interface_List`, `Run_Summary` | Application: `ApplicationShortName`, `ApplicationTypeCode`, `ApplicationType`, `ParentApplication`, `ApplicationPort`, `ApplicationGroup`, `IsActive` |
| `top.xlsx` | `Application_BPS_TopN` | `Rank`, `Application Name`, `Application Type Code`, `Application Type`, `Parent Application`, `App ID`, `Bit Rate`, `Bytes`, `Packets`, `Device Name`, `Device IP`, `Interface Name`, `Interface Number`, `Registration Status` |
| `detail/<APP>.xlsx` | `Application_Detail` (`--dedup-ip`면 중복 제거 시트 추가) | `Application Name`, `Source IP`, `Source Port`, `Destination IP`, `Destination Port`, `bitRate`, `bitRateIn`, `bitRateOut`, `Bytes`, `Packets`, Device·Interface 정보 |
| `candidates.xlsx` | `IP_Port_Candidates`, `Unknown_Port_Rows`, `Unique_IPs`, `Unique_IP_Port`, `Run_Summary` | Application/방향/IP/Port별 집계. 양쪽 Port가 모두 `0`인 행은 `Unknown_Port_Rows` |
| `candidates.yaml` | | `unique_ip_ports` 목록 (Hostname 조회 입력) |
| `hostname.xlsx` | `Hostname_Lookup`, `Run_Summary` | `IP`, `Port`, `Application`, `Found`, `Hostname`, `Site`, `Source URL`, `Error` |

`Registration Status` 값: `수동등록`(Detail 제외), `미등록`(Detail 조회), `확인 안 함`(`--skip-manual-filter`).

### 4.4 자주 헷갈리는 점

- **Top에 있다 ≠ 미등록.** Top은 그 Interface에서 관측된 트래픽일 뿐입니다. 등록 여부는 `Registration Status`로 봅니다.
- **`Application Name`:** Config API의 Short Name을 먼저 쓰고, 없으면 Data API의 `appId_String`을 씁니다. 수동등록 판정에는 `Application Type Code`를 먼저 씁니다.
- **`Bit Rate`:** Data API의 `bitRate`를 Application 기준으로 합한 값입니다.
- **Port `0`:** 알 수 없는 Port입니다. `Source Port`가 0인 것은 흔하므로 `Destination Port`와 함께 봅니다.
- **Device/Interface와 Source/Destination IP:** Device/Interface는 트래픽을 관측한 지점, Source/Destination IP는 그 지점을 지나간 실제 통신 주소입니다. 후보에는 출발지와 목적지 IP가 모두 들어갑니다.

## 5. Application 등록

Hostname 결과를 보고 NETSCOUT에 Application을 등록합니다. 등록은 `python -m netscout`과 분리된 도구이고, 사람이 승인한 행만 적용됩니다. 규칙 상세는 [`tools/registration/README.md`](tools/registration/README.md)를 참고하십시오.

```text
hostname.xlsx ─▶ 5.1 검토 Excel ─▶ 5.2 사람이 입력·승인본 저장 ─▶ 5.3 계획 확인(GET만) ─▶ 5.4 적용(--apply + SYNC) ─▶ 5.5 재확인
```

### 5.1 등록 검토 Excel 만들기 (API 호출 없음)

```bash
# run 폴더의 모든 Application을 검토 Excel 하나로 (권장)
python3 ./tools/registration/make_registration.py --run-dir $RUN

# Application 하나만
python3 ./tools/registration/make_registration.py --input $RUN/_by_app/TCP_OTHER/hostname.xlsx
```

- `--run-dir`는 `_by_app/<APP>/`마다 가장 최근 `hostname*.xlsx` 하나를 골라 모두 합칩니다. 6.2처럼 Hostname을 다시 조회한 파일이 있으면 그 파일을 씁니다. 어떤 파일을 읽었는지 Application별 행 수와 함께 출력합니다.
- 하나로 모으면 승인본·계획 확인·적용을 한 번씩만 하면 되고, 서로 다른 Application 사이에 겹치는 IP도 계획 확인에서 `CONFLICT`로 잡힙니다.
- Hostname을 찾은 행만 옮기고, **같은 IP:Port는 한 행으로 합쳐** `관측 Application`에 `HTTP, HTTPS`처럼 함께 적습니다. IP만 같고 Port가 다르면 합치지 않습니다.
- 앞쪽은 입력 칸(노란색), 그 옆은 `Hostname`·`관측 Application`·`Review`(확인할 점만), 선택 칸과 출처 칸은 접혀 있습니다. `안내` 시트에 유형별 입력 방법이 있습니다. 구성 상세는 [등록 도구 README](tools/registration/README.md#1-등록-검토-excel-만들기-api-호출-없음).
- 모든 행은 `Register = N`으로 시작하고, Application 이름은 자동으로 만들지 않습니다.
- 같은 이름의 파일이 있으면 덮어쓰지 않고 멈춥니다(사람이 고친 내용 보호). 새 이름을 줍니다.
- 선택 행이 모두 같은 프로토콜이면 `--protocol TCP`로 미리 채울 수 있습니다. 입력 파일에 해당 시트가 여러 개면 `--sheet`로 지정합니다.
- 결과 파일 이름에는 Device·Interface·Application이 자동으로 붙고, run 폴더에 저장됩니다.

  | 경우 | 파일 이름 예 |
  | ---- | ------------ |
  | Interface 하나, Application 하나 | `registration_review_DEV1_if1_HTTPS.xlsx` |
  | Interface 하나, Application 여러 개 | `registration_review_DEV1_if1_12apps.xlsx` |
  | Interface 여러 개 (전체 실행) | `registration_review_MULTI_35if_120apps.xlsx` |

  Interface는 Detail을 실제로 조회한 Device/Interface 기준입니다(`detail_targets.yaml`). 같은 이름이 있으면 `_2`, `_3`을 붙여 기존 파일을 덮어쓰지 않습니다. 다른 이름·위치를 원하면 `--output`을 줍니다(이때는 같은 파일이 있으면 멈춤).

### 5.2 Excel 검토 후 직접 입력

등록할 행마다 아래 칸을 채웁니다. `Register=Y`인데 비어 있는 필수 칸은 빨간색으로 보이고, `Review` 칸에 확인할 점이 적혀 있습니다. 필수 칸만 남기고 나머지 열은 지워도 되지만, 새 열을 만들어 값을 넣으면 오류가 납니다.

| 칸 | 입력 값 |
| -- | ------- |
| `Register` | 등록할 행은 `Y`, 나머지는 `N` |
| `ApplicationName` | 최대 32자, 특수문자 일부 불가, 기존 이름과 중복 금지 |
| `RegistrationType` | `SBA`(서버 IP+Port), `WKA`(Port만), `CHILD`(기존 앱 아래), `URL` |
| `ParentApplication` | SBA/WKA는 `TCP`·`UDP`·`SCTP`, CHILD는 NETSCOUT에 있는 Well Known App(예: `HTTPS`, `FTP`. `부모 목록` 시트에서 선택), URL은 `HTTP`·`HTTPS` |
| `Protocol` | 비워도 됨. 비우면 부모 값을 쓰고, 넣으면 부모와 같아야 함 |
| `IP`, `Port` | SBA는 IP(또는 CIDR)와 Port 둘 다, WKA는 Port만(IP 비움), CHILD는 IP 필수·Port 선택, URL은 `URLAddress` 입력·Port 비움 ([유형별 상세](tools/registration/README.md#22-유형별-입력)). Port `0`은 실제 포트로 고침 |

- 같은 `ApplicationName`의 행들은 하나의 Application으로 합쳐집니다. IP만 합쳐지고 Port 등 나머지 칸은 같아야 하므로, 포트가 여러 개면 한 행에 `443,8443`처럼 적습니다.
- 검토본은 그대로 두고 **승인본을 새 이름으로 저장**합니다. 예: `./validation_runs/registration_approved_YYYYMMDD.xlsx` (`validation_runs/` 폴더가 없으면 만듭니다)

### 5.3 계획 확인 (NETSCOUT에 GET만)

조회와 같은 설정 파일을 씁니다. `--config`를 주면 서버(`netscout.base_url`)와 인증서 설정(`verify_ssl`, 등록 도구 전용 `ca_file`)을 읽고, 계정은 `config/.env.local`에서 읽습니다.

```bash
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_$DAY.xlsx --config ./config/config.test.yaml
```

```powershell
python .\tools\registration\netscout_sync.py --input ".\validation_runs\registration_approved_$DAY.xlsx" --config .\config\config.test.yaml
```

- 실행하면 맨 위에 쓰는 서버·계정·인증서 설정이 한 줄로 나옵니다. 운영 서버인지 테스트 서버인지 여기서 확인합니다.
- **조회 계정에 등록 권한이 없으면** `config/.env.local`에 `NETSCOUT_SYNC_USERNAME`, `NETSCOUT_SYNC_PASSWORD`를 추가합니다. 등록 도구는 이 계정을 먼저 씁니다. 비밀번호를 파일에 두기 싫으면 `NETSCOUT_SYNC_PASSWORD` 줄을 빼면 실행할 때 입력받습니다.
- 인증서: 사내 CA 파일이 있으면 config에 `ca_file: "./internal-ca.pem"`을 넣거나 `--ca-file`을 줍니다. `verify_ssl: false`인 테스트 서버는 검증 없이 접속합니다.
- 예전처럼 `--base-url`, `--username`, `--ca-file`/`--insecure`로 직접 줘도 되고, 주면 config보다 우선합니다. 상세는 [등록 도구 README 3장](tools/registration/README.md#3-계획-확인-netscout에-get만).

| 판정 | 의미 |
| ---- | ---- |
| `CREATE` | 새로 만듦 |
| `MATCHED` | 이미 같음. 아무것도 하지 않음 |
| `ADD_IP` / `ADD_PORT` | 기존 Application에 IP나 Port를 추가 (기존 값은 유지) |
| `CONFLICT` | 자동 적용 불가: 다른 앱과 IP 겹침(같은 Excel 안 포함), 부모 Application 없음, CHILD 부모가 Well Known App이 아님, URL 중복, 유형·부모 불일치 |

계획은 `results/sync_YYYYMMDD_HHMMSS_*/plan.json`에 저장됩니다. `CONFLICT`가 있으면 메시지를 보고 Excel을 고친 뒤 다시 확인합니다.

### 5.4 승인 후 적용

계획에 `CONFLICT`가 없고 예상한 판정만 있을 때 진행합니다. `CONFLICT`가 하나라도 있으면 `--apply`는 아무것도 바꾸지 않습니다.

```bash
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_$DAY.xlsx --config ./config/config.test.yaml --apply
```

계획을 다시 보여준 뒤 `SYNC`를 정확히 입력해야 적용합니다. 적용한 항목마다 다시 GET으로 확인하고 결과를 `results/sync_*/results.json`에 남깁니다.

| 결과 상태 | 의미 |
| --------- | ---- |
| `VERIFIED` | 적용 후 확인 완료 |
| `FAILED` | 요청 실패 (반영 안 됨) |
| `WRITTEN_NOT_VERIFIED` | 요청은 성공했지만 재조회 확인 실패. NETSCOUT 화면에서 직접 확인 |
| `NOT_ATTEMPTED` | 앞 항목 실패로 시도하지 않음 |

- 중간에 실패하면 그 자리에서 멈추고, 이미 적용한 앞 항목은 되돌리지 않습니다.
- Application 삭제나 기존 IP/Port 제거는 하지 않습니다. 필요하면 NETSCOUT 화면이나 승인된 운영 절차로 처리합니다.

### 5.5 적용 후 확인

1. 같은 승인본으로 5.3을 다시 실행해 전부 `MATCHED`(변경 0건)인지 확인합니다.
2. 다음 `pipeline`부터 새로 등록한 Application은 `수동등록`으로 표시되어 Detail에서 빠집니다.

## 6. 운영 중 자주 하는 작업

### 6.1 실패한 Interface만 다시 실행

`pipeline_summary.yaml`의 `failures`에서 Device/Interface를 확인하고 그 Interface만 실행합니다. 결과는 새 `run_HHMMSS` 폴더에 생기며 이전 결과는 그대로 남습니다.

```bash
python3 -m netscout pipeline $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE"
```

Detail이 많아 시간이 오래 걸리면 `--detail-top-n 20`처럼 범위를 줄여 나눠 돌릴 수 있습니다.

### 6.2 Hostname만 다시 조회

조회 사이트 설정을 고쳤거나 사이트가 잠시 안 됐을 때는 NETSCOUT를 다시 조회하지 않고 후보 YAML로 Hostname만 다시 조회합니다.

```bash
python3 -m netscout hostname-lookup --input $RUN/_by_app/TCP_OTHER/candidates.yaml --config ./config/hostname_lookup.yaml --output $RUN/_by_app/TCP_OTHER/hostname_rerun.xlsx
```

`--output`을 꼭 주십시오. 생략하면 입력 옆에 `hostname_lookup_<시각>.xlsx`로 저장됩니다. 파일 이름이 `hostname`으로 시작하면 5.1의 `--run-dir`가 Application별로 가장 최근 파일을 골라 씁니다.

### 6.3 순수 Inventory 교체

NETSCOUT를 업그레이드했거나 기본 Application 목록이 바뀌었다면, 직접 등록한 앱이 없는 상태에서 다시 뽑아(2.4) `pure_xlsx/`의 파일을 교체합니다. 파일은 하나만 남깁니다.

### 6.4 테스트로 등록한 Application 정리

테스트로 만든 Application을 NETSCOUT에 남겨두면 다음 `pipeline`부터 `수동등록`으로 잡혀 Detail에서 빠집니다. NETSCOUT 화면에서 정리합니다.

## 7. 검증 순서 (새 환경·업그레이드 후)

아래 순서대로 진행하고, 기대 결과와 다르면 그 단계에서 멈춥니다. 1~2번은 NETSCOUT를 호출하지 않습니다.

| 순서 | 확인 | NETSCOUT |
| ---- | ---- | -------- |
| 1 | 코드 | 없음 |
| 2 | 설정 파일, Hostname Lab | 없음 |
| 3 | 대상 확인 (`--dry-run`) | 조회 (Inventory만) |
| 4 | Interface 하나 | 조회 |
| 5 | 전체 실행 | 조회 (승인 후) |
| 6 | 등록 계획 | 조회 (GET만) |
| 7 | 등록 적용 | **쓰기** (승인받은 테스트 서버만) |

**1. 코드**

```bash
python3 -m pip install pytest                        # 처음 한 번
python3 -m pytest -q                                 # 98 passed, 4 subtests passed
python3 -m compileall -q netscout.py src V8 tools    # 출력 없으면 정상
python3 -m netscout --version                        # netscout-auto v0.91
python3 -m netscout pipeline --help                  # --device, --interface가 보임
python3 ./tools/registration/netscout_sync.py --help
```

**2. 설정 파일**

```bash
ls ./config/config.test.yaml ./config/.env.local ./config/hostname_lookup.yaml   # 세 파일 모두 있음
ls ./pure_xlsx/*.xlsx | wc -l                                                     # 1
grep '^NETSCOUT_USERNAME=' ./config/.env.local                                    # 계정 줄만 확인 (비밀번호는 출력하지 않음)
nc -vz NETSCOUT_HOST 8443                                                         # Windows: Test-NetConnection NETSCOUT_HOST -Port 8443
```

Hostname 조회 설정은 Docker Hostname Lab으로 시험할 수 있습니다(선택). 샘플 4건 중 3건 `Found=True`, 1건(`203.0.113.99`) `Found=False`면 정상입니다.

```bash
docker compose -f ./docker/hostname-lab/docker-compose.yml up -d --build
python3 -m netscout hostname-lookup --input ./docker/hostname-lab/sample_ip_port_candidates.yaml --config ./config/hostname_lookup.lab.yaml --output ./output/hostname_lookup_lab_sample.xlsx
docker compose -f ./docker/hostname-lab/docker-compose.yml down
```

**3. 대상 확인**

```bash
python3 -m netscout pipeline $CONF --dry-run
RUN=$(ls -d ./output/$DAY/run_*/ | sort | tail -1)
cat $RUN/pipeline_summary.yaml
```

- 로그 마지막 줄이 `pipeline completed interfaces=<N> ... dry_run=True`
- `$RUN/manual_registered_apps.csv`가 실제로 직접 등록한 Application 목록과 맞음
- 4번에 쓸 Device/Interface 이름을 `$RUN/inventory.xlsx`의 `Interface_List`에서 확인

**4. Interface 하나**

```bash
python3 -m netscout pipeline $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE" --duration LAST_HOUR
echo $?                                              # 0 (Windows: $LASTEXITCODE)
RUN=$(ls -d ./output/$DAY/run_*/ | sort | tail -1)
cat $RUN/pipeline_summary.yaml                       # failures: []
```

로그 마지막 줄에 `interfaces=1 top_ok=1`이 나오고 `detail_ok` = `top_rows` − `excluded_manual`이어야 합니다. 나머지는 4.2의 확인 순서대로 봅니다.

**5. 전체 실행** (승인 후. 시간이 걸림)

```bash
python3 -m netscout pipeline $CONF
echo $?                                              # 0이 아니면 failures 확인 후 6.1
```

**6. 등록 계획** — 5.1~5.3. 예상한 `CREATE`만 있고 `CONFLICT`가 없어야 합니다. **운영 서버 검증은 여기까지입니다.**

**7. 등록 적용** (승인받은 테스트 서버에서만)

1. 다른 앱과 겹치지 않는 테스트 IP/Port로 승인본 작성
2. 5.4 적용: 결과가 전부 `VERIFIED`
3. 5.5 재확인: 전부 `MATCHED`
4. 테스트 Application 정리 (6.4)

**결과 기록표**

| 항목 | 결과 | 증적 위치 |
| ---- | ---- | --------- |
| 1. pytest / compileall / CLI | PASS/FAIL | 콘솔 |
| 2. 설정 파일 / Hostname Lab | PASS/FAIL/SKIP | `output/hostname_lookup_lab_sample.xlsx` |
| 3. 대상 확인 | PASS/FAIL | `run_*/inventory.xlsx`, `manual_registered_apps.csv` |
| 4. Interface 하나 | PASS/FAIL | `run_*/pipeline_summary.yaml`, `top.xlsx`, `hostname.xlsx` |
| 5. 전체 실행 | PASS/FAIL/SKIP | `run_*/pipeline_summary.yaml` |
| 6. 등록 계획 | PASS/FAIL | `results/sync_*/plan.json` |
| 7. 등록 적용 / 재확인 | PASS/FAIL/SKIP | `results/sync_*/results.json`, 재실행 `plan.json` |

## 8. 오류 대응

| 메시지·증상 | 원인 | 조치 |
| ----------- | ---- | ---- |
| `No module named netscout` | 다른 폴더에서 실행 | `netscout.py`가 있는 폴더로 이동 |
| `ModuleNotFoundError` (requests, yaml, openpyxl) | 패키지 없음 | `python3 -m pip install -r requirements.txt` (폐쇄망은 `vendor/`가 자동으로 쓰임) |
| `Config file not found` | 경로 오류 | Ubuntu는 `./config/...`, Windows는 `.\config\...` |
| `Missing NETSCOUT_USERNAME or NETSCOUT_PASSWORD` | 계정 파일 없음·비어 있음 | `config/.env.local` 확인. 비밀번호를 화면에 출력해서 확인하지 않음 |
| `Missing NETSCOUT_NSSESSIONID` | `auth_type: nssessionid`인데 토큰 없음 | `NETSCOUT_NSSESSIONID` 추가 또는 `basic`으로 변경 |
| Config API connection failed / SSL error | 주소·포트·인증서 | `base_url` 포트, 네트워크(`nc -vz HOST 8443` / `Test-NetConnection HOST -Port 8443`) 확인. 테스트 서버만 `verify_ssl: false` |
| `순수 Inventory Excel이 없습니다` | `pure_xlsx/`가 비었음 | 2.4대로 준비, 또는 `--skip-manual-filter` |
| `pure_xlsx 폴더에 Excel이 여러 개` | 파일 여러 개 | 하나만 남기거나 `--pure-inventory`로 지정 |
| `Hostname 조회 설정이 없습니다` | 설정 파일 없음 | 2.5대로 준비, 또는 `--skip-hostname` |
| `--device와 --interface는 함께 지정해야 합니다` | 하나만 지정 | 둘 다 지정하거나 둘 다 생략(전체) |
| `No matching interface ... Candidates: ...` | 이름·번호 불일치 | 메시지의 후보(`장비 / 이름 / 번호`) 중 하나로 다시 지정 |
| `More than one interface matches ...` | 같은 이름 Interface가 여러 개 | `--interface`에 번호 지정 |
| 종료 코드 1, `failures`에 항목 있음 | 일부 Interface·Application 실패 | 6.1대로 그 Interface만 다시 실행 |
| Hostname이 전부 `Found=False` | 조회 사이트 설정 불일치 | `Error` 칸 확인. `url`, `search_param_name`, `hostname_index`, `ip_index` 확인, Lab으로 시험 |
| 수동등록 앱이 Detail에 들어감 / 미등록 앱이 빠짐 | 순수 Inventory가 잘못됨 | `manual_registered_apps.csv` 확인, 6.3대로 교체 |
| `Permission denied` | Excel이 열려 있음, 폴더 권한 | 결과 Excel을 닫고 실행. 프로젝트 전체에 `chmod 777`은 쓰지 않음 |
| 등록 계획에 `CONFLICT` | 겹치는 IP, 부모 없음 등 | 적용하지 않음. `plan.json` 메시지 확인 후 Excel 수정 |
| `Output already exists` (make_registration) | 같은 이름 파일 있음 | 새 출력 파일 이름 지정 |

## 9. 안전 원칙과 보안

- 운영 서버 호출 전에는 승인을 받습니다. 처음에는 `--dry-run`, Interface 하나, 등록 계획 확인 순으로 시작합니다.
- `pipeline`과 단계별 조회 명령은 NETSCOUT를 조회만 합니다. NETSCOUT에 쓰는 것은 `netscout_sync.py --apply` + `SYNC` 입력뿐입니다.
- `CONFLICT`가 있으면 적용하지 않습니다. 등록 도구는 삭제와 기존 값 제거를 하지 않습니다.
- `config/.env.local`, `config/config.test.yaml`, `config/hostname_lookup.yaml`, `pure_xlsx/`, `output/`, `results/`, `validation_runs/`는 Git·메일·문서에 넣지 않습니다.
- 비밀번호, token, cookie는 문서·로그·Excel에 남기지 않습니다. 등록 권한 계정의 비밀번호는 `config/.env.local`(Git에 안 올라감)에 두거나, `NETSCOUT_SYNC_PASSWORD`를 비워 실행할 때 입력합니다.
- 공개 저장소의 주소, IP, 계정, 장비명은 더미 값입니다([더미 데이터 가이드](DUMMY_DATA_GUIDE.md)).

## 10. 부록 A. 단계별 명령

`pipeline`의 각 단계를 따로 실행하는 명령입니다. 특정 Application 하나만 Detail을 보거나, 중간 결과를 손으로 고치면서 진행할 때 씁니다. 평소에는 3장 `pipeline`을 씁니다.

| 단계 | 하나만 | 여러 개 | 결과 |
| ---- | ------ | ------- | ---- |
| 1. 대상 확인 | `inventory` | `targets-yaml` | `00_inventory/`, `02_targets/targets.yaml` |
| 2. Top 50 | `top` | `run-targets` | `01_top/` |
| 3. Detail | `detail` | `detail-targets-yaml` → (수동등록 제외) → `run-detail-targets` | `03_detail/<APP>/` |
| 4. 후보 + Hostname | `extract-candidates` → `hostname-lookup` | `postprocess --hostname-lookup` | `04_candidates/<APP>/`, `05_hostname/<APP>/` |

결과는 실행 날짜 폴더 하나에 쌓입니다.

```text
output/YYYYMMDD/
  00_inventory/          Netscout_Inventory_*.xlsx
  01_top/                <장비>_<Interface>_Top50_<기간>_<시각>.xlsx
  02_targets/            targets.yaml, detail_targets*.yaml, manual_registered_apps.*
  03_detail/<APP>/       <장비>_<Interface>_<APP>_Detail_<기간>_<시각>.xlsx
  04_candidates/<APP>/   ip_port_candidates.xlsx / .yaml
  05_hostname/<APP>/     hostname_lookup.xlsx
  run_summary.txt
```

> **주의:** 4단계는 `03_detail/<APP>/`의 Excel을 **전부** 읽습니다. 같은 날 같은 Application을 두 번 조회하면 두 결과가 후보에 합쳐집니다. 새로 하려면 `--output-dir ./output/run2`처럼 다른 출력 폴더를 씁니다.

### 10.1 대상 확인

```bash
python3 -m netscout inventory $CONF --output-dir ./output
python3 -m netscout targets-yaml $CONF --device-filter "DUMMY_DEVICE" --duration LAST_7_DAYS --top-n 50
```

`targets.yaml`에서 조회하지 않을 항목은 `enabled: false`로 바꿉니다. `--device`/`--interface`에 넣는 값은 3.2와 같습니다.

### 10.2 Top 50

```bash
# 하나만
python3 -m netscout top $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE" --duration LAST_7_DAYS --top-n 50 --output-dir ./output

# 여러 개 (먼저 --dry-run으로 대상 확인)
python3 -m netscout run-targets $CONF --targets ./output/$DAY/02_targets/targets.yaml --output-dir ./output --dry-run
python3 -m netscout run-targets $CONF --targets ./output/$DAY/02_targets/targets.yaml --output-dir ./output
```

기간을 직접 지정하려면 `--duration` 대신 `--start-time 2026-10-07_00:00:00 --end-time 2026-10-14_00:00:00`을 씁니다.

### 10.3 Detail

하나만 (Top Excel의 Application 이름 그대로):

```bash
python3 -m netscout detail $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE" --application TCP_OTHER --duration LAST_7_DAYS --output-dir ./output
```

여러 개는 ① → ② → ③ 순서입니다.

```bash
# ① Top Excel → Detail 대상 YAML (API 호출 없음). Top Excel이 여러 개면 파일마다 --output 이름을 다르게
python3 -m netscout detail-targets-yaml --top-xlsx ./output/$DAY/01_top/<Top파일>.xlsx --detail-top-n 50 --limit 1000

# ② (선택) 수동등록 Application 제외 (API 호출 없음)
python3 -m netscout compare-inventory-apps --pure-inventory ./pure_xlsx/pure_inventory.xlsx --current-inventory ./output/$DAY/00_inventory/<Inventory파일>.xlsx --output ./output/$DAY/02_targets/manual_registered_apps.csv --yaml-output ./output/$DAY/02_targets/manual_registered_apps.yaml
python3 -m netscout filter-detail-targets --top-yaml ./output/$DAY/02_targets/detail_targets.yaml --manual-apps-yaml ./output/$DAY/02_targets/manual_registered_apps.yaml --output ./output/$DAY/02_targets/detail_targets_filtered.yaml

# ③ 실행 (먼저 --dry-run)
python3 -m netscout run-detail-targets $CONF --targets ./output/$DAY/02_targets/detail_targets_filtered.yaml --output-dir ./output --default-duration LAST_7_DAYS --dry-run
python3 -m netscout run-detail-targets $CONF --targets ./output/$DAY/02_targets/detail_targets_filtered.yaml --output-dir ./output --default-duration LAST_7_DAYS
```

- `filter-detail-targets`는 `pipeline`과 달리 `TCP_OTHER`, `UDP_OTHER`, `IP_OTHER`, `OTHER`, `UNKNOWN`, `IPV6` 계열을 보호해 빼지 않습니다(`--disable-protected`로 해제).
- `manual_registered_apps.yaml`에서 `enabled: false`로 바꾼 Application은 제외하지 않습니다.
- 중간에 멈췄으면 YAML을 복사해 완료된 Application을 `enabled: false`로 바꾸고 ③만 다시 실행합니다. 완료된 폴더 확인: `find ./output/$DAY/03_detail -mindepth 2 -name '*.xlsx' -printf '%h\n' | sort -u`

### 10.4 후보 + Hostname

```bash
# 날짜 폴더의 Application 전체 (YAML에서 enabled인 것만)
python3 -m netscout postprocess --date-root ./output/$DAY --targets-yaml ./output/$DAY/02_targets/detail_targets_filtered.yaml --hostname-lookup --hostname-config ./config/hostname_lookup.yaml

# 특정 Application만
python3 -m netscout postprocess --date-root ./output/$DAY --applications HTTPS,TCP_OTHER --hostname-lookup --hostname-config ./config/hostname_lookup.yaml

# Detail 폴더 하나만
python3 -m netscout extract-candidates --detail-root ./output/$DAY/03_detail/TCP_OTHER --output ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.xlsx --yaml-output ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.yaml
python3 -m netscout hostname-lookup --input ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.yaml --config ./config/hostname_lookup.yaml
```

- `postprocess`에서 `--hostname-lookup`을 빼면 후보 추출만 합니다. `--dry-run`은 처리할 Application 목록만 보여줍니다. `--include-disabled`면 YAML의 비활성 항목도 처리합니다.
- `hostname-lookup`은 입력이 `04_candidates/<APP>/` 아래면 `05_hostname/<APP>/hostname_lookup.xlsx`에 저장합니다.
- 등록은 5장과 같습니다. 5.1의 `--run-dir`에 날짜 폴더(`./output/$DAY`)를 주면 `05_hostname/<APP>/hostname_lookup*.xlsx`를 모두 모으고, Application 하나는 `--input`에 그 파일을 줍니다.

## 11. 부록 B. 명령 목록과 API

`python3 -m netscout <명령> --help`, 등록 도구는 `python3 tools/registration/<도구>.py --help`로 전체 옵션을 봅니다. `tools/` 스크립트를 직접 실행하는 방법은 [`tools/README.md`](tools/README.md)에 있습니다.

| 명령 | 장 | NETSCOUT 호출 | 하는 일 |
| ---- | -- | ------------- | ------- |
| `pipeline` | 3 | 조회 | ①~⑤ 자동 실행 (전체 또는 Interface 하나) |
| `inventory` | 10.1 | 조회 (Config API) | Application/Device/Interface 목록 Excel |
| `targets-yaml` | 10.1 | 조회 (Config API) | 여러 Device/Interface 대상 YAML |
| `top` | 10.2 | 조회 | Interface 하나의 Top N |
| `run-targets` | 10.2 | 조회 | 대상 YAML의 Top N 일괄 |
| `detail` | 10.3 | 조회 | Application 하나의 IP/Port 상세 |
| `detail-targets-yaml` | 10.3 | 없음 | Top Excel → Detail 대상 YAML |
| `compare-inventory-apps` | 10.3 | 없음 | 순수/현재 Inventory 비교 → 수동등록 목록 |
| `filter-detail-targets` | 10.3 | 없음 | Detail 대상에서 수동등록 제외 |
| `run-detail-targets` | 10.3 | 조회 | Detail 대상 YAML 일괄 |
| `extract-candidates` | 10.4 | 없음 | Detail 폴더 하나 → IP/Port 후보 |
| `postprocess` | 10.4 | 없음 (`--hostname-lookup` 시 조회 사이트) | 날짜 폴더의 Application별 후보 (+ Hostname) |
| `hostname-lookup` | 6.2, 10.4 | 없음 (조회 사이트만) | 후보 YAML → Hostname Excel |
| `tools/registration/make_registration.py` | 5.1 | 없음 | Hostname Excel(하나 또는 run 폴더 전체) → 등록 검토 Excel |
| `tools/registration/netscout_sync.py` | 5.3, 5.4 | 조회 (`--apply` 시 등록) | 계획 확인 / 승인 후 적용 |

| 단계 | NETSCOUT API |
| ---- | ------------ |
| Inventory | `GET /ng1api/ncm/applications`, `GET /ng1api/ncm/devices`, `GET /ng1api/ncm/devices/{deviceName}/interfaces` |
| Top N / Detail | `POST /dbonequerydata` (`NetworkParameter=APPLICATION`. Top은 TopN 함수, Detail은 Application 필터) |
| 등록 | `GET /ng1api/ncm/applications`, `--apply` 시 `POST`(신규)·`PUT /ng1api/ncm/applications/{name}`(추가) |
