# netscout-auto v0.91

> **v0.91 주요 변경**
> - `pipeline` 명령 추가: Inventory → Top N → 등록 앱 제외 → Detail → IP/Port 후보 → Hostname Excel을 한 번에 실행 ([사용법](#0-한-번에-실행-pipeline))
> - Oracle Hostname 조회 기능 제거 (Hostname은 사내 웹 조회 사이트로 조회)
> - Application 등록 도구의 충돌 검사 보강, Batch 실행 속도·인증·토큰 버그 수정
>
> 기존 단계별 명령과 설정 파일은 v0.90과 같습니다. 자세한 내용은 [v0.91 릴리스 노트](RELEASE_NOTES_V0_91.md)를 참고하십시오.


v0.90는 검증된 조회·분석·후처리 CLI와 Application 등록 동기화 도구를 하나의 정제된 릴리스로 제공합니다. 등록 기능은 안전성을 위해 독립 도구로 유지합니다.

> 공개 저장소의 서버 주소, IP, 계정, 비밀번호, 장비명은 모두 **더미 데이터**입니다. `CHANGE_ME` 값은 실제 환경에 맞게 로컬에서만 변경하고 실제 설정·암호 파일은 Git에 커밋하지 마십시오.

## 먼저 읽을 문서

- [v0.91 릴리스 노트](RELEASE_NOTES_V0_91.md)
- [더미 데이터 설정 및 실행 예시](DUMMY_DATA_GUIDE.md)
- [v0.87 → v0.90 업데이트 가이드](UPGRADE_GUIDE_V087_TO_V090.md)
- [v0.90 의존성 및 외부 프로그램](DEPENDENCIES_V0_90.md)
- [공개용 E2E 검증 결과](E2E_TEST_REPORT_V0_90_PUBLIC.md)
- [Windows 수동 검증 가이드](MANUAL_VALIDATION_GUIDE_V0_90.md)
- [Ubuntu 수동 검증 가이드](MANUAL_VALIDATION_GUIDE_V0_90_UBUNTU.md)
- [파일명을 지정하지 않는 수동 테스트](MANUAL_TEST_WITH_DEFAULT_FILENAMES_V0_90.md)

## 핵심 변경점

- 코드·로그·CLI 도움말의 릴리스 버전을 v0.90로 통일
- 실제 계정, 테스트 서버 설정 및 실행 산출물을 배포본에서 제외
- Docker Hostname Lab과 Application 등록 E2E 절차 포함
- 신규 등록 후 GET 검증 및 동일 입력 재실행 `MATCHED` 검증 완료

- `postprocess` 명령 추가
- `extract-candidates` 명령 추가
- `hostname-lookup` 명령 추가
- `postprocess --hostname-lookup`으로 후보 생성 후 Hostname 조회까지 한 번에 실행 가능
- `compare-inventory-apps`로 pure/current Inventory를 비교해 수동 등록 Application 목록 생성
- `filter-detail-targets`로 Detail 대상 YAML에서 이미 등록한 Application을 `enabled: false` 처리
- 기존 `inventory`, `top`, `detail`, `detail-targets-yaml`, `run-detail-targets` 명령은 유지
- `tools/registration/make_registration.py`로 Hostname 조회 결과를 검토용 등록 Excel로 변환
- `tools/registration/netscout_sync.py`로 현재 NETSCOUT 설정과 비교 (`CREATE`, `MATCHED`, `ADD_IP`, `ADD_PORT`, `CONFLICT`)
- 같은 도구에 `--apply`를 지정한 경우에만 POST/PUT을 실행하고 GET으로 재검증
- 삭제와 기존 주소·포트 제거는 자동화하지 않음

등록 기능은 `python -m netscout` 명령이나 공통 API 클라이언트에 합치지 않았습니다. 자세한 사용법은 `tools/registration/README.md`를 참고하십시오.

## 출력 구조

```text
output/
  YYYYMMDD/
    00_inventory/
    01_top/
    02_targets/
    03_detail/
      HTTPS/
      TCP_OTHER/
    04_candidates/
      HTTPS/
        ip_port_candidates.xlsx
        ip_port_candidates.yaml
    05_hostname/
      HTTPS/
        hostname_lookup.xlsx
    run_summary.txt
    pipeline_HHMMSS/          # pipeline 명령은 실행마다 이 폴더 아래에 같은 구조로 저장
      00_inventory/ ... 05_hostname/
      pipeline_summary.yaml
      run_summary.txt
```

## 준비

Ubuntu:

```bash
cd ~/netscout-auto
cp .env.local.example .env.local
cp config/config.example.yaml config/config.test.yaml
vim .env.local
vim config/config.test.yaml
python3 -m netscout --help
```

Windows PowerShell:

```powershell
cd D:\path\to\netscout-auto
Copy-Item .env.local.example .env.local
Copy-Item config\config.example.yaml config\config.test.yaml
notepad .env.local
notepad config\config.test.yaml
python -m netscout --help
```

## 설정 파일 구분

- `config/config.example.yaml`: 배포용 예제입니다. 실제 서버 주소나 계정 정보는 넣지 않습니다.
- `config/config.test.yaml`: 로컬 테스트 환경에서 공통 `python -m netscout` CLI가 사용하는 파일입니다. 실제 환경값이 들어갈 수 있으므로 Git에 포함하지 않습니다.
- `hostname_lookup.example.yaml`: Hostname 조회 기능의 배포용 예제입니다.
- `hostname_lookup.lab.yaml`: 로컬 Docker/Lab 환경에서 Hostname 조회를 시험할 때 사용합니다.
- `pure_xlsx/`: `pipeline`과 `compare-inventory-apps`가 사용하는 순수 Inventory Excel을 넣는 폴더입니다. Git에 포함하지 않습니다.

`tools/registration/netscout_sync.py`는 위 설정 YAML을 읽지 않습니다. 등록 대상 서버는 `--base-url`, 계정은 `--username`과 환경변수 또는 암호 프롬프트, TLS 방식은 `--insecure` 또는 `--ca-file`로 직접 지정합니다.

## 0. 한 번에 실행 (pipeline)

아래 [단계별 실행](#단계별-실행-대상을-직접-골라서-진행)의 1~4단계를 사람 개입 없이 한 번에 실행합니다. 전체 Device/Interface를 조회하고, 직접 등록한 Application은 Detail 조회에서 제외합니다.

준비물:

- `config/config.test.yaml`, `config/.env.local`: 기존과 동일
- `config/hostname_lookup.yaml`: 사내 Hostname 조회 사이트 설정 (`config/hostname_lookup.example.yaml` 복사 후 수정)
- `pure_xlsx/` 폴더에 **순수 Inventory Excel 1개**: 아무 Application도 직접 등록하지 않은 상태에서 `inventory` 명령으로 뽑은 파일. 직접 등록한 Application을 찾는 기준이 됩니다.

```bash
python3 -m netscout pipeline --config ./config/config.test.yaml --env ./config/.env.local
```

Windows:

```powershell
python -m netscout pipeline --config .\config\config.test.yaml --env .\config\.env.local
```

실행 순서:

1. Inventory 조회 (한 번만) → `00_inventory/`
2. 순수 Inventory와 비교해 직접 등록한 Application 목록 생성 → `02_targets/manual_registered_apps.yaml`
3. 전체 Device/Interface 대상 YAML 생성 → `02_targets/targets.yaml`
4. Interface별 Top N → `01_top/`
5. Detail 대상 YAML 생성 후 직접 등록한 Application 제외 → `02_targets/detail_targets_filtered.yaml`
   (`TCP_OTHER`, `UDP_OTHER`, `UNKNOWN` 등은 보호되어 제외하지 않음)
6. Detail (IP/Port) → `03_detail/<APP>/`
7. IP/Port 후보 → `04_candidates/<APP>/`
8. Hostname 조회 → `05_hostname/<APP>/hostname_lookup.xlsx` (같은 IP는 한 번만 조회)

결과는 실행마다 `output/YYYYMMDD/pipeline_HHMMSS/` 폴더에 따로 저장되므로, 같은 날 여러 번 실행하거나 단계별 명령을 따로 실행해도 결과가 섞이지 않습니다. 단계별 건수와 실패 목록은 `pipeline_summary.yaml`에 남습니다.

자주 쓰는 옵션:

| 옵션 | 기본값 | 설명 |
|---|---|---|
| `--duration` | `LAST_7_DAYS` | Top/Detail 조회 기간 |
| `--top-n` | `50` | Interface별 Top N |
| `--detail-top-n` | `50` | Interface별로 Detail 조회할 상위 Application 수 |
| `--device-filter`, `--interface-filter` | 없음 | 조회 대상 줄이기 (예: `--device-filter DEV1`) |
| `--pure-inventory` | `pure_xlsx/`의 xlsx 1개 | 순수 Inventory 파일 직접 지정 |
| `--skip-manual-filter` | | 등록 앱 제외 없이 Top 결과 전체를 Detail 조회 |
| `--hostname-config` | `config/hostname_lookup.yaml` | Hostname 조회 사이트 설정 |
| `--skip-hostname` | | Hostname 조회 생략 |
| `--dry-run` | | Inventory와 대상 YAML만 만들고 Top/Detail/Hostname 조회는 하지 않음 |

순수 Inventory 파일이나 Hostname 설정이 없으면 NETSCOUT API를 호출하기 전에 멈추고 이유를 알려줍니다. 일부 Interface나 Application 조회가 실패해도 나머지는 계속 진행하고, 실패가 있으면 종료 코드 1을 반환합니다.

등록은 pipeline에 포함하지 않습니다. Hostname 결과를 검토한 뒤 `tools/registration/` 도구로 진행하십시오.

## 단계별 실행 (대상을 직접 골라서 진행)

`pipeline`과 같은 작업(1~4단계)을 단계마다 나눠서 실행하는 명령과, 그 뒤의 Application 등록(5단계)입니다. 특정 Device/Interface나 Application만 보고 싶을 때, 중간 결과를 확인하면서 진행할 때 사용합니다.

| 단계 | 하는 일 | 명령 | 결과 위치 |
|---|---|---|---|
| 1 | Device/Interface 확인·선택 | `inventory`, `targets-yaml` | `00_inventory/`, `02_targets/targets.yaml` |
| 2 | Top 50 조회 | `top` 또는 `run-targets` | `01_top/` |
| 3 | Application별 상세(IP/Port) 조회 | `detail` 또는 `detail-targets-yaml` → `run-detail-targets` | `03_detail/<APP>/` |
| 4 | IP/Port 후보 + Hostname 조회 | `postprocess --hostname-lookup` 또는 `extract-candidates` → `hostname-lookup` | `04_candidates/<APP>/`, `05_hostname/<APP>/` |
| 5 | Application 등록 | `make_registration.py` → (사람 검토) → `netscout_sync.py` → `netscout_sync.py --apply` | 등록 검토 Excel, `results/sync_*/` |

아래 예시는 Ubuntu(bash) 기준이며, 반복되는 값은 변수로 먼저 정해둡니다.

```bash
CONF="--config ./config/config.test.yaml --env ./config/.env.local"
DAY=$(date +%Y%m%d)
```

Windows PowerShell에서는 변수를 아래처럼 정하고, 명령의 `python3`는 `python`, `$CONF`는 `@CONF`, `./`는 `.\`로 바꿔 실행합니다. (PowerShell은 `$CONF`를 문자열 하나로 넘기기 때문에 배열과 `@CONF`를 써야 합니다.)

```powershell
$CONF = @("--config", ".\config\config.test.yaml", "--env", ".\config\.env.local")
$DAY = Get-Date -Format yyyyMMdd
python -m netscout inventory @CONF --output-dir .\output
```

### 1단계. 조회할 Device / Interface 확인 및 선택

먼저 전체 목록을 Excel로 뽑습니다.

```bash
python3 -m netscout inventory $CONF --output-dir ./output
```

`output/YYYYMMDD/00_inventory/Netscout_Inventory_*.xlsx`에서 이름을 확인합니다.

- `Device_List` 시트: `deviceName`(장비 이름), `deviceIPAddress`
- `Interface_List` 시트: `deviceName`, `interfaceName`, `interfaceNumber`

다음 단계에서 `--device`에는 장비 이름, alias, 장비 IP 중 하나를 넣습니다. 일부만 입력해도 하나로 특정되면 찾아줍니다.
`--interface`에는 Interface 이름, 번호(`3`), `if3` 형식 중 하나를 넣습니다.

여러 Device/Interface를 한꺼번에 돌리려면 대상 YAML을 만들고, 원하지 않는 항목은 `enabled: false`로 바꿉니다.

```bash
python3 -m netscout targets-yaml $CONF --device-filter "DUMMY_DEVICE" --duration LAST_7_DAYS --top-n 50
```

`--device-filter`(장비 이름 일부), `--interface-filter`(Interface 이름 또는 번호)로 처음부터 범위를 줄일 수 있습니다. 결과는 `output/YYYYMMDD/02_targets/targets.yaml`입니다.

### 2단계. Top 50 조회

**A. Device/Interface 하나만**

```bash
python3 -m netscout top $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE" --duration LAST_7_DAYS --top-n 50 --output-dir ./output
```

기간은 `--duration`(`LAST_HOUR`, `LAST_24_HOURS`, `LAST_7_DAYS` 등) 대신 `--start-time 2026-08-30_00:00:00 --end-time 2026-08-31_00:00:00`처럼 직접 지정할 수도 있습니다.

**B. 1단계에서 만든 targets.yaml의 여러 대상**

```bash
# 실행할 대상만 미리 확인
python3 -m netscout run-targets $CONF --targets ./output/$DAY/02_targets/targets.yaml --output-dir ./output --dry-run
# 실행
python3 -m netscout run-targets $CONF --targets ./output/$DAY/02_targets/targets.yaml --output-dir ./output
```

결과: `output/YYYYMMDD/01_top/<장비>_<Interface>_Top50_<기간>_<시각>.xlsx` (`Application_BPS_TopN` 시트)

### 3단계. Application별 상세(IP/Port) 조회

**A. Application 하나만 바로 조회**

Top 50 Excel에서 본 Application 이름을 그대로 넣습니다.

```bash
python3 -m netscout detail $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE" --application TCP_OTHER --duration LAST_7_DAYS --output-dir ./output
```

`--limit`(기본 1000행), `--dedup-ip`(같은 IP 쌍 중복 제거 시트 추가)를 함께 쓸 수 있습니다.

**B. Top 50 결과에서 여러 Application을 골라 조회**

① Top Excel 하나를 Detail 대상 YAML로 바꿉니다. `--detail-top-n`은 상위 몇 개를 넣을지 정합니다.

```bash
python3 -m netscout detail-targets-yaml --top-xlsx ./output/$DAY/01_top/<Top파일>.xlsx --detail-top-n 50
```

결과: `output/YYYYMMDD/02_targets/detail_targets.yaml`

② (선택) 이미 직접 등록한 Application을 빼려면, 순수 Inventory와 현재 Inventory를 비교한 뒤 필터를 적용합니다. API는 호출하지 않습니다.

```bash
python3 -m netscout compare-inventory-apps --pure-inventory ./pure_xlsx/pure_inventory.xlsx --current-inventory ./output/$DAY/00_inventory/<Inventory파일>.xlsx --output ./output/$DAY/02_targets/manual_registered_apps.csv --yaml-output ./output/$DAY/02_targets/manual_registered_apps.yaml

python3 -m netscout filter-detail-targets --top-yaml ./output/$DAY/02_targets/detail_targets.yaml --manual-apps-yaml ./output/$DAY/02_targets/manual_registered_apps.yaml --output ./output/$DAY/02_targets/detail_targets_filtered.yaml
```

`TCP_OTHER`, `UDP_OTHER`, `IP_OTHER`, `OTHER`, `UNKNOWN`, `IPV6` 계열은 보호되어 빠지지 않습니다. 보호를 끄려면 `--disable-protected`를 추가합니다.

③ YAML을 열어 조회하지 않을 Application은 `enabled: false`로 바꾼 뒤 실행합니다.

```bash
python3 -m netscout run-detail-targets $CONF --targets ./output/$DAY/02_targets/detail_targets_filtered.yaml --output-dir ./output --default-duration LAST_7_DAYS --dry-run
python3 -m netscout run-detail-targets $CONF --targets ./output/$DAY/02_targets/detail_targets_filtered.yaml --output-dir ./output --default-duration LAST_7_DAYS
```

> 2단계에서 Top Excel이 여러 개 나왔다면 `detail-targets-yaml`을 파일마다 실행해야 합니다. 이때 `--output ./output/$DAY/02_targets/detail_targets_<장비>_<Interface>.yaml`처럼 이름을 다르게 주십시오. 지정하지 않으면 같은 `detail_targets.yaml`을 덮어씁니다. (`pipeline`은 여러 Top 결과를 자동으로 하나로 합칩니다.)

결과: `output/YYYYMMDD/03_detail/<APP>/<장비>_<Interface>_<APP>_Detail_<기간>_<시각>.xlsx`

### 4단계. IP/Port 후보 추출 + Hostname 조회

Hostname은 `config/hostname_lookup.yaml`에 설정한 사내 조회 사이트로 조회합니다. (`config/hostname_lookup.example.yaml`을 복사해 수정)

**A. 날짜 폴더의 Application 전체를 한 번에**

```bash
python3 -m netscout postprocess --date-root ./output/$DAY --targets-yaml ./output/$DAY/02_targets/detail_targets_filtered.yaml --hostname-lookup --hostname-config ./config/hostname_lookup.yaml
```

**B. 특정 Application만**

```bash
python3 -m netscout postprocess --date-root ./output/$DAY --applications HTTPS,TCP_OTHER --hostname-lookup --hostname-config ./config/hostname_lookup.yaml
```

`--hostname-lookup`을 빼면 후보 추출만 합니다. `--dry-run`을 붙이면 처리할 Application 목록만 보여줍니다.

**C. Detail 폴더 하나 → 후보 → Hostname (3단계 A처럼 하나만 조회한 경우)**

```bash
python3 -m netscout extract-candidates --detail-root ./output/$DAY/03_detail/TCP_OTHER --output ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.xlsx --yaml-output ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.yaml

python3 -m netscout hostname-lookup --input ./output/$DAY/04_candidates/TCP_OTHER/ip_port_candidates.yaml --config ./config/hostname_lookup.yaml
```

`hostname-lookup`은 이미 만든 후보 YAML로 Hostname만 다시 조회할 때도 씁니다. `--output`을 생략하면 `05_hostname/<APP>/hostname_lookup.xlsx`에 저장합니다.

결과:

```text
output/YYYYMMDD/04_candidates/<APP>/ip_port_candidates.xlsx
output/YYYYMMDD/04_candidates/<APP>/ip_port_candidates.yaml
output/YYYYMMDD/05_hostname/<APP>/hostname_lookup.xlsx
```

### 5단계. Application 등록

Hostname 조회 결과를 보고 NETSCOUT에 Application을 등록합니다. 등록은 `python -m netscout`과 분리된 별도 도구(`tools/registration/`)이고, `pipeline`에도 들어 있지 않습니다. 사람이 Excel을 검토하고 승인한 다음에만 적용됩니다. 자세한 규칙은 [`tools/registration/README.md`](tools/registration/README.md)를 참고하십시오.

**① 등록 검토 Excel 만들기** (API 호출 없음)

```bash
python3 ./tools/registration/make_registration.py --input ./output/$DAY/05_hostname/TCP_OTHER/hostname_lookup.xlsx --output ./output/$DAY/05_hostname/TCP_OTHER/registration_review.xlsx
```

Hostname을 찾은 행만 `Registration` 시트로 옮깁니다. 모든 행은 `Register = N`으로 시작하고, Application 이름은 자동으로 만들지 않습니다. 이미 있는 파일에는 덮어쓰지 않으니 새 이름을 주십시오.

**② Excel 검토 후 직접 입력**

등록할 행마다 아래 칸을 채웁니다. `Review` 칸에 무엇을 확인해야 하는지 적혀 있습니다.

| 칸 | 입력 값 |
|---|---|
| `Register` | 등록할 행은 `Y` |
| `ApplicationName` | 등록할 이름 (최대 32자, 특수문자 일부 불가) |
| `RegistrationType` | `SBA`(서버 IP+Port), `WKA`(Port만), `CHILD`(기존 앱 아래), `URL` |
| `ParentApplication` | SBA/WKA는 `TCP`·`UDP`·`SCTP`, CHILD는 기존 앱(예: `HTTPS`), URL은 `HTTP`·`HTTPS` |
| `Protocol` | `TCP` 또는 `UDP` (SBA/WKA는 `ParentApplication`과 같아야 함) |

원본을 남기려면 검토한 파일을 따로 복사해 승인본으로 씁니다. 예: `./validation_runs/registration_approved_YYYYMMDD.xlsx`

**③ 계획만 확인** (NETSCOUT에서 현재 Application을 GET으로 조회만 함)

```bash
export NETSCOUT_PASSWORD='비밀번호'   # 또는 생략하면 실행 중에 입력을 받음
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xlsx --base-url https://NETSCOUT_HOST:8443 --username DUMMY_ADMIN --insecure
```

Windows: `$env:NETSCOUT_PASSWORD = Read-Host "NETSCOUT password"`로 비밀번호를 넣고 같은 명령을 `python .\tools\registration\netscout_sync.py ...`로 실행합니다.

이 도구는 `config.test.yaml`을 읽지 않습니다. 서버 주소는 `--base-url`(https만 가능), 계정은 `--username`과 `NETSCOUT_PASSWORD`로 지정합니다. 사내 CA 파일이 있으면 `--insecure` 대신 `--ca-file ./internal-ca.pem`을 권장합니다.

항목마다 판정이 출력되고, `results/sync_YYYYMMDD_HHMMSS_*/plan.json`에 저장됩니다.

| 판정 | 의미 |
|---|---|
| `CREATE` | 새로 만듦 |
| `MATCHED` | 이미 같음. 아무것도 하지 않음 |
| `ADD_IP` / `ADD_PORT` | 기존 Application에 IP나 Port를 추가 (기존 값은 유지) |
| `CONFLICT` | 자동 적용하지 않음. 다른 앱과 IP 겹침(같은 Excel 안 포함), 부모 Application 없음, URL 중복, 유형/부모 불일치 |

**④ 승인 후 적용**

계획에 `CONFLICT`가 없을 때만 진행합니다. `CONFLICT`가 하나라도 있으면 `--apply`는 아무것도 바꾸지 않습니다.

```bash
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xlsx --base-url https://NETSCOUT_HOST:8443 --username DUMMY_ADMIN --insecure --apply
```

계획을 다시 보여준 뒤 `SYNC`를 정확히 입력해야 적용됩니다. 적용한 항목마다 GET으로 다시 조회해 확인하고, 결과는 `results/sync_*/results.json`에 남습니다. 중간에 실패하면 그 자리에서 멈추고, 이미 적용된 앞쪽 항목은 되돌리지 않습니다. 이 도구는 Application 삭제나 기존 IP/Port 제거를 하지 않습니다.

같은 승인본으로 ③을 다시 실행하면 적용된 항목이 `MATCHED`로 나와야 합니다.

### 주의: 같은 날 여러 번 실행할 때

단계별 명령은 모두 `output/YYYYMMDD/` 한 폴더에 결과를 쌓습니다. 4단계는 `03_detail/<APP>/` 안의 Excel을 **전부** 읽습니다. 그래서 같은 날 같은 Application을 두 번 조회했다면(예: 3단계 A를 실행한 뒤 B로 다시 조회) 두 결과가 후보에 합쳐집니다.

- 깨끗하게 다시 하려면 `--output-dir ./output/run2`처럼 다른 출력 폴더를 지정합니다. 그 아래에 새 `YYYYMMDD` 폴더가 생깁니다.
- `pipeline`은 실행마다 `pipeline_HHMMSS` 폴더를 따로 쓰므로 이 문제가 없습니다.

### 단계별 명령 한눈에 보기

| 명령 | 단계 | NETSCOUT API 호출 |
|---|---|---|
| `inventory` | 1 | O (Config API) |
| `targets-yaml` | 1 | O (Config API) |
| `top` | 2 | O |
| `run-targets` | 2 | O |
| `detail` | 3 | O |
| `detail-targets-yaml` | 3 | X (Top Excel만 읽음) |
| `compare-inventory-apps` | 3 | X |
| `filter-detail-targets` | 3 | X |
| `run-detail-targets` | 3 | O |
| `postprocess` | 4 | X (Hostname 조회 사이트만 호출) |
| `extract-candidates` | 4 | X |
| `hostname-lookup` | 4 | X (Hostname 조회 사이트만 호출) |
| `pipeline` | 1~4 전체 | O |
| `tools/registration/make_registration.py` | 5 | X |
| `tools/registration/netscout_sync.py` | 5 | O (Config API. `--apply` 없으면 GET만) |

모든 명령은 `--help`로 전체 옵션을 볼 수 있습니다. 예: `python3 -m netscout detail --help`

## 보안

- `.env.local`은 배포/메일/문서에 포함하지 않습니다.
- 비밀번호, token, cookie는 로그와 Excel에 기록하지 않습니다.
- 운영 서버 호출 전에는 반드시 승인 후 실행합니다.
