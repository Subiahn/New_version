# NETSCOUT Application 등록 도구

`pipeline`의 Hostname 결과를 보고 NETSCOUT에 Application을 등록하는 도구입니다.

- **NETSCOUT에 쓰는 것은 `--apply`를 붙이고 `SYNC`를 입력했을 때뿐입니다.** Application 삭제와 기존 IP/Port 제거는 하지 않습니다.
- 서버·계정은 조회와 같은 `config/config.test.yaml`, `config/.env.local`을 씁니다(`--config`).
- 운영 절차 전체는 [운영 가이드 5장](../../OPERATIONS_GUIDE.md#5-application-등록)에 있고, 이 문서는 유형 고르기·입력 규칙·판정 기준을 자세히 설명합니다.
- 규칙은 **nGeniusONE Config API 가이드 v6.3.4**(Add Application, 331~365쪽)를 기준으로 합니다.
- **검토 파일은 Excel의 "XML 스프레드시트 2003"(`.xml`) 형식입니다.** `.xlsx`는 수정 후 저장하면 사내 DRM이 걸려 등록 도구가 읽지 못하므로, Excel이 그대로 열고 저장할 수 있는 `.xml`로 만듭니다. Excel에서 열어 고친 뒤 [저장]하면 `.xml` 그대로 저장됩니다(형식을 `.xlsx`로 바꾸지 않습니다). 등록 도구는 `.xml`과 예전 `.xlsx` 승인본을 모두 읽습니다.

```text
hostname.xlsx ─▶ ① 검토 Excel 만들기 ─▶ ② 사람이 입력·승인본 저장 ─▶ ③ 계획 확인 (GET만) ─▶ ④ 적용 (--apply + SYNC) ─▶ ⑤ 재확인 → MATCHED
                 make_registration.py                                  netscout_sync.py        netscout_sync.py --apply      netscout_sync.py
```

명령은 프로젝트 루트(`netscout.py`가 있는 폴더)에서 실행합니다. 예시는 bash 기준이며, Windows는 `python3` → `python`, `./` → `.\`로 바꿉니다.

## 목차

1. [빠른 시작](#1-빠른-시작)
2. [유형 고르기](#2-유형-고르기)
3. [검토 Excel 만들기](#3-검토-excel-만들기)
4. [Excel 입력 규칙](#4-excel-입력-규칙)
5. [계획 확인](#5-계획-확인)
6. [적용과 확인](#6-적용과-확인)
7. [자주 나는 오류](#7-자주-나는-오류)
8. [알려진 제한](#8-알려진-제한)
9. [구성과 테스트](#9-구성과-테스트)

## 1. 빠른 시작

```bash
# ① 검토 Excel: run 폴더의 모든 Application을 하나로 (API 호출 없음)
python3 ./tools/registration/make_registration.py --run-dir ./output/YYYYMMDD/run_HHMMSS
#    → run 폴더에 registration_review_<Device>_<Interface>_<Application>.xml 생성

# ② Excel에서 등록할 행에 Register=Y, ApplicationName, RegistrationType, ParentApplication 입력
#    → ./validation_runs/registration_approved_YYYYMMDD.xml 로 "다른 이름으로 저장"
#      (파일 형식은 "XML 스프레드시트 2003 (*.xml)" 그대로. .xlsx로 저장하면 DRM이 걸림)

# ③ 계획 확인 (GET만)
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xml --config ./config/config.test.yaml

# ④ 적용 (CONFLICT 없을 때만, SYNC 입력)
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xml --config ./config/config.test.yaml --apply

# ⑤ 재확인: ③을 다시 실행 → 전부 MATCHED
```

## 2. 유형 고르기

### 2.1 먼저 지킬 원칙: IP:Port 하나는 Application 하나에만

**같은 서버 IP라도 포트가 다르면 다른 Application으로 등록할 수 있습니다.** 막히는 것은 **IP와 포트가 모두 겹칠 때**뿐입니다(SBA끼리는 TCP·UDP·SCTP도 같아야 겹침). NETSCOUT에 이미 있는 앱과 겹쳐도, 같은 Excel 안에서 겹쳐도 계획 단계에서 `CONFLICT`로 막습니다.

| 비교 | 겹친다고 보는 포트 |
| ---- | ------------------ |
| SBA | `ServerPortRange` (비어 있으면 모든 포트) |
| CHILD | 부모 앱의 기본 포트(`ApplicationPort`·`AdditionalPort`) + 이 앱의 `AdditionalPort`. 부모 포트를 모르면 모든 포트 |
| URL | 모든 포트 (IP만 같아도 충돌, 예전과 같음) |

예: `.20:80`(web) + `.20:8443`(api)은 둘 다 등록됩니다. `.20:80`(web) + `.20:70-90`(other)은 80이 겹쳐 `CONFLICT`입니다.

> Config API 가이드에는 SBA 서버 주소가 *"Must be unique across all applications"*로 적혀 있습니다. 실제 장비에서 같은 IP·다른 포트 등록이 거부되면 적용 단계에서 `FAILED`로 멈추고 `last_http_error.txt`에 이유가 남습니다. 처음에는 한 건으로 확인합니다.

### 2.2 유형 선택표

| 하고 싶은 것 | 유형 | ParentApplication | IP | Port |
| ------------ | ---- | ----------------- | -- | ---- |
| 이 서버의 이 포트(들)를 앱으로 | **SBA** | `TCP` / `UDP` / `SCTP` | 서버 IP | `8443` 또는 `80,8443` |
| 이 서버의 이 포트(들)의 HTTP(S) 트래픽을 앱으로 | **CHILD** | `HTTP` / `HTTPS` | 서버 IP | `8080` (추가 포트) |

> `SBA` + 부모 `HTTP`는 Config API가 **HTTP 500 (`TrafficType.getDisplayParent()` null)** 으로 거부했습니다(장비 확인). 그래서 NETSCOUT에 부모가 HTTP인 SBA가 이미 있을 때만 계획에서 통과시키고, 없으면 `CONFLICT`로 막습니다. HTTP 서버의 포트는 위 표처럼 `CHILD` + `HTTP`, 또는 `SBA` + `TCP`로 넣습니다.
| 여러 서버가 같은 포트로 같은 서비스 | **SBA** (같은 이름으로 서버마다 한 행) | `TCP` 등 | 행마다 서버 IP | 모든 행이 같은 포트 |
| 기존 앱(HTTP, HTTPS, FTP 등) 트래픽 중 이 서버 것만 따로 이름 붙이기 | **CHILD** | 기존 Well Known App (`부모 목록` 시트) | 서버 IP | 비움, 또는 기본 외 추가 포트 |
| 어느 서버든 이 포트면 이 앱 | **WKA** | `TCP` / `UDP` / `SCTP` | **비움** | 포트 1개 |
| URL로 구분 | **URL** | `HTTP` / `HTTPS` | 선택 | 비움 (`URLAddress` 입력) |

검토 Excel은 "이 서버 IP:Port에서 이런 트래픽이 보였다"는 결과라 **대부분은 SBA**, 기존 서비스 아래로 넣고 싶으면 **CHILD**가 맞습니다.

### 2.3 WKA는 언제 쓰나

WKA는 IP 없이 **NETSCOUT가 보는 모든 트래픽에서** 그 포트를 이 앱으로 분류합니다. 아래 세 가지가 모두 맞을 때만 씁니다.

1. 그 포트가 그 서비스 **전용**입니다.
2. NETSCOUT의 다른 앱이 그 포트를 **쓰지 않습니다**. 80, 443, 22, 8080 같은 표준·흔한 포트는 피합니다. run 폴더 `inventory.xlsx`의 `Application_List` → `ApplicationPort` 열에서 확인합니다.
3. 서버가 많거나 자주 바뀌어 IP로 지정하기 어렵습니다.

> 계획 확인은 WKA 포트가 기존 앱 포트와 겹치는지 **검사하지 않습니다**(8장). 2번은 사람이 확인해야 합니다.

### 2.4 예시

관측된 트래픽이 `192.168.0.20`(80은 HTTP, 8443은 HTTPS), `192.168.1.100`(8443은 HTTPS)일 때입니다.

**A. 8443 서비스만 앱으로, `.20:80`은 HTTP로 둠** (가장 단순)

| Register | ApplicationName | RegistrationType | ParentApplication | IP | Port |
| -------- | --------------- | ---------------- | ----------------- | -- | ---- |
| N | | | | 192.168.0.20 | 80 |
| Y | trading_api | SBA | TCP | 192.168.0.20 | 8443 |
| Y | trading_api | SBA | TCP | 192.168.1.100 | 8443 |

→ `CREATE trading_api` (`.20`·`.100` × 8443). 같은 이름·같은 포트라 IP가 합쳐집니다.

**B. `.20`은 80·8443 모두 한 앱, `.100`은 다른 앱**

| Register | ApplicationName | RegistrationType | ParentApplication | IP | Port |
| -------- | --------------- | ---------------- | ----------------- | -- | ---- |
| Y | trading_app | SBA | TCP | 192.168.0.20 | `80,8443` |
| Y | test_server | SBA | TCP | 192.168.1.100 | 8443 |

→ `CREATE trading_app`, `CREATE test_server`. 포트가 다르면 이름을 나눕니다(4.3).

**C. 하면 안 되는 구성**

| 구성 | 결과 | 이유 |
| ---- | ---- | ---- |
| `trading_api` `.20`:80 + `trading_api` `.100`:8443 | `same name has different settings/ports` | 같은 이름이면 Port가 같아야 함. 합치면 `.20:8443`, `.100:80`까지 분류됨 |
| `web` SBA `.20`:80 + `api` SBA `.20`:80-90 | 두 번째가 `CONFLICT` | 같은 IP·같은 포트(80)가 두 앱에 (2.1) |
| `web` CHILD/HTTP `.20` + `api` SBA `.20`:80 | 두 번째가 `CONFLICT` | CHILD/HTTP는 HTTP 포트(80)를 쓰므로 `.20:80`이 두 앱에 (2.1) |
| WKA `TCP` / IP `.20` / 80 | `WKA classifies by port only` 오류 | WKA는 IP를 쓰지 않음. 80은 HTTP가 쓰는 포트라 WKA로도 부적절 |

**같은 서버를 포트마다 다른 앱으로 나눌 수 있습니다.** 포트마다 이름을 다르게 해서 행을 나눕니다. 예: `web` SBA `.20`:80, `api` SBA `.20`:8443 → 둘 다 `CREATE`.

## 3. 검토 Excel 만들기

```bash
# run 폴더의 모든 Application을 검토 Excel 하나로 (권장)
python3 ./tools/registration/make_registration.py --run-dir ./output/YYYYMMDD/run_HHMMSS

# Hostname 결과 파일 하나만
python3 ./tools/registration/make_registration.py --input ./output/YYYYMMDD/run_HHMMSS/_by_app/TCP_OTHER/hostname.xlsx
```

실행 예:

```text
    1 rows  output/20261209/run_233809/_by_app/HTTP/hostname.xlsx
    2 rows  output/20261209/run_233809/_by_app/HTTPS/hostname.xlsx
    0 rows  64 apps (Hostname 없음)
Total 9 rows (Hostname found=9, same IP:Port merged; skipped_no_hostname=7286) -> output/20261209/run_233809/registration_review_MULTI_3if_71apps.xml
```

| 옵션 | 설명 |
| ---- | ---- |
| `--run-dir` | run 폴더. `_by_app/<APP>/`마다 가장 최근 `hostname*.xlsx`(다시 조회한 `hostname_rerun.xlsx` 포함)를 골라 하나로 합침. 단계별 명령의 날짜 폴더를 주면 `05_hostname/<APP>/hostname_lookup*.xlsx`를 모음 |
| `--input` | Hostname 결과 Excel 하나. `--run-dir`와 둘 중 하나만 |
| `--output` | 결과 파일 직접 지정(`.xml`만 가능, `.xlsx`는 거부). 이미 있으면 멈춤. 생략하면 자동 이름 |
| `--sheet` | `IP`·`Port`·`Hostname` 열이 있는 시트가 여러 개일 때 지정 |
| `--protocol TCP` / `UDP` | 모든 행이 같은 프로토콜일 때만 `Protocol` 칸을 미리 채움 (보통 필요 없음) |

**`--run-dir`를 권하는 이유:** 승인본·계획·적용을 한 번씩만 하면 되고, **서로 다른 Application 사이에 겹치는 IP도 계획에서 `CONFLICT`로 잡힙니다.** 파일을 나누면 파일끼리는 비교하지 않습니다.

**자동 파일 이름**(`--output` 생략 시, run 폴더에 저장):

| 경우 | 이름 |
| ---- | ---- |
| Interface 1개, 앱 1개 | `registration_review_DEV1_if1_HTTPS.xml` |
| Interface 1개, 앱 여러 개 | `registration_review_DEV1_if1_12apps.xml` |
| Interface 여러 개 | `registration_review_MULTI_35if_120apps.xml` |

Device/Interface는 Detail을 실제로 조회한 대상(`detail_targets.yaml`) 기준입니다. 같은 이름이 있으면 `_2`, `_3`을 붙여 기존 파일을 덮어쓰지 않습니다.

**검토 Excel 구성**

| 위치 | 열 | 설명 |
| ---- | -- | ---- |
| 앞 (노란색) | `Register`, `ApplicationName`, `RegistrationType`, `ParentApplication`, `Protocol`, `IP`, `Port` | 입력 칸. `IP`, `Port`는 자동으로 채워짐 |
| 가운데 | `Hostname`, `관측 TypeCode`, `관측 ShortName`, `Review`, `Description` | 판단용 정보. `Description`만 선택 입력 |
| 뒤 (숨김) | `ApplicationGroup` ~ `Availability` | 선택 칸 (4.2). `Description`부터 끝까지 열 머리글을 선택 → 마우스 오른쪽 → [숨기기 취소] |
| 뒤 (숨김) | `Found`, `Site`, `Source URL`, `Error`, `Source` | 출처 (`Source` = `<APP>/<파일>:<시트>!<행>`) |
| `부모 목록` 시트 | | `ParentApplication`으로 고를 값과 NETSCOUT 등록 상태(3.1). 맨 위 `TCP`·`UDP`·`SCTP`(SBA·WKA), `HTTP`·`HTTPS`(SBA·URL·CHILD), 그 아래 run 폴더 `inventory.xlsx`의 Well Known App 전체(CHILD 부모). Inventory가 없으면 시트 없이 기본 5개만 목록에 들어감 |
| `안내` 시트 | | 유형별 입력 방법, 입력 순서, 주의사항 |

- **`관측 TypeCode`는 조회 결과의 Application 값(NETSCOUT ApplicationTypeCode) 그대로, `관측 ShortName`은 inventory에서 찾은 같은 Application의 이름(ApplicationShortName)입니다.** 여러 개면 같은 순서로 `1001, 2002` / `my_sba, old_app`처럼 적히고, inventory에 없는 코드는 `?`로 표시됩니다. Inventory를 못 찾으면 `관측 ShortName`은 비어 있습니다.
- **같은 IP:Port는 한 행으로 합칩니다.** 여러 Application·조회 사이트에서 나온 같은 IP:Port는 한 행이 되고 관측 칸에 함께 적힙니다. IP만 같고 Port가 다르면 따로 둡니다.
- **`Review`에는 확인할 점만** 적힙니다: Port 0 또는 비어 있음, Hostname 여러 개, Protocol 여러 개, Found 실패, 조회 Error. 비어 있으면 특이사항 없음.
- 모든 행은 `Register = N`으로 시작하고, 이름·유형·부모는 비워 둡니다(자동으로 만들지 않음).
- `Register=Y`인데 유형별 필수 칸이 비어 있으면 그 칸이 **빨간색**, 선택한 행의 IP는 초록색으로 보입니다. 열 제목에 마우스를 올리면 설명이 나옵니다.

### 3.1 `부모 목록` 시트 보는 법

`ParentApplication` 드롭다운의 값과, 그 Application이 NETSCOUT에 **어떻게 등록되어 있는지**를 inventory 그대로 보여줍니다. 맨 위 5줄(파란 배경)은 기본 부모입니다.

| 열 | 내용 |
| -- | ---- |
| `ParentApplication (ShortName)` | `ParentApplication` 칸에 넣는 값 (NETSCOUT의 ApplicationShortName) |
| `쓰는 유형` | `SBA·WKA`(TCP·UDP·SCTP), `SBA·URL·CHILD`(HTTP·HTTPS), `CHILD`(그 밖의 Well Known App) |
| `TypeCode` | ApplicationTypeCode. Registration 시트의 `관측 TypeCode`와 같으면 그 트래픽이 지금 이 앱으로 분류되고 있다는 뜻 |
| `LongName`, `ApplicationType`, `상위 부모` | 설명, 유형(Well Known Apps 등), 이 앱 자신의 부모 |
| `ApplicationPort`, `AdditionalPort` | 이 앱이 분류하는 기본 포트와 추가 포트 |
| `ApplicationGroup`, `IsActive` | 그룹, 활성 여부 (`false`면 설명 칸에 경고) |
| `등록된 하위 앱 수`, `등록된 하위 앱 (최대 5개)` | NETSCOUT에서 ParentApplication이 이 앱인 Application. TCP·UDP는 그 위의 SBA·WKA, 그 밖은 CHILD |
| `설명` | 어떤 유형의 부모로 쓰는지, 기본 포트, 비활성 경고 |

예: `관측 TypeCode`가 `443`이고 부모 목록에서 `HTTPS`의 TypeCode가 `443`이면, 그 서버 트래픽은 지금 HTTPS로 분류되고 있습니다. 이 서버만 따로 이름을 붙이려면 `CHILD` + `HTTPS`, 포트 단위로 새 앱을 만들려면 `SBA` + `TCP`(또는 HTTP 트래픽이면 `SBA` + `HTTP`)를 고릅니다.

## 4. Excel 입력 규칙

### 4.1 기본 칸

| 칸 | 입력 값 |
| -- | ------- |
| `Register` | `Y`면 등록 대상. `N`이나 빈 칸은 무시. 그 밖의 값은 오류. **이름·유형을 지웠으면 `N`으로 바꿉니다** |
| `ApplicationName` | 최대 32자. `` ` ~ ! @ # $ % ^ & * + = \| \ " ' < > ? `` 불가. 대소문자만 다르면 같은 이름 |
| `RegistrationType` | `SBA`, `WKA`, `CHILD`, `URL` (2.2) |
| `ParentApplication` | SBA: `TCP`·`UDP`·`SCTP` 또는 `HTTP`·`HTTPS` 같은 NETSCOUT의 기존 앱(이때 `Protocol`은 비움) / WKA: `TCP`·`UDP`·`SCTP` / CHILD: NETSCOUT에 있는 **Well Known App** (`부모 목록` 시트. `TCP`·`UDP`·`SCTP`·`IP`, SBA·URL 앱은 불가) / URL: `HTTP`·`HTTPS` |
| `Protocol` | **비워도 됩니다.** API에 없는 칸이고 프로토콜은 부모로 정해집니다. SBA·WKA에 넣으면 부모와 같아야 함. CHILD·URL은 쓰지 않음 |
| `IP`, `Port` | 유형별로 4.2 |
| `Description`, `ApplicationGroup`, `ApplicationTag` | 선택. URL은 `Description` 불가. `ApplicationTag` 최대 1024자 |

값 형식:

- **IP:** 단일 IP 또는 CIDR(`10.1.1.0/24`, 네트워크 주소로). 여러 개는 쉼표. SBA 최대 63개, URL 최대 48개.
- **Port:** `443`, `8080-8090`, `443,8443` (1~65535, 90자 이하). **Port `0`(알 수 없음)은 실제 포트로 고칩니다.**

### 4.2 유형별 입력

| 유형 | `IP` | `Port` | 보내는 XML | 추가로 쓸 수 있는 칸 |
| ---- | ---- | ------ | ---------- | -------------------- |
| `SBA` | 필수 | 필수 | `ServerAddresses`, `ServerPortRange` | `ClientAddresses`(IPv4만, 최대 32개), `ClientPortRange`(`ClientAddresses`가 있을 때만) |
| `WKA` | **비움** | 필수, 1개 | `ApplicationPort` | `Logged`, `ResponseTime`, `Session`, `RecordingType`, `RecordingSize`, `Parameter`, `ErrorCodeFormat`, 응답시간 경계 5칸 |
| `CHILD` | 필수 | 선택 (기본 외 추가 포트) | `HostAddresses`, `AdditionalPort` | WKA와 같음 |
| `URL` | 선택 (IPv4는 단일 IP) | 비움 | `URLAddress`, `ServerAddresses` | `URLAddress`(필수, 부모와 같은 scheme `https://...`), `ExactMatch`, `ErrorCodeFormat` |

SBA는 문서상 IP를 생략할 수 있지만, 그러면 그 포트를 쓰는 **모든 서버**가 분류되므로 이 도구는 IP를 필수로 둡니다(그런 용도면 WKA).

WKA·CHILD 추가 칸의 허용 값:

| 칸 | 값 |
| -- | -- |
| `Logged` | `Server`, `Client-Server`, `None`, `Reserved` |
| `ResponseTime`, `Session` | `Enabled`, `Disabled` |
| `RecordingType` | `Default`, `Full`, `None`, `Full Optimized`, `Custom` (`Custom`이면 `RecordingSize` 0~65535 필수) |
| `ErrorCodeFormat` | `ASCII`, `Decimal`, `Default`, `HEX` |
| `Fast`, `Expected`, `Degraded`, `ServiceLevel`, `Availability` | 응답시간 경계. 쓰려면 다섯 칸 모두 0 이상 정수, 오름차순 |

유형에 없는 칸에 값을 넣으면 `Unsupported option` 오류입니다.

### 4.3 같은 이름의 여러 행

같은 `ApplicationName`의 행들은 Application 하나가 됩니다. **IP(CHILD는 Host 주소)만 합쳐지고, Port를 포함한 나머지 칸은 모든 행이 같아야** 합니다.

- SBA에 IP 여러 개와 Port 여러 개가 들어가면 **모든 IP × 모든 Port** 조합이 이 앱으로 분류됩니다.
- 그래서 서버마다 포트가 다르면 이름을 나눕니다(2.4 B).

### 4.4 열 지우기와 승인본 저장

- 필수 칸(`Register` ~ `Port`)만 남기고 나머지 열은 지워도 됩니다. 새 열을 만들어 값을 넣으면 오류입니다.
- 검토본은 그대로 두고 **다른 이름으로 저장**합니다. 예: `./validation_runs/registration_approved_YYYYMMDD.xml`. 파일 형식은 **XML 스프레드시트 2003 (\*.xml)** 그대로 둡니다(Excel 통합 문서 `.xlsx`로 저장하면 DRM이 걸림). "일부 기능이 손실될 수 있습니다" 안내가 나오면 [예]. 수식 없이 값만 둡니다.
- 등록 도구는 `Registration` 시트(없으면 첫 시트)를 읽습니다.

## 5. 계획 확인

```bash
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xml --config ./config/config.test.yaml
```

```powershell
python .\tools\registration\netscout_sync.py --input .\validation_runs\registration_approved_YYYYMMDD.xml --config .\config\config.test.yaml
# 또는 조회 때 정한 $CONF 사용: ... --input <파일> @CONF
```

실행 순서:

1. **Excel 확인:** 파일이 없거나 입력이 규칙에 맞지 않으면 서버에 접속하기 전에 `Input file not found` / `Row N: ...`으로 멈춥니다.
2. **연결 정보 표시:** 쓰는 서버·계정·인증서를 한 줄로 보여줍니다. **운영 서버인지 테스트 서버인지 여기서 확인합니다.**
   ```text
   Server https://NETSCOUT_HOST:8443 | user DUMMY_ADMIN [config/.env.local (NETSCOUT_SYNC_USERNAME)] | password [config/.env.local (NETSCOUT_SYNC_PASSWORD)] | TLS ca-file ./internal-ca.pem
   ```
3. **판정:** 현재 Application 목록을 GET으로 받아 비교하고, 결과를 `results/sync_YYYYMMDD_HHMMSS_<μs>/plan.json`에 저장합니다. **아무것도 쓰지 않습니다.**
   ```text
   CREATE           trading_api: Application does not exist
   Plan only; 1 applicable change(s). Results: results/sync_20261210_015058_299656
   ```

| 판정 | 의미 |
| ---- | ---- |
| `CREATE` | 같은 이름의 Application이 없어 새로 만듦 |
| `MATCHED` | 이미 같음. 아무것도 하지 않음 |
| `ADD_IP` / `ADD_PORT` | 기존 Application에 IP나 Port를 추가 (기존 값 유지) |
| `CONFLICT` | 자동 적용 안 함. 하나라도 있으면 `--apply`는 아무것도 바꾸지 않음 |

`CONFLICT`가 되는 경우:

| 메시지 | 원인 |
| ------ | ---- |
| `Address and port overlap application X (SBA, TCP, 10.0.0.0/16, port 8080)` | NETSCOUT에 있는 앱 X와 IP·포트가 모두 겹침 (2.1). 괄호 안은 X의 유형, 겹친 **주소(대역)**, 겹친 포트. IP만 같고 포트가 다르면 나오지 않음 |
| `… in the same input file` | 같은 Excel의 앞쪽 앱 X와 IP·포트가 모두 겹침 (2.1) |
| `Parent application not found in NETSCOUT: X` | 부모 앱이 없음 (`TCP`·`UDP`·`SCTP`·`IP` 제외) |
| `CHILD parent must be a Well Known App: X is ...` | CHILD 부모가 SBA·URL 앱 (Config API는 Well Known App 아래 CHILD만 지원) |
| `URL already used by application X` | URL 중복 |
| `Application 'X' already exists in NETSCOUT with different settings (ParentApplication: NETSCOUT=… / Excel=…)` | **같은 이름(대소문자 무시)의 앱이 이미 있어** 도구가 그 앱에 IP·Port를 추가하려 했는데 유형·부모 등이 다름 (바꿀 수 없는 값). 새 앱이면 `ApplicationName`을 다른 이름으로, 기존 앱에 추가하려는 거면 부모·유형을 기존 값에 맞춤 |

계획의 각 줄 아래 `same IP in: X (…)`는 **포트와 상관없이 같은 IP(대역 포함)를 이미 쓰는 앱**입니다. `CONFLICT`는 아니지만, 적용 때 NETSCOUT가 주소 겹침으로 거부하면 이 목록이 원인 후보입니다. `plan.json`의 `same_ip_apps`에도 남습니다.

적용 중 NETSCOUT가 거부하면 콘솔에 `Stopped at <앱> (FAILED): HTTP 4xx - NETSCOUT: <장비가 보낸 메시지>`와 같은 IP를 쓰는 앱 목록이 함께 나옵니다. 원문은 `last_http_error.txt`에 있습니다.

### 5.1 서버·계정 설정

`--config`를 주면 아래 값을 읽습니다. 명령 옵션을 주면 그쪽이 우선합니다.

| 항목 | 정하는 순서 (앞이 우선) |
| ---- | ----------------------- |
| 서버 | `--base-url` → config `netscout.base_url` |
| 인증서 | `--ca-file` / `--insecure` → config `netscout.ca_file` → config `verify_ssl: false`면 검증 끔 → 시스템 CA |
| 계정 | `--username` → 계정 파일 `NETSCOUT_SYNC_USERNAME` → 계정 파일 `NETSCOUT_USERNAME` |
| 비밀번호 | 환경변수 `NETSCOUT_PASSWORD` → 계정 파일에서 위 계정과 짝인 값 → 실행 중 입력 |

- 계정 파일은 `--env`로 지정하고, 생략하면 `config/.env.local`(없으면 루트 `.env.local`)을 씁니다.
- **조회 계정에 등록 권한이 없으면** 계정 파일에 등록 전용 계정을 추가합니다. 비밀번호를 파일에 두기 싫으면 `NETSCOUT_SYNC_PASSWORD` 줄을 빼면 실행할 때 입력받습니다.
  ```text
  NETSCOUT_SYNC_USERNAME=등록권한계정
  NETSCOUT_SYNC_PASSWORD=비밀번호
  ```
- `--username`을 직접 주면 계정 파일의 비밀번호는 쓰지 않습니다(다른 계정 비밀번호가 섞이지 않게).
- `ca_file`은 등록 도구만 쓰는 선택 항목입니다. 운영 서버는 `verify_ssl: false` 대신 `ca_file`로 인증서를 검증합니다.
- `auth_type: nssessionid`여도 등록 도구는 계정·비밀번호(basic)로 접속합니다.
- 예전 방식도 그대로 됩니다: `--base-url https://NETSCOUT_HOST:8443 --username DUMMY_ADMIN --ca-file ./internal-ca.pem` (비밀번호는 `NETSCOUT_PASSWORD` 환경변수 또는 입력)

## 6. 적용과 확인

```bash
python3 ./tools/registration/netscout_sync.py --input ./validation_runs/registration_approved_YYYYMMDD.xml --config ./config/config.test.yaml --apply
```

1. 계획을 **다시 만들어** 보여줍니다. 저장된 `plan.json`을 쓰지 않고 실행 시점의 NETSCOUT 상태로 판정합니다.
   - `CONFLICT`가 있으면 `ERROR: Conflicts exist; no changes applied`로 멈춥니다.
   - 바꿀 것이 없으면 `No changes required.`로 끝납니다.
2. `Type SYNC to apply the plan:`에 **`SYNC`**를 정확히 입력해야 적용합니다. 다른 값이면 `Cancelled; no writes performed.`
3. `CREATE`는 `POST`, `ADD_IP`·`ADD_PORT`는 `PUT /ng1api/ncm/applications/{name}`으로 보내고, 항목마다 다시 GET으로 확인합니다.
4. `Applied and verified N change(s)`가 나오면 끝입니다.

`results/sync_*/` 폴더에 남는 파일:

| 파일 | 내용 |
| ---- | ---- |
| `plan.json` | 판정 결과 |
| `0001_CREATE.xml` 등 | 실제로 보낸 요청 XML |
| `results.json` | 항목별 상태 (아래 표) |
| `last_http_error.txt` | HTTP 오류가 났을 때 NETSCOUT 응답 |

| 상태 | 의미 |
| ---- | ---- |
| `VERIFIED` | 적용 후 GET으로 확인 완료 |
| `FAILED` | POST/PUT 실패 (반영 안 됨) |
| `WRITTEN_NOT_VERIFIED` | 요청은 성공했지만 재조회 확인 실패. NETSCOUT 화면에서 직접 확인 |
| `NOT_ATTEMPTED` | 앞 항목 실패로 시도하지 않음 |

- 하나라도 실패하면 그 자리에서 멈추고, 이미 적용한 앞 항목은 되돌리지 않습니다.
- `ADD_IP`/`ADD_PORT`의 PUT에는 승인본의 칸 전체와, 기존 값과 새 값을 합친 IP/Port가 들어갑니다. nGeniusONE v6.3.4가 PUT에도 `ApplicationType` 같은 칸을 요구하기 때문입니다.

**적용 후 확인과 정리**

1. 같은 승인본으로 5장을 다시 실행해 전부 `MATCHED`(`Plan only; 0 applicable change(s)`)인지 확인합니다.
2. NETSCOUT 화면에서 유형·부모·IP·Port가 의도대로인지 봅니다.
3. 새로 등록한 앱은 다음 `pipeline`부터 `수동등록`으로 표시되어 Detail에서 빠집니다. **시험으로 만든 앱은 NETSCOUT 화면에서 삭제합니다**(이 도구는 삭제하지 않음).

## 7. 자주 나는 오류

**검토 Excel 만들 때**

| 메시지 | 원인 | 조치 |
| ------ | ---- | ---- |
| `Output already exists ...` | `--output`으로 준 파일이 이미 있음 | 새 이름, 또는 `--output` 빼고 자동 이름 |
| `No hostname Excel under ...` / `Run folder not found` | 경로 오류, 또는 `--skip-hostname`으로 실행한 run | 경로 확인. 운영 가이드 6.2대로 Hostname 먼저 조회 |
| `Specify --sheet ...` | 조건 맞는 시트가 여러 개 | `--sheet` 지정 |

**계획 확인 전 Excel 검사** (`Row N`은 Excel 행 번호, 1행은 제목)

| 메시지 | 원인 | 조치 |
| ------ | ---- | ---- |
| `Input file not found: ...` | 경로·파일 이름 오류 (`approve`/`approved` 등) | `Get-ChildItem .\validation_runs\` 또는 `ls`로 확인 |
| `Row N: ParentApplication must be explicitly entered` | `Register=Y`인데 부모가 비어 있음 | 부모 입력, 또는 등록 안 할 행이면 `Register=N` |
| `Row N: RegistrationType must be SBA, WKA, CHILD or URL` | 유형이 비었거나 다른 값 | 유형 입력, 또는 `Register=N` |
| `Row N: Invalid ApplicationName ...` | 빈 이름, 32자 초과, 금지 문자 | 4.1대로 수정 |
| `Row N: WKA ParentApplication must be TCP, UDP or SCTP, got HTTP` | WKA 부모로 `HTTP` 같은 앱 | WKA는 `TCP`·`UDP`·`SCTP`. HTTP 서버의 포트면 `SBA` + `HTTP` |
| `Row N: Leave Protocol empty when ParentApplication is an application (HTTP)` | SBA 부모가 `HTTP` 등 앱인데 `Protocol`을 넣음 | `Protocol` 칸을 비움 |
| `Row N: WKA classifies by port only: clear IP (...)` | WKA 행에 IP가 남아 있음 (검토 Excel은 IP를 자동으로 채움) | IP 칸을 비움. 서버로 분류하려면 SBA/CHILD |
| `Row N: Protocol ... does not match ParentApplication ...` | `Protocol`과 부모가 다름 | `Protocol`을 비우거나 부모와 같게 |
| `Row N: same name has different settings/ports` | 같은 이름 행의 Port 등이 다름 | 이름을 나누거나 Port를 같게 (4.3) |
| `Row N: Port must be 1-65535` / `Invalid port list/range` | Port `0` 또는 형식 오류 | 실제 포트로 |
| `Row N: Unsupported option for <유형>: <칸>` | 그 유형에 없는 칸에 값 | 해당 칸 비움 |
| `Use the new registration template ...` | 예전 양식 | `make_registration.py`로 다시 만듦 |

**연결·계획·적용**

| 메시지 | 원인 | 조치 |
| ------ | ---- | ---- |
| `Server is not set` / `Username is not set` | 서버나 계정이 없음 | `--config`(+ 계정 파일) 또는 `--base-url`, `--username` |
| `Config file not found` / `Env file not found` | 경로 오류 | 경로 확인 |
| `--base-url must be https://host:port ...` | http, 경로 포함 등 (config `base_url`도 같음) | `https://호스트:포트`만 |
| SSL 오류 | 인증서 검증 실패 | `ca_file`/`--ca-file`, 테스트 서버만 `verify_ssl: false`/`--insecure` |
| 계획에 `CONFLICT` | 5장 표 참고 | Excel 수정 후 다시 계획 |
| `Conflicts exist; no changes applied` | `--apply` 시 `CONFLICT` 있음 | 계획부터 다시 |
| `FAILED` / `WRITTEN_NOT_VERIFIED` | NETSCOUT 거부 또는 확인 실패 | `results.json`, `last_http_error.txt` 확인 |
| `HTTP 207` | NETSCOUT가 Multi-Status로 응답. 본문에 실패 항목이 없으면 성공으로 보고 다시 조회해 확인함. 실패 항목이 있으면 `HTTP 207 - NETSCOUT: <이유>`로 멈춤 | `results/sync_…/NNNN_CREATE_response.xml`(장비 응답 원문) 확인 |

## 8. 알려진 제한

| 제한 | 내용 | 대신 할 일 |
| ---- | ---- | ---------- |
| 같은 IP·다른 포트 | 도구는 허용(IP·포트가 모두 겹칠 때만 `CONFLICT`). Config API 문서상 SBA 서버 주소는 유일해야 한다고 되어 있어, 장비가 거부할 수 있음 | 처음엔 한 건으로 적용해 확인. 거부되면 `last_http_error.txt` 확인 후 화면에서 등록 |
| WKA 포트 겹침 미검사 | WKA 포트가 기존 앱 포트(예: 80=HTTP)와 겹쳐도 계획은 `CREATE` | 2.3 조건을 사람이 확인. 실제 거부는 적용 때 `FAILED`로 나타남 |
| IP 레벨 SBA (부모 `IP`) | 지원 안 함. 문서 예시상 응답 유형이 `Well Known Apps`로 바뀌어 확인 단계가 어긋날 수 있음 | 필요하면 화면에서 등록 |
| Peer-to-Peer, Multicast | 지원 안 함 | 화면에서 등록 |
| 삭제·값 제거 | 하지 않음 (추가만) | 화면에서 처리 |

## 9. 구성과 테스트

| 파일 | 역할 |
| ---- | ---- |
| `make_registration.py` | Hostname Excel(하나 또는 run 폴더 전체) → 검토 파일(`.xml`). API 호출 없음 |
| `spreadsheet_xml.py` | XML 스프레드시트 2003 쓰기, `.xml`·`.xlsx` 읽기 |
| `netscout_sync.py` | Excel 검사 → 연결 정보 결정 → 계획 → (`--apply`) 적용·확인 |
| `registration_rules.py` | 입력값 검증, 같은 이름 행 합치기, XML 생성 |
| `sync_planner.py` | `CREATE` / `MATCHED` / `ADD_IP` / `ADD_PORT` / `CONFLICT` 판정 |
| `netscout_api.py` | 등록 도구 전용 Config API 클라이언트 |
| `tests/` | 자동 테스트 |

```bash
python3 -m pytest -q tools/registration
python3 -m compileall -q ./tools/registration
```
