# NETSCOUT Application 등록 도구

Hostname 조회 결과를 보고 NETSCOUT에 Application을 등록하는 독립 도구입니다. `python -m netscout`(조회 전용)과 분리되어 있고, 설정 파일(`config.test.yaml`, `.env.local`)도 읽지 않습니다. 운영 절차 전체는 [운영 가이드 6장](../../OPERATIONS_GUIDE.md#6-application-등록)을 참고하십시오.

## 구성

- `make_registration.py`: Hostname 조회 Excel을 검토용 Registration Excel로 변환합니다. API를 호출하지 않습니다.
- `netscout_sync.py`: 현재 Application을 GET으로 조회해 계획을 만들고, 선택적으로 적용합니다.
- `registration_rules.py`: 입력값 검증과 XML 생성 규칙입니다.
- `sync_planner.py`: `CREATE`, `MATCHED`, `ADD_IP`, `ADD_PORT`, `CONFLICT`를 판정합니다.
- `netscout_api.py`: 등록 도구 전용 Config API 클라이언트입니다.
- `tests/`: 등록 도구 전용 자동 테스트입니다.

## 1. 등록 Excel 만들기

프로젝트 루트에서 실행합니다.

```powershell
python .\tools\registration\make_registration.py `
  --input .\output\YYYYMMDD\05_hostname\TCP_OTHER\hostname_lookup.xlsx `
  --output .\output\YYYYMMDD\05_hostname\TCP_OTHER\registration_review.xlsx
```

- 입력 Excel에서 `IP`, `Port`, `Hostname` 컬럼이 있는 시트를 찾아, Hostname을 찾은 행만 `Registration` 시트로 옮깁니다. 해당 시트가 여러 개면 `--sheet`로 지정합니다.
- 모든 행은 `Register = N`으로 시작하고, Application 이름은 자동으로 만들지 않습니다.
- 선택된 행이 모두 같은 프로토콜이면 `--protocol TCP`(또는 `UDP`)로 미리 채울 수 있습니다.
- 출력 파일이 이미 있으면 덮어쓰지 않고 멈춥니다(사람이 고친 내용 보호).

생성된 Excel에서 등록할 행에 아래 값을 입력합니다.

| 칸 | 입력 값 |
|---|---|
| `Register` | 등록할 행은 `Y` |
| `ApplicationName` | 최대 32자. `` ` ~ ! @ # $ % ^ & * + = \| " ' < > ? `` 문자 불가 |
| `RegistrationType` | `SBA`(서버 IP+Port), `WKA`(Port만), `CHILD`(기존 앱 아래), `URL` |
| `ParentApplication` | SBA/WKA: `TCP`·`UDP`·`SCTP` / CHILD: 기존 앱 / URL: `HTTP`·`HTTPS` |
| `Protocol` | `TCP` 또는 `UDP`. SBA/WKA는 `ParentApplication`과 같아야 함 |
| `IP`, `Port` | 유형별로 아래 표대로 입력 |

| 유형 | `IP` | `Port` | 그 밖에 |
|---|---|---|---|
| `SBA` | 필수 (IP 또는 CIDR) | 필수 (`443`, `8080-8090` 등) | 선택: `ClientAddresses`, `ClientPortRange` |
| `WKA` | 비워 둠 | 필수 (포트 1개) | |
| `CHILD` | 필수 (Host 주소) | 선택 (추가 포트) | |
| `URL` | 선택 (IPv4는 단일 IP만) | 비워 둠 | `URLAddress` 필수 (`ParentApplication`과 같은 scheme, 예: `https://...`), `Description`은 비워 둠 |

같은 `ApplicationName`의 행들은 하나의 Application으로 합쳐집니다.

## 2. 계획만 확인하기

비밀번호는 명령행 인수나 파일에 저장하지 않고 환경변수로 전달합니다.

```powershell
$env:NETSCOUT_PASSWORD = Read-Host "NETSCOUT password"

python .\tools\registration\netscout_sync.py `
  --input .\registration.xlsx `
  --base-url https://test-server.example.com:8443 `
  --username dummy-user `
  --insecure
```

`--apply`가 없으면 GET 조회와 계획 파일 생성만 수행합니다. 사내 CA 파일이 있으면 `--insecure` 대신 `--ca-file .\internal-ca.pem`을 권장합니다. 사용자 이름/비밀번호 인증과 서버 인증서 검증은 서로 다른 기능이므로, 인증서 검증 설정은 별도로 선택해야 합니다.

판정 의미:

- `CREATE`: 같은 이름의 Application이 없어 신규 생성 대상
- `MATCHED`: 이름, IP, 포트 등 관리 대상 값이 이미 일치
- `ADD_IP`: 기존 Application에 새 IP만 합집합으로 추가
- `ADD_PORT`: 기존 Application에 새 포트만 합집합으로 추가
- `CONFLICT`: 아래 중 하나에 해당해 자동 적용하지 않는 항목
  - 다른 Application(NETSCOUT에 이미 있는 것)과 서버/호스트 주소가 겹침
  - 같은 입력 Excel 안의 앞쪽 Application과 서버/호스트 주소가 겹침
  - 신규 Application의 ParentApplication이 NETSCOUT에 없음 (TCP/UDP/SCTP/IP 제외)
  - URL Application의 URL이 다른 Application에서 이미 사용 중이거나 같은 파일에 중복
  - 기존 Application과 유형/부모 등 변경 불가 조건이 불일치

동일한 파일을 다시 계획하면 서버 상태가 이미 같을 때 `MATCHED`가 됩니다. 같은 이름에 IP만 추가된 경우에는 기존 IP를 유지한 채 `ADD_IP`가 계획됩니다.

## 3. 실제 적용하기

계획 결과와 Excel을 검토한 뒤에만 `--apply`를 추가합니다.

```powershell
python .\tools\registration\netscout_sync.py `
  --input .\registration.xlsx `
  --base-url https://test-server.example.com:8443 `
  --username dummy-user `
  --insecure `
  --apply
```

도구가 보여 주는 계획을 확인한 후 `SYNC`를 정확히 입력해야 적용됩니다. 이 도구는 기존 IP/포트 제거와 Application 삭제를 하지 않습니다. `CONFLICT` 항목도 자동 적용하지 않습니다.

ADD_IP/ADD_PORT의 PUT 요청은 변경 필드만 보내지 않고 검토·승인된 desired 필드 전체에 기존 값과 신규 값의 합집합을 반영합니다. 이는 nGeniusONE v6.3.4 장비가 PUT에서 `ApplicationType` 등 식별 필드를 요구하는 동작을 반영한 것입니다.

결과는 `results/sync_날짜_시간/` 아래의 `plan.json`, `results.json`, 요청 XML 파일에 저장됩니다.

적용 중 하나라도 실패하면 그 자리에서 멈춥니다. 이미 적용된 앞쪽 항목은 되돌리지 않으며, `results.json`에 항목별 상태가 남습니다.

- `VERIFIED`: 적용 후 GET으로 확인 완료
- `FAILED`: POST/PUT 요청이 실패함 (서버에 반영되지 않음)
- `WRITTEN_NOT_VERIFIED`: 요청은 성공했지만 재조회 검증이 실패함. NETSCOUT 화면에서 직접 확인 필요
- `NOT_ATTEMPTED`: 앞 항목 실패로 시도하지 않음

## 테스트

```powershell
python -m pytest -q tools\registration
python -m compileall -q .\tools\registration
```
