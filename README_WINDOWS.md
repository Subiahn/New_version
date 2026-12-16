# netscout-auto v0.91 Windows 가이드

Windows PowerShell에서 설치하고 첫 실행까지 하는 방법입니다. 실행 절차 전체는 [운영 가이드](OPERATIONS_GUIDE.md)를 따릅니다. 운영 가이드의 예시는 bash 형식이므로 아래 4장의 변환 규칙을 적용하십시오.

## 1. 설치

Python 3.12 (x64)를 기준으로 합니다.

```powershell
cd D:\path\to\netscout-auto
python --version
python -m pip install -r requirements.txt
```

인터넷이 안 되는 폐쇄망이면 `pip install`을 생략해도 됩니다. 설치된 패키지가 없으면 `vendor\`에 들어 있는 패키지를 자동으로 씁니다. (`vendor\`의 바이너리 확장은 CPython 3.12 x64용입니다.)

## 2. 설정 파일

```powershell
Copy-Item .\config\config.example.yaml .\config\config.test.yaml
Copy-Item .\config\.env.local.example .\config\.env.local
Copy-Item .\config\hostname_lookup.example.yaml .\config\hostname_lookup.yaml
notepad .\config\config.test.yaml       # NETSCOUT 주소, 인증 방식, SSL
notepad .\config\.env.local             # NETSCOUT 계정
notepad .\config\hostname_lookup.yaml   # 사내 Hostname 조회 사이트
```

각 파일에 넣는 값은 [운영 가이드 2장](OPERATIONS_GUIDE.md#2-처음-준비)을 참고하십시오.

## 3. 순수 Inventory 준비

```powershell
python -m netscout inventory --config .\config\config.test.yaml --env .\config\.env.local --output-dir .\output --output-file pure_inventory.xlsx
Copy-Item ".\output\$(Get-Date -Format yyyyMMdd)\00_inventory\pure_inventory.xlsx" .\pure_xlsx\pure_inventory.xlsx
```

## 4. 운영 가이드의 bash 예시를 PowerShell로 바꾸는 규칙

| bash | PowerShell |
|---|---|
| `python3` | `python` |
| `./config/...` | `.\config\...` |
| `CONF="--config ... --env ..."` | `$CONF = @("--config", ".\config\config.test.yaml", "--env", ".\config\.env.local")` |
| `$CONF` (명령 안에서) | `@CONF` |
| `DAY=$(date +%Y%m%d)` | `$DAY = Get-Date -Format yyyyMMdd` |
| `read -s NETSCOUT_PASSWORD && export NETSCOUT_PASSWORD` | `$env:NETSCOUT_PASSWORD = Read-Host "NETSCOUT password"` |
| 줄 이어쓰기 `\` | 줄 이어쓰기 `` ` `` |

PowerShell은 `$CONF`를 문자열 하나로 넘기기 때문에 배열로 정하고 `@CONF`로 넘겨야 합니다.

## 5. 확인과 첫 실행

```powershell
python -m netscout --version
python -m pytest -q                  # 선택: 자동 테스트 (네트워크 호출 없음)

$CONF = @("--config", ".\config\config.test.yaml", "--env", ".\config\.env.local")
$DAY  = Get-Date -Format yyyyMMdd

python -m netscout pipeline @CONF --dry-run                                                  # 1) 대상만 확인
python -m netscout pipeline @CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE"      # 2) Interface 하나
python -m netscout pipeline @CONF                                                            # 3) 전체
$RUN = (Get-ChildItem .\output\$DAY -Directory -Filter run_* | Sort-Object Name | Select-Object -Last 1).FullName
```

등록 (검토 Excel → 승인본 저장 → 계획 확인 → 승인 후 `--apply`):

```powershell
# ① 검토 파일 만들기 → run 폴더에 registration_review_....xml 생성
python .\tools\registration\make_registration.py --run-dir $RUN
# ② Excel로 열어 Register=Y 등 입력 → .\validation_runs\registration_approved_$DAY.xml 로 다른 이름으로 저장
#    (파일 형식은 "XML 스프레드시트 2003 (*.xml)" 그대로. .xlsx로 저장하면 DRM이 걸려 읽지 못함)
# ③ 계획 확인 (GET만)
python .\tools\registration\netscout_sync.py --input ".\validation_runs\registration_approved_$DAY.xml" @CONF
# ④ 적용 (CONFLICT 없을 때, SYNC 입력)
python .\tools\registration\netscout_sync.py --input ".\validation_runs\registration_approved_$DAY.xml" @CONF --apply
```

조회 결과 확인과 Application 등록은 [운영 가이드 4~5장](OPERATIONS_GUIDE.md#4-결과-확인), 단계별 명령은 [부록 A](OPERATIONS_GUIDE.md#10-부록-a-단계별-명령)를 참고하십시오.

## 6. Windows에서 자주 나는 오류

| 증상 | 조치 |
|---|---|
| `No module named netscout` | `netscout.py`가 있는 폴더에서 실행 |
| `Config file not found` | `.\config\...` 경로 확인 |
| `Permission denied` / 파일 저장 실패 | 결과 Excel이 열려 있으면 닫고 다시 실행 |
| 인자 오류 (`unrecognized arguments`) | `$CONF` 대신 배열 + `@CONF` 사용 |
| 계정 확인 | `Get-Content .\config\.env.local \| Select-String '^NETSCOUT_USERNAME='` (비밀번호 줄은 출력하지 않음) |
| 포트 연결 확인 | `Test-NetConnection NETSCOUT_HOST -Port 8443` |

그 밖의 오류는 [운영 가이드 8장](OPERATIONS_GUIDE.md#8-오류-대응)을 참고하십시오.
