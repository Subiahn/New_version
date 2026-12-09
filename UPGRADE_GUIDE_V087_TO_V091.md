# v0.87 → v0.91 업그레이드 가이드

v0.87을 쓰던 환경을 v0.91로 옮기는 방법입니다. v0.91에는 v0.90의 변경(등록 도구, 출력 폴더 구조 등)과 v0.91의 변경(`pipeline`, 버그 수정, Oracle 제거)이 모두 들어 있습니다.

## 1. 원칙: 새 폴더에 설치하고 설정만 옮긴다

코드 파일을 골라서 덮어쓰지 마십시오. 수정된 파일들이 새로 추가된 파일(`V8/pipeline.py`, `V8/tool_loader.py`, `src/netscout_automation/http_session.py`)을 불러오기 때문에, 일부만 바꾸면 실행하자마자 import 오류가 납니다.

```text
C:\netscout-automation\
├─ netscout-auto_v0.87\   # 그대로 보존 (되돌리기용)
└─ netscout-auto_v0.91\   # 새로 설치
```

v0.87 코드를 현장에서 직접 고쳐 쓴 부분이 있다면, 새 버전과 따로 비교해서 옮겨야 합니다.

## 2. 백업

```powershell
$old = "C:\netscout-automation\netscout-auto_v0.87"
$backup = "C:\netscout-automation\backup_v087_$(Get-Date -Format yyyyMMdd_HHmmss)"
New-Item -ItemType Directory -Force -Path $backup | Out-Null
Copy-Item "$old\.env.local" "$backup\.env.local" -Force
Copy-Item "$old\config" "$backup\config" -Recurse -Force
Copy-Item "$old\pure_xlsx" "$backup\pure_xlsx" -Recurse -Force -ErrorAction SilentlyContinue
```

`output`이 필요하면 따로 보관합니다. 새 버전의 `output`과 합치지 않습니다.

## 3. 옮길 파일

| v0.87 | v0.91 | 할 일 |
|---|---|---|
| `.env.local` (루트) | `config\.env.local` | 복사. 키(`NETSCOUT_USERNAME`, `NETSCOUT_PASSWORD`) 동일 |
| `config\config.test.yaml` | 같은 위치 | 구조 동일(`netscout`, `api`, `output`). 그대로 쓰거나 새 예시에 값을 옮김 |
| `config\hostname_lookup.yaml` | 같은 위치 | 그대로 복사 (`pipeline`에 필요) |
| `pure_xlsx\pure_inventory.xlsx` | 같은 위치 | 그대로 복사. 폴더에 xlsx를 1개만 둠 |
| `config\targets.yaml`, `config\detail_targets*.yaml`, `config\ip_port_candidates.yaml`, `config\manual_registered_apps.yaml`, `V8\config\targets.yaml` | 옮기지 않음 | 예전 실행 결과물. 새 버전은 `output\YYYYMMDD\02_targets\`에 다시 만듦 |

```powershell
$new = "C:\netscout-automation\netscout-auto_v0.91"
Copy-Item "$old\.env.local" "$new\config\.env.local" -Force
Copy-Item "$old\config\config.test.yaml" "$new\config\config.test.yaml" -Force
Copy-Item "$old\config\hostname_lookup.yaml" "$new\config\hostname_lookup.yaml" -Force
Copy-Item "$old\pure_xlsx\pure_inventory.xlsx" "$new\pure_xlsx\pure_inventory.xlsx" -Force
```

`.env.local`을 루트에 그대로 두어도 `--env`를 생략하면 찾지만, 문서 기준인 `config\.env.local`로 옮기는 것을 권장합니다.

## 4. 달라지는 점

v0.87 → v0.90:

| 구분 | v0.87 | v0.90 이후 |
|---|---|---|
| 계정 파일 위치 | 루트 `.env.local` | `config\.env.local` (v0.91은 루트도 계속 인식) |
| 대상 YAML 위치 | `config\` | `output\YYYYMMDD\02_targets\` |
| Application 등록 | 없음 | `tools\registration\` (계획 확인 → 승인 후 `--apply`) |

v0.90 → v0.91:

| 구분 | v0.90 | v0.91 |
|---|---|---|
| 한 번에 실행 | 없음 | `pipeline` 명령 (1~4단계 자동) |
| Hostname 조회 | HTTP 조회 사이트 + Oracle | HTTP 조회 사이트만 (`config\hostname_lookup.yaml`) |
| 일시 장애 | 바로 실패 | 연결 오류·502/503/504 자동 재시도(3회) |
| `auth_type: nssessionid` | Data API는 항상 Basic | Data API도 설정을 따름 |
| Batch 실행 | 대상마다 Inventory 재조회 | Inventory 한 번만 조회 |
| 패키지 | `vendor` 우선 | 설치된 패키지 우선, 없으면 `vendor` |
| 등록 계획 | 같은 파일 내 IP 중복·부모 없음·URL 중복을 `CREATE`로 통과 | `CONFLICT`로 막음 |

명령 이름(`inventory`, `top`, `detail`, `detail-targets-yaml`, `run-detail-targets` 등)은 그대로입니다. 배치 파일이나 작업 스케줄러는 아래만 바꿉니다.

- 작업 폴더를 v0.91 폴더로 변경
- `--env .\config\.env.local`로 변경
- 결과 파일 경로를 읽는 후속 스크립트가 있으면 단계별 폴더 구조에 맞게 변경
- (선택) 여러 단계를 이어 붙인 배치는 `python -m netscout pipeline --config ... --env ...` 한 줄로 대체 가능. 이때 결과는 `output\YYYYMMDD\run_HHMMSS\` 아래에 Interface별(`<Device>__<Interface>\`)·Application별(`_by_app\<APP>\`)로 생김

## 5. 업그레이드 후 확인

[운영 가이드 7장](OPERATIONS_GUIDE.md#7-검증-순서-새-환경업그레이드-후)의 순서대로 확인합니다.

```powershell
cd C:\netscout-automation\netscout-auto_v0.91
python -m pytest -q                 # 75 passed, 4 subtests passed
python -m compileall -q netscout.py src V8 tools
python -m netscout --version        # netscout-auto v0.91
python -m netscout pipeline --config .\config\config.test.yaml --env .\config\.env.local --dry-run
```

첫 운영 실행은 Inventory, `--dry-run`, 등록 계획 확인(`--apply` 없이)으로 제한합니다.

## 6. 되돌리기

1. v0.91 실행을 멈춥니다.
2. 배치 파일·작업 스케줄러의 작업 폴더를 v0.87로 되돌립니다.
3. 백업한 `.env.local`, `config`, `pure_xlsx`를 그대로 씁니다.

등록 도구는 Application 삭제나 기존 IP/Port 제거를 하지 않으므로, 되돌릴 대상은 코드와 실행 경로뿐입니다. v0.91로 이미 등록한 Application을 지워야 하면 NETSCOUT 화면이나 승인된 운영 절차로 처리합니다.
