# netscout-auto v0.91 Ubuntu 가이드

Ubuntu에서 설치하고 첫 실행까지 하는 방법입니다. 실행 절차 전체는 [운영 가이드](OPERATIONS_GUIDE.md)를 따릅니다.

## 1. 설치

Python 3.12를 기준으로 합니다.

```bash
cd ~/netscout-auto
python3 --version

# 권장: 가상환경
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

인터넷이 안 되는 폐쇄망이면 `pip install`을 생략해도 됩니다. 설치된 패키지가 없으면 `vendor/`에 들어 있는 패키지를 자동으로 씁니다.

## 2. 설정 파일

```bash
cp ./config/config.example.yaml ./config/config.test.yaml
cp ./config/.env.local.example ./config/.env.local
cp ./config/hostname_lookup.example.yaml ./config/hostname_lookup.yaml
chmod 600 ./config/.env.local
nano ./config/config.test.yaml       # NETSCOUT 주소, 인증 방식, SSL
nano ./config/.env.local             # NETSCOUT 계정
nano ./config/hostname_lookup.yaml   # 사내 Hostname 조회 사이트
```

각 파일에 넣는 값은 [운영 가이드 2장](OPERATIONS_GUIDE.md#2-처음-준비)을 참고하십시오. 경로는 Linux 형식(`./config/...`)으로 씁니다.

## 3. 순수 Inventory 준비

직접 등록한 Application을 상세 조회에서 빼기 위한 기준 파일입니다. 아무것도 직접 등록하지 않은 NETSCOUT에서 한 번 뽑아 둡니다.

```bash
python3 -m netscout inventory --config ./config/config.test.yaml --env ./config/.env.local --output-dir ./output --output-file pure_inventory.xlsx
cp ./output/$(date +%Y%m%d)/00_inventory/pure_inventory.xlsx ./pure_xlsx/pure_inventory.xlsx
```

## 4. 확인과 첫 실행

```bash
python3 -m netscout --version
python3 -m pytest -q                 # 선택: 자동 테스트 (네트워크 호출 없음)

CONF="--config ./config/config.test.yaml --env ./config/.env.local"
python3 -m netscout pipeline $CONF --dry-run                                                 # 1) 대상만 확인
python3 -m netscout pipeline $CONF --device "DUMMY_DEVICE" --interface "DUMMY_INTERFACE"     # 2) Interface 하나
python3 -m netscout pipeline $CONF                                                           # 3) 전체
```

조회 결과 확인과 Application 등록은 [운영 가이드 4~5장](OPERATIONS_GUIDE.md#4-결과-확인), 단계별 명령은 [부록 A](OPERATIONS_GUIDE.md#10-부록-a-단계별-명령)를 참고하십시오.

## 5. Ubuntu에서 자주 나는 오류

| 증상 | 조치 |
|---|---|
| `No module named netscout` | `netscout.py`가 있는 폴더에서 실행 |
| `ModuleNotFoundError` | `source .venv/bin/activate` 후 `python -m pip install -r requirements.txt` |
| `Config file not found` | `.\config\...`가 아니라 `./config/...` |
| `Permission denied` | 결과 폴더 권한 확인(`id`, `ls -la`). 프로젝트 전체에 `chmod 777`은 쓰지 않음 |
| Docker 권한 오류 (Hostname Lab) | 현재 사용자의 Docker 권한 확인. `sudo`를 섞어 쓰면 결과 파일 소유자가 달라질 수 있음 |
| 포트 연결 확인 | `nc -vz NETSCOUT_HOST 8443` |

그 밖의 오류는 [운영 가이드 8장](OPERATIONS_GUIDE.md#8-오류-대응)을 참고하십시오.
