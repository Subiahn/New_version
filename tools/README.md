# tools 가이드

`tools/`의 스크립트는 `python -m netscout`의 일부 명령이 내부에서 그대로 사용합니다. 보통은 CLI 명령으로 실행하면 되고, 이 문서는 스크립트를 직접 실행하거나 입출력 형식을 확인할 때 참고합니다. 운영 절차는 [운영 가이드](../OPERATIONS_GUIDE.md)를 따릅니다.

모든 예시는 프로젝트 루트(`netscout.py`가 있는 폴더)에서 실행합니다. Windows는 `python3` → `python`, `./` → `.\`로 바꿉니다.

| 스크립트 | 같은 CLI 명령 | 외부 호출 | 하는 일 |
|---|---|---|---|
| `compare_inventory_apps.py` | `compare-inventory-apps` | 없음 | 순수/현재 Inventory Excel 비교 → 직접 등록한 Application 목록 |
| `filter_top_yaml_by_manual_apps.py` | `filter-detail-targets` | 없음 | Detail 대상 YAML에서 직접 등록한 Application을 `enabled: false` |
| `extract_ip_port_candidates.py` | `extract-candidates` | 없음 | Detail Excel → IP/Port 후보 Excel/YAML |
| `postprocess_by_app.py` | `postprocess` | 없음 (`--hostname-lookup`은 CLI에서만) | 날짜 폴더의 Application별 후보 일괄 생성 |
| `lookup_hostnames.py` | `hostname-lookup` | 사내 Hostname 조회 사이트 | 후보 YAML의 IP → Hostname Excel |
| `registration/` | (독립 도구) | NETSCOUT (계획: 조회, `--apply`: 등록) | [등록 도구 문서](registration/README.md) |

`YYYYMMDD`는 실행 날짜 폴더입니다. 아래 경로는 단계별 명령의 구조입니다. `pipeline`은 `output/YYYYMMDD/run_HHMMSS/` 아래에 Interface별·Application별 구조로 저장합니다([운영 가이드 3장](../OPERATIONS_GUIDE.md#3-출력-폴더-구조)).

## compare_inventory_apps.py

순수 Inventory(직접 등록한 Application이 없는 상태)와 현재 Inventory의 `Application_List` 시트를 비교해, 현재에만 있는 Application을 저장합니다.

```bash
python3 tools/compare_inventory_apps.py \
  --pure-inventory ./pure_xlsx/pure_inventory.xlsx \
  --current-inventory ./output/YYYYMMDD/00_inventory/Netscout_Inventory_YYYYMMDD_HHMMSS.xlsx \
  --output ./output/YYYYMMDD/02_targets/manual_registered_apps.csv \
  --yaml-output ./output/YYYYMMDD/02_targets/manual_registered_apps.yaml
```

| 옵션 | 기본값 | 설명 |
|---|---|---|
| `--pure-inventory`, `--current-inventory` | (필수) | 비교할 Inventory Excel |
| `--output` | (필수) | 결과 CSV |
| `--yaml-output` | 없음 | 결과 YAML (`filter-detail-targets` 입력) |
| `--sheet` | `Application_List` | 비교할 시트 |
| `--key-column` | `ApplicationTypeCode` | 비교 기준 컬럼 (예: `ApplicationShortName`) |

결과 YAML의 각 항목은 `enabled: true`로 만들어집니다. 사람이 `false`로 바꾼 항목은 다음 단계에서 제외하지 않습니다.

```yaml
compare_key: ApplicationTypeCode
manual_registered_applications:
  - enabled: true
    key: MY_APP
    application_short_name: MY_APP
    application_type_code: MY_APP
```

## filter_top_yaml_by_manual_apps.py

`detail-targets-yaml`로 만든 Detail 대상 YAML에서, 직접 등록한 Application과 일치하는 대상을 `enabled: false`로 바꿉니다. `application_type_code`, `key`, `application` 값을 비교합니다.

```bash
python3 tools/filter_top_yaml_by_manual_apps.py \
  --top-yaml ./output/YYYYMMDD/02_targets/detail_targets.yaml \
  --manual-apps-yaml ./output/YYYYMMDD/02_targets/manual_registered_apps.yaml \
  --output ./output/YYYYMMDD/02_targets/detail_targets_filtered.yaml
```

| 옵션 | 설명 |
|---|---|
| `--dry-run` | 파일 없이 통계만 출력 |
| `--disable-protected` | 보호 대상도 제외 대상에 포함 |

보호 대상(기본적으로 제외하지 않음): `TCP_OTHER`, `UDP_OTHER`, `IP_OTHER`, `OTHER`, `UNKNOWN`, `IPV6` 계열.

## extract_ip_port_candidates.py

Detail Excel(하위 폴더 포함)을 읽어 Hostname 조회와 등록 검토에 쓸 IP/Port 후보를 만듭니다.

```bash
python3 tools/extract_ip_port_candidates.py \
  --detail-root ./output/YYYYMMDD/03_detail/HTTPS \
  --output ./output/YYYYMMDD/04_candidates/HTTPS/ip_port_candidates.xlsx \
  --yaml-output ./output/YYYYMMDD/04_candidates/HTTPS/ip_port_candidates.yaml
```

| 옵션 | 설명 |
|---|---|
| `--targets-yaml` | Detail 대상 YAML. 지정하면 `enabled` Application만 처리 |
| `--include-disabled` | `enabled: false` Application도 포함 |
| `--applications` | 처리할 Application (쉼표로 구분) |

출력 Excel 시트:

| 시트 | 내용 |
|---|---|
| `IP_Port_Candidates` | Application / 방향(Source·Destination) / IP / Port별 집계 |
| `Unknown_Port_Rows` | Source Port와 Destination Port가 모두 `0`이어서 확인이 필요한 원본 행 |
| `Unique_IPs` | 중복 제거한 IP 목록 |
| `Unique_IP_Port` | IP+Port 기준 중복 제거 목록 |
| `Run_Summary` | 처리 요약 |

- 출발지와 목적지 IP가 모두 후보에 들어갑니다. Port `0`은 알 수 없는 포트입니다.
- YAML에는 `unique_ip_ports`가 저장됩니다(Hostname 조회 입력).

```yaml
unique_ip_ports:
  - ip: 192.0.2.10
    port: 443
    applications: [HTTPS]
    candidate_count: 3
    total_bitrate: 294.0
```

## postprocess_by_app.py

날짜 폴더의 `03_detail/<APP>/`마다 `extract_ip_port_candidates.py`를 실행해 `04_candidates/<APP>/`에 저장합니다.

```bash
python3 tools/postprocess_by_app.py \
  --date-root ./output/YYYYMMDD \
  --targets-yaml ./output/YYYYMMDD/02_targets/detail_targets_filtered.yaml
```

| 옵션 | 설명 |
|---|---|
| `--targets-yaml` | 지정하면 그 YAML에서 `enabled`인 Application 폴더만 처리 |
| `--include-disabled` | `enabled: false` Application도 포함 |
| `--applications` | 처리할 Application (쉼표로 구분) |
| `--dry-run` | 처리할 Application 목록만 출력 |

후보 생성 후 Hostname 조회까지 이어서 하려면 CLI의 `python3 -m netscout postprocess ... --hostname-lookup --hostname-config ./config/hostname_lookup.yaml`을 씁니다.

## lookup_hostnames.py

후보 YAML의 `unique_ip_ports`(없으면 `unique_ips`)를 읽어, 설정한 사내 조회 사이트에서 IP별 Hostname을 찾습니다. 같은 IP는 Port가 여러 개여도 한 번만 조회합니다.

```bash
python3 tools/lookup_hostnames.py \
  --input ./output/YYYYMMDD/04_candidates/HTTPS/ip_port_candidates.yaml \
  --config ./config/hostname_lookup.yaml
```

| 옵션 | 기본값 | 설명 |
|---|---|---|
| `--input` | `output/ip_port_candidates.yaml` | 후보 YAML |
| `--config` | `config/hostname_lookup.yaml` | 조회 사이트 설정 |
| `--output` | 입력이 `04_candidates/<APP>/` 아래면 `05_hostname/<APP>/hostname_lookup.xlsx`, 아니면 입력 옆 `hostname_lookup_<시각>.xlsx` | 결과 Excel |

설정 (`config/hostname_lookup.example.yaml` 참고):

| 키 | 기본값 | 설명 |
|---|---|---|
| `sites[].name` | `Site` | 결과의 `Site` 칸에 표시 |
| `sites[].type` | (필수) | `table` 또는 `input` |
| `sites[].url` | (필수) | 조회 URL. `<url>?<search_param_name>=<IP>`로 호출 |
| `search_param_name` | `search` | 맨 위 공통값 또는 사이트별 |
| `timeout` | `10` | 초. 맨 위 공통값 또는 사이트별 |
| `verify_ssl` | `true` | 맨 위 공통값 또는 사이트별 |
| `sites[].hostname_index`, `sites[].ip_index` | `0`, `7` | `table` 방식: 각 `<tr>`의 `<td>`를 0부터 센 위치 (모든 `<td>`를 셈) |

- `type: input`은 같은 `<tr>` 안의 `<input name="IP" value=...>`, `<input name="HOSTNAME" value=...>`를 읽습니다.
- 사이트를 위에서부터 차례로 조회하고, 먼저 찾은 결과를 씁니다.
- 조회 IP와 **완전히 같은** IP가 있는 행만 인정합니다(유사 IP는 무시).

결과 Excel: `Hostname_Lookup` 시트(`IP`, `Port`, `Application`, `Found`, `Hostname`, `Site`, `Source URL`, `Error`)와 `Run_Summary` 시트.

실제 사이트에 붙이기 전에 [Hostname Lab](../docker/hostname-lab/README.md)으로 설정을 시험할 수 있습니다.

## 테스트

```bash
python3 -m pytest -q
```

`tests/`(CLI·pipeline·핵심 로직)와 `tools/registration/tests/`(등록 도구)를 실행합니다. 네트워크는 호출하지 않습니다.
