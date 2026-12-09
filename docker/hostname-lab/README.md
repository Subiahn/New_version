# Hostname Lab

사내 Hostname 조회 사이트를 로컬에서 흉내 내는 HTTPS 시험 서버입니다. Hostname 조회 설정과 4단계(`hostname-lookup`)를 실제 사이트에 붙이기 전에 확인할 때 씁니다. NETSCOUT API를 흉내 내지는 않습니다.

## 구성

| 주소 | 응답 방식 | 설정 (`config/hostname_lookup.lab.yaml`) |
|---|---|---|
| `https://127.0.0.1:5000/search?search=<IP>` | HTML 표 (`type: table`, `hostname_index: 0`, `ip_index: 1`) | `lab-site1-table` |
| `https://127.0.0.1:5002/search?search=<IP>` | `<input name="IP">`, `<input name="HOSTNAME">` (`type: input`) | `lab-site2-input` |

자체 서명 인증서를 쓰므로 Lab 설정은 `verify_ssl: false`입니다. 검색 결과에 비슷한 IP도 함께 돌려주어, 정확히 같은 IP만 고르는지 확인할 수 있습니다.

## 실행

```bash
docker compose -f ./docker/hostname-lab/docker-compose.yml up -d --build
```

## 조회 시험

샘플 후보 파일로:

```bash
python3 -m netscout hostname-lookup \
  --input ./docker/hostname-lab/sample_ip_port_candidates.yaml \
  --config ./config/hostname_lookup.lab.yaml \
  --output ./output/hostname_lookup_lab_sample.xlsx
```

샘플 4건 중 3건 `Found=True`, `203.0.113.99` 1건 `Found=False`이면 정상입니다.

| IP | Hostname |
|---|---|
| `192.168.0.10` | `md-feed-gw-01` |
| `10.40.67.1` | `market-data-router-01` |
| `172.16.10.5` | `order-gw-01` |
| `203.0.113.99` | (없음) |

실제 후보 파일로:

```bash
python3 -m netscout hostname-lookup \
  --input ./output/YYYYMMDD/04_candidates/HTTPS/ip_port_candidates.yaml \
  --config ./config/hostname_lookup.lab.yaml \
  --output ./output/hostname_lookup_lab_HTTPS.xlsx
```

Windows PowerShell은 `python3` → `python`, `./` → `.\`, 줄 끝 `\` → `` ` ``로 바꿉니다.

## 종료

```bash
docker compose -f ./docker/hostname-lab/docker-compose.yml down
```
