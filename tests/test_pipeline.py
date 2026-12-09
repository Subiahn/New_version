"""pipeline 테스트: 가짜 NETSCOUT/Hostname 서버로 처음부터 끝까지 실행한다.

가짜 서버 (tests/fake_servers.py):
- Inventory: HTTPS, TCP_OTHER(기본 제공) + MYAPP(직접 등록) / DEV1(if1, if2), DEV2(if1)
- Top: 모든 Interface에서 HTTPS, MYAPP, TCP_OTHER 3행
- Hostname 사이트: 192.0.2.10, 192.0.2.20만 등록
"""

from __future__ import annotations

from pathlib import Path

import pytest
import yaml
from openpyxl import Workbook, load_workbook

from netscout_automation.config import NetscoutSettings
from V8 import pipeline, v8_cli, v8_core

from fake_servers import FakeServers


@pytest.fixture
def servers():
    fake = FakeServers().start()
    yield fake
    fake.stop()


@pytest.fixture
def workspace(tmp_path, monkeypatch, servers):
    monkeypatch.chdir(tmp_path)
    # 운영 폴더의 실제 pure_xlsx/가 테스트에 섞이지 않게 프로젝트 위치도 임시 폴더로 바꾼다.
    monkeypatch.setattr(pipeline, "PROJECT_ROOT", tmp_path / "project")
    pure = tmp_path / "pure_xlsx"
    pure.mkdir()
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Application_List"
    sheet.append(["ApplicationShortName", "ApplicationTypeCode"])
    sheet.append(["HTTPS", "HTTPS"])
    sheet.append(["TCP_OTHER", "TCP_OTHER"])
    workbook.save(pure / "pure_inventory.xlsx")

    hostname_config = tmp_path / "hostname_lookup.yaml"
    hostname_config.write_text(
        yaml.safe_dump(
            {"timeout": 5, "sites": [{"name": "lab", "type": "table", "url": servers.hostname_url, "hostname_index": 0, "ip_index": 1}]}
        ),
        encoding="utf-8",
    )
    settings = NetscoutSettings(
        base_url=servers.netscout_url,
        auth_type="basic",
        verify_ssl=False,
        timeout=5,
        config_applications_endpoint="/ng1api/ncm/applications",
        data_api_endpoint="/dbonequerydata",
        output_directory="output",
        username="u",
        password="p",
    )
    return tmp_path, settings, hostname_config


def options(hostname_config: Path, **overrides) -> pipeline.PipelineOptions:
    values = dict(output_dir=Path("output"), duration="LAST_HOUR", hostname_config=hostname_config)
    values.update(overrides)
    return pipeline.PipelineOptions(**values)


def top_status(path: Path) -> dict[str, str]:
    sheet = load_workbook(path)["Application_BPS_TopN"]
    headers = [cell.value for cell in sheet[1]]
    name, status = headers.index("Application Name"), headers.index("Registration Status")
    return {row[name]: row[status] for row in sheet.iter_rows(min_row=2, values_only=True)}


def test_full_pipeline(workspace, servers):
    _, settings, hostname_config = workspace
    result = pipeline.run_pipeline(settings, options(hostname_config))

    # ① Inventory는 한 번만 조회: applications + devices + interfaces(Device 2대)
    assert servers.counts["config_get"] == 4
    # ② 전체 Interface 3개 Top
    assert result.targets_count == 3 and result.top_success == 3
    assert servers.counts["top_post"] == 3
    # ③ Top 9행 중 수동등록(MYAPP) 3행 제외 → ④ Detail 6건
    assert result.manual_apps_count == 1
    assert result.top_rows == 9
    assert result.detail_excluded_manual == 3
    assert result.detail_targets_count == result.detail_success == 6
    assert servers.detail_apps == {"HTTPS": 3, "TCP_OTHER": 3}
    # ⑤ 같은 IP는 Application이 달라도 한 번만 조회
    assert servers.counts["hostname_get"] == result.hostname_unique_ips == 6
    assert result.hostname_found == 2
    assert result.failures == []

    run = result.run_root
    assert run.parent.name.isdigit() and run.name.startswith("run_")
    for name in ("inventory.xlsx", "manual_registered_apps.yaml", "targets.yaml", "detail_targets.yaml", "pipeline_summary.yaml"):
        assert (run / name).is_file(), name
    assert sorted(p.name for p in run.iterdir() if p.is_dir()) == ["DEV1__if1", "DEV1__if2", "DEV2__if1", "_by_app"]

    # Interface 폴더: top.xlsx(등록 상태 표시, 행은 지우지 않음) + detail/<APP>.xlsx(수동등록 제외)
    iface = run / "DEV1__if1"
    assert top_status(iface / "top.xlsx") == {"HTTPS": "미등록", "MYAPP": "수동등록", "TCP_OTHER": "미등록"}
    assert sorted(p.name for p in (iface / "detail").iterdir()) == ["HTTPS.xlsx", "TCP_OTHER.xlsx"]

    # _by_app: 모든 Interface의 같은 Application Detail을 합친 후보와 Hostname
    https = run / "_by_app" / "HTTPS"
    assert sorted(p.name for p in https.iterdir()) == ["candidates.xlsx", "candidates.yaml", "hostname.xlsx"]
    assert not (run / "_by_app" / "MYAPP").exists()
    by_app = {row["application"]: row for row in result.candidate_outputs}
    assert by_app["HTTPS"]["detail_files"] == 3
    found = {row[0]: row[4] for row in load_workbook(https / "hostname.xlsx").active.iter_rows(min_row=2, values_only=True)}
    assert found["192.0.2.10"] == "web-01.example.local"

    targets = yaml.safe_load((run / "detail_targets.yaml").read_text(encoding="utf-8"))["targets"]
    excluded = [t for t in targets if t["enabled"] is False]
    assert {t["application"] for t in excluded} == {"MYAPP"}
    assert all(t["disabled_reason"] == "manual_registered" for t in excluded)
    summary = yaml.safe_load((run / "pipeline_summary.yaml").read_text(encoding="utf-8"))
    assert summary["detail"]["excluded_manual_registered"] == 3


def test_single_interface(workspace, servers):
    _, settings, hostname_config = workspace
    result = pipeline.run_pipeline(settings, options(hostname_config, device="DEV1", interface="if2"))
    assert result.targets_count == 1
    assert servers.counts["top_post"] == 1
    assert result.detail_success == 2
    assert sorted(p.name for p in result.run_root.iterdir() if p.is_dir()) == ["DEV1__if2", "_by_app"]
    scope = yaml.safe_load((result.run_root / "targets.yaml").read_text(encoding="utf-8"))["scope"]
    assert scope == "DEV1 / if2"


def test_single_interface_by_number_and_device_ip(workspace, servers):
    _, settings, hostname_config = workspace
    result = pipeline.run_pipeline(settings, options(hostname_config, device="10.0.0.2", interface="1", skip_hostname=True))
    assert [p.name for p in result.interface_dirs] == ["DEV2__if1"]


def test_unknown_interface_stops_before_data_api(workspace, servers):
    tmp_path, settings, hostname_config = workspace
    with pytest.raises(pipeline.PipelineError, match="Candidates: DEV1 / if1 / 1, DEV1 / if2 / 2"):
        pipeline.run_pipeline(settings, options(hostname_config, device="DEV1", interface="if9"))
    assert servers.counts["top_post"] == servers.counts["detail_post"] == 0
    assert not (tmp_path / "output").exists()  # 실행 폴더를 만들기 전에 멈춘다


def test_device_without_interface_is_rejected_before_any_call(workspace, servers):
    _, settings, hostname_config = workspace
    with pytest.raises(pipeline.PipelineError, match="--device와 --interface는 함께"):
        pipeline.run_pipeline(settings, options(hostname_config, device="DEV1"))
    assert sum(servers.counts.values()) == 0


def test_skip_manual_filter_queries_whole_top(workspace, servers):
    tmp_path, settings, hostname_config = workspace
    for file in (tmp_path / "pure_xlsx").iterdir():
        file.unlink()
    result = pipeline.run_pipeline(settings, options(hostname_config, skip_manual_filter=True, skip_hostname=True))
    assert result.detail_success == 9 and result.detail_excluded_manual == 0
    assert set(top_status(result.run_root / "DEV1__if1" / "top.xlsx").values()) == {"확인 안 함"}
    assert servers.counts["hostname_get"] == 0


def test_detail_top_n_limits_rows_before_exclusion(workspace, servers):
    _, settings, hostname_config = workspace
    result = pipeline.run_pipeline(settings, options(hostname_config, detail_top_n=2, skip_hostname=True))
    # Interface마다 Rank 1~2(HTTPS, MYAPP)만 보고, 그중 MYAPP은 수동등록이라 제외 → HTTPS만 3건
    assert result.detail_excluded_manual == 3
    assert servers.detail_apps == {"HTTPS": 3}


def test_dry_run_calls_no_data_api(workspace, servers):
    _, settings, hostname_config = workspace
    result = pipeline.run_pipeline(settings, options(hostname_config, dry_run=True))
    assert servers.counts["top_post"] == servers.counts["detail_post"] == servers.counts["hostname_get"] == 0
    assert result.targets_count == 3 and result.manual_apps_count == 1
    assert (result.run_root / "targets.yaml").is_file()


def test_runs_do_not_mix(workspace, servers):
    _, settings, hostname_config = workspace
    first = pipeline.run_pipeline(settings, options(hostname_config, skip_hostname=True))
    second = pipeline.run_pipeline(settings, options(hostname_config, skip_hostname=True))
    assert first.run_root != second.run_root
    assert len(list((second.run_root / "DEV1__if1" / "detail").glob("*.xlsx"))) == 2


def test_missing_pure_inventory_fails_before_any_api_call(workspace, servers):
    tmp_path, settings, hostname_config = workspace
    for file in (tmp_path / "pure_xlsx").iterdir():
        file.unlink()
    with pytest.raises(pipeline.PipelineError, match="--skip-manual-filter"):
        pipeline.run_pipeline(settings, options(hostname_config))
    assert sum(servers.counts.values()) == 0


def test_multiple_pure_inventories_need_explicit_choice(workspace, servers):
    tmp_path, settings, hostname_config = workspace
    source = tmp_path / "pure_xlsx" / "pure_inventory.xlsx"
    (tmp_path / "pure_xlsx" / "second.xlsx").write_bytes(source.read_bytes())
    with pytest.raises(pipeline.PipelineError, match="--pure-inventory"):
        pipeline.run_pipeline(settings, options(hostname_config))
    result = pipeline.run_pipeline(settings, options(hostname_config, pure_inventory=source, skip_hostname=True))
    assert result.manual_apps_count == 1


def test_missing_hostname_config_fails_before_any_api_call(workspace, servers):
    _, settings, _ = workspace
    with pytest.raises(pipeline.PipelineError, match="--skip-hostname"):
        pipeline.run_pipeline(settings, options(Path("nope.yaml")))
    assert sum(servers.counts.values()) == 0


def test_cli_pipeline_command(workspace, servers, monkeypatch):
    tmp_path, settings, hostname_config = workspace
    monkeypatch.setattr(v8_cli, "load_settings", lambda *args, **kwargs: settings)
    code = v8_cli.main(
        ["--pipeline", "--config", "x.yaml", "--hostname-config", str(hostname_config), "--duration", "LAST_HOUR",
         "--device", "DEV1", "--interface", "if1"]
    )
    assert code == 0
    assert list((tmp_path / "output").glob("*/run_*/DEV1__if1/top.xlsx"))


def test_run_root_detection():
    assert v8_core.is_run_root(Path("output/20261209"))
    assert v8_core.is_run_root(Path("output/20261209/run_174500"))
    assert v8_core.is_run_root(Path("output/20261209/pipeline_003721"))
    assert not v8_core.is_run_root(Path("output"))
    assert not v8_core.is_run_root(Path("output/run_notes"))


def test_pure_inventory_in_working_dir_wins_over_project(tmp_path, monkeypatch):
    project = tmp_path / "project" / "pure_xlsx"
    project.mkdir(parents=True)
    (project / "project_pure.xlsx").write_bytes(b"x")
    work = tmp_path / "work"
    (work / "pure_xlsx").mkdir(parents=True)
    monkeypatch.chdir(work)
    monkeypatch.setattr(pipeline, "PROJECT_ROOT", tmp_path / "project")
    assert pipeline.find_pure_inventory(None).name == "project_pure.xlsx"
    (work / "pure_xlsx" / "work_pure.xlsx").write_bytes(b"x")
    assert pipeline.find_pure_inventory(None).name == "work_pure.xlsx"


def test_resolve_single_interface_rejects_ambiguous():
    inventory = v8_core.Inventory(
        applications=[],
        devices=[{"deviceName": "DEV1", "deviceIPAddress": "10.0.0.1"}],
        interfaces=[
            {"deviceName": "DEV1", "deviceIPAddress": "10.0.0.1", "interfaceName": "uplink", "interfaceNumber": "1"},
            {"deviceName": "DEV1", "deviceIPAddress": "10.0.0.1", "interfaceName": "uplink", "interfaceNumber": "2"},
        ],
    )
    with pytest.raises(v8_core.V81Error, match="More than one interface"):
        v8_core.resolve_single_interface(inventory, "DEV1", "uplink")
    assert v8_core.resolve_single_interface(inventory, "DEV1", "2")["interfaceNumber"] == "2"
