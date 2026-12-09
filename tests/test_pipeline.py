"""pipeline 명령 테스트: 가짜 NETSCOUT/Hostname 서버로 처음부터 끝까지 실행한다."""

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


def test_full_pipeline(workspace, servers):
    tmp_path, settings, hostname_config = workspace
    result = pipeline.run_pipeline(settings, options(hostname_config))

    # Inventory는 한 번만 조회한다: applications + devices + interfaces(Device 2대)
    assert servers.counts["config_get"] == 4
    # 전체 Device/Interface 3개를 Top 조회
    assert result.targets_count == 3 and result.top_success == 3
    assert servers.counts["top_post"] == 3
    # 직접 등록한 MYAPP은 Detail에서 제외된다 (Interface 3개 x 앱 3개 = 9 → 6)
    assert result.manual_apps_count == 1
    assert result.detail_disabled_by_manual_filter == 3
    assert result.detail_success == 6
    assert servers.detail_apps == {"HTTPS": 3, "TCP_OTHER": 3}
    # Hostname: 같은 IP는 Application이 달라도 한 번만 조회
    assert servers.counts["hostname_get"] == result.hostname_unique_ips == 6
    assert result.hostname_found == 2
    assert result.failures == []

    run_root = result.run_root
    assert run_root.parent.name.isdigit() and run_root.name.startswith("pipeline_")
    for stage in ("00_inventory", "01_top", "02_targets", "03_detail", "04_candidates", "05_hostname"):
        assert (run_root / stage).is_dir(), stage
    https = load_workbook(run_root / "05_hostname" / "HTTPS" / "hostname_lookup.xlsx").active
    found = {row[0]: row[4] for row in https.iter_rows(min_row=2, values_only=True)}
    assert found["192.0.2.10"] == "web-01.example.local"
    summary = yaml.safe_load((run_root / "pipeline_summary.yaml").read_text(encoding="utf-8"))
    assert summary["detail"]["disabled_by_manual_filter"] == 3


def test_runs_do_not_mix(workspace, servers):
    _, settings, hostname_config = workspace
    first = pipeline.run_pipeline(settings, options(hostname_config))
    second = pipeline.run_pipeline(settings, options(hostname_config))
    assert first.run_root != second.run_root
    assert len(list((second.run_root / "03_detail" / "HTTPS").glob("*.xlsx"))) == 3


def test_dry_run_calls_no_data_api(workspace, servers):
    _, settings, hostname_config = workspace
    result = pipeline.run_pipeline(settings, options(hostname_config, dry_run=True))
    assert servers.counts["top_post"] == servers.counts["detail_post"] == servers.counts["hostname_get"] == 0
    assert result.targets_count == 3
    assert (result.run_root / "02_targets" / "targets.yaml").is_file()


def test_skip_manual_filter_runs_all_apps(workspace, servers):
    tmp_path, settings, hostname_config = workspace
    for file in (tmp_path / "pure_xlsx").iterdir():
        file.unlink()
    result = pipeline.run_pipeline(settings, options(hostname_config, skip_manual_filter=True, skip_hostname=True))
    assert result.detail_success == 9
    assert servers.counts["hostname_get"] == 0


def test_device_filter(workspace, servers):
    _, settings, hostname_config = workspace
    result = pipeline.run_pipeline(settings, options(hostname_config, device_filter="DEV2", skip_hostname=True))
    assert result.targets_count == 1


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
    code = v8_cli.main(["--pipeline", "--config", "x.yaml", "--hostname-config", str(hostname_config), "--duration", "LAST_HOUR"])
    assert code == 0
    assert list((tmp_path / "output").glob("*/pipeline_*/pipeline_summary.yaml"))


def test_run_root_detection():
    assert v8_core.is_run_root(Path("output/20261209"))
    assert v8_core.is_run_root(Path("output/20261209/pipeline_003721"))
    assert not v8_core.is_run_root(Path("output"))
    assert not v8_core.is_run_root(Path("output/pipeline_notes"))
    assert v8_core.stage_output_dir(Path("output/20261209/pipeline_003721"), "01_top") == Path(
        "output/20261209/pipeline_003721/01_top"
    )


def test_pure_inventory_in_working_dir_wins_over_project(tmp_path, monkeypatch):
    project = tmp_path / "project" / "pure_xlsx"
    project.mkdir(parents=True)
    (project / "project_pure.xlsx").write_bytes(b"x")
    work = tmp_path / "work"
    (work / "pure_xlsx").mkdir(parents=True)
    monkeypatch.chdir(work)
    monkeypatch.setattr(pipeline, "PROJECT_ROOT", tmp_path / "project")
    # 실행 위치에 없으면 프로젝트 폴더의 파일을 쓴다
    assert pipeline.find_pure_inventory(None).name == "project_pure.xlsx"
    # 실행 위치에 있으면 그 파일만 본다 (두 폴더를 합쳐 '여러 개'로 판단하지 않음)
    (work / "pure_xlsx" / "work_pure.xlsx").write_bytes(b"x")
    assert pipeline.find_pure_inventory(None).name == "work_pure.xlsx"
