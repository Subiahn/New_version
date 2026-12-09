"""v0.91 핵심 수정 사항 회귀 테스트 (네트워크 호출 없음)."""

from __future__ import annotations

import os

import pytest
import yaml

from netscout_automation import auth, config
from netscout_automation.config import NetscoutSettings
from V8 import v8_core


def make_settings(**overrides) -> NetscoutSettings:
    values = dict(
        base_url="https://netscout.example.com",
        auth_type="basic",
        verify_ssl=True,
        timeout=5,
        config_applications_endpoint="/ng1api/ncm/applications",
        data_api_endpoint="/dbonequerydata",
        output_directory="output",
        username="dummy-user",
        password="dummy-pass",
    )
    values.update(overrides)
    return NetscoutSettings(**values)


def make_inventory() -> v8_core.Inventory:
    return v8_core.Inventory(
        applications=[{"application_type_code": "HTTPS", "application_short_name": "HTTPS"}],
        devices=[{"deviceName": "DEV1", "deviceIPAddress": "10.0.0.1"}],
        interfaces=[
            {"deviceName": "DEV1", "deviceIPAddress": "10.0.0.1", "interfaceName": f"if{n}", "interfaceNumber": n}
            for n in (1, 2, 3)
        ],
    )


# ---------------------------------------------------------------------------
# Fix 1: Batch 실행에서 Inventory는 한 번만 수집한다.
# ---------------------------------------------------------------------------


@pytest.fixture
def counted_inventory(monkeypatch):
    calls = {"count": 0}

    def fake_collect(settings):
        calls["count"] += 1
        return make_inventory()

    monkeypatch.setattr(v8_core, "collect_inventory", fake_collect)
    monkeypatch.setattr(v8_core, "fetch_application_traffic_rows_with_xml", lambda *a, **k: [])
    monkeypatch.setattr(v8_core, "fetch_application_traffic_rows_for_time_def", lambda *a, **k: [])
    return calls


def test_run_targets_collects_inventory_once(tmp_path, counted_inventory):
    targets = tmp_path / "targets.yaml"
    targets.write_text(
        yaml.safe_dump(
            {
                "defaults": {"duration": "LAST_HOUR", "top_n": 5},
                "targets": [{"device": "DEV1", "interface": n} for n in (1, 2, 3)]
                + [{"device": "DEV1", "interface": 1, "enabled": False}],
            }
        ),
        encoding="utf-8",
    )
    result = v8_core.run_top_from_targets_yaml(make_settings(), targets, tmp_path / "out")
    assert result.success_count == 3, result.results
    assert result.skipped_count == 1
    assert counted_inventory["count"] == 1


def test_run_detail_targets_collects_inventory_once(tmp_path, counted_inventory):
    targets = tmp_path / "detail_targets.yaml"
    targets.write_text(
        yaml.safe_dump({"targets": [{"device": "DEV1", "interface": n, "application": "HTTPS"} for n in (1, 2, 3)]}),
        encoding="utf-8",
    )
    result = v8_core.run_detail_from_targets_yaml(make_settings(), targets, tmp_path / "out")
    assert result.success_count == 3, result.results
    assert counted_inventory["count"] == 1


def test_dry_run_does_not_collect_inventory(tmp_path, counted_inventory):
    targets = tmp_path / "targets.yaml"
    targets.write_text(yaml.safe_dump({"targets": [{"device": "DEV1", "interface": 1}]}), encoding="utf-8")
    v8_core.run_top_from_targets_yaml(make_settings(), targets, tmp_path / "out", dry_run=True)
    assert counted_inventory["count"] == 0


def test_single_run_still_collects_inventory(tmp_path, counted_inventory):
    v8_core.run_step2(make_settings(), "DEV1", "1", "LAST_HOUR", 5, tmp_path / "out")
    assert counted_inventory["count"] == 1


# ---------------------------------------------------------------------------
# Fix 2: Data API는 data_auth_type 설정을 따른다.
# ---------------------------------------------------------------------------


class FakeResponse:
    status_code = 204
    text = ""


class RecordingSession:
    def __init__(self):
        self.kwargs = None

    def post(self, url, **kwargs):
        self.kwargs = kwargs
        return FakeResponse()


@pytest.mark.parametrize(
    ("data_auth_type", "expect_cookie"),
    [("basic", False), ("nssessionid", True)],
)
def test_data_api_uses_configured_auth(monkeypatch, data_auth_type, expect_cookie):
    session = RecordingSession()
    monkeypatch.setattr(v8_core, "get_session", lambda settings: session)
    settings = make_settings(data_auth_type=data_auth_type, session_token="TOKEN123")
    v8_core.fetch_application_traffic_rows_with_xml(settings, "10.0.0.1", "1", "LAST_HOUR", True, "<x/>")
    if expect_cookie:
        assert session.kwargs["cookies"] == {"NSSESSIONID": "TOKEN123"}
        assert "auth" not in session.kwargs
    else:
        assert session.kwargs["auth"].username == "dummy-user"
        assert "cookies" not in session.kwargs


def test_unsupported_auth_error_names_selected_type():
    with pytest.raises(ValueError, match="weird"):
        auth.auth_kwargs_for_type(make_settings(), "weird")


# ---------------------------------------------------------------------------
# .env 로드: 기본은 기존 환경변수를 덮어쓰지 않는다.
# ---------------------------------------------------------------------------


def test_dotenv_default_does_not_override(tmp_path, monkeypatch):
    monkeypatch.setenv("NETSCOUT_TEST_KEY", "env")
    path = tmp_path / ".env"
    path.write_text("NETSCOUT_TEST_KEY=file\n", encoding="utf-8")
    config.load_dotenv_file(path)
    assert os.environ["NETSCOUT_TEST_KEY"] == "env"
    config.load_dotenv_file(path, override=True)
    assert os.environ["NETSCOUT_TEST_KEY"] == "file"
