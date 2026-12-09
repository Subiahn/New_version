"""CLI 인자 정규화와 Excel 수식 보호 테스트 (네트워크 호출 없음)."""

from __future__ import annotations

import pytest
from openpyxl import load_workbook

from netscout_automation import __version__
from V8 import v8_cli, v8_core


@pytest.mark.parametrize(
    ("argv", "expected"),
    [
        (["--top", "--config", "c"], ["top", "--config", "c"]),
        (["--debug", "--top", "--config", "c"], ["--debug", "top", "--config", "c"]),
        (["--top", "--config", "c", "--debug"], ["--debug", "top", "--config", "c"]),
        (["inventory", "--config", "c"], ["inventory", "--config", "c"]),
        (["detail", "--application", "X", "--debug"], ["--debug", "detail", "--application", "X"]),
    ],
)
def test_normalize_option_command(argv, expected):
    assert v8_cli.normalize_option_command(argv) == expected


def test_debug_after_subcommand_is_accepted():
    args = v8_cli.build_parser().parse_args(
        v8_cli.normalize_option_command(["detail-targets-yaml", "--top-xlsx", "x.xlsx", "--debug"])
    )
    assert args.debug is True
    assert args.command == "detail-targets-yaml"


def test_version_flag(capsys):
    with pytest.raises(SystemExit):
        v8_cli.build_parser().parse_args(["--version"])
    assert __version__ in capsys.readouterr().out


def test_targets_yaml_has_output_dir_option():
    args = v8_cli.build_parser().parse_args(["targets-yaml", "--config", "c", "--output-dir", "custom"])
    assert args.output_dir == "custom"


def test_write_xlsx_stores_formula_like_values_as_text(tmp_path):
    rows = [{"Hostname": "=HYPERLINK(\"http://evil\",\"x\")", "Port": 443, "Note": "-1"}]
    path = v8_core.write_xlsx(tmp_path / "out.xlsx", [("Sheet", ["Hostname", "Port", "Note"], rows)])
    sheet = load_workbook(path).active
    hostname, port, note = sheet[2]
    assert hostname.data_type == "s"
    assert hostname.value == rows[0]["Hostname"]  # 값은 그대로 유지된다.
    assert port.value == 443 and port.data_type == "n"
    assert note.value == "-1"


def test_env_default_prefers_config_folder(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(v8_cli, "PROJECT_ROOT", tmp_path)
    (tmp_path / ".env.local").write_text("X=1\n", encoding="utf-8")
    # config/.env.local이 없으면 루트의 .env.local을 쓴다 (v0.87 호환)
    assert v8_cli.resolve_env_path(v8_cli.DEFAULT_ENV_PATH) == ".env.local"
    (tmp_path / "config").mkdir()
    (tmp_path / "config" / ".env.local").write_text("X=2\n", encoding="utf-8")
    assert v8_cli.resolve_env_path(v8_cli.DEFAULT_ENV_PATH) == "config/.env.local"
    # 직접 지정한 경로는 그대로 쓴다
    assert v8_cli.resolve_env_path("custom.env") == "custom.env"
