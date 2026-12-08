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
