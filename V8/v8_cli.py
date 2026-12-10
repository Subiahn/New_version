"""NETSCOUT Automation CLI.

V8은 사람이 중간 결과를 확인하면서 다음 실행 대상을 고르는 구조다.
그래서 단일 실행 명령뿐 아니라 YAML 생성/읽기 명령도 CLI에 포함한다.
"""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SRC_ROOT = PROJECT_ROOT / "src"
# 배포 폴더 안에서 직접 실행해도 공통 src 패키지를 찾을 수 있게 한다.
for path in (PROJECT_ROOT, SRC_ROOT):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))
# V8/v8_cli.py를 직접 실행해도 폐쇄망용 vendor 패키지를 찾게 한다(설치된 패키지 우선).
VENDOR_ROOT = PROJECT_ROOT / "vendor"
if VENDOR_ROOT.exists() and str(VENDOR_ROOT) not in sys.path:
    sys.path.append(str(VENDOR_ROOT))

from netscout_automation import __version__
from netscout_automation.config import ConfigError, load_settings

try:
    from .v8_core import (
        V81Error,
        append_run_summary,
        build_time_def,
        collect_inventory,
        export_inventory_xlsx,
        run_detail_from_targets_yaml,
        run_detail_targets_yaml,
        run_step1,
        run_step2_for_time_def,
        run_step3_for_time_def,
        run_targets_yaml,
        run_top_from_targets_yaml,
        stage_output_dir,
        staged_output_path,
    )
    from .pipeline import PipelineOptions, run_pipeline
    from .tool_loader import load_tool_module
except ImportError:
    # 패키지로 실행 중이면(python netscout.py ...) 진짜 원인을 그대로 보여준다.
    # 예전에는 여기서 아래 import로 넘어가면서 원인이 'No module named pipeline'으로 가려졌다.
    if __package__:
        raise
    from v8_core import (
        V81Error,
        append_run_summary,
        build_time_def,
        collect_inventory,
        export_inventory_xlsx,
        run_detail_from_targets_yaml,
        run_detail_targets_yaml,
        run_step1,
        run_step2_for_time_def,
        run_step3_for_time_def,
        run_targets_yaml,
        run_top_from_targets_yaml,
        stage_output_dir,
        staged_output_path,
    )
    from pipeline import PipelineOptions, run_pipeline
    from tool_loader import load_tool_module
    from v8_core import (
        V81Error,
        append_run_summary,
        build_time_def,
        collect_inventory,
        export_inventory_xlsx,
        run_detail_from_targets_yaml,
        run_detail_targets_yaml,
        run_step1,
        run_step2_for_time_def,
        run_step3_for_time_def,
        run_targets_yaml,
        run_top_from_targets_yaml,
        stage_output_dir,
        staged_output_path,
    )

logger = logging.getLogger(__name__)

VERSION_LABEL = f"v{__version__}"
DEFAULT_ENV_PATH = "config/.env.local"
LEGACY_ENV_PATH = ".env.local"

DEFAULT_TARGETS_YAML = str(Path("config") / "targets.yaml")
DEFAULT_DETAIL_TARGETS_YAML = str(Path("config") / "detail_targets.yaml")


def configure_logging(debug: bool = False) -> None:
    logging.basicConfig(level=logging.DEBUG if debug else logging.INFO, format="%(asctime)s %(levelname)s %(name)s - %(message)s")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=f"NETSCOUT Automation {VERSION_LABEL}. Inventory / TopN / Detail / Postprocess.")
    parser.add_argument("--version", action="version", version=f"netscout-auto {VERSION_LABEL}")
    # 기존 작업 습관에 맞춰 `--top` 같은 플래그형 alias와 `top` 서브커맨드를 모두 지원한다.
    parser.add_argument("--debug", action="store_true", help="DEBUG 로그를 출력한다.")
    parser.add_argument("--inventory", action="store_true", help="Application / Device / Interface 전체 목록을 조회한다.")
    parser.add_argument("--top", action="store_true", help="Device / Interface 기준 Application Bit Rate Top N을 조회한다.")
    parser.add_argument("--detail", action="store_true", help="선택 Application의 Source/Destination IP / Port 상세를 조회한다.")
    parser.add_argument("--targets-yaml", action="store_true", help="Batch 실행 전에 사람이 편집할 Device / Interface 대상 YAML을 생성한다.")
    parser.add_argument("--run-targets", action="store_true", help="편집된 targets YAML을 읽어 enabled 대상의 Top N을 실행한다.")
    parser.add_argument("--detail-targets-yaml", action="store_true", help="Top N Excel을 읽어 Detail 실행 대상 YAML을 생성한다.")
    parser.add_argument("--run-detail-targets", action="store_true", help="편집된 Detail targets YAML을 읽어 enabled 대상의 Detail을 실행한다.")
    parser.add_argument("--postprocess", action="store_true", help="Run postprocess by application.")
    parser.add_argument("--extract-candidates", action="store_true", help="Extract IP/Port candidates from one Detail folder.")
    parser.add_argument("--hostname-lookup", action="store_true", help="Run hostname lookup from candidate YAML.")
    parser.add_argument("--compare-inventory-apps", action="store_true", help="Compare pure/current Inventory and create manual app whitelist.")
    parser.add_argument("--filter-detail-targets", action="store_true", help="Disable manually registered apps in Detail targets YAML.")
    parser.add_argument("--pipeline", action="store_true", help="Inventory부터 Top / Detail / 후보 / Hostname Excel까지 한 번에 실행한다.")
    subparsers = parser.add_subparsers(dest="command", required=True)

    inventory = subparsers.add_parser("list", aliases=["inventory"], help="Application / Device / Interface 목록 Excel 생성")
    add_common(inventory)
    add_output(inventory)

    step1 = subparsers.add_parser("step1-list", help="STEP 1. NETSCOUT 현황 Application / Device / Interface 조회")
    add_common(step1)
    add_output(step1)

    step2 = subparsers.add_parser("step2-top", help="STEP 2. Device / Interface 기준 Application Bit Rate Top N 조회")
    add_common(step2)
    add_output(step2)
    step2.add_argument("--device", required=True, help="필수. Device Name.")
    step2.add_argument("--interface", required=True, help="필수. Interface Name 또는 Interface Number. 예: DUMMY_INTERFACE, 3")
    step2.add_argument("--duration", help="선택. NETSCOUT duration. 예: LAST_HOUR, LAST_24_HOURS, LAST_7_DAYS")
    step2.add_argument("--start-time", help="선택. 절대 시작 시간. 예: 2026-08-24_00:00:00")
    step2.add_argument("--end-time", help="선택. 절대 종료 시간. 예: 2026-08-31_00:00:00")
    step2.add_argument("--resolution", default="NO_RESOLUTION", help="선택. TimeDef resolution. 기본값 NO_RESOLUTION")
    step2.add_argument("--top-n", type=int, default=50, help="선택. Bit Rate 기준 Top N. 기본값 50.")

    top = subparsers.add_parser("top", help="Device / Interface 기준 Application Bit Rate Top N 조회")
    add_common(top)
    add_output(top)
    top.add_argument("--device", required=True, help="필수. Device Name.")
    top.add_argument("--interface", required=True, help="필수. Interface Name 또는 Interface Number. 예: DUMMY_INTERFACE, 3")
    top.add_argument("--duration", help="선택. NETSCOUT duration. 예: LAST_HOUR, LAST_24_HOURS, LAST_7_DAYS")
    top.add_argument("--start-time", help="선택. 절대 시작 시간. 예: 2026-08-24_00:00:00")
    top.add_argument("--end-time", help="선택. 절대 종료 시간. 예: 2026-08-31_00:00:00")
    top.add_argument("--resolution", default="NO_RESOLUTION", help="선택. TimeDef resolution. 기본값 NO_RESOLUTION")
    top.add_argument("--top-n", type=int, default=50, help="선택. Bit Rate 기준 Top N. 기본값 50.")

    step3 = subparsers.add_parser("step3-detail", help="STEP 3. 선택 Application 상세 IP / Port 조회")
    add_common(step3)
    add_output(step3)
    step3.add_argument("--device", required=True, help="필수. Device Name.")
    step3.add_argument("--interface", required=True, help="필수. Interface Name 또는 Interface Number. 예: DUMMY_INTERFACE, 3")
    step3.add_argument("--application", required=True, help="필수. Application Name. 예: BING, TCP_OTHER")
    step3.add_argument("--duration", help="선택. NETSCOUT duration. 예: LAST_HOUR, LAST_24_HOURS, LAST_7_DAYS")
    step3.add_argument("--start-time", help="선택. 절대 시작 시간. 예: 2026-08-24_00:00:00")
    step3.add_argument("--end-time", help="선택. 절대 종료 시간. 예: 2026-08-31_00:00:00")
    step3.add_argument("--resolution", default="NO_RESOLUTION", help="선택. TimeDef resolution. 기본값 NO_RESOLUTION")
    step3.add_argument("--limit", type=int, default=1000, help="선택. bitRate 내림차순 기준 상세 row 제한. 기본값 1000. 0 이하면 제한하지 않음.")
    step3.add_argument("--dedup-ip", action="store_true", help="선택. limit 적용 후 Source IP / Destination IP 조합 중복을 제거한다.")

    detail = subparsers.add_parser("detail", help="선택 Application 상세 IP / Port 조회")
    add_common(detail)
    add_output(detail)
    detail.add_argument("--device", required=True, help="필수. Device Name.")
    detail.add_argument("--interface", required=True, help="필수. Interface Name 또는 Interface Number. 예: DUMMY_INTERFACE, 3")
    detail.add_argument("--application", required=True, help="필수. Application Name. 예: BING, TCP_OTHER")
    detail.add_argument("--duration", help="선택. NETSCOUT duration. 예: LAST_HOUR, LAST_24_HOURS, LAST_7_DAYS")
    detail.add_argument("--start-time", help="선택. 절대 시작 시간. 예: 2026-08-24_00:00:00")
    detail.add_argument("--end-time", help="선택. 절대 종료 시간. 예: 2026-08-31_00:00:00")
    detail.add_argument("--resolution", default="NO_RESOLUTION", help="선택. TimeDef resolution. 기본값 NO_RESOLUTION")
    detail.add_argument("--limit", type=int, default=1000, help="선택. bitRate 내림차순 기준 상세 row 제한. 기본값 1000. 0 이하면 제한하지 않음.")
    detail.add_argument("--dedup-ip", action="store_true", help="선택. limit 적용 후 Source IP / Destination IP 조합 중복을 제거한다.")

    targets = subparsers.add_parser("targets-yaml", help="Batch 대상 Device / Interface YAML 생성")
    add_common(targets)
    targets.add_argument("--output", default=DEFAULT_TARGETS_YAML, help="선택. 생성할 YAML 파일 경로. 기본값 <output-dir>/YYYYMMDD/02_targets/targets.yaml")
    targets.add_argument("--output-dir", default="output", help="선택. --output을 지정하지 않을 때 사용할 출력 루트. 기본값 output")
    targets.add_argument("--duration", default="LAST_7_DAYS", help="선택. 기본 duration. 기본값 LAST_7_DAYS")
    targets.add_argument("--top-n", type=int, default=50, help="선택. 기본 Top N. 기본값 50")
    targets.add_argument("--run-detail", action="store_true", help="선택. YAML 기본값으로 detail 자동 실행을 켠다.")
    targets.add_argument("--detail-top-n", type=int, default=10, help="선택. detail 대상 Top N 기본값. 기본값 10")
    targets.add_argument("--device-filter", help="선택. Device Name 부분 문자열 필터.")
    targets.add_argument("--interface-filter", help="선택. Interface Name 또는 Interface Number 필터. 예: DUMMY_INTERFACE, 3")

    run_targets = subparsers.add_parser("run-targets", help="targets YAML을 읽어 enabled 대상별 Top N 실행")
    add_common(run_targets)
    run_targets.add_argument("--targets", required=True, help="필수. targets-yaml 명령으로 만든 YAML 파일 경로.")
    run_targets.add_argument("--output-dir", default=".", help="선택. TopN Excel 저장 디렉터리.")
    run_targets.add_argument("--dry-run", action="store_true", help="선택. 실제 API 호출 없이 실행 예정 대상만 출력한다.")

    detail_targets = subparsers.add_parser("detail-targets-yaml", help="Top N Excel을 읽어 Detail 대상 YAML 생성")
    detail_targets.add_argument("--top-xlsx", required=True, help="필수. STEP 2 Top N Excel 파일 경로.")
    detail_targets.add_argument("--output", default=DEFAULT_DETAIL_TARGETS_YAML, help=f"선택. 생성할 Detail targets YAML 파일 경로. 기본값 {DEFAULT_DETAIL_TARGETS_YAML}")
    detail_targets.add_argument("--detail-top-n", type=int, default=50, help="선택. Rank 기준 Detail 대상 개수. 기본값 50.")
    detail_targets.add_argument("--limit", type=int, default=1000, help="선택. 각 Application Detail row 제한. 기본값 1000.")
    detail_targets.add_argument("--dedup-ip", action="store_true", help="선택. Detail 실행 시 Source/Destination IP 조합 중복 제거를 기본값으로 둔다.")

    run_detail_targets = subparsers.add_parser("run-detail-targets", help="Detail targets YAML을 읽어 enabled 대상별 Detail 실행")
    add_common(run_detail_targets)
    run_detail_targets.add_argument("--targets", required=True, help="필수. detail-targets-yaml 명령으로 만든 YAML 파일 경로.")
    run_detail_targets.add_argument("--output-dir", default=".", help="선택. Detail Excel 저장 디렉터리.")
    run_detail_targets.add_argument("--default-duration", default="LAST_7_DAYS", help="선택. YAML target에 duration이 비어 있을 때 사용할 기본 duration.")
    run_detail_targets.add_argument("--dry-run", action="store_true", help="선택. 실제 API 호출 없이 실행 예정 대상만 출력한다.")

    postprocess = subparsers.add_parser("postprocess", help="Postprocess Detail folders into IP/Port candidates")
    postprocess.add_argument("--date-root", required=True, type=Path, help="Required. output/YYYYMMDD date root.")
    postprocess.add_argument("--targets-yaml", type=Path, default=None, help="Optional. detail_targets.yaml or detail_targets_filtered.yaml.")
    postprocess.add_argument("--include-disabled", action="store_true", help="Include disabled targets.")
    postprocess.add_argument("--applications", default=None, help="Optional application filter. Example: HTTPS,TCP_OTHER")
    postprocess.add_argument("--dry-run", action="store_true", help="Show planned work without writing files.")
    postprocess.add_argument("--hostname-lookup", action="store_true", help="Run hostname lookup after candidate extraction.")
    postprocess.add_argument("--hostname-config", default="config/hostname_lookup.yaml", type=Path, help="Hostname lookup config YAML.")

    extract = subparsers.add_parser("extract-candidates", help="Extract IP/Port candidates from one Detail folder")
    extract.add_argument("--detail-root", required=True, type=Path, help="Required. Application Detail folder.")
    extract.add_argument("--targets-yaml", type=Path, default=None, help="Optional. detail targets YAML.")
    extract.add_argument("--output", required=True, type=Path, help="Required. candidate XLSX output path.")
    extract.add_argument("--yaml-output", type=Path, default=None, help="Optional. candidate YAML output path.")
    extract.add_argument("--include-disabled", action="store_true", help="Include disabled targets.")
    extract.add_argument("--applications", default=None, help="Optional application filter. Example: HTTPS,TCP_OTHER")

    hostname = subparsers.add_parser("hostname-lookup", help="Run hostname lookup from candidate YAML")
    hostname.add_argument("--input", required=True, type=Path, help="Required. ip_port_candidates.yaml path.")
    hostname.add_argument("--config", default="config/hostname_lookup.yaml", type=Path, help="Hostname lookup config YAML.")
    hostname.add_argument("--output", type=Path, help="Optional output XLSX path.")

    compare = subparsers.add_parser("compare-inventory-apps", help="Compare pure/current Inventory and create manual app whitelist")
    compare.add_argument("--pure-inventory", required=True, type=Path, help="Required. pure Inventory Excel path.")
    compare.add_argument("--current-inventory", required=True, type=Path, help="Required. current Inventory Excel path.")
    compare.add_argument("--output", required=True, type=Path, help="Required. CSV output path.")
    compare.add_argument("--yaml-output", type=Path, default=None, help="Optional. manual_registered_apps.yaml output path.")
    compare.add_argument("--sheet", default="Application_List", help="Inventory application sheet name.")
    compare.add_argument("--key-column", default="ApplicationTypeCode", help="Compare key column.")

    filter_targets = subparsers.add_parser("filter-detail-targets", help="Disable manually registered apps in Detail targets YAML")
    filter_targets.add_argument("--top-yaml", required=True, type=Path, help="Required. detail_targets.yaml path.")
    filter_targets.add_argument("--manual-apps-yaml", required=True, type=Path, help="Required. manual_registered_apps.yaml path.")
    filter_targets.add_argument("--output", required=True, type=Path, help="Required. filtered detail targets YAML output path.")
    filter_targets.add_argument("--disable-protected", action="store_true", help="Disable OTHER/UNKNOWN protection.")
    filter_targets.add_argument("--dry-run", action="store_true", help="Print stats without writing output.")

    pipeline = subparsers.add_parser(
        "pipeline",
        help="전체 자동 실행: Inventory → Top N → 등록 앱 표시·제외 → Detail(Top N − 수동등록) → Application별 후보·Hostname",
    )
    add_common(pipeline)
    pipeline.add_argument("--output-dir", default="output", help="선택. 출력 루트. 결과는 <output-dir>/YYYYMMDD/run_HHMMSS/ 아래에 저장. 기본값 output")
    pipeline.add_argument("--duration", default="LAST_7_DAYS", help="선택. Top/Detail 조회 기간. 기본값 LAST_7_DAYS")
    pipeline.add_argument("--top-n", type=int, default=50, help="선택. Interface별 Top N. 기본값 50")
    pipeline.add_argument("--detail-top-n", type=int, default=0, help="선택. Top N 중 앞에서 몇 개까지만 Detail 대상으로 볼지. 기본값 0(전부). 수동등록은 항상 제외")
    pipeline.add_argument("--limit", type=int, default=1000, help="선택. Detail 조회 최대 row 수. 기본값 1000")
    pipeline.add_argument("--dedup-ip", action="store_true", help="선택. Detail Excel에 IP 중복 제거 시트를 추가한다.")
    pipeline.add_argument("--device", help="선택. --interface와 함께 지정하면 이 Device의 Interface 하나만 실행한다. (이름, alias, IP)")
    pipeline.add_argument("--interface", help="선택. --device와 함께 지정. Interface 이름, 번호, if번호 중 하나. 여러 개가 맞으면 멈추고 후보를 보여준다.")
    pipeline.add_argument("--pure-inventory", type=Path, help="선택. 순수(초기) Inventory Excel. 기본값: pure_xlsx/ 폴더의 xlsx 1개")
    pipeline.add_argument("--skip-manual-filter", action="store_true", help="선택. 등록 앱 제외 없이 Top N 전체를 Detail 조회한다.")
    pipeline.add_argument("--hostname-config", type=Path, default=Path("config") / "hostname_lookup.yaml", help="선택. 사내 Hostname 조회 사이트 설정. 기본값 config/hostname_lookup.yaml")
    pipeline.add_argument("--skip-hostname", action="store_true", help="선택. Hostname 조회 단계를 건너뛴다.")
    pipeline.add_argument("--dry-run", action="store_true", help="선택. Inventory, 대상 목록, 수동등록 목록만 만들고 Data API/Hostname 조회는 하지 않는다.")

    return parser


def add_common(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--config", required=True, help="필수. YAML config 경로.")
    parser.add_argument(
        "--env",
        default=DEFAULT_ENV_PATH,
        help="선택. 계정 파일 경로. 기본값 config/.env.local (없으면 루트의 .env.local)",
    )


def add_output(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--output-dir", default=".", help="선택. 출력 디렉터리.")
    parser.add_argument("--output-file", help="선택. 출력 파일명.")


def main(argv: list[str] | None = None) -> int:
    argv = normalize_option_command(sys.argv[1:] if argv is None else argv)
    parser = build_parser()
    args = parser.parse_args(argv)
    configure_logging(args.debug)
    try:
        if args.command in {"list", "inventory"}:
            settings = load_settings(args.config, resolve_env_path(args.env))
            inventory = collect_inventory(settings)
            output = staged_output_path(args.output_dir, "00_inventory", args.output_file, "Netscout_Inventory")
            path = export_inventory_xlsx(inventory, output)
            append_run_summary(args.output_dir, f"inventory output={path} rows={len(inventory.applications) + len(inventory.devices) + len(inventory.interfaces)}")
            logger.info("%s inventory completed applications=%s devices=%s interfaces=%s output=%s", VERSION_LABEL, len(inventory.applications), len(inventory.devices), len(inventory.interfaces), path)
            return 0
        if args.command == "step1-list":
            settings = load_settings(args.config, resolve_env_path(args.env))
            result = run_step1(settings, args.output_dir, args.output_file)
            logger.info("STEP 1 completed rows=%s output=%s", result.rows_count, result.output_path)
            return 0
        if args.command in {"step2-top", "top"}:
            settings = load_settings(args.config, resolve_env_path(args.env))
            time_def = build_time_def(args.duration, args.start_time, args.end_time, args.resolution)
            result = run_step2_for_time_def(settings, args.device, args.interface, time_def, args.top_n, args.output_dir, args.output_file)
            logger.info("STEP 2 completed rows=%s output=%s", result.rows_count, result.output_path)
            return 0
        if args.command in {"step3-detail", "detail"}:
            settings = load_settings(args.config, resolve_env_path(args.env))
            time_def = build_time_def(args.duration, args.start_time, args.end_time, args.resolution)
            result = run_step3_for_time_def(
                settings,
                args.device,
                args.interface,
                args.application,
                time_def,
                args.output_dir,
                args.output_file,
                args.limit,
                args.dedup_ip,
            )
            logger.info("STEP 3 completed rows=%s output=%s", result.rows_count, result.output_path)
            return 0
        if args.command == "targets-yaml":
            settings = load_settings(args.config, resolve_env_path(args.env))
            output = args.output
            if output == DEFAULT_TARGETS_YAML:
                output = stage_output_dir(args.output_dir, "02_targets") / "targets.yaml"
            result = run_targets_yaml(
                settings,
                output,
                args.duration,
                args.top_n,
                args.run_detail,
                args.detail_top_n,
                args.device_filter,
                args.interface_filter,
            )
            logger.info("%s targets YAML completed targets=%s output=%s", VERSION_LABEL, result.targets_count, result.output_path)
            return 0
        if args.command == "run-targets":
            settings = load_settings(args.config, resolve_env_path(args.env))
            result = run_top_from_targets_yaml(settings, args.targets, args.output_dir, args.dry_run)
            for row in result.results:
                logger.info(
                    "YAML target status=%s device=%s interface=%s duration=%s top_n=%s output=%s error=%s",
                    row["status"],
                    row["device"],
                    row["interface"],
                    row["duration"],
                    row["top_n"],
                    row["output"],
                    row["error"],
                )
            logger.info(
                "%s run-targets completed planned=%s success=%s failed=%s skipped=%s dry_run=%s",
                VERSION_LABEL,
                result.planned_count,
                result.success_count,
                result.failure_count,
                result.skipped_count,
                args.dry_run,
            )
            return 0 if result.failure_count == 0 else 1
        if args.command == "detail-targets-yaml":
            # STEP 2 Excel만 읽어서 YAML을 만들기 때문에 config/env가 필요 없다.
            output = args.output
            if output == DEFAULT_DETAIL_TARGETS_YAML:
                output = default_detail_targets_output(args.top_xlsx)
            result = run_detail_targets_yaml(args.top_xlsx, output, args.detail_top_n, args.limit, args.dedup_ip)
            logger.info("%s detail targets YAML completed targets=%s output=%s", VERSION_LABEL, result.targets_count, result.output_path)
            return 0
        if args.command == "run-detail-targets":
            settings = load_settings(args.config, resolve_env_path(args.env))
            result = run_detail_from_targets_yaml(settings, args.targets, args.output_dir, args.default_duration, args.dry_run)
            for row in result.results:
                logger.info(
                    "Detail YAML target status=%s rank=%s application=%s bps=%s device=%s interface=%s duration=%s limit=%s output=%s error=%s",
                    row["status"],
                    row["rank"],
                    row["application"],
                    row["bps"],
                    row["device"],
                    row["interface"],
                    row["duration"],
                    row["limit"],
                    row["output"],
                    row["error"],
                )
            logger.info(
                "%s run-detail-targets completed planned=%s success=%s failed=%s skipped=%s dry_run=%s",
                VERSION_LABEL,
                result.planned_count,
                result.success_count,
                result.failure_count,
                result.skipped_count,
                args.dry_run,
            )
            return 0 if result.failure_count == 0 else 1
        if args.command == "postprocess":
            result = run_postprocess_command(args)
            for row in result["results"]:
                logger.info(
                    "postprocess application=%s status=%s output=%s yaml_output=%s candidate_rows=%s unique_ip_ports=%s unknown_port_rows=%s",
                    row.get("application", ""),
                    row.get("status", ""),
                    row.get("output", ""),
                    row.get("yaml_output", ""),
                    row.get("candidate_rows", ""),
                    row.get("unique_ip_ports", ""),
                    row.get("unknown_port_rows", ""),
                )
            logger.info(
                "%s postprocess completed date_root=%s planned=%s skipped=%s hostname_lookup=%s",
                VERSION_LABEL,
                result.get("date_root", ""),
                result.get("planned_count", 0),
                result.get("skipped_count", 0),
                args.hostname_lookup,
            )
            return 0
        if args.command == "extract-candidates":
            module = load_tool_module("extract_ip_port_candidates.py", "netscout_auto_extract_ip_port_candidates_cli")
            xlsx_path, yaml_path, stats = module.extract_ip_port_report(
                args.detail_root,
                args.output,
                targets_yaml=args.targets_yaml,
                yaml_output=args.yaml_output,
                include_disabled=args.include_disabled,
                applications=args.applications,
            )
            logger.info(
                "%s extract-candidates completed output=%s yaml_output=%s candidate_rows=%s unique_ip_ports=%s unknown_port_rows=%s",
                VERSION_LABEL,
                xlsx_path,
                yaml_path or "",
                stats.get("candidate_rows", 0),
                stats.get("unique_ip_ports", 0),
                stats.get("unknown_port_rows", 0),
            )
            return 0
        if args.command == "hostname-lookup":
            output = run_hostname_lookup(args.input, args.config, args.output)
            logger.info("%s hostname-lookup completed output=%s", VERSION_LABEL, output)
            return 0
        if args.command == "compare-inventory-apps":
            module = load_tool_module("compare_inventory_apps.py", "netscout_auto_compare_inventory_apps_cli")
            csv_path, yaml_path, pure_count, current_count, diff_count = module.compare_inventory_apps(
                args.pure_inventory,
                args.current_inventory,
                args.output,
                args.yaml_output,
                args.sheet,
                args.key_column,
            )
            logger.info(
                "%s compare-inventory-apps completed pure_rows=%s current_rows=%s manual_candidate_rows=%s output=%s yaml_output=%s",
                VERSION_LABEL,
                pure_count,
                current_count,
                diff_count,
                csv_path,
                yaml_path or "",
            )
            return 0
        if args.command == "pipeline":
            return run_pipeline_command(args)
        if args.command == "filter-detail-targets":
            module = load_tool_module("filter_top_yaml_by_manual_apps.py", "netscout_auto_filter_top_yaml_cli")
            top_yaml = module.load_yaml(args.top_yaml)
            manual_yaml = module.load_yaml(args.manual_apps_yaml)
            filtered_yaml, stats = module.filter_top_yaml(
                top_yaml,
                manual_yaml,
                protect_undefined=not args.disable_protected,
            )
            output_path = "" if args.dry_run else str(module.save_yaml(filtered_yaml, args.output))
            logger.info(
                "%s filter-detail-targets completed top_targets=%s manual_apps=%s disabled=%s protected=%s already_disabled=%s output=%s",
                VERSION_LABEL,
                stats["top_targets"],
                stats["manual_apps"],
                stats["disabled"],
                stats["protected"],
                stats["already_disabled"],
                output_path,
            )
            return 0
    except (ConfigError, OSError, RuntimeError, ValueError, V81Error) as exc:
        logger.error("%s", exc)
        return 1
    return 1


def normalize_option_command(argv: list[str]) -> list[str]:
    """플래그형 alias를 argparse 서브커맨드 형태로 변환한다.

    예: `--top --config ...` 입력을 내부적으로 `top --config ...`로 바꾼다.
    `--debug`는 어디에 있든 맨 앞으로 옮겨 전역 옵션으로 처리한다.
    """
    option_to_command = {
        "--inventory": "inventory",
        "--top": "top",
        "--detail": "detail",
        "--targets-yaml": "targets-yaml",
        "--run-targets": "run-targets",
        "--detail-targets-yaml": "detail-targets-yaml",
        "--run-detail-targets": "run-detail-targets",
        "--postprocess": "postprocess",
        "--extract-candidates": "extract-candidates",
        "--hostname-lookup": "hostname-lookup",
        "--compare-inventory-apps": "compare-inventory-apps",
        "--filter-detail-targets": "filter-detail-targets",
        "--pipeline": "pipeline",
    }
    subcommands = set(option_to_command.values()) | {"list", "step1-list", "step2-top", "step3-detail"}
    # `--debug`는 위치와 상관없이 받는다. (예: `--top ... --debug`, `--debug --top ...`)
    debug = "--debug" in argv
    normalized = [arg for arg in argv if arg != "--debug"]
    for index, arg in enumerate(normalized):
        if arg in subcommands:
            break
        if arg in option_to_command:
            normalized[index] = option_to_command[arg]
            break
    return (["--debug"] if debug else []) + normalized


def resolve_env_path(env_path: str) -> str:
    """현재 위치 또는 프로젝트 루트 기준으로 env 파일 경로를 찾는다.

    `--env`를 생략하면 `config/.env.local`을 찾고, 없으면 v0.87처럼 루트의 `.env.local`을 찾는다.
    `.env.local` 내용은 이 함수에서 읽지 않는다. 실제 credential 로드는 공통 config loader가 담당한다.
    """
    candidates = [env_path]
    if env_path == DEFAULT_ENV_PATH:
        candidates.append(LEGACY_ENV_PATH)
    for candidate in candidates:
        # Windows에서도 같은 문자열이 되도록 '/' 구분자로 돌려준다. (파일 열기는 두 형식 모두 동작)
        path = Path(candidate)
        if path.exists():
            return path.as_posix()
        project_path = PROJECT_ROOT / candidate
        if project_path.exists():
            return project_path.as_posix()
    return env_path


def default_detail_targets_output(top_xlsx: str) -> Path:
    """Top Excel 경로를 기준으로 `02_targets/detail_targets.yaml` 기본 경로를 만든다."""
    top_path = Path(top_xlsx)
    if top_path.parent.name == "01_top":
        return top_path.parent.parent / "02_targets" / "detail_targets.yaml"
    return stage_output_dir("output", "02_targets") / "detail_targets.yaml"


def run_pipeline_command(args: argparse.Namespace) -> int:
    """pipeline을 실행하고 단계별 결과를 로그로 요약한다."""
    settings = load_settings(args.config, resolve_env_path(args.env))
    options = PipelineOptions(
        output_dir=Path(args.output_dir),
        duration=args.duration,
        top_n=args.top_n,
        detail_top_n=args.detail_top_n,
        limit=args.limit,
        dedup_ip=args.dedup_ip,
        device=args.device,
        interface=args.interface,
        pure_inventory=args.pure_inventory,
        skip_manual_filter=args.skip_manual_filter,
        hostname_config=args.hostname_config,
        skip_hostname=args.skip_hostname,
        dry_run=args.dry_run,
    )
    result = run_pipeline(settings, options)
    logger.info(
        "%s pipeline completed interfaces=%s top_ok=%s top_failed=%s manual_registered_apps=%s "
        "top_rows=%s excluded_manual=%s detail_queried=%s detail_ok=%s detail_failed=%s "
        "hostname_found=%s/%s dry_run=%s",
        VERSION_LABEL,
        result.targets_count,
        result.top_success,
        result.top_failed,
        result.manual_apps_count,
        result.top_rows,
        result.detail_excluded_manual,
        result.detail_targets_count,
        result.detail_success,
        result.detail_failed,
        result.hostname_found,
        result.hostname_unique_ips,
        result.dry_run,
    )
    for row in result.hostname_outputs:
        logger.info("pipeline hostname output application=%s status=%s output=%s", row.get("application"), row.get("status"), row.get("output", ""))
    for failure in result.failures:
        logger.warning("pipeline failure stage=%s target=%s error=%s", failure["stage"], failure["target"], failure["error"])
    logger.info("pipeline run_root=%s summary=%s", result.run_root, result.summary_path)
    return 0 if result.failure_count == 0 else 1


def run_postprocess_command(args: argparse.Namespace) -> dict[str, Any]:
    """Run postprocess and optionally continue with hostname lookup."""
    post_module = load_tool_module("postprocess_by_app.py", "netscout_auto_postprocess_by_app_cli")
    result = post_module.run_postprocess_by_app(
        args.date_root,
        targets_yaml=args.targets_yaml,
        include_disabled=args.include_disabled,
        applications=args.applications,
        dry_run=args.dry_run,
    )
    if args.hostname_lookup and not args.dry_run:
        for row in result["results"]:
            yaml_output = row.get("yaml_output")
            if row.get("status") != "success" or not yaml_output:
                continue
            hostname_output = run_hostname_lookup(Path(yaml_output), args.hostname_config, None)
            row["hostname_output"] = str(hostname_output)
    return result


def run_hostname_lookup(input_path: Path, config_path: Path, output_path: Path | None) -> Path:
    """Run hostname lookup from candidate YAML."""
    module = load_tool_module("lookup_hostnames.py", "netscout_auto_lookup_hostnames_cli")
    candidates = module.load_candidates(input_path)
    config = module.load_config(config_path)
    if not candidates:
        raise RuntimeError(f"No valid IP candidates: {input_path}")
    unique_ips = list(dict.fromkeys(row["IP"] for row in candidates))
    lookup_cache = {}
    for index, ip in enumerate(unique_ips, 1):
        logger.info("hostname lookup ip=%s/%s value=%s", index, len(unique_ips), ip)
        lookup_cache[ip] = module.lookup_one_ip(ip, config)
    output = output_path or module.default_output_path(input_path)
    module.write_excel(candidates, lookup_cache, output)
    return output


if __name__ == "__main__":
    raise SystemExit(main())


