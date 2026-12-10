"""Inventory 조회부터 Hostname Excel까지 한 번에 실행하는 pipeline.

흐름:

    ① Inventory ─▶ ② Top N (Interface별) ─▶ ③ 등록 상태 표시·제외 ─▶ ④ Detail ─▶ ⑤ 후보 + Hostname
                                           (순수 Inventory와 비교)     (Top N − 수동등록)   (Application별)

결과 폴더 (실행마다 새 폴더):

    output/YYYYMMDD/run_HHMMSS/
      inventory.xlsx                    ① 현재 Inventory
      manual_registered_apps.csv/.yaml  ③ 순수 Inventory에 없는(직접 등록한) Application
      targets.yaml                      조회한 Device/Interface 목록
      detail_targets.yaml               ③ Top 행별 등록 상태와 Detail 여부
      <Device>__<Interface>/
        top.xlsx                        ② Top N (+ Registration Status 열)
        detail/<APP>.xlsx               ④ Detail
      _by_app/<APP>/
        candidates.xlsx / .yaml         ⑤ 모든 Interface의 Detail을 합친 IP/Port 후보
        hostname.xlsx                   ⑤ Hostname 조회 결과
      pipeline_summary.yaml             단계별 건수와 실패 목록
      run_summary.txt

수동등록 여부만으로 Detail 대상을 정한다. (TCP_OTHER 같은 기본 Application을 따로 보호하지 않는다.
기본 Application은 순수 Inventory에도 있으므로 수동등록으로 판정되지 않는다.)
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

import yaml
from openpyxl import load_workbook

try:
    from .tool_loader import PROJECT_ROOT, load_tool_module
    from .v8_core import (
        PIPELINE_RUN_PREFIX,
        Inventory,
        V81Error,
        append_run_summary,
        build_detail_targets_yaml_data,
        build_time_def,
        collect_inventory,
        daily_output_dir,
        export_inventory_xlsx,
        read_top_xlsx_rows,
        resolve_single_interface,
        run_step2_for_time_def,
        run_step3_for_time_def,
        safe_filename_part,
        safe_interface_name,
        write_targets_yaml,
    )
except ImportError:  # pragma: no cover - V8 폴더에서 직접 실행할 때
    if __package__:  # 패키지 실행 중이면 진짜 원인을 그대로 보여준다.
        raise
    from tool_loader import PROJECT_ROOT, load_tool_module
    from v8_core import (
        PIPELINE_RUN_PREFIX,
        Inventory,
        V81Error,
        append_run_summary,
        build_detail_targets_yaml_data,
        build_time_def,
        collect_inventory,
        daily_output_dir,
        export_inventory_xlsx,
        read_top_xlsx_rows,
        resolve_single_interface,
        run_step2_for_time_def,
        run_step3_for_time_def,
        safe_filename_part,
        safe_interface_name,
        write_targets_yaml,
    )

from netscout_automation.config import NetscoutSettings

logger = logging.getLogger(__name__)

PURE_INVENTORY_DIR_NAME = "pure_xlsx"
BY_APP_DIR_NAME = "_by_app"
TOP_SHEET = "Application_BPS_TopN"
STATUS_COLUMN = "Registration Status"
STATUS_MANUAL = "수동등록"
STATUS_UNREGISTERED = "미등록"
STATUS_NOT_CHECKED = "확인 안 함"


class PipelineError(V81Error):
    """pipeline을 시작하거나 이어갈 수 없을 때 발생한다."""


@dataclass
class PipelineOptions:
    output_dir: Path = Path("output")
    duration: str = "LAST_7_DAYS"
    top_n: int = 50
    detail_top_n: int = 0
    limit: int = 1000
    dedup_ip: bool = False
    device: str | None = None
    interface: str | None = None
    pure_inventory: Path | None = None
    skip_manual_filter: bool = False
    hostname_config: Path = Path("config") / "hostname_lookup.yaml"
    skip_hostname: bool = False
    dry_run: bool = False


@dataclass
class PipelineResult:
    run_root: Path
    inventory_xlsx: Path | None = None
    manual_apps_yaml: Path | None = None
    manual_apps_count: int = 0
    targets_yaml: Path | None = None
    targets_count: int = 0
    top_success: int = 0
    top_failed: int = 0
    top_rows: int = 0
    detail_targets_yaml: Path | None = None
    detail_excluded_manual: int = 0
    detail_targets_count: int = 0
    detail_success: int = 0
    detail_failed: int = 0
    interface_dirs: list[Path] = field(default_factory=list)
    candidate_outputs: list[dict[str, Any]] = field(default_factory=list)
    hostname_outputs: list[dict[str, Any]] = field(default_factory=list)
    hostname_unique_ips: int = 0
    hostname_found: int = 0
    failures: list[dict[str, str]] = field(default_factory=list)
    summary_path: Path | None = None
    dry_run: bool = False

    @property
    def failure_count(self) -> int:
        return len(self.failures)


# ---------------------------------------------------------------------------
# 사전 점검 (API 호출 전)
# ---------------------------------------------------------------------------


def find_pure_inventory(explicit: Path | None) -> Path:
    """순수 Inventory Excel 경로를 정한다.

    `--pure-inventory`를 주면 그 파일을, 아니면 `pure_xlsx/` 폴더의 xlsx 1개를 사용한다.
    """
    if explicit:
        path = Path(explicit)
        if not path.is_file():
            raise PipelineError(f"순수 Inventory 파일이 없습니다: {path}")
        return path
    # 실행 위치의 pure_xlsx/를 먼저 보고, 거기에 파일이 없을 때만 프로젝트 폴더의 pure_xlsx/를 본다.
    files: list[Path] = []
    for folder in dict.fromkeys([Path(PURE_INVENTORY_DIR_NAME).resolve(), (PROJECT_ROOT / PURE_INVENTORY_DIR_NAME).resolve()]):
        if folder.is_dir():
            files = sorted(p for p in folder.glob("*.xlsx") if not p.name.startswith("~$"))
        if files:
            break
    if len(files) == 1:
        return files[0]
    if not files:
        raise PipelineError(
            "순수 Inventory Excel이 없습니다. 아무것도 등록하지 않은 상태에서 뽑은 Inventory를 "
            f"'{PURE_INVENTORY_DIR_NAME}/' 폴더에 넣거나 --pure-inventory로 지정하십시오. "
            "등록 앱 제외 없이 실행하려면 --skip-manual-filter를 사용합니다."
        )
    raise PipelineError(
        "pure_xlsx 폴더에 Excel이 여러 개 있습니다. --pure-inventory로 하나를 지정하십시오: "
        + ", ".join(str(p) for p in files)
    )


def preflight(options: PipelineOptions) -> tuple[Path | None, dict[str, Any] | None]:
    """API를 호출하기 전에 옵션과 입력 파일을 확인한다. 실패하면 아무 것도 조회하지 않는다."""
    if bool(options.device) != bool(options.interface):
        raise PipelineError("--device와 --interface는 함께 지정해야 합니다. (둘 다 생략하면 전체 Device/Interface)")

    pure_inventory = None if options.skip_manual_filter else find_pure_inventory(options.pure_inventory)
    if pure_inventory is not None:
        compare = load_tool_module("compare_inventory_apps.py", "netscout_auto_compare_inventory_apps_cli")
        rows = compare.read_sheet_rows(pure_inventory, compare.DEFAULT_SHEET)
        if not rows:
            raise PipelineError(f"순수 Inventory의 {compare.DEFAULT_SHEET} 시트가 비어 있습니다: {pure_inventory}")

    hostname_config = None
    if not options.skip_hostname and not options.dry_run:
        path = Path(options.hostname_config)
        if not path.is_file():
            raise PipelineError(
                f"Hostname 조회 설정이 없습니다: {path}. config/hostname_lookup.example.yaml을 복사해 사내 조회 사이트를 설정하거나 "
                "--skip-hostname으로 Hostname 단계를 건너뛰십시오."
            )
        lookup = load_tool_module("lookup_hostnames.py", "netscout_auto_lookup_hostnames_cli")
        hostname_config = lookup.load_config(path)
    return pure_inventory, hostname_config


def new_run_root(output_dir: Path) -> Path:
    """`output/YYYYMMDD/run_HHMMSS` 실행 폴더를 만든다."""
    date_root = daily_output_dir(output_dir)
    stamp = datetime.now().strftime("%H%M%S")
    run_root = date_root / f"{PIPELINE_RUN_PREFIX}{stamp}"
    suffix = 1
    while run_root.exists():
        suffix += 1
        run_root = date_root / f"{PIPELINE_RUN_PREFIX}{stamp}{suffix:02d}"
    run_root.mkdir(parents=True)
    return run_root


# ---------------------------------------------------------------------------
# 대상 / 폴더 이름
# ---------------------------------------------------------------------------


def select_interfaces(inventory: Inventory, options: PipelineOptions) -> list[dict[str, Any]]:
    """조회할 Interface 목록. `--device/--interface`면 정확히 하나, 아니면 조회 가능한 전체."""
    if options.device:
        try:
            return [resolve_single_interface(inventory, options.device, str(options.interface))]
        except V81Error as exc:
            raise PipelineError(str(exc)) from exc
    return [
        item
        for item in inventory.interfaces
        if item.get("deviceName") and item.get("deviceIPAddress") and item.get("interfaceNumber") not in (None, "")
    ]


def unique_folder_names(interfaces: list[dict[str, Any]]) -> list[str]:
    """`<Device>__<Interface>` 폴더 이름. 이름이 겹치면 Interface 번호를 붙인다."""
    names: list[str] = []
    for interface in interfaces:
        name = f"{safe_filename_part(interface.get('deviceName'))}__{safe_interface_name(interface)}"
        if name in names:
            name = f"{name}_{safe_filename_part(interface.get('interfaceNumber'))}"
        names.append(name)
    return names


def targets_yaml_data(interfaces: list[dict[str, Any]], folders: list[str], options: PipelineOptions) -> dict[str, Any]:
    return {
        "version": 1,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "scope": f"{options.device} / {options.interface}" if options.device else "ALL",
        "defaults": {"duration": options.duration, "top_n": options.top_n},
        "targets": [
            {
                "device": item.get("deviceName"),
                "device_ip": item.get("deviceIPAddress"),
                "interface": item.get("interfaceName"),
                "interface_number": item.get("interfaceNumber"),
                "folder": folder,
            }
            for item, folder in zip(interfaces, folders)
        ],
    }


# ---------------------------------------------------------------------------
# ③ 등록 상태
# ---------------------------------------------------------------------------


def build_manual_apps(pure_inventory: Path, current_inventory: Path, run_root: Path) -> tuple[Path, int]:
    compare = load_tool_module("compare_inventory_apps.py", "netscout_auto_compare_inventory_apps_cli")
    _, yaml_path, pure_count, current_count, diff_count = compare.compare_inventory_apps(
        pure_inventory,
        current_inventory,
        run_root / "manual_registered_apps.csv",
        run_root / "manual_registered_apps.yaml",
    )
    logger.info(
        "pipeline manual apps pure_rows=%s current_rows=%s manual_registered=%s output=%s",
        pure_count,
        current_count,
        diff_count,
        yaml_path,
    )
    return Path(yaml_path), diff_count


def _filter_module() -> Any:
    return load_tool_module("filter_top_yaml_by_manual_apps.py", "netscout_auto_filter_top_yaml_cli")


def load_manual_keys(manual_yaml: Path | None) -> set[str] | None:
    """수동등록 Application key 집합. 등록 앱 제외를 쓰지 않으면 None."""
    if manual_yaml is None:
        return None
    module = _filter_module()
    return module.manual_app_keys(module.load_yaml(manual_yaml))


def registration_status(row: dict[str, Any], manual_keys: set[str] | None) -> str:
    if manual_keys is None:
        return STATUS_NOT_CHECKED
    return STATUS_MANUAL if _filter_module().candidate_keys(row) & manual_keys else STATUS_UNREGISTERED


def mark_top_excel(top_xlsx: Path, manual_keys: set[str] | None) -> dict[str, str]:
    """Top Excel의 각 행에 Registration Status 열을 추가하고 {Rank: 상태}를 돌려준다. 행은 지우지 않는다."""
    workbook = load_workbook(top_xlsx)
    sheet = workbook[TOP_SHEET]
    headers = [str(cell.value) if cell.value is not None else "" for cell in sheet[1]]
    column = len(headers) + 1
    sheet.cell(row=1, column=column, value=STATUS_COLUMN)._style = sheet.cell(row=1, column=1)._style
    status_by_rank: dict[str, str] = {}
    for row_cells in sheet.iter_rows(min_row=2):
        row = {headers[i]: cell.value for i, cell in enumerate(row_cells[: len(headers)])}
        if row.get("Application Name") in (None, ""):
            continue
        status = registration_status(row, manual_keys)
        sheet.cell(row=row_cells[0].row, column=column, value=status)
        status_by_rank[str(row.get("Rank"))] = status
    sheet.column_dimensions[sheet.cell(row=1, column=column).column_letter].width = 16
    workbook.save(top_xlsx)
    return status_by_rank


# ---------------------------------------------------------------------------
# ⑤ Application별 후보 + Hostname
# ---------------------------------------------------------------------------


def run_candidates_by_app(run_root: Path, detail_files_by_app: dict[str, list[Path]], result: PipelineResult) -> None:
    extract = load_tool_module("extract_ip_port_candidates.py", "netscout_auto_extract_ip_port_candidates_cli")
    for app, files in sorted(detail_files_by_app.items()):
        app_dir = run_root / BY_APP_DIR_NAME / safe_filename_part(app)
        try:
            xlsx, yaml_path, stats = extract.extract_ip_port_report(
                app_dir,
                app_dir / "candidates.xlsx",
                yaml_output=app_dir / "candidates.yaml",
                detail_files=files,
            )
            result.candidate_outputs.append(
                {
                    "application": app,
                    "status": "success",
                    "detail_files": len(files),
                    "output": str(xlsx),
                    "yaml_output": str(yaml_path),
                    "unique_ip_ports": stats.get("unique_ip_ports"),
                }
            )
        except Exception as exc:  # noqa: BLE001 - 한 Application 실패가 다른 Application을 막지 않게 한다.
            result.failures.append({"stage": "candidates", "target": app, "error": str(exc)})


def run_hostname_by_app(config: dict[str, Any], result: PipelineResult) -> None:
    """Application별 후보 YAML을 조회한다. 같은 IP는 Application이 달라도 한 번만 조회한다."""
    lookup = load_tool_module("lookup_hostnames.py", "netscout_auto_lookup_hostnames_cli")
    cache: dict[str, dict[str, Any]] = {}
    for row in result.candidate_outputs:
        if row.get("status") != "success":
            continue
        app = row["application"]
        try:
            candidates = lookup.load_candidates(Path(row["yaml_output"]))
            if not candidates:
                result.hostname_outputs.append({"application": app, "status": "skipped", "reason": "no IP candidates"})
                continue
            unique_ips = list(dict.fromkeys(item["IP"] for item in candidates))
            new_ips = [ip for ip in unique_ips if ip not in cache]
            for index, ip in enumerate(new_ips, 1):
                logger.info("pipeline hostname application=%s ip=%s/%s value=%s", app, index, len(new_ips), ip)
                cache[ip] = lookup.lookup_one_ip(ip, config)
            output = Path(row["yaml_output"]).parent / "hostname.xlsx"
            lookup.write_excel(candidates, {ip: cache[ip] for ip in unique_ips}, output)
            found = sum(1 for ip in unique_ips if cache[ip]["Found"])
            result.hostname_outputs.append(
                {"application": app, "status": "success", "output": str(output), "ips": len(unique_ips), "found": found}
            )
        except Exception as exc:  # noqa: BLE001
            result.failures.append({"stage": "hostname", "target": app, "error": str(exc)})
    result.hostname_unique_ips = len(cache)
    result.hostname_found = sum(1 for value in cache.values() if value["Found"])


# ---------------------------------------------------------------------------
# 실행
# ---------------------------------------------------------------------------


def run_pipeline(settings: NetscoutSettings, options: PipelineOptions) -> PipelineResult:
    pure_inventory, hostname_config = preflight(options)

    # ① Inventory (전체에서 한 번만 조회)
    inventory = collect_inventory(settings)
    logger.info(
        "pipeline inventory applications=%s devices=%s interfaces=%s",
        len(inventory.applications),
        len(inventory.devices),
        len(inventory.interfaces),
    )

    # 대상 Interface (--device/--interface면 정확히 하나). 고를 수 없으면 실행 폴더를 만들기 전에 멈춘다.
    interfaces = select_interfaces(inventory, options)
    if not interfaces:
        raise PipelineError("조회할 Device/Interface가 없습니다. Inventory의 Interface 목록을 확인하십시오.")
    folders = unique_folder_names(interfaces)

    run_root = new_run_root(Path(options.output_dir))
    result = PipelineResult(run_root=run_root, dry_run=options.dry_run)
    logger.info("pipeline start run_root=%s scope=%s dry_run=%s", run_root, options.device or "ALL", options.dry_run)
    result.inventory_xlsx = export_inventory_xlsx(inventory, run_root / "inventory.xlsx")
    result.targets_count = len(interfaces)
    result.targets_yaml = write_targets_yaml(targets_yaml_data(interfaces, folders, options), run_root / "targets.yaml")

    # ③에 쓸 수동등록 목록 (API 호출 없음)
    if pure_inventory is not None:
        result.manual_apps_yaml, result.manual_apps_count = build_manual_apps(pure_inventory, result.inventory_xlsx, run_root)
    manual_keys = load_manual_keys(result.manual_apps_yaml)

    if options.dry_run:
        logger.info("pipeline dry-run: Data API(Top/Detail)와 Hostname 조회는 실행하지 않습니다.")
        return finish(result)

    time_def = build_time_def(options.duration, None, None, "NO_RESOLUTION")
    all_targets: list[dict[str, Any]] = []
    detail_files_by_app: dict[str, list[Path]] = {}

    for interface, folder in zip(interfaces, folders):
        interface_dir = run_root / folder
        result.interface_dirs.append(interface_dir)
        device_name = str(interface.get("deviceName"))
        interface_number = str(interface.get("interfaceNumber"))
        label = f"{device_name} / {interface.get('interfaceName')} ({interface_number})"

        # ② Top N
        try:
            top = run_step2_for_time_def(
                settings,
                device_name,
                interface_number,
                time_def,
                options.top_n,
                run_root,
                inventory=inventory,
                interface=interface,
                output_path=interface_dir / "top.xlsx",
            )
            result.top_success += 1
        except Exception as exc:  # noqa: BLE001 - 한 Interface 실패가 나머지를 막지 않게 한다.
            result.top_failed += 1
            result.failures.append({"stage": "top", "target": label, "error": str(exc)})
            continue

        # ③ 등록 상태 표시 · 제외: Top Excel에 표시하고, 수동등록 행은 Detail 대상에서 뺀다.
        status_by_rank = mark_top_excel(top.output_path, manual_keys)
        rows = read_top_xlsx_rows(top.output_path)
        result.top_rows += len(rows)
        targets = build_detail_targets_yaml_data(rows, top.output_path, options.detail_top_n, options.limit, options.dedup_ip)["targets"]
        for target in targets:
            target["folder"] = folder
            target["registration_status"] = status_by_rank.get(str(target.get("rank")), STATUS_NOT_CHECKED)
            if target["registration_status"] == STATUS_MANUAL:
                target["enabled"] = False
                target["disabled_reason"] = "manual_registered"
                result.detail_excluded_manual += 1
        all_targets.extend(targets)

        # ④ Detail (Top N − 수동등록)
        for target in targets:
            if target.get("enabled") is False:
                continue
            app = str(target.get("application") or "")
            result.detail_targets_count += 1
            try:
                detail = run_step3_for_time_def(
                    settings,
                    device_name,
                    interface_number,
                    app,
                    time_def,
                    run_root,
                    limit=options.limit,
                    dedup_ip=options.dedup_ip,
                    inventory=inventory,
                    interface=interface,
                    output_path=interface_dir / "detail" / f"{safe_filename_part(app)}.xlsx",
                )
                result.detail_success += 1
                target["detail_output"] = str(detail.output_path)
                detail_files_by_app.setdefault(app, []).append(detail.output_path)
            except Exception as exc:  # noqa: BLE001
                result.detail_failed += 1
                target["detail_error"] = str(exc)
                result.failures.append({"stage": "detail", "target": f"{app} @ {label}", "error": str(exc)})

    result.detail_targets_yaml = write_targets_yaml(
        {
            "version": 1,
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "description": "Top N 행별 등록 상태와 Detail 여부. enabled=false는 수동등록으로 제외된 행.",
            "defaults": {"duration": options.duration, "limit": options.limit, "dedup_ip": options.dedup_ip},
            "targets": all_targets,
        },
        run_root / "detail_targets.yaml",
    )

    # ⑤ Application별 후보 + Hostname (모든 Interface의 같은 Application Detail을 합친다)
    if detail_files_by_app:
        run_candidates_by_app(run_root, detail_files_by_app, result)
    if hostname_config is not None and result.candidate_outputs:
        run_hostname_by_app(hostname_config, result)

    return finish(result)


def finish(result: PipelineResult) -> PipelineResult:
    """실행 요약을 pipeline_summary.yaml과 run_summary.txt에 남긴다."""
    summary = {
        "run_root": str(result.run_root),
        "finished_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "dry_run": result.dry_run,
        "inventory_xlsx": str(result.inventory_xlsx or ""),
        "manual_registered_apps": {"yaml": str(result.manual_apps_yaml or ""), "count": result.manual_apps_count},
        "interfaces": {"targets": result.targets_count, "top_success": result.top_success, "top_failed": result.top_failed},
        "detail": {
            "top_rows": result.top_rows,
            "excluded_manual_registered": result.detail_excluded_manual,
            "queried": result.detail_targets_count,
            "success": result.detail_success,
            "failed": result.detail_failed,
            "targets_yaml": str(result.detail_targets_yaml or ""),
        },
        "by_app": [
            {k: row.get(k) for k in ("application", "status", "detail_files", "output", "unique_ip_ports") if row.get(k) not in (None, "")}
            for row in result.candidate_outputs
        ],
        "hostname": {
            "unique_ips": result.hostname_unique_ips,
            "found": result.hostname_found,
            "outputs": result.hostname_outputs,
        },
        "failures": result.failures,
    }
    result.summary_path = result.run_root / "pipeline_summary.yaml"
    result.summary_path.write_text(yaml.safe_dump(summary, allow_unicode=True, sort_keys=False), encoding="utf-8")
    append_run_summary(
        result.run_root,
        f"pipeline interfaces={result.targets_count} top_ok={result.top_success} top_failed={result.top_failed} "
        f"top_rows={result.top_rows} excluded_manual={result.detail_excluded_manual} "
        f"detail_ok={result.detail_success} detail_failed={result.detail_failed} "
        f"hostname_found={result.hostname_found}/{result.hostname_unique_ips} dry_run={result.dry_run}",
    )
    return result
