"""Inventory 조회부터 Hostname Excel까지 한 번에 실행하는 pipeline.

단계 (결과는 `output/YYYYMMDD/pipeline_HHMMSS/` 아래 단계별 폴더에 저장한다):

    0. Inventory 조회                → 00_inventory/Netscout_Inventory_*.xlsx
    1. 수동 등록 Application 목록     → 02_targets/manual_registered_apps.csv / .yaml
       (순수 Inventory Excel과 방금 조회한 Inventory를 비교)
    2. 전체 Device/Interface 대상 YAML → 02_targets/targets.yaml
    3. Interface별 Top N              → 01_top/*.xlsx
    4. Detail 대상 YAML + 등록 앱 필터 → 02_targets/detail_targets.yaml, detail_targets_filtered.yaml
    5. Detail (IP/Port)               → 03_detail/<APP>/*.xlsx
    6. IP/Port 후보 추출              → 04_candidates/<APP>/ip_port_candidates.xlsx / .yaml
    7. Hostname 조회 (사내 웹 사이트) → 05_hostname/<APP>/hostname_lookup.xlsx

기존 단계별 명령(inventory, run-targets, filter-detail-targets, run-detail-targets,
postprocess, hostname-lookup)과 같은 함수를 사용하므로 결과 파일 형식도 같다.
실행마다 별도 폴더를 쓰기 때문에 같은 날 수동으로 돌린 Detail 결과와 섞이지 않는다.
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

import yaml

try:
    from .tool_loader import PROJECT_ROOT, load_tool_module
    from .v8_core import (
        PIPELINE_RUN_PREFIX,
        V81Error,
        append_run_summary,
        build_detail_targets_yaml_data,
        build_targets_yaml_data,
        collect_inventory,
        daily_output_dir,
        export_inventory_xlsx,
        read_top_xlsx_rows,
        run_detail_from_targets_yaml,
        run_top_from_targets_yaml,
        stage_output_dir,
        staged_output_path,
        write_targets_yaml,
    )
except ImportError:  # pragma: no cover - V8 폴더에서 직접 실행할 때
    from tool_loader import PROJECT_ROOT, load_tool_module
    from v8_core import (
        PIPELINE_RUN_PREFIX,
        V81Error,
        append_run_summary,
        build_detail_targets_yaml_data,
        build_targets_yaml_data,
        collect_inventory,
        daily_output_dir,
        export_inventory_xlsx,
        read_top_xlsx_rows,
        run_detail_from_targets_yaml,
        run_top_from_targets_yaml,
        stage_output_dir,
        staged_output_path,
        write_targets_yaml,
    )

from netscout_automation.config import NetscoutSettings

logger = logging.getLogger(__name__)

PURE_INVENTORY_DIR_NAME = "pure_xlsx"


class PipelineError(V81Error):
    """pipeline을 시작하거나 이어갈 수 없을 때 발생한다."""


@dataclass
class PipelineOptions:
    output_dir: Path = Path("output")
    duration: str = "LAST_7_DAYS"
    top_n: int = 50
    detail_top_n: int = 50
    limit: int = 1000
    dedup_ip: bool = False
    device_filter: str | None = None
    interface_filter: str | None = None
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
    detail_targets_yaml: Path | None = None
    detail_targets_filtered_yaml: Path | None = None
    detail_targets_count: int = 0
    detail_disabled_by_manual_filter: int = 0
    detail_success: int = 0
    detail_failed: int = 0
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
            "등록 앱 필터 없이 실행하려면 --skip-manual-filter를 사용합니다."
        )
    raise PipelineError(
        "pure_xlsx 폴더에 Excel이 여러 개 있습니다. --pure-inventory로 하나를 지정하십시오: "
        + ", ".join(str(p) for p in files)
    )


def preflight(options: PipelineOptions) -> tuple[Path | None, dict[str, Any] | None]:
    """API를 호출하기 전에 입력 파일을 확인한다. 실패하면 아무 것도 조회하지 않는다."""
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
    """`output/YYYYMMDD/pipeline_HHMMSS` 실행 폴더를 만든다."""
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
# 단계
# ---------------------------------------------------------------------------


def build_manual_apps(pure_inventory: Path, current_inventory: Path, run_root: Path) -> tuple[Path, int]:
    compare = load_tool_module("compare_inventory_apps.py", "netscout_auto_compare_inventory_apps_cli")
    targets_dir = stage_output_dir(run_root, "02_targets")
    _, yaml_path, pure_count, current_count, diff_count = compare.compare_inventory_apps(
        pure_inventory,
        current_inventory,
        targets_dir / "manual_registered_apps.csv",
        targets_dir / "manual_registered_apps.yaml",
    )
    logger.info(
        "pipeline manual apps pure_rows=%s current_rows=%s manual_registered=%s output=%s",
        pure_count,
        current_count,
        diff_count,
        yaml_path,
    )
    return Path(yaml_path), diff_count


def build_detail_targets(top_outputs: list[Path], options: PipelineOptions) -> dict[str, Any]:
    """Interface별 Top Excel을 읽어 Detail 대상 YAML 하나로 합친다."""
    merged: dict[str, Any] | None = None
    for top_xlsx in top_outputs:
        data = build_detail_targets_yaml_data(
            read_top_xlsx_rows(top_xlsx), top_xlsx, options.detail_top_n, options.limit, options.dedup_ip
        )
        if merged is None:
            merged = data
            merged["source_top_xlsx"] = [str(top_xlsx)]
        else:
            merged["source_top_xlsx"].append(str(top_xlsx))
            merged["targets"].extend(data["targets"])
    if merged is None:
        merged = build_detail_targets_yaml_data([], "", options.detail_top_n, options.limit, options.dedup_ip)
        merged["source_top_xlsx"] = []
    merged["defaults"]["duration"] = options.duration
    return merged


def apply_manual_filter(detail_data: dict[str, Any], manual_yaml: Path | None) -> tuple[dict[str, Any], int]:
    if manual_yaml is None:
        return detail_data, 0
    filter_module = load_tool_module("filter_top_yaml_by_manual_apps.py", "netscout_auto_filter_top_yaml_cli")
    filtered, stats = filter_module.filter_top_yaml(detail_data, filter_module.load_yaml(manual_yaml), protect_undefined=True)
    logger.info(
        "pipeline manual filter detail_targets=%s disabled=%s protected=%s",
        stats["top_targets"],
        stats["disabled"],
        stats["protected"],
    )
    return filtered, int(stats["disabled"])


def run_hostname_stage(run_root: Path, candidate_outputs: list[dict[str, Any]], config: dict[str, Any], result: PipelineResult) -> None:
    """Application별 후보 YAML을 조회한다. 같은 IP는 Application이 달라도 한 번만 조회한다."""
    lookup = load_tool_module("lookup_hostnames.py", "netscout_auto_lookup_hostnames_cli")
    cache: dict[str, dict[str, Any]] = {}
    for row in candidate_outputs:
        yaml_output = row.get("yaml_output")
        if row.get("status") != "success" or not yaml_output:
            continue
        app = row.get("application", "")
        candidates = lookup.load_candidates(Path(yaml_output))
        if not candidates:
            result.hostname_outputs.append({"application": app, "status": "skipped", "reason": "no IP candidates"})
            continue
        unique_ips = list(dict.fromkeys(item["IP"] for item in candidates))
        new_ips = [ip for ip in unique_ips if ip not in cache]
        for index, ip in enumerate(new_ips, 1):
            logger.info("pipeline hostname application=%s ip=%s/%s value=%s", app, index, len(new_ips), ip)
            cache[ip] = lookup.lookup_one_ip(ip, config)
        output = lookup.default_output_path(Path(yaml_output))
        lookup.write_excel(candidates, {ip: cache[ip] for ip in unique_ips}, output)
        found = sum(1 for ip in unique_ips if cache[ip]["Found"])
        result.hostname_outputs.append(
            {"application": app, "status": "success", "output": str(output), "ips": len(unique_ips), "found": found}
        )
    result.hostname_unique_ips = len(cache)
    result.hostname_found = sum(1 for value in cache.values() if value["Found"])


def run_pipeline(settings: NetscoutSettings, options: PipelineOptions) -> PipelineResult:
    pure_inventory, hostname_config = preflight(options)
    run_root = new_run_root(Path(options.output_dir))
    result = PipelineResult(run_root=run_root, dry_run=options.dry_run)
    logger.info("pipeline start run_root=%s dry_run=%s", run_root, options.dry_run)

    # 0. Inventory (전체에서 한 번만 조회)
    inventory = collect_inventory(settings)
    result.inventory_xlsx = export_inventory_xlsx(inventory, staged_output_path(run_root, "00_inventory", None, "Netscout_Inventory"))
    logger.info(
        "pipeline inventory applications=%s devices=%s interfaces=%s output=%s",
        len(inventory.applications),
        len(inventory.devices),
        len(inventory.interfaces),
        result.inventory_xlsx,
    )

    # 1. 수동 등록 Application 목록
    if pure_inventory is not None:
        result.manual_apps_yaml, result.manual_apps_count = build_manual_apps(pure_inventory, result.inventory_xlsx, run_root)

    # 2. 전체 Device/Interface 대상
    targets_data = build_targets_yaml_data(
        inventory,
        options.duration,
        options.top_n,
        False,
        options.detail_top_n,
        options.device_filter,
        options.interface_filter,
    )
    result.targets_count = len(targets_data["targets"])
    result.targets_yaml = write_targets_yaml(targets_data, stage_output_dir(run_root, "02_targets") / "targets.yaml")
    if result.targets_count == 0:
        raise PipelineError("조회할 Device/Interface가 없습니다. --device-filter / --interface-filter 값을 확인하십시오.")

    if options.dry_run:
        logger.info("pipeline dry-run: Data API(Top/Detail)와 Hostname 조회는 실행하지 않습니다.")
        return finish(result)

    # 3. Top N
    top = run_top_from_targets_yaml(settings, result.targets_yaml, run_root, inventory=inventory)
    result.top_success, result.top_failed = top.success_count, top.failure_count
    top_outputs = [Path(row["output"]) for row in top.results if row["status"] == "success"]
    for row in top.results:
        if row["status"] == "failed":
            result.failures.append({"stage": "top", "target": f"{row['device']} / {row['interface']}", "error": row["error"]})

    # 4. Detail 대상 + 등록 앱 필터
    detail_data = build_detail_targets(top_outputs, options)
    targets_dir = stage_output_dir(run_root, "02_targets")
    result.detail_targets_yaml = write_targets_yaml(detail_data, targets_dir / "detail_targets.yaml")
    filtered, result.detail_disabled_by_manual_filter = apply_manual_filter(detail_data, result.manual_apps_yaml)
    result.detail_targets_filtered_yaml = write_targets_yaml(filtered, targets_dir / "detail_targets_filtered.yaml")
    result.detail_targets_count = len([t for t in filtered["targets"] if t.get("enabled") is not False])

    # 5. Detail
    if result.detail_targets_count:
        detail = run_detail_from_targets_yaml(
            settings, result.detail_targets_filtered_yaml, run_root, options.duration, inventory=inventory
        )
        result.detail_success, result.detail_failed = detail.success_count, detail.failure_count
        for row in detail.results:
            if row["status"] == "failed":
                result.failures.append(
                    {"stage": "detail", "target": f"{row['application']} @ {row['device']} / {row['interface']}", "error": row["error"]}
                )
    else:
        logger.warning("pipeline: Detail 대상이 없습니다. (Top 결과가 없거나 모두 등록 앱 필터로 제외됨)")

    # 6. IP/Port 후보
    if result.detail_success:
        post = load_tool_module("postprocess_by_app.py", "netscout_auto_postprocess_by_app_cli")
        try:
            result.candidate_outputs = post.run_postprocess_by_app(
                run_root, targets_yaml=result.detail_targets_filtered_yaml
            )["results"]
        except Exception as exc:  # noqa: BLE001 - 후보 단계 실패도 요약에 남기고 끝낸다.
            result.failures.append({"stage": "candidates", "target": str(run_root), "error": str(exc)})

    # 7. Hostname
    if hostname_config is not None and result.candidate_outputs:
        try:
            run_hostname_stage(run_root, result.candidate_outputs, hostname_config, result)
        except Exception as exc:  # noqa: BLE001
            result.failures.append({"stage": "hostname", "target": str(run_root), "error": str(exc)})

    return finish(result)


def finish(result: PipelineResult) -> PipelineResult:
    """실행 요약을 pipeline_summary.yaml과 run_summary.txt에 남긴다."""
    summary = {
        "run_root": str(result.run_root),
        "finished_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "dry_run": result.dry_run,
        "inventory_xlsx": str(result.inventory_xlsx or ""),
        "manual_registered_apps": {"yaml": str(result.manual_apps_yaml or ""), "count": result.manual_apps_count},
        "top": {"targets": result.targets_count, "success": result.top_success, "failed": result.top_failed},
        "detail": {
            "targets_enabled": result.detail_targets_count,
            "disabled_by_manual_filter": result.detail_disabled_by_manual_filter,
            "success": result.detail_success,
            "failed": result.detail_failed,
            "targets_yaml": str(result.detail_targets_filtered_yaml or ""),
        },
        "candidates": [
            {k: row.get(k) for k in ("application", "status", "output", "unique_ip_ports", "reason") if row.get(k) not in (None, "")}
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
        f"pipeline targets={result.targets_count} top_ok={result.top_success} top_failed={result.top_failed} "
        f"detail_ok={result.detail_success} detail_failed={result.detail_failed} "
        f"hostname_found={result.hostname_found}/{result.hostname_unique_ips} dry_run={result.dry_run}",
    )
    return result
