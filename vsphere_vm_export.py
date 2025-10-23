#!/usr/bin/env python3
"""Export VMware vSphere virtual machine details and performance metrics to Excel.

The script collects inventory information (name, IPs, vCPU, memory, storage, creation
 time) and the last 30 days of CPU, memory, and disk usage metrics for each virtual
 machine. The results are written into an Excel workbook with two sheets:

* ``VM Summary`` – inventory-style overview of every VM
* ``VM Metrics`` – time series with performance metrics during the last 30 days

Usage::

    python vsphere_vm_export.py --vcenter vcsa.example.com --username administrator@vsphere.local

You will be prompted for any missing credentials. By default SSL certificate
verification is disabled (many vCenter deployments use self-signed certs). Use
``--verify-ssl`` to enable verification.

Requirements:
    pip install pyvmomi pandas openpyxl
"""
from __future__ import annotations

import argparse
import getpass
import logging
import ssl
import sys
from collections import OrderedDict
from datetime import datetime, timedelta, timezone
from typing import Dict, Iterable, List, Optional

try:
    import pandas as pd
except ImportError as exc:  # pragma: no cover - dependency guard
    print(
        "The pandas package is required. Install dependencies with 'pip install pandas'.",
        file=sys.stderr,
    )
    raise

try:
    from pyVim.connect import Disconnect, SmartConnect
    from pyVmomi import vim, vmodl
except ImportError as exc:  # pragma: no cover - dependency guard
    print(
        "The pyvmomi package is required. Install dependencies with 'pip install pyvmomi'.",
        file=sys.stderr,
    )
    raise

LOGGER = logging.getLogger("vsphere-vm-export")

CPU_METRIC = "cpu.usage.average"
MEM_METRIC = "mem.usage.average"
DISK_USED_METRIC = "disk.used.latest"
DISK_CAPACITY_METRIC = "disk.capacity.latest"
METRIC_NAME_MAP = OrderedDict(
    {
        CPU_METRIC: "CPU Usage (%)",
        MEM_METRIC: "Memory Usage (%)",
    }
)
DISK_USAGE_LABEL = "Disk Usage (%)"
DEFAULT_INTERVAL_SECONDS = 1800  # 30 minutes
REPORT_WINDOW_DAYS = 30


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--vcenter", help="vCenter hostname or IP address")
    parser.add_argument("--username", help="vSphere username")
    parser.add_argument("--password", help="vSphere password")
    parser.add_argument(
        "--output",
        default="vsphere_vm_report.xlsx",
        help="Path to the Excel file to create (default: %(default)s)",
    )
    parser.add_argument(
        "--verify-ssl",
        action="store_true",
        help="Enable SSL certificate verification (disabled by default).",
    )
    parser.add_argument(
        "--interval",
        type=int,
        default=DEFAULT_INTERVAL_SECONDS,
        help=(
            "Sampling interval in seconds for performance data (default: %(default)s). "
            "Use values that match your vCenter performance statistics configuration."
        ),
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Enable debug logging for troubleshooting.",
    )
    return parser.parse_args()


def prompt_for_missing_credentials(args: argparse.Namespace) -> None:
    if not args.vcenter:
        args.vcenter = input("vCenter hostname or IP: ").strip()
    if not args.username:
        args.username = input("Username: ").strip()
    if not args.password:
        args.password = getpass.getpass("Password: ")


def create_ssl_context(verify_ssl: bool) -> ssl.SSLContext:
    context = ssl.create_default_context()
    if not verify_ssl:
        context.check_hostname = False
        context.verify_mode = ssl.CERT_NONE
    return context


def connect_to_vcenter(host: str, username: str, password: str, verify_ssl: bool):
    LOGGER.info("Connecting to vCenter %s", host)
    context = create_ssl_context(verify_ssl)
    try:
        si = SmartConnect(host=host, user=username, pwd=password, sslContext=context)
    except Exception as exc:  # pragma: no cover - connection errors vary
        LOGGER.error("Failed to connect to vCenter %s: %s", host, exc)
        raise
    return si


def get_all_virtual_machines(content) -> List[vim.VirtualMachine]:
    view = content.viewManager.CreateContainerView(
        content.rootFolder, [vim.VirtualMachine], True
    )
    try:
        vms = list(view.view)
    finally:
        view.Destroy()
    return vms


def collect_ip_addresses(vm: vim.VirtualMachine) -> str:
    guest = getattr(vm, "guest", None)
    if not guest:
        return ""
    addresses = set()
    primary_ip = getattr(guest, "ipAddress", None)
    if primary_ip:
        addresses.add(primary_ip)
    try:
        for net in guest.net or []:  # type: ignore[attr-defined]
            for ip in net.ipAddress or []:  # type: ignore[attr-defined]
                addresses.add(ip)
    except Exception:  # pragma: no cover - defensive
        pass
    return ", ".join(sorted(addresses))


def bytes_to_gibibytes(value_bytes: Optional[float]) -> Optional[float]:
    if value_bytes is None:
        return None
    return round(value_bytes / (1024 ** 3), 2)


def ensure_utc_naive(value: Optional[datetime]) -> Optional[datetime]:
    if not value:
        return None
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    else:
        value = value.astimezone(timezone.utc)
    return value.replace(tzinfo=None)


def extract_sample_timestamp(sample) -> Optional[datetime]:
    timestamp = getattr(sample, "timestamp", None)
    if timestamp is None:
        timestamp = getattr(sample, "timeStamp", None)
    return ensure_utc_naive(timestamp)


def extract_disk_capacity_bytes(vm: vim.VirtualMachine) -> float:
    config = getattr(vm, "config", None)
    if not config:
        return 0.0
    total_bytes = 0.0
    try:
        for device in config.hardware.device:  # type: ignore[attr-defined]
            if isinstance(device, vim.vm.device.VirtualDisk):
                backing = getattr(device, "backing", None)
                if hasattr(backing, "capacityInBytes") and backing.capacityInBytes:
                    total_bytes += float(backing.capacityInBytes)
                elif hasattr(backing, "capacityInKB") and backing.capacityInKB:
                    total_bytes += float(backing.capacityInKB) * 1024.0
    except Exception:  # pragma: no cover - defensive guard
        LOGGER.debug("Failed to read disk capacity for VM %s", vm.name, exc_info=True)
    return total_bytes


def extract_cluster_name(vm: vim.VirtualMachine) -> str:
    try:
        host = getattr(vm.runtime, "host", None)
        if not host:
            return ""
        parent = getattr(host, "parent", None)
        if isinstance(parent, vim.ClusterComputeResource):
            return parent.name
        return host.name
    except Exception:  # pragma: no cover - defensive
        return ""


def build_summary_row(vm: vim.VirtualMachine) -> Dict[str, object]:
    config = getattr(vm, "config", None)
    runtime = getattr(vm, "runtime", None)
    summary = getattr(vm, "summary", None)

    creation_time = None
    if config:
        creation_time = ensure_utc_naive(getattr(config, "createDate", None))

    memory_gb = None
    cpu_count: Optional[int] = None
    guest_os = ""
    if config and getattr(config, "hardware", None):
        cpu_count = getattr(config.hardware, "numCPU", None)
        memory_mb = getattr(config.hardware, "memoryMB", None)
        if memory_mb is not None:
            memory_gb = round(memory_mb / 1024.0, 2)
        guest_os = getattr(config, "guestFullName", "")

    disk_capacity_gb = bytes_to_gibibytes(extract_disk_capacity_bytes(vm))

    used_storage_bytes = None
    if summary and summary.storage:
        used_storage_bytes = getattr(summary.storage, "committed", None)

    return {
        "VM Name": vm.name,
        "Power State": getattr(runtime, "powerState", ""),
        "Guest OS": guest_os,
        "IP Addresses": collect_ip_addresses(vm),
        "vCPU": cpu_count,
        "Memory (GB)": memory_gb,
        "Provisioned Storage (GB)": disk_capacity_gb,
        "Used Storage (GB)": bytes_to_gibibytes(used_storage_bytes),
        "Creation Time (UTC)": creation_time,
        "Cluster/Host": extract_cluster_name(vm),
    }


def build_perf_counter_lookup(perf_manager: vim.PerformanceManager) -> Dict[str, int]:
    lookup: Dict[str, int] = {}
    for counter in perf_manager.perfCounter:  # type: ignore[attr-defined]
        full_name = f"{counter.groupInfo.key}.{counter.nameInfo.key}.{counter.rollupType}"
        lookup[full_name] = counter.key
    return lookup


def query_perf_metrics(
    perf_manager: vim.PerformanceManager,
    vm: vim.VirtualMachine,
    counter_lookup: Dict[str, int],
    metric_names: Iterable[str],
    start_time: datetime,
    end_time: datetime,
    interval_seconds: int,
) -> List[Dict[str, object]]:
    metric_ids: List[vim.PerformanceManager.MetricId] = []
    reverse_lookup: Dict[int, str] = {}

    for metric_name in metric_names:
        counter_id = counter_lookup.get(metric_name)
        if counter_id is None:
            LOGGER.debug("Metric %s is not available on this vCenter", metric_name)
            continue
        metric_ids.append(
            vim.PerformanceManager.MetricId(counterId=counter_id, instance="")
        )
        reverse_lookup[counter_id] = metric_name

    if not metric_ids:
        return []

    query_spec = vim.PerformanceManager.QuerySpec(
        entity=vm,
        metricId=metric_ids,
        startTime=start_time,
        endTime=end_time,
        intervalId=interval_seconds,
    )

    try:
        entity_metrics = perf_manager.QueryPerf(querySpec=[query_spec])
    except vim.fault.InvalidArgument:
        LOGGER.debug(
            "Interval %s not supported for VM %s. Falling back to default interval.",
            interval_seconds,
            vm.name,
        )
        query_spec.intervalId = None
        entity_metrics = perf_manager.QueryPerf(querySpec=[query_spec])
    except vmodl.MethodFault as exc:
        LOGGER.warning(
            "Failed to query performance metrics for VM %s: %s", vm.name, exc.msg
        )
        return []
    except Exception as exc:  # pragma: no cover - defensive
        LOGGER.warning(
            "Unexpected error while querying metrics for VM %s: %s", vm.name, exc
        )
        return []

    if not entity_metrics:
        return []

    samples: List[Dict[str, object]] = []
    entity_metric = entity_metrics[0]
    sample_infos = getattr(entity_metric, "sampleInfo", []) or []
    timestamps = [extract_sample_timestamp(sample) for sample in sample_infos]
    for index, timestamp in enumerate(timestamps):
        values: Dict[str, object] = {"timestamp": timestamp}
        for metric_series in entity_metric.value:
            metric_name = reverse_lookup.get(metric_series.id.counterId)
            if metric_name is None or index >= len(metric_series.value):
                continue
            values[metric_name] = metric_series.value[index]
        samples.append(values)
    return samples


def build_metric_records(
    vm_name: str,
    metric_samples: Iterable[Dict[str, object]],
) -> List[Dict[str, object]]:
    records: List[Dict[str, object]] = []
    for sample in metric_samples:
        timestamp = sample.get("timestamp")
        if not isinstance(timestamp, datetime):
            continue
        for metric_name, friendly_label in METRIC_NAME_MAP.items():
            value = sample.get(metric_name)
            if value is None:
                continue
            records.append(
                {
                    "VM Name": vm_name,
                    "Timestamp": timestamp,
                    "Metric": friendly_label,
                    "Value": float(value),
                }
            )

        disk_used = sample.get(DISK_USED_METRIC)
        disk_capacity = sample.get(DISK_CAPACITY_METRIC)
        if disk_used is not None and disk_capacity:
            try:
                disk_usage_value = (float(disk_used) / float(disk_capacity)) * 100.0
            except ZeroDivisionError:  # pragma: no cover - safety guard
                disk_usage_value = None
            if disk_usage_value is not None:
                records.append(
                    {
                        "VM Name": vm_name,
                        "Timestamp": timestamp,
                        "Metric": DISK_USAGE_LABEL,
                        "Value": round(disk_usage_value, 2),
                    }
                )
    return records


def write_to_excel(
    summary_rows: List[Dict[str, object]],
    metric_records: List[Dict[str, object]],
    output_path: str,
) -> None:
    summary_df = pd.DataFrame(summary_rows)
    metrics_df = pd.DataFrame(metric_records)

    if not summary_df.empty and "Creation Time (UTC)" in summary_df.columns:
        summary_df["Creation Time (UTC)"] = pd.to_datetime(
            summary_df["Creation Time (UTC)"]
        )

    if not metrics_df.empty:
        metrics_df["Timestamp"] = pd.to_datetime(metrics_df["Timestamp"])
        metrics_df.sort_values(["VM Name", "Metric", "Timestamp"], inplace=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        if not summary_df.empty:
            summary_df.sort_values("VM Name").to_excel(
                writer, sheet_name="VM Summary", index=False
            )
        else:
            pd.DataFrame({"Info": ["No virtual machines found"]}).to_excel(
                writer, sheet_name="VM Summary", index=False
            )

        if not metrics_df.empty:
            metrics_df.to_excel(writer, sheet_name="VM Metrics", index=False)
        else:
            pd.DataFrame(
                {"Info": ["No performance data available for the selected window"]}
            ).to_excel(writer, sheet_name="VM Metrics", index=False)

    LOGGER.info("Report written to %s", output_path)


def main() -> None:
    args = parse_arguments()
    logging.basicConfig(
        level=logging.DEBUG if args.debug else logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    )

    prompt_for_missing_credentials(args)

    try:
        service_instance = connect_to_vcenter(
            host=args.vcenter,
            username=args.username,
            password=args.password,
            verify_ssl=args.verify_ssl,
        )
    except Exception:
        sys.exit(1)

    try:
        content = service_instance.RetrieveContent()
        vms = get_all_virtual_machines(content)
        LOGGER.info("Discovered %d virtual machines", len(vms))

        if not vms:
            write_to_excel([], [], args.output)
            return

        perf_manager = content.perfManager
        counter_lookup = build_perf_counter_lookup(perf_manager)

        end_time = datetime.now(timezone.utc)
        start_time = end_time - timedelta(days=REPORT_WINDOW_DAYS)

        summary_rows: List[Dict[str, object]] = []
        metric_records: List[Dict[str, object]] = []

        metric_names = list(METRIC_NAME_MAP.keys()) + [DISK_USED_METRIC, DISK_CAPACITY_METRIC]

        for vm in vms:
            try:
                summary_rows.append(build_summary_row(vm))
                samples = query_perf_metrics(
                    perf_manager,
                    vm,
                    counter_lookup,
                    metric_names,
                    start_time=start_time,
                    end_time=end_time,
                    interval_seconds=args.interval,
                )
                metric_records.extend(build_metric_records(vm.name, samples))
            except vmodl.MethodFault as exc:
                LOGGER.warning("Skipping VM %s due to API error: %s", vm.name, exc.msg)
            except Exception as exc:  # pragma: no cover - defensive
                LOGGER.exception("Unexpected error while processing VM %s", vm.name)

        write_to_excel(summary_rows, metric_records, args.output)
    finally:
        Disconnect(service_instance)


if __name__ == "__main__":
    main()
