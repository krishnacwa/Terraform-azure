"""
Find unutilized Azure resources and produce a risk-rated analysis report.

Covers:
  - Unattached managed disks
  - Snapshots (flags superseded ones as lower-risk)
  - Idle storage accounts (utilization % across 30/60/90 day windows)
  - Unattached public IPs
  - Unattached network interfaces (NICs)
  - Idle VMs (CPU utilization % across 30/60/90 day windows)
  - Empty load balancers (no backend members)
  - Empty App Service plans (zero apps deployed)

For every resource, the output includes:
  - age_bucket / days unused          -> how long it's been unused
  - utilization_pct                   -> how much it's actually being used (0 = fully idle)
  - risk_level                        -> Low / Medium / High if you delete it
  - explanation                       -> plain-English reasoning for the recommendation

Auth: uses DefaultAzureCredential (az login, env vars, or managed identity).

Install:
  pip install azure-identity azure-mgmt-compute azure-mgmt-storage azure-mgmt-monitor \
              azure-mgmt-network azure-mgmt-web azure-mgmt-subscription openpyxl

  Note: SubscriptionClient lives in the separate azure-mgmt-subscription package,
  NOT in azure-mgmt-resource (that package only contains ResourceManagementClient).

Usage:
  # Scan every subscription your logged-in identity can access:
  python find_unutilized_azure_resources.py

  # Scan one or more specific subscriptions (comma-separated):
  python find_unutilized_azure_resources.py --subscription-id <SUB_ID_1>,<SUB_ID_2>
"""

import argparse
import csv
from datetime import datetime, timezone, timedelta
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from azure.identity import DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.storage import StorageManagementClient
from azure.mgmt.monitor import MonitorManagementClient
from azure.mgmt.network import NetworkManagementClient
from azure.mgmt.web import WebSiteManagementClient
from azure.mgmt.subscription import SubscriptionClient

AGE_THRESHOLDS = [30, 60, 90]  # days
RISK_ORDER = ["Low", "Medium", "High"]


# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------

def age_days(created_time):
    if created_time is None:
        return None
    if created_time.tzinfo is None:
        created_time = created_time.replace(tzinfo=timezone.utc)
    return (datetime.now(timezone.utc) - created_time).days


def age_bucket(days):
    if days is None:
        return "unknown"
    if days >= 90:
        return "90+ days"
    if days >= 60:
        return "60-89 days"
    if days >= 30:
        return "30-59 days"
    return "< 30 days"


OWNER_TAG_KEYS = ["owner", "Owner", "OwnedBy", "owned_by", "CreatedBy", "created_by", "contact", "Contact"]
ENV_TAG_KEYS = ["environment", "Environment", "env", "Env"]


def get_tag_value(tags, keys):
    tags = tags or {}
    for k in keys:
        if k in tags and tags[k]:
            return tags[k]
    return "Not tagged"


def common_fields(obj, subscription_name):
    """Shared identifying fields every row should carry: id, subscription,
    resource group, region, environment, owner."""
    tags = getattr(obj, "tags", None)
    resource_id = getattr(obj, "id", None)
    return {
        "resource_id": resource_id,
        "subscription_name": subscription_name,
        "resource_group": resource_id.split("/")[4] if resource_id else None,
        "region": getattr(obj, "location", None),
        "environment": get_tag_value(tags, ENV_TAG_KEYS),
        "owner": get_tag_value(tags, OWNER_TAG_KEYS),
    }


def is_production(tags):
    tags = tags or {}
    env = ""
    for key in ("environment", "Environment", "env", "Env"):
        if key in tags:
            env = str(tags[key]).lower()
            break
    return env in ("prod", "production")


def bump_risk(risk):
    idx = RISK_ORDER.index(risk)
    return RISK_ORDER[min(idx + 1, len(RISK_ORDER) - 1)]


def structural_risk(days, tags):
    """Risk for resources that are either attached or not (binary usage)."""
    if days is None:
        bucket, risk = "unknown", "Medium"
    elif days >= 90:
        bucket, risk = "90+ days", "Low"
    elif days >= 60:
        bucket, risk = "60-89 days", "Medium"
    elif days >= 30:
        bucket, risk = "30-59 days", "Medium"
    else:
        bucket, risk = "< 30 days", "High"
    if is_production(tags):
        risk = bump_risk(risk)
    return bucket, risk


def continuous_risk(avg_pct, tags, low_cutoff=1.0, medium_cutoff=10.0):
    """Risk for resources with a continuous usage metric (CPU %, transaction %)."""
    if avg_pct is None:
        risk = "Medium"
    elif avg_pct < low_cutoff:
        risk = "Low"
    elif avg_pct < medium_cutoff:
        risk = "Medium"
    else:
        risk = "High"
    if is_production(tags):
        risk = bump_risk(risk)
    return risk


def metric_window_pct(monitor_client, resource_id, metric_name, agg, days, zero_is_idle=True):
    """Returns % of days in the window where metric was effectively zero/idle,
    or average value for average-type metrics (e.g. CPU %)."""
    end_time = datetime.now(timezone.utc)
    start_time = end_time - timedelta(days=days)
    timespan = f"{start_time.isoformat()}/{end_time.isoformat()}"
    try:
        data = monitor_client.metrics.list(
            resource_id, timespan=timespan, interval="P1D",
            metricnames=metric_name, aggregation=agg,
        )
        values = []
        for item in data.value:
            for ts in item.timeseries:
                for dp in ts.data:
                    val = dp.total if agg == "Total" else dp.average
                    if val is not None:
                        values.append(val)
        if not values:
            return None
        if agg == "Average":
            return round(sum(values) / len(values), 2)  # average CPU %, etc.
        # Total/transactions: % of days with activity
        active_days = sum(1 for v in values if v > 0)
        return round((active_days / len(values)) * 100, 2)
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Resource scanners
# ---------------------------------------------------------------------------

def find_unattached_disks(compute_client, subscription_name):
    results = []
    for disk in compute_client.disks.list():
        if disk.managed_by is None:
            days = age_days(disk.time_created)
            bucket, risk = structural_risk(days, disk.tags)
            results.append({
                **common_fields(disk, subscription_name),
                "resource_type": "Managed Disk",
                "name": disk.name,
                "size_gb": disk.disk_size_gb,
                "sku": disk.sku.name if disk.sku else None,
                "days_unused": days,
                "age_bucket": bucket,
                "utilization_pct": 0,
                "risk_level": risk,
                "explanation": (
                    f"Disk has been unattached for {days if days is not None else 'an unknown number of'} days "
                    f"({bucket}). 0% utilization since no VM references it. "
                    f"Risk is {risk.lower()} — " +
                    ("confirm it isn't retained for compliance/legal hold or as a recovery copy before deleting."
                     if risk != "High" else
                     "it was detached recently, so verify it wasn't intentionally unattached for a migration or maintenance window before deleting.")
                ),
            })
    return results


def find_old_snapshots(compute_client, subscription_name):
    """Groups snapshots by source disk; only the most recent per source is 'current'."""
    raw = []
    for snap in compute_client.snapshots.list():
        source_id = None
        if snap.creation_data and snap.creation_data.source_resource_id:
            source_id = snap.creation_data.source_resource_id
        raw.append((snap, source_id))

    by_source = defaultdict(list)
    for snap, source_id in raw:
        by_source[source_id].append(snap)

    results = []
    for source_id, snaps in by_source.items():
        snaps_sorted = sorted(snaps, key=lambda s: s.time_created or datetime.min.replace(tzinfo=timezone.utc), reverse=True)
        for idx, snap in enumerate(snaps_sorted):
            days = age_days(snap.time_created)
            bucket, risk = structural_risk(days, snap.tags)
            is_latest = (idx == 0)
            if is_latest:
                risk = bump_risk(bump_risk(risk)) if risk != "High" else risk  # protect most recent backup
                explanation = (
                    f"This is the most recent snapshot for its source disk ({bucket} old). "
                    f"High risk to delete — it is likely the active recovery point."
                )
            else:
                explanation = (
                    f"Superseded by {idx} newer snapshot(s) of the same disk and is {bucket} old. "
                    f"Risk is {risk.lower()} — older, superseded snapshots are generally safe to clean up "
                    f"once you confirm no retention policy requires keeping multiple restore points."
                )
            results.append({
                **common_fields(snap, subscription_name),
                "resource_type": "Snapshot",
                "name": snap.name,
                "size_gb": snap.disk_size_gb,
                "days_unused": days,
                "age_bucket": bucket,
                "is_latest_for_source_disk": is_latest,
                "utilization_pct": "N/A (backup artifact)",
                "risk_level": risk,
                "explanation": explanation,
            })
    return results


def find_idle_storage_accounts(storage_client, monitor_client, subscription_name):
    results = []
    for acct in storage_client.storage_accounts.list():
        resource_id = acct.id
        pct_30 = metric_window_pct(monitor_client, resource_id, "Transactions", "Total", 30)
        pct_60 = metric_window_pct(monitor_client, resource_id, "Transactions", "Total", 60)
        pct_90 = metric_window_pct(monitor_client, resource_id, "Transactions", "Total", 90)
        # pct_* here = % of days with ANY transactions, in each window
        reference_pct = pct_90 if pct_90 is not None else pct_60 if pct_60 is not None else pct_30
        risk = continuous_risk(reference_pct, acct.tags, low_cutoff=5, medium_cutoff=25)
        results.append({
            **common_fields(acct, subscription_name),
            "resource_type": "Storage Account",
            "name": acct.name,
            "sku": acct.sku.name if acct.sku else None,
            "active_days_pct_30d": pct_30,
            "active_days_pct_60d": pct_60,
            "active_days_pct_90d": pct_90,
            "risk_level": risk,
            "explanation": (
                f"Had transactions on {pct_90 if pct_90 is not None else 'an unknown %'}% of days over the last 90 days "
                f"(30d: {pct_30}%, 60d: {pct_60}%). "
                + ("Consistently near-zero activity across all three windows suggests it is safe to retire — "
                   "risk is low, but confirm no scheduled/monthly batch jobs depend on it first."
                   if risk == "Low" else
                   "Some recurring activity exists, so treat deletion as medium/high risk until the owning "
                   "application is confirmed decommissioned.")
            ),
        })
    return results


def find_unattached_public_ips(network_client, subscription_name):
    results = []
    for ip in network_client.public_ip_addresses.list_all():
        if ip.ip_configuration is None:
            bucket, risk = structural_risk(None, ip.tags)  # no creation timestamp on this object
            results.append({
                **common_fields(ip, subscription_name),
                "resource_type": "Public IP",
                "name": ip.name,
                "allocation_method": ip.public_ip_allocation_method,
                "sku": ip.sku.name if ip.sku else None,
                "utilization_pct": 0,
                "risk_level": risk,
                "explanation": (
                    "Not associated with any NIC, load balancer, or gateway — 0% utilization. "
                    "Risk is low to medium, but check DNS records or firewall allow-lists before deleting, "
                    "since a static IP may be referenced externally even when unattached in Azure."
                ),
            })
    return results


def find_unattached_nics(network_client, subscription_name):
    results = []
    for nic in network_client.network_interfaces.list_all():
        if nic.virtual_machine is None:
            bucket, risk = structural_risk(None, nic.tags)
            results.append({
                **common_fields(nic, subscription_name),
                "resource_type": "Network Interface",
                "name": nic.name,
                "utilization_pct": 0,
                "risk_level": risk,
                "explanation": (
                    "Not attached to any VM — 0% utilization. Low risk to delete in most cases, "
                    "but confirm it isn't reserved for a VM being recreated (e.g. during a resize or migration)."
                ),
            })
    return results


def find_idle_vms(compute_client, monitor_client, subscription_name):
    results = []
    for vm in compute_client.virtual_machines.list_all():
        resource_id = vm.id
        cpu_30 = metric_window_pct(monitor_client, resource_id, "Percentage CPU", "Average", 30)
        cpu_60 = metric_window_pct(monitor_client, resource_id, "Percentage CPU", "Average", 60)
        cpu_90 = metric_window_pct(monitor_client, resource_id, "Percentage CPU", "Average", 90)
        reference_cpu = cpu_90 if cpu_90 is not None else cpu_60 if cpu_60 is not None else cpu_30
        if reference_cpu is None:
            continue
        if reference_cpu >= 10:  # not idle by our definition, skip
            continue
        risk = continuous_risk(reference_cpu, vm.tags, low_cutoff=1, medium_cutoff=5)
        results.append({
            **common_fields(vm, subscription_name),
            "resource_type": "Virtual Machine",
            "name": vm.name,
            "vm_size": vm.hardware_profile.vm_size if vm.hardware_profile else None,
            "avg_cpu_pct_30d": cpu_30,
            "avg_cpu_pct_60d": cpu_60,
            "avg_cpu_pct_90d": cpu_90,
            "risk_level": risk,
            "explanation": (
                f"Average CPU over the last 90 days is {cpu_90}% (30d: {cpu_30}%, 60d: {cpu_60}%). "
                + ("Sustained near-zero CPU across all windows — consider stopping/deallocating first rather "
                   "than deleting outright, since VMs often hold application state or scheduled-task config. "
                   "Risk is low for deallocation, higher for outright deletion."
                   if risk == "Low" else
                   "Low but non-trivial CPU usage suggests intermittent or scheduled workloads — "
                   "confirm with the app owner before stopping or deleting.")
            ),
        })
    return results


def find_empty_load_balancers(network_client, subscription_name):
    results = []
    for lb in network_client.load_balancers.list_all():
        pools = lb.backend_address_pools or []
        has_members = any((p.backend_ip_configurations or []) for p in pools)
        if not pools or not has_members:
            bucket, risk = structural_risk(None, lb.tags)
            results.append({
                **common_fields(lb, subscription_name),
                "resource_type": "Load Balancer",
                "name": lb.name,
                "sku": lb.sku.name if lb.sku else None,
                "utilization_pct": 0,
                "risk_level": risk,
                "explanation": (
                    "No backend pool members — 0% utilization, nothing is being load-balanced. "
                    "Low to medium risk to delete, but confirm no application is mid-deployment and "
                    "expected to attach backends shortly."
                ),
            })
    return results


def find_empty_app_service_plans(web_client, subscription_name):
    results = []
    for plan in web_client.app_service_plans.list():
        if (plan.number_of_sites or 0) == 0:
            bucket, risk = structural_risk(None, plan.tags)
            results.append({
                **common_fields(plan, subscription_name),
                "resource_type": "App Service Plan",
                "name": plan.name,
                "sku": plan.sku.name if plan.sku else None,
                "utilization_pct": 0,
                "risk_level": risk,
                "explanation": (
                    "No web apps deployed on this plan — 0% utilization, but you are still being billed for "
                    "its compute tier. Low to medium risk to delete; confirm no CI/CD pipeline is about to deploy to it."
                ),
            })
    return results


# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------

def write_csv(rows, filename):
    if not rows:
        print(f"No data to write for {filename}")
        return
    all_keys = set()
    for r in rows:
        all_keys.update(r.keys())
    fieldnames = sorted(all_keys)
    with open(filename, "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)
    print(f"Wrote {len(rows)} rows to {filename}")


RISK_FILLS = {
    "High": PatternFill(start_color="F8696B", end_color="F8696B", fill_type="solid"),
    "Medium": PatternFill(start_color="FFEB84", end_color="FFEB84", fill_type="solid"),
    "Low": PatternFill(start_color="63BE7B", end_color="63BE7B", fill_type="solid"),
}
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial")
RISK_SORT_ORDER = {"High": 0, "Medium": 1, "Low": 2, "unknown": 3}


def _write_sheet(ws, rows, fieldnames):
    ws.sheet_view.showGridLines = True
    for col_idx, field in enumerate(fieldnames, start=1):
        cell = ws.cell(row=1, column=col_idx, value=field.replace("_", " ").title())
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, field in enumerate(fieldnames, start=1):
            value = row.get(field, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = BODY_FONT
            cell.alignment = Alignment(vertical="top", wrap_text=(field == "explanation"))
            if field == "risk_level" and value in RISK_FILLS:
                cell.fill = RISK_FILLS[value]
                cell.font = Font(name="Arial", bold=True)

    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(fieldnames))}{len(rows) + 1}"

    for col_idx, field in enumerate(fieldnames, start=1):
        max_len = max(
            [len(str(field))] + [len(str(r.get(field, ""))) for r in rows]
        )
        width = min(max(max_len + 2, 10), 60 if field == "explanation" else 30)
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def write_excel_report(scans, filename):
    wb = Workbook()

    # --- Summary sheet ---
    summary_ws = wb.active
    summary_ws.title = "Summary"
    headers = ["Resource Type", "Total Flagged", "High Risk", "Medium Risk", "Low Risk"]
    for col_idx, h in enumerate(headers, start=1):
        cell = summary_ws.cell(row=1, column=col_idx, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    total_counts = defaultdict(int)
    row_idx = 2
    for label, rows, _ in scans:
        counts = defaultdict(int)
        for r in rows:
            counts[r.get("risk_level", "unknown")] += 1
            total_counts[r.get("risk_level", "unknown")] += 1
        summary_ws.cell(row=row_idx, column=1, value=label).font = BODY_FONT
        summary_ws.cell(row=row_idx, column=2, value=len(rows)).font = BODY_FONT
        summary_ws.cell(row=row_idx, column=3, value=counts.get("High", 0)).font = BODY_FONT
        summary_ws.cell(row=row_idx, column=4, value=counts.get("Medium", 0)).font = BODY_FONT
        summary_ws.cell(row=row_idx, column=5, value=counts.get("Low", 0)).font = BODY_FONT
        row_idx += 1

    row_idx += 1
    summary_ws.cell(row=row_idx, column=1, value="TOTAL").font = Font(name="Arial", bold=True)
    summary_ws.cell(row=row_idx, column=2, value=sum(total_counts.values())).font = Font(name="Arial", bold=True)
    summary_ws.cell(row=row_idx, column=3, value=total_counts.get("High", 0)).font = Font(name="Arial", bold=True)
    summary_ws.cell(row=row_idx, column=4, value=total_counts.get("Medium", 0)).font = Font(name="Arial", bold=True)
    summary_ws.cell(row=row_idx, column=5, value=total_counts.get("Low", 0)).font = Font(name="Arial", bold=True)

    note_row = row_idx + 2
    summary_ws.cell(
        row=note_row, column=1,
        value="Risk level reflects likely impact of deleting/stopping the resource. "
              "Low = safe to bring for sign-off. Medium/High = verify with resource owner first.",
    ).font = Font(name="Arial", italic=True, size=9)

    for col_idx, width in enumerate([28, 14, 12, 14, 12], start=1):
        summary_ws.column_dimensions[get_column_letter(col_idx)].width = width

    # --- One sheet per resource type ---
    all_rows_combined = []
    for label, rows, _ in scans:
        if not rows:
            continue
        fieldnames = sorted({k for r in rows for k in r.keys()})
        # keep identifying info and risk_level visually near the front
        priority = ["resource_type", "name", "resource_id", "subscription_name",
                    "resource_group", "region", "environment", "owner", "risk_level"]
        ordered = [f for f in priority if f in fieldnames] + \
                  [f for f in fieldnames if f not in priority and f != "explanation"] + \
                  (["explanation"] if "explanation" in fieldnames else [])
        sheet_name = label[:31]  # Excel sheet name limit
        ws = wb.create_sheet(title=sheet_name)
        _write_sheet(ws, rows, ordered)
        all_rows_combined.extend(rows)

    # --- Combined, risk-sorted sheet ---
    if all_rows_combined:
        all_rows_combined.sort(key=lambda r: RISK_SORT_ORDER.get(r.get("risk_level", "unknown"), 3))
        combined_fields = ["resource_type", "name", "resource_id", "subscription_name",
                            "resource_group", "region", "environment", "owner", "risk_level"]
        remaining = sorted({k for r in all_rows_combined for k in r.keys()} - set(combined_fields) - {"explanation"})
        combined_fields = combined_fields + remaining + ["explanation"]
        ws = wb.create_sheet(title="All Flagged (by Risk)", index=1)
        _write_sheet(ws, all_rows_combined, combined_fields)

    wb.save(filename)
    print(f"\nExcel report saved to {filename}")


def print_summary(label, rows):
    if not rows:
        return
    counts = defaultdict(int)
    for r in rows:
        counts[r.get("risk_level", "unknown")] += 1
    parts = ", ".join(f"{k}: {v}" for k, v in counts.items())
    print(f"  {label}: {len(rows)} flagged ({parts})")


def scan_subscription(credential, subscription_id, subscription_name):
    """Runs every scanner against a single subscription and returns its scans list."""
    compute_client = ComputeManagementClient(credential, subscription_id)
    storage_client = StorageManagementClient(credential, subscription_id)
    monitor_client = MonitorManagementClient(credential, subscription_id)
    network_client = NetworkManagementClient(credential, subscription_id)
    web_client = WebSiteManagementClient(credential, subscription_id)

    return [
        ("Unattached Disks", find_unattached_disks(compute_client, subscription_name), "disks"),
        ("Snapshots", find_old_snapshots(compute_client, subscription_name), "snapshots"),
        ("Idle Storage Accounts", find_idle_storage_accounts(storage_client, monitor_client, subscription_name), "storage_accounts"),
        ("Unattached Public IPs", find_unattached_public_ips(network_client, subscription_name), "public_ips"),
        ("Unattached NICs", find_unattached_nics(network_client, subscription_name), "nics"),
        ("Idle VMs", find_idle_vms(compute_client, monitor_client, subscription_name), "idle_vms"),
        ("Empty Load Balancers", find_empty_load_balancers(network_client, subscription_name), "load_balancers"),
        ("Empty App Service Plans", find_empty_app_service_plans(web_client, subscription_name), "app_service_plans"),
    ]


def main():
    parser = argparse.ArgumentParser(description="Find and risk-rate unutilized Azure resources")
    parser.add_argument(
        "--subscription-id",
        default=None,
        help="Comma-separated subscription ID(s) to scan. Omit to scan every subscription you have access to.",
    )
    parser.add_argument("--output-prefix", default="unutilized_azure")
    parser.add_argument("--also-csv", action="store_true", help="Also write per-type CSV files")
    args = parser.parse_args()

    credential = DefaultAzureCredential()
    subscription_client = SubscriptionClient(credential)

    # Build the list of (subscription_id, subscription_name) to scan
    targets = []
    if args.subscription_id:
        for sid in [s.strip() for s in args.subscription_id.split(",") if s.strip()]:
            try:
                info = subscription_client.subscriptions.get(sid)
                targets.append((sid, info.display_name))
            except Exception:
                targets.append((sid, sid))  # fall back to raw ID if lookup fails
    else:
        print("No --subscription-id given, discovering all accessible subscriptions...")
        for sub in subscription_client.subscriptions.list():
            if getattr(sub, "state", "Enabled") == "Enabled":
                targets.append((sub.subscription_id, sub.display_name))
        if not targets:
            print("No enabled subscriptions found for this identity. Exiting.")
            return

    print(f"\nWill scan {len(targets)} subscription(s):")
    for sid, sname in targets:
        print(f"  - {sname} ({sid})")

    # Merge results across subscriptions, keyed by resource-type label
    combined_rows = defaultdict(list)
    label_order = []
    filekey_by_label = {}

    for sid, sname in targets:
        print(f"\n=== Scanning '{sname}' ({sid}) ===")
        try:
            sub_scans = scan_subscription(credential, sid, sname)
        except Exception as e:
            print(f"  Skipped — could not access this subscription: {e}")
            continue
        for label, rows, filekey in sub_scans:
            if label not in filekey_by_label:
                label_order.append(label)
                filekey_by_label[label] = filekey
            combined_rows[label].extend(rows)
            print_summary(f"  {label}", rows)

    scans = [(label, combined_rows[label], filekey_by_label[label]) for label in label_order]

    print("\nCombined totals across all scanned subscriptions:")
    for label, rows, filekey in scans:
        print_summary(label, rows)
        if args.also_csv:
            write_csv(rows, f"{args.output_prefix}_{filekey}.csv")

    excel_filename = f"{args.output_prefix}_report.xlsx"
    write_excel_report(scans, excel_filename)

    print(f"\nDone. Open {excel_filename} and share it directly — it has a Summary sheet, "
          f"one tab per resource type (across all scanned subscriptions), and an "
          f"'All Flagged (by Risk)' tab sorted highest risk first.")


if __name__ == "__main__":
    main()
