#!/usr/bin/env python3
"""
Azure Entra ID Users + Network Topology + Management Summary Report
====================================================================
What it does
  1. Counts ALL Entra ID users (members/guests, enabled/disabled, synced, stale sign-ins)
  2. Maps users to ENVIRONMENTS (Prod/Dev/Test/...) using Azure RBAC role assignments
     (direct + via group membership). Environment comes from the subscription / resource
     group tag "environment" (or "env"), falling back to keywords in the names.
  3. Discovers network topology: VNets, subnets, peerings, NSGs, route tables, gateways,
     firewalls, load balancers, private endpoints, public IPs ... + Mermaid diagram
  4. Writes: Excel workbook, HTML management report, raw JSON

Usage
  az login
  python azure_entra_network_report.py                      # whole tenant, all subscriptions
  python azure_entra_network_report.py --env prod           # only users with access in Prod
  python azure_entra_network_report.py --subscriptions <id1> <id2>
  python azure_entra_network_report.py --no-signin          # skip last-sign-in (needs AuditLog.Read.All)

Required read-only permissions
  Microsoft Graph : User.Read.All, Group.Read.All (or Directory.Read.All), AuditLog.Read.All (optional)
  Azure RBAC      : Reader on the subscriptions/management group
"""
import argparse
import datetime as dt
import html
import json
import os
import re
import sys
import time
from collections import Counter, defaultdict

import requests
from azure.identity import AzureCliCredential, DefaultAzureCredential
from azure.mgmt.authorization import AuthorizationManagementClient
from azure.mgmt.network import NetworkManagementClient
from azure.mgmt.resource import ResourceManagementClient, SubscriptionClient
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

GRAPH = "https://graph.microsoft.com/v1.0"
STALE_DAYS = 90
PRIVILEGED_ROLES = {"Owner", "Contributor", "User Access Administrator"}

# keyword -> environment label (first match wins). Edit to match your naming standard.
ENV_KEYWORDS = [
    ("Production", ["prod", "prd", "production", "live"]),
    ("Staging", ["stg", "stage", "staging", "preprod", "uat"]),
    ("Test", ["test", "qa", "sit"]),
    ("Development", ["dev", "development", "sandbox", "poc"]),
    ("Shared/Hub", ["hub", "shared", "connectivity", "management", "identity", "platform"]),
]
UNCLASSIFIED = "Unclassified"


# ----------------------------------------------------------------------------- helpers
def log(msg):
    print(f"[{dt.datetime.now():%H:%M:%S}] {msg}", flush=True)


def normalise_env(text):
    if not text:
        return None
    t = text.lower()
    for label, words in ENV_KEYWORDS:
        if t == label.lower() or any(re.search(rf"(^|[^a-z]){w}([^a-z]|$)", t) for w in words):
            return label
    return None


def env_from(tags, name):
    tags = {k.lower(): v for k, v in (tags or {}).items()}
    for key in ("environment", "env", "stage"):
        if key in tags:
            return normalise_env(tags[key]) or tags[key].strip().title()
    return normalise_env(name)


def enum_val(x):
    return getattr(x, "value", x)


def rg_of(resource_id):
    m = re.search(r"/resourceGroups/([^/]+)", resource_id or "", re.I)
    return m.group(1) if m else ""


def tail(resource_id):
    return (resource_id or "").rstrip("/").split("/")[-1]


def vnet_id_from_subnet_id(subnet_id):
    return re.sub(r"/subnets/[^/]+$", "", subnet_id or "", flags=re.I)


# ----------------------------------------------------------------------------- Graph
class Graph:
    def __init__(self, cred):
        self.cred = cred

    def _headers(self):
        tok = self.cred.get_token("https://graph.microsoft.com/.default").token
        return {"Authorization": f"Bearer {tok}", "ConsistencyLevel": "eventual"}

    def get(self, url, params=None):
        for _ in range(6):
            r = requests.get(url, headers=self._headers(), params=params, timeout=90)
            if r.status_code in (429, 503):
                time.sleep(int(r.headers.get("Retry-After", 5)))
                continue
            r.raise_for_status()
            return r.json()
        raise RuntimeError(f"Graph throttled too long: {url}")

    def list_all(self, url, params=None):
        while url:
            data = self.get(url, params)
            yield from data.get("value", [])
            url, params = data.get("@odata.nextLink"), None

    def users(self, with_signin=True):
        base = ("id,displayName,userPrincipalName,mail,accountEnabled,userType,department,"
                "jobTitle,createdDateTime,onPremisesSyncEnabled")
        sel = base + (",signInActivity" if with_signin else "")
        try:
            return list(self.list_all(f"{GRAPH}/users", {"$select": sel, "$top": 999}))
        except requests.HTTPError as e:
            if with_signin:
                log(f"  sign-in activity not available ({e.response.status_code}); continuing without it")
                return self.users(with_signin=False)
            raise


# ----------------------------------------------------------------------------- users
def collect_users(graph, with_signin):
    log("Reading Entra ID users ...")
    raw = graph.users(with_signin)
    now = dt.datetime.now(dt.timezone.utc)
    users = {}
    for u in raw:
        last = None
        sia = u.get("signInActivity") or {}
        stamp = sia.get("lastSuccessfulSignInDateTime") or sia.get("lastSignInDateTime")
        if stamp:
            last = dt.datetime.fromisoformat(stamp.replace("Z", "+00:00"))
        days = (now - last).days if last else None
        users[u["id"]] = {
            "Id": u["id"],
            "DisplayName": u.get("displayName"),
            "UPN": u.get("userPrincipalName"),
            "Mail": u.get("mail"),
            "UserType": u.get("userType") or "Member",
            "Enabled": bool(u.get("accountEnabled")),
            "Department": u.get("department"),
            "JobTitle": u.get("jobTitle"),
            "Created": (u.get("createdDateTime") or "")[:10],
            "SyncedFromOnPrem": bool(u.get("onPremisesSyncEnabled")),
            "LastSignIn": last.strftime("%Y-%m-%d") if last else ("n/a" if not with_signin else "Never/Unknown"),
            "DaysSinceSignIn": days,
        }
    log(f"  {len(users)} users found")
    return users


# ----------------------------------------------------------------------------- RBAC / environment
def collect_access(cred, graph, subs, users):
    """Return list of rows: one per (user, role, scope) with environment."""
    rows, sp_count = [], Counter()
    group_cache, role_cache = {}, {}

    def group_members(gid):
        if gid not in group_cache:
            try:
                name = graph.get(f"{GRAPH}/groups/{gid}", {"$select": "displayName"}).get("displayName", gid)
                ids = [m["id"] for m in graph.list_all(
                    f"{GRAPH}/groups/{gid}/transitiveMembers/microsoft.graph.user", {"$select": "id", "$top": 999})]
            except Exception as e:  # noqa
                log(f"  ! cannot expand group {gid}: {e}")
                name, ids = gid, []
            group_cache[gid] = (name, ids)
        return group_cache[gid]

    for sub in subs:
        sid, sname = sub.subscription_id, sub.display_name
        log(f"RBAC scan: {sname}")
        sub_env = env_from(getattr(sub, "tags", None), sname)
        auth = AuthorizationManagementClient(cred, sid)
        rm = ResourceManagementClient(cred, sid)
        rg_env = {}
        try:
            for rg in rm.resource_groups.list():
                e = env_from(rg.tags, rg.name)
                if e:
                    rg_env[rg.name.lower()] = e
        except Exception as e:  # noqa
            log(f"  ! resource groups: {e}")
        try:
            for ra in auth.role_assignments.list_for_subscription():
                rdid = ra.role_definition_id
                if rdid not in role_cache:
                    try:
                        role_cache[rdid] = auth.role_definitions.get_by_id(rdid).role_name
                    except Exception:  # noqa
                        role_cache[rdid] = tail(rdid)
                role = role_cache[rdid]
                rg = rg_of(ra.scope).lower()
                env = rg_env.get(rg) or sub_env or UNCLASSIFIED
                level = "Resource Group" if rg else ("Subscription" if re.fullmatch(r"/subscriptions/[^/]+", ra.scope, re.I) else "Resource/Other")
                ptype = str(enum_val(ra.principal_type))

                def add(uid, via):
                    u = users.get(uid)
                    if not u:
                        return
                    rows.append({
                        "Environment": env, "Subscription": sname, "ScopeLevel": level,
                        "Scope": ra.scope, "Role": role, "AssignedVia": via,
                        "DisplayName": u["DisplayName"], "UPN": u["UPN"], "UserType": u["UserType"],
                        "Enabled": u["Enabled"], "UserId": uid,
                    })

                if ptype == "User":
                    add(ra.principal_id, "Direct")
                elif ptype == "Group":
                    gname, ids = group_members(ra.principal_id)
                    for uid in ids:
                        add(uid, f"Group: {gname}")
                else:
                    sp_count[env] += 1
        except Exception as e:  # noqa
            log(f"  ! role assignments failed for {sname}: {e}")
    return rows, sp_count


# ----------------------------------------------------------------------------- network
def safe(fn, label):
    try:
        return list(fn())
    except Exception as e:  # noqa
        log(f"  ! {label}: {str(e)[:120]}")
        return []


def collect_network(cred, subs):
    net = {k: [] for k in ["vnets", "subnets", "peerings", "gateways", "firewalls", "nsgs",
                           "route_tables", "load_balancers", "app_gateways", "private_endpoints",
                           "public_ips", "nat_gateways", "expressroute"]}
    for sub in subs:
        sid, sname = sub.subscription_id, sub.display_name
        log(f"Network scan: {sname}")
        nc = NetworkManagementClient(cred, sid)
        sub_env = env_from(getattr(sub, "tags", None), sname) or UNCLASSIFIED
        base = {"Subscription": sname, "Environment": sub_env}
        rgs = set()

        for v in safe(nc.virtual_networks.list_all, "vnets"):
            rg = rg_of(v.id)
            rgs.add(rg)
            env = env_from(v.tags, v.name) or sub_env
            net["vnets"].append({**base, "Environment": env, "Name": v.name, "ResourceGroup": rg, "Location": v.location,
                                 "AddressSpace": ", ".join(v.address_space.address_prefixes or []) if v.address_space else "",
                                 "Subnets": len(v.subnets or []), "Peerings": len(v.virtual_network_peerings or []),
                                 "DdosProtection": bool(v.enable_ddos_protection), "Id": v.id})
            for s in v.subnets or []:
                prefixes = s.address_prefixes or ([s.address_prefix] if s.address_prefix else [])
                net["subnets"].append({**base, "Environment": env, "VNet": v.name, "Subnet": s.name,
                                       "AddressPrefix": ", ".join(prefixes),
                                       "NSG": tail(s.network_security_group.id) if s.network_security_group else "NONE",
                                       "RouteTable": tail(s.route_table.id) if s.route_table else "",
                                       "NatGateway": tail(s.nat_gateway.id) if s.nat_gateway else "",
                                       "PrivateEndpoints": len(s.private_endpoints or [])})
            for p in v.virtual_network_peerings or []:
                net["peerings"].append({**base, "Environment": env, "FromVNet": v.name, "FromId": v.id,
                                        "ToVNet": tail(p.remote_virtual_network.id) if p.remote_virtual_network else "",
                                        "ToId": p.remote_virtual_network.id if p.remote_virtual_network else "",
                                        "State": str(enum_val(p.peering_state)),
                                        "AllowForwardedTraffic": p.allow_forwarded_traffic,
                                        "AllowGatewayTransit": p.allow_gateway_transit,
                                        "UseRemoteGateways": p.use_remote_gateways})

        for rg in sorted(r for r in rgs if r):
            for g in safe(lambda: nc.virtual_network_gateways.list(rg), f"gateways {rg}"):
                sn = g.ip_configurations[0].subnet.id if g.ip_configurations and g.ip_configurations[0].subnet else ""
                net["gateways"].append({**base, "Name": g.name, "ResourceGroup": rg, "Type": str(enum_val(g.gateway_type)),
                                        "VpnType": str(enum_val(g.vpn_type) or ""), "Sku": str(enum_val(g.sku.name)) if g.sku else "",
                                        "VNet": tail(vnet_id_from_subnet_id(sn)), "VNetId": vnet_id_from_subnet_id(sn)})

        simple = [
            ("firewalls", nc.azure_firewalls.list_all, lambda x: {"Sku": x.sku.tier if x.sku else "", "Policy": tail(x.firewall_policy.id) if x.firewall_policy else ""}),
            ("nsgs", nc.network_security_groups.list_all, lambda x: {"Rules": len(x.security_rules or []),
                                                                      "AttachedSubnets": len(x.subnets or [])}),
            ("route_tables", nc.route_tables.list_all, lambda x: {"Routes": len(x.routes or [])}),
            ("load_balancers", nc.load_balancers.list_all, lambda x: {"Sku": x.sku.name if x.sku else ""}),
            ("app_gateways", nc.application_gateways.list_all, lambda x: {"Sku": x.sku.name if x.sku else ""}),
            ("private_endpoints", nc.private_endpoints.list_all, lambda x: {"Subnet": tail(x.subnet.id) if x.subnet else ""}),
            ("public_ips", nc.public_ip_addresses.list_all, lambda x: {"IP": x.ip_address, "Sku": x.sku.name if x.sku else "",
                                                                        "Attached": "Yes" if x.ip_configuration or x.nat_gateway else "No"}),
            ("nat_gateways", nc.nat_gateways.list_all, lambda x: {}),
            ("expressroute", nc.express_route_circuits.list_all, lambda x: {"Provider": getattr(x.service_provider_properties, "service_provider_name", "")}),
        ]
        for key, fn, extra in simple:
            for x in safe(fn, key):
                net[key].append({**base, "Name": x.name, "ResourceGroup": rg_of(x.id), "Location": x.location, **extra(x)})
    return net


def mermaid(net):
    def nid(s):
        return "n_" + re.sub(r"\W", "_", (s or "").lower())

    def esc(s):
        return str(s).replace('"', "'")

    lines = ["graph LR"]
    by_sub = defaultdict(list)
    ids = set()
    for v in net["vnets"]:
        by_sub[v["Subscription"]].append(v)
        ids.add(v["Id"].lower())
    for i, (sub, vs) in enumerate(by_sub.items()):
        lines.append(f'  subgraph S{i}["{esc(sub)}"]')
        for v in vs:
            lines.append(f'    {nid(v["Id"])}["{esc(v["Name"])}<br/>{esc(v["AddressSpace"])}<br/>{esc(v["Environment"])}"]')
        lines.append("  end")
    seen = set()
    for p in net["peerings"]:
        a, b = p["FromId"].lower(), p["ToId"].lower()
        key = tuple(sorted((a, b)))
        if key in seen or not b:
            continue
        seen.add(key)
        if b not in ids:  # peered VNet outside scanned subscriptions
            lines.append(f'  {nid(b)}["{esc(p["ToVNet"])} (external)"]:::ext')
        arrow = "<-->" if p["State"] == "Connected" else "-.-"
        lines.append(f"  {nid(a)} {arrow} {nid(b)}")
    for g in net["gateways"]:
        gid = nid("gw_" + g["Name"])
        lines.append(f'  {gid}{{{{"{esc(g["Type"])} GW: {esc(g["Name"])}"}}}}:::gw')
        if g["VNetId"]:
            lines.append(f'  {gid} --- {nid(g["VNetId"])}')
    for f in net["firewalls"]:
        lines.append(f'  {nid("fw_" + f["Name"])}(["Firewall: {esc(f["Name"])}"]):::fw')
    lines += ["  classDef ext stroke-dasharray: 5 5;", "  classDef gw fill:#fff3cd,stroke:#b8860b;",
              "  classDef fw fill:#f8d7da,stroke:#b02a37;"]
    return "\n".join(lines)


# ----------------------------------------------------------------------------- summary
def build_summary(users, access, sp_count, net, env_filter):
    ulist = list(users.values())
    scoped_ids = {a["UserId"] for a in access}
    s = {
        "generated": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "env_filter": env_filter or "All environments",
        "total_users": len(ulist),
        "enabled": sum(u["Enabled"] for u in ulist),
        "disabled": sum(not u["Enabled"] for u in ulist),
        "members": sum(u["UserType"] == "Member" for u in ulist),
        "guests": sum(u["UserType"] == "Guest" for u in ulist),
        "synced": sum(u["SyncedFromOnPrem"] for u in ulist),
        "cloud_only": sum(not u["SyncedFromOnPrem"] for u in ulist),
        "stale": sum(1 for u in ulist if u["Enabled"] and (u["DaysSinceSignIn"] or 0) > STALE_DAYS),
        "no_azure_access": sum(1 for u in ulist if u["Id"] not in scoped_ids),
        "with_azure_access": len(scoped_ids),
        "disabled_with_access": len({a["UserId"] for a in access if not a["Enabled"]}),
        "guests_with_access": len({a["UserId"] for a in access if a["UserType"] == "Guest"}),
        "privileged_users": len({a["UserId"] for a in access if a["Role"] in PRIVILEGED_ROLES}),
        "owners": len({a["UserId"] for a in access if a["Role"] == "Owner"}),
    }
    env = defaultdict(lambda: {"users": set(), "guests": set(), "privileged": set(), "assignments": 0})
    for a in access:
        e = env[a["Environment"]]
        e["users"].add(a["UserId"])
        e["assignments"] += 1
        if a["UserType"] == "Guest":
            e["guests"].add(a["UserId"])
        if a["Role"] in PRIVILEGED_ROLES:
            e["privileged"].add(a["UserId"])
    s["by_env"] = [{"Environment": k, "Users": len(v["users"]), "Guests": len(v["guests"]),
                    "PrivilegedUsers": len(v["privileged"]), "RoleAssignments": v["assignments"],
                    "ServicePrincipalAssignments": sp_count.get(k, 0)}
                   for k, v in sorted(env.items(), key=lambda kv: -len(kv[1]["users"]))]
    s["net"] = {
        "VNets": len(net["vnets"]), "Subnets": len(net["subnets"]), "Peerings": len(net["peerings"]),
        "VPN/ER Gateways": len(net["gateways"]), "ExpressRoute circuits": len(net["expressroute"]),
        "Azure Firewalls": len(net["firewalls"]), "NSGs": len(net["nsgs"]), "Route tables": len(net["route_tables"]),
        "Load balancers": len(net["load_balancers"]), "App gateways": len(net["app_gateways"]),
        "Private endpoints": len(net["private_endpoints"]), "Public IPs": len(net["public_ips"]),
        "NAT gateways": len(net["nat_gateways"]),
    }
    skip = ("GatewaySubnet", "AzureFirewallSubnet", "AzureBastionSubnet", "AzureFirewallManagementSubnet", "RouteServerSubnet")
    s["subnets_no_nsg"] = sum(1 for x in net["subnets"] if x["NSG"] == "NONE" and x["Subnet"] not in skip)
    s["unattached_pips"] = sum(1 for x in net["public_ips"] if x.get("Attached") == "No")
    s["vnets_isolated"] = sum(1 for v in net["vnets"] if v["Peerings"] == 0)
    s["peerings_not_connected"] = sum(1 for p in net["peerings"] if p["State"] != "Connected")
    s["env_counts_net"] = dict(Counter(v["Environment"] for v in net["vnets"]))
    return s


# ----------------------------------------------------------------------------- outputs
def write_excel(path, summary, users, access, net):
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    head = PatternFill("solid", fgColor="1F4E78")

    def put(ws, rows, start_row=1):
        if not rows:
            return
        cols = list(rows[0].keys())
        for c, name in enumerate(cols, 1):
            cell = ws.cell(start_row, c, name)
            cell.font, cell.fill = Font(bold=True, color="FFFFFF"), head
        for r, row in enumerate(rows, start_row + 1):
            for c, name in enumerate(cols, 1):
                v = row[name]
                ws.cell(r, c, v if isinstance(v, (int, float, bool, type(None))) else str(v))
        for c, name in enumerate(cols, 1):
            width = max([len(str(name))] + [len(str(r[name])) for r in rows[:300]])
            ws.column_dimensions[get_column_letter(c)].width = min(width + 2, 60)
        ws.freeze_panes = ws.cell(start_row + 1, 1)
        ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(cols))}{start_row + len(rows)}"

    kv = [("Report generated", summary["generated"]), ("Scope", summary["env_filter"]),
          ("Total Entra ID users", summary["total_users"]), ("Enabled", summary["enabled"]),
          ("Disabled", summary["disabled"]), ("Members", summary["members"]), ("Guests", summary["guests"]),
          ("Synced from on-prem AD", summary["synced"]), ("Cloud-only", summary["cloud_only"]),
          (f"Enabled but no sign-in > {STALE_DAYS} days", summary["stale"]),
          ("Users with Azure RBAC access", summary["with_azure_access"]),
          ("Users with NO Azure RBAC access", summary["no_azure_access"]),
          ("Privileged users (Owner/Contributor/UAA)", summary["privileged_users"]),
          ("Guests with Azure access", summary["guests_with_access"]),
          ("Disabled users still holding access", summary["disabled_with_access"])]
    kv += [(f"Network: {k}", v) for k, v in summary["net"].items()]
    kv += [("Subnets without NSG", summary["subnets_no_nsg"]), ("Unattached public IPs", summary["unattached_pips"]),
           ("VNets with no peering", summary["vnets_isolated"])]
    for i, (k, v) in enumerate(kv, 1):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 24

    sheets = [("Users_By_Environment", summary["by_env"]), ("All_Users", list(users.values())),
              ("User_Access_Detail", access), ("VNets", net["vnets"]), ("Subnets", net["subnets"]),
              ("Peerings", net["peerings"]), ("Gateways", net["gateways"]), ("Firewalls", net["firewalls"]),
              ("NSGs", net["nsgs"]), ("RouteTables", net["route_tables"]), ("LoadBalancers", net["load_balancers"]),
              ("AppGateways", net["app_gateways"]), ("PrivateEndpoints", net["private_endpoints"]),
              ("PublicIPs", net["public_ips"])]
    for name, rows in sheets:
        w = wb.create_sheet(name)
        put(w, rows)
    wb.save(path)


def html_table(rows, cols=None):
    if not rows:
        return "<p class='muted'>No data</p>"
    cols = cols or list(rows[0].keys())
    h = "".join(f"<th>{html.escape(c)}</th>" for c in cols)
    b = "".join("<tr>" + "".join(f"<td>{html.escape(str(r.get(c, '')))}</td>" for c in cols) + "</tr>" for r in rows)
    return f"<table><thead><tr>{h}</tr></thead><tbody>{b}</tbody></table>"


def write_html(path, s, net, diagram):
    def card(label, value, cls=""):
        return f"<div class='card {cls}'><div class='v'>{value}</div><div class='l'>{html.escape(label)}</div></div>"

    cards = "".join([
        card("Total Entra ID users", s["total_users"]), card("Enabled", s["enabled"]),
        card("Disabled", s["disabled"]), card("Guests", s["guests"], "warn" if s["guests"] else ""),
        card("Synced from on-prem", s["synced"]), card("Cloud-only", s["cloud_only"]),
        card("Users with Azure access", s["with_azure_access"]),
        card("Privileged (Owner/Contrib/UAA)", s["privileged_users"], "warn"),
    ])
    ncards = "".join(card(k, v) for k, v in s["net"].items())

    findings = []
    if s["stale"]:
        findings.append(f"{s['stale']} enabled accounts have not signed in for more than {STALE_DAYS} days.")
    if s["disabled_with_access"]:
        findings.append(f"{s['disabled_with_access']} disabled accounts still hold Azure role assignments - remove them.")
    if s["guests_with_access"]:
        findings.append(f"{s['guests_with_access']} guest (external) users hold Azure role assignments - review business need.")
    if s["owners"]:
        findings.append(f"{s['owners']} users hold the Owner role - apply least privilege / PIM.")
    if s["subnets_no_nsg"]:
        findings.append(f"{s['subnets_no_nsg']} subnets have no NSG attached.")
    if s["unattached_pips"]:
        findings.append(f"{s['unattached_pips']} public IPs are not attached to any resource (cost + attack surface).")
    if s["vnets_isolated"]:
        findings.append(f"{s['vnets_isolated']} VNets have no peering (confirm they are intentionally isolated).")
    if s["peerings_not_connected"]:
        findings.append(f"{s['peerings_not_connected']} VNet peerings are not in 'Connected' state.")
    flist = "".join(f"<li>{html.escape(f)}</li>" for f in findings) or "<li>No notable findings.</li>"

    page = """<!doctype html><html><head><meta charset="utf-8"><title>Azure Identity &amp; Network Summary</title>
<style>
:root{--bg:#fff;--fg:#1d2733;--muted:#667;--card:#f2f6fa;--line:#d9e1ea;--accent:#1f4e78;--warn:#fff4e0}
@media (prefers-color-scheme:dark){:root{--bg:#14181d;--fg:#e6ebf0;--muted:#9aa7b4;--card:#1d242c;--line:#2d3741;--accent:#6fb1e8;--warn:#3a2f18}}
body{font-family:Segoe UI,Arial,sans-serif;background:var(--bg);color:var(--fg);margin:0;padding:32px;max-width:1200px;margin:auto}
h1{color:var(--accent);margin-bottom:4px}h2{border-bottom:2px solid var(--line);padding-bottom:6px;margin-top:36px;color:var(--accent)}
.muted{color:var(--muted)}.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:12px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px}.card.warn{background:var(--warn)}
.v{font-size:28px;font-weight:700}.l{font-size:12px;color:var(--muted)}
table{border-collapse:collapse;width:100%;font-size:13px;margin-top:10px}th,td{border:1px solid var(--line);padding:6px 8px;text-align:left}
th{background:var(--accent);color:#fff}li{margin:6px 0}.diagram{overflow:auto;border:1px solid var(--line);border-radius:10px;padding:10px}
</style></head><body>
<h1>Azure Identity &amp; Network Summary</h1>
<div class="muted">Generated __GEN__ &middot; Scope: __SCOPE__</div>
<h2>1. Identity (Microsoft Entra ID)</h2><div class="grid">__CARDS__</div>
<h2>2. Users by Environment</h2>
<p class="muted">Environment is derived from Azure RBAC assignments (direct + group-based) using subscription / resource group tags or names.
A user with access in several environments is counted in each.</p>
__ENVTABLE__
<h2>3. Network Topology</h2><div class="grid">__NCARDS__</div>
<h3>VNets</h3>__VNETS__
<h3>Topology diagram</h3><div class="diagram"><pre class="mermaid">__DIAGRAM__</pre></div>
<h2>4. Key Findings &amp; Recommendations</h2><ul>__FINDINGS__</ul>
<p class="muted">Full detail (every user, role assignment, subnet, peering) is in the accompanying Excel workbook.</p>
<script type="module">import mermaid from "https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.esm.min.mjs";
mermaid.initialize({startOnLoad:true,securityLevel:"loose"});</script>
</body></html>"""
    vnet_cols = ["Subscription", "Environment", "Name", "Location", "AddressSpace", "Subnets", "Peerings"]
    for k, v in {"__GEN__": s["generated"], "__SCOPE__": html.escape(s["env_filter"]), "__CARDS__": cards,
                 "__ENVTABLE__": html_table(s["by_env"]), "__NCARDS__": ncards,
                 "__VNETS__": html_table(net["vnets"], vnet_cols), "__DIAGRAM__": html.escape(diagram),
                 "__FINDINGS__": flist}.items():
        page = page.replace(k, v)
    with open(path, "w", encoding="utf-8") as f:
        f.write(page)


# ----------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Entra ID users + network topology + management report")
    ap.add_argument("--subscriptions", nargs="*", help="Subscription IDs (default: all accessible)")
    ap.add_argument("--env", help="Only report users with access in this environment (e.g. prod)")
    ap.add_argument("--no-signin", action="store_true", help="Skip last sign-in lookup")
    ap.add_argument("--skip-network", action="store_true")
    ap.add_argument("--out", default="azure_report_output", help="Output folder")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)

    # Cloud Shell / local az login: use the signed-in Azure CLI session first
    try:
        cred = AzureCliCredential()
        cred.get_token("https://management.azure.com/.default")
    except Exception:  # noqa
        cred = DefaultAzureCredential()
    graph = Graph(cred)

    subs = list(SubscriptionClient(cred).subscriptions.list())
    if a.subscriptions:
        subs = [s for s in subs if s.subscription_id in a.subscriptions]
    if not subs:
        sys.exit("No subscriptions found / accessible.")
    log(f"{len(subs)} subscription(s) in scope")

    users = collect_users(graph, not a.no_signin)
    access, sp_count = collect_access(cred, graph, subs, users)

    env_filter = None
    if a.env:
        want = normalise_env(a.env) or a.env.title()
        env_filter = want
        access = [r for r in access if r["Environment"].lower() == want.lower()]
        keep = {r["UserId"] for r in access}
        users = {k: v for k, v in users.items() if k in keep}
        log(f"Filtered to environment '{want}': {len(users)} users")

    net = {k: [] for k in ["vnets", "subnets", "peerings", "gateways", "firewalls", "nsgs", "route_tables",
                           "load_balancers", "app_gateways", "private_endpoints", "public_ips", "nat_gateways", "expressroute"]}
    if not a.skip_network:
        net = collect_network(cred, subs)
        if env_filter:
            for k in net:
                net[k] = [x for x in net[k] if x.get("Environment", "").lower() == env_filter.lower()]

    summary = build_summary(users, access, sp_count, net, env_filter)
    diagram = mermaid(net)

    write_excel(os.path.join(a.out, "azure_identity_network_report.xlsx"), summary, users, access, net)
    write_html(os.path.join(a.out, "management_summary.html"), summary, net, diagram)
    with open(os.path.join(a.out, "raw_data.json"), "w", encoding="utf-8") as f:
        json.dump({"summary": summary, "users": list(users.values()), "access": access, "network": net}, f, indent=2, default=str)
    with open(os.path.join(a.out, "topology.mmd"), "w", encoding="utf-8") as f:
        f.write(diagram)

    log("Done. Files in: " + os.path.abspath(a.out))
    print(f"\nTotal Entra ID users : {summary['total_users']}")
    for e in summary["by_env"]:
        print(f"  {e['Environment']:<15} users={e['Users']:<6} privileged={e['PrivilegedUsers']}")
    print(f"VNets: {summary['net']['VNets']}  Subnets: {summary['net']['Subnets']}  Peerings: {summary['net']['Peerings']}")


if __name__ == "__main__":
    main()
