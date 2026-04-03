#!/usr/bin/env python3
"""
BPDU Guard & Storm Control Auditor
Best Practice Extractor for Juniper Mist Wired Assurance

Audits stp_edge (BPDU guard) and storm_control configuration across all
network templates that have sites assigned for any list of Mist org_ids.

Algorithm:
  Phase 1 (Discovery): For each org, paginate sites to find distinct
    networktemplate_ids and count sites per template.
  Phase 2 (Estimate): Calculate total API calls needed, show estimate,
    ask user to confirm. Warn if >5000 (hourly limit).
  Phase 3 (Audit): Pull each template config, analyze port_usages for
    stp_edge and storm_control.
  Phase 4 (Output): Write Excel with 3 tabs: Detail, Org Summary, Gaps.

Usage:
  pip install requests openpyxl
  python3 bpdu_guard_auditor.py
"""

import sys
import time
import math
import re
import os
import getpass
from collections import defaultdict, OrderedDict
from datetime import datetime

try:
    import requests
except ImportError:
    print("Missing dependency: requests\n  pip install requests")
    sys.exit(1)
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    print("Missing dependency: openpyxl\n  pip install openpyxl")
    sys.exit(1)


CLOUD_URLS = {
    "1":  "https://api.mist.com",
    "2":  "https://api.gc1.mist.com",
    "3":  "https://api.gc2.mist.com",
    "4":  "https://api.gc3.mist.com",
    "5":  "https://api.gc4.mist.com",
    "6":  "https://api.gc5.mist.com",
    "7":  "https://api.gc6.mist.com",
    "8":  "https://api.gc7.mist.com",
    "9":  "https://api.ac2.mist.com",
    "10": "https://api.ac5.mist.com",
    "11": "https://api.ac6.mist.com",
    "12": "https://api.eu.mist.com",
}
PAGE_SIZE = 200
API_LIMIT_PER_HOUR = 5000
SAFE_THRESHOLD = 4500  # start throttling at this count


# ── Rate limiter ─────────────────────────────────────────────────────────────

class RateLimiter:
    """Track API calls and throttle to stay under 5000/hr."""

    def __init__(self):
        self.timestamps = []
        self.total_calls = 0

    def wait_if_needed(self):
        now = time.time()
        cutoff = now - 3600
        self.timestamps = [t for t in self.timestamps if t > cutoff]
        if len(self.timestamps) >= SAFE_THRESHOLD:
            oldest = self.timestamps[0]
            sleep_for = oldest - cutoff + 1
            print(f"\n  ** Rate limit: {len(self.timestamps)} calls in last hour. "
                  f"Sleeping {sleep_for:.0f}s **", flush=True)
            time.sleep(sleep_for)

    def record(self):
        self.timestamps.append(time.time())
        self.total_calls += 1


rate = RateLimiter()


# ── API helpers ──────────────────────────────────────────────────────────────

def api_get(session, base_url, path, params=None):
    rate.wait_if_needed()
    url = f"{base_url}{path}"
    resp = session.get(url, params=params, timeout=30)
    rate.record()
    if resp.status_code == 429:
        retry = int(resp.headers.get("Retry-After", 10))
        print(f"\n  429 rate limited, waiting {retry}s...", end="", flush=True)
        time.sleep(retry)
        resp = session.get(url, params=params, timeout=30)
        rate.record()
    resp.raise_for_status()
    return resp.json()


def paginate_sites(session, base_url, org_id):
    """Return list of (site_name, networktemplate_id_or_None)."""
    sites = []
    page = 1
    while True:
        data = api_get(session, base_url, f"/api/v1/orgs/{org_id}/sites",
                       {"limit": PAGE_SIZE, "page": page})
        for s in data:
            sites.append((s.get("name", ""), s.get("networktemplate_id")))
        if len(data) < PAGE_SIZE:
            break
        page += 1
    return sites


def get_template(session, base_url, org_id, tid):
    return api_get(session, base_url, f"/api/v1/orgs/{org_id}/networktemplates/{tid}")


def get_org_name(session, base_url, org_id):
    try:
        data = api_get(session, base_url, f"/api/v1/orgs/{org_id}")
        return data.get("name", org_id[:8])
    except Exception:
        return org_id[:8]


def get_vc_masters(session, base_url, org_id):
    """Get VC masters with vc_mac set. Returns list of {vc_mac, site_id, name, model, members}."""
    vcs = []
    params = {"limit": 1000, "type": "switch", "master": "true", "vc_mac": "true"}
    url = f"/api/v1/orgs/{org_id}/inventory/search"
    while True:
        data = api_get(session, base_url, url, params)
        results = data if isinstance(data, list) else data.get("results", data.get("items", []))
        for d in results:
            vc_mac = d.get("vc_mac")
            site_id = d.get("site_id")
            if vc_mac and site_id:
                vcs.append({
                    "vc_mac": vc_mac,
                    "site_id": site_id,
                    "name": d.get("name", vc_mac),
                    "model": d.get("model", ""),
                    "members": len(d.get("members", [])),
                })
        # Cursor-based pagination
        next_cursor = data.get("next") or data.get("next_cursor") if isinstance(data, dict) else None
        if not next_cursor or not results:
            break
        # next_cursor is a relative URL like "?page=2&limit=1000&..."
        url = f"/api/v1/orgs/{org_id}/inventory/search{next_cursor}" if next_cursor.startswith("?") else next_cursor
        params = None  # params are embedded in the cursor URL
    return vcs


def get_all_switches(session, base_url, org_id):
    """Get all switches from inventory. Returns list of {mac, name, model, version, site_id, status}."""
    switches = []
    params = {"limit": 1000, "type": "switch"}
    url = f"/api/v1/orgs/{org_id}/inventory/search"
    while True:
        data = api_get(session, base_url, url, params)
        results = data if isinstance(data, list) else data.get("results", data.get("items", []))
        for d in results:
            switches.append({
                "mac": d.get("mac", ""),
                "name": d.get("name", ""),
                "model": d.get("model", ""),
                "version": d.get("version", ""),
                "site_id": d.get("site_id", ""),
                "status": d.get("status", ""),
            })
        next_cursor = data.get("next") or data.get("next_cursor") if isinstance(data, dict) else None
        if not next_cursor or not results:
            break
        url = f"/api/v1/orgs/{org_id}/inventory/search{next_cursor}" if next_cursor.startswith("?") else next_cursor
        params = None
    return switches


def is_cisco_excluded(hostname):
    """Return True if this Cisco device should be excluded (phone or AP)."""
    if not hostname:
        return False
    h = hostname.upper()
    if h.startswith("SEP"):
        return True
    if "AP" in h:
        return True
    return False


def get_cisco_wired_clients(session, base_url, org_id):
    """Get Cisco wired clients, excluding phones (SEP*) and APs (contains AP).
    Uses device_mac_port with latest 'when' timestamp to identify Juniper switch."""
    clients = []
    params = {"mfg": "Cisco*", "limit": 1000}
    url = f"/api/v1/orgs/{org_id}/wired_clients/search"
    while True:
        data = api_get(session, base_url, url, params)
        results = data if isinstance(data, list) else data.get("results", data.get("items", []))
        for c in results:
            manufacture = c.get("manufacture", "")
            if not manufacture.startswith("Cisco"):
                continue
            hostname = c.get("last_hostname", "") or ""
            if not hostname:
                hostnames = c.get("hostname", [])
                hostname = hostnames[0] if hostnames else ""
            if is_cisco_excluded(hostname):
                continue
            # Find the latest device_mac_port entry by "when" timestamp
            dmp_list = c.get("device_mac_port", [])
            juniper_mac = c.get("last_device_mac", "")
            port_id = c.get("last_port_id", "")
            if dmp_list:
                latest = max(dmp_list, key=lambda x: x.get("when", ""))
                juniper_mac = latest.get("device_mac", juniper_mac)
                port_id = latest.get("port_id", port_id)
            clients.append({
                "mac": c.get("mac", ""),
                "hostname": hostname,
                "manufacture": manufacture,
                "port_id": port_id,
                "juniper_mac": juniper_mac,
                "site_id": c.get("site_id", ""),
            })
        next_cursor = data.get("next") or data.get("next_cursor") if isinstance(data, dict) else None
        if not next_cursor or not results:
            break
        url = f"/api/v1/orgs/{org_id}/wired_clients/search{next_cursor}" if next_cursor.startswith("?") else next_cursor
        params = None
    return clients


BASELINE_VERSION = (23, 4, 2, 4)  # 23.4R2-S4
VERSION_RE = re.compile(r"(\d+)\.(\d+)R(\d+)(?:-S(\d+))?(?:\.(\d+))?")


def parse_junos_version(ver_str):
    """Parse Junos version string. Returns (major, minor, release, service_or_None) or None if unparseable."""
    if not ver_str:
        return None
    m = VERSION_RE.search(ver_str)
    if not m:
        return None
    major, minor, release = int(m.group(1)), int(m.group(2)), int(m.group(3))
    service = int(m.group(4)) if m.group(4) else None
    return (major, minor, release, service)


def classify_firmware(ver_str):
    """Classify firmware vs baseline 23.4R2-S4.
    Returns: 'current', 'outdated', 'non-sx', 'unknown'."""
    parsed = parse_junos_version(ver_str)
    if parsed is None:
        return "unknown"
    major, minor, release, service = parsed
    if service is None:
        return "non-sx"
    ver_tuple = (major, minor, release, service)
    if ver_tuple >= BASELINE_VERSION:
        return "current"
    return "outdated"


def check_vc_preprovisioned(session, base_url, site_id, vc_mac):
    """Check if a VC is preprovisioned. Returns True/False/None (error)."""
    device_id = f"00000000-0000-0000-1000-{vc_mac}"
    try:
        data = api_get(session, base_url,
                       f"/api/v1/sites/{site_id}/devices/{device_id}/vc")
        config_type = ""
        if isinstance(data, dict):
            config_type = data.get("config_type", "")
        return config_type == "preprovisioned"
    except Exception:
        return None


def check_vstp_configured(session, base_url, site_id, mac):
    """Check if VSTP is configured on a switch by searching config_cmd for 'vstp'.
    Returns True/False/None (error)."""
    device_id = f"00000000-0000-0000-1000-{mac}"
    try:
        data = api_get(session, base_url,
                       f"/api/v1/sites/{site_id}/devices/{device_id}/config_cmd")
        if isinstance(data, dict):
            config_str = str(data)
        elif isinstance(data, str):
            config_str = data
        elif isinstance(data, list):
            config_str = " ".join(str(item) for item in data)
        else:
            config_str = str(data)
        return "vstp" in config_str.lower()
    except Exception:
        return None


def get_poe_ports(session, base_url, org_id, switch_mac):
    """Get set of port_ids that have PoE active (power_draw > 0) for a switch.
    Returns set of port_id strings."""
    poe_ports = set()
    params = {"mac": switch_mac, "limit": 1000}
    url = f"/api/v1/orgs/{org_id}/stats/ports/search"
    while True:
        try:
            data = api_get(session, base_url, url, params)
            results = data.get("results", data.get("data", []))
            for p in results:
                if p.get("poe_on") or (p.get("power_draw") or 0) > 0:
                    poe_ports.add(p.get("port_id", ""))
            next_cursor = data.get("next") or data.get("next_cursor")
            if not next_cursor or not results:
                break
            url = f"/api/v1/orgs/{org_id}/stats/ports/search{next_cursor}" if next_cursor.startswith("?") else next_cursor
            params = None
        except Exception:
            break
    return poe_ports


# ── Analysis ─────────────────────────────────────────────────────────────────

def analyze_port_usages(port_usages):
    rows = []
    if not port_usages:
        return rows
    for name, cfg in port_usages.items():
        mode = cfg.get("mode", "access")
        if mode == "dynamic":
            continue
        sc = cfg.get("storm_control", {})
        has_storm = bool(sc) if isinstance(sc, dict) else False
        rows.append({
            "name": name,
            "mode": mode,
            "stp_edge": cfg.get("stp_edge", False),
            "storm_control": has_storm,
            "port_auth": cfg.get("port_auth") or "",
            "has_dot1x": (cfg.get("port_auth") or "") == "dot1x",
            "mac_auth": cfg.get("enable_mac_auth", False) or False,
            "description": cfg.get("description", ""),
        })
    return rows


# ── HTML report ──────────────────────────────────────────────────────────────

def build_html_report(results, path, total_api_calls):
    ts = datetime.now().strftime("%B %d, %Y at %H:%M")

    # Pre-compute global totals
    g_orgs = len(results)
    g_templates = sum(len(o["templates"]) for o in results)
    g_sites = sum(t["sites"] for o in results for t in o["templates"])
    g_bt, g_bf, g_st, g_sf = 0, 0, 0, 0
    for o in results:
        for t in o["templates"]:
            for p in t["analyzed"]:
                if p["mode"] == "access":
                    g_bt += 1 if p["stp_edge"] else 0
                    g_bf += 1 if not p["stp_edge"] else 0
                    g_st += 1 if p["storm_control"] else 0
                    g_sf += 1 if not p["storm_control"] else 0
    g_total = g_bt + g_bf
    g_bpct = round(g_bt / g_total * 100) if g_total else 0
    g_spct = round(g_st / g_total * 100) if g_total else 0
    g_vc_pre = sum(1 for o in results for v in o.get("vc_results", []) if v["preprovisioned"] is True)
    g_vc_not = sum(1 for o in results for v in o.get("vc_results", []) if v["preprovisioned"] is False)
    g_vc_total = g_vc_pre + g_vc_not
    g_vpct = round(g_vc_pre / g_vc_total * 100) if g_vc_total else 0
    g_vmac = sum(1 for o in results for v in o.get("vc_results", []) if v.get("virtual_mac"))
    g_vmac_not = g_vc_total - g_vmac
    g_vmacpct = round(g_vmac / g_vc_total * 100) if g_vc_total else 0
    g_pr_total = sum(len(o["templates"]) for o in results)
    g_pr_yes = sum(1 for o in results for t in o["templates"] if t.get("protect_re"))
    g_pr_no = g_pr_total - g_pr_yes
    g_prpct = round(g_pr_yes / g_pr_total * 100) if g_pr_total else 0
    g_fw_cur = sum(1 for o in results for f in o.get("fw_results", []) if f["classification"] == "current")
    g_fw_out = sum(1 for o in results for f in o.get("fw_results", []) if f["classification"] == "outdated")
    g_fw_nsx = sum(1 for o in results for f in o.get("fw_results", []) if f["classification"] == "non-sx")
    g_fw_total = g_fw_cur + g_fw_out + g_fw_nsx
    g_fwpct = round(g_fw_cur / g_fw_total * 100) if g_fw_total else 0
    g_vstp_orgs = sum(1 for o in results if o.get("vstp_results"))
    g_vstp_cisco = sum(len(o.get("vstp_results", [])) for o in results)

    def pct_color(v):
        if v >= 75: return "#16a34a"
        if v >= 50: return "#ca8a04"
        return "#dc2626"

    def badge(val, is_good):
        bg = "#dcfce7" if is_good else "#fee2e2"
        fg = "#166534" if is_good else "#991b1b"
        return f'<span style="background:{bg};color:{fg};padding:2px 8px;border-radius:10px;font-size:12px;font-weight:600">{val}</span>'

    def bar_html(true_count, total_count, color_good="#22c55e", color_bad="#ef4444"):
        if total_count == 0:
            return '<div style="height:8px;border-radius:4px;background:#e5e7eb;width:100%"></div>'
        pct = round(true_count / total_count * 100)
        return (f'<div style="height:8px;border-radius:4px;background:{color_bad};width:100%;overflow:hidden">'
                f'<div style="height:100%;width:{pct}%;background:{color_good};border-radius:4px"></div></div>')

    # Build per-org sections
    org_sections = []
    org_summary_rows = []
    gap_rows = []

    for o in results:
        org_name = o["org_name"]
        org_id = o["org_id"]
        bt, bf, st, sf = 0, 0, 0, 0
        sites = sum(t["sites"] for t in o["templates"])
        for t in o["templates"]:
            for p in t["analyzed"]:
                if p["mode"] == "access":
                    bt += 1 if p["stp_edge"] else 0
                    bf += 1 if not p["stp_edge"] else 0
                    st += 1 if p["storm_control"] else 0
                    sf += 1 if not p["storm_control"] else 0
        total = bt + bf
        bpct = round(bt / total * 100) if total else 0
        spct = round(st / total * 100) if total else 0
        vcs = o.get("vc_results", [])
        vp = sum(1 for v in vcs if v["preprovisioned"] is True)
        vn = sum(1 for v in vcs if v["preprovisioned"] is False)
        vt = vp + vn
        vpct_org = round(vp / vt * 100) if vt else 0
        pr_y_org = sum(1 for t in o["templates"] if t.get("protect_re"))
        pr_n_org = len(o["templates"]) - pr_y_org
        pr_t_org = len(o["templates"])
        prpct_org = round(pr_y_org / pr_t_org * 100) if pr_t_org else 0
        fws = o.get("fw_results", [])
        fw_c = sum(1 for f in fws if f["classification"] == "current")
        fw_o = sum(1 for f in fws if f["classification"] == "outdated")
        fw_n = sum(1 for f in fws if f["classification"] == "non-sx")
        fw_t = fw_c + fw_o + fw_n
        fwpct_org = round(fw_c / fw_t * 100) if fw_t else 0
        vstp_list = o.get("vstp_results", [])
        vstp_sw = len(vstp_list)
        vstp_needed = vstp_sw > 0

        org_summary_rows.append(f"""<tr>
            <td style="font-weight:600">{org_name}</td>
            <td style="text-align:center">{len(o['templates'])}</td>
            <td style="text-align:center">{sites:,}</td>
            <td style="text-align:center">{total}</td>
            <td style="text-align:center">{badge(bt, True)} / {badge(bf, False)}</td>
            <td style="width:120px">{bar_html(bt, total)}</td>
            <td style="text-align:center;font-weight:600;color:{pct_color(bpct)}">{bpct}%</td>
            <td style="text-align:center">{badge(st, True)} / {badge(sf, False)}</td>
            <td style="width:120px">{bar_html(st, total)}</td>
            <td style="text-align:center;font-weight:600;color:{pct_color(spct)}">{spct}%</td>
            <td style="text-align:center;font-weight:600;color:{pct_color(prpct_org)}">{pr_y_org}/{pr_t_org}</td>
            <td style="text-align:center">{badge(vp, True)} / {badge(vn, False)}</td>
            <td style="text-align:center;font-weight:600;color:{pct_color(vpct_org)}">{vpct_org}%</td>
            <td style="text-align:center;font-weight:600;color:{pct_color(fwpct_org)}">{fw_c}/{fw_t}</td>
            <td style="text-align:center">{badge(str(vstp_sw) + ' Cisco', not vstp_needed) if not vstp_needed else badge(str(vstp_sw) + ' Cisco', False)}</td>
        </tr>""")

        # Template detail rows for this org
        tmpl_rows = []
        for t in o["templates"]:
            pre_badge = badge("Yes", True) if t.get("protect_re") else badge("No", False)
            for p in t["analyzed"]:
                if p["mode"] != "access":
                    continue
                stp_badge = badge("Yes", True) if p["stp_edge"] else badge("No", False)
                sc_badge = badge("Yes", True) if p["storm_control"] else badge("No", False)
                dot1x = "Yes" if p["has_dot1x"] else ""
                mab = "Yes" if p["mac_auth"] else ""
                tmpl_rows.append(f"""<tr>
                    <td>{t['name']}</td><td style="text-align:center">{t['sites']}</td>
                    <td style="text-align:center">{pre_badge}</td>
                    <td style="font-family:monospace;font-size:13px">{p['name']}</td>
                    <td style="text-align:center">{stp_badge}</td>
                    <td style="text-align:center">{sc_badge}</td>
                    <td style="text-align:center">{dot1x}</td>
                    <td style="text-align:center">{mab}</td>
                    <td style="color:#6b7280;font-size:12px">{p['description']}</td>
                </tr>""")

                if not p["stp_edge"] or not p["storm_control"]:
                    gap_rows.append(f"""<tr>
                        <td>{org_name}</td><td>{t['name']}</td>
                        <td style="text-align:center">{t['sites']}</td>
                        <td style="font-family:monospace;font-size:13px">{p['name']}</td>
                        <td style="text-align:center">{stp_badge}</td>
                        <td style="text-align:center">{sc_badge}</td>
                        <td style="color:#6b7280;font-size:12px">{p['description']}</td>
                    </tr>""")

        tmpl_html = "\n".join(tmpl_rows) if tmpl_rows else '<tr><td colspan="9" style="text-align:center;color:#9ca3af;padding:20px">No access port profiles in templates</td></tr>'

        # VC preprovisioned + virtual MAC table for this org
        vc_rows = []
        for v in vcs:
            pre = v["preprovisioned"]
            pre_badge = badge("Yes", True) if pre is True else (badge("No", False) if pre is False else badge("Err", False))
            vmac = v.get("virtual_mac", False)
            vmac_badge = badge("Yes", True) if vmac else badge("No", False)
            vc_rows.append(f"""<tr>
                <td>{v['name']}</td><td>{v['model']}</td>
                <td style="text-align:center">{v['members']}</td>
                <td style="font-family:monospace;font-size:12px">{v['vc_mac']}</td>
                <td style="text-align:center">{pre_badge}</td>
                <td style="text-align:center">{vmac_badge}</td>
            </tr>""")
        if vc_rows:
            vc_html = f"""<div style="padding:12px 0 0;border-top:1px solid #e2e8f0;margin-top:4px">
                <div style="padding:4px 12px;font-size:13px;font-weight:600;color:#475569">Virtual chassis ({len(vc_rows)})</div>
                <table class="detail-table">
                    <thead><tr><th>VC name</th><th>Model</th><th>Members</th><th>VC MAC</th><th>Preprovisioned</th><th>Virtual MAC</th></tr></thead>
                    <tbody>{''.join(vc_rows)}</tbody>
                </table></div>"""
        else:
            vc_html = ""

        # Firmware table for this org — only show outdated and non-Sx
        fw_problem = [f for f in fws if f["classification"] in ("outdated", "non-sx")]
        if fw_problem:
            fw_rows_html = []
            for f in fw_problem:
                cls = f["classification"]
                cls_badge = badge("Non-Sx", False) if cls == "non-sx" else badge("Outdated", False)
                fw_rows_html.append(f"""<tr>
                    <td>{f['name']}</td><td>{f['model']}</td>
                    <td style="font-family:monospace;font-size:12px">{f['version']}</td>
                    <td style="text-align:center">{f['status']}</td>
                    <td style="text-align:center">{cls_badge}</td>
                </tr>""")
            fw_html = f"""<div style="padding:12px 0 0;border-top:1px solid #e2e8f0;margin-top:4px">
                <div style="padding:4px 12px;font-size:13px;font-weight:600;color:#dc2626">Firmware gaps ({len(fw_problem)} of {len(fws)} switches below 23.4R2-S4 or non-Sx)</div>
                <table class="detail-table">
                    <thead><tr><th>Switch</th><th>Model</th><th>Version</th><th>Status</th><th>Issue</th></tr></thead>
                    <tbody>{''.join(fw_rows_html)}</tbody>
                </table></div>"""
        else:
            fw_html = ""

        # VSTP — Cisco devices for this org, collapsed by Juniper switch
        if vstp_list:
            # Group by juniper_mac
            vstp_grouped = OrderedDict()
            for v in vstp_list:
                jm = v.get('juniper_mac', '')
                if jm not in vstp_grouped:
                    vstp_grouped[jm] = {
                        "juniper_name": v.get('juniper_name', jm),
                        "vstp_configured": v.get('vstp_configured'),
                        "cisco_devices": [],
                    }
                vstp_grouped[jm]["cisco_devices"].append({
                    "port_id": v["port_id"],
                    "hostname": v["hostname"],
                    "mac": v["mac"],
                })
            vstp_rows_html = []
            for jm, grp in vstp_grouped.items():
                vc = grp["vstp_configured"]
                vc_badge = badge("Yes", True) if vc is True else (badge("No", False) if vc is False else badge("?", False))
                cisco_lines = "<br>".join(
                    f'<span style="font-family:monospace;font-size:12px">{cd["port_id"]}</span> &rarr; {cd["hostname"] or "(no hostname)"} <span style="color:#9ca3af;font-size:11px">({cd["mac"]})</span>'
                    for cd in grp["cisco_devices"]
                )
                vstp_rows_html.append(f"""<tr>
                    <td style="font-weight:600;vertical-align:top">{grp['juniper_name']}</td>
                    <td>{cisco_lines}</td>
                    <td style="text-align:center;vertical-align:top">{len(grp['cisco_devices'])}</td>
                    <td style="text-align:center;vertical-align:top">{vc_badge}</td>
                </tr>""")
            unique_sw = len(vstp_grouped)
            vstp_html = f"""<div style="padding:12px 0 0;border-top:1px solid #e2e8f0;margin-top:4px">
                <div style="padding:4px 12px;font-size:13px;font-weight:600;color:#dc2626">Cisco devices detected &mdash; {len(vstp_list)} on {unique_sw} Juniper switch{'es' if unique_sw != 1 else ''} (excl phones, APs, PoE) &mdash; verify VSTP</div>
                <table class="detail-table">
                    <thead><tr><th>Juniper switch</th><th>Port &rarr; Cisco device</th><th>Count</th><th>VSTP configured</th></tr></thead>
                    <tbody>{''.join(vstp_rows_html)}</tbody>
                </table></div>"""
        else:
            vstp_html = ""

        org_sections.append(f"""
        <div class="org-section">
            <div class="org-header" onclick="this.parentElement.classList.toggle('collapsed')">
                <div style="display:flex;align-items:center;gap:12px">
                    <span class="chevron">&#9660;</span>
                    <span style="font-size:18px;font-weight:700">{org_name}</span>
                    <span style="color:#6b7280;font-size:13px">{org_id[:8]}... &middot; {sites:,} sites &middot; {len(o['templates'])} templates &middot; {vt} VCs</span>
                </div>
                <div style="display:flex;gap:16px;align-items:center">
                    <div style="text-align:center"><div style="font-size:11px;color:#6b7280">BPDU</div><div style="font-weight:700;color:{pct_color(bpct)}">{bpct}%</div></div>
                    <div style="text-align:center"><div style="font-size:11px;color:#6b7280">Storm</div><div style="font-weight:700;color:{pct_color(spct)}">{spct}%</div></div>
                    <div style="text-align:center"><div style="font-size:11px;color:#6b7280">ProtRE</div><div style="font-weight:700;color:{pct_color(prpct_org)}">{pr_y_org}/{pr_t_org}</div></div>
                    <div style="text-align:center"><div style="font-size:11px;color:#6b7280">VC Pre</div><div style="font-weight:700;color:{pct_color(vpct_org)}">{vpct_org}%</div></div>
                    <div style="text-align:center"><div style="font-size:11px;color:#6b7280">FW</div><div style="font-weight:700;color:{pct_color(fwpct_org)}">{fw_c}/{fw_t}</div></div>
                    <div style="text-align:center"><div style="font-size:11px;color:#6b7280">VSTP</div><div style="font-weight:700;color:{'#dc2626' if vstp_needed else '#16a34a'}">{'Yes' if vstp_needed else 'No'}</div></div>
                </div>
            </div>
            <div class="org-body">
                <table class="detail-table">
                    <thead><tr>
                        <th>Template</th><th>Sites</th><th>Protect RE</th><th>Port usage</th>
                        <th>BPDU guard</th><th>Storm ctrl</th><th>802.1X</th><th>MAB</th><th>Description</th>
                    </tr></thead>
                    <tbody>{tmpl_html}</tbody>
                </table>
                {vc_html}
                {fw_html}
                {vstp_html}
            </div>
        </div>""")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Wired Assurance Best Practice Audit</title>
<style>
  *, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
         background: #f8fafc; color: #1e293b; line-height: 1.5; }}
  .container {{ max-width: 1280px; margin: 0 auto; padding: 24px; }}
  h1 {{ font-size: 28px; font-weight: 800; letter-spacing: -0.5px; }}
  .subtitle {{ color: #64748b; font-size: 14px; margin-top: 4px; }}

  .cards {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
            gap: 12px; margin: 24px 0; }}
  .card {{ background: #fff; border: 1px solid #e2e8f0; border-radius: 12px; padding: 16px 20px; }}
  .card .label {{ font-size: 12px; color: #64748b; text-transform: uppercase; letter-spacing: 0.5px; font-weight: 600; }}
  .card .value {{ font-size: 28px; font-weight: 800; margin-top: 4px; letter-spacing: -1px; }}
  .card .sub {{ font-size: 12px; color: #94a3b8; margin-top: 2px; }}

  .gauge {{ display: flex; align-items: center; gap: 12px; margin-top: 8px; }}
  .gauge-bar {{ flex: 1; height: 10px; border-radius: 5px; background: #fee2e2; overflow: hidden; }}
  .gauge-fill {{ height: 100%; border-radius: 5px; background: #22c55e; }}
  .gauge-pct {{ font-size: 20px; font-weight: 800; min-width: 52px; text-align: right; }}

  .section-title {{ font-size: 20px; font-weight: 700; margin: 32px 0 16px; padding-bottom: 8px;
                    border-bottom: 2px solid #e2e8f0; }}

  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{ background: #f1f5f9; font-weight: 600; text-align: left; padding: 10px 12px;
       border-bottom: 2px solid #e2e8f0; font-size: 12px; text-transform: uppercase;
       letter-spacing: 0.3px; color: #475569; }}
  td {{ padding: 8px 12px; border-bottom: 1px solid #f1f5f9; }}
  tbody tr:hover {{ background: #f8fafc; }}

  .summary-table {{ background: #fff; border: 1px solid #e2e8f0; border-radius: 12px;
                    overflow: hidden; }}
  .summary-table th {{ background: #1e293b; color: #fff; }}

  .org-section {{ background: #fff; border: 1px solid #e2e8f0; border-radius: 12px;
                  margin-bottom: 12px; overflow: hidden; }}
  .org-header {{ padding: 16px 20px; cursor: pointer; display: flex;
                 justify-content: space-between; align-items: center;
                 transition: background 0.15s; }}
  .org-header:hover {{ background: #f8fafc; }}
  .chevron {{ font-size: 12px; color: #94a3b8; transition: transform 0.2s; }}
  .collapsed .chevron {{ transform: rotate(-90deg); }}
  .collapsed .org-body {{ display: none; }}
  .org-body {{ border-top: 1px solid #e2e8f0; }}
  .detail-table th {{ background: #f8fafc; color: #475569; }}

  .gaps-table {{ background: #fff; border: 1px solid #fecaca; border-radius: 12px; overflow: hidden; }}
  .gaps-table th {{ background: #dc2626; color: #fff; }}

  .footer {{ margin-top: 40px; padding-top: 16px; border-top: 1px solid #e2e8f0;
             color: #94a3b8; font-size: 12px; display: flex; justify-content: space-between; }}

  @media print {{
    .org-section {{ break-inside: avoid; }}
    .collapsed .org-body {{ display: block !important; }}
    .org-header {{ cursor: default; }}
  }}
</style>
</head>
<body>
<div class="container">
    <h1>Wired Assurance Best Practice Audit</h1>
    <div class="subtitle">Generated {ts} &middot; {total_api_calls} API calls &middot; Juniper Mist Wired Assurance</div>

    <div class="cards">
        <div class="card">
            <div class="label">Organizations</div>
            <div class="value">{g_orgs}</div>
        </div>
        <div class="card">
            <div class="label">Templates</div>
            <div class="value">{g_templates}</div>
        </div>
        <div class="card">
            <div class="label">Sites covered</div>
            <div class="value">{g_sites:,}</div>
        </div>
        <div class="card">
            <div class="label">Access profiles</div>
            <div class="value">{g_total}</div>
        </div>
        <div class="card">
            <div class="label">BPDU guard coverage</div>
            <div class="gauge">
                <div class="gauge-bar"><div class="gauge-fill" style="width:{g_bpct}%"></div></div>
                <div class="gauge-pct" style="color:{pct_color(g_bpct)}">{g_bpct}%</div>
            </div>
            <div class="sub">{g_bt} protected / {g_bf} exposed</div>
        </div>
        <div class="card">
            <div class="label">Storm control coverage</div>
            <div class="gauge">
                <div class="gauge-bar"><div class="gauge-fill" style="width:{g_spct}%"></div></div>
                <div class="gauge-pct" style="color:{pct_color(g_spct)}">{g_spct}%</div>
            </div>
            <div class="sub">{g_st} configured / {g_sf} missing</div>
        </div>
        <div class="card">
            <div class="label">Protect RE</div>
            <div class="gauge">
                <div class="gauge-bar"><div class="gauge-fill" style="width:{g_prpct}%"></div></div>
                <div class="gauge-pct" style="color:{pct_color(g_prpct)}">{g_prpct}%</div>
            </div>
            <div class="sub">{g_pr_yes} enabled / {g_pr_no} disabled (per template)</div>
        </div>
        <div class="card">
            <div class="label">VC preprovisioned</div>
            <div class="gauge">
                <div class="gauge-bar"><div class="gauge-fill" style="width:{g_vpct}%"></div></div>
                <div class="gauge-pct" style="color:{pct_color(g_vpct)}">{g_vpct}%</div>
            </div>
            <div class="sub">{g_vc_pre} preprovisioned / {g_vc_not} not</div>
        </div>
        <div class="card">
            <div class="label">VC virtual MAC</div>
            <div class="gauge">
                <div class="gauge-bar"><div class="gauge-fill" style="width:{g_vmacpct}%"></div></div>
                <div class="gauge-pct" style="color:{pct_color(g_vmacpct)}">{g_vmacpct}%</div>
            </div>
            <div class="sub">{g_vmac} virtual / {g_vmac_not} not</div>
        </div>
        <div class="card">
            <div class="label">Firmware (&ge;23.4R2-S4)</div>
            <div class="gauge">
                <div class="gauge-bar"><div class="gauge-fill" style="width:{g_fwpct}%"></div></div>
                <div class="gauge-pct" style="color:{pct_color(g_fwpct)}">{g_fwpct}%</div>
            </div>
            <div class="sub">{g_fw_cur} current / {g_fw_out} outdated / {g_fw_nsx} non-Sx</div>
        </div>
        <div class="card">
            <div class="label">VSTP needed</div>
            <div class="value" style="color:{'#dc2626' if g_vstp_orgs > 0 else '#16a34a'}">{g_vstp_orgs} org{'s' if g_vstp_orgs != 1 else ''}</div>
            <div class="sub">{g_vstp_cisco} Cisco switch neighbor{'s' if g_vstp_cisco != 1 else ''} detected</div>
        </div>
    </div>

    <div class="section-title">Organization summary</div>
    <div class="summary-table">
    <table>
        <thead><tr>
            <th>Organization</th><th>Tmpl</th><th>Sites</th><th>Access</th>
            <th>BPDU true / false</th><th>BPDU bar</th><th>BPDU %</th>
            <th>Storm true / false</th><th>Storm bar</th><th>Storm %</th>
            <th>Protect RE</th>
            <th>VC Pre / Not</th><th>VC Pre %</th>
            <th>FW Current</th>
            <th>VSTP</th>
        </tr></thead>
        <tbody>{''.join(org_summary_rows)}</tbody>
    </table>
    </div>

    <div class="section-title">Per-organization detail <span style="font-weight:400;font-size:14px;color:#94a3b8">(click to expand/collapse)</span></div>
    {''.join(org_sections)}

    <div class="section-title" style="color:#dc2626">Gaps &mdash; access ports missing BPDU guard or storm control</div>
    <div class="gaps-table">
    <table>
        <thead><tr>
            <th>Org</th><th>Template</th><th>Sites</th><th>Port usage</th>
            <th>BPDU</th><th>Storm</th><th>Description</th>
        </tr></thead>
        <tbody>{''.join(gap_rows) if gap_rows else '<tr><td colspan="7" style="text-align:center;padding:20px;color:#16a34a;font-weight:600">No gaps found</td></tr>'}</tbody>
    </table>
    </div>

    <div class="footer">
        <span>Wired Assurance Best Practice Auditor &mdash; Juniper Mist</span>
        <span>{ts}</span>
    </div>
</div>
</body>
</html>"""

    with open(path, "w") as f:
        f.write(html)


# ── Excel output ─────────────────────────────────────────────────────────────

H_FONT = Font(name="Arial", bold=True, size=10, color="FFFFFF")
H_FILL = PatternFill("solid", fgColor="2F5496")
PASS = PatternFill("solid", fgColor="C6EFCE")
FAIL = PatternFill("solid", fgColor="FFC7CE")
WARN = PatternFill("solid", fgColor="FFEB9C")
BFONT = Font(name="Arial", size=10)
TBORD = Border(left=Side(style="thin"), right=Side(style="thin"),
               top=Side(style="thin"), bottom=Side(style="thin"))
CTR = Alignment(horizontal="center")
LFT = Alignment(horizontal="left")


def hdr(ws, n):
    for c in range(1, n + 1):
        cell = ws.cell(row=1, column=c)
        cell.font, cell.fill, cell.alignment = H_FONT, H_FILL, CTR


def srow(ws, r, n):
    for c in range(1, n + 1):
        cell = ws.cell(row=r, column=c)
        cell.font, cell.border = BFONT, TBORD
        cell.alignment = CTR if c > 3 else LFT


def build_spreadsheet(results, path):
    wb = openpyxl.Workbook()

    # Tab 1: Detail
    ws = wb.active
    ws.title = "Port Usage Detail"
    h1 = ["Org", "Template", "Sites", "Protect RE", "Port Usage", "Mode",
          "stp_edge", "Storm Control", "802.1X", "MAB", "Description"]
    ws.append(h1)
    hdr(ws, len(h1))
    for org in results:
        for t in org["templates"]:
            for p in t["analyzed"]:
                ws.append([org["org_name"], t["name"], t["sites"],
                           t.get("protect_re", False),
                           p["name"], p["mode"], p["stp_edge"],
                           p["storm_control"],
                           p["has_dot1x"], p["mac_auth"], p["description"]])
                r = ws.max_row
                srow(ws, r, len(h1))
                ws.cell(row=r, column=4).fill = PASS if t.get("protect_re") else FAIL
                if p["mode"] == "access":
                    ws.cell(row=r, column=7).fill = PASS if p["stp_edge"] else FAIL
                    ws.cell(row=r, column=8).fill = PASS if p["storm_control"] else FAIL
    for i, w in enumerate([22, 32, 8, 12, 28, 8, 10, 14, 8, 8, 30], 1):
        ws.column_dimensions[chr(64 + i)].width = w

    # Tab 2: Org Summary
    ws2 = wb.create_sheet("Org Summary")
    h2 = ["Org", "Org ID", "Templates", "Sites",
          "Access Profiles", "BPDU true", "BPDU false", "BPDU %",
          "Storm true", "Storm false", "Storm %",
          "ProtRE Yes", "ProtRE No", "ProtRE %",
          "VCs", "VC Pre", "VC Not", "VC Pre %"]
    ws2.append(h2)
    hdr(ws2, len(h2))
    for org in results:
        sites = sum(t["sites"] for t in org["templates"])
        bt, bf, st, sf = 0, 0, 0, 0
        for t in org["templates"]:
            for p in t["analyzed"]:
                if p["mode"] == "access":
                    if p["stp_edge"]:
                        bt += 1
                    else:
                        bf += 1
                    if p["storm_control"]:
                        st += 1
                    else:
                        sf += 1
        total = bt + bf
        bpct = f"{round(bt / total * 100)}%" if total else "n/a"
        spct = f"{round(st / total * 100)}%" if total else "n/a"
        pr_y = sum(1 for t in org["templates"] if t.get("protect_re"))
        pr_n = len(org["templates"]) - pr_y
        pr_t = len(org["templates"])
        prpct = f"{round(pr_y / pr_t * 100)}%" if pr_t else "n/a"
        vcs = org.get("vc_results", [])
        vp = sum(1 for v in vcs if v["preprovisioned"] is True)
        vn = sum(1 for v in vcs if v["preprovisioned"] is False)
        vt = vp + vn
        vpct = f"{round(vp / vt * 100)}%" if vt else "n/a"
        ws2.append([org["org_name"], org["org_id"], len(org["templates"]),
                    sites, total, bt, bf, bpct, st, sf, spct,
                    pr_y, pr_n, prpct,
                    vt, vp, vn, vpct])
        r = ws2.max_row
        srow(ws2, r, len(h2))
        if total:
            bv = bt / total * 100
            ws2.cell(row=r, column=8).fill = PASS if bv >= 75 else (WARN if bv >= 50 else FAIL)
            sv = st / total * 100
            ws2.cell(row=r, column=11).fill = PASS if sv >= 75 else (WARN if sv >= 50 else FAIL)
        if pr_t:
            pv = pr_y / pr_t * 100
            ws2.cell(row=r, column=14).fill = PASS if pv >= 75 else (WARN if pv >= 50 else FAIL)
        if vt:
            vv = vp / vt * 100
            ws2.cell(row=r, column=18).fill = PASS if vv >= 75 else (WARN if vv >= 50 else FAIL)
    for i, w in enumerate([22, 38, 12, 10, 14, 10, 10, 10, 10, 10, 10, 10, 10, 10, 8, 8, 8, 10], 1):
        ws2.column_dimensions[chr(64 + i)].width = w

    # Tab 3: Gaps
    ws3 = wb.create_sheet("Gaps")
    h3 = ["Org", "Template", "Sites", "Port Usage",
          "stp_edge", "Storm Control", "802.1X", "MAB", "Description"]
    ws3.append(h3)
    hdr(ws3, len(h3))
    for org in results:
        for t in org["templates"]:
            for p in t["analyzed"]:
                if p["mode"] == "access" and (not p["stp_edge"] or not p["storm_control"]):
                    ws3.append([org["org_name"], t["name"], t["sites"],
                                p["name"], p["stp_edge"], p["storm_control"],
                                p["has_dot1x"], p["mac_auth"],
                                p["description"]])
                    srow(ws3, ws3.max_row, len(h3))
    for i, w in enumerate([22, 32, 8, 28, 10, 14, 8, 8, 30], 1):
        ws3.column_dimensions[chr(64 + i)].width = w

    # Tab 4: VC Preprovisioned
    ws4 = wb.create_sheet("VC Preprovisioned")
    h4 = ["Org", "VC Name", "Model", "Members", "VC MAC", "Preprovisioned", "Virtual MAC"]
    ws4.append(h4)
    hdr(ws4, len(h4))
    for org in results:
        for v in org.get("vc_results", []):
            pre = v["preprovisioned"]
            pre_str = "Yes" if pre is True else ("No" if pre is False else "Error")
            vmac = v.get("virtual_mac", False)
            vmac_str = "Yes" if vmac else "No"
            ws4.append([org["org_name"], v["name"], v["model"],
                        v["members"], v["vc_mac"], pre_str, vmac_str])
            r = ws4.max_row
            srow(ws4, r, len(h4))
            if pre is True:
                ws4.cell(row=r, column=6).fill = PASS
            elif pre is False:
                ws4.cell(row=r, column=6).fill = FAIL
            ws4.cell(row=r, column=7).fill = PASS if vmac else FAIL
    for i, w in enumerate([22, 28, 18, 10, 16, 16, 14], 1):
        ws4.column_dimensions[chr(64 + i)].width = w

    # Tab 5: Firmware
    ws5 = wb.create_sheet("Firmware")
    h5 = ["Org", "Switch Name", "Model", "Version", "Status", "Classification"]
    ws5.append(h5)
    hdr(ws5, len(h5))
    for org in results:
        for fw in org.get("fw_results", []):
            cls = fw["classification"]
            ws5.append([org["org_name"], fw["name"], fw["model"],
                        fw["version"], fw["status"], cls])
            r = ws5.max_row
            srow(ws5, r, len(h5))
            if cls == "current":
                ws5.cell(row=r, column=6).fill = PASS
            elif cls == "non-sx":
                ws5.cell(row=r, column=6).fill = WARN
            elif cls == "outdated":
                ws5.cell(row=r, column=6).fill = FAIL
    for i, w in enumerate([22, 28, 18, 22, 14, 16], 1):
        ws5.column_dimensions[chr(64 + i)].width = w

    # Tab 6: VSTP — Cisco Devices (excl phones & APs)
    ws6 = wb.create_sheet("VSTP - Cisco Devices")
    h6 = ["Org", "Juniper Switch", "Juniper Port",
          "Cisco Hostname", "Cisco MAC", "Cisco Manufacturer", "VSTP Configured"]
    ws6.append(h6)
    hdr(ws6, len(h6))
    for org in results:
        for v in org.get("vstp_results", []):
            vc = v.get("vstp_configured")
            vc_str = "Yes" if vc is True else ("No" if vc is False else "Error")
            ws6.append([org["org_name"],
                        v.get("juniper_name", v["juniper_mac"]),
                        v["port_id"],
                        v["hostname"], v["mac"],
                        v["manufacture"], vc_str])
            r = ws6.max_row
            srow(ws6, r, len(h6))
            if vc is True:
                ws6.cell(row=r, column=7).fill = PASS
            elif vc is False:
                ws6.cell(row=r, column=7).fill = FAIL
    for i, w in enumerate([22, 28, 14, 28, 16, 20, 16], 1):
        ws6.column_dimensions[chr(64 + i)].width = w

    wb.save(path)


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    print()
    print("+" + "=" * 62 + "+")
    print("|  Wired Assurance Best Practice Auditor                       |")
    print("|  BPDU Guard, Storm Control, VC Pre, Protect RE, FW, VSTP    |")
    print("+" + "=" * 62 + "+")
    print()

    token = getpass.getpass("Mist API token (input hidden): ").strip()
    if not token:
        print("Error: token required.")
        sys.exit(1)

    print("\nSelect Mist cloud:")
    print("  1.  Global 01  (api.mist.com)")
    print("  2.  GCP 01     (api.gc1.mist.com)")
    print("  3.  GCP 02     (api.gc2.mist.com)")
    print("  4.  GCP 03     (api.gc3.mist.com)")
    print("  5.  GCP 04     (api.gc4.mist.com)")
    print("  6.  GCP 05     (api.gc5.mist.com)")
    print("  7.  GCP 06     (api.gc6.mist.com)")
    print("  8.  GCP 07     (api.gc7.mist.com)")
    print("  9.  AWS East   (api.ac2.mist.com)")
    print("  10. APAC 01    (api.ac5.mist.com)")
    print("  11. APAC 02    (api.ac6.mist.com)")
    print("  12. EU 01      (api.eu.mist.com)")
    cloud = input("Cloud [1]: ").strip() or "1"
    base_url = CLOUD_URLS.get(cloud, CLOUD_URLS["1"])
    print(f"  Using {base_url}")

    print("\nOrg IDs — enter a file path, or type org_ids manually:")
    print("  File: one org_id per line (blank lines and #comments ignored)")
    print("  Manual: paste org_ids one per line, blank line to finish")
    first_line = input("\n  File path or first org_id: ").strip()
    org_ids = []
    if first_line and os.path.isfile(first_line):
        with open(first_line) as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#"):
                    org_ids.append(line)
        print(f"  Loaded {len(org_ids)} org_ids from {first_line}")
    else:
        if first_line:
            org_ids.append(first_line)
        while True:
            line = input("  org_id: ").strip()
            if not line:
                break
            org_ids.append(line)
    if not org_ids:
        print("Error: at least one org_id required.")
        sys.exit(1)

    session = requests.Session()
    session.headers.update({
        "Authorization": f"Token {token}",
        "Content-Type": "application/json",
    })

    # ── Phase 1: Discovery ──
    print(f"\n{'=' * 62}")
    print("PHASE 1: Discovery — counting sites and templates per org")
    print(f"{'=' * 62}\n")

    discovery = []  # list of {org_id, org_name, sites, tpl_counts}
    skipped_orgs = []

    for org_id in org_ids:
        try:
            org_name = get_org_name(session, base_url, org_id)
            print(f"  {org_name} ({org_id[:8]})...", end="", flush=True)
            sites = paginate_sites(session, base_url, org_id)
            tpl_counts = defaultdict(int)
            for _, tid in sites:
                if tid:
                    tpl_counts[tid] += 1
            vc_masters = get_vc_masters(session, base_url, org_id)
            all_switches = get_all_switches(session, base_url, org_id)
            cisco_clients = get_cisco_wired_clients(session, base_url, org_id)
            print(f" {len(sites)} sites, {len(tpl_counts)} templates, {len(vc_masters)} VCs, {len(all_switches)} switches, {len(cisco_clients)} Cisco devices")
            discovery.append({
                "org_id": org_id, "org_name": org_name,
                "sites": sites, "tpl_counts": dict(tpl_counts),
                "vc_masters": vc_masters, "all_switches": all_switches,
                "cisco_clients": cisco_clients,
            })
        except requests.exceptions.HTTPError as e:
            code = e.response.status_code if e.response is not None else "?"
            print(f"\n  ** SKIPPED org {org_id[:8]}: HTTP {code} — "
                  f"check org_id, cloud region, or token permissions **")
            skipped_orgs.append((org_id, code))
        except Exception as e:
            print(f"\n  ** SKIPPED org {org_id[:8]}: {e} **")
            skipped_orgs.append((org_id, str(e)))

    if skipped_orgs:
        print(f"\n  {len(skipped_orgs)} org(s) skipped due to errors:")
        for oid, err in skipped_orgs:
            print(f"    {oid} — {err}")

    # ── Phase 2: Estimate ──
    total_template_calls = sum(len(d["tpl_counts"]) for d in discovery)
    total_vc_calls = sum(len(d["vc_masters"]) for d in discovery)
    # Estimate unique Juniper switches with Cisco devices (upper bound = cisco client count)
    total_vstp_calls = sum(len(d["cisco_clients"]) for d in discovery)
    calls_so_far = rate.total_calls
    remaining_calls = total_template_calls + total_vc_calls + total_vstp_calls
    total_estimated = calls_so_far + remaining_calls

    print(f"\n{'=' * 62}")
    print("PHASE 2: API call estimate")
    print(f"{'=' * 62}")
    print(f"  Discovery calls used:     {calls_so_far}")
    print(f"  Template configs to pull: {total_template_calls}")
    print(f"  VC preprovisioned checks: {total_vc_calls}")
    print(f"  VSTP config checks (max): {total_vstp_calls}")
    print(f"  Total estimated calls:    {total_estimated}")
    print(f"  Mist API hourly limit:    {API_LIMIT_PER_HOUR}")

    if total_estimated > API_LIMIT_PER_HOUR:
        est_minutes = math.ceil(total_estimated / (API_LIMIT_PER_HOUR / 60))
        print(f"\n  WARNING: Estimated calls ({total_estimated}) exceed the "
              f"5000/hr limit.")
        print(f"  The script will auto-throttle and take ~{est_minutes} min.")
    else:
        pct = round(total_estimated / API_LIMIT_PER_HOUR * 100)
        print(f"  Usage: {pct}% of hourly limit — no throttling needed.")

    confirm = input(f"\n  Proceed with audit? [Y/n]: ").strip().lower()
    if confirm and confirm != "y":
        print("  Aborted.")
        sys.exit(0)

    # ── Phase 3: Audit ──
    print(f"\n{'=' * 62}")
    print("PHASE 3: Pulling template configs and analyzing")
    print(f"{'=' * 62}\n")

    results = []
    for d in discovery:
        org_id = d["org_id"]
        org_name = d["org_name"]
        tpl_counts = d["tpl_counts"]
        vc_masters = d["vc_masters"]
        print(f"  {org_name} ({len(tpl_counts)} templates, {len(vc_masters)} VCs)")

        if not tpl_counts and not vc_masters:
            results.append({"org_name": org_name, "org_id": org_id,
                            "templates": [], "vc_results": []})
            continue

        templates = []
        for tid, cnt in sorted(tpl_counts.items(), key=lambda x: -x[1]):
            print(f"    {tid[:8]}... ({cnt} sites)", end="", flush=True)
            try:
                data = get_template(session, base_url, org_id, tid)
                name = data.get("name", tid[:8])
                analyzed = analyze_port_usages(data.get("port_usages", {}))
                # Protect RE check — must have enabled: true, not just a non-empty dict
                protect_re = data.get("switch_mgmt", {}).get("protect_re", {})
                has_protect_re = protect_re.get("enabled", False) if isinstance(protect_re, dict) else False
                ac = sum(1 for p in analyzed if p["mode"] == "access")
                at = sum(1 for p in analyzed if p["mode"] == "access" and p["stp_edge"])
                sc = sum(1 for p in analyzed if p["mode"] == "access" and p["storm_control"])
                bp = f"{round(at / ac * 100)}%" if ac else "n/a"
                sp = f"{round(sc / ac * 100)}%" if ac else "n/a"
                pre = "Yes" if has_protect_re else "No"
                print(f" {name} | BPDU:{at}/{ac} ({bp}) Storm:{sc}/{ac} ({sp}) ProtRE:{pre}")
                templates.append({"id": tid, "name": name, "sites": cnt,
                                  "analyzed": analyzed, "protect_re": has_protect_re})
            except Exception as e:
                print(f" ERROR: {e}")

        # VC preprovisioned + virtual MAC checks
        vc_results = []
        if vc_masters:
            print(f"    Checking {len(vc_masters)} VCs for preprovisioned + virtual MAC...", end="", flush=True)
            vc_pre, vc_not, vc_vmac, vc_novmac = 0, 0, 0, 0
            for vc in vc_masters:
                is_pre = check_vc_preprovisioned(session, base_url, vc["site_id"], vc["vc_mac"])
                has_vmac = vc["vc_mac"].startswith("0200")
                vc_results.append({
                    "vc_mac": vc["vc_mac"], "site_id": vc["site_id"],
                    "name": vc["name"], "model": vc["model"],
                    "members": vc["members"], "preprovisioned": is_pre,
                    "virtual_mac": has_vmac,
                })
                if is_pre is True:
                    vc_pre += 1
                elif is_pre is False:
                    vc_not += 1
                if has_vmac:
                    vc_vmac += 1
                else:
                    vc_novmac += 1
            total_vc = vc_pre + vc_not
            vp = f"{round(vc_pre / total_vc * 100)}%" if total_vc else "n/a"
            print(f" Pre:{vc_pre}/{total_vc} ({vp}) VirtualMAC:{vc_vmac}/{total_vc}")

        # Firmware classification
        all_switches = d["all_switches"]
        fw_results = []
        if all_switches:
            cur, outd, nonsx, unk = 0, 0, 0, 0
            for sw in all_switches:
                ver = sw["version"]
                cls = classify_firmware(ver)
                fw_results.append({
                    "mac": sw["mac"], "name": sw["name"], "model": sw["model"],
                    "version": ver, "status": sw["status"], "classification": cls,
                })
                if cls == "current": cur += 1
                elif cls == "outdated": outd += 1
                elif cls == "non-sx": nonsx += 1
                else: unk += 1
            total_fw = cur + outd + nonsx
            fp = f"{round(cur / total_fw * 100)}%" if total_fw else "n/a"
            print(f"    Firmware: {cur} current, {outd} outdated, {nonsx} non-Sx, {unk} unknown ({fp} current)")

        # VSTP — Cisco device detection (phones and APs already excluded)
        cisco_clients = d["cisco_clients"]
        vstp_results = []
        sw_name_map = {sw["mac"]: sw["name"] for sw in all_switches if sw["name"]}
        sw_all_macs = {sw["mac"] for sw in all_switches}

        # Collect unique Juniper switches with Cisco devices (inventory only)
        unique_switches = set()
        for c in cisco_clients:
            if c["juniper_mac"] in sw_all_macs:
                key = (c["site_id"], c["juniper_mac"])
                unique_switches.add(key)

        # Fetch PoE status per switch to filter out powered ports (IoT devices)
        poe_cache = {}  # mac -> set of port_ids with PoE active
        if unique_switches:
            print(f"    Fetching PoE port status for {len(unique_switches)} switches...", end="", flush=True)
            for site_id_sw, mac_sw in unique_switches:
                if mac_sw not in poe_cache:
                    poe_cache[mac_sw] = get_poe_ports(session, base_url, org_id, mac_sw)
            print(" done")

        # Check VSTP config per unique Juniper switch
        vstp_config_cache = {}
        if unique_switches:
            print(f"    Checking VSTP config on {len(unique_switches)} switches...", end="", flush=True)
            for site_id_sw, mac_sw in unique_switches:
                if mac_sw not in vstp_config_cache:
                    vstp_config_cache[mac_sw] = check_vstp_configured(session, base_url, site_id_sw, mac_sw)
            configured = sum(1 for v in vstp_config_cache.values() if v is True)
            print(f" {configured}/{len(vstp_config_cache)} have VSTP enabled")

        skipped_poe = 0
        for c in cisco_clients:
            juniper_mac = c["juniper_mac"]
            if juniper_mac not in sw_all_macs:
                continue
            port_id = c["port_id"]
            # Skip if port is drawing PoE power — it's an IoT/phone, not a switch
            if port_id in poe_cache.get(juniper_mac, set()):
                skipped_poe += 1
                continue
            juniper_name = sw_name_map.get(juniper_mac, juniper_mac)
            vstp_enabled = vstp_config_cache.get(juniper_mac)
            vstp_results.append({
                "mac": c["mac"], "hostname": c["hostname"],
                "manufacture": c["manufacture"],
                "port_id": port_id,
                "juniper_mac": juniper_mac,
                "juniper_name": juniper_name,
                "site_id": c["site_id"],
                "vstp_configured": vstp_enabled,
            })
        if vstp_results or skipped_poe:
            print(f"    VSTP: {len(vstp_results)} Cisco devices kept, {skipped_poe} skipped (PoE powered)")

        results.append({"org_name": org_name, "org_id": org_id,
                        "templates": templates, "vc_results": vc_results,
                        "fw_results": fw_results, "vstp_results": vstp_results})

    # ── Phase 4: Output ──
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_html = f"bpdu_storm_audit_{ts}.html"
    out_xlsx = f"bpdu_storm_audit_{ts}.xlsx"
    print(f"\n{'-' * 62}")
    print(f"Writing {out_html}...", end="", flush=True)
    build_html_report(results, out_html, rate.total_calls)
    print(" done.")
    print(f"Writing {out_xlsx}...", end="", flush=True)
    build_spreadsheet(results, out_xlsx)
    print(" done.\n")

    # Summary
    print("=" * 62)
    print("SUMMARY")
    print("=" * 62)
    tt = sum(len(o["templates"]) for o in results)
    bt_all, bf_all, st_all, sf_all = 0, 0, 0, 0
    for o in results:
        for t in o["templates"]:
            for p in t["analyzed"]:
                if p["mode"] == "access":
                    if p["stp_edge"]:
                        bt_all += 1
                    else:
                        bf_all += 1
                    if p["storm_control"]:
                        st_all += 1
                    else:
                        sf_all += 1
    total = bt_all + bf_all
    bpct = f"{round(bt_all / total * 100)}%" if total else "n/a"
    spct = f"{round(st_all / total * 100)}%" if total else "n/a"
    vc_total = sum(len(o.get("vc_results", [])) for o in results)
    vc_pre = sum(1 for o in results for v in o.get("vc_results", []) if v["preprovisioned"] is True)
    vc_not = sum(1 for o in results for v in o.get("vc_results", []) if v["preprovisioned"] is False)
    vpct = f"{round(vc_pre / (vc_pre + vc_not) * 100)}%" if (vc_pre + vc_not) else "n/a"
    pr_total = sum(len(o["templates"]) for o in results)
    pr_yes = sum(1 for o in results for t in o["templates"] if t.get("protect_re"))
    prpct = f"{round(pr_yes / pr_total * 100)}%" if pr_total else "n/a"
    fw_cur = sum(1 for o in results for f in o.get("fw_results", []) if f["classification"] == "current")
    fw_out = sum(1 for o in results for f in o.get("fw_results", []) if f["classification"] == "outdated")
    fw_nsx = sum(1 for o in results for f in o.get("fw_results", []) if f["classification"] == "non-sx")
    fw_unk = sum(1 for o in results for f in o.get("fw_results", []) if f["classification"] == "unknown")
    fw_total = fw_cur + fw_out + fw_nsx
    fwpct = f"{round(fw_cur / fw_total * 100)}%" if fw_total else "n/a"
    print(f"  Orgs audited:        {len(results)}")
    print(f"  Templates audited:   {tt}")
    print(f"  Access port profiles: {total}")
    print(f"  BPDU guard coverage: {bt_all}/{total} ({bpct})")
    print(f"  Storm control:       {st_all}/{total} ({spct})")
    print(f"  Protect RE:          {pr_yes}/{pr_total} templates ({prpct})")
    print(f"  VC preprovisioned:   {vc_pre}/{vc_pre + vc_not} ({vpct})")
    vmac_yes = sum(1 for o in results for v in o.get("vc_results", []) if v.get("virtual_mac"))
    vmac_total = vc_pre + vc_not
    vmacpct = f"{round(vmac_yes / vmac_total * 100)}%" if vmac_total else "n/a"
    print(f"  VC virtual MAC:      {vmac_yes}/{vmac_total} ({vmacpct})")
    print(f"  Firmware (>=23.4R2-S4): {fw_cur}/{fw_total} ({fwpct})")
    print(f"    Outdated:          {fw_out}")
    print(f"    Non-Sx:            {fw_nsx}")
    print(f"    Unknown/blank:     {fw_unk}")
    vstp_orgs = sum(1 for o in results if o.get("vstp_results"))
    vstp_cisco = sum(len(o.get("vstp_results", [])) for o in results)
    print(f"  Cisco devices (VSTP): {vstp_cisco} across {vstp_orgs} orgs (excl phones/APs)")
    print(f"  Total API calls:     {rate.total_calls}")
    print(f"\n  Output (report): {out_html}")
    print(f"  Output (data):   {out_xlsx}\n")


if __name__ == "__main__":
    main()
