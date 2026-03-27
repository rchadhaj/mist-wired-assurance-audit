# Mist Wired Assurance Best Practice Auditor

Audits Juniper Mist Wired Assurance deployments against seven best practices across any number of customer organizations. Produces an interactive HTML report and an Excel spreadsheet with detailed findings.

## Best Practices Checked

| # | Check | Scope | What it verifies |
|---|---|---|---|
| 1 | **BPDU Guard** | Per port profile | `stp_edge: true` on access ports in network templates |
| 2 | **Storm Control** | Per port profile | `storm_control` configured (non-empty) on access ports |
| 3 | **Protect RE** | Per template | `switch_mgmt.protect_re` configured (non-empty) |
| 4 | **VC Preprovisioned** | Per virtual chassis | `config_type: "preprovisioned"` via `/devices/{id}/vc` |
| 5 | **VC Virtual MAC** | Per virtual chassis | `vc_mac` starts with `0200` (virtual MAC assigned) |
| 6 | **Firmware Currency** | Per switch | Running version ≥ 23.4R2-S4 with service release (-Sx) |
| 7 | **VSTP** | Per org | Cisco devices detected on Juniper switch ports + VSTP config verification |

## Quick Start

```bash
# Clone the repo
git clone https://github.com/your-org/mist-wired-assurance-audit.git
cd mist-wired-assurance-audit

# Install dependencies
pip install -r requirements.txt

# Run the audit
python3 audit.py
```

The script will prompt you for:

1. **Mist API token** — input is hidden (uses `getpass`)
2. **Cloud region** — select from 12 Mist cloud endpoints
3. **Org IDs** — paste one per line, blank line to finish

## Output

Two files are generated in the current directory:

- **`bpdu_storm_audit_{timestamp}.html`** — Interactive HTML report with:
  - Summary gauge cards for all 7 best practices
  - Organization comparison table
  - Expandable per-org detail sections
  - Color-coded gaps table
  - VC preprovisioned + virtual MAC table
  - Firmware gaps (outdated and non-Sx)
  - VSTP Cisco device detection with Juniper switch mapping

- **`bpdu_storm_audit_{timestamp}.xlsx`** — Excel workbook with 6 tabs:
  - Port Usage Detail (per port profile per template)
  - Org Summary (all metrics per org)
  - Gaps (access ports missing BPDU guard or storm control)
  - VC Preprovisioned (with virtual MAC column)
  - Firmware (per-switch version classification)
  - VSTP - Cisco Devices (Juniper switch → port → Cisco device mapping)

## API Calls & Rate Limiting

The script runs in 4 phases:

1. **Discovery** — Paginates site lists, inventory, and wired clients per org
2. **Estimate** — Calculates total API calls needed, shows the estimate, and asks for confirmation before proceeding
3. **Audit** — Pulls template configs, checks VC/VSTP/firmware
4. **Output** — Generates HTML + Excel

A built-in rate limiter tracks a rolling 1-hour window. If the script approaches 4,500 calls (out of the 5,000/hr Mist API limit), it automatically pauses until the oldest calls age out. For very large deployments (10,000+ sites), the script will throttle itself and report estimated completion time.

### API Endpoints Used

| Endpoint | Purpose |
|---|---|
| `GET /api/v1/orgs/{id}` | Org name |
| `GET /api/v1/orgs/{id}/sites` | Site list + template assignments |
| `GET /api/v1/orgs/{id}/networktemplates/{id}` | Template config (port_usages, protect_re) |
| `GET /api/v1/orgs/{id}/inventory/search?type=switch&master=true&vc_mac=true` | VC masters |
| `GET /api/v1/orgs/{id}/inventory/search?type=switch` | All switches (firmware) |
| `GET /api/v1/sites/{id}/devices/{id}/vc` | VC preprovisioned check |
| `GET /api/v1/orgs/{id}/wired_clients/search?mfg=Cisco*` | Cisco wired clients |
| `GET /api/v1/orgs/{id}/stats/ports/search?mac={mac}` | PoE port status |
| `GET /api/v1/sites/{id}/devices/{id}/config_cmd` | VSTP config verification |

## VSTP Detection Logic

The VSTP check identifies Juniper switches that have Cisco devices connected (indicating a mixed-vendor STP domain where VSTP should be enabled):

1. **API filter**: `mfg=Cisco*` — only Cisco manufacturer devices
2. **Hostname exclusion**: Skip `SEP*` (Cisco IP phones) and hostnames containing `AP` (access points)
3. **Inventory match**: Only include devices connected to managed Juniper switches in the org inventory
4. **PoE filter**: Skip ports drawing PoE power (IoT/phone endpoints don't need VSTP)
5. **Latest connection**: Uses `device_mac_port` array with latest `when` timestamp to identify the current Juniper switch and port
6. **Config verification**: Checks `/devices/{id}/config_cmd` for the `vstp` keyword to confirm whether VSTP is actually configured

Results are collapsed by Juniper switch in the HTML report — one row per switch with all connected Cisco devices listed.

## Firmware Classification

Versions are compared against the baseline **23.4R2-S4**:

| Classification | Criteria | Color |
|---|---|---|
| **Current** | Version ≥ 23.4R2-S4 with -Sx service release | Green |
| **Outdated** | Version < 23.4R2-S4 but has -Sx service release | Red |
| **Non-Sx** | No `-S` in version string (e.g., `22.4R1.10`) | Yellow |
| **Unknown** | Empty or unparseable version string | Grey |

## Requirements

- Python 3.8+
- Mist API token with read access to the target organizations
- `requests` and `openpyxl` packages

## Error Handling

- **Per-org errors**: If an org returns 403/404 (wrong org_id, wrong cloud, or insufficient permissions), the script logs the error, skips that org, and continues with the rest
- **Per-template errors**: Individual template fetch failures are logged and skipped
- **Rate limiting**: 429 responses from the Mist API are handled with automatic retry after the `Retry-After` header value

## Security

- API tokens are entered via `getpass` (not visible on screen or in shell history)
- Tokens are only held in memory during the script run — never written to disk
- The script makes read-only API calls — no configuration changes are made
- All data stays on the machine running the script

## License

MIT
