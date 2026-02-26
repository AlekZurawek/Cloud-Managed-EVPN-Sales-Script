# EVPN Fabric Customer Profiler

A Python tool that profiles Cisco Meraki install base customers for **Cloud-Managed EVPN Fabric** readiness. It analyses switch portfolios, LDOS timelines, Meraki ecosystem depth, and campus architecture patterns to produce a scored, tiered ranking of customers most likely to benefit from a fabric migration.

## Why This Exists

Cisco Meraki's Cloud EVPN Fabric (BGP EVPN VXLAN on Catalyst 9300X/9500H, managed from the Meraki Dashboard) represents a significant architectural upgrade for campus networks. The best candidates are customers who:

- Already have **tiered campus architectures** (aggregation + access) built on Meraki MS switches
- Are approaching **LDOS/EOS** on MS400-series (MS410, MS420, MS425, MS450) or MS390 switches
- Have a **deep Meraki ecosystem** investment (wireless, security, cameras, sensors)
- Operate **multi-site** deployments where Dashboard-unified fabric management adds value

This tool automates the identification and prioritisation of those customers from standard Cisco install base (IB) data exports.

## What It Does

The profiler reads a CSV export of install base data, classifies every SKU, and produces a **4-tab Excel workbook**:

| Tab | Contents |
|-----|----------|
| **Customer Rankings** | Every customer ranked by composite fabric-readiness score with SKU breakdown, LDOS dates, site count, and recommended action |
| **Meraki Estate Detail** | Full inventory of ALL Meraki SKUs per customer (MR, MX, MV, MT, MG, Z-series, licenses, accessories) with spend estimates |
| **Score Breakdown** | Transparent view of how each customer scored across all 10 weighted components |
| **Methodology** | Documented scoring logic, tier definitions, and caveats for stakeholder review |

## Scoring Model

Customers are scored on a composite of 10 components (max 155 points):

| Component | Max Points | What It Measures |
|-----------|-----------|-----------------|
| Aggregation Presence | 30 | MS410/MS420/MS425/MS450 count — strongest fabric signal |
| MS425 Bonus | 10 | Direct C9300X replacement path (primary fabric leaf/border) |
| Catalyst Signal | 10 | C9500/C9300X/C9300 presence (reduced weight — management platform unknown) |
| Meraki Ecosystem Depth | 15 | Breadth of Meraki investment across product lines (MR, MX, MV, MT, etc.) |
| Switch Volume | 20 | Total MS switch count — campus scale where fabric solves real problems |
| Architecture Depth | 15 | Number of MS tiers present (aggregation, distribution, access) |
| LDOS Urgency | 15 | Average months to last date of support across MS switches |
| LDOS Clustering | 10 | How tightly grouped LDOS dates are (tight cluster = big refresh event) |
| Multi-Site | 10 | Number of unique install sites |
| Meraki Spend | 10 | Total Meraki list price as proxy for budget and commitment |

Customers are tiered based on composite score:

| Tier | Score | Action |
|------|-------|--------|
| **Tier 1** — Immediate Fabric Opportunity | 70+ | Engage now with fabric architecture discussion |
| **Tier 2** — Strong Candidate | 45–69 | Schedule fabric discovery session |
| **Tier 3** — Architecture Upgrade Opportunity | 25–44 | Educate on fabric benefits aligned with refresh |
| **Tier 4** — Nurture / Educate | <25 | Track LDOS dates, build awareness over time |

## Important Caveats

### Catalyst Switch Management Ambiguity
Catalyst switches (C9300, C9300X, C9500, etc.) appear in install base data but their **management platform cannot be determined** from this data alone. They could be managed via the Meraki Dashboard, Catalyst Center, or CLI. The Catalyst Signal score is intentionally weighted lower (max 10 points) and flagged amber in the output to reflect this. **Always verify management platform before including in fabric conversations.**

### MS400 Series EOS/LDOS Context
- **MS410** — End of Sale: 28 Sep 2024 | End of Support: 28 Sep 2029
- **MS425** — End of Sale: 24 Jun 2024 | End of Support: 28 Sep 2029
- **MS390** — End of Sale: 28 Mar 2025 | End of Support: 28 Mar 2032

MS410/MS425 customers are the most urgent — they cannot buy more of what they have and **must** migrate at refresh. The official replacement path maps directly to fabric-capable hardware:
- MS425 → C9300X-12Y/24Y-M (fabric leaf/border)
- MS410 → C9300-24S/48S-M (fabric leaf)
- MS390 → C9300-M (fabric leaf or L2 access)

## Installation

```bash
git clone https://github.com/your-org/evpn-fabric-profiler.git
cd evpn-fabric-profiler
pip install -r requirements.txt
```

### Requirements
- Python 3.9+
- pandas >= 2.0.0
- numpy >= 1.24.0
- openpyxl >= 3.1.0

## Usage

```bash
python evpn_profiler_v2.py <input_csv> [output_xlsx]
```

### Examples

```bash
# Basic usage (outputs to evpn_fabric_customer_profiles.xlsx)
python evpn_profiler_v2.py install_base_export.csv

# Custom output filename
python evpn_profiler_v2.py install_base_export.csv my_territory_profiles.xlsx
```

### Expected CSV Format

The input CSV must contain the following columns (standard Cisco IB export format):

#### Required Columns
| Column | Used For |
|--------|----------|
| `Install Site Gu Name` | Customer name (grouping key) |
| `Product Id` | SKU classification |
| `Last Support Dt` | LDOS date (DD/MM/YYYY format) |

#### Optional Columns (used if present)
| Column | Used For |
|--------|----------|
| `Install Site Gu Id` | Unique site identification / multi-site counting |
| `Install Site City` | Location reporting |
| `Install Site State` | Location reporting |
| `Install Country` | Country reporting |
| `Product Description` | SKU context |
| `Product List Price` | Spend estimation |

The full set of columns in the standard IB export:

```
Be Geo ID, Product Partner Be Geo ID, Product Partner Name,
Product Partner Bill-To Id, Product Partner Bill-To Name,
Service Partner Be Geo ID, Service Partner Name,
Service Partner Bill-To Id, Service Partner Bill-To Name,
Install Site Gu Name, Install Site Gu Id, Install Site Id,
Install Site Name, Install Site Addr1, Install Site Addr2,
Install Site Addr3, Install Site Addr4, Install Site City,
Install Site State, Install Country, Install Zip Code,
Sales Terr L1-L6, SAVM Owner, Ship Date, Instance Age Years,
Instance ID, Serial Number, Service Contract Number,
Maintenance PO Number, Maintenance SO Number, Service Status,
Contract Line End Dt, Last Support Dt, Product Type, Technology,
Architecture, Sub Architecture, Market Segment, Industry,
Product Family, Product Subgroup, Product Id, Product Description,
Product List Price, Product Net Price, Opportunity Month,
Opportunity Quarter, IB Origin, Install True Site Name,
Partner Line of Business, Partner Territory,
Partner Sales Rep, Partner Sales Manager
```

## Output

The tool generates a formatted Excel workbook with 4 tabs. Here is a summary of what each contains:

### Tab 1: Customer Rankings
The primary view — all customers ranked by composite score with:
- Switch counts by category (MS425, MS410/420/450, MS390, MS350/355, access)
- Catalyst presence (highlighted amber as management platform unknown)
- Meraki estate item count
- Site count, earliest LDOS, average months to LDOS
- MS switch summary, Catalyst summary, estate summary
- Tier assignment and recommended action

### Tab 2: Meraki Estate Detail
Full Meraki product inventory per customer:
- Every Meraki SKU with quantity (MS, MR, MX, MV, MT, MG, Z-series, licenses, accessories)
- MS switch spend and total Meraki spend (list price)
- Wireless AP, security appliance, camera, and sensor counts
- Country and location detail

### Tab 3: Score Breakdown
Transparency into every scoring component per customer — useful for understanding why a customer ranked where they did and for tuning the model.

### Tab 4: Methodology
Full documentation of the scoring model, tier definitions, and caveats. Designed to be shared with stakeholders reviewing the output.

## SKU Recognition

### Meraki MS Switches (definitively cloud-managed)
MS120, MS125, MS130, MS150, MS210, MS225, MS250, MS350, MS355, MS390, MS410, MS420, MS425, MS450

### Catalyst Switches (management platform unknown)
C9200, C9300, C9300L, C9300X, C9350, C9400, C9500

### Meraki Estate (non-switch)
MR (Wireless APs), CW (Catalyst Wireless APs), MX (Security Appliances), MV (Smart Cameras), MT (Sensors), MG (Cellular Gateways), Z-series (Teleworker Gateways), LIC-* (Licenses), MA-* (Accessories/Modules), vMX (Virtual MX)

## Customisation

### Adjusting Score Weights
Edit the scoring section in `process_data()` to tune weights for your territory. For example, if LDOS urgency matters more than ecosystem depth in your region:

```python
# Increase LDOS weight
ldos_score = round(urgency * 2.0)  # was 1.5

# Decrease ecosystem weight  
ecosystem_score = min(10, eco_types * 2 + ...)  # reduce cap and multipliers
```

### Adjusting Tier Thresholds
Edit `assign_tier()` to change the score boundaries:

```python
def assign_tier(score):
    if score >= 80:    # was 70
        return 'Tier 1 - Immediate Fabric Opportunity'
    elif score >= 50:  # was 45
        return 'Tier 2 - Strong Candidate'
    ...
```

### Adding New SKU Patterns
Add entries to `MS_SWITCH_CATEGORIES` for new Meraki switch models or to `CATALYST_PATTERNS` for additional Catalyst platforms.

## EVPN Fabric Context

This tool is designed around the Cisco Meraki Cloud-Managed EVPN Fabric architecture:

- **Control Plane**: BGP EVPN for MAC/IP reachability distribution
- **Data Plane**: VXLAN encapsulation with VTEPs on fabric nodes
- **Underlay**: OSPF-based IP transport
- **Platform**: Catalyst 9300X (leaf/border), Catalyst 9500H (spine/border), managed from Meraki Dashboard
- **Software**: IOS-XE 17.18.2+ with Cloud Switching Advanced license
- **Access Layer**: Cisco/Meraki L2 switches with SGT/TrustSec support (C9350, C9300, C9200, MS390, MS150X/MS130X)

For more information:
- [Cloud EVPN Fabric Overview](https://documentation.meraki.com/Switching/Cloud_Management_with_IOS_XE/Design_and_Configure/Cloud_Fabric_(BGP-EVPN_VXLAN_Fabric))
- [Cloud EVPN Fabric Technical Guide](https://documentation.meraki.com/Switching/Cloud_Management_with_IOS_XE/Design_and_Configure/Cloud_Managed_EVPN_Fabric_Technical_Guide)
- [Cloud EVPN Fabric Installation / Lab Guide](https://documentation.meraki.com/Switching/Cloud_Management_with_IOS_XE/Design_and_Configure/Cloud-Managed_EVPN_Fabric_Installation_%2F%2F_Lab_Guide)

## License

Internal use. Not for external distribution.
