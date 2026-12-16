# CareLink Clinic Network — Fixed Packet Tracer Project

This repository contains the repaired Cisco Packet Tracer project for the CareLink Clinic network, plus a demo slide deck, a written report, and a live ping/failover checklist.

**Open this file for the demo:** [`network/CareLink_Clinic_60_RealWorld_FIXED.pkt`](network/CareLink_Clinic_60_RealWorld_FIXED.pkt) in **Cisco Packet Tracer 9.0.1**.

> **Verification status**
> - Offline file/config audit: **PASS — 0 findings** (`pktlib 0.3.0`, 60 devices, 64 links).
> - The file decodes, reloads, and preserves all 22 labels and 13 drawings.
> - **Live ping replies were not run here**, because Packet Tracer is not installed in this environment. Run the tests in [`docs/Ping_Test_Checklist.md`](docs/Ping_Test_Checklist.md) in Packet Tracer before the demo.

---

## 1. What was broken

| Problem found in the original `.pkt` | Effect |
|---|---|
| All four OSPF routers had `passive-interface default`, with no exception for `Tunnel1` or `Tunnel2`. Area 0 also required MD5 authentication, but none of the eight tunnel interfaces had a key. | The edge and branch routers never formed OSPF neighbors. Branch-to-main and branch-to-branch routes were missing. |
| Branch NAT translated traffic to `10.20.0.0/16` as well as Internet traffic. | Branch devices arrived at the main site with a public NAT address, not their real `10.30.x.x` / `10.40.x.x` address. |
| Cloned devices shared hardware addresses. All multilayer switches shared base MAC `0001.96CC.3651`. All six IP phones shared `000A.F36A.A507`. Both core switches also had the same static MAC on every VLAN gateway. | STP, HSRP, ARP, and ephone registration are unreliable when two devices use the same MAC. Only one phone could match the single `ephone 1` entry. |
| The ASA inside interface connected only to `ISB-CORE-SW1`; `ISB-CORE-SW2` reached the ASA only through SW1 (`10.20.98.2`). | If SW1 or its ASA link failed, SW2 lost upstream access even though it was the HSRP standby. |
| Edge HSRP on `172.31.0.1` did not track the ISP-facing port `GigabitEthernet0/0`. | If the active edge router lost its ISP link, it stayed active and blackholed traffic. |

## 2. What changed

1. **Repaired OSPF over all branch/edge tunnels**
   - On `ISB-EDGE-R1`, `ISB-EDGE-R2`, `LHR-LAB-R1`, and `KHI-CLINIC-R1`:
     - added `no passive-interface Tunnel1` and `no passive-interface Tunnel2`;
     - added `ip ospf authentication message-digest` and `ip ospf message-digest-key 1 md5 CareLinkOSPF` to both tunnels;
     - kept the existing area-level MD5 authentication and router IDs.
2. **Stopped branch NAT from hiding internal traffic**
   - `LHR-LAB-R1` NAT ACL now denies `10.30.0.0/16 → 10.0.0.0/8` before permitting `10.30.0.0/16`.
   - `KHI-CLINIC-R1` NAT ACL now denies `10.40.0.0/16 → 10.0.0.0/8` before permitting `10.40.0.0/16`.
   - Internet traffic is still overloaded to the local WAN interface.
3. **Removed duplicate hardware addresses**
   - Removed the 22 static `mac-address 0001.96cc.36xx` commands from the core switch SVIs.
   - Gave cloned routers, switches, APs, and phones unique base MAC addresses.
   - Replaced duplicated IPv6 link-local addresses with addresses derived from each port's real MAC.
   - Assigned the six phone MACs in order: `000A.F36A.A507` through `000A.F36A.A50C`.
4. **Registered all six IP phones**
   - `ISB-VOICE-R1` now has `ephone 1` through `ephone 6` with `button 1:1` through `button 1:6`.
5. **Added a backup core-to-firewall inside path**
   - New link: `ISB-FW-ASA GigabitEthernet1/4` ↔ `ISB-CORE-SW2 GigabitEthernet0/1`.
   - SW2 port: `10.20.1.2/30`; ASA port: `10.20.1.1/30`, `nameif inside2`, security level 100.
   - ASA now has primary `route inside 10.20.0.0/16 → 10.20.0.2` (metric 1) and backup `route inside2 10.20.0.0/16 → 10.20.1.2` (metric 2).
   - SW2 default route now points directly to the ASA at `10.20.1.1` instead of through SW1.
6. **Added HSRP uplink tracking**
   - Core switches track `GigabitEthernet0/1`; a 20-point priority loss lets the peer core take over if one ASA link fails.
   - Edge routers track `GigabitEthernet0/0`; a 30-point loss lets the other edge router take over if the active ISP link fails.

## 3. Expected ping demo

Wait 60–90 seconds after opening the file for STP, HSRP, OSPF, and DHCP to settle. Then run these from **PC → Desktop → Command Prompt**. The table shows the **expected** result; tick each one in the live file.

| # | From | Command | Expected |
|---|---|---|---|
| 1 | `ISB-PC-REC1` | `ping 10.20.10.22` | Reply — same VLAN |
| 2 | `ISB-PC-REC1` | `ping 10.20.50.21` | Reply — VLAN 10 to VLAN 50 |
| 3 | `ISB-PC-REC1` | `ping 10.20.100.10` | Reply — main site to DNS server |
| 4 | `ISB-PC-REC1` | `ping 10.20.110.10` | Reply — main site to DMZ portal |
| 5 | `ISB-PC-REC1` | `ping 8.8.8.8` | Reply — main site to Internet web server |
| 6 | `LHR-PC-STAFF1` | `ping 10.20.100.10` | Reply — Lahore branch to main site over tunnel |
| 7 | `KHI-PC-1` | `ping 10.20.100.10` | Reply — Karachi branch to main site over tunnel |
| 8 | `LHR-PC-STAFF1` | `ping 10.40.10.21` | Reply — Lahore branch to Karachi branch |
| 9 | `LHR-PC-STAFF1` | `ping 8.8.8.8` | Reply — Lahore branch to Internet |
| 10 | `KHI-PC-1` | `ping 8.8.8.8` | Reply — Karachi branch to Internet |
| 11 | `ISB-PC-REC1` | `ping 10.20.30.21` | **Blocked** — Reception ACL denies Lab |
| 12 | `ISB-SP-STAFF` | `ping 10.20.100.10` | **Blocked** — Guest ACL denies internal networks |
| 13 | `ISB-SP-STAFF` | `ping 8.8.8.8` | Reply — Guest Internet access |

Router checks:

```text
show ip ospf neighbor              ! on ISB-EDGE-R1, ISB-EDGE-R2, LHR-LAB-R1, KHI-CLINIC-R1
show ip route ospf                 ! should show 10.20/16, 10.30/16, 10.40/16 as appropriate
show standby brief                 ! on both core switches and both edge routers
show etherchannel summary          ! on ISB-CORE-SW1 and ISB-CORE-SW2: Po1 should be bundled
show ephone registered             ! on ISB-VOICE-R1: six phones
```

## 4. Failover demo (after basic pings pass)

1. **Core-to-ASA link failure**
   - On `ISB-CORE-SW1`: `configure terminal` → `interface GigabitEthernet0/1` → `shutdown`.
   - Wait for HSRP convergence. On `ISB-CORE-SW2`, `show standby brief` should show it active for the VLAN groups.
   - Ping from a wired PC to `10.20.100.10` and `8.8.8.8`.
   - Undo with `no shutdown`.
2. **Edge ISP link failure**
   - On `ISB-EDGE-R1`: `configure terminal` → `interface GigabitEthernet0/0` → `shutdown`.
   - Wait for HSRP convergence. On `ISB-EDGE-R2`, `show standby brief` should show it active for group 1.
   - Ping from a wired PC to `8.8.8.8`.
   - Undo with `no shutdown`.

## 5. Remaining single points of failure

Redundancy is improved, not complete. These still have no live backup in this Packet Tracer design:

- the single **ASA 5506-X** firewall;
- the single **ISB-EDGE-SW** switch between both edge routers and the ASA;
- one branch router and one WAN uplink at each branch;
- one access switch per clinic block and one server switch;
- servers, printers, and phones connected by a single access link.

A second firewall/edge-switch pair and branch CPE redundancy would need extra devices and a larger redesign. That was not added blindly before a demo.

## 6. Repository contents

| Path | Purpose |
|---|---|
| `network/CareLink_Clinic_60_RealWorld_FIXED.pkt` | Repaired project — open this one in Packet Tracer 9.0.1 |
| `network/CareLink_Clinic_60_RealWorld_ORIGINAL.pkt` | Original uploaded project |
| `tools/apply_fixes.py` | Repeatable fix script (uses `pktlib==0.3.0`) |
| `tools/build_docs.py` | Rebuilds the slide deck and report (optional) |
| `requirements.txt` | Python dependency for the fix script |
| `requirements-docs.txt` | Optional dependencies for rebuilding the documents |
| `docs/CareLink_Clinic_Report.docx` / `.pdf` | Written report with fault analysis, ping plan, and limits |
| `docs/CareLink_Clinic_Demo.pptx` / `.pdf` | Demo presentation with ping slides |
| `docs/Ping_Test_Checklist.md` | Printable live test checklist |
| `docs/verification.txt` | Offline verification output |

## 7. Rebuild the fixed file

```bash
python -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python tools/apply_fixes.py \
  network/CareLink_Clinic_60_RealWorld_ORIGINAL.pkt \
  network/CareLink_Clinic_60_RealWorld_FIXED.pkt
```

`pktlib` is a third-party reader/writer for the Packet Tracer container. It is not a Cisco product. Always do the final check in Packet Tracer.

To rebuild the documents (optional):

```bash
.venv/bin/pip install -r requirements-docs.txt
.venv/bin/python tools/build_docs.py
```
