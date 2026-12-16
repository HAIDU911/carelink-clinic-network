# CareLink Clinic — Live Ping & Failover Checklist

**File:** `network/CareLink_Clinic_60_RealWorld_FIXED.pkt`  
**Open with:** Cisco Packet Tracer 9.0.1  
**Status before you start:** offline audit passed with 0 findings. Live results must be checked in Packet Tracer.

## Before testing

- [ ] Open the **FIXED** file and wait 60–90 seconds.
- [ ] Fast-forward time once (bottom-left simulation control) if devices are still amber.
- [ ] On each PC: **Desktop → Command Prompt → `ipconfig /all`**. Confirm the PC has a `10.x` address and the correct default gateway.
- [ ] On `ISB-EDGE-R1`, `ISB-EDGE-R2`, `LHR-LAB-R1`, `KHI-CLINIC-R1`: `show ip ospf neighbor`. Expect tunnel neighbors in `FULL` state.
- [ ] On both core switches: `show standby brief` and `show etherchannel summary`.
- [ ] On `ISB-VOICE-R1`: `show ephone registered`. Expect six phones.

Expected DHCP addresses (first lease after exclusions):

| Device | Expected IP | Gateway |
|---|---|---|
| ISB-PC-REC1 | 10.20.10.21 | 10.20.10.1 |
| ISB-PC-REC2 | 10.20.10.22 | 10.20.10.1 |
| ISB-PC-ADM1 | 10.20.50.21 | 10.20.50.1 |
| ISB-PC-LAB1 | 10.20.30.21 | 10.20.30.1 |
| ISB-PC-PHARM1 | 10.20.40.21 | 10.20.40.1 |
| LHR-PC-STAFF1 | 10.30.10.21 | 10.30.10.1 |
| KHI-PC-1 | 10.40.10.21 | 10.40.10.1 |
| ISB-SP-STAFF | 192.168.60.x | 192.168.60.1 |

If a lease differs by one or two addresses, use `ipconfig` to read its real address and ping that address instead.

## A. Basic ping tests (must pass)

| Done | From | Command | Expected |
|---|---|---|---|
| [ ] | `ISB-PC-REC1` | `ping 10.20.10.22` | 4 replies, 0% loss |
| [ ] | `ISB-PC-REC1` | `ping 10.20.20.21` | 4 replies, 0% loss |
| [ ] | `ISB-PC-REC1` | `ping 10.20.50.21` | 4 replies, 0% loss |
| [ ] | `ISB-PC-REC1` | `ping 10.20.55.21` | 4 replies, 0% loss |
| [ ] | `ISB-PC-REC1` | `ping 10.20.100.10` | 4 replies, 0% loss |
| [ ] | `ISB-PC-REC1` | `ping 10.20.110.10` | 4 replies, 0% loss |
| [ ] | `ISB-PC-REC1` | `ping 10.20.110.11` | 4 replies, 0% loss |
| [ ] | `ISB-PC-REC1` | `ping 8.8.8.8` | 4 replies, 0% loss |
| [ ] | `LHR-PC-STAFF1` | `ping 10.30.20.21` | Local branch VLAN test passes |
| [ ] | `LHR-PC-STAFF1` | `ping 10.20.100.10` | Branch to main over tunnel |
| [ ] | `LHR-PC-STAFF1` | `ping 10.40.10.21` | Branch to branch over tunnel |
| [ ] | `LHR-PC-STAFF1` | `ping 8.8.8.8` | Branch to Internet |
| [ ] | `KHI-PC-1` | `ping 10.20.100.10` | Branch to main over tunnel |
| [ ] | `KHI-PC-1` | `ping 10.30.10.21` | Branch to branch over tunnel |
| [ ] | `KHI-PC-1` | `ping 8.8.8.8` | Branch to Internet |
| [ ] | `ISB-EDGE-R1` | `ping 198.51.100.2` (source `203.0.113.2`) | Tunnel WAN reachability |
| [ ] | `ISB-EDGE-R2` | `ping 198.51.100.6` (source `203.0.113.6`) | Tunnel WAN reachability |

Useful router trace:

```text
show ip route 10.20.0.0
show ip route 10.30.0.0
show ip route 10.40.0.0
show ip ospf neighbor
```

## B. Policy tests (must be blocked)

| Done | From | Command | Expected |
|---|---|---|---|
| [ ] | `ISB-PC-REC1` | `ping 10.20.30.21` | Blocked by `RECEPTION-IN` (Lab is not reachable from Reception) |
| [ ] | `ISB-PC-REC1` | `ping 10.20.40.21` | Blocked by `RECEPTION-IN` (Pharmacy is not reachable from Reception) |
| [ ] | `ISB-PC-LAB1` | `ping 10.20.10.21` | Blocked (return traffic is denied by Reception ACL) |
| [ ] | `ISB-SP-STAFF` | `ping 10.20.100.10` | Blocked by `GUEST-IN` |
| [ ] | `ISB-SP-STAFF` | `ping 8.8.8.8` | Reply — Guest Internet is allowed |

## C. Failover tests (optional, after section A passes)

### C1. Core SW1 to ASA link failure

- [ ] On `ISB-CORE-SW1`: `conf t` → `int g0/1` → `shutdown`.
- [ ] Wait 20–30 seconds.
- [ ] On `ISB-CORE-SW2`: `show standby brief` → SW2 is Active for all VLAN groups.
- [ ] On `ISB-FW-ASA`: `show route` → backup route through `inside2` / `10.20.1.2` is usable.
- [ ] From `ISB-PC-REC1`: `ping 10.20.100.10` → replies.
- [ ] From `ISB-PC-REC1`: `ping 8.8.8.8` → replies.
- [ ] Restore: `int g0/1` → `no shutdown`. Wait for SW1 to preempt its groups.

### C2. Edge R1 ISP link failure

- [ ] On `ISB-EDGE-R1`: `conf t` → `int g0/0` → `shutdown`.
- [ ] Wait 20–30 seconds.
- [ ] On `ISB-EDGE-R2`: `show standby brief` → R2 is Active for group 1.
- [ ] From `ISB-PC-REC1`: `ping 8.8.8.8` → replies.
- [ ] From `LHR-PC-STAFF1`: `ping 10.20.100.10` → replies through R2's tunnels.
- [ ] Restore: `int g0/0` → `no shutdown`. Wait for R1 to preempt group 1.

## D. What to do if a test fails

1. Recheck the source PC has the expected IP and gateway.
2. On the first-hop router, run `show ip route <destination>`.
3. On `LHR-LAB-R1` / `KHI-CLINIC-R1` / edge routers, run `show ip ospf neighbor` and check that every tunnel is `FULL`.
4. If a tunnel is not `FULL`, check both ends:
   - `show run interface tunnel1`
   - `show run interface tunnel2`
   - both ends must have the same MD5 key and `no passive-interface TunnelX`.
5. Check HSRP state on the core switches: `show standby brief`.
6. Check the ASA route table: `show route`.
7. Do not keep a failed configuration — tell the evaluator what the expected path is and what you are checking.

## Result record

| Test group | Passed | Failed | Notes |
|---|---:|---:|---|
| A. Basic pings |  |  |  |
| B. Policy blocks |  |  |  |
| C. Failover |  |  |  |

Tested by: ____________________  Date: ____________
