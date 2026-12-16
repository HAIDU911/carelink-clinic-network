#!/usr/bin/env python3
"""Apply CareLink Clinic fixes to a Packet Tracer file using pktlib.

Usage: python apply_fixes.py <input.pkt> <output.pkt>
Requires: pktlib==0.3.0 (pip install pktlib==0.3.0)
"""
import re
import sys
import warnings
from collections import defaultdict

import pktlib

OSPF_PASSWORD = "CareLinkOSPF"
OSPF_ROUTERS = ("ISB-EDGE-R1", "ISB-EDGE-R2", "LHR-LAB-R1", "KHI-CLINIC-R1")
CORE_HSRP_GROUPS = (10, 20, 30, 40, 50, 55, 60, 70, 99, 100)
PHONE_MACS = (
    "000A.F36A.A507",  # ephone 1: ISB-PH-REC1 (original MAC)
    "000A.F36A.A508",  # ephone 2: ISB-PH-REC2
    "000A.F36A.A509",  # ephone 3: ISB-PH-DOC1
    "000A.F36A.A50A",  # ephone 4: ISB-PH-DOC2
    "000A.F36A.A50B",  # ephone 5: LHR-PH-1
    "000A.F36A.A50C",  # ephone 6: LHR-PH-2
)
IP_PHONES = (
    "ISB-PH-REC1",
    "ISB-PH-REC2",
    "ISB-PH-DOC1",
    "ISB-PH-DOC2",
    "LHR-PH-1",
    "LHR-PH-2",
)
DEVICE_RE = re.compile(r"<DEVICE>.*?</DEVICE>", re.S)
NAME_RE = re.compile(r"<NAME[^>]*>([^<]+)</NAME>")
BASE_RE = re.compile(r"<BUILD_IN_ADDR>([^<]+)</BUILD_IN_ADDR>")
MAC_RE = re.compile(r"\b(?:[0-9A-Fa-f]{4}\.){2}[0-9A-Fa-f]{4}\b")


def link_local(mac: str) -> str:
    """EUI-64 link-local address for a MAC, as Packet Tracer stores it."""
    b = bytearray.fromhex(mac.replace(".", ""))
    b[0] ^= 0x02
    w = b[:3] + b"\xff\xfe" + b[3:]
    return "FE80::" + ":".join(f"{(w[i] << 8) | w[i + 1]:X}" for i in range(0, 8, 2))


def patch_cloned_hardware_ids(xml: str, net) -> str:
    """Give cloned devices unique base MACs, phone MACs and IPv6 link-locals."""
    blocks = list(DEVICE_RE.finditer(xml))
    meta = []  # [device name, current base MAC, device XML block]
    for match in blocks:
        block = match.group(0)
        name = NAME_RE.search(block).group(1)
        base_match = BASE_RE.search(block)
        meta.append([name, base_match.group(1).strip() if base_match else None, block])

    groups = defaultdict(list)
    for idx, (name, base, _block) in enumerate(meta):
        if base:
            groups[base].append((name, idx))

    existing = {m.upper() for m in MAC_RE.findall(xml)}
    phone_index = {name: i for i, name in enumerate(IP_PHONES)}
    changes = {}
    next_serial = 1
    for base, members in groups.items():
        if len(members) < 2:
            continue
        if any(name in phone_index for name, _ in members):
            assert len(members) == len(IP_PHONES) and all(
                name in phone_index for name, _ in members
            ), members
            for name, idx in members:
                new_mac = PHONE_MACS[phone_index[name]]
                if new_mac != base:
                    changes[idx] = new_mac
            continue
        for pos, (_name, idx) in enumerate(members):
            if pos == 0:
                continue  # keep the original base on the first device
            while True:
                new_mac = f"02CA.FE00.{next_serial:04X}"
                next_serial += 1
                if new_mac not in existing:
                    break
            existing.add(new_mac)
            changes[idx] = new_mac

    for idx, new_mac in changes.items():
        name, old_base, block = meta[idx]
        new_block = block.replace(
            f"<BUILD_IN_ADDR>{old_base}</BUILD_IN_ADDR>",
            f"<BUILD_IN_ADDR>{new_mac}</BUILD_IN_ADDR>",
            1,
        )
        assert new_block != block, (name, old_base, new_mac)
        meta[idx] = [name, new_mac, new_block]

    # Replace duplicated stored IPv6 link-locals with values derived from each
    # port's unique Ethernet MAC.
    for old_ll, owners in net.duplicate_link_locals().items():
        for owner in owners:
            dev, port = owner.split(".", 1)
            new_ll = link_local(net[dev][port].mac)
            if new_ll == old_ll:
                continue
            found = False
            for idx, (name, base, block) in enumerate(meta):
                if name == dev:
                    new_block = block.replace(f">{old_ll}<", f">{new_ll}<")
                    assert new_block != block, (dev, port, old_ll)
                    meta[idx] = [name, base, new_block]
                    found = True
                    break
            assert found, (dev, port)

    parts = []
    last = 0
    for match, (_name, _base, new_block) in zip(blocks, meta):
        parts.append(xml[last : match.start()])
        parts.append(new_block)
        last = match.end()
    parts.append(xml[last:])
    return "".join(parts)


def patch_xml(xml: str, net) -> str:
    xml = patch_cloned_hardware_ids(xml, net)

    # 1. Remove identical static MACs from both core switches' SVIs.
    #    HSRP must use each switch's own (now unique) physical MAC.
    xml, n_mac = re.subn(
        r"<LINE> mac-address 0001\.96cc\.360[0-9a-fA-F]</LINE>", "", xml
    )
    assert n_mac == 44, f"expected 44 SVI MAC lines (run + startup), removed {n_mac}"

    # 2. Point core switch 2's default route at its new direct ASA link.
    old_route = "<LINE>ip route 0.0.0.0 0.0.0.0 10.20.98.2 </LINE>"
    new_route = "<LINE>ip route 0.0.0.0 0.0.0.0 10.20.1.1 </LINE>"
    assert xml.count(old_route) == 2, xml.count(old_route)
    xml = xml.replace(old_route, new_route)

    # 3. Put the NAT exemption ahead of the permit in both branch NAT ACLs.
    for network, name in (("10.30.0.0", "LHR"), ("10.40.0.0", "KHI")):
        old = (
            "<LINE>ip access-list standard NAT-LIST</LINE>"
            f"<LINE> permit {network} 0.0.255.255</LINE>"
        )
        new = (
            "<LINE>ip access-list standard NAT-LIST</LINE>"
            f"<LINE> deny {network} 0.0.255.255 10.0.0.0 0.255.255.255</LINE>"
            f"<LINE> permit {network} 0.0.255.255</LINE>"
        )
        assert xml.count(old) == 2, (name, xml.count(old))
        xml = xml.replace(old, new)
    return xml


def apply(input_path: str, output_path: str) -> None:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        net = pktlib.load(input_path, strict=False)

        # --- Redundant firewall-to-core inside path -------------------------
        net["ISB-FW-ASA"]["GigabitEthernet1/4"].connect(
            net["ISB-CORE-SW2"]["GigabitEthernet0/1"], cable="straight"
        )
        net["ISB-CORE-SW2"].config(
            """
            interface GigabitEthernet0/1
             description to ISB-FW-ASA inside backup
             no switchport
             ip address 10.20.1.2 255.255.255.252
             no shutdown
            """
        )
        net["ISB-FW-ASA"].config(
            """
            interface GigabitEthernet1/4
             description to ISB-CORE-SW2 inside backup
             ip address 10.20.1.1 255.255.255.252
             nameif inside2
             security-level 100
             no shutdown
            route inside2 10.20.0.0 255.255.0.0 10.20.1.2 2
            """
        )

        # --- HSRP tracking: yield to the peer core if an ASA link fails -----
        for sw in ("ISB-CORE-SW1", "ISB-CORE-SW2"):
            for vlan in CORE_HSRP_GROUPS:
                net[sw].config(
                    f"interface Vlan{vlan}\n"
                    f" standby {vlan} track GigabitEthernet0/1 20"
                )

        # --- Edge HSRP tracking: yield if the local ISP link fails ----------
        for router in ("ISB-EDGE-R1", "ISB-EDGE-R2"):
            net[router].config(
                "interface GigabitEthernet0/1\n"
                " standby 1 track GigabitEthernet0/0 30"
            )

        # --- Repair OSPF over all branch / edge GRE tunnels -----------------
        for router in OSPF_ROUTERS:
            cmds = [
                "router ospf 1",
                " no passive-interface Tunnel1",
                " no passive-interface Tunnel2",
            ]
            for tunnel in ("Tunnel1", "Tunnel2"):
                cmds += [
                    f"interface {tunnel}",
                    " ip ospf authentication message-digest",
                    f" ip ospf message-digest-key 1 md5 {OSPF_PASSWORD}",
                ]
            net[router].config("\n".join(cmds))

        # --- Register all six IP phones on the central voice router ----------
        phone_cmds = []
        for number in range(2, 7):
            phone_cmds += [
                f"ephone {number}",
                " device-security-mode none",
                f" mac-address {PHONE_MACS[number - 1]}",
                " type 7960",
                f" button 1:{number}",
            ]
        net["ISB-VOICE-R1"].config("\n".join(phone_cmds))

        net.save(output_path)

    # Post-process the decoded XML for changes pktlib cannot express cleanly.
    raw = open(output_path, "rb").read()
    xml = pktlib.decode(raw).decode("utf-8")
    xml = patch_xml(xml, net)
    fixed = pktlib.encode(xml.encode("utf-8"))
    with open(output_path, "wb") as fh:
        fh.write(fixed)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        raise SystemExit("usage: apply_fixes.py INPUT.pkt OUTPUT.pkt")
    apply(sys.argv[1], sys.argv[2])
