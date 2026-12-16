#!/usr/bin/env python3
"""Build the CareLink demo slides, technical report and PDF companions."""
from __future__ import annotations

import html
from pathlib import Path

from lxml import etree
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from pptx import Presentation
from pptx.dml.color import RGBColor as PptxColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn as pptx_qn
from pptx.util import Inches as PInches
from pptx.util import Pt as PPt
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    KeepTogether,
    ListFlowable,
    ListItem,
    PageBreak,
    Paragraph,
    Preformatted,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
import reportlab

BASE = Path(__file__).resolve().parent.parent
OUT = BASE / "docs"
OUT.mkdir(exist_ok=True)

# ---------------------------------------------------------------------------
# Shared content
# ---------------------------------------------------------------------------
TITLE = "CareLink Clinic Network"
SUBTITLE = "Fault Repair & Demo Report"
DATE = "16 December 2026"
STATUS = (
    "Offline file/config audit: PASS (0 findings)  |  "
    "Live Packet Tracer ping test: still required"
)

FAULTS = [
    (
        "OSPF never started on the tunnels",
        "All four OSPF routers used passive-interface default with no Tunnel1/Tunnel2 exception. "
        "Area 0 required MD5 authentication, but none of the eight tunnel interfaces had a key.",
        "No branch-to-main or branch-to-branch routes were learned.",
    ),
    (
        "Branch NAT hid internal sources",
        "LHR and KHI translated every 10.30/16 or 10.40/16 flow, including traffic to 10.20/16.",
        "Main-site devices and the ASA could not see the real branch address.",
    ),
    (
        "Cloned devices shared hardware addresses",
        "All multilayer switches shared base MAC 0001.96CC.3651; all six phones shared "
        "000A.F36A.A507; all APs shared 0060.3E2E.5AAE. Both core switches also had the same "
        "static MAC on every VLAN SVI.",
        "STP, HSRP, ARP and phone registration can fail or flap.",
    ),
    (
        "Core 2 depended on Core 1 for upstream access",
        "The ASA connected only to ISB-CORE-SW1. ISB-CORE-SW2 used a default route through "
        "SW1's VLAN 98 address (10.20.98.2).",
        "If SW1 or its ASA link failed, SW2 lost upstream access.",
    ),
    (
        "HSRP did not track uplink health",
        "Edge routers did not track their ISP port G0/0. Core routers did not track their ASA port G0/1.",
        "A router could stay Active while its only uplink was down, blackholing traffic.",
    ),
    (
        "Only one IP phone could register",
        "The voice router had six DNs but only ephone 1, and all six phones had the same base MAC.",
        "Phones 2-6 had no matching registration entry.",
    ),
]

FIXES = [
    (
        "Tunnel routing repaired",
        "On ISB-EDGE-R1, ISB-EDGE-R2, LHR-LAB-R1 and KHI-CLINIC-R1: no passive-interface "
        "Tunnel1 / Tunnel2, plus ip ospf authentication message-digest and MD5 key 1 "
        "(CareLinkOSPF) on each tunnel.",
    ),
    (
        "NAT exemption added before the permit",
        "LHR denies 10.30.0.0/16 to 10.0.0.0/8 before permitting 10.30.0.0/16; KHI does the "
        "same for 10.40.0.0/16. Internet traffic still uses NAT overload.",
    ),
    (
        "Hardware identities made unique",
        "Removed 22 static SVI mac-address commands, assigned unique base MACs to cloned "
        "routers/switches/APs, and rebuilt duplicated IPv6 link-locals from each port MAC.",
    ),
    (
        "Voice registration completed",
        "Phones now use MACs 000A.F36A.A507 to 000A.F36A.A50C, matching ephone 1-6 with "
        "button 1:1 through button 1:6 on ISB-VOICE-R1.",
    ),
    (
        "Backup core-to-firewall inside link added",
        "ASA G1/4 (10.20.1.1/30, nameif inside2) connects to SW2 G0/1 (10.20.1.2/30). "
        "ASA backup route uses metric 2; SW2 default route points directly to 10.20.1.1.",
    ),
    (
        "HSRP uplink tracking enabled",
        "Core switches track G0/1 with decrement 20 on all ten HSRP groups; edge routers track "
        "G0/0 with decrement 30 on group 1.",
    ),
]

TUNNELS = [
    ("Edge R1 Tunnel1", "10.255.1.1/30", "LHR Tunnel1", "10.255.1.2/30"),
    ("Edge R2 Tunnel1", "10.255.1.5/30", "LHR Tunnel2", "10.255.1.6/30"),
    ("Edge R1 Tunnel2", "10.255.2.1/30", "KHI Tunnel1", "10.255.2.2/30"),
    ("Edge R2 Tunnel2", "10.255.2.5/30", "KHI Tunnel2", "10.255.2.6/30"),
]

PING_MAIN = [
    ("1", "ISB-PC-REC1", "ping 10.20.10.22", "Reply", "Same VLAN: Reception"),
    ("2", "ISB-PC-REC1", "ping 10.20.50.21", "Reply", "VLAN 10 to VLAN 50: Admin"),
    ("3", "ISB-PC-REC1", "ping 10.20.100.10", "Reply", "Main site to DNS server"),
    ("4", "ISB-PC-REC1", "ping 10.20.110.10", "Reply", "Main site to DMZ portal"),
    ("5", "ISB-PC-REC1", "ping 8.8.8.8", "Reply", "Main site to Internet web server"),
]

PING_WAN = [
    ("6", "LHR-PC-STAFF1", "ping 10.20.100.10", "Reply", "Lahore to main over tunnel"),
    ("7", "KHI-PC-1", "ping 10.20.100.10", "Reply", "Karachi to main over tunnel"),
    ("8", "LHR-PC-STAFF1", "ping 10.40.10.21", "Reply", "Lahore to Karachi over tunnels"),
    ("9", "LHR-PC-STAFF1", "ping 8.8.8.8", "Reply", "Lahore to Internet"),
    ("10", "KHI-PC-1", "ping 8.8.8.8", "Reply", "Karachi to Internet"),
]

PING_POLICY = [
    ("11", "ISB-PC-REC1", "ping 10.20.30.21", "Blocked", "Reception ACL denies Lab"),
    ("12", "ISB-SP-STAFF", "ping 10.20.100.10", "Blocked", "Guest ACL denies internal"),
    ("13", "ISB-SP-STAFF", "ping 8.8.8.8", "Reply", "Guest Internet is allowed"),
]

ALL_PINGS = PING_MAIN + PING_WAN + PING_POLICY

SPOFS = [
    "Single ASA 5506-X firewall (no second firewall or ASA failover pair)",
    "Single ISB-EDGE-SW switch between both edge routers and the ASA",
    "One branch router and one WAN uplink at each branch",
    "One access switch per clinic block and one ISB-SRV-SW server switch",
    "Servers, printers and IP phones each have a single access link",
]

ROUTER_CHECKS = [
    ("show ip ospf neighbor", "ISB-EDGE-R1/R2, LHR-LAB-R1, KHI-CLINIC-R1", "Tunnel neighbors in FULL state"),
    ("show ip route ospf", "All four OSPF routers", "10.20/16, 10.30/16, 10.40/16 routes present as expected"),
    ("show standby brief", "ISB-CORE-SW1/SW2 and ISB-EDGE-R1/R2", "Active/Standby roles are clear; tracking is enabled"),
    ("show etherchannel summary", "ISB-CORE-SW1/SW2", "Port-channel 1 is bundled and in use"),
    ("show ephone registered", "ISB-VOICE-R1", "Six phones registered"),
]

VERIFIED = [
    "Decoded and reloaded with pktlib 0.3.0; Packet Tracer version string 9.0.1.0858 preserved.",
    "60 devices, 64 links (one new ASA-to-core link), 22 labels and 13 drawings present.",
    "pktlib audit returns 0 findings; duplicate_macs() and duplicate_link_locals() are empty.",
    "No static SVI MAC remains on either core switch; all 20 HSRP tracking statements present.",
    "All eight tunnel interfaces have MD5 auth/key 1; both branch NAT ACLs have deny before permit.",
    "SW2 default route is 10.20.1.1 and both ASA inside routes are present.",
]

NOT_VERIFIED = [
    "No live ping, OSPF adjacency, HSRP election, DHCP or ephone registration was observed in Packet Tracer.",
    "Packet Tracer 9.0.1 was not available in this environment, so GUI loading and runtime behavior remain for the live check.",
    "Full high availability is not claimed: the ASA, edge switch, branch CPEs and access switches are still single points of failure.",
]

CLI_SNIPPET = """! LHR-LAB-R1 / KHI-CLINIC-R1 / ISB-EDGE-R1 / ISB-EDGE-R2
interface Tunnel1
 ip ospf authentication message-digest
 ip ospf message-digest-key 1 md5 CareLinkOSPF
interface Tunnel2
 ip ospf authentication message-digest
 ip ospf message-digest-key 1 md5 CareLinkOSPF
router ospf 1
 no passive-interface Tunnel1
 no passive-interface Tunnel2

! LHR NAT ACL (same idea for KHI with 10.40.0.0/16)
ip access-list standard NAT-LIST
 deny 10.30.0.0 0.0.255.255 10.0.0.0 0.255.255.255
 permit 10.30.0.0 0.0.255.255
"""

# ---------------------------------------------------------------------------
# PDF fonts
# ---------------------------------------------------------------------------
try:
    import matplotlib

    FONT_DIR = Path(matplotlib.__file__).parent / "mpl-data" / "fonts" / "ttf"
    PDF_FONTS = (
        "DejaVuSans.ttf",
        "DejaVuSans-Bold.ttf",
        "DejaVuSans-Oblique.ttf",
        "DejaVuSans-BoldOblique.ttf",
    )
    assert all((FONT_DIR / f).exists() for f in PDF_FONTS)
    PDF_FONT_NAMES = ("Vera.ttf", "VeraBd.ttf", "VeraIt.ttf", "VeraBI.ttf")
except Exception:
    import reportlab as _reportlab

    FONT_DIR = Path(_reportlab.__file__).parent / "fonts"
    PDF_FONTS = PDF_FONT_NAMES = ("Vera.ttf", "VeraBd.ttf", "VeraIt.ttf", "VeraBI.ttf")

pdfmetrics.registerFont(TTFont("Vera", str(FONT_DIR / PDF_FONTS[0])))
pdfmetrics.registerFont(TTFont("Vera-Bold", str(FONT_DIR / PDF_FONTS[1])))
pdfmetrics.registerFont(TTFont("Vera-Italic", str(FONT_DIR / PDF_FONTS[2])))
pdfmetrics.registerFont(TTFont("Vera-BoldItalic", str(FONT_DIR / PDF_FONTS[3])))
pdfmetrics.registerFontFamily(
    "Vera", normal="Vera", bold="Vera-Bold", italic="Vera-Italic", boldItalic="Vera-BoldItalic"
)

# Palette
NAVY = colors.HexColor("#0B1F33")
NAVY_2 = colors.HexColor("#153B56")
TEAL = colors.HexColor("#0E7C7B")
MINT = colors.HexColor("#E6F4F1")
PALE = colors.HexColor("#F4F7FA")
AMBER = colors.HexColor("#D97706")
AMBER_BG = colors.HexColor("#FFF4DE")
RED = colors.HexColor("#B42318")
RED_BG = colors.HexColor("#FDECEA")
GREEN = colors.HexColor("#12715B")
GREEN_BG = colors.HexColor("#E7F6F0")
GREY = colors.HexColor("#5B6B7A")
LINE = colors.HexColor("#D9E2EA")
WHITE = colors.white


def esc(value: str) -> str:
    return html.escape(str(value), quote=False)


# ===========================================================================
# PDF REPORT
# ===========================================================================
def build_report_pdf() -> None:
    path = OUT / "CareLink_Clinic_Report.pdf"
    doc = SimpleDocTemplate(
        str(path),
        pagesize=A4,
        leftMargin=0.72 * inch,
        rightMargin=0.72 * inch,
        topMargin=0.72 * inch,
        bottomMargin=0.68 * inch,
        title=f"{TITLE} - {SUBTITLE}",
        author="CareLink Clinic project",
    )
    usable_w = A4[0] - 1.44 * inch
    styles = getSampleStyleSheet()
    body = ParagraphStyle(
        "BodyVera", parent=styles["BodyText"], fontName="Vera", fontSize=9.2,
        leading=14, textColor=colors.HexColor("#1F2D3A"), spaceAfter=6,
    )
    small = ParagraphStyle("SmallVera", parent=body, fontSize=7.8, leading=11.2)
    tiny = ParagraphStyle("TinyVera", parent=body, fontSize=6.9, leading=9.4)
    h1 = ParagraphStyle(
        "H1Vera", parent=body, fontName="Vera-Bold", fontSize=16, leading=21,
        textColor=NAVY, spaceBefore=10, spaceAfter=9, keepWithNext=True,
    )
    h2 = ParagraphStyle(
        "H2Vera", parent=body, fontName="Vera-Bold", fontSize=11.3, leading=15,
        textColor=TEAL, spaceBefore=8, spaceAfter=4, keepWithNext=True,
    )
    kicker = ParagraphStyle(
        "Kicker", parent=body, fontName="Vera-Bold", fontSize=8, leading=11,
        textColor=TEAL, spaceAfter=3,
    )
    bullet = ParagraphStyle(
        "BulletVera", parent=body, leftIndent=10, bulletIndent=0, spaceAfter=3.5
    )
    th = ParagraphStyle(
        "TH", parent=body, fontName="Vera-Bold", fontSize=7.3, leading=9.6, textColor=WHITE
    )
    td = ParagraphStyle("TD", parent=body, fontSize=7.3, leading=9.7, spaceAfter=0)
    td_b = ParagraphStyle("TDB", parent=td, fontName="Vera-Bold")

    def P(text, style=body, color=None):
        t = esc(text)
        if color:
            t = f'<font color="{color}">{t}</font>'
        return Paragraph(t, style)

    def bullets(items, style=bullet, bullet_color=None):
        flows = []
        for item in items:
            txt = esc(item)
            if bullet_color:
                txt = f'<font color="{bullet_color}">&#9679;</font>&nbsp;&nbsp;{txt}'
                flows.append(ListItem(Paragraph(txt, style), leftIndent=0, value=None, bulletText=None))
            else:
                flows.append(ListItem(P(item, style)))
        return ListFlowable(
            flows,
            bulletType="bullet",
            start="\u2022",
            leftIndent=12,
            bulletFontName="Vera",
            bulletFontSize=8,
            bulletColor=TEAL,
            spaceAfter=4,
        )

    def pdf_table(headers, rows, widths, header_bg=NAVY, font_size=7.3, highlight=None):
        data = [[Paragraph(esc(h), th) for h in headers]]
        for r in rows:
            cells = []
            for c in r:
                ctext = str(c)
                style = td
                color = None
                if highlight == "expected":
                    if "Blocked" in ctext:
                        color = "#B42318"
                        style = ParagraphStyle("tdred", parent=td_b, textColor=RED)
                    elif ctext.strip() == "Reply":
                        color = "#12715B"
                        style = ParagraphStyle("tdgreen", parent=td_b, textColor=GREEN)
                cells.append(Paragraph(esc(ctext), style))
            data.append(cells)
        t = Table(data, colWidths=widths, repeatRows=1)
        style_cmds = [
            ("BACKGROUND", (0, 0), (-1, 0), header_bg),
            ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 4.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
            ("LINEBELOW", (0, 0), (-1, 0), 0.6, header_bg),
            ("LINEBELOW", (0, 1), (-1, -1), 0.35, LINE),
            ("BOX", (0, 0), (-1, -1), 0.45, LINE),
        ]
        for i in range(1, len(data)):
            if i % 2 == 0:
                style_cmds.append(("BACKGROUND", (0, i), (-1, i), PALE))
        t.setStyle(TableStyle(style_cmds))
        return t

    def callout(title, lines, bg=AMBER_BG, accent=AMBER):
        inner = [Paragraph(f"<b>{esc(title)}</b>", ParagraphStyle(
            "coT", parent=body, fontName="Vera-Bold", fontSize=8.6, leading=11.5,
            textColor=colors.HexColor("#7A3E00"), spaceAfter=3))]
        for ln in lines:
            inner.append(Paragraph(f"&#8226;&nbsp;&nbsp;{esc(ln)}", ParagraphStyle(
                "coB", parent=body, fontSize=8.1, leading=11.5,
                textColor=colors.HexColor("#3B2A16"), spaceAfter=2)))
        t = Table([[inner]], colWidths=[usable_w])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), bg),
            ("LINEBEFORE", (0, 0), (0, -1), 4, accent),
            ("LEFTPADDING", (0, 0), (-1, -1), 11),
            ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ("TOPPADDING", (0, 0), (-1, -1), 8),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ]))
        return t

    story = []

    # Cover block
    cover = Table(
        [[
            Paragraph(
                f'<font color="#7FD1CF" size="9"><b>CARE LINK CLINIC  /  NETWORK ENGINEERING</b></font><br/><br/>'
                f'<font color="#FFFFFF" size="27"><b>{esc(TITLE)}</b></font><br/>'
                f'<font color="#D8E6EF" size="16">{esc(SUBTITLE)}</font><br/><br/>'
                f'<font color="#9FC3D6" size="9">Cisco Packet Tracer 9.0.1  |  60 devices  |  64 links</font><br/>'
                f'<font color="#9FC3D6" size="9">{esc(DATE)}</font>',
                ParagraphStyle("Cover", fontName="Vera", leading=17, textColor=WHITE),
            )
        ]],
        colWidths=[usable_w],
    )
    cover.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), NAVY),
        ("LEFTPADDING", (0, 0), (-1, -1), 28),
        ("RIGHTPADDING", (0, 0), (-1, -1), 28),
        ("TOPPADDING", (0, 0), (-1, -1), 38),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 36),
    ]))
    story += [Spacer(1, 0.25 * inch), cover, Spacer(1, 16)]
    story.append(callout(
        "READ THIS FIRST - Verification status",
        [
            "Offline file and configuration audit passed with 0 findings.",
            "Live ping replies, OSPF neighbors, HSRP elections and ephone registration were NOT run here; "
            "Packet Tracer is not installed in this environment.",
            "Open CareLink_Clinic_60_RealWorld_FIXED.pkt in Packet Tracer 9.0.1 and run the live checklist before the demo.",
        ],
    ))
    story += [Spacer(1, 12)]
    story.append(Paragraph("Project at a glance", h2))
    story.append(pdf_table(
        ["Item", "Result"],
        [
            ("Demo file", "network/CareLink_Clinic_60_RealWorld_FIXED.pkt"),
            ("File format", "Packet Tracer 9.0.1.0858 container; decoded, edited and re-encoded with pktlib 0.3.0"),
            ("Topology", "60 devices, 64 links, 22 on-canvas labels, 13 drawings"),
            ("Sites", "Main clinic 10.20.0.0/16  |  Branch Lab 10.30.0.0/16  |  Satellite Pharmacy 10.40.0.0/16"),
            ("Offline audit", "0 findings; duplicates of base MACs / SVI MACs / IPv6 link-locals cleared"),
            ("Demo package", "FIXED project, demo slides (PPTX + PDF), this report (DOCX + PDF), live checklist"),
        ],
        widths=[1.35 * inch, usable_w - 1.35 * inch],
        header_bg=TEAL,
    ))
    story.append(PageBreak())

    # 1. Executive summary
    story.append(Paragraph("1. Executive summary", h1))
    story.append(P(
        "The original project had the right topology and the right intent, but several faults combined "
        "to stop the demonstration from being reliable. The most serious was that OSPF was shut down on "
        "all four branch/edge GRE tunnels, so the branches never learned routes to the main clinic or to "
        "each other. Two related faults made branch traffic harder to diagnose: branch NAT hid internal "
        "addresses, and cloned devices reused base MAC addresses that Packet Tracer uses for switching, "
        "HSRP and phone registration."
    ))
    story.append(P(
        "The fixed project repairs the tunnel routing and NAT policy, removes the duplicate hardware "
        "identities, completes the six-phone registration, and adds a real backup inside path between "
        "the ASA and ISB-CORE-SW2. HSRP tracking was added on both core switches and both edge routers "
        "so that a failed uplink makes the router yield to its peer."
    ))
    story.append(P(
        "The result is a much stronger demo file, but it is not full high availability. The ASA, the edge "
        "switch, each branch router and each access switch are still single points of failure. Those "
        "limits are listed in Section 6.3 so the team can present the design honestly."
    ))
    story.append(Spacer(1, 4))
    story.append(callout(
        "What was verified offline",
        VERIFIED,
        bg=GREEN_BG,
        accent=GREEN,
    ))

    # 2. Original faults
    story.append(Paragraph("2. What was wrong in the original file", h1))
    story.append(P(
        "The table below separates the root cause from its visible effect. A fault that only looks like "
        "'ping does not work' is usually one of these configuration errors underneath."
    ))
    story.append(pdf_table(
        ["Fault", "Root cause in the saved configuration", "Effect on the demo"],
        [(a, b, c) for a, b, c in FAULTS],
        widths=[1.22 * inch, 2.92 * inch, usable_w - 4.14 * inch],
    ))
    story.append(Spacer(1, 6))
    story.append(Paragraph("Why the tunnels were down", h2))
    story.append(P(
        "Each of ISB-EDGE-R1, ISB-EDGE-R2, LHR-LAB-R1 and KHI-CLINIC-R1 had these two facts in its OSPF block:"
    ))
    story.append(Preformatted(
        "router ospf 1\n"
        " area 0 authentication message-digest\n"
        " passive-interface default\n"
        " network ... area 0",
        ParagraphStyle("CodeVera", fontName="Vera", fontSize=7.5, leading=10.5,
                       textColor=colors.HexColor("#173B57"), backColor=PALE,
                       leftIndent=8, rightIndent=8, spaceBefore=2, spaceAfter=7),
    ))
    story.append(P(
        "passive-interface default stops OSPF hellos on every interface unless an explicit no passive-interface "
        "Tunnel1 / Tunnel2 is present. The area also required MD5 authentication, but no tunnel interface had "
        "an MD5 key. Both problems must be fixed for a neighbor to reach FULL state; fixing only one would "
        "still leave every tunnel down."
    ))

    # 3. Repairs
    story.append(Paragraph("3. Repairs applied", h1))
    story.append(P(
        "The fix was applied by a repeatable script, tools/apply_fixes.py, using pktlib 0.3.0 to read and write "
        "the Packet Tracer container. The original file is kept unchanged under network/."
    ))
    story.append(pdf_table(
        ["Change", "What is now in the fixed file"],
        FIXES,
        widths=[1.65 * inch, usable_w - 1.65 * inch],
    ))
    story.append(Spacer(1, 6))
    story.append(Paragraph("3.1 Key router commands", h2))
    story.append(P(
        "The same OSPF authentication key is used on all eight tunnels. That is a lab key for the demo; "
        "it is not presented as a production secret."
    ))
    story.append(Preformatted(
        CLI_SNIPPET,
        ParagraphStyle("CodeVera2", fontName="Vera", fontSize=7.2, leading=10.1,
                       textColor=colors.HexColor("#173B57"), backColor=PALE,
                       leftIndent=8, rightIndent=8, spaceBefore=3, spaceAfter=7),
    ))
    story.append(Paragraph("3.2 Backup core-to-firewall design", h2))
    story.append(P(
        "Before the fix, the ASA had one inside link to SW1 and SW2 could reach the ASA only through SW1's "
        "VLAN 98 SVI. That made SW1 a hidden single point of failure for the whole main site. The fixed file "
        "adds a direct link from ASA G1/4 to SW2 G0/1, puts 10.20.1.1/30 and 10.20.1.2/30 on that link, and "
        "uses a floating static route on the ASA (primary metric 1 through SW1, backup metric 2 through SW2). "
        "SW2 now sends its default traffic directly to 10.20.1.1. With HSRP tracking on G0/1, losing one "
        "core-to-ASA link makes that core lower its priority by 20 and the peer takes over."
    ))

    # 4. Design and tunnel table
    story.append(Paragraph("4. Network design after repair", h1))
    story.append(P(
        "The logical layout is unchanged: a main clinic on 10.20.0.0/16, a Lahore branch on 10.30.0.0/16, "
        "a Karachi satellite pharmacy on 10.40.0.0/16, two simulated ISPs exchanging routes over eBGP, and an "
        "Internet web server at 8.8.8.8/24. The main site keeps its dual core switches, dual-homed access "
        "switches, HSRP gateways and LACP EtherChannel between the two cores."
    ))
    story.append(Paragraph("4.1 Branch and edge GRE tunnels", h2))
    story.append(pdf_table(
        ["Edge endpoint", "Edge IP", "Branch endpoint", "Branch IP"],
        TUNNELS,
        widths=[1.45 * inch, 1.2 * inch, 1.45 * inch, usable_w - 4.1 * inch],
        header_bg=TEAL,
    ))
    story.append(Spacer(1, 5))
    story.append(P(
        "LHR-LAB-R1 is an area border router between area 0 (tunnels) and area 10 (10.30.0.0/16). "
        "KHI-CLINIC-R1 is an area border router between area 0 and area 20 (10.40.0.0/16). The edge routers "
        "redistribute their static route to 10.20.0.0/16 into OSPF, and both branches advertise their LAN "
        "summary into area 0. That gives every router the routes it needs for branch-to-main and "
        "branch-to-branch traffic."
    ))
    story.append(Paragraph("4.2 HSRP roles", h2))
    story.append(bullets([
        "Main gateways 10.20.<VLAN>.1: ISB-CORE-SW1 is active for VLAN 10, 30, 50 and 99; ISB-CORE-SW2 is active for VLAN 20, 40, 55, 60, 70 and 100.",
        "Edge WAN gateway 172.31.0.1: ISB-EDGE-R1 is active (priority 110) and ISB-EDGE-R2 is standby (priority 100).",
        "Every active/standby role now has uplink tracking: G0/1 on the core switches and G0/0 on the edge routers.",
    ]))

    # 5. Ping plan
    story.append(Paragraph("5. Ping demonstration plan", h1))
    story.append(callout(
        "Expected results, not observed results",
        [
            "These are the results the repaired configuration should produce. Run every test in Packet Tracer and tick the checklist.",
            "Wait 60-90 seconds after opening the file for STP, HSRP, OSPF and DHCP to settle. Use ipconfig /all to confirm each PC's real leased address before pinging.",
        ],
        bg=AMBER_BG,
        accent=AMBER,
    ))
    story.append(Spacer(1, 7))
    story.append(Paragraph("5.1 Main clinic tests", h2))
    story.append(pdf_table(
        ["#", "From", "Command", "Expected", "Purpose"],
        PING_MAIN,
        widths=[0.3 * inch, 1.2 * inch, 1.52 * inch, 0.72 * inch, usable_w - 3.74 * inch],
        highlight="expected",
    ))
    story.append(Spacer(1, 6))
    story.append(Paragraph("5.2 Branch, WAN and Internet tests", h2))
    story.append(pdf_table(
        ["#", "From", "Command", "Expected", "Purpose"],
        PING_WAN,
        widths=[0.3 * inch, 1.2 * inch, 1.52 * inch, 0.72 * inch, usable_w - 3.74 * inch],
        highlight="expected",
    ))
    story.append(Spacer(1, 6))
    story.append(Paragraph("5.3 Negative policy tests", h2))
    story.append(pdf_table(
        ["#", "From", "Command", "Expected", "Policy being shown"],
        PING_POLICY,
        widths=[0.3 * inch, 1.2 * inch, 1.52 * inch, 0.72 * inch, usable_w - 3.74 * inch],
        highlight="expected",
    ))
    story.append(Spacer(1, 5))
    story.append(P(
        "If a PC has a different DHCP lease (for example 10.20.20.22 instead of .21), ping the address shown "
        "by ipconfig /all. The exact host number is less important than the path and the result."
    ))
    story.append(Paragraph("5.4 Router verification commands", h2))
    story.append(pdf_table(
        ["Command", "Run on", "Look for"],
        ROUTER_CHECKS,
        widths=[1.45 * inch, 1.65 * inch, usable_w - 3.1 * inch],
        header_bg=TEAL,
    ))

    # 6. Failover
    story.append(Paragraph("6. Failover demonstration", h1))
    story.append(P(
        "Run these only after the basic ping tests pass. Restore each interface after the test so the file is "
        "back to its normal state before saving or presenting the next part."
    ))
    story.append(Paragraph("6.1 Core SW1 to ASA link failure", h2))
    story.append(bullets([
        "On ISB-CORE-SW1 enter configure terminal, interface GigabitEthernet0/1, then shutdown. Wait 20-30 seconds.",
        "On ISB-CORE-SW2 run show standby brief: it should be Active for all VLAN groups. On the ASA, show route should make the inside2 backup path usable.",
        "From ISB-PC-REC1 ping 10.20.100.10 and 8.8.8.8. Both should reply through SW2 and the backup ASA link.",
        "Restore with interface GigabitEthernet0/1 then no shutdown. SW1 should preempt its original groups after the priority timer.",
    ]))
    story.append(Paragraph("6.2 Edge R1 ISP link failure", h2))
    story.append(bullets([
        "On ISB-EDGE-R1 enter configure terminal, interface GigabitEthernet0/0, then shutdown. Wait 20-30 seconds.",
        "On ISB-EDGE-R2 run show standby brief: R2 should be Active for group 1 because R1's priority dropped from 110 to 80.",
        "From ISB-PC-REC1 ping 8.8.8.8 and from LHR-PC-STAFF1 ping 10.20.100.10. Both should use R2 and R2's tunnels.",
        "Restore with interface GigabitEthernet0/0 then no shutdown.",
    ]))
    story.append(Paragraph("6.3 Remaining single points of failure", h2))
    story.append(P(
        "Do not claim full high availability. The repaired design removes two important single points (SW1 as "
        "the only ASA path, and edge HSRP staying active with a dead ISP link), but these remain:"
    ))
    story.append(bullets(SPOFS))
    story.append(P(
        "A second ASA/edge-switch pair and branch CPE redundancy need extra hardware and a larger design. "
        "They were not added silently before a demo."
    ))

    # 7. Verification and conclusion
    story.append(Paragraph("7. Verification, limits and conclusion", h1))
    story.append(Paragraph("7.1 Verified offline", h2))
    story.append(bullets(VERIFIED))
    story.append(Paragraph("7.2 Not verified here", h2))
    story.append(bullets(NOT_VERIFIED))
    story.append(Paragraph("7.3 Before the demo", h2))
    story.append(bullets([
        "Open network/CareLink_Clinic_60_RealWorld_FIXED.pkt in Cisco Packet Tracer 9.0.1, not the original file.",
        "Wait 60-90 seconds, then check DHCP leases and OSPF neighbors before starting the presentation.",
        "Run the 10 positive ping tests, three policy tests and two failover tests from docs/Ping_Test_Checklist.md.",
        "Keep the slide that lists remaining single points of failure. It makes the engineering answer stronger, not weaker.",
        "If the live PT result differs, record what the device shows and debug from the first-hop router toward the destination; do not hide a failed test.",
    ]))
    story.append(P(
        "Conclusion: the repaired file addresses the concrete configuration faults behind the failed pings, "
        "removes the cloned-identity problems, completes phone registration and adds meaningful redundancy "
        "at the core/firewall and edge boundaries. It is ready for the live Packet Tracer verification "
        "that must happen before the demo."
    ))

    # Appendix
    story.append(PageBreak())
    story.append(Paragraph("Appendix A - Phone mapping", h1))
    story.append(pdf_table(
        ["Ephone", "Phone device", "Phone MAC (base)", "Button / DN"],
        [
            ("1", "ISB-PH-REC1", "000A.F36A.A507", "button 1:1 / 2001"),
            ("2", "ISB-PH-REC2", "000A.F36A.A508", "button 1:2 / 2002"),
            ("3", "ISB-PH-DOC1", "000A.F36A.A509", "button 1:3 / 2003"),
            ("4", "ISB-PH-DOC2", "000A.F36A.A50A", "button 1:4 / 2004"),
            ("5", "LHR-PH-1", "000A.F36A.A50B", "button 1:5 / 2005"),
            ("6", "LHR-PH-2", "000A.F36A.A50C", "button 1:6 / 2006"),
        ],
        widths=[0.7 * inch, 1.35 * inch, 1.65 * inch, usable_w - 3.7 * inch],
        header_bg=TEAL,
    ))
    story.append(Spacer(1, 10))
    story.append(Paragraph("Appendix B - File fingerprints and rebuild", h1))
    story.append(pdf_table(
        ["File", "SHA-256"],
        [
            ("CareLink_Clinic_60_RealWorld_ORIGINAL.pkt",
             "05db00584bb5f93aa0228566860b6f2c0fde759c557d96ba27c2df6b8e403409"),
            ("CareLink_Clinic_60_RealWorld_FIXED.pkt",
             "4163ffcb840bf8f5b18546e8d5189feefd4150e88f33f2320df81ff755932345"),
        ],
        widths=[2.25 * inch, usable_w - 2.25 * inch],
        font_size=6.8,
    ))
    story.append(Spacer(1, 8))
    story.append(P("Rebuild command:", td_b))
    story.append(Preformatted(
        "python -m venv .venv\n"
        ".venv/bin/pip install -r requirements.txt\n"
        ".venv/bin/python tools/apply_fixes.py \\\n"
        "  network/CareLink_Clinic_60_RealWorld_ORIGINAL.pkt \\\n"
        "  network/CareLink_Clinic_60_RealWorld_FIXED.pkt",
        ParagraphStyle("CodeAppendix", fontName="Vera", fontSize=7.2, leading=10.2,
                       textColor=colors.HexColor("#173B57"), backColor=PALE,
                       leftIndent=8, rightIndent=8, spaceBefore=2, spaceAfter=7),
    ))

    def header_footer(canv, doc_):
        canv.saveState()
        w, h = A4
        if doc_.page > 1:
            canv.setFillColor(NAVY)
            canv.rect(0, h - 0.34 * inch, w, 0.34 * inch, stroke=0, fill=1)
            canv.setFillColor(WHITE)
            canv.setFont("Vera-Bold", 7.2)
            canv.drawString(0.72 * inch, h - 0.22 * inch, "CARE LINK CLINIC  |  FAULT REPAIR & DEMO REPORT")
            canv.setFont("Vera", 7.2)
            canv.drawRightString(w - 0.72 * inch, h - 0.22 * inch, "Offline audit: 0 findings  |  live ping check pending")
        canv.setStrokeColor(LINE)
        canv.setLineWidth(0.5)
        canv.line(0.72 * inch, 0.48 * inch, w - 0.72 * inch, 0.48 * inch)
        canv.setFillColor(GREY)
        canv.setFont("Vera", 7)
        canv.drawString(0.72 * inch, 0.32 * inch, f"{TITLE}  |  {DATE}")
        canv.drawRightString(w - 0.72 * inch, 0.32 * inch, f"Page {doc_.page}")
        canv.restoreState()

    doc.build(story, onFirstPage=header_footer, onLaterPages=header_footer)
    print("wrote", path)


# ===========================================================================
# DOCX REPORT
# ===========================================================================
def build_report_docx() -> None:
    path = OUT / "CareLink_Clinic_Report.docx"
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.7)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.72)
    sec.right_margin = Inches(0.72)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.08

    for name, size, color, before, after in [
        ("Heading 1", 16, "0B1F33", 14, 6),
        ("Heading 2", 12, "0E7C7B", 10, 4),
        ("Heading 3", 10.5, "153B56", 8, 3),
    ]:
        st = doc.styles[name]
        st.font.name = "Calibri"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor.from_string(color)
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True

    def shade(cell, hex_color):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), hex_color)
        tcPr.append(shd)

    def cell_margins(cell, top=70, bottom=70, left=85, right=85):
        tcPr = cell._tc.get_or_add_tcPr()
        mar = OxmlElement("w:tcMar")
        for key, val in (("top", top), ("bottom", bottom), ("start", left), ("end", right)):
            el = OxmlElement(f"w:{key}")
            el.set(qn("w:w"), str(val))
            el.set(qn("w:type"), "dxa")
            mar.append(el)
        tcPr.append(mar)

    def set_repeat_header(row):
        trPr = row._tr.get_or_add_trPr()
        tblHeader = OxmlElement("w:tblHeader")
        tblHeader.set(qn("w:val"), "true")
        trPr.append(tblHeader)

    def add_table(headers, rows, widths, header_bg="0B1F33", font_size=8.6, expected=False):
        table = doc.add_table(rows=1, cols=len(headers))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        table.style = "Table Grid"
        hdr = table.rows[0]
        set_repeat_header(hdr)
        for i, h in enumerate(headers):
            c = hdr.cells[i]
            c.width = Inches(widths[i])
            shade(c, header_bg)
            cell_margins(c)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(h))
            r.font.bold = True
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            r.font.name = "Calibri"
        for ridx, row in enumerate(rows):
            tr = table.add_row()
            for i, val in enumerate(row):
                c = tr.cells[i]
                c.width = Inches(widths[i])
                if ridx % 2 == 1:
                    shade(c, "F4F7FA")
                if expected and i == 3:
                    if "Blocked" in str(val):
                        shade(c, "FDECEA")
                    elif str(val).strip() == "Reply":
                        shade(c, "E7F6F0")
                cell_margins(c)
                p = c.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(str(val))
                r.font.size = Pt(font_size)
                r.font.name = "Calibri"
                if i == 0 and len(headers) > 2:
                    r.font.bold = True
                if expected and i == 3:
                    r.font.bold = True
                    if "Blocked" in str(val):
                        r.font.color.rgb = RGBColor(0xB4, 0x23, 0x18)
                    elif str(val).strip() == "Reply":
                        r.font.color.rgb = RGBColor(0x12, 0x71, 0x5B)
        doc.add_paragraph().paragraph_format.space_after = Pt(1)
        return table

    def add_bullets(items):
        for item in items:
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(3)
            p.add_run(item)

    def add_callout(title, lines, bg="FFF4DE", border="D97706", title_color="7A3E00"):
        t = doc.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        c = t.rows[0].cells[0]
        c.width = Inches(6.9)
        shade(c, bg)
        cell_margins(c, 110, 110, 160, 140)
        tcPr = c._tc.get_or_add_tcPr()
        borders = OxmlElement("w:tcBorders")
        left = OxmlElement("w:left")
        left.set(qn("w:val"), "single")
        left.set(qn("w:sz"), "24")
        left.set(qn("w:color"), border)
        borders.append(left)
        tcPr.append(borders)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(title)
        r.font.bold = True
        r.font.size = Pt(9.6)
        r.font.color.rgb = RGBColor.from_string(title_color)
        for line in lines:
            p2 = c.add_paragraph()
            p2.paragraph_format.space_after = Pt(2)
            p2.paragraph_format.left_indent = Inches(0.1)
            r2 = p2.add_run("•  " + line)
            r2.font.size = Pt(9)
            r2.font.color.rgb = RGBColor(0x3B, 0x2A, 0x16)
        doc.add_paragraph().paragraph_format.space_after = Pt(1)

    def add_code(text):
        t = doc.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        c = t.rows[0].cells[0]
        c.width = Inches(6.9)
        shade(c, "F4F7FA")
        cell_margins(c, 100, 100, 130, 130)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        lines = text.splitlines()
        for i, line in enumerate(lines):
            if i:
                p.add_run().add_break()
            r = p.add_run(line)
            r.font.name = "Consolas"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
            r.font.size = Pt(8.2)
            r.font.color.rgb = RGBColor(0x17, 0x3B, 0x57)
        doc.add_paragraph().paragraph_format.space_after = Pt(1)

    # Footer with page number
    footer_p = sec.footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = footer_p.add_run(f"{TITLE}  |  {DATE}  |  Page ")
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(0x5B, 0x6B, 0x7A)
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = "PAGE"
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "end")
    run2 = footer_p.add_run()
    run2._r.append(fldChar1)
    run2._r.append(instrText)
    run2._r.append(fldChar2)
    run2.font.size = Pt(8)
    run2.font.color.rgb = RGBColor(0x5B, 0x6B, 0x7A)

    # Cover
    cover = doc.add_table(rows=1, cols=1)
    cover.alignment = WD_TABLE_ALIGNMENT.CENTER
    cover.autofit = False
    c = cover.rows[0].cells[0]
    c.width = Inches(6.9)
    shade(c, "0B1F33")
    cell_margins(c, 500, 420, 320, 280)
    p = c.paragraphs[0]
    p.paragraph_format.space_after = Pt(8)
    r = p.add_run("CARE LINK CLINIC  /  NETWORK ENGINEERING")
    r.font.bold = True
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(0x7F, 0xD1, 0xCF)
    p2 = c.add_paragraph()
    p2.paragraph_format.space_after = Pt(4)
    r2 = p2.add_run(TITLE)
    r2.font.bold = True
    r2.font.size = Pt(30)
    r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p3 = c.add_paragraph()
    p3.paragraph_format.space_after = Pt(16)
    r3 = p3.add_run(SUBTITLE)
    r3.font.size = Pt(17)
    r3.font.color.rgb = RGBColor(0xD8, 0xE6, 0xEF)
    p4 = c.add_paragraph()
    p4.paragraph_format.space_after = Pt(2)
    r4 = p4.add_run("Cisco Packet Tracer 9.0.1  |  60 devices  |  64 links")
    r4.font.size = Pt(9.5)
    r4.font.color.rgb = RGBColor(0x9F, 0xC3, 0xD6)
    p5 = c.add_paragraph()
    r5 = p5.add_run(DATE)
    r5.font.size = Pt(9.5)
    r5.font.color.rgb = RGBColor(0x9F, 0xC3, 0xD6)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_callout(
        "READ THIS FIRST - Verification status",
        [
            "Offline file and configuration audit passed with 0 findings.",
            "Live ping replies, OSPF neighbors, HSRP elections and ephone registration were NOT run here; Packet Tracer is not installed in this environment.",
            "Open network/CareLink_Clinic_60_RealWorld_FIXED.pkt in Packet Tracer 9.0.1 and run the live checklist before the demo.",
        ],
    )
    doc.add_heading("Project at a glance", level=2)
    add_table(
        ["Item", "Result"],
        [
            ("Demo file", "network/CareLink_Clinic_60_RealWorld_FIXED.pkt"),
            ("File format", "Packet Tracer 9.0.1.0858 container; decoded, edited and re-encoded with pktlib 0.3.0"),
            ("Topology", "60 devices, 64 links, 22 on-canvas labels, 13 drawings"),
            ("Sites", "Main clinic 10.20.0.0/16  |  Branch Lab 10.30.0.0/16  |  Satellite Pharmacy 10.40.0.0/16"),
            ("Offline audit", "0 findings; duplicate base MACs, SVI MACs and IPv6 link-locals cleared"),
            ("Demo package", "FIXED project, demo slides (PPTX + PDF), this report (DOCX + PDF), live checklist"),
        ],
        [1.35, 5.55],
        header_bg="0E7C7B",
    )
    doc.add_page_break()

    # 1
    doc.add_heading("1. Executive summary", level=1)
    doc.add_paragraph(
        "The original project had the right topology and the right intent, but several faults combined "
        "to stop the demonstration from being reliable. The most serious was that OSPF was shut down on "
        "all four branch/edge GRE tunnels, so the branches never learned routes to the main clinic or to "
        "each other. Two related faults made branch traffic harder to diagnose: branch NAT hid internal "
        "addresses, and cloned devices reused base MAC addresses that Packet Tracer uses for switching, "
        "HSRP and phone registration."
    )
    doc.add_paragraph(
        "The fixed project repairs the tunnel routing and NAT policy, removes the duplicate hardware "
        "identities, completes the six-phone registration, and adds a real backup inside path between "
        "the ASA and ISB-CORE-SW2. HSRP tracking was added on both core switches and both edge routers "
        "so that a failed uplink makes the router yield to its peer."
    )
    doc.add_paragraph(
        "The result is a much stronger demo file, but it is not full high availability. The ASA, the edge "
        "switch, each branch router and each access switch are still single points of failure. Those "
        "limits are listed in Section 6.3 so the team can present the design honestly."
    )
    add_callout("What was verified offline", VERIFIED, bg="E7F6F0", border="12715B", title_color="0F5132")

    # 2
    doc.add_heading("2. What was wrong in the original file", level=1)
    doc.add_paragraph(
        "The table below separates the root cause from its visible effect. A fault that only looks like "
        "'ping does not work' is usually one of these configuration errors underneath."
    )
    add_table(
        ["Fault", "Root cause in the saved configuration", "Effect on the demo"],
        FAULTS,
        [1.25, 3.0, 2.65],
        font_size=8.4,
    )
    doc.add_heading("Why the tunnels were down", level=2)
    doc.add_paragraph(
        "Each of ISB-EDGE-R1, ISB-EDGE-R2, LHR-LAB-R1 and KHI-CLINIC-R1 had these two facts in its OSPF block:"
    )
    add_code(
        "router ospf 1\n"
        " area 0 authentication message-digest\n"
        " passive-interface default\n"
        " network ... area 0"
    )
    doc.add_paragraph(
        "passive-interface default stops OSPF hellos on every interface unless an explicit no passive-interface "
        "Tunnel1 / Tunnel2 is present. The area also required MD5 authentication, but no tunnel interface had "
        "an MD5 key. Both problems must be fixed for a neighbor to reach FULL state; fixing only one would "
        "still leave every tunnel down."
    )

    # 3
    doc.add_heading("3. Repairs applied", level=1)
    doc.add_paragraph(
        "The fix was applied by a repeatable script, tools/apply_fixes.py, using pktlib 0.3.0 to read and write "
        "the Packet Tracer container. The original file is kept unchanged under network/."
    )
    add_table(["Change", "What is now in the fixed file"], FIXES, [1.7, 5.2], font_size=8.8)
    doc.add_heading("3.1 Key router commands", level=2)
    doc.add_paragraph(
        "The same OSPF authentication key is used on all eight tunnels. That is a lab key for the demo; "
        "it is not presented as a production secret."
    )
    add_code(CLI_SNIPPET)
    doc.add_heading("3.2 Backup core-to-firewall design", level=2)
    doc.add_paragraph(
        "Before the fix, the ASA had one inside link to SW1 and SW2 could reach the ASA only through SW1's "
        "VLAN 98 SVI. That made SW1 a hidden single point of failure for the whole main site. The fixed file "
        "adds a direct link from ASA G1/4 to SW2 G0/1, puts 10.20.1.1/30 and 10.20.1.2/30 on that link, and "
        "uses a floating static route on the ASA (primary metric 1 through SW1, backup metric 2 through SW2). "
        "SW2 now sends its default traffic directly to 10.20.1.1. With HSRP tracking on G0/1, losing one "
        "core-to-ASA link makes that core lower its priority by 20 and the peer takes over."
    )

    # 4
    doc.add_heading("4. Network design after repair", level=1)
    doc.add_paragraph(
        "The logical layout is unchanged: a main clinic on 10.20.0.0/16, a Lahore branch on 10.30.0.0/16, "
        "a Karachi satellite pharmacy on 10.40.0.0/16, two simulated ISPs exchanging routes over eBGP, and an "
        "Internet web server at 8.8.8.8/24. The main site keeps its dual core switches, dual-homed access "
        "switches, HSRP gateways and LACP EtherChannel between the two cores."
    )
    doc.add_heading("4.1 Branch and edge GRE tunnels", level=2)
    add_table(["Edge endpoint", "Edge IP", "Branch endpoint", "Branch IP"], TUNNELS, [1.55, 1.25, 1.55, 2.55], header_bg="0E7C7B")
    doc.add_paragraph(
        "LHR-LAB-R1 is an area border router between area 0 (tunnels) and area 10 (10.30.0.0/16). "
        "KHI-CLINIC-R1 is an area border router between area 0 and area 20 (10.40.0.0/16). The edge routers "
        "redistribute their static route to 10.20.0.0/16 into OSPF, and both branches advertise their LAN "
        "summary into area 0. That gives every router the routes it needs for branch-to-main and "
        "branch-to-branch traffic."
    )
    doc.add_heading("4.2 HSRP roles", level=2)
    add_bullets([
        "Main gateways 10.20.<VLAN>.1: ISB-CORE-SW1 is active for VLAN 10, 30, 50 and 99; ISB-CORE-SW2 is active for VLAN 20, 40, 55, 60, 70 and 100.",
        "Edge WAN gateway 172.31.0.1: ISB-EDGE-R1 is active (priority 110) and ISB-EDGE-R2 is standby (priority 100).",
        "Every active/standby role now has uplink tracking: G0/1 on the core switches and G0/0 on the edge routers.",
    ])

    # 5
    doc.add_heading("5. Ping demonstration plan", level=1)
    add_callout(
        "Expected results, not observed results",
        [
            "These are the results the repaired configuration should produce. Run every test in Packet Tracer and tick the checklist.",
            "Wait 60-90 seconds after opening the file for STP, HSRP, OSPF and DHCP to settle. Use ipconfig /all to confirm each PC's real leased address before pinging.",
        ],
    )
    doc.add_heading("5.1 Main clinic tests", level=2)
    add_table(["#", "From", "Command", "Expected", "Purpose"], PING_MAIN, [0.3, 1.15, 1.55, 0.72, 3.18], expected=True, font_size=8.4)
    doc.add_heading("5.2 Branch, WAN and Internet tests", level=2)
    add_table(["#", "From", "Command", "Expected", "Purpose"], PING_WAN, [0.3, 1.15, 1.55, 0.72, 3.18], expected=True, font_size=8.4)
    doc.add_heading("5.3 Negative policy tests", level=2)
    add_table(["#", "From", "Command", "Expected", "Policy being shown"], PING_POLICY, [0.3, 1.15, 1.55, 0.72, 3.18], expected=True, font_size=8.4)
    doc.add_paragraph(
        "If a PC has a different DHCP lease (for example 10.20.20.22 instead of .21), ping the address shown "
        "by ipconfig /all. The exact host number is less important than the path and the result."
    )
    doc.add_heading("5.4 Router verification commands", level=2)
    add_table(["Command", "Run on", "Look for"], ROUTER_CHECKS, [1.5, 1.75, 3.65], header_bg="0E7C7B", font_size=8.4)

    # 6
    doc.add_heading("6. Failover demonstration", level=1)
    doc.add_paragraph(
        "Run these only after the basic ping tests pass. Restore each interface after the test so the file is "
        "back to its normal state before saving or presenting the next part."
    )
    doc.add_heading("6.1 Core SW1 to ASA link failure", level=2)
    add_bullets([
        "On ISB-CORE-SW1 enter configure terminal, interface GigabitEthernet0/1, then shutdown. Wait 20-30 seconds.",
        "On ISB-CORE-SW2 run show standby brief: it should be Active for all VLAN groups. On the ASA, show route should make the inside2 backup path usable.",
        "From ISB-PC-REC1 ping 10.20.100.10 and 8.8.8.8. Both should reply through SW2 and the backup ASA link.",
        "Restore with interface GigabitEthernet0/1 then no shutdown. SW1 should preempt its original groups after the priority timer.",
    ])
    doc.add_heading("6.2 Edge R1 ISP link failure", level=2)
    add_bullets([
        "On ISB-EDGE-R1 enter configure terminal, interface GigabitEthernet0/0, then shutdown. Wait 20-30 seconds.",
        "On ISB-EDGE-R2 run show standby brief: R2 should be Active for group 1 because R1's priority dropped from 110 to 80.",
        "From ISB-PC-REC1 ping 8.8.8.8 and from LHR-PC-STAFF1 ping 10.20.100.10. Both should use R2 and R2's tunnels.",
        "Restore with interface GigabitEthernet0/0 then no shutdown.",
    ])
    doc.add_heading("6.3 Remaining single points of failure", level=2)
    doc.add_paragraph(
        "Do not claim full high availability. The repaired design removes two important single points (SW1 as "
        "the only ASA path, and edge HSRP staying active with a dead ISP link), but these remain:"
    )
    add_bullets(SPOFS)
    doc.add_paragraph(
        "A second ASA/edge-switch pair and branch CPE redundancy need extra hardware and a larger design. "
        "They were not added silently before a demo."
    )

    # 7
    doc.add_heading("7. Verification, limits and conclusion", level=1)
    doc.add_heading("7.1 Verified offline", level=2)
    add_bullets(VERIFIED)
    doc.add_heading("7.2 Not verified here", level=2)
    add_bullets(NOT_VERIFIED)
    doc.add_heading("7.3 Before the demo", level=2)
    add_bullets([
        "Open network/CareLink_Clinic_60_RealWorld_FIXED.pkt in Cisco Packet Tracer 9.0.1, not the original file.",
        "Wait 60-90 seconds, then check DHCP leases and OSPF neighbors before starting the presentation.",
        "Run the 10 positive ping tests, three policy tests and two failover tests from docs/Ping_Test_Checklist.md.",
        "Keep the slide that lists remaining single points of failure. It makes the engineering answer stronger, not weaker.",
        "If the live PT result differs, record what the device shows and debug from the first-hop router toward the destination; do not hide a failed test.",
    ])
    doc.add_paragraph(
        "Conclusion: the repaired file addresses the concrete configuration faults behind the failed pings, "
        "removes the cloned-identity problems, completes phone registration and adds meaningful redundancy "
        "at the core/firewall and edge boundaries. It is ready for the live Packet Tracer verification "
        "that must happen before the demo."
    )

    # Appendix
    doc.add_page_break()
    doc.add_heading("Appendix A - Phone mapping", level=1)
    add_table(
        ["Ephone", "Phone device", "Phone MAC (base)", "Button / DN"],
        [
            ("1", "ISB-PH-REC1", "000A.F36A.A507", "button 1:1 / 2001"),
            ("2", "ISB-PH-REC2", "000A.F36A.A508", "button 1:2 / 2002"),
            ("3", "ISB-PH-DOC1", "000A.F36A.A509", "button 1:3 / 2003"),
            ("4", "ISB-PH-DOC2", "000A.F36A.A50A", "button 1:4 / 2004"),
            ("5", "LHR-PH-1", "000A.F36A.A50B", "button 1:5 / 2005"),
            ("6", "LHR-PH-2", "000A.F36A.A50C", "button 1:6 / 2006"),
        ],
        [0.7, 1.4, 1.7, 3.1],
        header_bg="0E7C7B",
    )
    doc.add_heading("Appendix B - File fingerprints and rebuild", level=1)
    add_table(
        ["File", "SHA-256"],
        [
            ("CareLink_Clinic_60_RealWorld_ORIGINAL.pkt", "05db00584bb5f93aa0228566860b6f2c0fde759c557d96ba27c2df6b8e403409"),
            ("CareLink_Clinic_60_RealWorld_FIXED.pkt", "4163ffcb840bf8f5b18546e8d5189feefd4150e88f33f2320df81ff755932345"),
        ],
        [2.35, 4.55],
        font_size=7.4,
    )
    doc.add_paragraph("Rebuild command:")
    add_code(
        "python -m venv .venv\n"
        ".venv/bin/pip install -r requirements.txt\n"
        ".venv/bin/python tools/apply_fixes.py \\\n"
        "  network/CareLink_Clinic_60_RealWorld_ORIGINAL.pkt \\\n"
        "  network/CareLink_Clinic_60_RealWorld_FIXED.pkt"
    )

    doc.save(path)
    print("wrote", path)


# ===========================================================================
# PPTX DECK
# ===========================================================================
P_NAVY = PptxColor(0x0B, 0x1F, 0x33)
P_NAVY2 = PptxColor(0x15, 0x3B, 0x56)
P_TEAL = PptxColor(0x0E, 0x7C, 0x7B)
P_MINT = PptxColor(0xE6, 0xF4, 0xF1)
P_PALE = PptxColor(0xF4, 0xF7, 0xFA)
P_AMBER = PptxColor(0xD9, 0x77, 0x06)
P_AMBER_BG = PptxColor(0xFF, 0xF4, 0xDE)
P_RED = PptxColor(0xB4, 0x23, 0x18)
P_RED_BG = PptxColor(0xFD, 0xEC, 0xEA)
P_GREEN = PptxColor(0x12, 0x71, 0x5B)
P_GREEN_BG = PptxColor(0xE7, 0xF6, 0xF0)
P_GREY = PptxColor(0x5B, 0x6B, 0x7A)
P_WHITE = PptxColor(0xFF, 0xFF, 0xFF)
P_LINE = PptxColor(0xD9, 0xE2, 0xEA)
P_BLACK = PptxColor(0x1F, 0x2D, 0x3A)

SLIDE_W = 13.333
SLIDE_H = 7.5
TOTAL_SLIDES = 13


def pbox(slide, x, y, w, h, fill, line=None, radius=True):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
        PInches(x), PInches(y), PInches(w), PInches(h),
    )
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = PPt(1)
    if radius:
        try:
            shp.adjustments[0] = 0.08
        except Exception:
            pass
    return shp


def ptext(slide, x, y, w, h, text, size=16, color=P_BLACK, bold=False, align=PP_ALIGN.LEFT,
          font="Calibri", anchor=MSO_ANCHOR.TOP, spacing=1.0):
    tb = slide.shapes.add_textbox(PInches(x), PInches(y), PInches(w), PInches(h))
    tf = tb.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        r = p.add_run()
        r.text = line
        r.font.name = font
        r.font.size = PPt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb


def pbase(prs, num, kicker, title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # top accent
    pbox(slide, 0, 0, SLIDE_W, 0.12, P_TEAL, radius=False)
    ptext(slide, 0.7, 0.34, 11.9, 0.3, kicker.upper(), size=11, color=P_TEAL, bold=True)
    ptext(slide, 0.7, 0.64, 11.9, 0.62, title, size=27, color=P_NAVY, bold=True)
    # footer
    pbox(slide, 0.7, 7.03, 11.93, 0.012, P_LINE, radius=False)
    ptext(
        slide, 0.7, 7.12, 10.8, 0.24,
        "CARE LINK CLINIC  |  Offline audit: 0 findings  |  Live Packet Tracer ping check pending",
        size=9, color=P_GREY,
    )
    ptext(slide, 11.8, 7.12, 0.83, 0.24, f"{num:02d} / {TOTAL_SLIDES:02d}", size=9, color=P_GREY, align=PP_ALIGN.RIGHT)
    return slide


def pbullets(slide, x, y, w, h, items, size=17, color=P_BLACK, gap=10, bullet_color=P_TEAL):
    tb = slide.shapes.add_textbox(PInches(x), PInches(y), PInches(w), PInches(h))
    tf = tb.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = PPt(gap)
        p.line_spacing = 1.02
        r = p.add_run()
        r.text = "●  "
        r.font.name = "Calibri"
        r.font.size = PPt(size - 4)
        r.font.color.rgb = bullet_color
        if isinstance(item, tuple):
            r2 = p.add_run()
            r2.text = item[0] + "  "
            r2.font.name = "Calibri"
            r2.font.size = PPt(size)
            r2.font.bold = True
            r2.font.color.rgb = P_NAVY
            r3 = p.add_run()
            r3.text = item[1]
            r3.font.name = "Calibri"
            r3.font.size = PPt(size)
            r3.font.color.rgb = color
        else:
            r2 = p.add_run()
            r2.text = item
            r2.font.name = "Calibri"
            r2.font.size = PPt(size)
            r2.font.color.rgb = color
    return tb


def ptable(slide, x, y, w, col_widths, headers, rows, row_h=0.46, font_size=12, header_size=12,
           expected_col=None):
    nrows = len(rows) + 1
    ncols = len(headers)
    shape = slide.shapes.add_table(nrows, ncols, PInches(x), PInches(y), PInches(w), PInches(row_h * nrows))
    table = shape.table
    total = sum(col_widths)
    for i, cw in enumerate(col_widths):
        table.columns[i].width = PInches(w * cw / total)
    for ridx in range(nrows):
        table.rows[ridx].height = PInches(row_h if ridx else row_h + 0.04)
        for cidx in range(ncols):
            cell = table.cell(ridx, cidx)
            cell.margin_left = PInches(0.08)
            cell.margin_right = PInches(0.06)
            cell.margin_top = PInches(0.035)
            cell.margin_bottom = PInches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if ridx == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = P_NAVY
                text = headers[cidx]
                color = P_WHITE
                bold = True
                size = header_size
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = P_PALE if ridx % 2 == 0 else P_WHITE
                text = str(rows[ridx - 1][cidx])
                color = P_BLACK
                bold = (cidx == 0)
                size = font_size
                if expected_col == cidx:
                    bold = True
                    if "Blocked" in text:
                        color = P_RED
                        cell.fill.fore_color.rgb = P_RED_BG
                    elif text.strip() == "Reply":
                        color = P_GREEN
                        cell.fill.fore_color.rgb = P_GREEN_BG
            tf = cell.text_frame
            tf.clear()
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = text
            r.font.name = "Calibri"
            r.font.size = PPt(size)
            r.font.bold = bold
            r.font.color.rgb = color


def pnum_badge(slide, x, y, w, h, number, label, sublabel=None, fill=P_MINT, accent=P_TEAL):
    shp = pbox(slide, x, y, w, h, fill)
    ptext(slide, x + 0.22, y + 0.18, 0.55, 0.45, str(number), size=24, color=accent, bold=True)
    ptext(slide, x + 0.85, y + 0.16, w - 1.05, 0.32, label, size=14.5, color=P_NAVY, bold=True)
    if sublabel:
        ptext(slide, x + 0.85, y + 0.48, w - 1.05, 0.38, sublabel, size=11, color=P_GREY)


def parrow(slide, x1, y1, x2, y2, color=P_TEAL, width=2.2):
    conn = slide.shapes.add_connector(1, PInches(x1), PInches(y1), PInches(x2), PInches(y2))
    conn.line.color.rgb = color
    conn.line.width = PPt(width)
    ln = conn.line._get_or_add_ln()
    tail = etree.SubElement(ln, pptx_qn("a:tailEnd"))
    tail.set("type", "triangle")
    tail.set("w", "med")
    tail.set("len", "med")
    return conn


def build_pptx() -> None:
    path = OUT / "CareLink_Clinic_Demo.pptx"
    prs = Presentation()
    prs.slide_width = PInches(SLIDE_W)
    prs.slide_height = PInches(SLIDE_H)

    # ---- Slide 1: Title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    pbox(s, 0, 0, SLIDE_W, SLIDE_H, P_NAVY, radius=False)
    pbox(s, 0, 0, 0.18, SLIDE_H, P_TEAL, radius=False)
    pbox(s, 9.6, 0, 3.75, 0.18, P_TEAL, radius=False)
    pbox(s, 0.9, 5.95, 1.7, 0.055, P_TEAL, radius=False)
    ptext(s, 0.9, 1.0, 11.5, 0.35, "CARE LINK CLINIC  /  NETWORK ENGINEERING", size=12, color=PptxColor(0x7F, 0xD1, 0xCF), bold=True)
    ptext(s, 0.9, 1.55, 11.8, 1.15, "CareLink Clinic Network", size=46, color=P_WHITE, bold=True)
    ptext(s, 0.9, 2.68, 11.2, 0.64, "Fault fixes, redundancy improvements & live demo plan", size=24, color=PptxColor(0xD8, 0xE6, 0xEF))
    ptext(s, 0.9, 3.75, 11.5, 0.4, "Cisco Packet Tracer 9.0.1   |   60 devices   |   64 links", size=15, color=PptxColor(0x9F, 0xC3, 0xD6))
    pbox(s, 0.9, 5.15, 5.2, 0.55, P_NAVY2)
    ptext(s, 1.12, 5.27, 4.8, 0.3, "OFFLINE AUDIT: PASS  •  0 FINDINGS", size=12.5, color=PptxColor(0x9F, 0xE3, 0xD6), bold=True)
    ptext(s, 0.9, 6.15, 11.4, 0.35, "16 December 2026  |  Live ping replies still need a final check in Packet Tracer", size=11.5, color=PptxColor(0x9F, 0xC3, 0xD6))

    # ---- Slide 2: What was broken
    s = pbase(prs, 2, "Diagnosis", "What was broken")
    cards = [
        ("01", "OSPF tunnels were stopped", "passive-interface default with no Tunnel exception, plus MD5 authentication with no key on eight tunnels."),
        ("02", "Branch NAT hid real addresses", "10.30/16 and 10.40/16 flows to the main site arrived translated, not as internal addresses."),
        ("03", "Cloned devices shared MACs", "Switches, APs and all six phones reused base MACs. Both core switches also shared every SVI MAC."),
        ("04", "Core 2 relied on Core 1", "SW2 reached the ASA only through SW1. SW1 was a hidden single point of failure."),
        ("05", "HSRP ignored uplink failure", "Edge and core routers could stay Active while their only uplink was down."),
        ("06", "Only one phone could register", "Six DNs existed, but only ephone 1 existed and all phones had the same MAC."),
    ]
    for i, (n, title, body) in enumerate(cards):
        col, row = i % 2, i // 2
        x = 0.7 + col * 6.06
        y = 1.55 + row * 1.74
        pbox(s, x, y, 5.86, 1.52, P_PALE if row % 2 == 0 else P_MINT)
        pbox(s, x, y, 0.09, 1.52, P_TEAL if i != 3 else P_AMBER, radius=False)
        ptext(s, x + 0.25, y + 0.16, 0.55, 0.32, n, size=18, color=P_TEAL, bold=True)
        ptext(s, x + 0.85, y + 0.16, 4.8, 0.35, title, size=16, color=P_NAVY, bold=True)
        ptext(s, x + 0.85, y + 0.56, 4.72, 0.82, body, size=11.5, color=P_BLACK, spacing=1.0)

    # ---- Slide 3: Network at a glance
    s = pbase(prs, 3, "Topology", "The network at a glance")
    sites = [
        ("MAIN CLINIC", "10.20.0.0/16", "Reception • Doctors • Lab\nPharmacy • Admin • Wards\nGuest • Voice • Servers • DMZ", P_TEAL, P_MINT),
        ("BRANCH LAB — LAHORE", "10.30.0.0/16", "Staff • Collection • Guest\nVoice • Management\nArea 10, summarized to area 0", P_NAVY2, P_PALE),
        ("SATELLITE — KARACHI", "10.40.0.0/16", "Pharmacy • Guest\nManagement\nArea 20, summarized to area 0", P_AMBER, P_AMBER_BG),
    ]
    for i, (k, net, detail, accent, bg) in enumerate(sites):
        x = 0.7 + i * 4.06
        pbox(s, x, 1.55, 3.84, 3.1, bg)
        pbox(s, x, 1.55, 3.84, 0.1, accent, radius=False)
        ptext(s, x + 0.25, 1.84, 3.35, 0.3, k, size=12.5, color=accent, bold=True)
        ptext(s, x + 0.25, 2.2, 3.35, 0.46, net, size=23, color=P_NAVY, bold=True)
        ptext(s, x + 0.25, 2.86, 3.35, 1.45, detail, size=13, color=P_BLACK, spacing=1.1)
    stats = [
        ("60", "devices"), ("64", "links"), ("10", "HSRP VLAN groups"),
        ("4", "GRE tunnels × 2"), ("2", "edge routers"),
    ]
    for i, (big, small) in enumerate(stats):
        x = 0.7 + i * 2.42
        pbox(s, x, 4.95, 2.24, 0.95, P_NAVY)
        ptext(s, x + 0.2, 5.08, 0.8, 0.5, big, size=25, color=P_WHITE, bold=True)
        ptext(s, x + 0.92, 5.18, 1.25, 0.45, small, size=11.5, color=PptxColor(0xC8, 0xD7, 0xE3))
    ptext(s, 0.7, 6.18, 11.9, 0.45, "WAN: two simulated ISPs (AS 65010 / AS 65020), eBGP over 12.12.12.0/30, Internet web server at 8.8.8.8/24.", size=13, color=P_GREY)

    # ---- Slide 4: Fix 1 tunnels
    s = pbase(prs, 4, "Fix 1 — routing", "Branch tunnels now form OSPF neighbors")
    pbox(s, 0.7, 1.55, 5.75, 2.7, P_PALE)
    ptext(s, 0.95, 1.75, 4.9, 0.3, "BEFORE", size=12, color=P_RED, bold=True)
    pbullets(s, 0.95, 2.15, 5.15, 1.9, [
        "passive-interface default on every OSPF router",
        "No no passive-interface Tunnel1 / Tunnel2",
        "Area 0 asked for MD5, but no tunnel had a key",
        "No 10.20, 10.30 or 10.40 routes between sites",
    ], size=14.5, gap=6, bullet_color=P_RED)
    pbox(s, 6.88, 1.55, 5.75, 2.7, P_GREEN_BG)
    ptext(s, 7.13, 1.75, 4.9, 0.3, "AFTER", size=12, color=P_GREEN, bold=True)
    pbullets(s, 7.13, 2.15, 5.15, 1.9, [
        "No passive-interface on Tunnel1 and Tunnel2",
        "Same MD5 key on all eight tunnel ends",
        "LHR = area 10, KHI = area 20, edge in area 0",
        "Branch NAT denies 10/8 before its permit",
    ], size=14.5, gap=6, bullet_color=P_GREEN)
    ptext(s, 0.7, 4.55, 5.9, 0.3, "OSPF key: id 1, MD5 'CareLinkOSPF'", size=14, color=P_TEAL, bold=True)
    ptable(
        s, 6.72, 4.48, 5.92, [1.35, 1.2, 1.25, 1.25],
        ["Edge", "Edge IP", "Branch", "Branch IP"],
        [
            ("R1 T1", "10.255.1.1", "LHR T1", "10.255.1.2"),
            ("R2 T1", "10.255.1.5", "LHR T2", "10.255.1.6"),
            ("R1 T2", "10.255.2.1", "KHI T1", "10.255.2.2"),
            ("R2 T2", "10.255.2.5", "KHI T2", "10.255.2.6"),
        ],
        row_h=0.38, font_size=10.5, header_size=10.5,
    )

    # ---- Slide 5: Fix 2 hardware / voice
    s = pbase(prs, 5, "Fix 2 — identity", "Duplicate MACs removed, all phones registered")
    metrics = [
        ("22", "static SVI MAC lines removed\nfrom both core switches"),
        ("6", "IP phones now have unique\nMACs and ephone entries"),
        ("0", "duplicate base MACs or\nIPv6 link-locals left"),
    ]
    for i, (big, label) in enumerate(metrics):
        x = 0.7 + i * 4.06
        pbox(s, x, 1.55, 3.84, 1.55, P_MINT if i != 1 else P_GREEN_BG)
        ptext(s, x + 0.25, 1.72, 1.0, 0.65, big, size=38, color=P_TEAL if i != 1 else P_GREEN, bold=True)
        ptext(s, x + 1.25, 1.78, 2.35, 0.95, label, size=13.5, color=P_NAVY, bold=True, spacing=1.05)
    pbox(s, 0.7, 3.4, 5.75, 2.85, P_PALE)
    ptext(s, 0.95, 3.58, 5.0, 0.32, "WHAT CHANGED", size=12, color=P_TEAL, bold=True)
    pbullets(s, 0.95, 3.98, 5.15, 2.1, [
        "Core SVIs now use each switch's own unique base MAC",
        "Cloned routers, switches and APs received unique base MACs",
        "IPv6 link-locals rebuilt from each port's real MAC",
        "Ephone 1–6 map to 000A.F36A.A507 through …A50C",
    ], size=14.5, gap=6)
    ptable(
        s, 6.72, 3.48, 5.92, [0.8, 1.75, 1.9, 1.3],
        ["Phone", "Device", "MAC (base)", "Button"],
        [
            ("1", "ISB-PH-REC1", "000A.F36A.A507", "1:1"),
            ("2", "ISB-PH-REC2", "000A.F36A.A508", "1:2"),
            ("3", "ISB-PH-DOC1", "000A.F36A.A509", "1:3"),
            ("4", "ISB-PH-DOC2", "000A.F36A.A50A", "1:4"),
            ("5", "LHR-PH-1", "000A.F36A.A50B", "1:5"),
            ("6", "LHR-PH-2", "000A.F36A.A50C", "1:6"),
        ],
        row_h=0.37, font_size=10.5, header_size=10.5,
    )

    # ---- Slide 6: Fix 3 redundancy diagram
    s = pbase(prs, 6, "Fix 3 — redundancy", "A backup core-to-firewall path and smarter HSRP")

    def dbox(x, y, w, h, title, sub, fill=P_MINT, accent=P_TEAL):
        pbox(s, x, y, w, h, fill)
        pbox(s, x, y, 0.075, h, accent, radius=False)
        ptext(s, x + 0.2, y + 0.14, w - 0.32, 0.3, title, size=13.5, color=P_NAVY, bold=True)
        ptext(s, x + 0.2, y + 0.47, w - 0.32, 0.46, sub, size=10.5, color=P_GREY, spacing=1.0)

    dbox(0.7, 1.6, 2.25, 0.9, "ISB-EDGE-R1", "203.0.113.2  •  Active")
    dbox(0.7, 3.55, 2.25, 0.92, "ISB-EDGE-R2", "203.0.113.6  •  Standby")
    dbox(3.42, 2.58, 2.05, 0.9, "ISB-EDGE-SW", "single L2 transit")
    dbox(5.95, 2.58, 2.2, 0.9, "ASA 5506-X", "outside .4  |  inside .1")
    dbox(8.72, 1.55, 3.72, 0.9, "ISB-CORE-SW1", "10.20.0.2/30  •  primary ASA path")
    dbox(8.72, 3.55, 3.72, 0.9, "ISB-CORE-SW2", "10.20.1.2/30  •  NEW backup path", P_GREEN_BG, P_GREEN)
    parrow(s, 2.95, 2.05, 3.42, 2.9)
    parrow(s, 2.95, 4.0, 3.42, 3.2)
    parrow(s, 5.47, 3.03, 5.95, 3.03)
    parrow(s, 8.15, 2.82, 8.72, 2.0)
    parrow(s, 8.15, 3.24, 8.72, 4.0, color=P_GREEN, width=2.8)
    # label for the new backup link, sitting below the ASA and left of SW2
    pbox(s, 5.95, 4.58, 2.6, 0.95, P_GREEN_BG)
    ptext(s, 6.1, 4.66, 2.35, 0.24, "NEW backup link", size=10.5, color=P_GREEN, bold=True)
    ptext(s, 6.1, 4.92, 2.35, 0.24, "ASA G1/4 ↔ SW2 G0/1", size=9.5, color=P_NAVY)
    ptext(s, 6.1, 5.11, 2.35, 0.22, "10.20.1.0/30", size=9.5, color=P_NAVY)
    ptext(s, 6.1, 5.3, 2.35, 0.2, "SW2 default → 10.20.1.1", size=8.8, color=P_GREY)
    # tracking callouts
    pbox(s, 0.7, 5.62, 5.55, 0.85, P_AMBER_BG)
    ptext(s, 0.9, 5.74, 5.18, 0.63, "EDGE HSRP TRACKS G0/0\nPriority -30 if the local ISP link fails", size=11.5, color=PptxColor(0x7A, 0x3E, 0x00), bold=True, spacing=1.02)
    pbox(s, 6.5, 5.62, 6.13, 0.85, P_AMBER_BG)
    ptext(s, 6.7, 5.74, 5.78, 0.63, "CORE HSRP TRACKS G0/1  •  PRIORITY -20\nASA backup route: 10.20.0.0/16 via 10.20.1.2, metric 2", size=11.5, color=PptxColor(0x7A, 0x3E, 0x00), bold=True, spacing=1.02)
    ptext(s, 0.7, 6.62, 11.9, 0.28, "The new link removes SW1 as the only path from the core to the ASA. The ASA is still a single device.", size=11.5, color=P_GREY)

    # ---- Slide 7: SPOFs
    s = pbase(prs, 7, "Redundancy — limits", "What is still a single point of failure?")
    ptext(s, 0.7, 1.48, 11.9, 0.42, "Be honest in the demo: redundancy is improved, not full high availability.", size=19, color=P_TEAL, bold=True)
    spof_cards = [
        ("01", "ASA 5506-X", "One firewall. No second ASA or failover pair."),
        ("02", "ISB-EDGE-SW", "Both edge routers and the ASA meet on one switch."),
        ("03", "Branch CPE + WAN", "One router and one ISP uplink at Lahore and Karachi."),
        ("04", "Access / server switches", "One switch per clinic block and one ISB-SRV-SW."),
        ("05", "End-device links", "Servers, printers and phones use a single access link."),
    ]
    for i, (n, title, body) in enumerate(spof_cards):
        y = 2.12 + i * 0.9
        pbox(s, 0.7, y, 11.93, 0.76, P_PALE if i % 2 == 0 else P_MINT)
        ptext(s, 0.92, y + 0.17, 0.55, 0.3, n, size=17, color=P_AMBER, bold=True)
        ptext(s, 1.55, y + 0.15, 2.9, 0.35, title, size=15, color=P_NAVY, bold=True)
        ptext(s, 4.5, y + 0.17, 7.85, 0.35, body, size=14, color=P_BLACK)
    ptext(s, 0.7, 6.68, 11.9, 0.28, "A true fix needs extra hardware and a larger redesign — not a last-minute hidden change.", size=11.5, color=P_GREY)

    # ---- Slide 8: Ping main
    s = pbase(prs, 8, "Ping demo 1 — main clinic", "Five pings that show the main site works")
    ptable(
        s, 0.7, 1.55, 11.93, [0.45, 1.65, 2.2, 0.95, 4.2],
        ["#", "From", "Command", "Expected", "What it shows"],
        PING_MAIN, row_h=0.62, font_size=13, header_size=12.5, expected_col=3,
    )
    pbox(s, 0.7, 5.28, 11.93, 0.92, P_AMBER_BG)
    ptext(s, 0.95, 5.43, 11.45, 0.62, "EXPECTED RESULTS — run them live in Packet Tracer.\nWait 60–90 s after opening the file. If a PC has a different DHCP lease, ping its ipconfig address.", size=13, color=PptxColor(0x7A, 0x3E, 0x00), bold=True, spacing=1.05)
    ptext(s, 0.7, 6.42, 11.9, 0.3, "Commands are typed in PC → Desktop → Command Prompt.", size=12.5, color=P_GREY)

    # ---- Slide 9: Ping WAN
    s = pbase(prs, 9, "Ping demo 2 — branches & Internet", "Tunnel pings prove the routing repair")
    ptable(
        s, 0.7, 1.55, 11.93, [0.45, 1.7, 2.2, 0.95, 4.15],
        ["#", "From", "Command", "Expected", "Path"],
        PING_WAN, row_h=0.62, font_size=13, header_size=12.5, expected_col=3,
    )
    pbox(s, 0.7, 5.28, 5.85, 0.92, P_MINT)
    ptext(s, 0.94, 5.43, 5.4, 0.64, "Branch → main: OSPF over GRE\n10.20.0.0/16 is redistributed at the edge", size=13, color=P_NAVY, bold=True, spacing=1.05)
    pbox(s, 6.78, 5.28, 5.85, 0.92, P_GREEN_BG)
    ptext(s, 7.02, 5.43, 5.4, 0.64, "Branch → branch: LHR / KHI are ABRs\nThey exchange 10.30/16 and 10.40/16 through area 0", size=13, color=P_GREEN, bold=True, spacing=1.05)
    ptext(s, 0.7, 6.48, 11.9, 0.3, "Expected replies only — confirm every row on the live checklist.", size=12.5, color=P_GREY)

    # ---- Slide 10: Negative tests
    s = pbase(prs, 10, "Ping demo 3 — policy", "Blocked pings prove the security policy")
    ptable(
        s, 0.7, 1.55, 11.93, [0.45, 1.65, 2.2, 0.95, 4.3],
        ["#", "From", "Command", "Expected", "Policy"],
        PING_POLICY, row_h=0.66, font_size=13.5, header_size=12.5, expected_col=3,
    )
    pbox(s, 0.7, 4.55, 5.85, 1.55, P_RED_BG)
    ptext(s, 0.95, 4.72, 5.35, 0.32, "RECEPTION → LAB / PHARMACY", size=12.5, color=P_RED, bold=True)
    ptext(s, 0.95, 5.1, 5.35, 0.82, "ACL RECEPTION-IN on both core Vlan10 SVIs denies the Lab and Pharmacy subnets. This is intentional.", size=13.5, color=P_NAVY, spacing=1.05)
    pbox(s, 6.78, 4.55, 5.85, 1.55, P_GREEN_BG)
    ptext(s, 7.02, 4.72, 5.35, 0.32, "GUEST → INTERNAL / INTERNET", size=12.5, color=P_GREEN, bold=True)
    ptext(s, 7.02, 5.1, 5.35, 0.82, "GUEST-IN denies 10.0.0.0/8 on the guest VLAN. Internet ping from the guest phone should still reply.", size=13.5, color=P_NAVY, spacing=1.05)
    ptext(s, 0.7, 6.5, 11.9, 0.3, "A controlled failure is a feature — show it on purpose, not by accident.", size=12.5, color=P_GREY)

    # ---- Slide 11: Failover demo
    s = pbase(prs, 11, "Failover demo", "Two clean failure tests")
    pbox(s, 0.7, 1.55, 5.85, 4.55, P_PALE)
    ptext(s, 0.95, 1.75, 5.2, 0.34, "TEST A — CORE SW1 TO ASA", size=12.5, color=P_TEAL, bold=True)
    ptext(s, 0.95, 2.16, 5.2, 0.36, "Shut G0/1 on ISB-CORE-SW1", size=19, color=P_NAVY, bold=True)
    pbullets(s, 0.95, 2.7, 5.2, 3.1, [
        "Wait 20–30 seconds",
        "SW2 show standby brief → Active for all groups",
        "ASA route table → backup through inside2",
        "Ping 10.20.100.10 and 8.8.8.8 → Reply",
        "Restore with no shutdown; SW1 preempts",
    ], size=14.5, gap=8)
    pbox(s, 6.78, 1.55, 5.85, 4.55, P_GREEN_BG)
    ptext(s, 7.02, 1.75, 5.2, 0.34, "TEST B — EDGE R1 ISP LINK", size=12.5, color=P_GREEN, bold=True)
    ptext(s, 7.02, 2.16, 5.2, 0.36, "Shut G0/0 on ISB-EDGE-R1", size=19, color=P_NAVY, bold=True)
    pbullets(s, 7.02, 2.7, 5.2, 3.1, [
        "Wait 20–30 seconds",
        "R2 show standby brief → Active for group 1",
        "R1 priority drops 110 → 80",
        "Ping 8.8.8.8 from a PC → Reply through R2",
        "Restore with no shutdown",
    ], size=14.5, gap=8, bullet_color=P_GREEN)
    ptext(s, 0.7, 6.35, 11.9, 0.36, "Expected observations only — run both after the basic pings pass. Restore each interface before the next test.", size=12.5, color=P_GREY)

    # ---- Slide 12: Verification & before-demo checklist
    s = pbase(prs, 12, "Readiness", "What is proven, what still needs a live check")
    pbox(s, 0.7, 1.55, 5.85, 3.95, P_GREEN_BG)
    ptext(s, 0.95, 1.74, 5.2, 0.34, "PROVEN OFFLINE", size=12.5, color=P_GREEN, bold=True)
    pbullets(s, 0.95, 2.16, 5.25, 3.05, [
        "File decodes, reloads and keeps version 9.0.1.0858",
        "60 devices, 64 links, 22 labels, 13 drawings",
        "pktlib audit: 0 findings",
        "No duplicate base MAC, SVI MAC or IPv6 link-local",
        "All OSPF keys, NAT deny rules and HSRP tracking present",
    ], size=13.5, gap=6, bullet_color=P_GREEN)
    pbox(s, 6.78, 1.55, 5.85, 3.95, P_AMBER_BG)
    ptext(s, 7.02, 1.74, 5.2, 0.34, "STILL TO CHECK IN PACKET TRACER", size=12.5, color=P_AMBER, bold=True)
    pbullets(s, 7.02, 2.16, 5.25, 3.05, [
        "Open the FIXED file, not the original",
        "Wait 60–90 s; check DHCP leases",
        "Check OSPF neighbors, HSRP, EtherChannel, ephones",
        "Run all 13 ping rows in the checklist",
        "Run the two failover tests and restore",
    ], size=13.5, gap=6, bullet_color=P_AMBER)
    pbox(s, 0.7, 5.78, 11.93, 0.82, P_NAVY)
    ptext(s, 0.95, 5.94, 11.45, 0.5, "Live ping replies were NOT observed here. Packet Tracer is not installed in this environment.", size=15, color=P_WHITE, bold=True)

    # ---- Slide 13: Close
    s = prs.slides.add_slide(prs.slide_layouts[6])
    pbox(s, 0, 0, SLIDE_W, SLIDE_H, P_NAVY, radius=False)
    pbox(s, 0, 0, 0.18, SLIDE_H, P_TEAL, radius=False)
    ptext(s, 0.9, 0.8, 11.2, 0.35, "CARE LINK CLINIC  /  DEMO CLOSE", size=12, color=PptxColor(0x7F, 0xD1, 0xCF), bold=True)
    ptext(s, 0.9, 1.3, 11.5, 0.75, "Three things to remember", size=34, color=P_WHITE, bold=True)
    takeaways = [
        ("01", "Routing is repaired", "Branch tunnels now run OSPF with matching authentication and no passive-interface block."),
        ("02", "Identities are clean", "Duplicate MACs are gone and all six IP phones have matching ephone entries."),
        ("03", "Redundancy is stronger", "Core-to-ASA backup and HSRP tracking are added; remaining single points are listed, not hidden."),
    ]
    for i, (n, title, body) in enumerate(takeaways):
        y = 2.35 + i * 1.12
        pbox(s, 0.9, y, 0.7, 0.55, P_TEAL)
        ptext(s, 1.04, y + 0.11, 0.45, 0.3, n, size=16, color=P_WHITE, bold=True)
        ptext(s, 1.85, y - 0.02, 4.4, 0.36, title, size=17, color=P_WHITE, bold=True)
        ptext(s, 6.2, y - 0.02, 6.4, 0.66, body, size=13.5, color=PptxColor(0xD8, 0xE6, 0xEF), spacing=1.03)
    pbox(s, 0.9, 6.0, 11.5, 0.02, P_TEAL, radius=False)
    ptext(s, 0.9, 6.2, 11.5, 0.35, "Open: network/CareLink_Clinic_60_RealWorld_FIXED.pkt   •   Run: docs/Ping_Test_Checklist.md", size=13, color=PptxColor(0x9F, 0xC3, 0xD6), bold=True)

    prs.core_properties.title = f"{TITLE} - Demo"
    prs.core_properties.subject = "Packet Tracer fault fixes and demo plan"
    prs.save(path)
    print("wrote", path)


# ===========================================================================
# PDF SLIDE DECK (same content, drawn directly for a clean PDF)
# ===========================================================================
def wrap_lines(c, text, font, size, max_width):
    lines = []
    for raw_line in str(text).split("\n"):
        words = raw_line.split()
        if not words:
            lines.append("")
            continue
        cur = words[0]
        for w in words[1:]:
            trial = cur + " " + w
            if c.stringWidth(trial, font, size) <= max_width:
                cur = trial
            else:
                lines.append(cur)
                cur = w
        lines.append(cur)
    return lines


def draw_wrapped(c, text, x, y_top, width, font="Vera", size=14, leading=18, color=NAVY, max_lines=None):
    lines = wrap_lines(c, text, font, size, width)
    if max_lines:
        lines = lines[:max_lines]
    c.setFont(font, size)
    c.setFillColor(color)
    for i, line in enumerate(lines):
        c.drawString(x, y_top - i * leading, line)
    return y_top - len(lines) * leading


def slide_bg(c, page_w, page_h, num, kicker, title):
    c.setFillColor(WHITE)
    c.rect(0, 0, page_w, page_h, stroke=0, fill=1)
    c.setFillColor(TEAL)
    c.rect(0, page_h - 0.12 * inch, page_w, 0.12 * inch, stroke=0, fill=1)
    c.setFont("Vera-Bold", 10.5)
    c.setFillColor(TEAL)
    c.drawString(0.7 * inch, page_h - 0.5 * inch, kicker.upper())
    c.setFont("Vera-Bold", 25)
    c.setFillColor(NAVY)
    c.drawString(0.7 * inch, page_h - 1.0 * inch, title)
    c.setStrokeColor(LINE)
    c.setLineWidth(0.7)
    c.line(0.7 * inch, 0.45 * inch, page_w - 0.7 * inch, 0.45 * inch)
    c.setFont("Vera", 8.5)
    c.setFillColor(GREY)
    c.drawString(0.7 * inch, 0.27 * inch, "CARE LINK CLINIC  |  Offline audit: 0 findings  |  Live Packet Tracer ping check pending")
    c.drawRightString(page_w - 0.7 * inch, 0.27 * inch, f"{num:02d} / {TOTAL_SLIDES:02d}")


def draw_card(c, x, y_top, w, h, fill, accent=None):
    c.setFillColor(fill)
    c.roundRect(x, y_top - h, w, h, 0.08 * inch, stroke=0, fill=1)
    if accent is not None:
        c.setFillColor(accent)
        c.rect(x, y_top - h, 0.08 * inch, h, stroke=0, fill=1)


def draw_pdf_table(c, x, y_top, w, col_fracs, headers, rows, row_h=0.44 * inch,
                   font_size=10.5, expected_col=None, header_size=10.5):
    total = sum(col_fracs)
    widths = [w * f / total for f in col_fracs]
    nrows = len(rows) + 1
    # header
    c.setFillColor(NAVY)
    c.rect(x, y_top - row_h, w, row_h, stroke=0, fill=1)
    cx = x
    for cw, head in zip(widths, headers):
        c.setFont("Vera-Bold", header_size)
        c.setFillColor(WHITE)
        c.drawString(cx + 0.08 * inch, y_top - row_h + 0.14 * inch, str(head))
        cx += cw
    y_cursor = y_top - row_h  # top edge of the first data row
    for ridx, row in enumerate(rows):
        row_top = y_cursor
        row_bottom = row_top - row_h
        bg = PALE if ridx % 2 == 0 else WHITE
        if expected_col is not None:
            val = str(row[expected_col])
            if "Blocked" in val:
                bg = RED_BG
            elif val.strip() == "Reply":
                bg = GREEN_BG
        c.setFillColor(bg)
        c.rect(x, row_bottom, w, row_h, stroke=0, fill=1)
        c.setStrokeColor(LINE)
        c.setLineWidth(0.5)
        c.line(x, row_bottom, x + w, row_bottom)
        cx = x
        for cidx, (cw, val) in enumerate(zip(widths, row)):
            txt = str(val)
            font = "Vera-Bold" if cidx == 0 else "Vera"
            color = colors.HexColor("#1F2D3A")
            if expected_col == cidx:
                font = "Vera-Bold"
                if "Blocked" in txt:
                    color = RED
                elif txt.strip() == "Reply":
                    color = GREEN
            c.setFont(font, font_size)
            c.setFillColor(color)
            c.drawString(cx + 0.08 * inch, row_bottom + 0.14 * inch, txt[:60])
            cx += cw
        y_cursor = row_bottom
    c.setStrokeColor(LINE)
    c.setLineWidth(0.6)
    c.rect(x, y_cursor, w, y_top - y_cursor, stroke=1, fill=0)
    return y_cursor


def build_slides_pdf() -> None:
    path = OUT / "CareLink_Clinic_Demo.pdf"
    pw, ph = 13.333 * inch, 7.5 * inch
    c = canvas.Canvas(str(path), pagesize=(pw, ph))
    c.setTitle(f"{TITLE} - Demo")

    # Slide 1
    c.setFillColor(NAVY)
    c.rect(0, 0, pw, ph, stroke=0, fill=1)
    c.setFillColor(TEAL)
    c.rect(0, 0, 0.18 * inch, ph, stroke=0, fill=1)
    c.rect(9.6 * inch, ph - 0.18 * inch, 3.75 * inch, 0.18 * inch, stroke=0, fill=1)
    c.rect(0.9 * inch, 1.55 * inch, 1.7 * inch, 0.055 * inch, stroke=0, fill=1)
    c.setFont("Vera-Bold", 11)
    c.setFillColor(colors.HexColor("#7FD1CF"))
    c.drawString(0.9 * inch, ph - 1.0 * inch, "CARE LINK CLINIC  /  NETWORK ENGINEERING")
    c.setFont("Vera-Bold", 42)
    c.setFillColor(WHITE)
    c.drawString(0.9 * inch, ph - 1.85 * inch, TITLE)
    c.setFont("Vera", 21)
    c.setFillColor(colors.HexColor("#D8E6EF"))
    c.drawString(0.9 * inch, ph - 2.5 * inch, "Fault fixes, redundancy improvements & live demo plan")
    c.setFont("Vera", 13)
    c.setFillColor(colors.HexColor("#9FC3D6"))
    c.drawString(0.9 * inch, ph - 3.25 * inch, "Cisco Packet Tracer 9.0.1   |   60 devices   |   64 links")
    c.setFillColor(NAVY_2)
    c.roundRect(0.9 * inch, 1.55 * inch, 5.2 * inch, 0.55 * inch, 0.07 * inch, stroke=0, fill=1)
    c.setFont("Vera-Bold", 11.5)
    c.setFillColor(colors.HexColor("#9FE3D6"))
    c.drawString(1.1 * inch, 1.75 * inch, "OFFLINE AUDIT: PASS  •  0 FINDINGS")
    c.setFont("Vera", 11)
    c.setFillColor(colors.HexColor("#9FC3D6"))
    c.drawString(0.9 * inch, 0.85 * inch, "16 December 2026  |  Live ping replies still need a final check in Packet Tracer")
    c.showPage()

    # Slide 2
    slide_bg(c, pw, ph, 2, "Diagnosis", "What was broken")
    cards = [
        ("01", "OSPF tunnels were stopped", "passive-interface default with no Tunnel exception, plus MD5 authentication with no key on eight tunnels."),
        ("02", "Branch NAT hid real addresses", "10.30/16 and 10.40/16 flows to the main site arrived translated, not as internal addresses."),
        ("03", "Cloned devices shared MACs", "Switches, APs and all six phones reused base MACs. Both core switches also shared every SVI MAC."),
        ("04", "Core 2 relied on Core 1", "SW2 reached the ASA only through SW1. SW1 was a hidden single point of failure."),
        ("05", "HSRP ignored uplink failure", "Edge and core routers could stay Active while their only uplink was down."),
        ("06", "Only one phone could register", "Six DNs existed, but only ephone 1 existed and all phones had the same MAC."),
    ]
    for i, (n, title, body) in enumerate(cards):
        col, row = i % 2, i // 2
        x = 0.7 * inch + col * 6.06 * inch
        y_top = ph - 1.4 * inch - row * 1.74 * inch
        draw_card(c, x, y_top, 5.86 * inch, 1.52 * inch, PALE if row % 2 == 0 else MINT, TEAL if i != 3 else AMBER)
        c.setFont("Vera-Bold", 17)
        c.setFillColor(TEAL)
        c.drawString(x + 0.25 * inch, y_top - 0.42 * inch, n)
        c.setFont("Vera-Bold", 14.5)
        c.setFillColor(NAVY)
        c.drawString(x + 0.85 * inch, y_top - 0.42 * inch, title)
        draw_wrapped(c, body, x + 0.85 * inch, y_top - 0.7 * inch, 4.65 * inch, "Vera", 11, 14.5, colors.HexColor("#1F2D3A"))
    c.showPage()

    # Slide 3
    slide_bg(c, pw, ph, 3, "Topology", "The network at a glance")
    sites = [
        ("MAIN CLINIC", "10.20.0.0/16", "Reception • Doctors • Lab\nPharmacy • Admin • Wards\nGuest • Voice • Servers • DMZ", TEAL, MINT),
        ("BRANCH LAB — LAHORE", "10.30.0.0/16", "Staff • Collection • Guest\nVoice • Management\nArea 10, summarized to area 0", NAVY_2, PALE),
        ("SATELLITE — KARACHI", "10.40.0.0/16", "Pharmacy • Guest\nManagement\nArea 20, summarized to area 0", AMBER, AMBER_BG),
    ]
    for i, (k, net, detail, accent, bg) in enumerate(sites):
        x = 0.7 * inch + i * 4.06 * inch
        y_top = ph - 1.45 * inch
        draw_card(c, x, y_top, 3.84 * inch, 3.1 * inch, bg, accent)
        c.setFont("Vera-Bold", 11.5)
        c.setFillColor(accent)
        c.drawString(x + 0.25 * inch, y_top - 0.45 * inch, k)
        c.setFont("Vera-Bold", 21)
        c.setFillColor(NAVY)
        c.drawString(x + 0.25 * inch, y_top - 0.92 * inch, net)
        draw_wrapped(c, detail, x + 0.25 * inch, y_top - 1.42 * inch, 3.3 * inch, "Vera", 12, 18, colors.HexColor("#1F2D3A"))
    stats = [("60", "devices"), ("64", "links"), ("10", "HSRP VLAN groups"), ("4", "GRE tunnels × 2"), ("2", "edge routers")]
    for i, (big, small) in enumerate(stats):
        x = 0.7 * inch + i * 2.42 * inch
        y_top = ph - 4.85 * inch
        draw_card(c, x, y_top, 2.24 * inch, 0.95 * inch, NAVY)
        c.setFont("Vera-Bold", 22)
        c.setFillColor(WHITE)
        c.drawString(x + 0.18 * inch, y_top - 0.56 * inch, big)
        c.setFont("Vera", 10)
        c.setFillColor(colors.HexColor("#C8D7E3"))
        c.drawString(x + 0.82 * inch, y_top - 0.54 * inch, small)
    c.setFont("Vera", 11.5)
    c.setFillColor(GREY)
    c.drawString(0.7 * inch, 0.88 * inch, "WAN: two simulated ISPs (AS 65010 / AS 65020), eBGP over 12.12.12.0/30, Internet web server at 8.8.8.8/24.")
    c.showPage()

    # Slide 4
    slide_bg(c, pw, ph, 4, "Fix 1 — routing", "Branch tunnels now form OSPF neighbors")
    for i, (label, bg, col, items) in enumerate([
        ("BEFORE", PALE, RED, ["passive-interface default on every OSPF router", "No no passive-interface Tunnel1 / Tunnel2", "Area 0 asked for MD5, but no tunnel had a key", "No 10.20, 10.30 or 10.40 routes between sites"]),
        ("AFTER", GREEN_BG, GREEN, ["No passive-interface on Tunnel1 and Tunnel2", "Same MD5 key on all eight tunnel ends", "LHR = area 10, KHI = area 20, edge in area 0", "Branch NAT denies 10/8 before its permit"]),
    ]):
        x = 0.7 * inch + i * 6.18 * inch
        y_top = ph - 1.45 * inch
        draw_card(c, x, y_top, 5.75 * inch, 2.7 * inch, bg)
        c.setFont("Vera-Bold", 11)
        c.setFillColor(col)
        c.drawString(x + 0.25 * inch, y_top - 0.35 * inch, label)
        yy = y_top - 0.78 * inch
        for item in items:
            c.setFont("Vera", 12.5)
            c.setFillColor(col)
            c.circle(x + 0.34 * inch, yy + 0.08 * inch, 0.05 * inch, stroke=0, fill=1)
            c.setFillColor(colors.HexColor("#1F2D3A"))
            yy = draw_wrapped(c, item, x + 0.52 * inch, yy, 4.9 * inch, "Vera", 12.5, 16.5) - 3
    c.setFont("Vera-Bold", 12.5)
    c.setFillColor(TEAL)
    c.drawString(0.7 * inch, 2.48 * inch, "OSPF key: id 1, MD5 'CareLinkOSPF'")
    c.setFont("Vera", 11.5)
    c.setFillColor(GREY)
    draw_wrapped(c, "LHR-LAB-R1 and KHI-CLINIC-R1 are area border routers. The edge routers redistribute the static route to 10.20.0.0/16 into OSPF.", 0.7 * inch, 2.15 * inch, 5.7 * inch, "Vera", 11.5, 15.5, GREY)
    draw_pdf_table(
        c, 6.72 * inch, ph - 4.38 * inch, 5.92 * inch, [1.2, 1.05, 1.15, 1.15],
        ["Edge", "Edge IP", "Branch", "Branch IP"],
        [
            ("R1 T1", "10.255.1.1", "LHR T1", "10.255.1.2"),
            ("R2 T1", "10.255.1.5", "LHR T2", "10.255.1.6"),
            ("R1 T2", "10.255.2.1", "KHI T1", "10.255.2.2"),
            ("R2 T2", "10.255.2.5", "KHI T2", "10.255.2.6"),
        ],
        row_h=0.38 * inch, font_size=9.5, header_size=9.5,
    )
    c.showPage()

    # Slide 5
    slide_bg(c, pw, ph, 5, "Fix 2 — identity", "Duplicate MACs removed, all phones registered")
    metrics = [("22", "static SVI MAC lines removed\nfrom both core switches"), ("6", "IP phones now have unique\nMACs and ephone entries"), ("0", "duplicate base MACs or\nIPv6 link-locals left")]
    for i, (big, label) in enumerate(metrics):
        x = 0.7 * inch + i * 4.06 * inch
        y_top = ph - 1.45 * inch
        draw_card(c, x, y_top, 3.84 * inch, 1.55 * inch, GREEN_BG if i == 1 else MINT)
        c.setFont("Vera-Bold", 34)
        c.setFillColor(GREEN if i == 1 else TEAL)
        c.drawString(x + 0.25 * inch, y_top - 0.98 * inch, big)
        draw_wrapped(c, label, x + 1.2 * inch, y_top - 0.5 * inch, 2.4 * inch, "Vera-Bold", 11.5, 15.5, NAVY)
    draw_card(c, 0.7 * inch, ph - 3.3 * inch, 5.75 * inch, 2.85 * inch, PALE)
    c.setFont("Vera-Bold", 11)
    c.setFillColor(TEAL)
    c.drawString(0.95 * inch, ph - 3.66 * inch, "WHAT CHANGED")
    items = [
        "Core SVIs now use each switch's own unique base MAC",
        "Cloned routers, switches and APs received unique base MACs",
        "IPv6 link-locals rebuilt from each port's real MAC",
        "Ephone 1–6 map to 000A.F36A.A507 through …A50C",
    ]
    yy = ph - 4.05 * inch
    for item in items:
        c.setFont("Vera", 12.5)
        c.setFillColor(TEAL)
        c.circle(0.99 * inch, yy + 0.08 * inch, 0.05 * inch, stroke=0, fill=1)
        yy = draw_wrapped(c, item, 1.17 * inch, yy, 4.95 * inch, "Vera", 12.5, 16.5, colors.HexColor("#1F2D3A")) - 6
    phone_rows = [
        ("1", "ISB-PH-REC1", "000A.F36A.A507", "1:1"), ("2", "ISB-PH-REC2", "000A.F36A.A508", "1:2"),
        ("3", "ISB-PH-DOC1", "000A.F36A.A509", "1:3"), ("4", "ISB-PH-DOC2", "000A.F36A.A50A", "1:4"),
        ("5", "LHR-PH-1", "000A.F36A.A50B", "1:5"), ("6", "LHR-PH-2", "000A.F36A.A50C", "1:6"),
    ]
    draw_pdf_table(c, 6.72 * inch, ph - 3.38 * inch, 5.92 * inch, [0.65, 1.7, 1.8, 0.85],
                   ["Phone", "Device", "MAC (base)", "Button"], phone_rows, row_h=0.37 * inch, font_size=9.5, header_size=9.5)
    c.showPage()

    # Slide 6 diagram
    slide_bg(c, pw, ph, 6, "Fix 3 — redundancy", "A backup core-to-firewall path and smarter HSRP")

    def dbox_pdf(x, y_top, w, h, title, sub, fill=MINT, accent=TEAL, sub_color=GREY):
        draw_card(c, x, y_top, w, h, fill, accent)
        c.setFont("Vera-Bold", 12)
        c.setFillColor(NAVY)
        c.drawString(x + 0.2 * inch, y_top - 0.32 * inch, title)
        c.setFont("Vera", 9.3)
        c.setFillColor(sub_color)
        c.drawString(x + 0.2 * inch, y_top - 0.6 * inch, sub)

    dbox_pdf(0.7 * inch, ph - 1.55 * inch, 2.25 * inch, 0.92 * inch, "ISB-EDGE-R1", "203.0.113.2  •  Active")
    dbox_pdf(0.7 * inch, ph - 3.45 * inch, 2.25 * inch, 0.92 * inch, "ISB-EDGE-R2", "203.0.113.6  •  Standby")
    dbox_pdf(3.42 * inch, ph - 2.48 * inch, 2.05 * inch, 0.95 * inch, "ISB-EDGE-SW", "single L2 transit")
    dbox_pdf(5.95 * inch, ph - 2.48 * inch, 2.2 * inch, 0.95 * inch, "ASA 5506-X", "outside .4  |  inside .1")
    dbox_pdf(8.72 * inch, ph - 1.48 * inch, 3.72 * inch, 0.95 * inch, "ISB-CORE-SW1", "10.20.0.2/30  •  primary ASA path")
    dbox_pdf(8.72 * inch, ph - 3.72 * inch, 3.72 * inch, 0.95 * inch, "ISB-CORE-SW2", "10.20.1.2/30  •  NEW backup path", GREEN_BG, GREEN, GREEN)

    def arrow_pdf(x1, y1_top, x2, y2_top, color=TEAL, width=2.0):
        """Arrow with coordinates in inches measured from the top-left of the page."""
        import math

        X1, Y1 = x1 * inch, ph - y1_top * inch
        X2, Y2 = x2 * inch, ph - y2_top * inch
        c.setStrokeColor(color)
        c.setLineWidth(width)
        c.line(X1, Y1, X2, Y2)
        ang = math.atan2(Y2 - Y1, X2 - X1)
        size = 0.11 * inch
        for da in (2.65, -2.65):
            c.line(X2, Y2, X2 + size * math.cos(ang + da), Y2 + size * math.sin(ang + da))

    arrow_pdf(2.95, 2.05, 3.42, 2.9)
    arrow_pdf(2.95, 4.0, 3.42, 3.2)
    arrow_pdf(5.47, 3.03, 5.95, 3.03)
    arrow_pdf(8.15, 2.82, 8.72, 2.0)
    arrow_pdf(8.15, 3.24, 8.72, 4.0, GREEN, 2.8)
    # label for the new backup link, sitting below the ASA and left of SW2
    c.setFillColor(GREEN_BG)
    c.roundRect(5.95 * inch, ph - 5.53 * inch, 2.6 * inch, 0.95 * inch, 0.06 * inch, stroke=0, fill=1)
    c.setFont("Vera-Bold", 9.8)
    c.setFillColor(GREEN)
    c.drawString(6.1 * inch, ph - 4.9 * inch, "NEW backup link")
    c.setFont("Vera", 8.8)
    c.setFillColor(NAVY)
    c.drawString(6.1 * inch, ph - 5.12 * inch, "ASA G1/4 ↔ SW2 G0/1")
    c.drawString(6.1 * inch, ph - 5.31 * inch, "10.20.1.0/30")
    c.setFont("Vera", 8.2)
    c.setFillColor(GREY)
    c.drawString(6.1 * inch, ph - 5.48 * inch, "SW2 default → 10.20.1.1")
    for x, w, title, sub in [
        (0.7, 5.55, "EDGE HSRP TRACKS G0/0", "Priority -30 if the local ISP link fails"),
        (6.5, 6.13, "CORE HSRP TRACKS G0/1  •  PRIORITY -20", "ASA backup route: 10.20.0.0/16 via 10.20.1.2, metric 2"),
    ]:
        c.setFillColor(AMBER_BG)
        c.roundRect(x * inch, ph - 6.46 * inch, w * inch, 0.85 * inch, 0.06 * inch, stroke=0, fill=1)
        c.setFont("Vera-Bold", 10)
        c.setFillColor(colors.HexColor("#7A3E00"))
        c.drawString((x + 0.2) * inch, ph - 5.93 * inch, title)
        c.setFont("Vera", 9.5)
        c.drawString((x + 0.2) * inch, ph - 6.18 * inch, sub)
    c.setFont("Vera", 10)
    c.setFillColor(GREY)
    c.drawString(0.7 * inch, 0.62 * inch, "The new link removes SW1 as the only path from the core to the ASA. The ASA is still a single device.")
    c.showPage()

    # Slide 7
    slide_bg(c, pw, ph, 7, "Redundancy — limits", "What is still a single point of failure?")
    c.setFont("Vera-Bold", 16)
    c.setFillColor(TEAL)
    c.drawString(0.7 * inch, ph - 1.35 * inch, "Be honest in the demo: redundancy is improved, not full high availability.")
    spof_cards = [
        ("01", "ASA 5506-X", "One firewall. No second ASA or failover pair."),
        ("02", "ISB-EDGE-SW", "Both edge routers and the ASA meet on one switch."),
        ("03", "Branch CPE + WAN", "One router and one ISP uplink at Lahore and Karachi."),
        ("04", "Access / server switches", "One switch per clinic block and one ISB-SRV-SW."),
        ("05", "End-device links", "Servers, printers and phones use a single access link."),
    ]
    for i, (n, title, body) in enumerate(spof_cards):
        y_top = ph - 1.95 * inch - i * 0.9 * inch
        draw_card(c, 0.7 * inch, y_top, 11.93 * inch, 0.76 * inch, PALE if i % 2 == 0 else MINT)
        c.setFont("Vera-Bold", 15)
        c.setFillColor(AMBER)
        c.drawString(0.92 * inch, y_top - 0.45 * inch, n)
        c.setFont("Vera-Bold", 13.5)
        c.setFillColor(NAVY)
        c.drawString(1.55 * inch, y_top - 0.45 * inch, title)
        c.setFont("Vera", 12.5)
        c.setFillColor(colors.HexColor("#1F2D3A"))
        c.drawString(4.5 * inch, y_top - 0.45 * inch, body)
    c.setFont("Vera", 10.5)
    c.setFillColor(GREY)
    c.drawString(0.7 * inch, 0.62 * inch, "A true fix needs extra hardware and a larger redesign — not a last-minute hidden change.")
    c.showPage()

    # Slide 8 ping main
    slide_bg(c, pw, ph, 8, "Ping demo 1 — main clinic", "Five pings that show the main site works")
    draw_pdf_table(c, 0.7 * inch, ph - 1.45 * inch, 11.93 * inch, [0.42, 1.65, 2.15, 0.95, 4.2],
                   ["#", "From", "Command", "Expected", "What it shows"], PING_MAIN,
                   row_h=0.62 * inch, font_size=11.5, expected_col=3)
    c.setFillColor(AMBER_BG)
    c.roundRect(0.7 * inch, 1.05 * inch, 11.93 * inch, 0.95 * inch, 0.07 * inch, stroke=0, fill=1)
    c.setFont("Vera-Bold", 11.5)
    c.setFillColor(colors.HexColor("#7A3E00"))
    c.drawString(0.95 * inch, 1.68 * inch, "EXPECTED RESULTS — run them live in Packet Tracer.")
    c.setFont("Vera", 10.5)
    c.drawString(0.95 * inch, 1.38 * inch, "Wait 60–90 s after opening the file. If a PC has a different DHCP lease, ping its ipconfig address.")
    c.setFont("Vera", 10.5)
    c.setFillColor(GREY)
    c.drawString(0.7 * inch, 0.62 * inch, "Commands are typed in PC → Desktop → Command Prompt.")
    c.showPage()

    # Slide 9 ping WAN
    slide_bg(c, pw, ph, 9, "Ping demo 2 — branches & Internet", "Tunnel pings prove the routing repair")
    draw_pdf_table(c, 0.7 * inch, ph - 1.45 * inch, 11.93 * inch, [0.42, 1.7, 2.15, 0.95, 4.15],
                   ["#", "From", "Command", "Expected", "Path"], PING_WAN,
                   row_h=0.62 * inch, font_size=11.5, expected_col=3)
    for x, w, bg, col, title, body in [
        (0.7, 5.85, MINT, NAVY, "Branch → main: OSPF over GRE", "10.20.0.0/16 is redistributed at the edge"),
        (6.78, 5.85, GREEN_BG, GREEN, "Branch → branch: LHR / KHI are ABRs", "They exchange 10.30/16 and 10.40/16 through area 0"),
    ]:
        draw_card(c, x * inch, 2.22 * inch, w * inch, 0.92 * inch, bg)
        c.setFont("Vera-Bold", 10.8)
        c.setFillColor(col)
        c.drawString((x + 0.22) * inch, 1.88 * inch, title)
        c.setFont("Vera", 10.2)
        c.setFillColor(NAVY)
        c.drawString((x + 0.22) * inch, 1.58 * inch, body)
    c.setFont("Vera", 10.5)
    c.setFillColor(GREY)
    c.drawString(0.7 * inch, 0.62 * inch, "Expected replies only — confirm every row on the live checklist.")
    c.showPage()

    # Slide 10 policy
    slide_bg(c, pw, ph, 10, "Ping demo 3 — policy", "Blocked pings prove the security policy")
    draw_pdf_table(c, 0.7 * inch, ph - 1.45 * inch, 11.93 * inch, [0.42, 1.65, 2.15, 0.95, 4.3],
                   ["#", "From", "Command", "Expected", "Policy"], PING_POLICY,
                   row_h=0.66 * inch, font_size=12, expected_col=3)
    draw_card(c, 0.7 * inch, ph - 4.45 * inch, 5.85 * inch, 1.55 * inch, RED_BG)
    c.setFont("Vera-Bold", 11)
    c.setFillColor(RED)
    c.drawString(0.95 * inch, ph - 4.82 * inch, "RECEPTION → LAB / PHARMACY")
    draw_wrapped(c, "ACL RECEPTION-IN on both core Vlan10 SVIs denies the Lab and Pharmacy subnets. This is intentional.", 0.95 * inch, ph - 5.15 * inch, 5.35 * inch, "Vera", 11.5, 15.5, colors.HexColor("#1F2D3A"))
    draw_card(c, 6.78 * inch, ph - 4.45 * inch, 5.85 * inch, 1.55 * inch, GREEN_BG)
    c.setFont("Vera-Bold", 11)
    c.setFillColor(GREEN)
    c.drawString(7.02 * inch, ph - 4.82 * inch, "GUEST → INTERNAL / INTERNET")
    draw_wrapped(c, "GUEST-IN denies 10.0.0.0/8 on the guest VLAN. Internet ping from the guest phone should still reply.", 7.02 * inch, ph - 5.15 * inch, 5.35 * inch, "Vera", 11.5, 15.5, colors.HexColor("#1F2D3A"))
    c.setFont("Vera", 10.5)
    c.setFillColor(GREY)
    c.drawString(0.7 * inch, 0.62 * inch, "A controlled failure is a feature — show it on purpose, not by accident.")
    c.showPage()

    # Slide 11 failover
    slide_bg(c, pw, ph, 11, "Failover demo", "Two clean failure tests")
    for i, (kick, title, bg, col, items) in enumerate([
        ("TEST A — CORE SW1 TO ASA", "Shut G0/1 on ISB-CORE-SW1", PALE, TEAL, [
            "Wait 20–30 seconds", "SW2 show standby brief → Active for all groups", "ASA route table → backup through inside2",
            "Ping 10.20.100.10 and 8.8.8.8 → Reply", "Restore with no shutdown; SW1 preempts",
        ]),
        ("TEST B — EDGE R1 ISP LINK", "Shut G0/0 on ISB-EDGE-R1", GREEN_BG, GREEN, [
            "Wait 20–30 seconds", "R2 show standby brief → Active for group 1", "R1 priority drops 110 → 80",
            "Ping 8.8.8.8 from a PC → Reply through R2", "Restore with no shutdown",
        ]),
    ]):
        x = 0.7 * inch + i * 6.08 * inch
        y_top = ph - 1.45 * inch
        draw_card(c, x, y_top, 5.85 * inch, 4.55 * inch, bg)
        c.setFont("Vera-Bold", 11)
        c.setFillColor(col)
        c.drawString(x + 0.25 * inch, y_top - 0.35 * inch, kick)
        c.setFont("Vera-Bold", 17)
        c.setFillColor(NAVY)
        c.drawString(x + 0.25 * inch, y_top - 0.82 * inch, title)
        yy = y_top - 1.32 * inch
        for item in items:
            c.setFont("Vera", 12.5)
            c.setFillColor(col)
            c.circle(x + 0.35 * inch, yy + 0.08 * inch, 0.05 * inch, stroke=0, fill=1)
            yy = draw_wrapped(c, item, x + 0.53 * inch, yy, 4.95 * inch, "Vera", 12.5, 16.5, colors.HexColor("#1F2D3A")) - 10
    c.setFont("Vera", 10.5)
    c.setFillColor(GREY)
    c.drawString(0.7 * inch, 0.62 * inch, "Expected observations only — run both after the basic pings pass. Restore each interface before the next test.")
    c.showPage()

    # Slide 12 readiness
    slide_bg(c, pw, ph, 12, "Readiness", "What is proven, what still needs a live check")
    draw_card(c, 0.7 * inch, ph - 1.45 * inch, 5.85 * inch, 3.95 * inch, GREEN_BG)
    c.setFont("Vera-Bold", 11)
    c.setFillColor(GREEN)
    c.drawString(0.95 * inch, ph - 1.82 * inch, "PROVEN OFFLINE")
    proven = [
        "File decodes, reloads and keeps version 9.0.1.0858",
        "60 devices, 64 links, 22 labels, 13 drawings",
        "pktlib audit: 0 findings",
        "No duplicate base MAC, SVI MAC or IPv6 link-local",
        "All OSPF keys, NAT deny rules and HSRP tracking present",
    ]
    yy = ph - 2.25 * inch
    for item in proven:
        c.setFont("Vera", 11.5)
        c.setFillColor(GREEN)
        c.circle(0.99 * inch, yy + 0.08 * inch, 0.05 * inch, stroke=0, fill=1)
        yy = draw_wrapped(c, item, 1.17 * inch, yy, 5.0 * inch, "Vera", 11.5, 15.5, colors.HexColor("#1F2D3A")) - 8
    draw_card(c, 6.78 * inch, ph - 1.45 * inch, 5.85 * inch, 3.95 * inch, AMBER_BG)
    c.setFont("Vera-Bold", 11)
    c.setFillColor(AMBER)
    c.drawString(7.02 * inch, ph - 1.82 * inch, "STILL TO CHECK IN PACKET TRACER")
    todo = [
        "Open the FIXED file, not the original", "Wait 60–90 s; check DHCP leases",
        "Check OSPF neighbors, HSRP, EtherChannel, ephones", "Run all 13 ping rows in the checklist",
        "Run the two failover tests and restore",
    ]
    yy = ph - 2.25 * inch
    for item in todo:
        c.setFont("Vera", 11.5)
        c.setFillColor(AMBER)
        c.circle(7.07 * inch, yy + 0.08 * inch, 0.05 * inch, stroke=0, fill=1)
        yy = draw_wrapped(c, item, 7.25 * inch, yy, 5.0 * inch, "Vera", 11.5, 15.5, colors.HexColor("#1F2D3A")) - 8
    c.setFillColor(NAVY)
    c.roundRect(0.7 * inch, 0.85 * inch, 11.93 * inch, 0.82 * inch, 0.07 * inch, stroke=0, fill=1)
    c.setFont("Vera-Bold", 13.5)
    c.setFillColor(WHITE)
    c.drawString(0.95 * inch, 1.15 * inch, "Live ping replies were NOT observed here. Packet Tracer is not installed in this environment.")
    c.showPage()

    # Slide 13 close
    c.setFillColor(NAVY)
    c.rect(0, 0, pw, ph, stroke=0, fill=1)
    c.setFillColor(TEAL)
    c.rect(0, 0, 0.18 * inch, ph, stroke=0, fill=1)
    c.setFont("Vera-Bold", 11)
    c.setFillColor(colors.HexColor("#7FD1CF"))
    c.drawString(0.9 * inch, ph - 0.8 * inch, "CARE LINK CLINIC  /  DEMO CLOSE")
    c.setFont("Vera-Bold", 32)
    c.setFillColor(WHITE)
    c.drawString(0.9 * inch, ph - 1.45 * inch, "Three things to remember")
    takeaways = [
        ("01", "Routing is repaired", "Branch tunnels now run OSPF with matching authentication and no passive-interface block."),
        ("02", "Identities are clean", "Duplicate MACs are gone and all six IP phones have matching ephone entries."),
        ("03", "Redundancy is stronger", "Core-to-ASA backup and HSRP tracking are added; remaining single points are listed, not hidden."),
    ]
    for i, (n, title, body) in enumerate(takeaways):
        yy = ph - 2.35 * inch - i * 1.12 * inch
        c.setFillColor(TEAL)
        c.roundRect(0.9 * inch, yy - 0.22 * inch, 0.7 * inch, 0.55 * inch, 0.05 * inch, stroke=0, fill=1)
        c.setFont("Vera-Bold", 14)
        c.setFillColor(WHITE)
        c.drawString(1.04 * inch, yy - 0.02 * inch, n)
        c.setFont("Vera-Bold", 15.5)
        c.drawString(1.85 * inch, yy, title)
        draw_wrapped(c, body, 6.2 * inch, yy + 0.02 * inch, 6.1 * inch, "Vera", 12, 16, colors.HexColor("#D8E6EF"))
    c.setStrokeColor(TEAL)
    c.setLineWidth(1)
    c.line(0.9 * inch, 1.2 * inch, 12.4 * inch, 1.2 * inch)
    c.setFont("Vera-Bold", 11.5)
    c.setFillColor(colors.HexColor("#9FC3D6"))
    c.drawString(0.9 * inch, 0.85 * inch, "Open: network/CareLink_Clinic_60_RealWorld_FIXED.pkt   •   Run: docs/Ping_Test_Checklist.md")
    c.showPage()
    c.save()
    print("wrote", path)


if __name__ == "__main__":
    build_report_pdf()
    build_report_docx()
    build_pptx()
    build_slides_pdf()
