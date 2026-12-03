"""Builds USER_GUIDE.pdf for Mist Switch Config Compliance.

    python3 docs/make_user_guide.py

Needs reportlab (pip install reportlab). Examples in the guide are made up - no customer data.
"""
import os
import re

from reportlab.graphics.shapes import Drawing, Line, Polygon, Rect, String
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "USER_GUIDE.pdf")

with open(os.path.join(ROOT, "mist_switch_config_compliance.py"), encoding="utf-8") as fh:
    VERSION = re.search(r'VERSION\s*=\s*"([^"]+)"', fh.read()).group(1)

NAVY = colors.HexColor("#1F4E78")
HIGH = colors.HexColor("#F8CBAD")
MED = colors.HexColor("#FFE699")
LOW = colors.HexColor("#DDEBF7")
INFO = colors.HexColor("#EDEDED")
OK = colors.HexColor("#C6EFCE")
GRID = colors.HexColor("#BFBFBF")
SEV_COL = {"High": HIGH, "Medium": MED, "Low": LOW, "Info": INFO}

ss = getSampleStyleSheet()
BODY = ParagraphStyle("body", parent=ss["Normal"], fontName="Helvetica", fontSize=9.5, leading=13.5,
                      spaceAfter=5)
SMALL = ParagraphStyle("small", parent=BODY, fontSize=8.3, leading=10.8, spaceAfter=0)
SMALLB = ParagraphStyle("smallb", parent=SMALL, fontName="Helvetica-Bold")
HEADC = ParagraphStyle("headc", parent=SMALL, fontName="Helvetica-Bold", textColor=colors.white)
H1 = ParagraphStyle("h1", parent=ss["Heading1"], fontName="Helvetica-Bold", fontSize=16, leading=20,
                    textColor=NAVY, spaceBefore=4, spaceAfter=8)
H2 = ParagraphStyle("h2", parent=ss["Heading2"], fontName="Helvetica-Bold", fontSize=12, leading=15,
                    textColor=NAVY, spaceBefore=10, spaceAfter=5, keepWithNext=1)
BUL = ParagraphStyle("bul", parent=BODY, leftIndent=12, bulletIndent=2, spaceAfter=3)
TIP = ParagraphStyle("tip", parent=BODY, backColor=colors.HexColor("#F2F7FC"), borderColor=NAVY,
                     borderWidth=0.6, borderPadding=6, leftIndent=6, rightIndent=6, spaceBefore=6,
                     spaceAfter=10)
CODE = ParagraphStyle("code", parent=BODY, fontName="Courier", fontSize=8.5, leading=11,
                      backColor=colors.HexColor("#F4F4F4"), borderPadding=5, leftIndent=5, rightIndent=5,
                      spaceBefore=3, spaceAfter=9)
TITLE = ParagraphStyle("title", parent=H1, fontSize=26, leading=32, alignment=TA_CENTER, spaceAfter=6)
SUB = ParagraphStyle("sub", parent=BODY, fontSize=12, leading=16, alignment=TA_CENTER,
                     textColor=colors.HexColor("#404040"))


def P(text, style=BODY):
    return Paragraph(text, style)


def bullets(items):
    return [Paragraph(t, BUL, bulletText="•") for t in items]


def tip(text):
    return Paragraph("<b>Tip:</b> " + text, TIP)


def table(rows, widths, header=True, fills=None, style_extra=None):
    """rows of strings -> Table with wrapped Paragraphs. fills: {(col,row): color}."""
    data = []
    for r, row in enumerate(rows):
        st = HEADC if header and r == 0 else SMALL
        data.append([c if not isinstance(c, str) else Paragraph(c, st) for c in row])
    t = Table(data, colWidths=widths, repeatRows=1 if header else 0)
    cmds = [("GRID", (0, 0), (-1, -1), 0.4, GRID), ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]
    if header:
        cmds.append(("BACKGROUND", (0, 0), (-1, 0), NAVY))
    for (c, r), col in (fills or {}).items():
        cmds.append(("BACKGROUND", (c, r), (c, r), col))
    t.setStyle(TableStyle(cmds + (style_extra or [])))
    return t


def layers_drawing():
    w, h = 170 * mm, 70 * mm
    d = Drawing(w, h)
    boxes = [
        ("1. Switch template (org)", "Networks, port profiles, switch rules, RADIUS, NTP, SNMP, CLI ...", 46),
        ("2. Site settings", "Can replace or add networks, profiles, rules and settings for one site", 24),
        ("3. Switch (device) config", "Can override ports, profiles, settings and add CLI on one switch", 2),
    ]
    bw, bh, x = 112 * mm, 18 * mm, 4 * mm
    for i, (title, sub, y) in enumerate(boxes):
        y = y * mm
        d.add(Rect(x, y, bw, bh, fillColor=[colors.HexColor("#DCE6F1"), colors.HexColor("#E8F0F8"),
                                           colors.HexColor("#F3F7FB")][i], strokeColor=NAVY, strokeWidth=0.8))
        d.add(String(x + 4 * mm, y + bh - 7 * mm, title, fontName="Helvetica-Bold", fontSize=10, fillColor=NAVY))
        d.add(String(x + 4 * mm, y + 4 * mm, sub, fontName="Helvetica", fontSize=8, fillColor=colors.black))
        if i < 2:
            ax = x + bw / 2
            d.add(Line(ax, y, ax, y - 4 * mm, strokeColor=NAVY, strokeWidth=1.2))
            d.add(Polygon([ax - 2 * mm, y - 3 * mm, ax + 2 * mm, y - 3 * mm, ax, y - 4.5 * mm],
                          fillColor=NAVY, strokeColor=NAVY))
    rx = x + bw + 8 * mm
    d.add(String(rx, 60 * mm, "What the report asks", fontName="Helvetica-Bold", fontSize=9.5, fillColor=NAVY))
    for i, line in enumerate(["Which template does the site use?",
                              "What did the site change, add",
                              "  or copy from the template?",
                              "What did each switch change",
                              "  compared with template + site?",
                              "Is anything undefined, unmatched",
                              "  or failing to push?"]):
        d.add(String(rx, (53 - i * 5.5) * mm, line, fontName="Helvetica", fontSize=8.3))
    return d


def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(colors.HexColor("#808080"))
    canvas.drawString(18 * mm, 10 * mm, f"Mist Switch Config Compliance v{VERSION} - User Guide")
    canvas.drawRightString(A4[0] - 18 * mm, 10 * mm, f"Page {doc.page}")
    canvas.restoreState()


CHECKS = [
    # code, level, sev, meaning, what to do
    ("NO_TEMPLATE", "Site", "High", "Site has switches but no switch template.",
     "Assign the standard template, or accept the site is hand-built and track it separately."),
    ("TEMPLATE_MISSING", "Site", "High", "Site points at a template that no longer exists.",
     "Assign a valid template - the site is effectively unmanaged by template."),
    ("TEMPLATE_UNEXPECTED", "Site", "Medium", "Site uses a different template from [checks] expected_template.",
     "Confirm the exception is intended, or move the site to the standard template."),
    ("SITE_CLI", "Site", "High", "Junos CLI lines added at site level.",
     "Move the intent into the template (or a proper setting) where possible."),
    ("SITE_RULES_REPLACED", "Site", "Medium", "The site has its own switch rules list, replacing the template's.",
     "Template rule changes no longer reach this site. Remove the site rules if not needed."),
    ("SITE_ITEM_CHANGED", "Site", "Medium", "Site changes a network / port profile defined in the template.",
     "Compare the two values in the row; fold the change into the template or remove it."),
    ("SITE_ITEM_COPY", "Site", "Low", "Site holds an identical copy of a template item.",
     "No effect today, but later template edits won't reach the site. Delete the site copy."),
    ("SITE_ITEM_ADDED", "Site", "Low", "Site adds an item the template doesn't have.",
     "Usually a local VLAN/profile. Fine if intended."),
    ("SITE_SETTING_CHANGED", "Site", "Medium", "Site changes a template setting (RADIUS, NTP, DNS, SNMP, mgmt ...).",
     "Check it's a deliberate local difference."),
    ("SITE_FABRIC", "Site", "Info", "Change made by Campus Fabric (VRFs, IRB subnets, DHCP relay).",
     "Nothing - expected at fabric sites."),
    ("UNDEFINED_VAR", "Site", "High", "{{variable}} used by config but not defined at the site or switch.",
     "Mist leaves that config out (e.g. a VLAN goes missing). Define it in Site Variables."),
    ("UNDEFINED_VAR_UNUSED", "Site", "Low", "{{variable}} not defined, but only used by networks nothing refers to.",
     "Nothing breaks today (the VLAN is just left out, also off 'all networks' trunks). "
     "Define it or remove the unused network."),
    ("SWITCH_UNMANAGED", "Switch", "High", "Mist config management is off on the switch.",
     "The template isn't applied at all. Re-enable if the switch should be managed."),
    ("SWITCH_CONFIG_FAILED", "Switch", "High", "The last config push didn't succeed.",
     "The switch may not run the config shown. Check Switch Insights / config events."),
    ("SWITCH_CLI", "Switch", "High", "Junos CLI lines added on the switch.",
     "Review each line. If they're normal for your design, lower to Medium in [severity]."),
    ("SWITCH_PORT_UNDEFINED", "Switch", "High", "A port uses a port profile that isn't defined anywhere.",
     "Mist can't build that port. Fix the profile name or define the profile."),
    ("SWITCH_NO_RULE", "Switch", "Medium", "No template switch rule matches the switch.",
     "It gets no template port config. Set the switch role, or add a rule for its model/name."),
    ("SWITCH_PORT_PROFILE", "Switch", "Medium", "A port's profile is changed on the switch.",
     "See the Port Overrides sheet: template value vs switch value."),
    ("SWITCH_PORT_ADDED", "Switch", "Low", "A port is set on the switch that the template rule leaves at 'default'.",
     "Often normal local patching. Many of the same kind suggests the rule should set them."),
    ("SWITCH_LOCAL_PORT", "Switch", "Medium", "Local port config (per-port settings made on the switch).",
     "Confirm these are intended local exceptions."),
    ("SWITCH_ITEM_CHANGED", "Switch", "Medium", "Switch changes a network / profile from the template or site.",
     "Compare values; fold into the template or remove."),
    ("SWITCH_SETTING_CHANGED", "Switch", "Medium", "Switch changes a template/site setting.",
     "Check it's deliberate."),
    ("SWITCH_OTHER", "Switch", "Medium", "Another switch-level setting the template doesn't cover.",
     "Review; add to expected_switch_settings if normal."),
    ("SWITCH_PORT_SETTING", "Switch", "Low", "Port keeps the template profile; other port settings changed.",
     "Typically LAG membership or description. Usually fine."),
    ("SWITCH_ITEM_ADDED", "Switch", "Low", "Switch adds a network / profile not in template or site.",
     "Fine if intended."),
    ("SWITCH_ITEM_COPY", "Switch", "Low", "Switch holds an identical copy of a template/site item.",
     "Delete the copy so later template changes reach the switch."),
    ("SWITCH_PORT_COPY", "Switch", "Info", "Port set on the switch exactly as the template already sets it.",
     "Redundant, harmless. Can be cleaned up."),
    ("SWITCH_EXPECTED", "Switch", "Info", "Per-switch settings you'd expect: management IP, Virtual Chassis, "
     "optic port speed.", "Nothing - listed for reference."),
    ("SWITCH_FABRIC", "Switch", "Info", "Setting made by Campus Fabric (EVPN, loopbacks, OSPF/BGP, fabric ports).",
     "Nothing - expected on fabric switches."),
    ("SWITCH_DISCONNECTED", "Switch", "Info", "Switch is disconnected.",
     "The report shows what Mist would push, not what is running."),
]


def build():
    s = []
    # ---- cover
    s += [Spacer(1, 55 * mm), P("Mist Switch Config Compliance", TITLE),
          P("User guide - running the script and reading the report", SUB), Spacer(1, 6 * mm),
          P(f"Version {VERSION}", SUB), Spacer(1, 25 * mm)]
    s.append(table([["In this guide"],
                    ["1. What the report checks"], ["2. Running it and API calls"],
                    ["3. How to read the report - suggested order"], ["4. Statuses and severities"],
                    ["5. The sheets, column by column"], ["6. Common patterns and what to do"],
                    ["7. Check reference"], ["8. Tuning the report"], ["9. Things to bear in mind"]],
                   [90 * mm]))
    s.append(PageBreak())

    # ---- 1
    s += [P("1. What the report checks", H1),
          P("Mist builds a switch's configuration from three layers. Each layer can change what the one "
            "above it says, and every change is a place where a site or switch can drift away from your "
            "standard. The report walks every site that has switches and lists, in plain English, every "
            "difference between the layers."),
          layers_drawing(), Spacer(1, 3 * mm),
          P("It is <b>read-only</b>: it makes GET calls only and changes nothing in Mist. An Observer "
            "(read-only) API token is enough."),
          P("Findings are written for people, not as REST data. For example, rather than a JSON diff of "
            "<i>port_config</i>, a port override reads:"),
          P("3 port(s): template rule 'access-48' gives 'dot1x' (802.1X + MAC auth); this switch overrides "
            "it to 'cctv' (access, VLAN 240)", CODE),
          P("VLAN IDs are filled in from network names, port ranges are grouped (ge-0/0/1-12), and changes "
            "Mist makes for you - Campus Fabric, management IP, Virtual Chassis - are shown as Info so they "
            "don't look like overrides.")]

    # ---- 2
    s += [P("2. Running it and API calls", H1),
          P("Copy <b>mist_switch_config_compliance.ini.example</b> to <b>mist_switch_config_compliance.ini</b> "
            "(or any name - e.g. one ini per customer), fill in the API host, token and org ID, then run:"),
          P("python3 mist_switch_config_compliance.py<br/>"
            "python3 mist_switch_config_compliance.py --ini customer.ini", CODE),
          P("To try a few sites first, set <b>site_name_filter</b> under [run] (e.g. <i>LONDON</i>). The "
            "report file name includes the org, the filter (or ALL-SITES) and the UTC time:"),
          P("switch_config_compliance_&lt;org&gt;_&lt;filter|ALL-SITES&gt;_&lt;YYYY-MM-DD_HHMM&gt;UTC.xlsx", CODE),
          P("API calls", H2),
          P("Mist allows 5,000 API calls per hour per token. The script uses about 6 calls for the org plus "
            "<b>2 per site that has switches</b> (site settings + the site's switches) - so a 200-site org "
            "is roughly 400 calls."),
          *bullets([
              "Before starting it reads the calls left for the token and stops if the run would leave fewer "
              "than <b>keep_calls_in_reserve</b> (default 200). Nothing is written in that case.",
              "At the end it prints, and records on the Summary sheet, the calls made, calls left before and "
              "calls left after.",
              "If the hourly counter resets during the run, or other tools use the same token at the same "
              "time, before/after can't be compared directly - the script says so. <b>API calls made by this "
              "run</b> is always exact.",
              "Any API error stops the run - you never get a half-complete report.",
          ]),
          tip("Behind Zscaler or another HTTPS proxy, use the [network] section: use_system_certs = true "
              "normally works; ca_bundle lets you point at your company root certificate.")]
    s.append(PageBreak())

    # ---- 3
    s += [P("3. How to read the report - suggested order", H1),
          table([["Step", "Sheet", "What to look at"],
                 ["1", "<b>Summary</b>", "Headline counts of sites and switches per status, findings per severity, "
                  "API usage and the run details. Gives you the size of the problem."],
                 ["2", "<b>Checks</b>", "Every check with how many times it was found. The quickest way to see "
                  "<i>which kinds</i> of drift you have - often a couple of checks account for most findings."],
                 ["3", "<b>Sites</b>", "One row per site with its status and a one-line summary. Filter Status "
                  "to Non-compliant, then Overridden, to get a work list."],
                 ["4", "<b>Findings</b>", "Every finding with its plain-English explanation. Filter by Site to "
                  "investigate one site, or by Check to see one problem across the estate."],
                 ["5", "<b>Port Overrides</b>", "Port-level detail: what the template rule gives each port range "
                  "and what the switch sets instead."],
                 ["6", "<b>Switches</b>", "One row per switch: rule matched, connection, config push result, "
                  "status and which areas it overrides."],
                 ["7", "<b>Templates</b>", "Every switch template, the sites using it, and its rules. Shows unused "
                  "templates and which sites share a template."]],
                [12 * mm, 30 * mm, 132 * mm]),
          Spacer(1, 4 * mm),
          tip("All list sheets have filters and a frozen header row. Findings are sorted by site, then switch, "
              "then severity, so High findings come first within each switch."),
          tip("Look at the <b>Found</b> column on the Checks sheet first. If one check (for example "
              "SWITCH_CLI or SWITCH_PORT_ADDED) makes up most findings, decide whether it's a real problem or "
              "your normal design - then adjust its severity (section 8) and re-run, so the statuses reflect "
              "what you actually care about.")]

    # ---- 4
    s += [P("4. Statuses and severities", H1),
          P("Every finding has a severity. A site or switch takes the status of its <b>worst</b> finding:"),
          table([["Status", "Worst finding", "Meaning"],
                 ["Compliant", "Info only", "Runs the template as-is. Info items are expected per-switch or "
                  "Mist-generated settings."],
                 ["Minor differences", "Low", "Additions, identical copies, ports the template leaves unset, "
                  "variables only used by unreferenced networks. No template value is changed."],
                 ["Overridden", "Medium", "A template value is changed at site or switch level (a port profile, "
                  "a network, a setting), or no switch rule matches."],
                 ["Non-compliant", "High", "No template, CLI commands, config management off, undefined profiles "
                  "or variables in use, or a failed config push."]],
                [32 * mm, 26 * mm, 116 * mm],
                fills={(0, 1): OK, (0, 2): LOW, (0, 3): MED, (0, 4): HIGH}),
          Spacer(1, 4 * mm),
          P("A site's status includes its own site-level findings <b>and</b> those of its switches, so one "
            "switch with CLI makes the whole site Non-compliant. The Sites sheet's <b>Summary</b> column tells "
            "you why in one line, for example:"),
          P("Overridden - site uses 'Stores-Standard' unchanged; 2 of 3 switch(es) differ (4 port override "
            "group(s))", CODE),
          P("The same colours are used for the Severity column on Findings and Port Overrides: "
            "<font backColor='#F8CBAD'>&nbsp;High&nbsp;</font> "
            "<font backColor='#FFE699'>&nbsp;Medium&nbsp;</font> "
            "<font backColor='#DDEBF7'>&nbsp;Low&nbsp;</font> "
            "<font backColor='#EDEDED'>&nbsp;Info&nbsp;</font>.")]
    s.append(PageBreak())

    # ---- 5
    W = [38 * mm, 136 * mm]
    s += [P("5. The sheets, column by column", H1),
          P("Summary", H2),
          P("Run details (org, API host, filter, time, script version), counts of sites and switches per status, "
            "findings per severity, switches not assigned to any site, and API usage (calls made, calls left "
            "before and after). <b>Switches not assigned to a site</b> are in inventory only and aren't checked."),
          P("Sites", H2),
          table([["Column", "Meaning"],
                 ["Switch template", "Template the site uses; (none) or (missing template) are High findings."],
                 ["Switches / Compliant switches / Switches with differences", "How many switches the site has and how "
                  "many differ from template + site."],
                 ["Template items changed at site", "Networks / port profiles / rules the site changes (Medium)."],
                 ["Items added at site", "Items only the site has (Low)."],
                 ["Identical copies at site", "Site copies of template items with the same value (Low) - harmless "
                  "today but they stop later template changes reaching the site."],
                 ["Settings changed at site", "RADIUS, NTP, DNS, SNMP, management etc. set differently at the site."],
                 ["Site CLI", "Number of site-level CLI lines."],
                 ["Campus Fabric", "Yes if the site's switches are in an EVPN fabric (fabric changes are Info)."],
                 ["Status / Summary", "Worst finding for site + switches, and a one-line explanation."]], W),
          P("Switches", H2),
          table([["Column", "Meaning"],
                 ["Model / Role / Firmware", "From the switch. Role is what template switch rules usually match on."],
                 ["Connection", "Connected or Disconnected (from inventory)."],
                 ["Mist manages config", "No = config management is off (High)."],
                 ["Last config push", "Result of the last config push - anything other than success is High."],
                 ["Template rule", "The template switch rule this switch matches - (no rule matches) is Medium."],
                 ["High / Medium / Low", "Count of findings for this switch at each severity."],
                 ["Overridden ports / Overridden areas", "Number of overridden ports, and which areas "
                  "(port configuration, CLI, RADIUS ...) the switch overrides."]], W),
          P("Findings", H2),
          table([["Column", "Meaning"],
                 ["Severity", "High / Medium / Low / Info (colour coded)."],
                 ["Site / Switch / Level", "Where the finding is. Switch is blank for site-level findings."],
                 ["Area / Item", "Which part of the config (e.g. Networks (VLANs), Port profiles) and which item "
                  "(network name, profile name, ports, variable)."],
                 ["Change", "What happened: Changed at site, Added on switch, Copied (identical), Not defined ..."],
                 ["Template / site value", "The value the switch would get without the override, described in words."],
                 ["Override value", "What the site or switch sets instead."],
                 ["What this means", "Plain-English impact and, where useful, what to do."],
                 ["Check", "The check code - see section 7 and the Checks sheet."]], W),
          P("Port Overrides", H2),
          table([["Column", "Meaning"],
                 ["Ports / Port count", "Port range grouped together, e.g. ge-0/0/1-12, ge-1/0/1-12."],
                 ["Template rule", "Matching switch rule, or (no rule matches)."],
                 ["Template gives", "Profile the template rule assigns, with what it does (access/trunk, VLAN, "
                  "802.1X ...), or <i>(not set by template - 'default')</i>."],
                 ["Switch sets", "Profile and settings set on the switch."],
                 ["Difference", "Exactly what differs (profile, description, LAG, speed ...)."]], W),
          P("Templates and Checks", H2),
          P("<b>Templates</b> lists every switch template with the number and names of sites using it, how many "
            "networks, port profiles and rules it has, the rule names, template CLI lines and last-modified date. "
            "A template with 0 sites is unused. <b>Checks</b> lists every check, its level, severity (after "
            "any [severity] overrides in your ini), how many times it was found, and what it looks for.")]
    s.append(PageBreak())

    # ---- 6
    s += [P("6. Common patterns and what to do", H1)]
    patterns = [
        ("Almost every site is Non-compliant",
         "Usually one High check everywhere - most often <b>SWITCH_CLI</b> (CLI lines on every switch) or "
         "<b>UNDEFINED_VAR</b> (one variable missing in every site). Check the Checks sheet. If it's your "
         "normal design, lower that check in [severity] and re-run; if not, it's a single estate-wide fix."),
        ("Lots of SWITCH_PORT_ADDED (Low)",
         "The template's switch rule leaves ports at 'default' and each switch sets them locally. If the same "
         "profile appears on the same ports across many switches (look at Port Overrides, sorted by Switch "
         "sets), that's a sign the rule should set them in the template."),
        ("SWITCH_PORT_PROFILE (Medium) on the same ports",
         "The template gives one profile and switches change it to another, e.g. dot1x to a fixed VLAN for "
         "CCTV or tills. Decide whether the template or the switches are right."),
        ("Identical copies (SITE_ITEM_COPY / SWITCH_ITEM_COPY)",
         "Somebody saved the template item at site/switch level without changing it. Nothing breaks today, but "
         "the next template edit won't reach that site - a classic cause of 'I changed the template and "
         "nothing happened'. Delete the copies."),
        ("No switch rule matches (SWITCH_NO_RULE)",
         "The switch has no role (or a role/model/name the rules don't match), so it gets no template port "
         "config and every port shows as overridden or added. Set the role and most of its findings disappear."),
        ("Undefined variables",
         "UNDEFINED_VAR (High) means something uses the variable - e.g. a port profile's VLAN - and Mist leaves "
         "that config out. UNDEFINED_VAR_UNUSED (Low) means it's only used by networks nothing refers to: "
         "tidy-up, not an outage. The finding names the network(s) and any 'all networks' trunks affected."),
        ("Failed config push (SWITCH_CONFIG_FAILED)",
         "Fix these first - the switch isn't running what Mist (and this report) thinks it is."),
        ("Campus Fabric sites",
         "Fabric copies networks into the site with subnets/gateways, adds VRFs and DHCP relay, and puts "
         "loopbacks, OSPF/BGP and fabric links on core switches. These are Info (SITE_FABRIC / SWITCH_FABRIC). "
         "Fabric cores commonly need some CLI - consider SWITCH_CLI = Medium for those orgs."),
        ("Disconnected switches",
         "Shown as Info. The report compares Mist's intended config; a disconnected switch may be running "
         "something older."),
    ]
    for head, text in patterns:
        s.append(KeepTogether([P(head, H2), P(text)]))
    s.append(PageBreak())

    # ---- 7
    rows = [["Check", "Level", "Default", "What it means", "What to do"]]
    fills = {}
    for i, (code, lvl, sev, mean, todo) in enumerate(CHECKS, start=1):
        rows.append([f"<font size=7.3>{code}</font>", lvl, sev, mean, todo])
        fills[(2, i)] = SEV_COL[sev]
    s += [P("7. Check reference", H1),
          P("Default severities are shown; you can change any of them in the ini (section 8). The Checks sheet "
            "in each report shows the severities actually used and how many were found."),
          table(rows, [40 * mm, 14 * mm, 15 * mm, 52 * mm, 53 * mm], fills=fills)]
    s.append(PageBreak())

    # ---- 8
    s += [P("8. Tuning the report", H1),
          P("All tuning is in the ini file, so you can keep a different ini per customer."),
          table([["Setting", "Effect"],
                 ["[severity] &lt;CHECK&gt; = High|Medium|Low|Info", "Change any check's severity, e.g. "
                  "SWITCH_CLI = Medium, SITE_ITEM_COPY = Info. Statuses follow the new severities."],
                 ["[checks] expected_template", "Name of the template every site should use; others get "
                  "TEMPLATE_UNEXPECTED."],
                 ["[checks] campus_fabric_aware", "true (default) classes Campus Fabric changes as Info."],
                 ["[checks] port_description_changes_are_info", "true makes description-only port changes Info "
                  "instead of Low."],
                 ["[checks] expected_switch_settings", "Comma-separated switch settings that are normal per switch "
                  "(e.g. snmp_config) - they become Info."],
                 ["[checks] ignore_vars", "Variables to leave out of the undefined-variable checks."],
                 ["[run] site_name_filter", "Only check sites whose name contains this text."],
                 ["[run] include_sites_without_switches", "Also list template-assigned sites with no switches "
                  "(1 extra call per site)."],
                 ["[run] keep_calls_in_reserve", "Don't start the per-site checks if they'd leave fewer calls "
                  "than this for the hour."],
                 ["[run] report_folder", "Where the Excel file is written (~ allowed)."]],
                [62 * mm, 112 * mm]),
          Spacer(1, 3 * mm),
          P("Example", H2),
          P("[severity]<br/>SWITCH_CLI = Medium<br/>SITE_ITEM_COPY = Info<br/><br/>"
            "[checks]<br/>expected_template = Stores-Standard<br/>ignore_vars = site_code", CODE)]

    # ---- 9
    s += [P("9. Things to bear in mind", H1),
          *bullets([
              "The report compares <b>Mist's intended configuration</b> (template, site and switch settings in "
              "the Mist cloud). It doesn't read the running config from the switch - use Last config push and "
              "Connection to judge whether the switch actually has it.",
              "It's a point-in-time snapshot. Re-run after changes; the date and time are in the file name.",
              "Switch rules are matched the way Mist does: role, model and name (including name slices such as "
              "name[0:6]). If a switch's rule looks wrong, check its role first.",
              "Port profile changes and additions are grouped into ranges per switch, so one row can cover many "
              "ports - see Port count.",
              "The workbook contains the customer's configuration (names, VLANs, IPs). Treat it like any other "
              "config export. Passwords and secrets are shown only as (hidden - set).",
              "The ini holds an API token. Keep it private; *.ini files are git-ignored.",
          ])]
    return s


def main():
    doc = SimpleDocTemplate(OUT, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm, topMargin=16 * mm,
                            bottomMargin=18 * mm, title="Mist Switch Config Compliance - User Guide",
                            author="mist-switch-config-compliance", subject="Reading the compliance report")
    doc.build(build(), onFirstPage=footer, onLaterPages=footer)
    print("Written", OUT)


if __name__ == "__main__":
    main()
