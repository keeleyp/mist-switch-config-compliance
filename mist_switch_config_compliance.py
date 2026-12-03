#!/usr/bin/env python3
# mist_switch_config_compliance.py
#
# Site-by-site switch configuration compliance report for a Mist org.
# READ-ONLY: only GET calls are made to Mist. Nothing is changed.
#
# Mist builds a switch's config from three layers:
#
#   1. the org Switch Template (networktemplate) assigned to the site
#   2. site-level changes   - Site > Switch Configuration ("Override template"),
#                             stored in the site setting
#   3. switch-level changes - the switch's own page (port config, port profiles,
#                             networks, CLI commands ...), stored on the device
#
# The script compares each layer with the one above it and explains every difference
# in plain English, e.g.
#   "Port mge-0/0/5: template rule 'ex4400-mp' gives 'wired-dot1x' (dynamic);
#    this switch overrides it to 'ma_cctv' (access, VLAN 310)"
#   "Network 'br_bms' changed at site: VLAN ID same (236); Subnet added 10.110.236.0/24"
#
# It also flags: sites with switches but no template, CLI commands added at site or
# switch level, switches with Mist config management turned off, switches no template
# rule matches, ports set to undefined port profiles, undefined {{variables}}, and
# switches whose last config push failed. Changes Campus Fabric (EVPN) makes for you
# are recognised and listed as Info, not as overrides.
#
# API calls: about 6 for the org, plus 2 per site that has switches. The calls left
# for the token (GET /self/usage) are checked before and after the run, and the
# report shows how many the run used.
#
# Output: Excel report (Summary, Sites, Switches, Findings, Port Overrides, Templates,
#         Checks) and a summary on screen.
#
# Usage:
#   Edit mist_switch_config_compliance.ini (same folder as this script), then:
#   python3 mist_switch_config_compliance.py
#   python3 mist_switch_config_compliance.py --ini other_org.ini

import os
import re
import sys
import json
import time
import argparse
import datetime
import configparser
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

VERSION = "1.0.0"
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# ---------------- read settings from the .ini file ----------------

parser = argparse.ArgumentParser(description="Mist switch config compliance report (read-only)")
parser.add_argument("ini_pos", nargs="?", help=argparse.SUPPRESS)
parser.add_argument("--ini", help="settings file (default: mist_switch_config_compliance.ini next to the script)")
args = parser.parse_args()
INI_FILE = args.ini or args.ini_pos or os.path.join(SCRIPT_DIR, "mist_switch_config_compliance.ini")

if not os.path.exists(INI_FILE):
    print("Can't find settings file: " + INI_FILE)
    print("Copy mist_switch_config_compliance.ini.example to mist_switch_config_compliance.ini and fill it in.")
    sys.exit(1)

config = configparser.ConfigParser()
config.read(INI_FILE, encoding="utf-8")


def list_setting(section, key, fallback=""):
    return [v.strip() for v in config.get(section, key, fallback=fallback).split(",") if v.strip()]


API_HOST = config.get("mist", "api_host", fallback="https://api.eu.mist.com").strip().rstrip("/")
if "://" not in API_HOST:
    API_HOST = "https://" + API_HOST
API_HOST = API_HOST.replace("://manage.", "://api.")
API_TOKEN = config.get("mist", "api_token", fallback="").strip()
ORG_ID = config.get("mist", "org_id", fallback="").strip()

SITE_NAME_FILTER = config.get("run", "site_name_filter", fallback="").strip()
INCLUDE_SITES_WITHOUT_SWITCHES = config.getboolean("run", "include_sites_without_switches", fallback=False)
PAUSE_BETWEEN_CALLS = config.getfloat("run", "pause_between_calls", fallback=0)
KEEP_CALLS_IN_RESERVE = config.getint("run", "keep_calls_in_reserve", fallback=200)
REPORT_FOLDER = os.path.expanduser(config.get("run", "report_folder", fallback=".").strip() or ".")

TREAT_DESCRIPTION_AS_INFO = config.getboolean("checks", "port_description_changes_are_info", fallback=False)
FABRIC_AWARE = config.getboolean("checks", "campus_fabric_aware", fallback=True)
EXPECTED_SWITCH_KEYS_EXTRA = set(list_setting("checks", "expected_switch_settings"))
IGNORE_VARS = set(list_setting("checks", "ignore_vars"))
EXPECTED_TEMPLATE = config.get("checks", "expected_template", fallback="").strip()

USE_SYSTEM_CERTS = config.getboolean("network", "use_system_certs", fallback=True)
CA_BUNDLE = os.path.expanduser(config.get("network", "ca_bundle", fallback="").strip())
VERIFY_SSL = config.getboolean("network", "verify_ssl", fallback=True)
HTTP_PROXY = config.get("network", "http_proxy", fallback="").strip()
HTTPS_PROXY = config.get("network", "https_proxy", fallback="").strip()

if API_TOKEN == "" or API_TOKEN.startswith("PASTE"):
    print("Put your Mist API token in " + INI_FILE + " ([mist] api_token)")
    sys.exit(1)
if ORG_ID == "" or ORG_ID.startswith("PASTE"):
    print("Put the org ID in " + INI_FILE + " ([mist] org_id)")
    sys.exit(1)

# ---------- HTTPS certificates and proxies (Zscaler etc.) ----------
# A company proxy that inspects HTTPS re-signs traffic with the company's own root
# certificate, which Python doesn't trust by default ("CERTIFICATE_VERIFY_FAILED").
#   use_system_certs = true -> trust the Windows/macOS certificate store (needs truststore)
#   ca_bundle = <path>      -> or point at the company root certificate (.pem)
#   verify_ssl = false      -> last resort only

if USE_SYSTEM_CERTS and CA_BUNDLE == "" and VERIFY_SSL:
    try:
        import truststore
        truststore.inject_into_ssl()
    except ImportError:
        print("Note: 'truststore' isn't installed, so the OS certificate store isn't used.")
        print("      If you get CERTIFICATE_VERIFY_FAILED, run: pip install -r requirements.txt")
        print("")

session = requests.Session()
session.headers.update({"Authorization": "Token " + API_TOKEN, "Accept": "application/json"})
if CA_BUNDLE != "":
    if not os.path.exists(CA_BUNDLE):
        print("ca_bundle file not found: " + CA_BUNDLE)
        sys.exit(1)
    session.verify = CA_BUNDLE
    os.environ["REQUESTS_CA_BUNDLE"] = CA_BUNDLE
    os.environ["CURL_CA_BUNDLE"] = CA_BUNDLE
elif not VERIFY_SSL:
    print("WARNING: certificate checking is OFF ([network] verify_ssl = false) - only use this as a last resort.")
    print("")
    session.verify = False
    requests.packages.urllib3.disable_warnings(requests.packages.urllib3.exceptions.InsecureRequestWarning)
if HTTP_PROXY:
    session.proxies["http"] = HTTP_PROXY
if HTTPS_PROXY:
    session.proxies["https"] = HTTPS_PROXY

# --------------------------------------------------------------------------
# API helpers
# --------------------------------------------------------------------------

api_calls = 0


def api_get(path, params=None, raw=False):
    """GET from the Mist API. Waits and retries on rate limiting (429) and short
    outages (5xx). Stops the script on anything else, so a report is never written
    with sites missing."""
    global api_calls
    url = API_HOST + "/api/v1" + path
    tries = 0
    while True:
        tries += 1
        try:
            api_calls += 1
            resp = session.get(url, params=params, timeout=60)
        except requests.exceptions.SSLError as e:
            print("")
            print("HTTPS certificate check failed connecting to " + API_HOST)
            print("A company proxy (e.g. Zscaler) is probably inspecting HTTPS. Either:")
            print("  1. pip install -r requirements.txt  (installs truststore; keep use_system_certs = true), or")
            print("  2. set ca_bundle = <path to your company root certificate .pem> under [network] in the .ini")
            print("Details: " + str(e))
            sys.exit(1)
        except requests.exceptions.ProxyError as e:
            print("")
            print("Couldn't reach the proxy - check http_proxy / https_proxy under [network] in the .ini.")
            print("Details: " + str(e))
            sys.exit(1)
        except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as e:
            if tries < 4:
                print("  connection problem, retrying in 10s... (" + str(e)[:80] + ")")
                time.sleep(10)
                continue
            print("")
            print("Couldn't connect to " + API_HOST + " - check api_host and network/proxy access.")
            print("Details: " + str(e))
            sys.exit(1)

        if resp.status_code == 429:
            print("  rate limited by Mist (429), waiting 60s...")
            time.sleep(60)
            continue
        if resp.status_code >= 500 and tries < 4:
            print("  HTTP " + str(resp.status_code) + " from Mist, retrying in 10s...")
            time.sleep(10)
            continue
        if resp.status_code != 200:
            print("")
            print("STOPPED: HTTP " + str(resp.status_code) + " from GET " + path)
            print("         " + resp.text[:300])
            if resp.status_code == 401:
                print("         The token isn't valid on " + API_HOST + " (tokens only work on their own cloud).")
            if resp.status_code in (403, 404):
                print("         Check the token has access to org " + ORG_ID + ".")
            print("No report written, so you don't get one with sites missing.")
            sys.exit(1)
        if PAUSE_BETWEEN_CALLS > 0:
            time.sleep(PAUSE_BETWEEN_CALLS)
        return resp if raw else resp.json()


def api_get_all(path, params=None):
    """Every page of a page-numbered Mist list."""
    params = dict(params or {})
    params["limit"] = 1000
    page = 1
    items = []
    while True:
        params["page"] = page
        resp = api_get(path, params, raw=True)
        batch = resp.json()
        if not isinstance(batch, list):
            return items
        items.extend(batch)
        total = resp.headers.get("X-Page-Total")
        if len(batch) < params["limit"] or (total and len(items) >= int(total)):
            return items
        page += 1


def api_search_all(path, params=None):
    """Every result of a Mist /search endpoint (follows the 'next' cursor, never page=)."""
    data = api_get(path, dict(params or {}, limit=1000))
    results = list(data.get("results") or [])
    while data.get("next"):
        nxt = data["next"]
        if nxt.startswith("/api/v1"):
            nxt = nxt[len("/api/v1"):]
        data = api_get(nxt)
        results.extend(data.get("results") or [])
    return results


def api_usage():
    """Calls used this hour and the hourly limit for this token (costs 1 call)."""
    u = api_get("/self/usage")
    limit = int(u.get("request_limit") or 5000)
    used = int(u.get("requests") or 0)
    return {"limit": limit, "used": used, "left": limit - used, "time": datetime.datetime.now()}


# --------------------------------------------------------------------------
# Value handling - normalise, flatten, describe
# --------------------------------------------------------------------------

EMPTY = (None, "", [], {}, False)
META_KEYS = {"id", "name", "org_id", "site_id", "for_site", "created_time", "modified_time"}


def norm(value):
    """Normalise a config value for comparison: drop empty / false values,
    numbers and numeric strings compare equal ('236' == 236), lists of plain
    values compare in any order."""
    if isinstance(value, dict):
        out = {}
        for k, v in value.items():
            n = norm(v)
            if n not in EMPTY:
                out[k] = n
        return out
    if isinstance(value, list):
        items = [norm(v) for v in value]
        items = [v for v in items if v not in EMPTY]
        if all(not isinstance(v, (dict, list)) for v in items):
            return sorted(items, key=str)
        return items
    if isinstance(value, bool):
        return value
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, (int, float)):
        return str(value)
    if isinstance(value, str):
        return value.strip()
    return value


def flatten(value, prefix=""):
    """{a: {b: 1}} -> {"a.b": 1}. Lists are kept whole."""
    out = {}
    if isinstance(value, dict):
        for k, v in value.items():
            key = prefix + "." + k if prefix else k
            if isinstance(v, dict) and v:
                out.update(flatten(v, key))
            else:
                out[key] = v
    else:
        out[prefix or "value"] = value
    return out


LABELS = {
    "vlan_id": "VLAN ID", "subnet": "Subnet", "gateway": "Gateway", "subnet6": "IPv6 subnet",
    "gateway6": "IPv6 gateway", "isolation": "Isolation", "isolation_vlan_id": "Isolation VLAN",
    "mode": "Mode", "port_network": "Native/access network", "networks": "Trunk networks",
    "all_networks": "All networks on trunk", "voip_network": "Voice network",
    "port_auth": "Authentication", "enable_mac_auth": "MAC auth", "mac_auth_only": "MAC auth only",
    "guest_network": "Guest network", "server_fail_network": "Server-fail network",
    "server_reject_network": "Server-reject network", "dynamic_vlan_networks": "Dynamic VLAN networks",
    "bypass_auth_when_server_down": "Bypass auth when RADIUS down", "allow_multiple_supplicants": "Multiple supplicants",
    "poe_disabled": "PoE disabled", "poe_priority": "PoE priority", "stp_edge": "STP edge", "stp_disable": "STP disabled",
    "mtu": "MTU", "speed": "Speed", "duplex": "Duplex", "mac_limit": "MAC limit", "storm_control": "Storm control",
    "disabled": "Disabled", "description": "Description", "rules": "Dynamic rules", "usage": "Port profile",
    "dynamic_usage": "Dynamic profile", "aggregated": "LAG", "ae_idx": "LAG (ae) number", "critical": "Critical port",
    "esilag": "ESI-LAG", "no_local_overwrite": "No local overwrite", "persist_mac": "Persist MAC",
    "enable_qos": "QoS", "reauth_interval": "Re-auth interval", "use_vstp": "VSTP", "mac_auth_protocol": "MAC auth protocol",
    "servers": "Servers", "type": "Type", "config_revert_timer": "Config revert timer (min)",
    "cli_idle_timeout": "CLI idle timeout", "cli_banner": "CLI banner", "root_password": "Root password",
    "local_accounts": "Local accounts", "tacacs": "TACACS+", "radius": "RADIUS", "protect_re": "Protect RE",
}

NETWORK_FIELDS = {"port_network", "voip_network", "guest_network", "server_fail_network",
                  "server_reject_network", "networks", "dynamic_vlan_networks", "port_network"}

AREAS = {
    "networks": "Networks (VLANs)", "port_usages": "Port profiles", "switch_matching": "Switch rules",
    "vars": "Variables", "radius_config": "RADIUS servers", "dns_servers": "DNS servers",
    "dns_suffix": "DNS suffix", "ntp_servers": "NTP servers", "snmp_config": "SNMP",
    "switch_mgmt": "Switch management", "remote_syslog": "Syslog", "port_mirroring": "Port mirroring",
    "acl_policies": "ACL policies", "acl_tags": "ACL tags", "dhcp_snooping": "DHCP snooping",
    "mist_nac": "Mist NAC", "extra_routes": "Static routes", "extra_routes6": "IPv6 static routes",
    "routing_policies": "Routing policies", "vrf_config": "VRF", "vrf_instances": "VRF instances",
    "bgp_config": "BGP", "ospf_config": "OSPF", "ospf_areas": "OSPF areas",
    "additional_config_cmds": "CLI commands", "cx_additional_config_cmds": "CLI commands (CX)",
    "disabled_system_defined_port_usages": "Disabled system port profiles", "dhcpd_config": "DHCP server/relay",
    "port_config": "Port configuration", "local_port_config": "Local port configuration",
    "other_ip_configs": "L3 interfaces (IRB)", "optic_port_config": "Optic port speed", "ip_config": "Management IP", "oob_ip_config": "Out-of-band IP",
    "virtual_chassis": "Virtual Chassis", "stp_config": "Spanning tree", "router_id": "Router ID",
    "evpn_config": "EVPN", "evpn_scope": "EVPN scope", "evpntopo_id": "Campus Fabric topology",
    "uses_description_from_port_usage": "Port descriptions from profile", "use_site_timezone": "Use site timezone",
    "switch": "Switch settings", "port_usages_dynamic": "Dynamic port profiles",
}

# Named-item sections: compared item by item (site item replaces the template item of the same name)
NAMED_SECTIONS = {"networks", "port_usages", "vrf_instances", "acl_tags", "routing_policies",
                  "extra_routes", "extra_routes6", "port_mirroring", "ospf_areas", "dhcpd_config", "vars",
                  "other_ip_configs"}

# Hardware settings normally set per switch (expected unless the template/site also sets them)
PER_SWITCH_HW_KEYS = {"optic_port_config"}

# Settings on a switch that are expected to be per-switch (not overrides of the template)
EXPECTED_SWITCH_KEYS = {"ip_config", "oob_ip_config", "virtual_chassis", "notes", "role", "name",
                        "mist_configured", "managed", "adopted", "disable_auto_config", "map_id", "x", "y",
                        "x_m", "y_m", "orientation", "height", "heightSet", "locating", "connected",
                        "image1_url", "image2_url", "image3_url", "deviceprofile_id", "serial", "mac", "model",
                        "type", "tag_uuid", "tag_id", "hw_rev", "vc_mac", "_id"} | EXPECTED_SWITCH_KEYS_EXTRA

# Settings Campus Fabric (EVPN) writes onto the switches and the site for you
FABRIC_SWITCH_KEYS = {"evpn_config", "evpn_scope", "evpntopo_id", "other_ip_configs", "dhcpd_config",
                      "ospf_config", "ospf_areas", "vrf_config", "vrf_instances", "bgp_config", "router_id",
                      "routing_policies"}
FABRIC_SITE_SECTIONS = {"vrf_instances", "dhcpd_config"}

CLI_KEYS = {"additional_config_cmds", "cx_additional_config_cmds"}

# Built-in port profiles that don't have to be defined in a template
SYSTEM_USAGES = {
    "default": "built-in 'default' (access, default VLAN)",
    "disabled": "built-in 'disabled' (port shut)",
    "ap": "built-in 'ap' (trunk, all VLANs)",
    "uplink": "built-in 'uplink' (trunk, all VLANs)",
    "iot": "built-in 'iot'",
    "inet": "built-in 'inet' (L3)",
    "evpn_uplink": "built-in 'evpn_uplink'",
    "evpn_downlink": "built-in 'evpn_downlink'",
}

VAR_RE = re.compile(r"\{\{\s*([\w.-]+)\s*\}\}")


def label(path):
    last = path.split(".")[-1]
    return LABELS.get(last, last.replace("_", " ").capitalize()) if "." not in path else \
        " / ".join(LABELS.get(p, p.replace("_", " ")) for p in path.split("."))


def short(value, limit=120):
    if value is None:
        return "(not set)"
    if isinstance(value, bool):
        return "on" if value else "off"
    if isinstance(value, list):
        text = ", ".join(str(v) if not isinstance(v, (dict, list)) else json.dumps(v) for v in value)
    elif isinstance(value, dict):
        text = json.dumps(value, sort_keys=True)
    else:
        text = str(value)
    text = text.replace("\n", " ").strip()
    if "********" in text:
        text = "(hidden - set)"
    return text if len(text) <= limit else text[:limit - 3] + "..."


def render_vars(value, var_map):
    if not isinstance(value, str) or "{{" not in value:
        return value
    return VAR_RE.sub(lambda m: str(var_map.get(m.group(1), m.group(0))), value)


class Ctx:
    """Effective networks / profiles / vars at a site, for describing values."""

    def __init__(self, networks, usages, var_map):
        self.networks = networks
        self.usages = usages
        self.vars = var_map

    def vlan(self, net_name):
        net = self.networks.get(net_name)
        if net is None:
            return "1" if net_name == "default" else None
        vid = render_vars(str(net.get("vlan_id", "")), self.vars)
        return vid or None

    def net(self, net_name):
        vid = self.vlan(net_name)
        if vid is None:
            return f"{net_name} (NOT DEFINED)"
        return f"{net_name} (VLAN {vid})"

    def value(self, field, value):
        """Describe a value, adding VLAN numbers to network names."""
        if value is None or value == "":
            return "(not set)"
        if field in NETWORK_FIELDS:
            if isinstance(value, list):
                return ", ".join(self.net(n) for n in value)
            return self.net(value)
        return short(value)

    def usage(self, name):
        """Plain-English description of a port profile."""
        if not name:
            return "(none)"
        u = self.usages.get(name)
        if u is None:
            if name in SYSTEM_USAGES:
                return SYSTEM_USAGES[name]
            return f"'{name}' (NOT DEFINED)"
        mode = u.get("mode") or "access"
        if mode == "dynamic":
            targets = sorted({r.get("usage") for r in u.get("rules") or [] if r.get("usage")})
            return f"'{name}' dynamic (LLDP/RADIUS rules -> {', '.join(targets) or 'none'})"
        parts = []
        if mode == "trunk":
            parts.append("trunk")
            if u.get("port_network"):
                parts.append("native " + self.net(u["port_network"]))
            if u.get("all_networks"):
                parts.append("all VLANs")
            elif u.get("networks"):
                parts.append("VLANs " + ", ".join(self.net(n) for n in u["networks"]))
        else:
            parts.append("access " + (self.net(u["port_network"]) if u.get("port_network") else "default VLAN"))
        if u.get("port_auth") == "dot1x":
            parts.append("802.1X" + (" + MAC auth" if u.get("enable_mac_auth") else ""))
        elif u.get("enable_mac_auth"):
            parts.append("MAC auth")
        if u.get("voip_network"):
            parts.append("voice " + self.net(u["voip_network"]))
        if u.get("poe_disabled"):
            parts.append("PoE off")
        if u.get("disabled"):
            parts.append("disabled")
        if u.get("stp_edge"):
            parts.append("STP edge")
        return f"'{name}' (" + ", ".join(parts) + ")"


# --------------------------------------------------------------------------
# Switch rules and ports
# --------------------------------------------------------------------------

MATCH_KEY = re.compile(r"^match_(\w+?)(?:\[(\d*):(\d*)\])?$")


def rule_matches(rule, device):
    """A switch rule applies when all its match_* conditions hold.
    Forms: match_role: "access" | match_name[9:17]: "SW48-001" | match_name: "abc" + match_name_offset: 2"""
    conditions = 0
    for key, value in rule.items():
        if not key.startswith("match_") or key.endswith("_offset") or value in (None, ""):
            continue
        m = MATCH_KEY.match(key)
        if not m:
            continue
        conditions += 1
        field, start, end = m.groups()
        actual = str(device.get(field) or "")
        value = str(value)
        if start is not None or end is not None:
            actual = actual[int(start or 0):int(end) if end else None]
        elif field != "role":
            offset = int(rule.get(key + "_offset") or 0)
            actual = actual[offset:offset + len(value)]
        if actual.lower() != value.lower():
            return False
    return True


def find_rule(rules, device):
    for rule in rules:
        if rule_matches(rule, device):
            return rule
    return None


def expand_ports(spec):
    """'ge-0/0/0-3, mge-1/0/[5-6]' -> individual interface names."""
    ports = []
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(.*/)\[?(\d+)(?:-(\d+))?\]?$", part)
        if not m:
            ports.append(part)
            continue
        prefix, start, end = m.group(1), int(m.group(2)), m.group(3)
        if end is None:
            ports.append(f"{prefix}{start}")
        else:
            ports.extend(f"{prefix}{i}" for i in range(start, int(end) + 1))
    return ports


def port_map(port_config):
    """Port -> entry. Mist applies port_config keys in sorted order, last wins."""
    out = {}
    for key in sorted((port_config or {}).keys()):
        for port in expand_ports(key):
            out[port] = port_config[key] or {}
    return out


PORT_RE = re.compile(r"^([a-z]+)-(\d+)/(\d+)/(\d+)$")


def port_sort_key(port):
    m = PORT_RE.match(port)
    if not m:
        return (9, 0, 0, port, 0)
    return (int(m.group(2)), int(m.group(3)), 0, m.group(1), int(m.group(4)))


def compress_ports(ports):
    """['ge-0/0/1','ge-0/0/2','ge-0/0/3','ge-0/0/7'] -> 'ge-0/0/1-3, ge-0/0/7'"""
    groups = []
    for port in sorted(set(ports), key=port_sort_key):
        m = PORT_RE.match(port)
        if m and groups and groups[-1][0] == m.group(1) + "-" + m.group(2) + "/" + m.group(3) + "/" \
                and groups[-1][2] == int(m.group(4)) - 1:
            groups[-1][2] = int(m.group(4))
        elif m:
            groups.append([m.group(1) + "-" + m.group(2) + "/" + m.group(3) + "/", int(m.group(4)), int(m.group(4))])
        else:
            groups.append([port, None, None])
    out = []
    for prefix, a, b in groups:
        if a is None:
            out.append(prefix)
        elif a == b:
            out.append(f"{prefix}{a}")
        else:
            out.append(f"{prefix}{a}-{b}")
    return ", ".join(out)


PORT_COMPARE_SKIP = {"no_local_overwrite", "critical"}


# --------------------------------------------------------------------------
# Findings
# --------------------------------------------------------------------------

SEV_ORDER = {"High": 0, "Medium": 1, "Low": 2, "Info": 3}

CHECKS = {
    # code: (default severity, level, description)
    "NO_TEMPLATE": ("High", "Site", "Site has switches but no switch template assigned"),
    "TEMPLATE_MISSING": ("High", "Site", "Site points at a switch template that no longer exists"),
    "TEMPLATE_UNEXPECTED": ("Medium", "Site", "Site uses a different template from [checks] expected_template"),
    "SITE_CLI": ("High", "Site", "CLI commands added at site level (bypass the template)"),
    "SITE_RULES_REPLACED": ("Medium", "Site", "Site has its own switch rules, replacing the template's"),
    "SITE_ITEM_CHANGED": ("Medium", "Site", "Site changes a network / port profile / item defined in the template"),
    "SITE_ITEM_COPY": ("Low", "Site", "Site holds an identical copy of a template item (no effect today, but later template changes won't reach this site)"),
    "SITE_ITEM_ADDED": ("Low", "Site", "Site adds a network / port profile / item that isn't in the template"),
    "SITE_SETTING_CHANGED": ("Medium", "Site", "Site changes a template setting (RADIUS, NTP, DNS, SNMP, management ...)"),
    "SITE_FABRIC": ("Info", "Site", "Site change made by Campus Fabric (EVPN): VRFs, IRB subnets/gateways, DHCP relay"),
    "UNDEFINED_VAR": ("High", "Site", "{{variable}} used in the switch config but not defined at the site or switch"),
    "UNDEFINED_VAR_UNUSED": ("Low", "Site", "{{variable}} not defined, but only used by networks no port profile, "
                             "port or interface refers to (the VLAN is just left out)"),
    "SWITCH_UNMANAGED": ("High", "Switch", "Mist config management is off on this switch - the template isn't applied"),
    "SWITCH_CONFIG_FAILED": ("High", "Switch", "The last config push to the switch didn't succeed"),
    "SWITCH_CLI": ("High", "Switch", "CLI commands added on the switch (bypass the template)"),
    "SWITCH_PORT_UNDEFINED": ("High", "Switch", "Port set to a port profile that isn't defined anywhere"),
    "SWITCH_NO_RULE": ("Medium", "Switch", "No template switch rule matches this switch, so template port config doesn't apply"),
    "SWITCH_PORT_PROFILE": ("Medium", "Switch", "Port profile on a port overridden on the switch"),
    "SWITCH_PORT_ADDED": ("Low", "Switch", "Port configured on the switch that the template rule doesn't configure"),
    "SWITCH_LOCAL_PORT": ("Medium", "Switch", "Local port config (per-port settings made on the switch)"),
    "SWITCH_ITEM_CHANGED": ("Medium", "Switch", "Switch changes a network / port profile defined in the template or site"),
    "SWITCH_SETTING_CHANGED": ("Medium", "Switch", "Switch changes a template/site setting (RADIUS, management, NAC ...)"),
    "SWITCH_OTHER": ("Medium", "Switch", "Other switch-level setting not covered by the template"),
    "SWITCH_PORT_SETTING": ("Low", "Switch", "Port keeps the template profile, but other port settings are changed (LAG, description ...)"),
    "SWITCH_ITEM_ADDED": ("Low", "Switch", "Switch adds a network / port profile that isn't in the template or site"),
    "SWITCH_ITEM_COPY": ("Low", "Switch", "Switch holds an identical copy of a template/site item"),
    "SWITCH_PORT_COPY": ("Info", "Switch", "Port set on the switch exactly as the template already sets it (redundant)"),
    "SWITCH_EXPECTED": ("Info", "Switch", "Per-switch setting that is expected (management IP, Virtual Chassis ...)"),
    "SWITCH_FABRIC": ("Info", "Switch", "Switch setting made by Campus Fabric (EVPN)"),
    "SWITCH_DISCONNECTED": ("Info", "Switch", "Switch is disconnected - config shown is what Mist would push"),
}

SEVERITY = {}
for code, (sev, _, _) in CHECKS.items():
    value = config.get("severity", code, fallback=sev).strip().capitalize()
    SEVERITY[code] = value if value in SEV_ORDER else sev

findings = []


def add(code, site, switch, area, item, change, before, after, meaning):
    findings.append({
        "severity": SEVERITY[code], "code": code, "level": CHECKS[code][1],
        "site": site.get("name", ""), "switch": switch.get("name", "") if switch else "",
        "area": AREAS.get(area, area), "item": item, "change": change,
        "before": before, "after": after, "meaning": meaning,
    })


def describe_diff(before, after, ctx, union=True):
    """List of 'Label: before -> after' strings between two normalised dicts.
    union=False compares only the paths set in 'after'."""
    fb = flatten(before) if isinstance(before, dict) else {"value": before}
    fa = flatten(after) if isinstance(after, dict) else {"value": after}
    paths = sorted(set(fb) | set(fa)) if union else sorted(fa)
    out = []
    for p in paths:
        b, a = fb.get(p), fa.get(p)
        if b == a:
            continue
        field = p.split(".")[-1]
        lb = label(p)
        if b is None:
            out.append(f"{lb} added: {ctx.value(field, a)}")
        elif a is None:
            out.append(f"{lb} removed (was {ctx.value(field, b)})")
        else:
            out.append(f"{lb}: {ctx.value(field, b)} -> {ctx.value(field, a)}")
    return out


def only_l3_additions(before, after):
    """True when 'after' only adds subnet/gateway fields to 'before' (Campus Fabric IRBs)."""
    fb, fa = flatten(before or {}), flatten(after or {})
    l3 = {"subnet", "gateway", "subnet6", "gateway6"}
    for p in set(fb) | set(fa):
        if fb.get(p) != fa.get(p) and not (p in l3 and p not in fb):
            return False
    return True


# --------------------------------------------------------------------------
# Site-level comparison: site setting vs template
# --------------------------------------------------------------------------

def compare_site(site, setting, template, ctx, is_fabric, switch_keys):
    counts = {"changed": 0, "added": 0, "copy": 0, "settings": 0, "fabric": 0, "cli": 0}
    sections = dict(setting)
    # site setting "switch" holds dhcpd_config etc.; treat its contents as top-level sections
    for k, v in (setting.get("switch") or {}).items():
        sections.setdefault(k, v)
    for key in sorted(sections):
        if key in META_KEYS or key == "switch" or key not in switch_keys:
            continue
        site_val = norm(sections.get(key))
        if site_val in EMPTY:
            continue
        tmpl_val = norm(template.get(key))
        if key in CLI_KEYS:
            lines = [l for l in (sections.get(key) or []) if str(l).strip()]
            if lines:
                counts["cli"] += 1
                add("SITE_CLI", site, None, key, f"{len(lines)} line(s)", "Added at site",
                    "\n".join(str(l) for l in (template.get(key) or [])) or "(none)", "\n".join(lines),
                    f"{len(lines)} Junos CLI line(s) added at site level. These aren't checked by Mist's "
                    f"config model, so they can silently conflict with the template.")
            continue
        if key == "vars":
            continue  # site variables are expected per site; checked separately for undefined vars
        if key == "switch_matching":
            site_rules = [r.get("name") or "(unnamed)" for r in site_val.get("rules") or []]
            tmpl_rules = [r.get("name") or "(unnamed)" for r in (tmpl_val or {}).get("rules") or []]
            if site_val.get("rules") and site_val != tmpl_val:
                counts["changed"] += 1
                add("SITE_RULES_REPLACED", site, None, key, "Switch rules", "Replaced at site",
                    ", ".join(tmpl_rules) or "(none)", ", ".join(site_rules),
                    "The site has its own list of switch rules, so any change to the template's rules "
                    "(port config per switch role/model) no longer reaches this site.")
            continue
        if key in NAMED_SECTIONS and isinstance(site_val, dict):
            tmpl_items = tmpl_val if isinstance(tmpl_val, dict) else {}
            for item in sorted(site_val):
                s_item = site_val[item]
                if item not in tmpl_items:
                    if is_fabric and FABRIC_AWARE and (key in FABRIC_SITE_SECTIONS or
                                                       (key == "networks" and "-wan-" in item)):
                        counts["fabric"] += 1
                        add("SITE_FABRIC", site, None, key, item, "Added (Campus Fabric)", "(not in template)",
                            describe_item(key, item, s_item, ctx), "Created by Campus Fabric for this site.")
                        continue
                    counts["added"] += 1
                    add("SITE_ITEM_ADDED", site, None, key, item, "Added at site", "(not in template)",
                        describe_item(key, item, s_item, ctx),
                        f"{AREAS.get(key, key)[:-1] if AREAS.get(key, key).endswith('s') else AREAS.get(key, key)} "
                        f"'{item}' only exists at this site.")
                    continue
                t_item = tmpl_items[item]
                if s_item == t_item and is_fabric and FABRIC_AWARE and key == "networks":
                    counts["fabric"] += 1
                    add("SITE_FABRIC", site, None, key, item, "Copied to site (Campus Fabric)",
                        describe_item(key, item, t_item, ctx), "(same)",
                        "Campus Fabric keeps the fabric's networks in the site settings. Identical to the template.")
                    continue
                if s_item == t_item:
                    counts["copy"] += 1
                    add("SITE_ITEM_COPY", site, None, key, item, "Copied to site (identical)",
                        describe_item(key, item, t_item, ctx), "(same)",
                        "The site has its own copy of this item. It matches the template today, but if the "
                        "template is changed later this site keeps the old version.")
                    continue
                diffs = describe_diff(t_item, s_item, ctx)
                if is_fabric and FABRIC_AWARE and key == "networks" and only_l3_additions(t_item, s_item):
                    counts["fabric"] += 1
                    add("SITE_FABRIC", site, None, key, item, "IRB subnet/gateway added (Campus Fabric)",
                        describe_item(key, item, t_item, ctx), "; ".join(diffs),
                        "Campus Fabric adds the L3 subnet/gateway to the network. VLAN is unchanged.")
                    continue
                counts["changed"] += 1
                add("SITE_ITEM_CHANGED", site, None, key, item, "Changed at site",
                    describe_item(key, item, t_item, ctx), describe_item(key, item, s_item, ctx),
                    "; ".join(diffs))
            continue
        # plain settings (switch_mgmt, radius_config, ntp_servers, ...): compare what the site sets
        if isinstance(site_val, dict):
            diffs = describe_diff(tmpl_val if isinstance(tmpl_val, dict) else {}, site_val, ctx, union=False)
        else:
            diffs = [] if site_val == tmpl_val else [f"{short(tmpl_val)} -> {short(site_val)}"]
        if diffs:
            counts["settings"] += 1
            add("SITE_SETTING_CHANGED", site, None, key, AREAS.get(key, key), "Changed at site",
                short(template.get(key), 300), short(sections.get(key), 300), "; ".join(diffs))
    return counts


def describe_item(section, name, item, ctx):
    if section == "networks":
        vid = render_vars(str((item or {}).get("vlan_id", "")), ctx.vars)
        extra = []
        if item.get("subnet"):
            extra.append("subnet " + str(item["subnet"]))
        if item.get("gateway"):
            extra.append("gw " + str(item["gateway"]))
        if item.get("isolation"):
            extra.append("isolated")
        return (f"VLAN {vid}" if vid else "no VLAN ID") + (" (" + ", ".join(extra) + ")" if extra else "")
    if section == "other_ip_configs" and isinstance(item, dict):
        if item.get("type") == "dhcp":
            return f"IRB on {ctx.net(name)}: DHCP"
        return f"IRB on {ctx.net(name)}: {item.get('ip', '')}{item.get('netmask', '')}"
    if section == "port_usages":
        saved = ctx.usages.get(name)
        ctx.usages[name] = item
        text = ctx.usage(name)
        if saved is None:
            del ctx.usages[name]
        else:
            ctx.usages[name] = saved
        return text
    if section == "dhcpd_config" and isinstance(item, dict):
        return f"{item.get('type', '')} -> {short(item.get('servers'))}"
    return short(item, 200)


# --------------------------------------------------------------------------
# Switch-level comparison
# --------------------------------------------------------------------------

def compare_switch(site, dev, eff, rules, ctx, status, switch_keys):
    """eff: effective (template + site) normalised sections. Returns per-switch info."""
    info = {"overrides": 0, "areas": set(), "rule": "", "port_rows": []}
    is_fabric = bool(dev.get("evpn_config") or dev.get("evpntopo_id") or status.get("evpntopo_id"))
    info["fabric"] = is_fabric
    # describe values with this switch's own networks / profiles / variables included
    ctx = Ctx(dict(ctx.networks, **(dev.get("networks") or {})),
              dict(ctx.usages, **(dev.get("port_usages") or {})),
              dict(ctx.vars, **(dev.get("vars") or {})))

    if dev.get("disable_auto_config"):
        add("SWITCH_UNMANAGED", site, dev, "switch_mgmt", "Configuration management", "Turned off", "Managed by Mist",
            "Monitor only", "Mist doesn't push any config to this switch, so the template and site settings "
                            "don't apply. Re-enable in the switch page (Switch Configuration > Configuration Management).")
    cfg_status = status.get("last_config_status")
    if cfg_status and cfg_status != "success":
        add("SWITCH_CONFIG_FAILED", site, dev, "switch_mgmt", "Last config push", cfg_status, "success", cfg_status,
            "The switch may not be running the config this report describes. Check Switch Insights / config events.")
    if status.get("connected") is False:
        add("SWITCH_DISCONNECTED", site, dev, "switch_mgmt", "Connection", "Disconnected", "", "",
            "Disconnected - Mist will push the config when it reconnects.")

    # ---- which template rule applies ----
    rule = find_rule(rules, dev) if rules else None
    info["rule"] = (rule.get("name") or "(unnamed rule)") if rule else ""
    tmpl_ports = port_map((rule or {}).get("port_config"))
    if rules and rule is None:
        add("SWITCH_NO_RULE", site, dev, "switch_matching", "Switch rule", "No rule matches",
            ", ".join(r.get("name") or "?" for r in rules),
            f"role '{dev.get('role') or ''}', model {dev.get('model', '')}",
            "None of the template's switch rules match this switch's role/name/model, so it gets no template "
            "port config - every port is on 'default' unless set on the switch. Set the switch role, or add a rule.")
        info["overrides"] += 1
        info["areas"].add("Switch rules")

    # ---- per-port overrides ----
    dev_ports = port_map(dev.get("port_config"))
    groups = {}
    for port, entry in dev_ports.items():
        t_entry = tmpl_ports.get(port)
        new_usage = entry.get("usage") or ""
        new_dyn = entry.get("dynamic_usage") or ""
        if new_usage and new_usage not in ctx.usages and new_usage not in SYSTEM_USAGES \
                and new_usage not in (dev.get("port_usages") or {}):
            code = "SWITCH_PORT_UNDEFINED"
        elif is_fabric and FABRIC_AWARE and new_usage in ("evpn_uplink", "evpn_downlink"):
            code = "SWITCH_FABRIC"
        elif t_entry is None:
            code = "SWITCH_PORT_ADDED"
        elif (t_entry.get("usage") or "") != new_usage or (t_entry.get("dynamic_usage") or "") != new_dyn:
            code = "SWITCH_PORT_PROFILE"
        else:
            nt = {k: v for k, v in norm(t_entry).items() if k not in PORT_COMPARE_SKIP}
            nd = {k: v for k, v in norm(entry).items() if k not in PORT_COMPARE_SKIP}
            if nt == nd:
                code = "SWITCH_PORT_COPY"
            else:
                code = "SWITCH_PORT_SETTING"
        detail = ""
        if code == "SWITCH_PORT_SETTING":
            nt = {k: v for k, v in norm(t_entry).items() if k not in PORT_COMPARE_SKIP}
            nd = {k: v for k, v in norm(entry).items() if k not in PORT_COMPARE_SKIP}
            diffs = describe_diff(nt, nd, ctx)
            detail = "; ".join(diffs)
            if TREAT_DESCRIPTION_AS_INFO and all(d.startswith("Description") for d in diffs):
                code = "SWITCH_PORT_COPY"
        t_desc = ctx.usage(t_entry.get("usage")) if t_entry else "(not set by template - 'default')"
        if t_entry and t_entry.get("dynamic_usage"):
            t_desc += f" + dynamic '{t_entry['dynamic_usage']}'"
        n_desc = ctx.usage(new_usage)
        if new_dyn:
            n_desc += f" + dynamic '{new_dyn}'"
        key = (code, t_desc, n_desc, detail)
        groups.setdefault(key, []).append(port)

    rule_name = info["rule"] or "(no rule)"
    for (code, t_desc, n_desc, detail), ports in sorted(groups.items(), key=lambda kv: (SEV_ORDER[SEVERITY[kv[0][0]]], port_sort_key(sorted(kv[1], key=port_sort_key)[0]))):
        port_text = compress_ports(ports)
        if code == "SWITCH_PORT_PROFILE":
            meaning = f"{len(ports)} port(s): template rule '{rule_name}' gives {t_desc}; this switch overrides it to {n_desc}."
        elif code == "SWITCH_PORT_ADDED":
            meaning = f"{len(ports)} port(s) not configured by template rule '{rule_name}' (so 'default'); set on the switch to {n_desc}."
        elif code == "SWITCH_PORT_UNDEFINED":
            meaning = f"{len(ports)} port(s) set to {n_desc}. Mist leaves these ports out of the switch config."
        elif code == "SWITCH_PORT_SETTING":
            meaning = f"{len(ports)} port(s) keep {n_desc} but: {detail}"
        elif code == "SWITCH_FABRIC":
            meaning = f"{len(ports)} fabric link port(s) set by Campus Fabric to {n_desc}."
        else:
            meaning = f"{len(ports)} port(s) set on the switch exactly as template rule '{rule_name}' already sets them."
        change = "Fabric link" if code == "SWITCH_FABRIC" else CHECKS[code][2].split(" (")[0]
        add(code, site, dev, "port_config", port_text, change, t_desc, n_desc, meaning)
        info["port_rows"].append({
            "site": site.get("name", ""), "switch": dev.get("name", ""), "ports": port_text, "count": len(ports),
            "rule": rule_name, "template": t_desc, "switch_value": n_desc,
            "change": detail or CHECKS[code][2], "severity": SEVERITY[code],
        })
        if SEVERITY[code] != "Info":
            info["overrides"] += 1
            info["areas"].add("Port configuration")

    # ---- all other switch-level settings ----
    for key in sorted(dev):
        if key in META_KEYS or key == "port_config":
            continue
        raw = dev.get(key)
        val = norm(raw)
        if val in EMPTY:
            continue
        if key in EXPECTED_SWITCH_KEYS or (key in PER_SWITCH_HW_KEYS and not eff.get(key)):
            if key in ("ip_config", "oob_ip_config", "virtual_chassis") or key in PER_SWITCH_HW_KEYS:
                add("SWITCH_EXPECTED", site, dev, key, AREAS.get(key, key), "Set on switch", "", short(raw, 200),
                    describe_expected(key, raw))
            continue
        if key in CLI_KEYS:
            lines = [l for l in (raw or []) if str(l).strip()]
            if lines:
                add("SWITCH_CLI", site, dev, key, f"{len(lines)} line(s)", "Added on switch", "(none)", "\n".join(lines),
                    f"{len(lines)} Junos CLI line(s) added on this switch. They bypass the template and can "
                    f"conflict with it." + (" (Common on Campus Fabric switches, e.g. loopbacks/routing.)"
                                            if is_fabric else ""))
                info["overrides"] += 1
                info["areas"].add(AREAS[key])
            continue
        if is_fabric and FABRIC_AWARE and key in FABRIC_SWITCH_KEYS:
            add("SWITCH_FABRIC", site, dev, key, AREAS.get(key, key), "Set by Campus Fabric", "", short(raw, 200),
                "Generated by the Campus Fabric (EVPN) topology for this switch.")
            continue
        if key == "local_port_config":
            for port_spec, entry in raw.items():
                add("SWITCH_LOCAL_PORT", site, dev, key, port_spec, "Local port setting", "", short(entry, 200),
                    "Per-port setting made locally on the switch page: " + "; ".join(describe_diff({}, norm(entry), ctx)))
            info["overrides"] += 1
            info["areas"].add(AREAS[key])
            continue
        if key == "vars":
            continue  # per-switch variables are expected; undefined ones checked separately
        if key in NAMED_SECTIONS and isinstance(val, dict):
            base = eff.get(key) or {}
            for item in sorted(val):
                d_item = val[item]
                if item not in base:
                    add("SWITCH_ITEM_ADDED", site, dev, key, item, "Added on switch", "(not in template or site)",
                        describe_item(key, item, d_item, ctx), f"'{item}' only exists on this switch.")
                elif base[item] == d_item:
                    add("SWITCH_ITEM_COPY", site, dev, key, item, "Copied to switch (identical)",
                        describe_item(key, item, base[item], ctx), "(same)",
                        "Identical to the template/site today, but later template changes won't reach this switch.")
                else:
                    add("SWITCH_ITEM_CHANGED", site, dev, key, item, "Changed on switch",
                        describe_item(key, item, base[item], ctx), describe_item(key, item, d_item, ctx),
                        "; ".join(describe_diff(base[item], d_item, ctx)))
                info["overrides"] += 1 if SEVERITY["SWITCH_ITEM_ADDED"] != "Info" else 0
                info["areas"].add(AREAS.get(key, key))
            continue
        if key in switch_keys or key in AREAS:
            base = eff.get(key)
            if isinstance(val, dict):
                diffs = describe_diff(base if isinstance(base, dict) else {}, val, ctx, union=False)
            else:
                diffs = [] if val == base else [f"{short(base)} -> {short(val)}"]
            if diffs:
                add("SWITCH_SETTING_CHANGED", site, dev, key, AREAS.get(key, key), "Changed on switch",
                    short(base, 200), short(raw, 200), "; ".join(diffs))
                info["overrides"] += 1
                info["areas"].add(AREAS.get(key, key))
            continue
        add("SWITCH_OTHER", site, dev, key, key, "Set on switch", "", short(raw, 200),
            f"Switch-level setting '{key}' (not part of the template).")
        info["overrides"] += 1
        info["areas"].add(key)
    return info


def unused_networks(effective_raw, devices):
    """Networks (template/site) whose name isn't referenced anywhere else: port profiles, ports,
    IRBs, DHCP, VRFs, management IP ... on the site or on any of its switches."""
    nets = set((effective_raw.get("networks") or {}).keys())
    rest = {k: v for k, v in effective_raw.items() if k != "networks"}
    text = json.dumps(rest) + json.dumps([{k: v for k, v in d.items() if k != "networks"} for d in devices])
    return {n for n in nets if json.dumps(n) not in text}


def var_only_in_networks(var, effective_raw, unused_nets):
    """If {{var}} appears only inside unused networks, return those network names, else None."""
    pat = re.compile(r"\{\{\s*" + re.escape(var) + r"\s*\}\}")
    rest = {k: v for k, v in effective_raw.items() if k != "networks"}
    if pat.search(json.dumps(rest)):
        return None
    hits = [n for n, cfg in (effective_raw.get("networks") or {}).items() if pat.search(json.dumps(cfg))]
    if hits and all(n in unused_nets for n in hits):
        return sorted(hits)
    return None


def all_network_profiles(effective_raw, devices):
    names = set()
    for usages in [effective_raw.get("port_usages")] + [d.get("port_usages") for d in devices]:
        for name, u in (usages or {}).items():
            if isinstance(u, dict) and u.get("all_networks"):
                names.add(name)
    return sorted(names)


def describe_expected(key, raw):
    if key == "ip_config" and isinstance(raw, dict):
        if raw.get("type") == "static":
            return f"Static management IP {raw.get('ip', '')}/{raw.get('netmask', '')} gw {raw.get('gateway', '')}" \
                   + (f" on network {raw['network']}" if raw.get("network") else "")
        return "Management IP by DHCP" + (f" on network {raw['network']}" if raw.get("network") else "")
    if key == "virtual_chassis" and isinstance(raw, dict):
        members = raw.get("members") or []
        return f"Virtual Chassis with {len(members)} member(s)" if members else "Virtual Chassis settings"
    if key == "optic_port_config" and isinstance(raw, dict):
        parts = []
        for ports, cfg in raw.items():
            cfg = cfg or {}
            bits = [f"speed {cfg['speed']}"] if cfg.get("speed") else []
            bits += ["channelized"] if cfg.get("channelized") else []
            parts.append(f"{ports}: {', '.join(bits) or 'set'}")
        return "Optic port settings - " + "; ".join(parts)
    if key == "oob_ip_config" and isinstance(raw, dict):
        return "Out-of-band management " + (raw.get("type") or "") + " " + (raw.get("ip") or "")
    return ""


# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SEV_FILL = {"High": PatternFill("solid", fgColor="F8CBAD"), "Medium": PatternFill("solid", fgColor="FFE699"),
            "Low": PatternFill("solid", fgColor="DDEBF7"), "Info": PatternFill("solid", fgColor="EDEDED")}
STATUS_FILL = {"Non-compliant": SEV_FILL["High"], "Overridden": SEV_FILL["Medium"],
               "Minor differences": SEV_FILL["Low"], "Compliant": PatternFill("solid", fgColor="C6EFCE")}


def status_for(severities):
    sev = [s for s in severities if s != "Info"]
    if "High" in sev:
        return "Non-compliant"
    if "Medium" in sev:
        return "Overridden"
    if "Low" in sev:
        return "Minor differences"
    return "Compliant"


def write_table(ws, headers, rows, widths=None, fill_col=None, fill_map=None, start_row=1):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(vertical="top", wrap_text=True)
    for r, row in enumerate(rows, start_row + 1):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment = Alignment(vertical="top", wrap_text=isinstance(v, str) and len(v) > 40)
        if fill_col is not None and fill_map:
            f = fill_map.get(row[fill_col])
            if f:
                ws.cell(row=r, column=fill_col + 1).fill = f
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    if rows:
        ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(headers))}{start_row + len(rows)}"
    for c, h in enumerate(headers, 1):
        if widths and c <= len(widths) and widths[c - 1]:
            w = widths[c - 1]
        else:
            longest = max([len(str(h))] + [len(str(r[c - 1]).split("\n")[0]) for r in rows[:500]])
            w = min(max(10, longest + 2), 60)
        ws.column_dimensions[get_column_letter(c)].width = w


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    started = datetime.datetime.now(datetime.timezone.utc)
    print(f"Mist Switch Config Compliance v{VERSION} (read-only)")
    print(f"Settings: {INI_FILE}")
    print("")

    usage_start = api_usage()
    print(f"API calls left for this token this hour: {usage_start['left']:,} of {usage_start['limit']:,}")

    org = api_get(f"/orgs/{ORG_ID}")
    org_name = org.get("name", ORG_ID)
    print(f"Org: {org_name}")

    sites = api_get_all(f"/orgs/{ORG_ID}/sites")
    templates = api_get_all(f"/orgs/{ORG_ID}/networktemplates")
    inventory = api_get_all(f"/orgs/{ORG_ID}/inventory", {"type": "switch"})
    search = api_search_all(f"/orgs/{ORG_ID}/devices/search", {"type": "switch"})
    tmpl_by_id = {t["id"]: t for t in templates}
    status_by_mac = {}
    for s in search:
        status_by_mac[s.get("mac")] = s
    for d in inventory:
        status_by_mac.setdefault(d.get("mac"), {})["connected"] = d.get("connected")

    # every setting key a switch template can hold, plus known extras
    switch_keys = set()
    for t in templates:
        switch_keys.update(t.keys())
    switch_keys |= set(AREAS) | {"dhcpd_config", "acl_tags", "stp_config"}
    switch_keys -= META_KEYS

    switches_per_site = {}
    unassigned = 0
    for d in inventory:
        if d.get("site_id"):
            switches_per_site[d["site_id"]] = switches_per_site.get(d["site_id"], 0) + 1
        else:
            unassigned += 1

    sites = sorted(sites, key=lambda s: s.get("name", "").lower())
    if SITE_NAME_FILTER:
        sites = [s for s in sites if SITE_NAME_FILTER.lower() in s.get("name", "").lower()]
    to_check = [s for s in sites if switches_per_site.get(s["id"]) or
                (INCLUDE_SITES_WITHOUT_SWITCHES and s.get("networktemplate_id"))]

    print(f"Sites: {len(sites)} in scope, {len(to_check)} to check | switch templates: {len(templates)} | "
          f"switches: {len(inventory)} ({unassigned} not assigned to a site)")

    estimate = 2 * len(to_check) + 2
    print(f"Estimated API calls for the per-site checks: {estimate:,}")
    usage_now = usage_start["left"] - (api_calls - 1)
    if estimate + KEEP_CALLS_IN_RESERVE > usage_now:
        print("")
        print(f"STOPPED: about {estimate:,} calls are needed but only ~{usage_now:,} are left this hour "
              f"(keeping {KEEP_CALLS_IN_RESERVE} in reserve, [run] keep_calls_in_reserve).")
        print("Wait for the hourly counter to reset, or narrow [run] site_name_filter. No report written.")
        sys.exit(1)
    print("")

    site_rows, switch_rows, port_rows = [], [], []
    for idx, site in enumerate(to_check, 1):
        sid = site["id"]
        sname = site.get("name", "")
        before = len(findings)
        tid = site.get("networktemplate_id")
        template = tmpl_by_id.get(tid) if tid else None
        tname = template.get("name") if template else ("(missing template)" if tid else "(none)")

        setting = api_get(f"/sites/{sid}/setting")
        devices = api_get_all(f"/sites/{sid}/devices", {"type": "switch"}) if switches_per_site.get(sid) else []

        if not tid and devices:
            add("NO_TEMPLATE", site, None, "switch_matching", "Switch template", "None assigned", "", "(none)",
                "The site has switches but no switch template, so all switch config is site- or switch-level.")
        elif tid and not template:
            add("TEMPLATE_MISSING", site, None, "switch_matching", "Switch template", "Missing", tid, "",
                "The site refers to a template ID that no longer exists in the org.")
        elif template and EXPECTED_TEMPLATE and template.get("name") != EXPECTED_TEMPLATE:
            add("TEMPLATE_UNEXPECTED", site, None, "switch_matching", "Switch template", "Different template",
                EXPECTED_TEMPLATE, template.get("name"), "This site doesn't use the expected standard template.")
        template = template or {}

        is_fabric = any(d.get("evpn_config") or d.get("evpntopo_id") for d in devices)

        # effective (template + site) sections, normalised
        eff = {}
        for key in switch_keys | set((setting.get("switch") or {}).keys()):
            t_val = norm(template.get(key))
            s_val = norm(setting.get(key) if key in setting else (setting.get("switch") or {}).get(key))
            if key in NAMED_SECTIONS:
                merged = dict(t_val) if isinstance(t_val, dict) else {}
                if isinstance(s_val, dict):
                    merged.update(s_val)
                eff[key] = merged
            elif isinstance(t_val, dict) and isinstance(s_val, dict):
                merged = dict(t_val)
                merged.update(s_val)
                eff[key] = merged
            else:
                eff[key] = s_val if s_val not in EMPTY else t_val
        var_map = {}
        for k, v in (setting.get("vars") or {}).items():
            var_map[k] = v
        raw_networks = dict(template.get("networks") or {})
        raw_networks.update(setting.get("networks") or {})
        raw_usages = dict(template.get("port_usages") or {})
        raw_usages.update(setting.get("port_usages") or {})
        ctx = Ctx(raw_networks, raw_usages, var_map)

        counts = compare_site(site, setting, template, ctx, is_fabric, switch_keys)

        sm = setting.get("switch_matching") if (setting.get("switch_matching") or {}).get("rules") \
            else template.get("switch_matching")
        sm = sm or {}
        rules = (sm.get("rules") or []) if sm.get("enable", True) else []

        # undefined variables in the effective config (template items the site replaced don't count)
        effective_raw = {}
        for key in switch_keys:
            t_val, s_val = template.get(key), setting.get(key)
            if key in NAMED_SECTIONS and isinstance(t_val, dict) and isinstance(s_val, dict):
                effective_raw[key] = dict(t_val, **s_val)
            elif s_val not in EMPTY and s_val is not None:
                effective_raw[key] = s_val
            elif t_val is not None:
                effective_raw[key] = t_val
        effective_raw.pop("vars", None)
        effective_raw.pop("switch_mgmt", None)  # banners / passwords, not variables
        site_used = set(VAR_RE.findall(json.dumps(effective_raw)))
        undefined = {}
        for v in site_used:
            if v in var_map or v in IGNORE_VARS:
                continue
            if devices and all(v in (d.get("vars") or {}) for d in devices):
                continue  # every switch defines it itself
            undefined.setdefault(v, set()).add("template/site")
        for d in devices:
            dvars = d.get("vars") or {}
            dev_raw = {k: d.get(k) for k in d if (k in switch_keys or k == "port_config") and k != "vars"}
            for v in VAR_RE.findall(json.dumps(dev_raw)):
                if v not in var_map and v not in dvars and v not in IGNORE_VARS:
                    undefined.setdefault(v, set()).add("switch " + d.get("name", ""))
        unused_nets = unused_networks(effective_raw, devices)
        for v in sorted(undefined):
            only_in = var_only_in_networks(v, effective_raw, unused_nets) \
                if undefined[v] == {"template/site"} else None
            if only_in:
                trunks = all_network_profiles(effective_raw, devices)
                add("UNDEFINED_VAR_UNUSED", site, None, "vars", "{{" + v + "}}", "Not defined",
                    "used only in network(s) " + ", ".join(only_in), "(no value)",
                    "Mist leaves the network(s) out of the switch config. No port profile, port or interface "
                    "refers to them by name, so nothing is broken today"
                    + (f" - but 'all networks' trunk profile(s) ({', '.join(trunks)}) won't carry them" if trunks else "")
                    + ". Define the variable under Site > Settings > Site Variables, or remove the unused network "
                    "from the template.")
                continue
            add("UNDEFINED_VAR", site, None, "vars", "{{" + v + "}}", "Not defined",
                "used in " + ", ".join(sorted(undefined[v])), "(no value)",
                "Mist leaves out config that uses an undefined variable (e.g. the VLAN disappears from "
                "the switch). Define it under Site > Settings > Site Variables.")

        site_findings_end = len(findings)
        site_sev = [f["severity"] for f in findings[before:site_findings_end]]

        sw_statuses = []
        for dev in sorted(devices, key=lambda d: d.get("name") or ""):
            st = status_by_mac.get(dev.get("mac"), {})
            f_before = len(findings)
            sinfo = compare_switch(site, dev, eff, rules, ctx, st, switch_keys)
            sev = [f["severity"] for f in findings[f_before:]]
            sstat = status_for(sev)
            if dev.get("disable_auto_config"):
                sstat = "Non-compliant"
            sw_statuses.append(sstat)
            port_rows.extend(sinfo["port_rows"])
            nport = sum(r["count"] for r in sinfo["port_rows"] if r["severity"] != "Info")
            switch_rows.append([
                sname, dev.get("name") or dev.get("mac"), dev.get("model", ""), dev.get("role") or "",
                st.get("version", ""), "Connected" if st.get("connected") else "Disconnected",
                "No" if dev.get("disable_auto_config") else "Yes", st.get("last_config_status", ""),
                sinfo["rule"] or ("(no rule matches)" if rules else "(template has no rules)"),
                "Yes" if sinfo["fabric"] else "", sstat, sum(1 for s in sev if s == "High"),
                sum(1 for s in sev if s == "Medium"), sum(1 for s in sev if s == "Low"), nport,
                ", ".join(sorted(sinfo["areas"])),
            ])

        site_status = status_for(site_sev + [{"Non-compliant": "High", "Overridden": "Medium",
                                               "Minor differences": "Low"}.get(s, "Info") for s in sw_statuses])
        compliant_sw = sum(1 for s in sw_statuses if s == "Compliant")
        verdict = build_verdict(counts, sw_statuses, findings[before:], tname)
        site_rows.append([
            sname, tname, len(devices), compliant_sw, len(devices) - compliant_sw,
            counts["changed"], counts["added"], counts["copy"], counts["settings"], counts["cli"],
            "Yes" if is_fabric else "", site_status, verdict,
        ])
        print(f"[{idx}/{len(to_check)}] {sname}: {site_status} - {verdict}")

    usage_end = api_usage()
    finished = datetime.datetime.now(datetime.timezone.utc)

    # API usage: our own counter is exact; the hourly counter may also include other tools using the token
    counter_delta = usage_end["used"] - usage_start["used"]
    hour_rolled = counter_delta < 0
    print("")
    print("API usage")
    print(f"  Calls made by this run:        {api_calls:,} (including 2 usage checks)")
    print(f"  Calls left before the run:     {usage_start['left']:,} of {usage_start['limit']:,}")
    print(f"  Calls left after the run:      {usage_end['left']:,} of {usage_end['limit']:,}")
    if hour_rolled:
        print("  (The hourly counter reset during the run, so before/after can't be compared.)")
    elif counter_delta != api_calls - 1:
        print(f"  Counter moved by {counter_delta:,} - other tools may be using the same token.")

    # ---------------- write the Excel report ----------------
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Switch Config Compliance"
    ws["A1"].font = Font(bold=True, size=16)
    total_sw = len(switch_rows)
    by_status = {}
    for r in switch_rows:
        by_status[r[10]] = by_status.get(r[10], 0) + 1
    site_status_count = {}
    for r in site_rows:
        site_status_count[r[11]] = site_status_count.get(r[11], 0) + 1
    sev_count = {}
    for f in findings:
        sev_count[f["severity"]] = sev_count.get(f["severity"], 0) + 1
    info = [
        ("Org", org_name), ("Org ID", ORG_ID), ("API host", API_HOST),
        ("Site filter", SITE_NAME_FILTER or "(all sites)"),
        ("Run (UTC)", started.strftime("%Y-%m-%d %H:%M") + f"  ({int((finished - started).total_seconds())}s)"),
        ("Script version", VERSION), ("", ""),
        ("Sites checked", len(site_rows)),
        *[("  Sites " + k, site_status_count.get(k, 0)) for k in ("Compliant", "Minor differences", "Overridden", "Non-compliant")],
        ("Switches checked", total_sw),
        *[("  Switches " + k, by_status.get(k, 0)) for k in ("Compliant", "Minor differences", "Overridden", "Non-compliant")],
        ("Switches not assigned to a site", unassigned),
        ("Findings High / Medium / Low / Info",
         f"{sev_count.get('High', 0)} / {sev_count.get('Medium', 0)} / {sev_count.get('Low', 0)} / {sev_count.get('Info', 0)}"),
        ("", ""),
        ("API calls made by this run", api_calls),
        ("API calls left before run", f"{usage_start['left']:,} of {usage_start['limit']:,} this hour"),
        ("API calls left after run", f"{usage_end['left']:,} of {usage_end['limit']:,} this hour"),
        ("Hourly counter moved by", "(counter reset during run)" if hour_rolled else counter_delta),
        ("", ""),
        ("How to read this", "Compliant = the switch/site runs the template as-is (Info items only). "
                             "Minor differences = additions or identical copies. Overridden = template values "
                             "changed at site or switch level. Non-compliant = High findings (no template, CLI "
                             "commands, config management off, undefined profiles/variables, failed config push)."),
    ]
    for i, (k, v) in enumerate(info, 3):
        ws.cell(row=i, column=1, value=k).font = Font(bold=bool(k) and not k.startswith("  "))
        c = ws.cell(row=i, column=2, value=v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if k.strip().startswith(("Sites ", "Switches ")):
            f = STATUS_FILL.get(k.strip().split(" ", 1)[1])
            if f:
                ws.cell(row=i, column=1).fill = f
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 100

    ws = wb.create_sheet("Sites")
    write_table(ws, ["Site", "Switch template", "Switches", "Compliant switches", "Switches with differences",
                     "Template items changed at site", "Items added at site", "Identical copies at site",
                     "Settings changed at site", "Site CLI", "Campus Fabric", "Status", "Summary"],
                site_rows, widths=[28, 26, 10, 12, 12, 13, 11, 11, 11, 8, 9, 18, 90], fill_col=11, fill_map=STATUS_FILL)

    ws = wb.create_sheet("Switches")
    write_table(ws, ["Site", "Switch", "Model", "Role", "Firmware", "Connection", "Mist manages config",
                     "Last config push", "Template rule", "Campus Fabric", "Status", "High", "Medium", "Low",
                     "Overridden ports", "Overridden areas"],
                switch_rows, fill_col=10, fill_map=STATUS_FILL)

    ws = wb.create_sheet("Findings")
    findings.sort(key=lambda f: (f["site"].lower(), f["switch"].lower(), SEV_ORDER[f["severity"]], f["area"]))
    write_table(ws, ["Severity", "Site", "Switch", "Level", "Area", "Item", "Change", "Template / site value",
                     "Override value", "What this means", "Check"],
                [[f["severity"], f["site"], f["switch"], f["level"], f["area"], f["item"], f["change"],
                  f["before"], f["after"], f["meaning"], f["code"]] for f in findings],
                widths=[9, 22, 22, 8, 18, 24, 22, 40, 40, 80, 22], fill_col=0, fill_map=SEV_FILL)

    ws = wb.create_sheet("Port Overrides")
    write_table(ws, ["Site", "Switch", "Ports", "Port count", "Template rule", "Template gives",
                     "Switch sets", "Difference", "Severity"],
                [[r["site"], r["switch"], r["ports"], r["count"], r["rule"], r["template"], r["switch_value"],
                  r["change"], r["severity"]] for r in port_rows],
                widths=[22, 22, 30, 8, 18, 50, 50, 50, 9], fill_col=8, fill_map=SEV_FILL)

    ws = wb.create_sheet("Templates")
    t_rows = []
    for t in sorted(templates, key=lambda t: t.get("name", "").lower()):
        users = [s.get("name") for s in sites if s.get("networktemplate_id") == t["id"]]
        cmds = [l for l in (t.get("additional_config_cmds") or []) if str(l).strip()]
        rules_t = (t.get("switch_matching") or {}).get("rules") or []
        t_rows.append([t.get("name"), len(users), ", ".join(users), len(t.get("networks") or {}),
                       len(t.get("port_usages") or {}), len(rules_t), ", ".join(r.get("name") or "?" for r in rules_t),
                       len(cmds), datetime.datetime.fromtimestamp(t.get("modified_time") or 0).strftime("%Y-%m-%d")])
    write_table(ws, ["Template", "Sites using it", "Sites", "Networks", "Port profiles", "Switch rules",
                     "Rule names", "Template CLI lines", "Last modified"], t_rows,
                widths=[28, 10, 60, 10, 10, 10, 50, 10, 12])

    ws = wb.create_sheet("Checks")
    write_table(ws, ["Check", "Level", "Severity", "Found", "What it looks for"],
                [[code, lvl, SEVERITY[code], sum(1 for f in findings if f["code"] == code), desc]
                 for code, (_, lvl, desc) in CHECKS.items()],
                widths=[24, 8, 9, 8, 110], fill_col=2, fill_map=SEV_FILL)

    os.makedirs(REPORT_FOLDER, exist_ok=True)
    safe_org = re.sub(r"[^\w.-]+", "-", org_name).strip("-")
    scope = re.sub(r"[^\w.-]+", "-", SITE_NAME_FILTER) if SITE_NAME_FILTER else "ALL-SITES"
    path = os.path.join(REPORT_FOLDER, f"switch_config_compliance_{safe_org}_{scope}_"
                                       f"{started.strftime('%Y-%m-%d_%H%M')}UTC.xlsx")
    wb.save(path)
    print("")
    print("Sites:    " + ", ".join(f"{k} {v}" for k, v in sorted(site_status_count.items())))
    print("Switches: " + ", ".join(f"{k} {v}" for k, v in sorted(by_status.items())))
    print("Report:   " + os.path.abspath(path))


def build_verdict(counts, sw_statuses, site_findings, tname):
    """One plain-English sentence per site."""
    parts = []
    if tname in ("(none)", "(missing template)"):
        parts.append("no switch template" if tname == "(none)" else "template missing")
    site_bits = []
    if counts["changed"]:
        site_bits.append(f"{counts['changed']} template item(s) changed")
    if counts["settings"]:
        site_bits.append(f"{counts['settings']} setting(s) changed")
    if counts["added"]:
        site_bits.append(f"{counts['added']} item(s) added")
    if counts["copy"]:
        site_bits.append(f"{counts['copy']} identical copy(ies)")
    if counts["cli"]:
        site_bits.append("CLI commands")
    if site_bits:
        parts.append("site: " + ", ".join(site_bits))
    elif tname not in ("(none)", "(missing template)"):
        parts.append(f"site uses '{tname}' unchanged" + (" (apart from Campus Fabric)" if counts["fabric"] else ""))
    undefined = sum(1 for f in site_findings if f["code"] == "UNDEFINED_VAR")
    if undefined:
        parts.append(f"{undefined} undefined variable(s)")
    unused = sum(1 for f in site_findings if f["code"] == "UNDEFINED_VAR_UNUSED")
    if unused:
        parts.append(f"{unused} undefined variable(s) in unused network(s)")
    n = len(sw_statuses)
    if n:
        diff = n - sw_statuses.count("Compliant")
        if diff:
            kinds = []
            port = sum(1 for f in site_findings if f["code"] in ("SWITCH_PORT_PROFILE", "SWITCH_PORT_ADDED"))
            cli = len({f["switch"] for f in site_findings if f["code"] == "SWITCH_CLI"})
            norule = len({f["switch"] for f in site_findings if f["code"] == "SWITCH_NO_RULE"})
            unmanaged = len({f["switch"] for f in site_findings if f["code"] == "SWITCH_UNMANAGED"})
            if port:
                kinds.append(f"{port} port override group(s)")
            if cli:
                kinds.append(f"CLI on {cli} switch(es)")
            if norule:
                kinds.append(f"{norule} switch(es) match no rule")
            if unmanaged:
                kinds.append(f"{unmanaged} not managed by Mist")
            parts.append(f"{diff} of {n} switch(es) differ" + (" (" + ", ".join(kinds) + ")" if kinds else ""))
        else:
            parts.append(f"all {n} switch(es) follow the template")
    return "; ".join(parts)


if __name__ == "__main__":
    main()
