# Mist Switch Config Compliance

Site-by-site report of how far each site's switches have drifted from their Mist **Switch Template**. Read-only: it only makes GET calls.

**[User guide (PDF)](USER_GUIDE.pdf)**: how to run it and how to read the report, sheet by sheet, with every check explained. Rebuild it with `python3 docs/make_user_guide.py` (needs `reportlab`).

Mist builds a switch's config from three layers. The script compares each layer with the one above it:

| Layer | Where it's stored | What the script checks |
|---|---|---|
| Org Switch Template | `networktemplates` | Which template each site uses; missing / unexpected template |
| Site overrides | site setting (*Site > Switch Configuration*, "Override template") | Networks, port profiles, switch rules, RADIUS/NTP/DNS/SNMP/management, CLI commands added, changed or copied at the site |
| Switch overrides | the device (*the switch's own page*) | Port config vs the template rule that matches the switch, switch-level port profiles/networks, settings, CLI commands, local port config, config management off |

Every difference is explained in plain English, with VLAN numbers resolved, for example:

- *3 port(s): template rule 'ex4400-mp-single' gives 'wired-dot1x' (access default (VLAN 1), 802.1X + MAC auth) + dynamic 'dynamic'; this switch overrides it to 'br_cctv' (access br_cctv (VLAN 240)).*
- *Network 'CORP_WLAN' changed at site: Subnet {{corp_ip}} -> 10.43.40.0/21; Gateway added 10.43.40.1*
- *Port profile 'CRADLE_POINT' changed on switch: All networks on trunk added; Speed auto -> 100m; Duplex auto -> full*

It also flags:

- sites with switches but no template, or with a template that no longer exists
- CLI commands (`additional_config_cmds`) added at site or switch level
- switches with Mist config management turned off, or whose last config push failed
- switches that no template switch rule matches (no role set, or the role/model isn't in a rule)
- ports set to a port profile that isn't defined anywhere (Mist leaves them out of the config)
- `{{variables}}` used in the effective config but not defined for the site or switch
- identical site/switch copies of template items, which stop later template changes reaching that site/switch

Changes Campus Fabric (EVPN) makes for you, such as VRFs, IRB subnets and gateways, DHCP relay, fabric link ports, and OSPF/BGP on fabric switches, are recognised and listed as **Info** rather than as overrides. Expected per-switch settings like the management IP and Virtual Chassis are also Info.

## Status

Each site and switch gets a status from its worst finding:

| Status | Meaning |
|---|---|
| Compliant | Runs the template as-is (Info items only) |
| Minor differences | Low findings only: additions, identical copies, ports the template leaves unset, undefined variables only used by networks nothing refers to |
| Overridden | Medium: template values changed at site or switch level |
| Non-compliant | High: no template, CLI commands, config management off, undefined profiles or variables, failed config push |

An undefined `{{variable}}` is High when something uses it. If it only appears in a network that no port profile, port, IRB, DHCP or VRF refers to by name, it's reported as `UNDEFINED_VAR_UNUSED` (Low) instead: Mist just leaves that VLAN out (and off any 'all networks' trunks).

You can change any check's severity in the `[severity]` section of the ini. For example, if your fabric core switches need CLI, set `SWITCH_CLI = Medium`.

## API calls

About 6 calls for the org, plus 2 per site that has switches (site setting + site switches). The script:

- checks the calls left for the token (`GET /self/usage`) before starting, and stops before the per-site checks if it would run short (`[run] keep_calls_in_reserve`)
- reports calls made, and calls left before and after, on screen and on the Summary sheet

Examples: 9 sites / 126 switches = 25 calls. 47 sites / 552 switches = 101 calls.

## Output

`switch_config_compliance_<org>_<filter or ALL-SITES>_<date_time>UTC.xlsx`

| Sheet | Contents |
|---|---|
| Summary | Totals per status, findings by severity, API usage, how to read it |
| Sites | One row per site: template, switch counts, site-level change counts, status, a one-line verdict |
| Switches | One row per switch: model, role, firmware, connection, config push, matched template rule, status, overridden areas |
| Findings | Every difference: severity, site, switch, area, item, template value, override value, what it means |
| Port Overrides | Port overrides grouped into ranges, with the template profile vs the switch's profile |
| Templates | Each switch template, which sites use it, networks/profiles/rules counts |
| Checks | Every check, its severity and how many were found |

## Setup

```
pip install -r requirements.txt
cp mist_switch_config_compliance.ini.example mist_switch_config_compliance.ini
```

Edit the ini to set `api_host`, `api_token` and `org_id`. An Observer (read-only) token is enough.

```
python3 mist_switch_config_compliance.py
python3 mist_switch_config_compliance.py --ini other_org.ini
```

Use `[run] site_name_filter` to try a few sites first.

### Zscaler / company proxies

If you get `CERTIFICATE_VERIFY_FAILED`, use the `[network]` section of the ini. Keep `use_system_certs = true` (with `truststore` installed from requirements.txt), or set `ca_bundle` to your company's root certificate (.pem). `http_proxy` / `https_proxy` are only needed if the environment variables aren't set.

## Notes

- Port comparisons expand port ranges (`ge-0/0/0-47`, `mge-0/0/[1-4]`) and follow Mist's order: `port_config` keys are applied in sorted order, and the last one wins.
- Switch rules match on `match_role`, `match_model`, `match_name`, sliced keys (`match_name[0:6]`) and the older `match_name_offset` form.
- A disconnected switch is still compared. The report shows the config Mist will push when it reconnects.
- `*.ini` files are git-ignored so tokens are never committed.
