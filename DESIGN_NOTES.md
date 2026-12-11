# Design notes

**Author: Leo Lorenzo**

## Principles
- **One source for each CLI block** – the same template feeds the Word guide and the CLI files, so they cannot drift.
- **Never lose configuration** – the parser models what the workbook can express and copies everything else verbatim
  into Extra_Config (secrets scrubbed); the fidelity check proves nothing was dropped or invented.
- **Never leak secrets** – secrets become `{placeholders}`; real values typed into a workbook reach the CLI files only and
  are masked in the guide; every app build is secret-scanned.
- **Never overwrite** – each build gets its own version folder.

## Built-in corrections
The template fixes common errors found in hand-written C9800 guides:
- policy tags are built from the WLAN list and validated, so they never reference undefined policy profiles;
- one generated policy profile name is used everywhere (case-sensitive names otherwise create empty duplicates);
- standard ACLs always end with a valid `deny any`; server groups are validated against the server lists;
- software upgrade: pre-download, wait for completion, then `install activate` (APs are not reset before the controller);
- HA RMI addresses are computed and checked against the management subnet;
- the temporary staging admin is removed after a TACACS+ login has been tested.

## Defaults to review per customer
The Example workbook keeps a typical brownfield design; each item has a workbook setting and most raise a build warning.

| Item | Concern | Setting |
|---|---|---|
| Management VLAN untagged on the uplink | Cisco recommends tagging it | `Site > mgmt_vlan_native` |
| `wireless mgmt-via-wireless` | Wireless clients can reach management | `Site > mgmt_via_wireless` |
| `no exclusionlist` on WLANs | No protection against repeated auth failures | `WLANs > exclusionlist` |
| SVIs with IPs on client VLANs | Controller reachable from client VLANs | `VLANs > svi` |
| SNMP write view | Read-only is usually enough | `Site > snmp_write` |
| RADIUS dead-criteria | Slow dead-server detection if set high | `Site > radius_global_cli` |
| WPA2-only WLANs | Plan WPA3 transition where clients allow | `WLANs > wpa` |
| `ip http server` | Needed for web-auth; manage over HTTPS only | `templates/cli/initial.j2` |

## Known limitations
- Generated CLI follows the IOS-XE 17.x syntax it was validated against; test every stage on a lab controller first.
- HA SSO pairs and FlexConnect-heavy designs are parsed on a best-effort basis (anything unmodeled is carried over
  verbatim and flagged by the fidelity check).
- Contents page numbers and PDF export need Microsoft Word on macOS; elsewhere, update the contents in Word manually.
