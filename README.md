# C9800 Guide Builder

**Author: Leo Lorenzo** · MIT License

Turn a Cisco Catalyst 9800 `show tech-support wireless` – or a filled-in Excel workbook – into a customer-ready
**Word configuration guide**, its **PDF**, and **paste-ready CLI files** for every deployment stage.

- **Desktop app** (macOS): enter your name, email and the customer, drop the show tech, review, build.
- **Command line**: fill in a parameters workbook and generate the same deliverables.
- **100% local**: no network calls, no telemetry; customer data never leaves your machine.

## What you get

| Output | Description |
|---|---|
| `<CUST>_<SITE>_C9800_WLC_Config_Guide_v1.0.docx` / `.pdf` | Cover, contents with page numbers, standards, sizing, procedures, full configuration with colour-coded CLI blocks, findings and recommendations |
| `cli/<hostname>_0N_<stage>.txt` | Initial (console) config, software upgrade, HA pairing (if applicable), full production config, TACACS+ switch-over |
| `parameters_vX.Y.xlsx` | The workbook used for the build – edit and rebuild |
| `BUILD_REPORT.txt` | Placeholders still to fill, warnings, fidelity check and secret scan results |

### Trust checks on every app build
- **Fidelity check** – the generated CLI is compared with the controller's running config, command by command, in both
  directions (equivalent forms such as VLAN ranges or ACL sequence numbers are normalized).
- **Secret scan** – keys, passwords, PSKs and community strings are never copied; every output is scanned for
  `<removed>` values, type 5–9 secrets and the encrypted strings found in the show tech.
- **Findings** – configuration observations (e.g. telnet on APs, client exclusion off, SNMPv2c, no HA) with recommendations.
- **Redacted copy** – optional copy with IPs, hostnames, domains and the customer masked, for sharing outside the account team.

## Requirements
- macOS 12+ (the app and the Word step are macOS-only; the command-line generator runs anywhere Python runs)
- [uv](https://docs.astral.sh/uv/) – installs Python and the libraries automatically
- Microsoft Word (optional) – fills in the contents page numbers and exports the PDF

## Quick start – desktop app
```bash
git clone https://github.com/leoloren/c9800-guide-builder.git
cd c9800-guide-builder
app/make_app.sh            # creates "C9800 Guide Builder.app" in ~/Applications
```
Open **C9800 Guide Builder**, choose the output folder once, then follow the screens. See [app/README.md](app/README.md).

## Quick start – command line
```bash
uv run build_guide.py init  MyCustomer_Site.xlsx           # workbook pre-filled with sample values
# fill it in with Excel
uv run build_guide.py build MyCustomer_Site.xlsx --word    # --word: Word fills in page numbers (macOS)
```

## Workbook
One sheet per topic; hover a column header for its description, `Y/N` and option columns have drop-downs.

| Sheet | Holds |
|---|---|
| Document, Versions | Customer, title, author, version history, names of customer systems used in the text |
| Site | Hostnames, management/HA addressing, uplinks, DNS/NTP, time zone, software, admin login lists, naming standards |
| Hardware, Hardware_Notes, Software, Legacy, TxPower, Sizing | Standards tables shown in the guide |
| VLANs, Uplinks | VLANs, SVIs and DHCP helpers, trunk membership, uplink ports |
| RADIUS_*, TACACS_*, AAA_Method_Lists, NTP | AAA servers, groups, CoA clients, every `aaa` command, time sources |
| WLANs | One row per SSID: WPA2/WPA3, AKMs, PMF, web-auth, bands, anchors, policy profile options, QoS |
| RF_Profiles, RRM_Global, Radio_Profiles | RF design per band and antenna profiles |
| Site_Tags, Policy_Tags, RF_Tags, Locations, AP_Filters, AP_Static_Tags | Tag design and AP assignment |
| Admin_ACL, SNMP_Hosts, Findings, Procedure | Management access, monitoring, findings appendix, deployment checklist |
| Extra_Config | Site-specific CLI the template does not model, applied verbatim |

Values in `{braces}` stay placeholders. Real secrets entered in the workbook are written to the CLI files but always
masked in the Word guide.

## Project layout
```
build_guide.py        workbook schema, validation, rendering, Word step (command line entry point)
docx_format.py        Word formatting pass (tables sized to content, boxed colour-coded CLI, footer, page breaks)
templates/            guide (Markdown + Jinja2), CLI blocks, Word styles (reference.docx)
assets/               diagrams (original artwork, regenerate with make_diagrams.py)
app/                  desktop app: main.py (window), ui/index.html, engine/ (parser, compare, findings, pipeline)
DESIGN_NOTES.md       design decisions, defaults to review per customer, known limitations
```

## Customizing
| To change… | Edit |
|---|---|
| Guide wording and sections | `templates/guide.md.j2` |
| CLI commands | `templates/cli/…` (shared by the guide and the CLI files) |
| Fonts, heading styles | `templates/reference.docx` (open in Word, change the styles) |
| Colours, table sizing, code boxes | `docx_format.py` |
| Findings rules | `app/engine/findings.py` |

Always validate generated CLI on a lab controller running the target IOS-XE release before production use.

## Author
Created and maintained by **Leo Lorenzo** – [github.com/leoloren](https://github.com/leoloren).

## License
[MIT](LICENSE) © 2026 Leo Lorenzo
