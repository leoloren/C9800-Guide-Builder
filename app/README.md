# C9800 Guide Builder – desktop app

**Author: Leo Lorenzo** · MIT License

Turns a Cisco Catalyst 9800 `show tech-support wireless` into the full deliverable set – Word guide, PDF, CLI files,
parameters workbook and build report – using the templates in the parent folder. Runs 100% locally.

## Install and launch
```bash
app/make_app.sh      # creates "C9800 Guide Builder.app" in ~/Applications (re-run after moving the folder)
```
Double-click **C9800 Guide Builder** (add it to the Dock if you like). The first launch prepares the Python libraries
(about a minute); after that it starts in seconds. You can also run it directly: `uv run app/main.py`.

## Use
1. Enter your name, work email and the customer (the short code is suggested – edit it if needed).
2. Choose the **output folder** once – a sub-folder per customer is created inside it (an existing sub-folder named like
   the customer or its short code is reused).
3. Drop the `show tech-support wireless` file (or Browse…) and click **Analyze**.
4. **Review & confirm**: check the controller facts, site name, title and each WLAN's purpose text.
5. **Build guide**. Microsoft Word opens briefly in the background to fill in the contents page numbers and export the
   PDF (macOS asks once to allow the app to control Word).
6. **Results**: fidelity check, secret scan, placeholders and findings. Open the guide, PDF or folder, zip the
   deliverables, or create a **redacted copy + zip** (IPs, hostnames, domains and the customer masked).

**Recent projects** (left): *Open* the latest version, *Edit workbook* (opens the project's `parameters_working.xlsx`),
then *Rebuild* to produce the next version with the version table bumped.

## Output
```
<output folder>/<Customer>/<controller hostname>/
    parameters_working.xlsx      editable master for rebuilds
    v1.0/  v1.1/  …              one folder per build (never overwritten)
        <CUST>_<SITE>_C9800_WLC_Config_Guide_vX.Y.docx / .pdf / .md
        cli/                     initial, upgrade, HA (if any), full config, enable TACACS+
        parameters_vX.Y.xlsx     snapshot used for this build
        BUILD_REPORT.txt         placeholders, warnings, Word step, fidelity check, secret scan
        redacted/ + *.zip        when created from the Results screen
```

## How it works
- `engine/parser.py` maps the running config onto the workbook sheets; anything it cannot model is copied verbatim
  (secrets scrubbed) into Extra_Config, so nothing is lost.
- `engine/compare.py` checks the generated CLI against the running config in both directions; equivalent forms
  (VLAN ranges, ACL sequence numbers/remarks, merged VTY ranges) and staging-only commands are not counted.
- `engine/pipeline.py` builds with `../build_guide.py`, runs Word via `build_guide.word_process()` and scans every
  output for `<removed>` values, type 5–9 secrets and the encrypted strings found in the show tech.
- Settings and recent projects: `~/Library/Application Support/C9800 Guide Builder/settings.json`.
  Log: `~/Library/Logs/C9800 Guide Builder.log`.

Validated end to end on a production standalone C9800-40 running IOS-XE 17.15 (fidelity PASS, 0 secrets in outputs).
HA SSO pairs are parsed on a best-effort basis and have not yet been validated against an HA show tech.
