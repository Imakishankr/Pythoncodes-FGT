# Pythoncodes-FGT · FortiGate utilities

[![Checks](https://github.com/Imakishankr/Pythoncodes-FGT/actions/workflows/check.yml/badge.svg)](https://github.com/Imakishankr/Pythoncodes-FGT/actions/workflows/check.yml) · [GPLv3](LICENSE) · [Contributing](CONTRIBUTING.md) · [Security](SECURITY.md)

Turn a list of IPv4 hosts, networks and domain names into FortiGate CLI text. Review the address objects in Excel first, or generate a preview directly from CSV. [fortigate.py](fortigate.py) works offline. It never signs in to a device or applies a configuration.

## Try the example

Use Python 3.12 on Windows or Linux. CSV processing uses the standard library. Download and extract the ZIP or clone with Git.

```sh
git clone https://github.com/Imakishankr/Pythoncodes-FGT.git
cd Pythoncodes-FGT
python fortigate.py cli examples/addresses.csv --group demo
```

On systems where Python is installed as `python3`, substitute that command. The [sample CSV](examples/addresses.csv) contains three documentation addresses.

| Address | Generated name | Result |
| --- | --- | --- |
| 192.0.2.7 | H_192.0.2.7 | Host with mask 255.255.255.255 |
| 198.51.100.0/24 | Net_198.51.100.0_24 | Network with mask 255.255.255.0 |
| api.example.org | api.example.org | FQDN object |

The [complete expected output](examples/expected.txt) defines the objects first and then adds them to the group.

```text
config firewall addrgrp
    edit "demo"
        append member "H_192.0.2.7"
        append member "Net_198.51.100.0_24"
        append member "api.example.org"
    next
end
```

**Review before use.** The script emits `append member` commands to add members. Editing an existing object can change the policies that reference it. Check object names, group type, VDOM, wildcard support and FortiOS syntax against your target. Back up the device and test in a lab. The automated tests compare generated text and files only.

## Prepare and review an inventory

The original formatting and CLI scripts are now subcommands. Run these in order to review the intermediate table before generating a file.

```sh
python fortigate.py format examples/addresses.csv --group demo -o inventory.csv
python fortigate.py cli inventory.csv -o review.txt
python fortigate.py split examples/addresses.csv -o columns.csv
```

Omit `-o` to print a preview. Choose a new filename each time. The parent directory must exist. Reports support CSV and XLSX. CLI output is plain UTF-8 text.

### Input layouts

Use a UTF-8 CSV or a trusted, values-only XLSX workbook. Put one of these header rows in the first row of the first worksheet or CSV. Use the exact spelling and order shown.

| Header row | Purpose |
| --- | --- |
| `Address` or `IP/CIDR/FQDN` | Automatically name hosts, IPv4 network blocks and domains. |
| `Name,IP Address,Subnet Mask` | Supply your own names. For a domain, put it in the second column and leave the mask blank. |
| `Name,IP Address,Subnet Mask,Subnet,Type,Group` | Read the output of `format`. Each row supplies its own group. |

Example with explicit names:

```csv
Name,IP Address,Subnet Mask
branch,198.51.100.0,255.255.255.0
portal,portal.example.org,
```

- For the first two layouts, `--group` defaults to `all_addresses_group`. For the six-column layout, edit the Group column directly. Repeat a definition in several groups to share the same object.
- Supply a network base such as `192.0.2.0/24`. Host bits in a network are rejected. A bare IPv4 address becomes a /32 host. IPv6 is outside the current scope.
- Domain names retain subdomains. A leading HTTP or HTTPS scheme and a single trailing slash are removed. Paths and ports are rejected. A leading wildcard such as `*.example.org` becomes the name `wild-example.org` with the wildcard retained in the value.
- Use 1–35 ASCII characters for object and group names. Start with a letter or digit and use only letters, digits, underscores, hyphens and dots. For long domains choose a shorter explicit name.
- Duplicate memberships collapse into one entry. Conflicting definitions, inconsistent capitalization and address/group name collisions stop generation.

## Excel and testing

Create a virtual environment and install the pinned packages for XLSX and the test suite. Desktop Excel is optional.

**Windows PowerShell**

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python -m unittest -v
.\.venv\Scripts\python fortigate.py format examples/addresses.csv --group demo -o inventory.xlsx
.\.venv\Scripts\python fortigate.py cli inventory.xlsx
```

**Linux**

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python -m unittest -v
.venv/bin/python fortigate.py format examples/addresses.csv --group demo -o inventory.xlsx
.venv/bin/python fortigate.py cli inventory.xlsx
```

## Additional local utilities

Use `python fortigate.py --help` or add `--help` after a command. The paths below are placeholders for files you control. Keep configuration exports, usernames, filenames and reports private.

| Example | Behavior |
| --- | --- |
| `python fortigate.py admins a.conf b.conf -o audit.csv` | Read one or more UTF-8 exports. List source filename, username and access profile from standard `config system admin` blocks. Only entries terminated by `next` are included. |
| `python fortigate.py networks notes.txt -o nets.csv` | Sort and deduplicate network labels such as `Net_192.0.2.0/24` and `Net_192.0.2.0_24`. |
| `python fortigate.py files examples` | List relative file paths under a directory recursively. |
| `python fortigate.py password` | Print one 24-character password using Python's `secrets` module. Use a private terminal without recording. The previous bulk spreadsheet export is intentionally omitted. |

The admin report is a limited text parser. Verify it against the source before using it for an audit. The tool prefixes spreadsheet cells starting with common formula characters with an apostrophe. Review reports before sharing.

## License

Copyright © 2024–2026 Imakishankr. Licensed under the [GNU General Public License version 3 only](LICENSE), without warranty. This independent project is unaffiliated with Fortinet.
