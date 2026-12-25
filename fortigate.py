# SPDX-License-Identifier: GPL-3.0-only
# Copyright (C) 2024-2026 Imakishankr
"""Offline FortiGate address and inventory utilities."""

import argparse
import csv
import io
import ipaddress
import re
import secrets
import string
import sys
from pathlib import Path
from zipfile import BadZipFile

COLUMNS = ["Name", "IP Address", "Subnet Mask", "Subnet", "Type", "Group"]
NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]{0,34}")
LABEL = re.compile(r"[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?")


def read_table(path):
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            return list(csv.reader(stream, strict=True))
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Expected a CSV or XLSX file.")
    from openpyxl import load_workbook
    book = load_workbook(path, read_only=True, keep_links=False)
    try:
        rows = []
        for row in book.worksheets[0].iter_rows():
            if any(cell.data_type in ("f", "e") for cell in row):
                raise ValueError("Use a values-only workbook.")
            rows.append(["" if c.value is None else str(c.value) for c in row])
        return rows
    finally:
        book.close()


def parse_address(value, mask=""):
    if mask:
        if "/" in value or not re.fullmatch(r"[0-9.]+", mask):
            raise ValueError("Invalid mask.")
        value += "/" + mask
    try:
        net = ipaddress.IPv4Network(value)
    except ValueError:
        host = re.sub(r"^https?://", "", value, flags=re.I).removesuffix("/").lower()
        labels = host.removeprefix("*.").split(".")
        if (mask or len(host) > 253 or len(labels) < 2 or labels[-1].isdigit()
                or not all(LABEL.fullmatch(part) for part in labels)):
            raise ValueError("Invalid host or network. Check CIDR host bits.") from None
        return host.replace("*.", "wild-"), host, "", "", "fqdn"
    if mask and "." in mask and mask != str(net.netmask):
        raise ValueError("Expected a subnet mask, not a host mask.")
    ip = str(net.network_address)
    name = "H_" + ip if net.prefixlen == 32 else f"Net_{ip}_{net.prefixlen}"
    return name, ip, str(net.netmask), f"/{net.prefixlen}", "ipmask"


def normalize(rows, group):
    if not rows or rows[0] not in (["Address"], ["IP/CIDR/FQDN"], COLUMNS[:3], COLUMNS):
        raise ValueError("Unexpected headers. See README for accepted layouts.")
    names, objects, result = {}, {}, {}
    for index, row in enumerate(rows[1:], 2):
        if not any(row):
            continue
        if len(row) != len(rows[0]):
            raise ValueError(f"Row {index}: incorrect column count.")
        try:
            auto, value, mask, prefix, kind = parse_address(
                row[0] if len(row) == 1 else row[1], "" if len(row) == 1 else row[2])
            name = auto if len(row) == 1 else row[0]
            target = row[5] if len(row) == 6 else group
            if len(row) == 6 and row[3:5] != [prefix, kind]:
                raise ValueError("Subnet or Type does not match the address.")
            for role, key in (("address", name), ("group", target)):
                if not NAME.fullmatch(key):
                    raise ValueError(f"Invalid {role} name. Use a short explicit name.")
                if names.setdefault(key.lower(), (role, key)) != (role, key):
                    raise ValueError("Object and group names must be distinct and consistent.")
            if objects.setdefault(name, (value, mask)) != (value, mask):
                raise ValueError("Conflicting object definitions.")
            result[name, target] = [name, value, mask, prefix, kind, target]
        except ValueError as exc:
            raise ValueError(f"Row {index}: {exc}") from exc
    if not result:
        raise ValueError("No data records.")
    return list(result.values())


def commands(rows):
    objects, groups = {}, {}
    for name, value, mask, _, kind, group in rows:
        setting = f'set fqdn "{value}"' if kind == "fqdn" else f"set subnet {value} {mask}"
        objects[name] = [f'    edit "{name}"', f"        set type {kind}",
                         f"        {setting}", "    next"]
        groups.setdefault(group, []).append(name)
    lines = ["config firewall address"]
    for block in objects.values():
        lines.extend(block)
    lines.extend(["end", "config firewall addrgrp"])
    for group, members in groups.items():
        lines.append(f'    edit "{group}"')
        lines.extend(f'        append member "{m}"' for m in members)
        lines.append("    next")
    return "\n".join(lines + ["end", ""])


def admins(path):
    depth = 0
    user = profile = ""
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if not depth:
            depth = int(line == "config system admin")
        elif line.startswith("config "):
            depth += 1
        elif line == "end":
            depth -= 1
            if not depth:
                user = profile = ""
        elif depth == 1:
            if line.startswith("edit "):
                user, profile = line[5:].strip('"'), ""
            elif line.startswith("set accprofile "):
                profile = line[15:].strip('"')
            elif line == "next":
                if user:
                    yield [path.name, user, profile]
                user = profile = ""


def password():
    classes = [string.ascii_lowercase, string.ascii_uppercase, string.digits, "@!#$"]
    while True:
        text = "".join(secrets.choice("".join(classes)) for _ in range(24))
        if all(any(c in part for c in text) for part in classes):
            return text


def export(table, output):
    safe = [["'" + s if s.lstrip().startswith(("=", "+", "-", "@")) else s
             for s in row] for row in table]
    if output and output.suffix.lower() == ".xlsx":
        from openpyxl import Workbook
        book = Workbook()
        book.active.title = "Sheet1"
        for row in safe:
            book.active.append(row)
        data = io.BytesIO()
        book.save(data)
        with output.open("xb") as stream:
            stream.write(data.getvalue())
    else:
        if output and output.suffix.lower() != ".csv":
            raise ValueError("Use .csv or .xlsx for reports.")
        data = io.StringIO()
        csv.writer(data, lineterminator="\n").writerows(safe)
        write_text(data.getvalue(), output)


def write_text(text, path):
    if path:
        with path.open("x", encoding="utf-8", newline="") as stream:
            stream.write(text)
    else:
        sys.stdout.write(text)


def main(args=None):
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_subparsers(dest="mode", required=True)
    for mode in ("cli", "format", "split", "admins", "networks", "files"):
        sub = modes.add_parser(mode)
        sub.add_argument("source", type=Path, nargs="+" if mode == "admins" else None)
        sub.add_argument("-o", "--output", type=Path)
        if mode in ("cli", "format"):
            sub.add_argument("--group", default="all_addresses_group")
    modes.add_parser("password")
    opt = parser.parse_args(args)
    try:
        if opt.mode == "password":
            print(password())
            return
        src = opt.source
        if opt.mode == "admins":
            table = [["Source", "Username", "Profile"]]
            for path in src:
                table.extend(admins(path))
        elif opt.mode == "files":
            if not src.is_dir():
                raise ValueError("Expected a directory.")
            table = [["Relative path"]] + [[str(p.relative_to(src))]
                                           for p in sorted(src.rglob("*")) if p.is_file()]
        elif opt.mode == "networks":
            matches = re.findall(r"\bNet_([0-9.]+)[/_](\d{1,2})\b", src.read_text(encoding="utf-8"))
            nets = sorted({ipaddress.IPv4Network(f"{ip}/{bits}") for ip, bits in matches})
            table = [["Net_IP Address"]] + [["Net_" + str(n)] for n in nets]
        else:
            raw = read_table(src)
            if raw and raw[0] == COLUMNS and hasattr(opt, "group"):
                if opt.group != "all_addresses_group":
                    raise ValueError("Use the Group column for six-column input.")
            rows = normalize(raw, getattr(opt, "group", "all_addresses_group"))
            if opt.mode == "cli":
                return write_text(commands(rows), opt.output)
            if opt.mode == "split":
                table = [["IP Address", "Subnet Mask", "FQDN"]]
                table.extend([v, m, ""] if m else ["", "", v] for _, v, m, *_ in rows)
            else:
                table = [COLUMNS] + rows
        export(table, opt.output)
    except (ValueError, OSError, ImportError, BadZipFile, csv.Error, KeyError) as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()
