# PowerShell · FortiGate address generator

[![Checks](https://github.com/Imakishankr/PowerShell/actions/workflows/check.yml/badge.svg)](https://github.com/Imakishankr/PowerShell/actions/workflows/check.yml) · [GPLv3](LICENSE) · [Report a bug](https://github.com/Imakishankr/PowerShell/issues/new/choose)

Turn a table of IPv4 networks and hosts into FortiGate CLI text. [FortiNet-Address.ps1](FortiNet-Address.ps1) creates one address object per record and one group containing all the objects, in input order. It works offline and never connects to a firewall.

## Try it with sample data

Use PowerShell 7.2 or later (`pwsh`). CSV needs no extra modules. For Excel input you also need Windows and desktop Excel. Download the repository ZIP and open its extracted folder in PowerShell, or clone it with Git.

```powershell
git clone https://github.com/Imakishankr/PowerShell.git
Set-Location PowerShell
./FortiNet-Address.ps1 -InputPath ./examples/addresses.csv -GroupName demo-sites
```

The [example CSV](examples/addresses.csv) uses documentation addresses. The first record represents a network and the second represents one host.

| Name | IPAddress | SubnetMask |
| --- | --- | --- |
| demo-net | 192.0.2.0 | 255.255.255.0 |
| demo-host | 198.51.100.7 | 255.255.255.255 |

The command prints [this expected output](examples/expected.txt).

```text
config firewall address
    edit "demo-net"
        set type ipmask
        set subnet 192.0.2.0 255.255.255.0
    next
    edit "demo-host"
        set type ipmask
        set subnet 198.51.100.7 255.255.255.255
    next
end
config firewall addrgrp
    edit "demo-sites"
        set member "demo-net" "demo-host"
    next
end
```

## Use your own data

1. Put exactly three headers in the first row in this order — `Name,IPAddress,SubnetMask`. Use UTF-8 comma-delimited CSV, or place the headers in A1 through C1 of the first Excel worksheet. Format address and mask cells as text. Use trusted, values-only workbooks.
2. Supply one network or host per row. Use dotted decimal with no leading zeros and a contiguous mask. For a /24 use the network address, such as `192.0.2.0`. For a single device use mask `255.255.255.255`.
3. Choose distinct names for all objects and the group. The script accepts 1–35 ASCII characters, starting with a letter or digit. Remaining characters may include letters, digits, underscores, dots and hyphens. Duplicate checks ignore case.
4. Preview the output. Save to a new file when ready.

```powershell
# Save the example to a new UTF-8 file
./FortiNet-Address.ps1 -InputPath ./examples/addresses.csv -GroupName demo-sites -OutputPath ./review.txt

# Windows and Excel only, using a workbook you prepare locally
./FortiNet-Address.ps1 -InputPath ./sites.xlsx -GroupName branch-sites -OutputPath ./branch-review.txt
```

| Parameter | Required | Behavior |
| --- | --- | --- |
| `-InputPath` | Yes | Reads one local CSV or XLSX file. |
| `-GroupName` | Yes | Names the single group containing every input object. |
| `-OutputPath` | No | Writes a new file in an existing directory. Omit to print the text. |

**Review before applying.** The script validates the input before writing. It cannot check existing object names, group membership, device limits or FortiOS compatibility. Reusing names can change existing objects or replace group membership. Check the target configuration, back it up and test in a lab. The examples have been tested as text only.

## Troubleshooting

| Symptom | What to check |
| --- | --- |
| Invalid header | Check column order, delimiter and extra formatted columns in Excel. |
| Host bits set | Use the network base address or a host mask. |
| Invalid or duplicate name | Check punctuation and case-insensitive collisions with the group. |
| Output already exists | Choose a new filename. The script refuses to overwrite files. |
| Excel automation unavailable | Export the worksheet as UTF-8 CSV and use the CSV command. |

## Tests and contributions

```powershell
./tests/check.ps1
./tests/check.ps1 -Excel   # Optional Windows desktop Excel check
```

The standard tests compare the sample output, exercise invalid inputs and check file protection. GitHub Actions runs them on Linux and Windows. The optional test creates a temporary workbook and compares its output with the CSV result.

See [Contributing](CONTRIBUTING.md) and [Security](SECURITY.md). Keep real configurations and customer data outside the repository.

## License

Copyright © 2024–2026 Imakishankr. Distributed under the [GNU General Public License, version 3 only](LICENSE), without warranty.
