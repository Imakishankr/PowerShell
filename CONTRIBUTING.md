# Contributing

Open an issue with synthetic input and the expected result. For security concerns use [private reporting](SECURITY.md).

1. Fork the project and create a short-lived branch from main.
2. Keep changes focused and add a regression case in `tests/check.ps1`.
3. Run `./tests/check.ps1` in PowerShell 7.2 or later. For workbook changes, also run `./tests/check.ps1 -Excel` on Windows with Excel.
4. Check the staged diff for private data and update the example or README if behavior changed.
5. Open a pull request describing the change and test results.

Use documentation addresses and fictional names. Contributions are licensed under GPL-3.0-only.
