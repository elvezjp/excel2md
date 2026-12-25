# Security Policy

[English](./SECURITY.md) | [日本語](./SECURITY_ja.md)

## Supported Versions

We support the latest version:

| Version | Supported          |
| ------- | ------------------ |
| 3.0.x   | :white_check_mark: |
| < 3.0   | :x:                |

## Reporting a Vulnerability

If you discover a security vulnerability in excel2md, please follow responsible disclosure practices:

### How to Report

Report security vulnerabilities via **GitHub Private Security Advisory**, regardless of severity.

1. **Do NOT** create a public GitHub Issue for security vulnerabilities, regardless of severity
2. Open a Private Security Advisory at:
   https://github.com/elvezjp/excel2md/security/advisories/new

For security-related questions that are **not** vulnerabilities (e.g., best practices, configuration), see the [Questions](#questions) section.

### What to Include

Please include the following information in your report:

- Description of the vulnerability
- Steps to reproduce the issue
- Potential impact and severity
- Suggested fix or mitigation
- Contact information (optional)

### Example Report

```
Subject: [SECURITY] Potential XXE vulnerability during Excel parsing

Description:
When processing a specially crafted Excel file, the openpyxl library may be
vulnerable to XML External Entity (XXE) attacks.

Steps to reproduce:
1. Create a malicious Excel file containing external entity references
2. Run excel2md against the file
3. Observe potential information disclosure

Impact:
An attacker could potentially read local files or cause denial of service.

Suggested fix:
Disable external entity processing in openpyxl configuration.
```

## Response Timeline

- **Initial response**: Within 48 hours
- **Status update**: Within 7 days
- **Resolution**: Depending on severity
  - Critical: Within 14 days
  - High: Within 30 days
  - Medium: Within 60 days
  - Low: Next release cycle

## Security Considerations

### File Processing

excel2md processes Excel files that may contain:

- Macros (`.xlsm` files) — read-only; VBA is discarded on load and **never executed** (see Note below)
- External links and references
- Embedded objects
- Formulas with potential side effects

**Note on `.xlsm` handling:**

`.xlsm` files are loaded via `openpyxl.load_workbook(..., keep_vba=False)` (the default), which discards the VBA binary at load time. Auto-run macros such as `Auto_Open` and `Workbook_Open` are therefore never triggered by excel2md, and no macro code is written into the Markdown output.

**Recommendations:**

1. Only process Excel files from trusted sources
2. Verify files received from external sources before processing
3. Run excel2md in a sandboxed environment when processing untrusted files
4. Be cautious with files containing macros (though excel2md does not execute macros)

### Input Validation

excel2md includes the following security measures:

- Does not save changes back to input workbooks
- Uses `data_only=True` to read cached formula results instead of formula expressions
- Provides `--read-only` for openpyxl read-only loading when preferred
- Refuses workbooks whose XML declares entities (using `defusedxml`), so that XML that becomes huge when expanded cannot exhaust memory
- Limits the number of cells converted in a workbook to 5 million by default (`--max-total-cells`). Empty cells count, and sheets beyond the limit are not converted. A workbook is not opened if the cells covered by merged cells and hyperlinks add up to more than the limit
- Sanitizes Markdown output to prevent injection attacks

### Output Security

When using generated Markdown files, be aware that:

- Hyperlinks from Excel files are preserved in the output
- Review generated Markdown before publishing
- Be cautious of malicious URLs from source Excel files
- Use `--hyperlink-mode text_only` to exclude URLs
- In standard Markdown, link targets of `javascript:`, `vbscript:` and `data:` are not written; only the text is. In CSV markdown, link targets are written as text inside the code block
- CSV values are written as they are in the original, including text that starts with `=`, `+`, `-` or `@`. If you extract the CSV part and open it in a spreadsheet, text in the original may run as a formula (CSV injection, CWE-1236). To load it into a spreadsheet, do not open the file directly; use the import function and set all columns to text

### Dependencies

This project depends on:

- `openpyxl >= 3.1.5`: Excel file processing
- `defusedxml >= 0.7.1`: refuses XML that declares entities. openpyxl also uses it when it is installed
- `PyYAML` (optional): loaded only when `excel2md-verify --config` is used. It is not installed by default

We monitor security advisories for these dependencies and update as needed. Dependabot alerts are remediated via dependency update / PR; if only a dependency package version needs updating, the tool version is not bumped.

## Security Best Practices

Recommendations when using excel2md:

1. **Keep up to date**: Always use the latest version
2. **Verify input**: Inspect Excel files before processing
3. **Sandbox processing**: Use containers or VMs for untrusted files
4. **Validate output**: Review generated Markdown before use
5. **Limit permissions**: Run with minimal required privileges
6. **Monitor dependencies**: Keep openpyxl and other dependencies updated

## Known Security Limitations

1. **Macro detection**: excel2md does not execute macros but does not warn about their presence
2. **External links**: External links in Excel files are processed but not validated
3. **File size**: Very large files may cause memory issues. Lower `--max-total-cells` to limit the number of cells converted. The size of the file, and its size after decompression, are not limited; process untrusted files in an environment with a memory limit
4. **Formula handling**: Formulas are displayed as values. Complex formulas are not validated

## Security Updates

Security updates are released as:

- Patch versions for minor issues (e.g., 2.0.1)
- Minor versions for significant issues (e.g., 2.1.0)
- Documented in CHANGELOG.md with `[SECURITY]` prefix

## Acknowledgments

We appreciate security researchers who report vulnerabilities responsibly. Those who report valid security issues will be acknowledged in:

- CHANGELOG.md (unless anonymity is preferred)
- Release notes for the fix

## Questions

For security-related questions that are not vulnerabilities, please:

- Create an Issue with the "security" label
- Contact the maintainers
